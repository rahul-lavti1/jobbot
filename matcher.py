import os
import sys
import json
import time
import hashlib
import pandas as pd
from dotenv import load_dotenv
from google import genai
from google.genai import types

load_dotenv()

API_KEY = os.getenv("GEMINI_API_KEY")
if not API_KEY:
    print("[!] GEMINI_API_KEY not found in .env. Please check your .env file.")
    sys.exit(1)

MODEL_NAME = "gemini-3.5-flash-lite"
INPUT_FILE = "jobs.xlsx"
BATCH_SIZE = 12  # Jobs per Gemini API call (keeps free-tier usage low & fast)
PAUSE_BETWEEN_BATCHES = 2.0

# Your core profile used by Gemini to score fit accurately
CANDIDATE_PROFILE = """
- Qualified Chartered Accountant (ICAI, May 2025)
- Current Role: FP&A Associate / Executive at Infosys Limited (~1+ yr post-qualification experience)
- Scope: FP&A for a $2Bn+ revenue portfolio (Revenue, Operating Margin, RPP, DSO, Onsite Mix%, Volume Metrics)
- Edge: Built an AI-enabled reporting workflow (4 hrs -> 1 hr) and automated Excel templates (50% faster monthly reporting)
- Prior Experience: 3-year CA articleship in taxation, statutory/tax audits, GST, due diligence, and valuation
- Target Experience: 0–3 years ONLY (penalize roles clearly needing 4+ yrs)
- Target Roles: FP&A, Business Finance, Financial Analyst, Strategic/Commercial Finance, Corporate Finance, Valuation, M&A, Treasury, MIS
- Location Preference: Major Indian hubs & remote (EXCLUDE Chennai and Kolkata)
"""

# Free local pre-filter (saves Gemini tokens on obvious mismatches)
LOW_FIT_KEYWORDS = [
    "accounts payable", "accounts receivable", "ap executive", "ar executive",
    "bookkeeping", "bookkeeper", "payroll", "collections", "billing executive",
    "telesales", "telecaller", "data entry", "sap fico", "oracle functional",
    "tally operator", "front desk", "customer support", "voice process",
]
EXCLUDED_CITIES = ["chennai", "kolkata", "calcutta", "madras"]

client = genai.Client(api_key=API_KEY)


def make_job_id(url: str) -> str:
    digest = hashlib.sha1((url or "").strip().lower().encode("utf-8")).hexdigest()[:6].upper()
    return f"J-{digest}"


def assign_priority_tier(score) -> str:
    try:
        s = float(score)
    except (TypeError, ValueError):
        return "Unscored"
    if s >= 8:
        return "Tier 1 — Apply Today"
    if s >= 6:
        return "Tier 2 — Worth Applying"
    return "Skip"


def local_prefilter(row: pd.Series):
    """Returns (score, summary, tip) if row is an obvious low fit, else None."""
    title = str(row.get("Job Title", "")).lower()
    loc = str(row.get("Location", "")).lower()

    if any(city in loc for city in EXCLUDED_CITIES):
        return (1, "Excluded location (Chennai/Kolkata).", "Skip")

    matched_kw = next((kw for kw in LOW_FIT_KEYWORDS if kw in title), None)
    if matched_kw:
        return (2, f"Low role fit (matches '{matched_kw}').", "Skip")

    return None


def score_batch_with_gemini(batch_rows: list[dict], retries: int = 2) -> list[dict]:
    """Scores a batch of up to BATCH_SIZE jobs in a single Gemini call."""
    prompt = f"""You are an expert finance career evaluator scoring jobs for this candidate:

CANDIDATE PROFILE:
{CANDIDATE_PROFILE}

TASK:
Evaluate each job below and return a JSON array with one object per job.
Each object MUST contain exactly these keys:
- "job_id": exact Job ID string from the input
- "score": integer from 1 to 10 (10 = ideal CA + 0–3 yr FP&A/Business Finance match)
- "fit_summary": 1 concise sentence (max 18 words) explaining the score
- "resume_keyword_tip": 3–5 words naming the top skill/angle to highlight

SCORING GUIDE:
- 9–10: Direct FP&A / Business Finance / Strategic Finance match for CA, 0–3 yrs, strong Indian hub/startup
- 7–8: Strong adjacent match (Financial Analyst, Corporate Finance, Valuation, M&A, MIS, Treasury)
- 5–6: Partial match (generic finance associate, slightly stretched scope, or unclear JD)
- 1–4: Poor fit (accounting ops, audit-only, senior role, or 4+ yrs required)

JOBS TO SCORE:
{json.dumps(batch_rows, ensure_ascii=False)}

Return ONLY the raw JSON array, no markdown fences or extra text.
"""
    for attempt in range(retries + 1):
        try:
            response = client.models.generate_content(
                model=MODEL_NAME,
                contents=prompt,
                config=types.GenerateContentConfig(
                    response_mime_type="application/json",
                    temperature=0.1,
                ),
            )
            text = (response.text or "").strip()
            data = json.loads(text)
            if isinstance(data, list):
                return data
        except Exception as e:
            if attempt < retries:
                wait = 5 * (attempt + 1)
                print(f"  [~] Gemini batch retry ({e}), waiting {wait}s...")
                time.sleep(wait)
            else:
                print(f"  [!] Batch failed after retries: {e}")
    return []


def ensure_columns(df: pd.DataFrame) -> pd.DataFrame:
    df.columns = [str(c).strip() for c in df.columns]
    if "Job ID" not in df.columns:
        df["Job ID"] = df["Apply Link"].astype(str).apply(make_job_id)
    for col in ["AI Score", "Priority Tier", "Fit Summary", "Resume Keyword Tip"]:
        if col not in df.columns:
            df[col] = pd.NA
    return df


def save_sorted(df: pd.DataFrame):
    df["_sort_score"] = pd.to_numeric(df["AI Score"], errors="coerce").fillna(-1)
    df = df.sort_values(by="_sort_score", ascending=False).drop(columns=["_sort_score"])

    # Keep Job ID and AI columns easy to read up front
    front = ["Job ID", "AI Score", "Priority Tier", "Job Title", "Company", "Location", "Fit Summary", "Resume Keyword Tip"]
    ordered_cols = [c for c in front if c in df.columns] + [c for c in df.columns if c not in front]
    df[ordered_cols].to_excel(INPUT_FILE, index=False)


def main():
    if not os.path.exists(INPUT_FILE):
        print(f"[!] {INPUT_FILE} not found. Run scraper.py first.")
        sys.exit(1)

    df = ensure_columns(pd.read_excel(INPUT_FILE))
    if df.empty:
        print(f"[!] {INPUT_FILE} is empty.")
        return

    # Find only unscored rows (incremental scoring)
    unscored_mask = df["AI Score"].isna() | (df["AI Score"].astype(str).str.strip() == "")
    unscored_indices = df.index[unscored_mask].tolist()

    if not unscored_indices:
        print(f"[✓] All {len(df)} jobs in {INPUT_FILE} are already scored!")
        return

    print(f"Found {len(unscored_indices)} unscored job(s) out of {len(df)} total.\n")

    # Step 1: Free local pre-filter
    to_ai_indices = []
    prefiltered_count = 0
    for idx in unscored_indices:
        pf = local_prefilter(df.loc[idx])
        if pf is not None:
            score, summary, tip = pf
            df.at[idx, "AI Score"] = score
            df.at[idx, "Priority Tier"] = assign_priority_tier(score)
            df.at[idx, "Fit Summary"] = summary
            df.at[idx, "Resume Keyword Tip"] = tip
            prefiltered_count += 1
        else:
            to_ai_indices.append(idx)

    if prefiltered_count:
        print(f"[Pre-Filter] Auto-tagged {prefiltered_count} low-fit/excluded job(s) locally (0 tokens used).")

    # Step 2: Batch Gemini scoring
    total_scored = prefiltered_count
    id_to_idx = {str(df.at[i, "Job ID"]).strip().upper(): i for i in to_ai_indices}

    for start in range(0, len(to_ai_indices), BATCH_SIZE):
        chunk_indices = to_ai_indices[start : start + BATCH_SIZE]
        batch_payload = [
            {
                "job_id": str(df.at[i, "Job ID"]).strip().upper(),
                "title": str(df.at[i, "Job Title"]),
                "company": str(df.at[i, "Company"]),
                "location": str(df.at[i, "Location"]),
                "source": str(df.at[i, "Source"]) if "Source" in df.columns else "",
            }
            for i in chunk_indices
        ]

        batch_num = (start // BATCH_SIZE) + 1
        total_batches = (len(to_ai_indices) + BATCH_SIZE - 1) // BATCH_SIZE
        print(f"Scoring batch {batch_num}/{total_batches} ({len(batch_payload)} jobs)...")

        results = score_batch_with_gemini(batch_payload)
        for item in results:
            jid = str(item.get("job_id", "")).strip().upper()
            row_idx = id_to_idx.get(jid)
            if row_idx is None:
                continue
            score = item.get("score", 5)
            df.at[row_idx, "AI Score"] = score
            df.at[row_idx, "Priority Tier"] = assign_priority_tier(score)
            df.at[row_idx, "Fit Summary"] = str(item.get("fit_summary", "")).strip()
            df.at[row_idx, "Resume Keyword Tip"] = str(item.get("resume_keyword_tip", "")).strip()
            total_scored += 1

        # Save after every batch so progress is never lost
        save_sorted(df)
        if start + BATCH_SIZE < len(to_ai_indices):
            time.sleep(PAUSE_BETWEEN_BATCHES)

    tier_counts = df["Priority Tier"].value_counts().to_dict()
    print(f"\nDone! Scored {total_scored} new job(s). Updated {INPUT_FILE} (sorted highest score first).")
    print("Tier breakdown:", tier_counts)


if __name__ == "__main__":
    main()