import re
import time
import random
import hashlib
from datetime import datetime, timedelta
from urllib.parse import urlparse
import requests
from bs4 import BeautifulSoup
import pandas as pd

# Optional JobSpy import (Naukri, Indeed India, Glassdoor)
try:
    from jobspy import scrape_jobs
    JOBSPY_AVAILABLE = True
except ImportError:
    JOBSPY_AVAILABLE = False
    print("[i] python-jobspy not installed. Run: pip install -U python-jobspy")

# Optional DDGS import (open-web & Indian startup career page discovery)
try:
    from ddgs import DDGS
    DDGS_AVAILABLE = True
except ImportError:
    DDGS_AVAILABLE = False
    print("[i] ddgs not installed. Run: pip install -U ddgs")

# =====================================================================
# FRESHNESS SETTING: Change to 1 for strictly past 24 hours, 7 for 1 week
# =====================================================================
MAX_JOB_AGE_DAYS = 7  # Auto-deletes anything older than this from jobs.xlsx

# LinkedIn public guest search endpoint (no login required)
SEARCH_URL = "https://www.linkedin.com/jobs-guest/jobs/api/seeMoreJobPostings/search"

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36",
    "Accept-Language": "en-US,en;q=0.9",
}

# Comprehensive CA / FP&A / Finance target titles (0-3 yrs)
SEARCH_QUERIES = [
    "FP&A Analyst",
    "Financial Planning and Analysis",
    "Business Finance Analyst",
    "Business Finance Associate",
    "Financial Analyst",
    "Finance Associate",
    "Finance Executive",
    "Finance Business Partner",
    "Corporate Finance Analyst",
    "Strategic Finance",
    "Commercial Finance",
    "Product Finance Analyst",
    "Valuation Analyst",
    "M&A Analyst",
    "Treasury Analyst",
    "MIS Analyst",
    "Revenue Operations Analyst",
    "Chartered Accountant FP&A",
]

# Focused query list for Naukri, Indeed India & Glassdoor (keeps run fast)
PORTAL_QUERIES = [
    "FP&A Analyst",
    "Business Finance",
    "Financial Analyst",
    "Chartered Accountant Finance",
    "Corporate Finance",
    "Finance Associate",
    "MIS Analyst",
]

# Simplified open-web & Indian startup queries (no company list restriction)
OPEN_WEB_QUERIES = [
    'FP&A OR "Business Finance" OR "Financial Analyst" India site:wellfound.com',
    'Finance OR FP&A startup Bengaluru OR Mumbai OR Gurugram OR Noida site:wellfound.com',
    'FP&A Analyst jobs India site:myworkdayjobs.com',
    'Business Finance jobs India site:greenhouse.io',
    'Financial Analyst jobs India site:lever.co',
    'Finance Associate OR FP&A jobs India site:ashbyhq.com',
]

# Location & filtering rules
EXCLUDED_CITIES = ["chennai", "kolkata", "calcutta", "madras"]
ALLOWED_HUBS = [
    "bengaluru", "bangalore", "mumbai", "navi mumbai", "thane",
    "hyderabad", "pune", "delhi", "new delhi", "gurugram", "gurgaon",
    "noida", "greater noida", "faridabad", "ghaziabad", "ncr",
    "ahmedabad", "indore", "jaipur", "chandigarh", "mohali", "panchkula",
    "kochi", "cochin", "coimbatore", "nagpur", "vadodara", "surat",
    "bhopal", "lucknow", "remote", "india",
]
EXCLUDED_TITLE_WORDS = [
    "intern", "internship", "trainee", "articleship",
    "vp", "vice president", "avp", "assistant vice president",
    "director", "head of", "cfo", "chief financial",
    "bpo", "voice", "senior manager", "sr. manager", "sr manager",
    "general manager", "dgm", "agm", "principal", "staff ", "lead ",
]

# Regex to detect experience requirements strictly above 3 years (e.g. "4+ years", "5-8 yrs", "min 4 yrs")
OVER_EXP_PATTERN = re.compile(
    r"\b(?:[4-9]|[1-2][0-9])\s*(?:\+|to|-|–)?\s*(?:[4-9]|[1-2][0-9])?\s*(?:years?|yrs?)\b",
    re.IGNORECASE,
)
# Whitelist override if text explicitly includes 0-3 yrs (e.g., "2-4 years" -> still allows 2 yrs)
UNDER_EXP_PATTERN = re.compile(
    r"\b[0-3]\s*(?:-|–|to)\s*[0-9]+\s*(?:years?|yrs?)\b",
    re.IGNORECASE,
)

OUTPUT_FILE = "jobs.xlsx"


def norm_key(text: str) -> str:
    return re.sub(r"[^a-z0-9]+", "", str(text or "").lower())


def make_job_id(url: str) -> str:
    """Generates a stable 6-char ID like J-A3F9C1 from the Apply Link."""
    digest = hashlib.sha1((url or "").strip().lower().encode("utf-8")).hexdigest()[:6].upper()
    return f"J-{digest}"


def is_experience_valid(text: str) -> bool:
    """Returns False if text clearly demands more than 3 years of experience."""
    if not text:
        return True
    if UNDER_EXP_PATTERN.search(text):
        return True
    if OVER_EXP_PATTERN.search(text):
        return False
    return True


def is_valid_job(title: str, location_or_snippet: str, extra_text: str = "") -> bool:
    """Shared filter so every source obeys your role, city, and 0-3 yr rules."""
    title_lower = (title or "").lower()
    loc_lower = (location_or_snippet or "India").lower()

    if any(w in title_lower for w in EXCLUDED_TITLE_WORDS):
        return False
    if any(c in loc_lower for c in EXCLUDED_CITIES):
        return False
    if not any(h in loc_lower for h in ALLOWED_HUBS):
        return False
    if not is_experience_valid(f"{title} {extra_text}"):
        return False
    return True


def extract_company_from_url(url: str) -> str:
    """Infers a clean company name directly from ATS/startup URLs."""
    try:
        parsed = urlparse(url)
        host = parsed.netloc.lower().replace("www.", "")
        parts = [p for p in parsed.path.split("/") if p]

        if "wellfound.com" in host:
            return "Startup (Wellfound)"
        if any(ats in host for ats in ["greenhouse.io", "lever.co", "ashbyhq.com", "smartrecruiters.com"]):
            if parts:
                return parts[0].replace("-", " ").title()
        if "myworkdayjobs.com" in host:
            return host.split(".")[0].replace("-", " ").title()

        domain_parts = host.split(".")
        if domain_parts[0] in ("careers", "jobs", "apply", "talent") and len(domain_parts) > 1:
            return domain_parts[1].title()
        return domain_parts[0].title()
    except Exception:
        return "From URL"


def fetch_page(keywords, location="India", start=0, retries=2):
    """Fetches LinkedIn guest search HTML with retry backoff for HTTP 429 & transient errors."""
    f_tpr = "r86400" if MAX_JOB_AGE_DAYS <= 1 else "r604800"
    params = {
        "keywords": keywords,
        "location": location,
        "f_TPR": f_tpr,  # r86400 = past 24 hrs, r604800 = past 7 days
        "f_E": "2",      # Entry level / Associate (0-3 yrs)
        "start": start,
    }
    for attempt in range(retries + 1):
        try:
            resp = requests.get(SEARCH_URL, params=params, headers=HEADERS, timeout=20)
            if resp.status_code == 200:
                return resp.text
            if resp.status_code == 429 and attempt < retries:
                wait = random.uniform(8.0, 14.0)
                print(f"  [~] 429 throttle on '{keywords}', retrying in {wait:.1f}s...")
                time.sleep(wait)
                continue
            print(f"  [!] Skipped '{keywords}' (status {resp.status_code})")
            return ""
        except Exception as e:
            if attempt < retries:
                wait = random.uniform(3.0, 6.0)
                print(f"  [~] Transient error on '{keywords}' ({e}), retrying in {wait:.1f}s...")
                time.sleep(wait)
                continue
            print(f"  [!] Request error for '{keywords}': {e}")
            return ""
    return ""


def parse_jobs(html, search_term):
    soup = BeautifulSoup(html, "html.parser")
    cards = soup.select("li")
    jobs = []

    for card in cards:
        title_el = card.select_one("h3.base-search-card__title")
        comp_el = card.select_one("h4.base-search-card__subtitle")
        loc_el = card.select_one("span.job-search-card__location")
        link_el = card.select_one("a.base-card__full-link")
        date_el = card.select_one("time.job-search-card__listdate")

        if not title_el or not link_el:
            continue

        title = title_el.get_text(strip=True)
        company = comp_el.get_text(strip=True) if comp_el else "N/A"
        location = loc_el.get_text(strip=True) if loc_el else "India"
        url = link_el.get("href", "").split("?")[0]
        posted_date = date_el.get("datetime", "") if date_el else datetime.now().strftime("%Y-%m-%d")

        if not is_valid_job(title, location):
            continue

        jobs.append({
            "Job ID": make_job_id(url),
            "Date Fetched": datetime.now().strftime("%Y-%m-%d"),
            "Status": "New",
            "Source": "LinkedIn",
            "Search Query": search_term,
            "Job Title": title,
            "Company": company,
            "Location": location,
            "Posted Date": posted_date,
            "Apply Link": url,
        })

    return jobs


def fetch_jobspy_portals():
    """Pulls Naukri, Indeed India, and Glassdoor roles via python-jobspy."""
    if not JOBSPY_AVAILABLE:
        return []

    portal_jobs = []
    hours_old = MAX_JOB_AGE_DAYS * 24
    today_str = datetime.now().strftime("%Y-%m-%d")
    print(f"\nStarting multi-portal scrape (Naukri, Indeed, Glassdoor | past {hours_old}h)...")

    for query in PORTAL_QUERIES:
        print(f"  Searching portals: {query}")
        try:
            df = scrape_jobs(
                site_name=["naukri", "indeed", "glassdoor"],
                search_term=query,
                location="India",
                results_wanted=25,
                hours_old=hours_old,
                country_indeed="India",
            )
            kept = 0
            for _, row in df.iterrows():
                title = str(row.get("title", "")).strip()
                company = str(row.get("company", "N/A")).strip()
                location = str(row.get("location", "India")).strip()
                url = str(row.get("job_url", "")).strip().split("?")[0]
                site = str(row.get("site", "Portal")).title()
                raw_date = row.get("date_posted")
                posted_date = str(raw_date)[:10] if pd.notna(raw_date) and str(raw_date).strip() else today_str
                desc = str(row.get("description", "") or "")

                if not title or not url or not is_valid_job(title, location, desc):
                    continue

                portal_jobs.append({
                    "Job ID": make_job_id(url),
                    "Date Fetched": today_str,
                    "Status": "New",
                    "Source": site,
                    "Search Query": query,
                    "Job Title": title,
                    "Company": company,
                    "Location": location,
                    "Posted Date": posted_date,
                    "Apply Link": url,
                })
                kept += 1
            print(f"    -> Collected {len(df)} raw rows, kept {kept} matching 0-3 yrs")
        except Exception as e:
            print(f"    [!] Portal error for '{query}': {e}")

        time.sleep(random.uniform(2.0, 4.0))

    return portal_jobs


def fetch_open_web_jobs():
    """Searches open web + Indian startups (Wellfound, Workday, Greenhouse, Lever, Ashby)."""
    if not DDGS_AVAILABLE:
        return []

    web_jobs = []
    timelimit = "d" if MAX_JOB_AGE_DAYS <= 1 else "w"
    today_str = datetime.now().strftime("%Y-%m-%d")
    print("\nSearching open web & Indian startups (Wellfound + ATS portals)...")

    with DDGS() as ddgs:
        for query in OPEN_WEB_QUERIES:
            try:
                results = ddgs.text(
                    query,
                    region="in-en",
                    timelimit=timelimit,
                    max_results=20,
                    backend="auto",
                )
                count = 0
                for r in results:
                    title = (r.get("title") or "").strip()
                    url = (r.get("href") or "").strip().split("?")[0]
                    snippet = (r.get("body") or "").strip()

                    if not title or not url:
                        continue
                    if not is_valid_job(title, snippet, snippet):
                        continue

                    source_label = "Startup (Wellfound)" if "wellfound.com" in url.lower() else "Open Web (Career Page)"
                    web_jobs.append({
                        "Job ID": make_job_id(url),
                        "Date Fetched": today_str,
                        "Status": "New",
                        "Source": source_label,
                        "Search Query": query[:45],
                        "Job Title": title,
                        "Company": extract_company_from_url(url),
                        "Location": "India (Verify in JD)",
                        "Posted Date": today_str,
                        "Apply Link": url,
                    })
                    count += 1
                print(f"  -> Found {count} links for: {query[:55]}...")
            except Exception as e:
                print(f"  [!] Web search skipped (rate limit/error): {e}")

            time.sleep(random.uniform(3.0, 5.5))

    return web_jobs


def prune_old_jobs(df: pd.DataFrame, max_age_days: int) -> tuple[pd.DataFrame, int]:
    """Auto-deletes any job older than max_age_days from the DataFrame."""
    if df.empty:
        return df, 0

    cutoff = pd.Timestamp(datetime.now().date() - timedelta(days=max_age_days))

    posted_dt = pd.to_datetime(df.get("Posted Date"), errors="coerce")
    fetched_dt = pd.to_datetime(df.get("Date Fetched"), errors="coerce")
    effective_dt = posted_dt.fillna(fetched_dt)

    keep_mask = effective_dt >= cutoff
    removed_count = int((~keep_mask).sum())
    return df.loc[keep_mask].copy(), removed_count


def main():
    all_jobs = []
    print(f"Starting multi-source job scrape (Keeping only last {MAX_JOB_AGE_DAYS} day(s))...\n")

    # 1. LinkedIn public scrape
    for query in SEARCH_QUERIES:
        print(f"Searching LinkedIn: {query}")
        html = fetch_page(query, location="India", start=0)
        if html:
            batch = parse_jobs(html, query)
            print(f"  -> Found {len(batch)} matching jobs")
            all_jobs.extend(batch)
        time.sleep(random.uniform(4.5, 7.5))

    # 2. Multi-portal scrape (Naukri, Indeed India, Glassdoor)
    all_jobs.extend(fetch_jobspy_portals())

    # 3. Open-web & Indian startup career pages (Wellfound + Workday/Greenhouse/Lever/Ashby)
    all_jobs.extend(fetch_open_web_jobs())

    new_df = pd.DataFrame(all_jobs) if all_jobs else pd.DataFrame()

    # Load existing Excel (if present), auto-prune old rows first
    try:
        existing_df = pd.read_excel(OUTPUT_FILE)
        existing_df, pruned_existing = prune_old_jobs(existing_df, MAX_JOB_AGE_DAYS)
        print(f"\n[Auto-Clean] Removed {pruned_existing} expired jobs older than {MAX_JOB_AGE_DAYS} day(s) from {OUTPUT_FILE}.")
    except FileNotFoundError:
        existing_df = pd.DataFrame()

    if new_df.empty and existing_df.empty:
        print("\nNo fresh jobs found. Try again in a few minutes.")
        return

    # Combine & deduplicate by Apply Link AND normalized (Company + Job Title)
    combined = pd.concat([existing_df, new_df], ignore_index=True)
    combined["_dedup_key"] = (
        combined["Company"].apply(norm_key)
        + "|"
        + combined["Job Title"].apply(norm_key)
    )
    before_merge = len(existing_df)
    combined = combined.drop_duplicates(subset=["Apply Link"], keep="first")
    combined = combined.drop_duplicates(subset=["_dedup_key"], keep="first")
    combined = combined.drop(columns=["_dedup_key"], errors="ignore")

    # Final freshness sweep before saving
    combined, _ = prune_old_jobs(combined, MAX_JOB_AGE_DAYS)

    # Ensure every row has a permanent, unique Job ID as the first column
    combined["Job ID"] = combined["Apply Link"].astype(str).apply(make_job_id)
    cols = ["Job ID"] + [c for c in combined.columns if c != "Job ID"]
    combined = combined[cols]

    combined.to_excel(OUTPUT_FILE, index=False)

    added_count = max(0, len(combined) - before_merge)
    print(f"\nDone! Added {added_count} fresh jobs. Total active in {OUTPUT_FILE}: {len(combined)}")


if __name__ == "__main__":
    main()