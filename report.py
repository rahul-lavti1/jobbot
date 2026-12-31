import os
import json
import pandas as pd
from datetime import datetime
from dotenv import load_dotenv

load_dotenv()

INPUT_FILE = "jobs.xlsx"
OUTPUT_HTML = "daily_jobs.html"

SUPABASE_URL = os.getenv("SUPABASE_URL", "").strip().rstrip("/")
SUPABASE_ANON_KEY = os.getenv("SUPABASE_ANON_KEY", "").strip()


def build_html_report():
    if not os.path.exists(INPUT_FILE):
        print(f"[!] {INPUT_FILE} not found. Run scraper.py and matcher.py first.")
        return

    if not SUPABASE_URL or not SUPABASE_ANON_KEY:
        print("[!] SUPABASE_URL or SUPABASE_ANON_KEY missing in .env / environment.")
        print("    Add both values to .env and re-run python report.py.")
        return

    df = pd.read_excel(INPUT_FILE)
    if df.empty:
        print(f"[!] {INPUT_FILE} is empty.")
        return

    df["AI Score Num"] = pd.to_numeric(df.get("AI Score"), errors="coerce").fillna(0)
    df = df.sort_values(by="AI Score Num", ascending=False)

    records = []
    for _, row in df.iterrows():
        score = int(row["AI Score Num"]) if row["AI Score Num"] > 0 else 0
        tier = str(row.get("Priority Tier", "")).strip()
        if tier.lower() == "skip" or score <= 5:
            continue

        records.append({
            "id": str(row.get("Job ID", "")).strip(),
            "score": score,
            "tier": tier,
            "title": str(row.get("Job Title", "N/A")).strip(),
            "company": str(row.get("Company", "N/A")).strip(),
            "location": str(row.get("Location", "India")).strip(),
            "source": str(row.get("Source", "Portal")).strip(),
            "summary": str(row.get("Fit Summary", "")).strip(),
            "tip": str(row.get("Resume Keyword Tip", "")).strip(),
            "link": str(row.get("Apply Link", "#")).strip(),
            "date": str(row.get("Posted Date", "")).strip()[:10],
        })

    tier1_count = sum(1 for r in records if "Tier 1" in r["tier"])
    tier2_count = sum(1 for r in records if "Tier 2" in r["tier"])
    updated_at = datetime.now().strftime("%d %b %Y, %I:%M %p")
    jobs_json = json.dumps(records, ensure_ascii=False)

    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>FP&A Job Radar — {updated_at}</title>
<style>
  :root {{
    --bg: #0f172a;
    --card: #1e293b;
    --border: #334155;
    --text: #f8fafc;
    --muted: #94a3b8;
    --accent: #38bdf8;
    --tier1: #10b981;
    --tier2: #f59e0b;
    --danger: #ef4444;
  }}
  * {{ box-sizing: border-box; margin: 0; padding: 0; }}
  body {{
    font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
    background: var(--bg);
    color: var(--text);
    padding: 16px;
    max-width: 820px;
    margin: 0 auto;
  }}
  header {{
    display: flex;
    justify-content: space-between;
    align-items: center;
    margin-bottom: 14px;
    gap: 10px;
  }}
  h1 {{ font-size: 1.35rem; margin-bottom: 3px; }}
  .subtitle {{ color: var(--muted); font-size: 0.8rem; }}
  .sync-badge {{
    font-size: 0.72rem;
    font-weight: 600;
    padding: 5px 10px;
    border-radius: 999px;
    background: rgba(16,185,129,0.15);
    color: var(--tier1);
    white-space: nowrap;
  }}
  .sync-badge.err {{
    background: rgba(239,68,68,0.18);
    color: var(--danger);
  }}
  .stats {{
    display: grid;
    grid-template-columns: repeat(4, 1fr);
    gap: 8px;
    margin: 14px 0;
  }}
  .stat {{
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: 12px;
    padding: 10px 6px;
    text-align: center;
  }}
  .stat .num {{ font-size: 1.2rem; font-weight: 700; }}
  .stat .lbl {{ font-size: 0.68rem; color: var(--muted); margin-top: 2px; }}
  .controls {{
    display: flex;
    flex-direction: column;
    gap: 10px;
    margin-bottom: 16px;
  }}
  input[type="text"] {{
    width: 100%;
    padding: 11px 14px;
    border-radius: 10px;
    border: 1px solid var(--border);
    background: var(--card);
    color: var(--text);
    font-size: 0.95rem;
    outline: none;
  }}
  .pills {{
    display: flex;
    gap: 8px;
    flex-wrap: wrap;
  }}
  .pill {{
    padding: 6px 12px;
    border-radius: 999px;
    border: 1px solid var(--border);
    background: var(--card);
    color: var(--muted);
    font-size: 0.78rem;
    font-weight: 600;
    cursor: pointer;
  }}
  .pill.active {{
    background: var(--accent);
    color: #0f172a;
    border-color: var(--accent);
  }}
  .card {{
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: 14px;
    padding: 14px;
    margin-bottom: 12px;
  }}
  .card.is-applied {{ border-color: rgba(16,185,129,0.55); opacity: 0.85; }}
  .card.is-skip {{ opacity: 0.45; }}
  .card-top {{
    display: flex;
    justify-content: space-between;
    align-items: flex-start;
    gap: 10px;
  }}
  .title {{ font-size: 1.0rem; font-weight: 700; line-height: 1.3; }}
  .company {{ color: var(--accent); font-size: 0.88rem; font-weight: 600; margin-top: 2px; }}
  .badge {{
    padding: 4px 10px;
    border-radius: 8px;
    font-size: 0.76rem;
    font-weight: 700;
    white-space: nowrap;
  }}
  .b-t1 {{ background: rgba(16,185,129,0.18); color: var(--tier1); }}
  .b-t2 {{ background: rgba(245,158,11,0.18); color: var(--tier2); }}
  .meta {{
    color: var(--muted);
    font-size: 0.76rem;
    margin: 7px 0;
  }}
  .summary {{
    font-size: 0.86rem;
    line-height: 1.4;
    margin-bottom: 8px;
  }}
  .tip {{
    font-size: 0.78rem;
    color: #cbd5e1;
    background: rgba(15,23,42,0.6);
    padding: 6px 10px;
    border-radius: 8px;
    margin-bottom: 10px;
  }}
  .actions {{
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 8px;
    flex-wrap: wrap;
  }}
  .left-actions {{
    display: flex;
    align-items: center;
    gap: 8px;
  }}
  .jid {{
    font-family: monospace;
    font-size: 0.74rem;
    color: var(--muted);
  }}
  select.status-select {{
    background: #0f172a;
    color: var(--text);
    border: 1px solid var(--border);
    border-radius: 8px;
    padding: 6px 10px;
    font-size: 0.78rem;
    font-weight: 600;
    outline: none;
  }}
  a.apply-btn {{
    text-decoration: none;
    background: var(--accent);
    color: #0f172a;
    font-weight: 700;
    font-size: 0.82rem;
    padding: 7px 14px;
    border-radius: 8px;
  }}
  .empty {{
    text-align: center;
    color: var(--muted);
    padding: 32px 0;
  }}
</style>
</head>
<body>
  <header>
    <div>
      <h1>FP&amp;A Job Radar</h1>
      <div class="subtitle">Updated {updated_at} • Tier 1 &amp; 2 Matches</div>
    </div>
    <div id="syncBadge" class="sync-badge">Syncing...</div>
  </header>

  <div class="stats">
    <div class="stat"><div class="num" style="color:var(--tier1)">{tier1_count}</div><div class="lbl">Tier 1</div></div>
    <div class="stat"><div class="num" style="color:var(--tier2)">{tier2_count}</div><div class="lbl">Tier 2</div></div>
    <div class="stat"><div class="num" id="appliedCount" style="color:var(--accent)">0</div><div class="lbl">Applied</div></div>
    <div class="stat"><div class="num" id="savedCount">0</div><div class="lbl">Saved</div></div>
  </div>

  <div class="controls">
    <input type="text" id="search" placeholder="Search company, role, city, or Job ID..." />
    <div class="pills">
      <button class="pill active" data-filter="active">Active (Unapplied)</button>
      <button class="pill" data-filter="t1">Tier 1</button>
      <button class="pill" data-filter="t2">Tier 2</button>
      <button class="pill" data-filter="saved">Saved</button>
      <button class="pill" data-filter="applied">Applied</button>
      <button class="pill" data-filter="all">All</button>
    </div>
  </div>

  <div id="list"></div>

<script>
  const JOBS = {jobs_json};
  const SUPABASE_URL = "{SUPABASE_URL}";
  const SUPABASE_KEY = "{SUPABASE_ANON_KEY}";
  const REST_URL = `${{SUPABASE_URL}}/rest/v1/job_statuses`;

  const HEADERS = {{
    "apikey": SUPABASE_KEY,
    "Content-Type": "application/json",
    "Prefer": "resolution=merge-duplicates"
  }};
  if (SUPABASE_KEY.startsWith("eyJ")) {{
    HEADERS["Authorization"] = `Bearer ${{SUPABASE_KEY}}`;
  }}

  let statusMap = {{}};
  let activeFilter = "active";

  function setBadge(text, isErr = false) {{
    const el = document.getElementById("syncBadge");
    el.textContent = text;
    el.className = isErr ? "sync-badge err" : "sync-badge";
  }}

  async function loadStatuses() {{
    try {{
      const res = await fetch(`${{REST_URL}}?select=job_id,status`, {{ headers: HEADERS }});
      if (!res.ok) throw new Error(`HTTP ${{res.status}}`);
      const rows = await res.json();
      statusMap = {{}};
      rows.forEach(r => {{ statusMap[r.job_id] = r.status; }});
      setBadge("Live Synced");
      render();
    }} catch (e) {{
      console.error("Supabase load error:", e);
      setBadge("Offline / Error", true);
      render();
    }}
  }}

  async function updateStatus(jobId, newStatus) {{
    statusMap[jobId] = newStatus;
    render();
    setBadge("Saving...");
    try {{
      const res = await fetch(REST_URL, {{
        method: "POST",
        headers: HEADERS,
        body: JSON.stringify({{
          job_id: jobId,
          status: newStatus,
          updated_at: new Date().toISOString()
        }})
      }});
      if (!res.ok) throw new Error(`HTTP ${{res.status}}`);
      setBadge("Live Synced");
    }} catch (e) {{
      console.error("Supabase save error:", e);
      setBadge("Save Failed", true);
    }}
  }}

  function render() {{
    const q = document.getElementById("search").value.toLowerCase().trim();
    const list = document.getElementById("list");

    const appliedTotal = JOBS.filter(j => statusMap[j.id] === "Applied").length;
    const savedTotal = JOBS.filter(j => statusMap[j.id] === "Saved").length;
    document.getElementById("appliedCount").textContent = appliedTotal;
    document.getElementById("savedCount").textContent = savedTotal;

    const filtered = JOBS.filter(j => {{
      const st = statusMap[j.id] || "New";
      if (activeFilter === "active" && (st === "Applied" || st === "Skip")) return false;
      if (activeFilter === "t1" && !j.tier.includes("Tier 1")) return false;
      if (activeFilter === "t2" && !j.tier.includes("Tier 2")) return false;
      if (activeFilter === "saved" && st !== "Saved") return false;
      if (activeFilter === "applied" && st !== "Applied") return false;

      if (!q) return true;
      return (j.title + " " + j.company + " " + j.location + " " + j.id + " " + j.source).toLowerCase().includes(q);
    }});

    if (!filtered.length) {{
      list.innerHTML = '<div class="empty">No matching jobs in this view.</div>';
      return;
    }}

    list.innerHTML = filtered.map(j => {{
      const st = statusMap[j.id] || "New";
      const badgeClass = j.tier.includes("Tier 1") ? "b-t1" : "b-t2";
      const cardClass = st === "Applied" ? "card is-applied" : (st === "Skip" ? "card is-skip" : "card");
      const tipHtml = j.tip && j.tip !== "Skip" ? `<div class="tip"><strong>Resume tip:</strong> ${{j.tip}}</div>` : "";
      return `
        <div class="${{cardClass}}">
          <div class="card-top">
            <div>
              <div class="title">${{j.title}}</div>
              <div class="company">${{j.company}}</div>
            </div>
            <div class="badge ${{badgeClass}}">${{j.score}}/10</div>
          </div>
          <div class="meta">${{j.location}} • ${{j.source}} • ${{j.date}}</div>
          <div class="summary">${{j.summary}}</div>
          ${{tipHtml}}
          <div class="actions">
            <div class="left-actions">
              <span class="jid">${{j.id}}</span>
              <select class="status-select" onchange="updateStatus('${{j.id}}', this.value)">
                <option value="New" ${{st === "New" ? "selected" : ""}}>New</option>
                <option value="Saved" ${{st === "Saved" ? "selected" : ""}}>Saved</option>
                <option value="Applied" ${{st === "Applied" ? "selected" : ""}}>Applied</option>
                <option value="Skip" ${{st === "Skip" ? "selected" : ""}}>Skip</option>
              </select>
            </div>
            <a class="apply-btn" href="${{j.link}}" target="_blank" rel="noopener">Apply →</a>
          </div>
        </div>
      `;
    }}).join("");
  }}

  document.getElementById("search").addEventListener("input", render);
  document.querySelectorAll(".pill").forEach(btn => {{
    btn.addEventListener("click", () => {{
      document.querySelectorAll(".pill").forEach(b => b.classList.remove("active"));
      btn.classList.add("active");
      activeFilter = btn.dataset.filter;
      render();
    }});
  }});

  loadStatuses();
</script>
</body>
</html>
"""

    with open(OUTPUT_HTML, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"[✓] Generated live-synced {OUTPUT_HTML} with {len(records)} active Tier 1/2 jobs.")


if __name__ == "__main__":
    build_html_report()