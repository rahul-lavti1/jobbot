import os
import re
import json
import pandas as pd
from datetime import datetime
from urllib.parse import quote_plus
from dotenv import load_dotenv

load_dotenv()

INPUT_FILE = "jobs.xlsx"
OUTPUT_HTML = "daily_jobs.html"

SUPABASE_URL = os.getenv("SUPABASE_URL", "").strip().rstrip("/")
SUPABASE_ANON_KEY = os.getenv("SUPABASE_ANON_KEY", "").strip()


def norm_key(text: str) -> str:
    return re.sub(r"[^a-z0-9]+", "", str(text or "").lower())


def clean_city(loc: str) -> str:
    raw = str(loc or "India").split(",")[0].strip()
    low = raw.lower()
    if "bangalore" in low or "bengaluru" in low:
        return "Bengaluru"
    if "gurugram" in low or "gurgaon" in low:
        return "Gurugram"
    if "navi mumbai" in low:
        return "Navi Mumbai"
    if "mumbai" in low or "thane" in low:
        return "Mumbai"
    if "noida" in low or "greater noida" in low:
        return "Noida"
    if "delhi" in low or "ncr" in low:
        return "Delhi NCR"
    if "hyderabad" in low:
        return "Hyderabad"
    if "pune" in low:
        return "Pune"
    if "remote" in low:
        return "Remote"
    if not raw or "verify" in low:
        return "India"
    return raw.title()


def build_html_report():
    if not os.path.exists(INPUT_FILE):
        print(f"[!] {INPUT_FILE} not found. Run scraper.py and matcher.py first.")
        return

    if not SUPABASE_URL or not SUPABASE_ANON_KEY:
        print("[!] SUPABASE_URL or SUPABASE_ANON_KEY missing in .env / environment.")
        return

    df = pd.read_excel(INPUT_FILE)
    if df.empty:
        print(f"[!] {INPUT_FILE} is empty.")
        return

    df["AI Score Num"] = pd.to_numeric(df.get("AI Score"), errors="coerce").fillna(0)
    df = df.sort_values(by="AI Score Num", ascending=False)

    records = []
    seen_keys = set()
    dupes_removed = 0

    for _, row in df.iterrows():
        score = int(row["AI Score Num"]) if row["AI Score Num"] > 0 else 0
        tier = str(row.get("Priority Tier", "")).strip()
        if tier.lower() == "skip" or score <= 5:
            continue

        title = str(row.get("Job Title", "N/A")).strip()
        company = str(row.get("Company", "N/A")).strip()
        location = str(row.get("Location", "India")).strip()
        city = clean_city(location)

        dedupe_key = f"{norm_key(company)}|{norm_key(title)}|{norm_key(city)}"
        if dedupe_key in seen_keys:
            dupes_removed += 1
            continue
        seen_keys.add(dedupe_key)

        hm_query = f'site:linkedin.com/in "{company}" ("FP&A" OR "Business Finance" OR "Recruiter")'
        hm_link = f"https://www.google.com/search?q={quote_plus(hm_query)}"

        gaps = str(row.get("Keyword Gaps", "")).strip()
        if gaps.lower() == "nan":
            gaps = ""

        records.append({
            "id": str(row.get("Job ID", "")).strip(),
            "score": score,
            "tier": tier,
            "title": title,
            "company": company,
            "location": location,
            "city": city,
            "source": str(row.get("Source", "Portal")).strip(),
            "summary": str(row.get("Fit Summary", "")).strip(),
            "tip": str(row.get("Resume Keyword Tip", "")).strip(),
            "gaps": gaps,
            "link": str(row.get("Apply Link", "#")).strip(),
            "hm_link": hm_link,
            "date": str(row.get("Posted Date", "")).strip()[:10],
        })

    updated_at = datetime.now().strftime("%d %b %Y, %I:%M %p")
    jobs_json = json.dumps(records, ensure_ascii=False)
    cities = sorted(set(r["city"] for r in records))
    sources = sorted(set(r["source"] for r in records))
    city_options = "".join(f'<option value="{c}">{c}</option>' for c in cities)
    source_options = "".join(f'<option value="{s}">{s}</option>' for s in sources)

    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>FP&amp;A Career Radar — Command Center</title>
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.3/dist/chart.umd.min.js"></script>
<style>
  /* Crisp Light Multi-Color SaaS Theme */
  :root {{
    --bg: #f4f6fb;
    --surface: #ffffff;
    --card: #f8fafc;
    --border: #e2e8f0;
    --text: #0f172a;
    --muted: #64748b;
    --accent: #4f46e5;
    --accent-soft: #eef2ff;
    --tier1: #059669;
    --tier1-bg: #d1fae5;
    --tier2: #d97706;
    --tier2-bg: #fef3c7;
    --followup: #db2777;
    --followup-bg: #fce7f3;
    --blue: #0284c7;
    --violet: #7c3aed;
    --danger: #dc2626;
    --shadow: 0 2px 10px rgba(15, 23, 42, 0.05);
    --shadow-hover: 0 8px 20px rgba(79, 70, 229, 0.12);
    --radius: 14px;
  }}
  * {{ box-sizing: border-box; margin: 0; padding: 0; }}
  body {{
    font-family: -apple-system, BlinkMacSystemFont, "Inter", "Segoe UI", Roboto, sans-serif;
    background: var(--bg);
    color: var(--text);
    line-height: 1.45;
  }}
  .app {{
    max-width: 1280px;
    margin: 0 auto;
    padding: 20px 16px 60px;
  }}

  /* Header */
  .topbar {{
    display: flex;
    justify-content: space-between;
    align-items: center;
    flex-wrap: wrap;
    gap: 12px;
    padding: 16px 20px;
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: var(--radius);
    box-shadow: var(--shadow);
    margin-bottom: 18px;
  }}
  .brand h1 {{
    font-size: 1.4rem;
    font-weight: 800;
    letter-spacing: -0.02em;
    background: linear-gradient(90deg, #4f46e5, #0284c7, #059669);
    -webkit-background-clip: text;
    -webkit-text-fill-color: transparent;
  }}
  .brand .sub {{
    font-size: 0.82rem;
    color: var(--muted);
    margin-top: 2px;
  }}
  .topbar-right {{
    display: flex;
    align-items: center;
    gap: 10px;
  }}
  .sync-badge {{
    font-size: 0.74rem;
    font-weight: 700;
    padding: 6px 12px;
    border-radius: 999px;
    background: var(--tier1-bg);
    color: var(--tier1);
    border: 1px solid #a7f3d0;
  }}
  .sync-badge.err {{
    background: #fee2e2;
    color: var(--danger);
    border-color: #fecaca;
  }}
  .btn-ghost {{
    background: var(--card);
    color: var(--text);
    border: 1px solid var(--border);
    padding: 7px 13px;
    border-radius: 9px;
    font-size: 0.78rem;
    font-weight: 600;
    cursor: pointer;
    transition: all 0.15s;
  }}
  .btn-ghost:hover {{ border-color: var(--accent); color: var(--accent); background: var(--accent-soft); }}

  /* Multi-Color KPI Grid */
  .kpi-grid {{
    display: grid;
    grid-template-columns: repeat(5, 1fr);
    gap: 12px;
    margin-bottom: 18px;
  }}
  .kpi {{
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: var(--radius);
    padding: 14px 16px;
    box-shadow: var(--shadow);
    border-top: 4px solid var(--accent);
  }}
  .kpi.k-t1 {{ border-top-color: #10b981; }}
  .kpi.k-saved {{ border-top-color: #f59e0b; }}
  .kpi.k-applied {{ border-top-color: #0ea5e9; }}
  .kpi.k-due {{ border-top-color: #ec4899; }}
  .kpi .lbl {{ font-size: 0.72rem; color: var(--muted); font-weight: 600; text-transform: uppercase; letter-spacing: 0.04em; }}
  .kpi .val {{ font-size: 1.65rem; font-weight: 800; margin-top: 4px; color: var(--text); }}
  .kpi .hint {{ font-size: 0.72rem; color: var(--muted); margin-top: 2px; }}

  /* Charts */
  .charts-grid {{
    display: grid;
    grid-template-columns: 1fr 1.6fr 1.2fr;
    gap: 12px;
    margin-bottom: 18px;
  }}
  .chart-card {{
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: var(--radius);
    padding: 15px;
    height: 228px;
    display: flex;
    flex-direction: column;
    box-shadow: var(--shadow);
  }}
  .chart-title {{
    font-size: 0.8rem;
    font-weight: 700;
    color: var(--text);
    margin-bottom: 10px;
  }}
  .chart-wrap {{
    flex: 1;
    position: relative;
    min-height: 0;
  }}

  /* Toolbar */
  .toolbar {{
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: var(--radius);
    padding: 13px;
    margin-bottom: 16px;
    display: flex;
    flex-direction: column;
    gap: 10px;
    box-shadow: var(--shadow);
  }}
  .toolbar-row {{
    display: flex;
    gap: 8px;
    flex-wrap: wrap;
    align-items: center;
  }}
  .search-input {{
    flex: 1;
    min-width: 200px;
    background: var(--card);
    border: 1px solid var(--border);
    color: var(--text);
    padding: 9px 13px;
    border-radius: 9px;
    font-size: 0.88rem;
    outline: none;
  }}
  .search-input:focus {{ border-color: var(--accent); background: #fff; box-shadow: 0 0 0 3px rgba(79,70,229,0.12); }}
  select.ctrl {{
    background: var(--card);
    border: 1px solid var(--border);
    color: var(--text);
    padding: 8px 10px;
    border-radius: 9px;
    font-size: 0.8rem;
    font-weight: 500;
    outline: none;
    cursor: pointer;
  }}
  select.ctrl:focus {{ border-color: var(--accent); }}
  .pills {{ display: flex; gap: 6px; flex-wrap: wrap; flex: 1; }}
  .pill {{
    padding: 6px 13px;
    border-radius: 999px;
    border: 1px solid var(--border);
    background: var(--card);
    color: var(--muted);
    font-size: 0.76rem;
    font-weight: 600;
    cursor: pointer;
    transition: all 0.15s;
  }}
  .pill:hover {{ border-color: var(--accent); color: var(--accent); }}
  .pill.active {{
    background: var(--accent);
    color: #fff;
    border-color: var(--accent);
  }}
  .view-switch {{
    display: flex;
    background: var(--bg);
    border: 1px solid var(--border);
    border-radius: 9px;
    padding: 3px;
    gap: 2px;
  }}
  .vbtn {{
    background: transparent;
    border: none;
    color: var(--muted);
    padding: 5px 11px;
    border-radius: 6px;
    font-size: 0.76rem;
    font-weight: 600;
    cursor: pointer;
  }}
  .vbtn.active {{
    background: #fff;
    color: var(--accent);
    box-shadow: 0 1px 3px rgba(0,0,0,0.08);
  }}

  /* Color-Coded Source Badges */
  .src-badge {{
    font-size: 0.68rem;
    font-weight: 700;
    padding: 3px 8px;
    border-radius: 6px;
    white-space: nowrap;
  }}
  .src-linkedin {{ background: #e0f2fe; color: #0369a1; border: 1px solid #bae6fd; }}
  .src-naukri {{ background: #dbeafe; color: #1d4ed8; border: 1px solid #bfdbfe; }}
  .src-indeed {{ background: #ede9fe; color: #6d28d9; border: 1px solid #ddd6fe; }}
  .src-glassdoor {{ background: #d1fae5; color: #047857; border: 1px solid #a7f3d0; }}
  .src-startup {{ background: #fce7f3; color: #be185d; border: 1px solid #fbcfe8; }}
  .src-career {{ background: #fef3c7; color: #b45309; border: 1px solid #fde68a; }}

  /* Cards View */
  .cards-grid {{
    display: grid;
    grid-template-columns: repeat(auto-fill, minmax(340px, 1fr));
    gap: 13px;
  }}
  .card {{
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: var(--radius);
    padding: 16px;
    display: flex;
    flex-direction: column;
    gap: 9px;
    cursor: pointer;
    box-shadow: var(--shadow);
    transition: border-color 0.15s, transform 0.15s, box-shadow 0.15s;
  }}
  .card:hover {{ border-color: var(--accent); transform: translateY(-2px); box-shadow: var(--shadow-hover); }}
  .card.is-followup {{ border-color: #f472b6; border-width: 1.5px; }}
  .card.is-skip {{ opacity: 0.52; }}
  .card-top {{ display: flex; justify-content: space-between; gap: 10px; align-items: flex-start; }}
  .job-title {{ font-size: 0.99rem; font-weight: 700; line-height: 1.3; color: var(--text); }}
  .job-co {{ color: var(--accent); font-size: 0.86rem; font-weight: 600; margin-top: 2px; }}
  .score-pill {{
    padding: 4px 10px;
    border-radius: 8px;
    font-size: 0.76rem;
    font-weight: 800;
    white-space: nowrap;
  }}
  .s-t1 {{ background: var(--tier1-bg); color: var(--tier1); }}
  .s-t2 {{ background: var(--tier2-bg); color: var(--tier2); }}
  .meta {{ font-size: 0.75rem; color: var(--muted); }}
  .summary {{ font-size: 0.84rem; color: #334155; }}
  .tag-row {{ display: flex; gap: 6px; flex-wrap: wrap; align-items: center; }}
  .tag {{
    font-size: 0.68rem;
    font-weight: 600;
    padding: 2px 8px;
    border-radius: 6px;
    background: var(--card);
    color: var(--muted);
    border: 1px solid var(--border);
  }}
  .tag.due {{ background: var(--followup-bg); color: var(--followup); border-color: #fbcfe8; }}
  .card-foot {{
    display: flex;
    justify-content: space-between;
    align-items: center;
    margin-top: auto;
    padding-top: 10px;
    border-top: 1px solid var(--border);
    gap: 8px;
  }}
  .btn-apply {{
    text-decoration: none;
    background: linear-gradient(135deg, #4f46e5, #6366f1);
    color: #fff;
    font-weight: 700;
    font-size: 0.76rem;
    padding: 6px 13px;
    border-radius: 8px;
  }}
  .btn-apply:hover {{ opacity: 0.92; }}
  .btn-hm {{
    text-decoration: none;
    background: #f1f5f9;
    color: #334155;
    border: 1px solid var(--border);
    font-weight: 600;
    font-size: 0.76rem;
    padding: 6px 10px;
    border-radius: 8px;
  }}
  .btn-hm:hover {{ border-color: var(--accent); color: var(--accent); }}

  /* Table View */
  .table-wrap {{
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: var(--radius);
    overflow-x: auto;
    box-shadow: var(--shadow);
  }}
  table {{ width: 100%; border-collapse: collapse; font-size: 0.83rem; }}
  th, td {{ padding: 12px 13px; text-align: left; border-bottom: 1px solid var(--border); }}
  th {{ color: var(--muted); font-size: 0.72rem; font-weight: 700; text-transform: uppercase; letter-spacing: 0.04em; background: var(--card); }}
  tr:hover td {{ background: #eef2ff; cursor: pointer; }}

  /* Kanban View */
  .kanban {{
    display: grid;
    grid-template-columns: repeat(4, 1fr);
    gap: 12px;
    align-items: start;
  }}
  .kcol {{
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: var(--radius);
    padding: 11px;
    min-height: 240px;
    box-shadow: var(--shadow);
  }}
  .kcol-head {{
    display: flex;
    justify-content: space-between;
    font-size: 0.8rem;
    font-weight: 700;
    padding: 4px 4px 10px;
    border-bottom: 2px solid var(--border);
    margin-bottom: 9px;
  }}
  .kcol[data-col="New"] .kcol-head {{ border-bottom-color: #94a3b8; color: #475569; }}
  .kcol[data-col="Saved"] .kcol-head {{ border-bottom-color: #f59e0b; color: #b45309; }}
  .kcol[data-col="Applied"] .kcol-head {{ border-bottom-color: #10b981; color: #047857; }}
  .kcol[data-col="Skip"] .kcol-head {{ border-bottom-color: #f43f5e; color: #be123c; }}
  .kcard {{
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: 10px;
    padding: 10px;
    margin-bottom: 8px;
    cursor: grab;
  }}
  .kcard:hover {{ border-color: var(--accent); background: #fff; }}
  .kcard .job-title {{ font-size: 0.86rem; }}
  .kcard .job-co {{ font-size: 0.76rem; }}

  /* Slide-over Drawer */
  .backdrop {{
    display: none;
    position: fixed;
    inset: 0;
    background: rgba(15, 23, 42, 0.35);
    backdrop-filter: blur(2px);
    z-index: 40;
  }}
  .backdrop.open {{ display: block; }}
  .drawer {{
    position: fixed;
    top: 0; right: -460px;
    width: min(460px, 100vw);
    height: 100vh;
    background: var(--surface);
    border-left: 1px solid var(--border);
    box-shadow: -8px 0 30px rgba(15, 23, 42, 0.12);
    z-index: 50;
    padding: 22px;
    overflow-y: auto;
    transition: right 0.22s ease;
    display: flex;
    flex-direction: column;
    gap: 14px;
  }}
  .drawer.open {{ right: 0; }}
  .drawer-head {{ display: flex; justify-content: space-between; align-items: flex-start; gap: 10px; }}
  .close-btn {{
    background: var(--card);
    color: var(--text);
    border: 1px solid var(--border);
    border-radius: 8px;
    padding: 5px 10px;
    cursor: pointer;
    font-weight: 700;
  }}
  .dbox {{
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: 10px;
    padding: 13px;
    font-size: 0.84rem;
  }}
  .dbox h4 {{ font-size: 0.72rem; color: var(--muted); font-weight: 700; text-transform: uppercase; letter-spacing: 0.04em; margin-bottom: 6px; }}
  .dm-box {{
    width: 100%;
    min-height: 120px;
    background: #fff;
    color: var(--text);
    border: 1px solid var(--border);
    border-radius: 8px;
    padding: 9px;
    font-size: 0.8rem;
    font-family: inherit;
    resize: vertical;
  }}

  @media (max-width: 960px) {{
    .kpi-grid {{ grid-template-columns: repeat(2, 1fr); }}
    .charts-grid {{ grid-template-columns: 1fr; }}
    .kanban {{ grid-template-columns: 1fr; }}
  }}
  .empty {{ text-align: center; color: var(--muted); padding: 40px 0; grid-column: 1 / -1; }}
</style>
</head>
<body>
<div class="app">
  <header class="topbar">
    <div class="brand">
      <h1>FP&amp;A Career Radar</h1>
      <div class="sub">Updated {updated_at} • CA &amp; Infosys FP&amp;A Pipeline</div>
    </div>
    <div class="topbar-right">
      <button class="btn-ghost" onclick="exportCSV()">Export CSV</button>
      <div id="syncBadge" class="sync-badge">Syncing...</div>
    </div>
  </header>

  <section class="kpi-grid">
    <div class="kpi"><div class="lbl">Active Matches</div><div class="val" id="kActive" style="color:#4f46e5">0</div><div class="hint">Tier 1 &amp; 2 open</div></div>
    <div class="kpi k-t1"><div class="lbl">Tier 1 (8–10)</div><div class="val" id="kT1" style="color:#059669">0</div><div class="hint">High-priority roles</div></div>
    <div class="kpi k-saved"><div class="lbl">Saved</div><div class="val" id="kSaved" style="color:#d97706">0</div><div class="hint">Shortlisted</div></div>
    <div class="kpi k-applied"><div class="lbl">Applied</div><div class="val" id="kApplied" style="color:#0284c7">0</div><div class="hint">Live synced</div></div>
    <div class="kpi k-due"><div class="lbl">Follow-Up Due</div><div class="val" id="kDue" style="color:#db2777">0</div><div class="hint">7+ days since applied</div></div>
  </section>

  <section class="charts-grid">
    <div class="chart-card">
      <div class="chart-title">Match Quality Split</div>
      <div class="chart-wrap"><canvas id="tierChart"></canvas></div>
    </div>
    <div class="chart-card">
      <div class="chart-title">Top Hiring Cities (Click bar to filter)</div>
      <div class="chart-wrap"><canvas id="cityChart"></canvas></div>
    </div>
    <div class="chart-card">
      <div class="chart-title">Application Funnel</div>
      <div class="chart-wrap"><canvas id="funnelChart"></canvas></div>
    </div>
  </section>

  <section class="toolbar">
    <div class="toolbar-row">
      <input type="text" id="search" class="search-input" placeholder="Search company, role, city, source, skill, or Job ID..." />
      <select id="cityFilter" class="ctrl"><option value="">All Cities</option>{city_options}</select>
      <select id="sourceFilter" class="ctrl"><option value="">All Sources</option>{source_options}</select>
      <select id="sortBy" class="ctrl">
        <option value="score">Sort: Highest Score</option>
        <option value="date">Sort: Newest First</option>
        <option value="company">Sort: Company A–Z</option>
      </select>
    </div>
    <div class="toolbar-row">
      <div class="pills">
        <button class="pill active" data-filter="active">Active</button>
        <button class="pill" data-filter="t1">Tier 1</button>
        <button class="pill" data-filter="t2">Tier 2</button>
        <button class="pill" data-filter="saved">Saved</button>
        <button class="pill" data-filter="applied">Applied</button>
        <button class="pill" data-filter="followup">Follow-Up Due</button>
        <button class="pill" data-filter="all">All</button>
      </div>
      <div class="view-switch">
        <button class="vbtn active" data-view="cards">Cards</button>
        <button class="vbtn" data-view="table">Table</button>
        <button class="vbtn" data-view="kanban">Board</button>
      </div>
    </div>
  </section>

  <main id="content"></main>
</div>

<div class="backdrop" id="backdrop" onclick="closeDrawer()"></div>
<aside class="drawer" id="drawer">
  <div class="drawer-head">
    <div>
      <div id="dTitle" style="font-size:1.15rem;font-weight:700"></div>
      <div id="dCo" style="color:var(--accent);font-weight:600;margin-top:2px"></div>
      <div id="dMeta" class="meta" style="margin-top:6px;display:flex;gap:8px;align-items:center;flex-wrap:wrap"></div>
    </div>
    <button class="close-btn" onclick="closeDrawer()">✕</button>
  </div>

  <div class="dbox">
    <h4>Status &amp; Quick Actions</h4>
    <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center">
      <select id="dStatus" class="ctrl" style="flex:1">
        <option value="New">New</option>
        <option value="Saved">Saved</option>
        <option value="Applied">Applied</option>
        <option value="Skip">Skip</option>
      </select>
      <a id="dHm" class="btn-hm" target="_blank" rel="noopener">Find HM →</a>
      <a id="dApply" class="btn-apply" target="_blank" rel="noopener">Apply →</a>
    </div>
  </div>

  <div class="dbox">
    <h4>AI Fit Summary</h4>
    <div id="dSummary"></div>
  </div>

  <div class="dbox" id="dTipBox">
    <h4>Resume Focus Tip</h4>
    <div id="dTip"></div>
  </div>

  <div class="dbox" id="dGapBox">
    <h4>Keywords / Tools to Verify</h4>
    <div id="dGaps"></div>
  </div>

  <div class="dbox">
    <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:6px">
      <h4 style="margin:0">Cold Outreach DM Draft</h4>
      <button class="btn-ghost" onclick="copyDM()" id="copyDmBtn">Copy DM</button>
    </div>
    <textarea id="dDm" class="dm-box"></textarea>
  </div>
</aside>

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
  if (SUPABASE_KEY.startsWith("eyJ")) HEADERS["Authorization"] = `Bearer ${{SUPABASE_KEY}}`;

  const SEVEN_DAYS_MS = 7 * 24 * 60 * 60 * 1000;
  let statusMap = {{}};
  let timeMap = {{}};
  let activeFilter = "active";
  let activeView = "cards";
  let selectedJob = null;
  let charts = {{}};

  function sourceBadge(src) {{
    const s = (src || "").toLowerCase();
    if (s.includes("linkedin")) return `<span class="src-badge src-linkedin">LinkedIn</span>`;
    if (s.includes("naukri")) return `<span class="src-badge src-naukri">Naukri</span>`;
    if (s.includes("indeed")) return `<span class="src-badge src-indeed">Indeed</span>`;
    if (s.includes("glassdoor")) return `<span class="src-badge src-glassdoor">Glassdoor</span>`;
    if (s.includes("wellfound") || s.includes("startup")) return `<span class="src-badge src-startup">Startup</span>`;
    if (s.includes("career") || s.includes("open web")) return `<span class="src-badge src-career">Career Page</span>`;
    return `<span class="src-badge tag">${{src}}</span>`;
  }}

  function setBadge(text, isErr = false) {{
    const el = document.getElementById("syncBadge");
    el.textContent = text;
    el.className = isErr ? "sync-badge err" : "sync-badge";
  }}

  function isFollowUpDue(jobId) {{
    if (statusMap[jobId] !== "Applied") return false;
    const ts = timeMap[jobId];
    return ts ? (Date.now() - new Date(ts).getTime()) >= SEVEN_DAYS_MS : false;
  }}

  async function loadStatuses() {{
    try {{
      const res = await fetch(`${{REST_URL}}?select=job_id,status,updated_at`, {{ headers: HEADERS }});
      if (!res.ok) throw new Error(`HTTP ${{res.status}}`);
      const rows = await res.json();
      statusMap = {{}}; timeMap = {{}};
      rows.forEach(r => {{
        statusMap[r.job_id] = r.status;
        if (r.updated_at) timeMap[r.job_id] = r.updated_at;
      }});
      setBadge("Live Synced");
      renderAll();
    }} catch (e) {{
      console.error(e);
      setBadge("Offline / Error", true);
      renderAll();
    }}
  }}

  async function updateStatus(jobId, newStatus) {{
    const nowIso = new Date().toISOString();
    statusMap[jobId] = newStatus;
    timeMap[jobId] = nowIso;
    renderAll();
    setBadge("Saving...");
    try {{
      const res = await fetch(REST_URL, {{
        method: "POST",
        headers: HEADERS,
        body: JSON.stringify({{ job_id: jobId, status: newStatus, updated_at: nowIso }})
      }});
      if (!res.ok) throw new Error(`HTTP ${{res.status}}`);
      setBadge("Live Synced");
    }} catch (e) {{
      console.error(e);
      setBadge("Save Failed", true);
    }}
  }}

  function getFiltered() {{
    const q = document.getElementById("search").value.toLowerCase().trim();
    const city = document.getElementById("cityFilter").value;
    const src = document.getElementById("sourceFilter").value;
    const sortBy = document.getElementById("sortBy").value;

    const list = JOBS.filter(j => {{
      const st = statusMap[j.id] || "New";
      if (activeView !== "kanban") {{
        if (activeFilter === "active" && (st === "Applied" || st === "Skip")) return false;
        if (activeFilter === "t1" && !j.tier.includes("Tier 1")) return false;
        if (activeFilter === "t2" && !j.tier.includes("Tier 2")) return false;
        if (activeFilter === "saved" && st !== "Saved") return false;
        if (activeFilter === "applied" && st !== "Applied") return false;
        if (activeFilter === "followup" && !isFollowUpDue(j.id)) return false;
      }}
      if (city && j.city !== city) return false;
      if (src && j.source !== src) return false;
      if (q && !(j.title + " " + j.company + " " + j.location + " " + j.id + " " + j.gaps + " " + j.source).toLowerCase().includes(q)) return false;
      return true;
    }});

    list.sort((a, b) => {{
      if (sortBy === "date") return (b.date || "").localeCompare(a.date || "");
      if (sortBy === "company") return a.company.localeCompare(b.company);
      return b.score - a.score;
    }});
    return list;
  }}

  function renderCharts() {{
    const t1 = JOBS.filter(j => j.tier.includes("Tier 1")).length;
    const t2 = JOBS.filter(j => j.tier.includes("Tier 2")).length;
    const cntNew = JOBS.filter(j => (statusMap[j.id] || "New") === "New").length;
    const cntSaved = JOBS.filter(j => statusMap[j.id] === "Saved").length;
    const cntApplied = JOBS.filter(j => statusMap[j.id] === "Applied").length;
    const cntDue = JOBS.filter(j => isFollowUpDue(j.id)).length;

    document.getElementById("kActive").textContent = cntNew + cntSaved;
    document.getElementById("kT1").textContent = t1;
    document.getElementById("kSaved").textContent = cntSaved;
    document.getElementById("kApplied").textContent = cntApplied;
    document.getElementById("kDue").textContent = cntDue;

    const cityCounts = {{}};
    JOBS.forEach(j => {{ cityCounts[j.city] = (cityCounts[j.city] || 0) + 1; }});
    const topCities = Object.entries(cityCounts).sort((a, b) => b[1] - a[1]).slice(0, 6);
    const barPalette = ["#4f46e5", "#0ea5e9", "#10b981", "#f59e0b", "#ec4899", "#8b5cf6"];

    const commonOpts = {{
      responsive: true,
      maintainAspectRatio: false,
      plugins: {{ legend: {{ labels: {{ color: "#475569", boxWidth: 10, font: {{ size: 11, weight: "600" }} }} }} }}
    }};

    if (charts.tier) charts.tier.destroy();
    charts.tier = new Chart(document.getElementById("tierChart"), {{
      type: "doughnut",
      data: {{
        labels: ["Tier 1 (8–10)", "Tier 2 (6–7)"],
        datasets: [{{ data: [t1, t2], backgroundColor: ["#10b981", "#f59e0b"], borderColor: "#ffffff", borderWidth: 3 }}]
      }},
      options: {{ ...commonOpts, cutout: "66%" }}
    }});

    if (charts.city) charts.city.destroy();
    charts.city = new Chart(document.getElementById("cityChart"), {{
      type: "bar",
      data: {{
        labels: topCities.map(x => x[0]),
        datasets: [{{
          label: "Roles",
          data: topCities.map(x => x[1]),
          backgroundColor: topCities.map((_, i) => barPalette[i % barPalette.length]),
          borderRadius: 7
        }}]
      }},
      options: {{
        ...commonOpts,
        plugins: {{ legend: {{ display: false }} }},
        scales: {{
          x: {{ ticks: {{ color: "#475569", font: {{ size: 10, weight: "600" }} }}, grid: {{ display: false }} }},
          y: {{ ticks: {{ color: "#64748b", precision: 0 }}, grid: {{ color: "#e2e8f0" }} }}
        }},
        onClick: (_, els) => {{
          if (!els.length) return;
          const clicked = topCities[els[0].index][0];
          const sel = document.getElementById("cityFilter");
          sel.value = sel.value === clicked ? "" : clicked;
          renderAll();
        }}
      }}
    }});

    if (charts.funnel) charts.funnel.destroy();
    charts.funnel = new Chart(document.getElementById("funnelChart"), {{
      type: "bar",
      data: {{
        labels: ["New", "Saved", "Applied", "Due"],
        datasets: [{{ data: [cntNew, cntSaved, cntApplied, cntDue], backgroundColor: ["#6366f1", "#f59e0b", "#10b981", "#ec4899"], borderRadius: 7 }}]
      }},
      options: {{
        ...commonOpts,
        indexAxis: "y",
        plugins: {{ legend: {{ display: false }} }},
        scales: {{
          x: {{ ticks: {{ color: "#64748b", precision: 0 }}, grid: {{ color: "#e2e8f0" }} }},
          y: {{ ticks: {{ color: "#334155", font: {{ size: 11, weight: "600" }} }}, grid: {{ display: false }} }}
        }}
      }}
    }});
  }}

  function renderContent() {{
    const items = getFiltered();
    const root = document.getElementById("content");

    if (activeView === "cards") {{
      if (!items.length) {{
        root.innerHTML = '<div class="empty">No matching jobs in this view.</div>';
        return;
      }}
      root.innerHTML = `<div class="cards-grid">${{items.map(j => {{
        const st = statusMap[j.id] || "New";
        const due = isFollowUpDue(j.id);
        const sCls = j.tier.includes("Tier 1") ? "s-t1" : "s-t2";
        const cCls = due ? "card is-followup" : (st === "Skip" ? "card is-skip" : "card");
        return `
          <div class="${{cCls}}" onclick="openDrawer('${{j.id}}')">
            <div class="card-top">
              <div>
                <div class="job-title">${{j.title}}</div>
                <div class="job-co">${{j.company}}</div>
              </div>
              <div class="score-pill ${{sCls}}">${{j.score}}/10</div>
            </div>
            <div class="meta">${{j.city}} • Posted ${{j.date}}</div>
            <div class="summary">${{j.summary}}</div>
            <div class="tag-row">
              ${{sourceBadge(j.source)}}
              <span class="tag">${{st}}</span>
              <span class="tag">${{j.id}}</span>
              ${{due ? '<span class="tag due">Follow-Up Due</span>' : ''}}
            </div>
            <div class="card-foot" onclick="event.stopPropagation()">
              <select class="ctrl" onchange="updateStatus('${{j.id}}', this.value)">
                <option value="New" ${{st === "New" ? "selected" : ""}}>New</option>
                <option value="Saved" ${{st === "Saved" ? "selected" : ""}}>Saved</option>
                <option value="Applied" ${{st === "Applied" ? "selected" : ""}}>Applied</option>
                <option value="Skip" ${{st === "Skip" ? "selected" : ""}}>Skip</option>
              </select>
              <div style="display:flex;gap:6px">
                <a class="btn-hm" href="${{j.hm_link}}" target="_blank" rel="noopener">Find HM</a>
                <a class="btn-apply" href="${{j.link}}" target="_blank" rel="noopener">Apply →</a>
              </div>
            </div>
          </div>
        `;
      }}).join("")}}</div>`;
      return;
    }}

    if (activeView === "table") {{
      root.innerHTML = `
        <div class="table-wrap">
          <table>
            <thead>
              <tr><th>Score</th><th>Role</th><th>Company</th><th>City</th><th>Source</th><th>Posted</th><th>Status</th></tr>
            </thead>
            <tbody>
              ${{items.map(j => {{
                const st = statusMap[j.id] || "New";
                const sCls = j.tier.includes("Tier 1") ? "s-t1" : "s-t2";
                return `
                  <tr onclick="openDrawer('${{j.id}}')">
                    <td><span class="score-pill ${{sCls}}">${{j.score}}</span></td>
                    <td style="font-weight:600">${{j.title}}</td>
                    <td style="color:var(--accent);font-weight:600">${{j.company}}</td>
                    <td>${{j.city}}</td>
                    <td>${{sourceBadge(j.source)}}</td>
                    <td>${{j.date}}</td>
                    <td onclick="event.stopPropagation()">
                      <select class="ctrl" onchange="updateStatus('${{j.id}}', this.value)">
                        <option value="New" ${{st === "New" ? "selected" : ""}}>New</option>
                        <option value="Saved" ${{st === "Saved" ? "selected" : ""}}>Saved</option>
                        <option value="Applied" ${{st === "Applied" ? "selected" : ""}}>Applied</option>
                        <option value="Skip" ${{st === "Skip" ? "selected" : ""}}>Skip</option>
                      </select>
                    </td>
                  </tr>
                `;
              }}).join("")}}
            </tbody>
          </table>
        </div>`;
      return;
    }}

    // Kanban View
    const cols = ["New", "Saved", "Applied", "Skip"];
    root.innerHTML = `<div class="kanban">${{cols.map(col => {{
      const colItems = items.filter(j => (statusMap[j.id] || "New") === col);
      return `
        <div class="kcol" data-col="${{col}}" ondragover="event.preventDefault()" ondrop="onDrop(event, '${{col}}')">
          <div class="kcol-head"><span>${{col}}</span><span>${{colItems.length}}</span></div>
          ${{colItems.map(j => `
            <div class="kcard" draggable="true" ondragstart="event.dataTransfer.setData('text/plain', '${{j.id}}')" onclick="openDrawer('${{j.id}}')">
              <div class="job-title">${{j.title}}</div>
              <div class="job-co">${{j.company}}</div>
              <div class="tag-row" style="margin-top:6px">
                ${{sourceBadge(j.source)}}
                <span class="tag">${{j.score}}/10 • ${{j.city}}</span>
              </div>
            </div>
          `).join("")}}
        </div>`;
    }}).join("")}}</div>`;
  }}

  function onDrop(e, newStatus) {{
    e.preventDefault();
    const jobId = e.dataTransfer.getData("text/plain");
    if (jobId) updateStatus(jobId, newStatus);
  }}

  function openDrawer(jobId) {{
    selectedJob = JOBS.find(j => j.id === jobId);
    if (!selectedJob) return;
    const st = statusMap[jobId] || "New";
    document.getElementById("dTitle").textContent = selectedJob.title;
    document.getElementById("dCo").textContent = selectedJob.company;
    document.getElementById("dMeta").innerHTML = `${{sourceBadge(selectedJob.source)}} <span>${{selectedJob.location}} • Posted ${{selectedJob.date}} • ${{selectedJob.id}}</span>`;
    document.getElementById("dStatus").value = st;
    document.getElementById("dHm").href = selectedJob.hm_link;
    document.getElementById("dApply").href = selectedJob.link;
    document.getElementById("dSummary").textContent = selectedJob.summary || "No summary available.";

    const hasTip = selectedJob.tip && selectedJob.tip !== "Skip";
    document.getElementById("dTipBox").style.display = hasTip ? "block" : "none";
    document.getElementById("dTip").textContent = selectedJob.tip;

    document.getElementById("dGapBox").style.display = selectedJob.gaps ? "block" : "none";
    document.getElementById("dGaps").textContent = selectedJob.gaps;

    const dm = `Hi [Name],\\n\\nI noticed the ${{selectedJob.title}} opening at ${{selectedJob.company}} and wanted to reach out directly. I'm a Chartered Accountant (May 2025) currently in FP&A at Infosys supporting a $2Bn+ portfolio (margin, RPP, DSO, and automated reporting workflows that cut turnaround time by 50%).\\n\\nWould love to connect if this aligns with what your team is looking for!\\n\\nBest,\\nRahul Lavti`;
    document.getElementById("dDm").value = dm;

    document.getElementById("backdrop").classList.add("open");
    document.getElementById("drawer").classList.add("open");
  }}

  function closeDrawer() {{
    document.getElementById("backdrop").classList.remove("open");
    document.getElementById("drawer").classList.remove("open");
  }}

  function copyDM() {{
    const txt = document.getElementById("dDm").value;
    navigator.clipboard.writeText(txt).then(() => {{
      const btn = document.getElementById("copyDmBtn");
      btn.textContent = "Copied!";
      setTimeout(() => btn.textContent = "Copy DM", 1400);
    }});
  }}

  function exportCSV() {{
    const items = getFiltered();
    const header = ["Job ID","Score","Tier","Title","Company","City","Source","Posted","Status","Apply Link"];
    const rows = items.map(j => [
      j.id, j.score, j.tier, j.title, j.company, j.city, j.source, j.date,
      statusMap[j.id] || "New", j.link
    ].map(v => `"${{String(v || "").replace(/"/g, '""')}}"`).join(","));
    const blob = new Blob([[header.join(","), ...rows].join("\\n")], {{ type: "text/csv;charset=utf-8;" }});
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = "fpa_jobs_export.csv";
    a.click();
  }}

  function renderAll() {{
    renderCharts();
    renderContent();
  }}

  document.getElementById("dStatus").addEventListener("change", (e) => {{
    if (selectedJob) updateStatus(selectedJob.id, e.target.value);
  }});
  ["search", "cityFilter", "sourceFilter", "sortBy"].forEach(id => {{
    document.getElementById(id).addEventListener("input", renderContent);
    document.getElementById(id).addEventListener("change", renderContent);
  }});
  document.querySelectorAll(".pill").forEach(btn => {{
    btn.addEventListener("click", () => {{
      document.querySelectorAll(".pill").forEach(b => b.classList.remove("active"));
      btn.classList.add("active");
      activeFilter = btn.dataset.filter;
      renderContent();
    }});
  }});
  document.querySelectorAll(".vbtn").forEach(btn => {{
    btn.addEventListener("click", () => {{
      document.querySelectorAll(".vbtn").forEach(b => b.classList.remove("active"));
      btn.classList.add("active");
      activeView = btn.dataset.view;
      renderContent();
    }});
  }});

  loadStatuses();
</script>
</body>
</html>
"""

    with open(OUTPUT_HTML, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"[✓] Generated Light Multi-Color dashboard {OUTPUT_HTML} ({len(records)} unique jobs, {dupes_removed} duplicates removed).")


if __name__ == "__main__":
    build_html_report()