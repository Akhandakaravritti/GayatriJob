#!/usr/bin/env python3
"""Static site generator for Gayatri Joshi's Remote Job Search Portal.

Reads Gayatri_Job_Tracker.xlsx and all *.md files in the repository root,
and generates a self-contained, interactive static site in ./dist/.
"""

from __future__ import annotations

import datetime
import html
import json
import re
import shutil
from pathlib import Path
from typing import Any

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
DIST = ROOT / "dist"
XLSX_PATH = ROOT / "Gayatri_Job_Tracker.xlsx"

MD_FILES = {
    "profile": ROOT / "Gayatri_CV_Profile_Summary.md",
    "skills": ROOT / "Skills_Gap_Analysis.md",
    "master_list": ROOT / "Remote_Jobs_Master_List.md",
    "freelance": ROOT / "Freelance_Opportunities_Tracker.md",
    "eu_certs": ROOT / "EU_Certifications_Tracker.md",
}

ASSET_FILES = [
    "me.jpeg",
    "Gayatri.pdf",
    "Gayatri_awe.pdf",
    "gayatri_blue.pdf",
    "Gayatri_Job_Tracker.xlsx",
]


def read_sheet_records(wb: openpyxl.Workbook, sheet_name: str) -> list[dict[str, Any]]:
    """Read an Excel worksheet into a list of dicts keyed by header row."""
    if sheet_name not in wb.sheetnames:
        return []
    ws = wb[sheet_name]
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []
    headers = [str(h).strip() if h is not None else f"Col{i}" for i, h in enumerate(rows[0], 1)]
    records: list[dict[str, Any]] = []
    for row in rows[1:]:
        if all(v is None or str(v).strip() == "" for v in row):
            continue
        rec = {}
        for h, v in zip(headers, row):
            rec[h] = "" if v is None else v
        records.append(rec)
    return records


def inline_md(text: str) -> str:
    """Convert inline markdown (links, bold, italic, code) to safe HTML."""
    escaped = html.escape(text, quote=False)
    # Inline code
    escaped = re.sub(r"`([^`]+)`", r"<code>\1</code>", escaped)
    # Links [label](url)
    escaped = re.sub(
        r"\[([^\]]+)\]\((https?://[^)]+)\)",
        r'<a href="\2" target="_blank" rel="noopener noreferrer">\1</a>',
        escaped,
    )
    # Bold **text**
    escaped = re.sub(r"\*\*([^*]+)\*\*", r"<strong>\1</strong>", escaped)
    # Italic *text*
    escaped = re.sub(r"(?<!\*)\*([^*]+)\*(?!\*)", r"<em>\1</em>", escaped)
    return escaped


def md_to_html(md_text: str) -> str:
    """Convert GitHub-flavored Markdown (headings, tables, lists, alerts) to HTML."""
    lines = md_text.splitlines()
    out: list[str] = []
    i = 0
    n = len(lines)

    while i < n:
        line = lines[i]
        stripped = line.strip()

        if not stripped:
            i += 1
            continue

        # Horizontal rule
        if re.match(r"^-{3,}$", stripped):
            out.append("<hr>")
            i += 1
            continue

        # Headings
        m_head = re.match(r"^(#{1,6})\s+(.*)$", stripped)
        if m_head:
            level = len(m_head.group(1))
            out.append(f"<h{level}>{inline_md(m_head.group(2))}</h{level}>")
            i += 1
            continue

        # Blockquote / Alert
        if stripped.startswith(">"):
            bq_lines = []
            while i < n and lines[i].strip().startswith(">"):
                bq_lines.append(lines[i].strip().lstrip(">").strip())
                i += 1
            joined = "<br>".join(inline_md(l) for l in bq_lines if l)
            out.append(f"<blockquote>{joined}</blockquote>")
            continue

        # Markdown table
        if "|" in stripped and i + 1 < n and re.match(r"^\|?[\s:\-|]+\|?$", lines[i + 1].strip()):
            header_cells = [c.strip() for c in stripped.strip("|").split("|")]
            i += 2  # skip header and separator
            body_rows = []
            while i < n and "|" in lines[i] and lines[i].strip():
                row_cells = [c.strip() for c in lines[i].strip().strip("|").split("|")]
                body_rows.append(row_cells)
                i += 1
            table_html = ['<div class="table-wrap"><table><thead><tr>']
            for h in header_cells:
                table_html.append(f"<th>{inline_md(h)}</th>")
            table_html.append("</tr></thead><tbody>")
            for r in body_rows:
                table_html.append("<tr>")
                for idx in range(len(header_cells)):
                    val = r[idx] if idx < len(r) else ""
                    table_html.append(f"<td>{inline_md(val)}</td>")
                table_html.append("</tr>")
            table_html.append("</tbody></table></div>")
            out.append("".join(table_html))
            continue

        # Unordered list
        if re.match(r"^[-*]\s+", stripped):
            items = []
            while i < n and re.match(r"^[-*]\s+", lines[i].strip()):
                items.append(re.sub(r"^[-*]\s+", "", lines[i].strip()))
                i += 1
            out.append("<ul>" + "".join(f"<li>{inline_md(it)}</li>" for it in items) + "</ul>")
            continue

        # Ordered list
        if re.match(r"^\d+\.\s+", stripped):
            items = []
            while i < n and re.match(r"^\d+\.\s+", lines[i].strip()):
                items.append(re.sub(r"^\d+\.\s+", "", lines[i].strip()))
                i += 1
            out.append("<ol>" + "".join(f"<li>{inline_md(it)}</li>" for it in items) + "</ol>")
            continue

        # Paragraph
        para_lines = []
        while (
            i < n
            and lines[i].strip()
            and not lines[i].strip().startswith("#")
            and not lines[i].strip().startswith(">")
            and not re.match(r"^[-*]\s+", lines[i].strip())
            and not re.match(r"^\d+\.\s+", lines[i].strip())
            and not re.match(r"^-{3,}$", lines[i].strip())
        ):
            para_lines.append(lines[i].strip())
            i += 1
        out.append(f"<p>{' '.join(inline_md(p) for p in para_lines)}</p>")

    return "\n".join(out)


def load_data() -> dict[str, Any]:
    """Load structured data from Excel and Markdown files."""
    wb = openpyxl.load_workbook(XLSX_PATH, data_only=True)
    jobs = read_sheet_records(wb, "Master Job List")
    categories = read_sheet_records(wb, "Category Summary")
    certifications = read_sheet_records(wb, "Certification Tracker")
    freelance = read_sheet_records(wb, "Freelance Opportunities")
    timezones = read_sheet_records(wb, "Time Zone Guide")

    md_html = {}
    for key, path in MD_FILES.items():
        if path.exists():
            md_html[key] = md_to_html(path.read_text(encoding="utf-8"))
        else:
            md_html[key] = "<p>Source markdown file not found.</p>"

    return {
        "generated_at": datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%d %H:%M UTC"),
        "jobs": jobs,
        "categories": categories,
        "certifications": certifications,
        "freelance": freelance,
        "timezones": timezones,
        "md_html": md_html,
    }


HTML_TEMPLATE = """<!DOCTYPE html>
<html lang="en" data-theme="light">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Gayatri Joshi — Remote CA & Tax Job Search Portal</title>
  <style>
    :root {
      --bg: #f4f6fb;
      --surface: #ffffff;
      --surface-alt: #f8fafc;
      --text: #0f172a;
      --muted: #475569;
      --border: #e2e8f0;
      --primary: #1e40af;
      --primary-light: #dbeafe;
      --accent: #0f766e;
      --accent-light: #ccfbf1;
      --warn: #b45309;
      --warn-light: #fef3c7;
      --danger: #b91c1c;
      --danger-light: #fee2e2;
      --shadow: 0 4px 16px rgba(15, 23, 42, 0.06);
    }
    [data-theme="dark"] {
      --bg: #0b1120;
      --surface: #111827;
      --surface-alt: #1e293b;
      --text: #f1f5f9;
      --muted: #94a3b8;
      --border: #334155;
      --primary: #60a5fa;
      --primary-light: #1e3a8a;
      --accent: #2dd4bf;
      --accent-light: #134e4a;
      --warn: #fbbf24;
      --warn-light: #451a03;
      --danger: #f87171;
      --danger-light: #450a0a;
      --shadow: 0 4px 16px rgba(0, 0, 0, 0.4);
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Inter, sans-serif;
      background: var(--bg);
      color: var(--text);
      line-height: 1.55;
    }
    a { color: var(--primary); text-decoration: none; }
    a:hover { text-decoration: underline; }
    .container { max-width: 1380px; margin: 0 auto; padding: 20px; }

    /* Hero Header */
    .hero {
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: 16px;
      padding: 24px;
      box-shadow: var(--shadow);
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 20px;
      margin-bottom: 20px;
    }
    .hero-left { display: flex; align-items: center; gap: 18px; flex: 1; min-width: 280px; }
    .avatar {
      width: 76px; height: 76px; border-radius: 50%; object-fit: cover;
      border: 3px solid var(--primary); flex-shrink: 0;
    }
    .hero h1 { margin: 0 0 4px; font-size: 1.55rem; }
    .hero p { margin: 0; color: var(--muted); font-size: 0.95rem; }
    .hero-actions { display: flex; flex-wrap: wrap; gap: 10px; align-items: center; }
    .btn {
      display: inline-flex; align-items: center; gap: 6px;
      padding: 8px 14px; border-radius: 8px; font-size: 0.875rem; font-weight: 600;
      border: 1px solid var(--border); background: var(--surface-alt); color: var(--text);
      cursor: pointer; transition: all 0.15s ease;
    }
    .btn:hover { border-color: var(--primary); text-decoration: none; }
    .btn-primary { background: var(--primary); color: #fff; border-color: var(--primary); }
    .btn-primary:hover { opacity: 0.92; }

    /* Stats Grid */
    .stats {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(180px, 1fr));
      gap: 14px;
      margin-bottom: 20px;
    }
    .stat-card {
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: 12px;
      padding: 16px 18px;
      box-shadow: var(--shadow);
    }
    .stat-label { font-size: 0.8rem; color: var(--muted); text-transform: uppercase; letter-spacing: 0.04em; }
    .stat-value { font-size: 1.6rem; font-weight: 700; margin-top: 4px; color: var(--primary); }

    /* Tabs */
    .tabs {
      display: flex; flex-wrap: wrap; gap: 8px;
      margin-bottom: 18px;
      border-bottom: 1px solid var(--border);
      padding-bottom: 10px;
    }
    .tab-btn {
      padding: 9px 16px; border-radius: 8px; border: 1px solid transparent;
      background: transparent; color: var(--muted); font-weight: 600; font-size: 0.92rem;
      cursor: pointer;
    }
    .tab-btn.active {
      background: var(--primary); color: #fff;
    }
    .tab-btn:hover:not(.active) { background: var(--surface); color: var(--text); border-color: var(--border); }
    .tab-panel { display: none; }
    .tab-panel.active { display: block; }

    /* Card */
    .card {
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: 14px;
      padding: 20px;
      box-shadow: var(--shadow);
      margin-bottom: 20px;
    }

    /* Filters */
    .filters {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(180px, 1fr));
      gap: 12px;
      margin-bottom: 16px;
    }
    .filters input, .filters select {
      width: 100%; padding: 9px 12px; border-radius: 8px;
      border: 1px solid var(--border); background: var(--surface-alt); color: var(--text);
      font-size: 0.9rem;
    }

    /* Tables */
    .table-wrap { overflow-x: auto; border-radius: 10px; border: 1px solid var(--border); }
    table { width: 100%; border-collapse: collapse; font-size: 0.88rem; }
    th, td { padding: 10px 12px; text-align: left; border-bottom: 1px solid var(--border); vertical-align: top; }
    th {
      background: var(--surface-alt); font-weight: 700; position: sticky; top: 0;
      white-space: nowrap; cursor: pointer; user-select: none;
    }
    tr:hover td { background: var(--surface-alt); }

    /* Badges */
    .badge {
      display: inline-block; padding: 2px 8px; border-radius: 999px;
      font-size: 0.76rem; font-weight: 600; white-space: nowrap;
    }
    .badge-easy { background: var(--accent-light); color: var(--accent); }
    .badge-med { background: var(--warn-light); color: var(--warn); }
    .badge-hard { background: var(--danger-light); color: var(--danger); }
    .badge-cat { background: var(--primary-light); color: var(--primary); }

    /* Status select */
    .status-select {
      padding: 4px 8px; border-radius: 6px; border: 1px solid var(--border);
      background: var(--surface); color: var(--text); font-size: 0.82rem;
    }

    /* Bar chart */
    .bar-row { display: flex; align-items: center; gap: 12px; margin-bottom: 10px; }
    .bar-label { width: 170px; font-size: 0.88rem; font-weight: 600; flex-shrink: 0; }
    .bar-track { flex: 1; background: var(--surface-alt); border-radius: 999px; height: 22px; overflow: hidden; border: 1px solid var(--border); }
    .bar-fill { height: 100%; background: var(--primary); color: #fff; font-size: 0.78rem; font-weight: 700; display: flex; align-items: center; justify-content: flex-end; padding-right: 8px; border-radius: 999px; }

    /* Markdown content */
    .md-body h1, .md-body h2, .md-body h3 { margin-top: 1.2em; }
    .md-body blockquote {
      margin: 12px 0; padding: 12px 16px; border-left: 4px solid var(--primary);
      background: var(--surface-alt); border-radius: 0 8px 8px 0;
    }
    .md-body code { background: var(--surface-alt); padding: 2px 6px; border-radius: 4px; font-size: 0.85em; }

    footer { text-align: center; color: var(--muted); font-size: 0.82rem; padding: 20px 0; }
  </style>
</head>
<body>
  <div class="container">
    <header class="hero">
      <div class="hero-left">
        <img src="me.jpeg" alt="Gayatri Joshi" class="avatar" onerror="this.style.display='none'" />
        <div>
          <h1>Gayatri Joshi — Remote CA & Tax Job Portal</h1>
          <p>CA Final Pursuing • 5+ Yrs Direct Tax, Advisory & Audit • Target: ₹20+ LPA • 4+ hrs IST Overlap</p>
        </div>
      </div>
      <div class="hero-actions">
        <a class="btn btn-primary" href="Gayatri_Job_Tracker.xlsx" download>📊 Download Excel Tracker</a>
        <a class="btn" href="Gayatri.pdf" target="_blank">📄 CV (Standard)</a>
        <a class="btn" href="Gayatri_awe.pdf" target="_blank">📄 CV (Modern)</a>
        <a class="btn" href="gayatri_blue.pdf" target="_blank">📄 CV (Blue)</a>
        <button class="btn" id="themeToggle" type="button">🌓 Theme</button>
      </div>
    </header>

    <section class="stats" id="statsGrid"></section>

    <nav class="tabs" role="tablist">
      <button class="tab-btn active" data-tab="jobs">💼 Jobs Explorer</button>
      <button class="tab-btn" data-tab="freelance">🚀 Freelance & Software</button>
      <button class="tab-btn" data-tab="eucerts">🇪🇺 EU Certs & AML</button>
      <button class="tab-btn" data-tab="categories">📊 Categories & Salary</button>
      <button class="tab-btn" data-tab="skills">🎓 Skills & Certifications</button>
      <button class="tab-btn" data-tab="profile">👤 CV & Profile</button>
      <button class="tab-btn" data-tab="timezones">🕐 Time Zone Guide</button>
      <button class="tab-btn" data-tab="mastermd">📋 Master List (MD)</button>
    </nav>

    <!-- Tab 1: Jobs Explorer -->
    <section class="tab-panel active" id="tab-jobs">
      <div class="card">
        <div class="filters">
          <input type="text" id="searchInput" placeholder="Search title, company, skills..." />
          <select id="catFilter"><option value="">All Categories</option></select>
          <select id="diffFilter"><option value="">All Difficulties</option></select>
          <select id="remoteFilter"><option value="">All Remote Types</option></select>
          <select id="statusFilter">
            <option value="">All My Statuses</option>
            <option value="Not Applied">Not Applied</option>
            <option value="Applied">Applied</option>
            <option value="Interviewing">Interviewing</option>
            <option value="Offer">Offer</option>
            <option value="Rejected">Rejected</option>
          </select>
          <button class="btn" id="exportCsvBtn" type="button">⬇️ Export My Progress CSV</button>
        </div>
        <p id="resultCount" style="margin:0 0 10px; color: var(--muted); font-size: 0.88rem;"></p>
        <div class="table-wrap" style="max-height: 70vh;">
          <table id="jobsTable">
            <thead>
              <tr>
                <th data-sort="S.No">#</th>
                <th data-sort="Job Title">Job Title</th>
                <th data-sort="Company">Company</th>
                <th data-sort="Category">Category</th>
                <th data-sort="Salary Range (LPA)">Salary (LPA)</th>
                <th data-sort="IST Overlap (hrs)">IST Overlap</th>
                <th data-sort="Skill Match %">Match</th>
                <th data-sort="Difficulty to Get">Difficulty</th>
                <th>Skills to Learn</th>
                <th>My Status</th>
                <th>Apply</th>
              </tr>
            </thead>
            <tbody></tbody>
          </table>
        </div>
      </div>
    </section>

    <!-- Tab 2: Categories -->
    <section class="tab-panel" id="tab-categories">
      <div class="card">
        <h2>Jobs Distribution by Category</h2>
        <div id="catBars"></div>
      </div>
      <div class="card">
        <h2>Category Breakdown</h2>
        <div class="table-wrap" id="catTableWrap"></div>
      </div>
    </section>

    <!-- Tab 3: Skills & Certs -->
    <section class="tab-panel" id="tab-skills">
      <div class="card">
        <h2>Certification ROI Tracker</h2>
        <div class="table-wrap" id="certTableWrap"></div>
      </div>
      <div class="card md-body" id="skillsMd"></div>
    </section>

    <!-- Tab 4: Profile -->
    <section class="tab-panel" id="tab-profile">
      <div class="card md-body" id="profileMd"></div>
    </section>

    <!-- Tab 5: Timezones -->
    <section class="tab-panel" id="tab-timezones">
      <div class="card">
        <h2>IST Time Zone Overlap Guide (Min 4 Hours Required)</h2>
        <div class="table-wrap" id="tzTableWrap"></div>
      </div>
    </section>

    <!-- Tab: Freelance & Software -->
    <section class="tab-panel" id="tab-freelance">
      <div class="card">
        <h2>Freelance Platforms, Software Partners & QA Opportunities</h2>
        <div class="table-wrap" id="freelanceTableWrap"></div>
      </div>
      <div class="card md-body" id="freelanceMd"></div>
    </section>

    <!-- Tab: EU Certs & AML -->
    <section class="tab-panel" id="tab-eucerts">
      <div class="card">
        <h2>EU, AML & Accounting Certifications (Cost, Duration & Links)</h2>
        <div class="table-wrap" id="euCertTableWrap"></div>
      </div>
      <div class="card md-body" id="euCertsMd"></div>
    </section>

    <!-- Tab 6: Master List MD -->
    <section class="tab-panel" id="tab-mastermd">
      <div class="card md-body" id="masterMd"></div>
    </section>

    <footer>
      Auto-generated from <code>Gayatri_Job_Tracker.xlsx</code> & Markdown files • Last built: <span id="builtAt"></span>
    </footer>
  </div>

  <script id="site-data" type="application/json">__SITE_DATA_JSON__</script>
  <script>
    const DATA = JSON.parse(document.getElementById("site-data").textContent);
    document.getElementById("builtAt").textContent = DATA.generated_at;

    // Theme toggle
    const savedTheme = localStorage.getItem("gj_theme") || "light";
    document.documentElement.setAttribute("data-theme", savedTheme);
    document.getElementById("themeToggle").addEventListener("click", () => {
      const next = document.documentElement.getAttribute("data-theme") === "dark" ? "light" : "dark";
      document.documentElement.setAttribute("data-theme", next);
      localStorage.setItem("gj_theme", next);
    });

    // Tabs
    document.querySelectorAll(".tab-btn").forEach(btn => {
      btn.addEventListener("click", () => {
        document.querySelectorAll(".tab-btn").forEach(b => b.classList.remove("active"));
        document.querySelectorAll(".tab-panel").forEach(p => p.classList.remove("active"));
        btn.classList.add("active");
        document.getElementById("tab-" + btn.dataset.tab).classList.add("active");
      });
    });

    // LocalStorage job status
    const STATUS_KEY = "gj_job_statuses_v1";
    let userStatuses = JSON.parse(localStorage.getItem(STATUS_KEY) || "{}");
    function getStatus(sno) { return userStatuses[sno] || "Not Applied"; }
    function setStatus(sno, val) {
      userStatuses[sno] = val;
      localStorage.setItem(STATUS_KEY, JSON.stringify(userStatuses));
      renderStats();
    }

    function renderStats() {
      const total = DATA.jobs.length;
      const applied = DATA.jobs.filter(j => getStatus(j["S.No"]) !== "Not Applied").length;
      const highMatch = DATA.jobs.filter(j => parseInt(String(j["Skill Match %"]).replace("%","")) >= 75).length;
      const fullyRemote = DATA.jobs.filter(j => String(j["Remote Type"]).toLowerCase().includes("fully remote")).length;
      document.getElementById("statsGrid").innerHTML = `
        <div class="stat-card"><div class="stat-label">Total Curated Jobs</div><div class="stat-value">${total}</div></div>
        <div class="stat-card"><div class="stat-label">Categories</div><div class="stat-value">${DATA.categories.length}</div></div>
        <div class="stat-card"><div class="stat-label">75%+ Skill Match</div><div class="stat-value">${highMatch}</div></div>
        <div class="stat-card"><div class="stat-label">Fully Remote</div><div class="stat-value">${fullyRemote}</div></div>
        <div class="stat-card"><div class="stat-label">My Applied / Active</div><div class="stat-value">${applied}</div></div>
      `;
    }

    function diffBadge(val) {
      const v = String(val || "").toLowerCase();
      if (v.includes("easy") && !v.includes("med")) return `<span class="badge badge-easy">${val}</span>`;
      if (v.includes("hard") && !v.includes("med")) return `<span class="badge badge-hard">${val}</span>`;
      return `<span class="badge badge-med">${val}</span>`;
    }

    function escapeHtml(s) {
      return String(s ?? "").replace(/[&<>"']/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
    }

    function formatApplyLink(link, platform) {
      const s = String(link || "");
      if (s.startsWith("http")) {
        const firstUrl = s.split(" ")[0];
        return `<a class="btn btn-primary" style="padding:4px 10px;font-size:0.78rem;" href="${escapeHtml(firstUrl)}" target="_blank" rel="noopener noreferrer">Apply ↗</a>`;
      }
      return `<span style="color:var(--muted);font-size:0.8rem;">${escapeHtml(s)}</span>`;
    }

    // Populate filters
    const cats = [...new Set(DATA.jobs.map(j => j["Category"]).filter(Boolean))];
    const diffs = [...new Set(DATA.jobs.map(j => j["Difficulty to Get"]).filter(Boolean))];
    const remotes = [...new Set(DATA.jobs.map(j => j["Remote Type"]).filter(Boolean))];
    cats.forEach(c => document.getElementById("catFilter").add(new Option(c, c)));
    diffs.forEach(d => document.getElementById("diffFilter").add(new Option(d, d)));
    remotes.forEach(r => document.getElementById("remoteFilter").add(new Option(r, r)));

    let sortCol = "S.No";
    let sortAsc = true;

    function renderJobs() {
      const q = document.getElementById("searchInput").value.trim().toLowerCase();
      const cat = document.getElementById("catFilter").value;
      const diff = document.getElementById("diffFilter").value;
      const rem = document.getElementById("remoteFilter").value;
      const st = document.getElementById("statusFilter").value;

      let rows = DATA.jobs.filter(j => {
        if (cat && j["Category"] !== cat) return false;
        if (diff && j["Difficulty to Get"] !== diff) return false;
        if (rem && j["Remote Type"] !== rem) return false;
        if (st && getStatus(j["S.No"]) !== st) return false;
        if (q) {
          const hay = Object.values(j).join(" ").toLowerCase();
          if (!hay.includes(q)) return false;
        }
        return true;
      });

      rows.sort((a, b) => {
        let va = a[sortCol], vb = b[sortCol];
        if (sortCol === "S.No") { va = Number(va); vb = Number(vb); }
        else if (sortCol === "Skill Match %") { va = parseInt(String(va)) || 0; vb = parseInt(String(vb)) || 0; }
        else { va = String(va).toLowerCase(); vb = String(vb).toLowerCase(); }
        if (va < vb) return sortAsc ? -1 : 1;
        if (va > vb) return sortAsc ? 1 : -1;
        return 0;
      });

      document.getElementById("resultCount").textContent = `Showing ${rows.length} of ${DATA.jobs.length} jobs`;
      const tbody = document.querySelector("#jobsTable tbody");
      tbody.innerHTML = rows.map(j => {
        const sno = j["S.No"];
        const curSt = getStatus(sno);
        return `<tr>
          <td>${escapeHtml(sno)}</td>
          <td><strong>${escapeHtml(j["Job Title"])}</strong><br><small style="color:var(--muted)">${escapeHtml(j["Remote Type"])} • TAT: ${escapeHtml(j["TAT After Apply"])}</small></td>
          <td>${escapeHtml(j["Company"])}<br><small style="color:var(--muted)">${escapeHtml(j["Location/Region"])}</small></td>
          <td><span class="badge badge-cat">${escapeHtml(j["Category"])}</span></td>
          <td><strong>₹${escapeHtml(j["Salary Range (LPA)"])}</strong><br><small style="color:var(--muted)">$${escapeHtml(j["USD Equiv."])}</small></td>
          <td>${escapeHtml(j["IST Overlap (hrs)"])}</td>
          <td><strong>${escapeHtml(j["Skill Match %"])}</strong></td>
          <td>${diffBadge(j["Difficulty to Get"])}</td>
          <td style="min-width:180px;">${escapeHtml(j["Skills to Learn"])}</td>
          <td>
            <select class="status-select" onchange="setStatus('${sno}', this.value)">
              ${["Not Applied","Applied","Interviewing","Offer","Rejected"].map(o => `<option value="${o}" ${o===curSt?"selected":""}>${o}</option>`).join("")}
            </select>
          </td>
          <td>${formatApplyLink(j["Apply Link"], j["Platform"])}</td>
        </tr>`;
      }).join("");
    }

    document.querySelectorAll("#jobsTable th[data-sort]").forEach(th => {
      th.addEventListener("click", () => {
        const col = th.dataset.sort;
        if (sortCol === col) sortAsc = !sortAsc;
        else { sortCol = col; sortAsc = true; }
        renderJobs();
      });
    });

    ["searchInput","catFilter","diffFilter","remoteFilter","statusFilter"].forEach(id => {
      document.getElementById(id).addEventListener("input", renderJobs);
      document.getElementById(id).addEventListener("change", renderJobs);
    });

    document.getElementById("exportCsvBtn").addEventListener("click", () => {
      const headers = ["S.No","Job Title","Company","Category","Salary Range (LPA)","My Status","Apply Link"];
      const lines = [headers.join(",")];
      DATA.jobs.forEach(j => {
        const row = [j["S.No"], j["Job Title"], j["Company"], j["Category"], j["Salary Range (LPA)"], getStatus(j["S.No"]), j["Apply Link"]];
        lines.push(row.map(v => `"${String(v ?? "").replace(/"/g,'""')}"`).join(","));
      });
      const blob = new Blob([lines.join("\\n")], {type: "text/csv"});
      const a = document.createElement("a");
      a.href = URL.createObjectURL(blob);
      a.download = "Gayatri_Job_Progress.csv";
      a.click();
    });

    function formatCellValue(v) {
      const s = String(v ?? "");
      if (/^https?:\/\/\S+$/i.test(s.trim())) {
        const u = escapeHtml(s.trim());
        return `<a class="btn" style="padding:4px 9px;font-size:0.78rem;" href="${u}" target="_blank" rel="noopener noreferrer">Open ↗</a>`;
      }
      return escapeHtml(s);
    }

    function buildGenericTable(records) {
      if (!records.length) return "<p>No records found.</p>";
      const cols = Object.keys(records[0]);
      return `<table><thead><tr>${cols.map(c => `<th>${escapeHtml(c)}</th>`).join("")}</tr></thead><tbody>` +
        records.map(r => `<tr>${cols.map(c => `<td>${formatCellValue(r[c])}</td>`).join("")}</tr>`).join("") +
        `</tbody></table>`;
    }

    // Category bars
    const maxJobs = Math.max(...DATA.categories.map(c => Number(c["Total Jobs"]) || 0), 1);
    document.getElementById("catBars").innerHTML = DATA.categories.map(c => {
      const cnt = Number(c["Total Jobs"]) || 0;
      const pct = Math.round((cnt / maxJobs) * 100);
      return `<div class="bar-row">
        <div class="bar-label">${escapeHtml(c["Category"])}</div>
        <div class="bar-track"><div class="bar-fill" style="width:${pct}%">${cnt}</div></div>
      </div>`;
    }).join("");

    document.getElementById("catTableWrap").innerHTML = buildGenericTable(DATA.categories);
    document.getElementById("certTableWrap").innerHTML = buildGenericTable(DATA.certifications);
    document.getElementById("euCertTableWrap").innerHTML = buildGenericTable(DATA.certifications);
    document.getElementById("freelanceTableWrap").innerHTML = buildGenericTable(DATA.freelance || []);
    document.getElementById("tzTableWrap").innerHTML = buildGenericTable(DATA.timezones);

    document.getElementById("skillsMd").innerHTML = DATA.md_html.skills;
    document.getElementById("profileMd").innerHTML = DATA.md_html.profile;
    document.getElementById("masterMd").innerHTML = DATA.md_html.master_list;
    document.getElementById("freelanceMd").innerHTML = DATA.md_html.freelance || "";
    document.getElementById("euCertsMd").innerHTML = DATA.md_html.eu_certs || "";

    renderStats();
    renderJobs();
  </script>
</body>
</html>
"""


def build() -> None:
    """Build the static site into ./dist/."""
    if DIST.exists():
        shutil.rmtree(DIST)
    DIST.mkdir(parents=True, exist_ok=True)

    data = load_data()
    data_json = json.dumps(data, ensure_ascii=False)
    (DIST / "data.json").write_text(data_json, encoding="utf-8")

    # Escape </script> if it appears in JSON
    safe_json = data_json.replace("</script>", "<\\/script>")
    html_out = HTML_TEMPLATE.replace("__SITE_DATA_JSON__", safe_json)
    (DIST / "index.html").write_text(html_out, encoding="utf-8")

    for filename in ASSET_FILES:
        src = ROOT / filename
        if src.exists():
            shutil.copy2(src, DIST / filename)

    print(f"Built static site in {DIST} ({len(data['jobs'])} jobs, {len(data['categories'])} categories)")


if __name__ == "__main__":
    build()
