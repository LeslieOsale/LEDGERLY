"""
Ledgerly — statement processing and reporting backend.
"""

import html
import logging
import os
import re
import shutil
import tempfile
import uuid
from collections import defaultdict
from datetime import datetime
from decimal import Decimal, InvalidOperation

import pdfplumber
from cachetools import TTLCache
from fastapi import FastAPI, HTTPException, UploadFile
from fastapi.responses import FileResponse, HTMLResponse, RedirectResponse
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from starlette.concurrency import run_in_threadpool

MAX_UPLOAD_BYTES = 20 * 1024 * 1024
JOB_TTL_SECONDS = 15 * 60
LOGO_URL = (
    "https://res.cloudinary.com/zjd5apys/image/upload/"
    "f_auto,q_auto,w_200/v1792681812/Ledgerly_Green_Finance_Logo.png"
)

app = FastAPI(title="Ledgerly")
logger = logging.getLogger("ledgerly.processing")
_jobs: TTLCache = TTLCache(maxsize=1000, ttl=JOB_TTL_SECONDS)
_workdirs: dict[str, str] = {}


def _cleanup_expired_workdirs():
    for job_id, workdir in list(_workdirs.items()):
        if _jobs.get(job_id) is None:
            shutil.rmtree(workdir, ignore_errors=True)
            _workdirs.pop(job_id, None)

BASE_HTML = """<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<meta name="theme-color" content="#0f5132">
<title>Ledgerly — {title}</title>
<style>
  :root {{
    --green:#0f5132; --green-2:#146c43; --green-3:#1f8a5b;
    --green-lite:#e7f2ec; --green-tint:#f4faf6;
    --ink:#12211a; --ink-2:#2c4034; --muted:#5d6f65;
    --line:#dbe7e0; --line-2:#c9d9d0; --red:#b3261e; --red-bg:#fdecea;
    --amber:#a15c00; --amber-bg:#fdf1de; --blue:#1a4b8f; --blue-bg:#e8effa;
    --bg:#f6f9f7; --card:#ffffff; --radius:14px; --radius-sm:10px;
    --shadow:0 1px 2px rgba(16,40,28,.04), 0 8px 24px -12px rgba(16,40,28,.12);
  }}
  * {{ box-sizing:border-box; }}
    body {{ margin:0; font-family:ui-sans-serif,system-ui,-apple-system,"Segoe UI",sans-serif; color:var(--ink); background:radial-gradient(1200px 400px at 50% -200px,#e9f4ee 0%,transparent 60%),var(--bg); line-height:1.55; isolation:isolate; }}
    body::after {{ content:""; position:fixed; inset:0; z-index:-1; pointer-events:none; background:url("https://res.cloudinary.com/zjd5apys/image/upload/v1792696508/Minimalist_Analytics_Workspace_Dashboard.png") center / cover no-repeat; opacity:.3; }}
  a {{ color:var(--green-2); text-decoration:none; }}
  .site-header {{ position:sticky; top:0; z-index:20; background:rgba(255,255,255,.86); backdrop-filter:saturate(140%) blur(10px); border-bottom:1px solid var(--line); }}
  .header-inner {{ max-width:1080px; margin:0 auto; padding:12px 20px; display:flex; align-items:center; gap:14px; }}
    .menu-toggle {{ display:grid; place-items:center; width:42px; height:42px; border:1px solid var(--line-2); border-radius:9px; background:#fff; color:var(--green); cursor:pointer; }}
    .menu-toggle svg {{ width:20px; height:20px; }}
  .brand {{ display:flex; align-items:center; gap:10px; color:var(--ink); text-decoration:none; }}
  .brand img {{ height:34px; width:auto; display:block; }}
  .brand .name {{ font-family:"Iowan Old Style","Palatino Linotype",Palatino,Georgia,serif; font-size:22px; font-weight:700; }}
  .brand .tag {{ color:var(--muted); font-size:13px; margin-left:6px; padding-left:10px; border-left:1px solid var(--line); }}
    .app-sidebar {{ position:fixed; z-index:15; top:60px; bottom:0; left:0; width:224px; padding:26px 16px 18px; background:#fff; border-right:1px solid var(--line); display:flex; flex-direction:column; transform:translateX(-100%); transition:transform .2s ease,box-shadow .2s ease; box-shadow:none; }}
    body.menu-open .app-sidebar {{ transform:translateX(0); box-shadow:var(--shadow); }}
    body.menu-open::before {{ content:""; position:fixed; z-index:14; inset:60px 0 0; background:rgba(12,24,17,.28); }}
    .side-nav {{ display:grid; gap:6px; }}
    .side-nav a {{ display:flex; align-items:center; gap:12px; min-height:44px; padding:10px 12px; color:var(--ink-2); border-radius:8px; font-weight:600; }}
    .side-nav a:hover, .side-nav a[aria-current="page"] {{ background:var(--green-lite); color:var(--green); }}
    .side-nav svg {{ width:19px; height:19px; flex:none; }}
    .sidebar-credit {{ margin-top:auto; padding:18px 12px 4px; border-top:1px solid var(--line); color:var(--muted); font-size:12px; line-height:1.5; }}
    main {{ max-width:1080px; margin:0 auto; padding:40px 28px 80px; }}
  h1,h2,h3 {{ margin:0 0 10px; font-family:"Iowan Old Style","Palatino Linotype",Palatino,Georgia,serif; letter-spacing:-.02em; }}
  h1 {{ font-size:clamp(28px,4vw,42px); }}
  h2 {{ font-size:clamp(20px,2.3vw,26px); margin-top:28px; }}
  .lead {{ max-width:62ch; color:var(--ink-2); font-size:clamp(15px,1.8vw,18px); margin:0 0 24px; }}
  .muted {{ color:var(--muted); font-size:14px; }}
  .card {{ background:#fff; border:1px solid var(--line); border-radius:14px; padding:24px; box-shadow:var(--shadow); }}
  .btn {{ display:inline-flex; align-items:center; justify-content:center; gap:8px; background:var(--green); color:#fff; border:0; border-radius:11px; padding:12px 20px; font-size:15px; font-weight:600; cursor:pointer; min-height:46px; text-decoration:none; box-shadow:0 1px 0 rgba(0,0,0,.04),0 6px 16px -8px rgba(15,81,50,.5); }}
  .btn.secondary {{ background:#fff; color:var(--green); border:1px solid var(--line-2); box-shadow:none; }}
  .btn-row {{ display:flex; gap:10px; flex-wrap:wrap; margin-top:14px; }}
  .drop {{ display:flex; flex-direction:column; align-items:center; justify-content:center; gap:8px; border:2px dashed var(--green-3); border-radius:14px; padding:42px 22px; background:var(--green-tint); text-align:center; cursor:pointer; min-height:180px; transition:all .2s ease; }}
  .drop.dragover {{ background:#d8efe0; border-color:var(--green); box-shadow:inset 0 0 0 1px rgba(20,108,67,.18); }}
  .drop strong {{ color:var(--green); font-size:16px; line-height:1.35; }}
  .drop .hint {{ color:var(--muted); font-size:13px; }}
  #filename {{ margin-top:2px; font-family:ui-monospace,monospace; font-size:13px; color:var(--ink-2); word-break:break-all; }}
  .btn:disabled {{ opacity:.6; cursor:not-allowed; box-shadow:none; }}
  .err {{ margin-top:10px; color:var(--red); font-size:14px; }}
  .kpis {{ display:grid; grid-template-columns:repeat(auto-fit,minmax(180px,1fr)); gap:14px; margin:18px 0 6px; }}
  .kpi {{ background:#fff; border:1px solid var(--line); border-radius:12px; padding:16px 18px; box-shadow:var(--shadow); }}
  .kpi .k-label {{ color:var(--muted); font-size:12px; text-transform:uppercase; letter-spacing:.06em; font-weight:700; }}
  .kpi .k-value {{ font-family:ui-monospace,monospace; font-size:20px; font-weight:600; margin-top:6px; }}
  .kpi .k-sub {{ color:var(--muted); font-size:12.5px; margin-top:4px; }}
  .table-wrap {{ overflow-x:auto; border:1px solid var(--line); border-radius:14px; background:#fff; box-shadow:var(--shadow); }}
  table {{ width:100%; border-collapse:collapse; min-width:820px; font-size:14px; }}
  thead th {{ text-align:left; padding:12px 14px; background:var(--green-lite); color:var(--ink); font-weight:700; border-bottom:1px solid var(--line); white-space:nowrap; }}
  tbody td {{ padding:12px 14px; border-bottom:1px solid var(--line); vertical-align:middle; }}
  tbody tr:hover td {{ background:#fbfdfc; }}
  .num {{ text-align:right; font-family:ui-monospace,monospace; white-space:nowrap; }}
  .subtle {{ color:var(--muted); font-size:12px; }}
  input, select {{ width:100%; border:1px solid var(--line-2); border-radius:8px; padding:8px 10px; font:inherit; background:#fff; color:var(--ink); }}
  .badge {{ display:inline-block; padding:3px 9px; border-radius:999px; font-size:11px; font-weight:700; letter-spacing:.02em; text-transform:uppercase; }}
  .badge.blocking {{ background:var(--red-bg); color:var(--red); }}
  .badge.warning {{ background:var(--amber-bg); color:var(--amber); }}
  .badge.info {{ background:var(--blue-bg); color:var(--blue); }}
  .notice {{ background:var(--green-tint); border:1px solid var(--line); border-radius:12px; padding:12px 14px; color:var(--ink-2); }}
    .transaction-disclosure {{ margin-top:28px; }}
    .transaction-disclosure summary {{ display:flex; align-items:center; justify-content:space-between; gap:16px; padding:14px 16px; border:1px solid var(--line); border-radius:12px; background:#fff; cursor:pointer; list-style:none; box-shadow:var(--shadow); }}
    .transaction-disclosure summary::-webkit-details-marker {{ display:none; }}
    .transaction-disclosure summary:focus-visible {{ outline:3px solid var(--green-3); outline-offset:3px; }}
    .transaction-disclosure .section-title {{ font-family:"Iowan Old Style","Palatino Linotype",Palatino,Georgia,serif; font-size:22px; font-weight:700; line-height:1.3; }}
    .disclosure-action {{ display:inline-flex; align-items:center; gap:8px; flex:none; color:var(--green-2); font-size:13px; font-weight:700; }}
    .disclosure-action svg {{ width:18px; height:18px; transition:transform .18s ease; }}
    .transaction-disclosure[open] .disclosure-action svg {{ transform:rotate(180deg); }}
    .transaction-disclosure > form {{ margin-top:12px; }}
    .processing-shell {{ max-width:520px; margin:48px auto; text-align:center; }}
    .processing-mark {{ position:relative; display:grid; place-items:center; width:148px; height:148px; margin:0 auto 24px; }}
    .processing-mark::before {{ content:""; position:absolute; inset:4px; border:3px solid var(--line); border-top-color:var(--green-2); border-right-color:var(--green-3); border-radius:50%; animation:ledgerly-spin 1.2s linear infinite; }}
    .processing-mark img {{ width:108px; height:108px; object-fit:contain; border-radius:50%; background:#fff; }}
    .processing-shell h1 {{ font-size:32px; }}
    .processing-shell .lead {{ margin:0 auto 18px; }}
    .processing-progress {{ width:min(100%,320px); height:5px; margin:24px auto 0; overflow:hidden; border-radius:999px; background:var(--green-lite); }}
    .processing-progress::after {{ content:""; display:block; width:40%; height:100%; border-radius:inherit; background:var(--green-3); animation:ledgerly-progress 1.6s ease-in-out infinite; }}
    .page-loader {{ position:fixed; inset:0; z-index:1000; display:grid; place-items:center; padding:24px; background:rgba(246,249,247,.96); opacity:1; visibility:visible; transition:opacity .2s ease,visibility .2s ease; }}
    #page-loader.page-loader.is-hidden {{ display:none; opacity:0; visibility:hidden; pointer-events:none; }}
    .page-loader-inner {{ display:grid; justify-items:center; gap:14px; text-align:center; color:var(--ink-2); font-size:14px; font-weight:600; }}
    .page-loader-mark {{ position:relative; display:grid; place-items:center; width:128px; height:128px; }}
    .page-loader-mark::before {{ content:""; position:absolute; inset:2px; border:3px solid var(--line); border-top-color:var(--green-2); border-right-color:var(--green-3); border-radius:50%; animation:ledgerly-spin 1.2s linear infinite; }}
    .page-loader-mark img {{ width:92px; height:92px; object-fit:contain; border-radius:50%; background:#fff; }}
    @keyframes ledgerly-spin {{ to {{ transform:rotate(360deg); }} }}
    @keyframes ledgerly-progress {{ 0% {{ transform:translateX(-110%); }} 100% {{ transform:translateX(360%); }} }}
    @media (max-width:720px) {{ .app-sidebar {{ top:60px; width:min(280px,84vw); }} main {{ padding:28px 16px 64px; }} .header-inner {{ padding:9px 14px; }} .brand .tag {{ display:none; }} .table-wrap {{ overflow-x:auto; }} table {{ min-width:760px; }} }}
    @media print {{ .no-print {{ display:none !important; }} body {{ background:#fff; }} .card, .table-wrap, .transaction-disclosure summary {{ box-shadow:none; }} .transaction-disclosure:not([open]) > form {{ display:block !important; }} }}
</style>
</head>
<body>
<div class="page-loader" id="page-loader" role="status" aria-live="polite" aria-label="Loading Ledgerly">
    <div class="page-loader-inner">
        <div class="page-loader-mark" aria-hidden="true"><img src="https://res.cloudinary.com/zjd5apys/image/upload/v1792469995/ChatGPT_Image_Oct_20_2026_07_19_30_AM.jpg" alt=""></div>
        <span>Loading Ledgerly…</span>
    </div>
</div>
<header class="site-header">
  <div class="header-inner">
        <button class="menu-toggle no-print" id="menu-toggle" type="button" aria-label="Open navigation menu" aria-expanded="false" aria-controls="app-sidebar">
            <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><path d="M4 6h16M4 12h16M4 18h16"/></svg>
        </button>
    <a class="brand" href="/" id="brand">
      <img src="{logo}" alt="Ledgerly" onerror="document.getElementById('brand').classList.add('has-fallback')">
      <span class="name">Ledgerly</span>
      <span class="tag">bank statement → validated Excel</span>
    </a>
  </div>
</header>
<aside class="app-sidebar" id="app-sidebar">
    <nav class="side-nav" aria-label="Main navigation">
        <a href="/index.html" {home_active}><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" aria-hidden="true"><path d="m3 10 9-7 9 7v10a1 1 0 0 1-1 1h-5v-7H9v7H4a1 1 0 0 1-1-1z"/></svg><span>Home</span></a>
        <a href="/dev.html" {dev_active}><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" aria-hidden="true"><path d="m8 8-4 4 4 4M16 8l4 4-4 4M14 4l-4 16"/></svg><span>Dev</span></a>
        <a href="/help.html" {help_active}><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" aria-hidden="true"><circle cx="12" cy="12" r="9"/><path d="M9.6 9a2.5 2.5 0 1 1 4.2 1.8c-1.1 1-1.8 1.3-1.8 2.7M12 17h.01"/></svg><span>Help</span></a>
    </nav>
    <div class="sidebar-credit">Developed by Leslie<br>2026</div>
</aside>
<main>{body}</main>
<script>
    (() => {{
        const loader = document.getElementById('page-loader');
        if (!loader) return;
                const minimumLoaderMs = 3000;
                const loadStartedAt = performance.now();
                let hideTimer;
                const hidePageLoader = () => {{
                    clearTimeout(hideTimer);
                    const remaining = Math.max(0, minimumLoaderMs - (performance.now() - loadStartedAt));
                    hideTimer = setTimeout(() => loader.classList.add('is-hidden'), remaining);
                }};
                window.showPageLoader = () => {{
                    clearTimeout(hideTimer);
                    loader.classList.remove('is-hidden');
                }};
        window.hidePageLoader = hidePageLoader;
        window.addEventListener('load', hidePageLoader, {{ once: true }});
        window.addEventListener('pageshow', hidePageLoader);
                const menuToggle = document.getElementById('menu-toggle');
                menuToggle?.addEventListener('click', () => {{
                    const isOpen = document.body.classList.toggle('menu-open');
                    menuToggle.setAttribute('aria-expanded', String(isOpen));
                    menuToggle.setAttribute('aria-label', isOpen ? 'Close navigation menu' : 'Open navigation menu');
                }});
                const closeMenu = () => {{
                    document.body.classList.remove('menu-open');
                    menuToggle?.setAttribute('aria-expanded', 'false');
                    menuToggle?.setAttribute('aria-label', 'Open navigation menu');
                }};
                document.addEventListener('click', event => {{
                    if (document.body.classList.contains('menu-open') && !event.target.closest('#app-sidebar, #menu-toggle')) closeMenu();
                }});
                document.addEventListener('keydown', event => {{ if (event.key === 'Escape') closeMenu(); }});
        document.addEventListener('click', event => {{
            const link = event.target.closest('a[href]');
            if (!link || event.defaultPrevented || event.button !== 0 || event.metaKey || event.ctrlKey || event.shiftKey || event.altKey) return;
            if (link.target === '_blank' || link.hasAttribute('download')) return;
            const destination = new URL(link.href, window.location.href);
            if (destination.origin !== window.location.origin || destination.pathname.startsWith('/download/') || destination.hash && destination.pathname === window.location.pathname) return;
            window.showPageLoader();
        }});
    }})();
</script>
</body>
</html>
"""


def page(title: str, body: str) -> HTMLResponse:
    active = {
        "Home": "home_active",
        "Development": "dev_active",
        "Help": "help_active",
    }.get(title)
    navigation_state = {
        "home_active": 'aria-current="page"' if active == "home_active" else "",
        "dev_active": 'aria-current="page"' if active == "dev_active" else "",
        "help_active": 'aria-current="page"' if active == "help_active" else "",
    }
    return HTMLResponse(BASE_HTML.format(title=title, body=body, logo=LOGO_URL, **navigation_state))


@app.get("/", response_class=HTMLResponse)
@app.get("/index.html", response_class=HTMLResponse)
def landing():
    return page("Home", """
      <section class="hero">
        <div>
          <h1>Bank statements in.<br>Audited Excel out.</h1>
          <p class="lead">Ledgerly extracts every statement line, rebuilds a clean Excel workbook, lets you correct mistakes, then summarises all monthly totals for review and printing.</p>
          <div class="btn-row no-print">
            <a class="btn" href="/upload">Upload a statement</a>
            <a class="btn secondary" href="#how">How it works</a>
          </div>
        </div>
        <div class="card" style="margin-top:18px;">
          <h3>Example monthly report</h3>
          <div class="kpis">
            <div class="kpi"><div class="k-label">Credits</div><div class="k-value">+128,400</div><div class="k-sub">highest month</div></div>
            <div class="kpi"><div class="k-label">Debits</div><div class="k-value">-92,116</div><div class="k-sub">lowest month</div></div>
            <div class="kpi"><div class="k-label">Avg. range</div><div class="k-value">115,258</div><div class="k-sub">per month</div></div>
          </div>
        </div>
      </section>
      <section id="how">
        <h2>How it works</h2>
        <div class="kpis">
          <div class="kpi"><div class="k-label">1 · Upload</div><div class="k-value">PDF / XLSX</div><div class="k-sub">PDF statements and Excel exports are accepted.</div></div>
          <div class="kpi"><div class="k-label">2 · Extract</div><div class="k-value">Rows</div><div class="k-sub">Dates, descriptions, credits, debits, balances.</div></div>
          <div class="kpi"><div class="k-label">3 · Review</div><div class="k-value">Edit</div><div class="k-sub">Fix any extracted value before export.</div></div>
          <div class="kpi"><div class="k-label">4 · Report</div><div class="k-value">XLSX</div><div class="k-sub">Monthly totals, extremes, and printable tables.</div></div>
        </div>
      </section>
      <hr style="height:1px;border:0;background:var(--line);margin:32px 0;">
      <div class="notice">Ledgerly keeps the file only for processing in a temporary folder and deletes it after the report is created.</div>
    """)


@app.get("/dev.html", response_class=HTMLResponse)
def development_page():
        return page("Development", """
            <h1>Development</h1>
            <p class="lead">Ledgerly statement processing and report tools.</p>
            <section class="kpis" aria-label="Supported input formats">
                <div class="kpi"><div class="k-label">PDF</div><div class="k-value">Statements</div><div class="k-sub">Text and column-aligned transaction layouts</div></div>
                <div class="kpi"><div class="k-label">Spreadsheets</div><div class="k-value">XLSX / XLS / CSV</div><div class="k-sub">Date, description, credit, debit, and balance columns</div></div>
                <div class="kpi"><div class="k-label">Report</div><div class="k-value">Excel</div><div class="k-sub">Monthly totals, extremes, and editable transaction rows</div></div>
            </section>
            <h2>Processing workflow</h2>
            <div class="notice">Upload → extract statement rows → review and edit → validate balances → download or print the monthly report.</div>
            <div class="btn-row"><a class="btn" href="/upload">Upload a statement</a></div>
        """)


@app.get("/help.html", response_class=HTMLResponse)
def help_page():
        return page("Help", """
            <h1>Help</h1>
            <p class="lead">Upload a statement, review the extracted transactions, then use the monthly table or Excel export.</p>
            <h2>Using a report</h2>
            <div class="notice">Expand “Editable extracted transactions” to review or correct rows. The unused credit or debit side displays as 0.00. Save edits to recalculate the monthly totals and validation.</div>
            <h2>When extraction needs review</h2>
            <div class="notice">Check dates, descriptions, credits, debits, and balances against the original statement. Scanned or image-only PDFs may not contain readable text and can require a text-based statement or manual correction.</div>
            <div class="btn-row"><a class="btn" href="/upload">Upload a statement</a></div>
        """)


@app.get("/upload", response_class=HTMLResponse)
def upload_page():
    return page("Upload", """
      <h1>Upload a bank statement</h1>
      <p class="lead">Upload a PDF statement or an Excel table. Ledgerly rebuilds the statement into an editable report and a monthly summary.</p>
      <form id="upload-form" class="card" novalidate>
        <label for="file-input" class="drop" id="drop" tabindex="0" role="button" aria-controls="file-input">
          <div style="font-size:24px;">📄</div>
          <strong>Choose a PDF or Excel file</strong>
          <div class="hint">Accepted: PDF, XLSX, XLS, CSV</div>
          <div id="filename" aria-live="polite"></div>
        </label>
        <input id="file-input" type="file" accept=".pdf,.xlsx,.xls,.csv" hidden>
        <div class="btn-row no-print">
          <button id="submit-btn" type="submit" class="btn" disabled>Upload &amp; process</button>
          <span class="muted" style="align-self:center">Up to 20 MB</span>
        </div>
        <div id="error" class="err" role="alert"></div>
      </form>
      <script>
        const drop = document.getElementById('drop');
        const input = document.getElementById('file-input');
        const btn = document.getElementById('submit-btn');
        const err = document.getElementById('error');
        const fname = document.getElementById('filename');
        const openPicker = (event) => {
          if (event) event.preventDefault();
          input.click();
        };
        drop.addEventListener('click', openPicker);
        drop.addEventListener('keydown', e => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); openPicker(); } });
        drop.addEventListener('dragover', e => { e.preventDefault(); drop.classList.add('dragover'); });
        drop.addEventListener('dragleave', () => drop.classList.remove('dragover'));
        drop.addEventListener('drop', e => { e.preventDefault(); drop.classList.remove('dragover'); if (e.dataTransfer.files.length) { input.files = e.dataTransfer.files; onPick(); } });
        input.addEventListener('change', onPick);
        function onPick() {
          const f = input.files[0];
          if (!f) return;
          const ok = ['pdf', 'xlsx', 'xls', 'csv'].includes(f.name.split('.').pop().toLowerCase());
          if (!ok) {
            err.textContent = 'Please choose a PDF, Excel, or CSV file.';
            btn.disabled = true; fname.textContent = ''; return;
          }
          err.textContent = '';
          fname.textContent = f.name + ' · ' + (f.size / 1024 / 1024).toFixed(1) + ' MB';
          btn.disabled = false;
        }
        document.getElementById('upload-form').addEventListener('submit', async (e) => {
          e.preventDefault();
          const f = input.files[0]; if (!f) { err.textContent = 'Please choose a file first.'; return; }
          btn.disabled = true; btn.textContent = 'Uploading…';
                    window.showPageLoader();
          const fd = new FormData(); fd.append('file', f);
          try {
            const res = await fetch('/api/jobs', { method: 'POST', body: fd });
            const j = await res.json().catch(() => ({ detail: 'Upload failed.' }));
            if (!res.ok) throw new Error(j.detail || 'Upload failed.');
            window.location.href = j.processing_url;
          } catch (ex) {
                        window.hidePageLoader();
            err.textContent = ex.message;
            btn.disabled = false; btn.textContent = 'Upload & process';
          }
        });
      </script>
    """)


@app.get("/processing/{job_id}", response_class=HTMLResponse)
def processing_page(job_id: str):
    _cleanup_expired_workdirs()
    if job_id not in _jobs:
        return page("Expired", """<h1>This job has expired</h1><p class="lead">Please upload the statement again.</p><a class="btn" href="/upload">Upload</a>""")
    return page("Processing", f"""
            <section class="processing-shell" role="status" aria-live="polite" aria-busy="true">
                <div class="processing-mark" aria-hidden="true">
                    <img src="https://res.cloudinary.com/zjd5apys/image/upload/v1792469995/ChatGPT_Image_Oct_20_2026_07_19_30_AM.jpg" alt="">
                </div>
                <h1>Processing your statement</h1>
                <p class="lead" id="status">Reading transactions and preparing monthly results…</p>
                <div class="muted">Ledgerly is extracting dates, credits, debits, and balances.</div>
                <div class="processing-progress" aria-hidden="true"></div>
            </section>
      <script>
        const id = '{job_id}';
        const status = document.getElementById('status');
        async function poll() {{
          const res = await fetch('/api/jobs/' + id);
          if (res.status === 404) {{ status.textContent = 'This job has expired. Please upload again.'; window.hidePageLoader(); return; }}
          const j = await res.json();
          if (j.status === 'complete' && j.results_url) {{ window.showPageLoader(); window.location.href = j.results_url; return; }}
                    if (j.status === 'failed') {{
                        status.textContent = 'Processing failed: ' + (j.error || 'Unknown processing error.');
                        window.hidePageLoader();
                        return;
                    }}
          status.textContent = 'Extracting and validating…';
          setTimeout(poll, 1500);
        }}
        poll();
      </script>
    """)


@app.get("/results/{job_id}", response_class=HTMLResponse)
def results_page(job_id: str):
    _cleanup_expired_workdirs()
    job = _jobs.get(job_id)
    if not job or job["status"] != "complete":
        return page("Expired", """<h1>Results not available</h1><p class="lead">This job expired or is still processing.</p><a class="btn" href="/upload">Upload again</a>""")

    total_tx = len(job["transactions"])
    total_issues = len(job["issues"])
    blocking = sum(1 for i in job["issues"] if i["severity"] == "blocking")
    months_n = len(job["months"])
    kpis = f"""
      <div class="kpis">
        <div class="kpi"><div class="k-label">Transactions</div><div class="k-value">{total_tx}</div><div class="k-sub">across {months_n} month(s)</div></div>
        <div class="kpi"><div class="k-label">Validation</div><div class="k-value">{total_issues}</div><div class="k-sub">{blocking} blocking</div></div>
        <div class="kpi"><div class="k-label">Workbook</div><div class="k-value">Ready</div><div class="k-sub">download available</div></div>
      </div>
    """

    summary_rows = []
    for m in job["months"]:
        summary_rows.append(
            """
            <tr>
              <td>{month}</td>
              <td class="num">{credits}</td>
              <td class="num">{debits}</td>
              <td class="num">{highest_credit}</td>
              <td class="num">{lowest_credit}</td>
              <td class="num">{highest_debit}</td>
              <td class="num">{lowest_debit}</td>
              <td class="num">{avg_credit}</td>
              <td class="num">{avg_debit}</td>
            </tr>
            """.format(
                month=html.escape(m["month"]),
                credits=_money(m["total_credits"]),
                debits=_money(m["total_debits"]),
                highest_credit=_money(m.get("highest_credit")),
                lowest_credit=_money(m.get("lowest_credit")),
                highest_debit=_money(m.get("highest_debit")),
                lowest_debit=_money(m.get("lowest_debit")),
                avg_credit=_money(m.get("average_highest_and_lowest_credit")),
                avg_debit=_money(m.get("average_highest_and_lowest_debit")),
            )
        )

    summary_html = f"""
      <div class="table-wrap">
        <table>
          <thead>
            <tr>
              <th>Month</th>
              <th class="num">Credits</th>
              <th class="num">Debits</th>
              <th class="num">Highest CR</th>
              <th class="num">Lowest CR</th>
              <th class="num">Highest DR</th>
              <th class="num">Lowest DR</th>
              <th class="num">Avg CR range</th>
              <th class="num">Avg DR range</th>
            </tr>
          </thead>
          <tbody>{''.join(summary_rows)}</tbody>
        </table>
      </div>
    """

    edit_rows = []
    for idx, t in enumerate(job["transactions"]):
        edit_rows.append(
            f"""
            <tr>
              <td><input name="txn_date_{idx}" value="{html.escape(t.get('txn_date',''))}" /></td>
              <td><input name="description_{idx}" value="{html.escape(t.get('description',''))}" /></td>
              <td class="num"><input type="number" step="0.01" name="credit_{idx}" value="{_input_number(t.get('credit')) if t.get('credit') is not None else '0.00'}" data-empty="{str(t.get('credit') is None).lower()}" oninput="this.dataset.empty='false'" /></td>
              <td class="num"><input type="number" step="0.01" name="debit_{idx}" value="{_input_number(t.get('debit')) if t.get('debit') is not None else '0.00'}" data-empty="{str(t.get('debit') is None).lower()}" oninput="this.dataset.empty='false'" /></td>
              <td class="num"><input type="number" step="0.01" name="balance_{idx}" value="{_input_number(t.get('balance'))}" /></td>
            </tr>
            """
        )

    issues_html = "<div class='notice'>No validation issues detected.</div>"
    if job["issues"]:
        issue_rows = ''.join(
            f"""
            <tr>
              <td><span class="badge {i['severity']}">{i['severity']}</span></td>
              <td>{html.escape(i['rule_id'])}</td>
              <td>{html.escape(i['message'])}</td>
              <td>{html.escape(str(i.get('source_row','')))}</td>
            </tr>
            """ for i in job["issues"]
        )
        issues_html = f"""
          <div class="table-wrap">
            <table>
              <thead><tr><th>Severity</th><th>Rule</th><th>Message</th><th>Row</th></tr></thead>
              <tbody>{issue_rows}</tbody>
            </table>
          </div>
        """

    return page("Results", f"""
      <h1>Processed statement</h1>
      <p class="lead">Review the extracted rows, fix any errors, and download the Excel workbook or print the monthly summary.</p>
      <div class="btn-row no-print">
        <button class="btn" type="button" onclick="window.print()">Print tables</button>
        <a class="btn secondary" href="/download/{job_id}">Download Excel report</a>
      </div>
      {kpis}
            <details class="transaction-disclosure" id="transactions-section">
                <summary>
                    <span class="section-title">Editable extracted transactions</span>
                    <span class="disclosure-action"><span class="disclosure-label">Maximize</span><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true"><path d="m6 9 6 6 6-6"/></svg></span>
                </summary>
                <form id="review-form" data-job-id="{job_id}">
        <div class="table-wrap">
          <table>
            <thead>
              <tr>
                <th>Date</th>
                <th>Description</th>
                <th class="num">Credit</th>
                <th class="num">Debit</th>
                <th class="num">Balance</th>
              </tr>
            </thead>
            <tbody>{''.join(edit_rows)}</tbody>
          </table>
        </div>
        <div class="btn-row no-print">
          <button class="btn" type="submit">Save edited data</button>
          <span class="muted" id="save-status" style="align-self:center"></span>
        </div>
                </form>
            </details>
      <h2>Combined monthly results</h2>
      {summary_html}
      <h2>Validation</h2>
      {issues_html}
      <script>
                const transactionsSection = document.getElementById('transactions-section');
                const disclosureLabel = transactionsSection.querySelector('.disclosure-label');
                transactionsSection.addEventListener('toggle', () => {{
                    disclosureLabel.textContent = transactionsSection.open ? 'Minimize' : 'Maximize';
                }});
        document.getElementById('review-form').addEventListener('submit', async function (e) {{
          e.preventDefault();
          const form = e.currentTarget;
          const jobId = form.dataset.jobId;
          const rows = [];
          const fields = [...form.querySelectorAll('input')];
          const count = fields.length / 5;
          for (let i = 0; i < count; i++) {{
            rows.push({{
              txn_date: form.querySelector('[name="txn_date_' + i + '"]').value,
              description: form.querySelector('[name="description_' + i + '"]').value,
              credit: form.querySelector('[name="credit_' + i + '"]').dataset.empty === 'true' ? null : form.querySelector('[name="credit_' + i + '"]').value || null,
              debit: form.querySelector('[name="debit_' + i + '"]').dataset.empty === 'true' ? null : form.querySelector('[name="debit_' + i + '"]').value || null,
              balance: form.querySelector('[name="balance_' + i + '"]').value || null,
            }});
          }}
          const status = document.getElementById('save-status');
          status.textContent = 'Saving…';
          const res = await fetch('/api/jobs/' + jobId + '/review', {{
            method: 'POST',
            headers: {{ 'Content-Type': 'application/json' }},
            body: JSON.stringify({{ transactions: rows }})
          }});
          const j = await res.json().catch(() => ({{ message: 'Saved.' }}));
          if (!res.ok) {{
                        window.hidePageLoader();
            status.textContent = j.detail || 'Unable to save.';
            return;
          }}
          status.textContent = 'Saved successfully.';
                    window.showPageLoader();
          window.location.reload();
        }});
      </script>
    """)


@app.get("/download/{job_id}")
def download(job_id: str):
    _cleanup_expired_workdirs()
    job = _jobs.get(job_id)
    if not job or job["status"] != "complete":
        return RedirectResponse(url="/upload", status_code=303)
    workdir = _workdirs.get(job_id)
    path = os.path.join(workdir, "report.xlsx") if workdir else None
    if not path or not os.path.exists(path):
        return page("Expired", """<h1>Report expired</h1><p class="lead">The report is only kept for 15 minutes. Please upload again.</p><a class="btn" href="/upload">Upload again</a>""")
    return FileResponse(path, filename="ledgerly_report.xlsx", media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", headers={"Cache-Control": "no-store"})


@app.post("/api/jobs")
async def create_job(file: UploadFile):
    _cleanup_expired_workdirs()
    if not file.filename:
        raise HTTPException(400, "Missing file.")
    file_ext = os.path.splitext(file.filename)[1].lower()
    if file_ext not in {'.pdf', '.xlsx', '.xls', '.csv'}:
        raise HTTPException(400, 'Please upload a PDF, Excel, or CSV file.')
    contents = await file.read()
    if len(contents) > MAX_UPLOAD_BYTES:
        raise HTTPException(413, 'File too large (max 20 MB).')
    job_id = uuid.uuid4().hex
    workdir = tempfile.mkdtemp(prefix=f'ledgerly_{job_id}_')
    _workdirs[job_id] = workdir
    _jobs[job_id] = {'status': 'processing', 'transactions': [], 'issues': [], 'months': []}
    src_path = os.path.join(workdir, f'input{file_ext}')
    with open(src_path, 'wb') as fh:
        fh.write(contents)
    await run_in_threadpool(_process, job_id, src_path, workdir)
    return {'job_id': job_id, 'processing_url': f'/processing/{job_id}'}


@app.get("/api/jobs/{job_id}")
def job_status(job_id: str):
    _cleanup_expired_workdirs()
    job = _jobs.get(job_id)
    if not job:
        raise HTTPException(404, 'Job expired')
    return {
        'status': job['status'],
        'issue_count': len(job['issues']),
        'results_url': f'/results/{job_id}' if job['status'] == 'complete' else None,
        'error': job.get('error'),
    }


@app.post("/api/jobs/{job_id}/review")
async def review_job(job_id: str, payload: dict):
    _cleanup_expired_workdirs()
    job = _jobs.get(job_id)
    if not job:
        raise HTTPException(404, 'Job expired')
    cleaned = []
    for item in payload.get('transactions') or []:
        cleaned.append({
            'txn_date': _normalize_txn_date(item.get('txn_date', '')),
            'description': str(item.get('description', '')).strip(),
            'credit': _to_decimal(item.get('credit')),
            'debit': _to_decimal(item.get('debit')),
            'balance': _to_decimal(item.get('balance')),
            'source_row': 'edited',
        })
    if not cleaned:
        raise HTTPException(400, 'No transactions to save.')
    issues = _validate(cleaned)
    months = _aggregate_monthly_summary(cleaned)
    workdir = _workdirs.get(job_id)
    if workdir:
        _build_workbook(cleaned, months, issues, os.path.join(workdir, 'report.xlsx'))
    _jobs[job_id] = {'status': 'complete', 'transactions': cleaned, 'issues': issues, 'months': months}
    return {'status': 'ok', 'saved': len(cleaned), 'results_url': f'/results/{job_id}'}


def _normalize_txn_date(value):
    if not value:
        return ''
    value = str(value).strip()
    if re.match(r'^\d{4}-\d{2}-\d{2}$', value):
        return value
    if re.match(r'^\d{2}[/-]\d{2}[/-]\d{4}$', value):
        d, m, y = re.split(r'[/-]', value)
        return f'{y}-{m.zfill(2)}-{d.zfill(2)}'
    if re.match(r'^\d{2}[/-]\d{2}[/-]\d{2}$', value):
        d, m, y = re.split(r'[/-]', value)
        return f'20{y}-{m.zfill(2)}-{d.zfill(2)}'
    if re.match(r'^\d{1,2}/[A-Za-z]{3}/\d{4}$', value):
        return datetime.strptime(value.title(), '%d/%b/%Y').strftime('%Y-%m-%d')
    return value


def _to_decimal(value):
    if value in (None, '', 'null'):
        return None
    if isinstance(value, Decimal):
        return value
    if isinstance(value, (int, float)):
        return Decimal(str(value))
    text = str(value).strip().replace(',', '')
    text = text.replace('(', '-').replace(')', '')
    try:
        return Decimal(text)
    except InvalidOperation:
        return None


def _money(value):
    if value is None:
        return '—'
    if isinstance(value, Decimal):
        return f'{value:,.2f}'
    return f'{Decimal(str(value)):,.2f}'


def _input_number(value):
    if value in (None, ''):
        return ''
    if isinstance(value, Decimal):
        return format(value, 'f')
    return str(value)


def _clean_numeric_token(token):
    if token is None:
        return None
    text = str(token).strip()
    if text == '':
        return None
    text = text.replace(' ', '').replace(',', '')
    if text.lower().endswith('cr'):
        text = text[:-2]
    elif text.lower().endswith('dr'):
        text = text[:-2]
    if text in {'', '-', '--'}:
        return None
    if text.startswith('(') and text.endswith(')'):
        text = '-' + text[1:-1]
    if not re.fullmatch(r'[-+]?\d+(?:\.\d+)?', text):
        return None
    try:
        return Decimal(text)
    except InvalidOperation:
        return None


def _parse_statement_row(parts):
    row = [str(p).strip() for p in parts if str(p).strip()]
    if not row:
        return None
    date_idx = None
    date_text = None
    for idx, value in enumerate(row):
        if re.match(r'^\d{1,2}[/-]\d{1,2}[/-]\d{2,4}$', value):
            date_idx = idx
            date_text = value
            break
    if date_idx is None:
        return None
    description_bits = []
    credit = debit = balance = None
    num_positions = []
    for idx, value in enumerate(row):
        if re.match(r'^\d{1,2}[/-]\d{1,2}[/-]\d{2,4}$', value):
            continue
        if idx == date_idx:
            continue
        amt = _clean_numeric_token(value)
        if amt is not None:
            num_positions.append((idx, amt, value))
            continue
        norm = value.lower().replace('.', '').replace('-', '').replace('_', '')
        if norm not in {'in', 'out', 'credit', 'debit', 'cr', 'dr', 'balance', 'bal', 'closing', 'closingbalance', 'runningbalance', 'amount', 'amt'}:
            description_bits.append(value)
    for idx, amt, raw in num_positions:
        prev = row[idx - 1].lower() if idx > 0 else ''
        nxt = row[idx + 1].lower() if idx + 1 < len(row) else ''
        prev_clean = prev.replace('.', '').replace('-', '').replace('_', '')
        nxt_clean = nxt.replace('.', '').replace('-', '').replace('_', '')
        if prev_clean in {'in', 'credit', 'cr', 'credits', 'income', 'deposit'} or nxt_clean in {'in', 'credit', 'cr', 'credits', 'income', 'deposit'}:
            credit = amt
            continue
        if prev_clean in {'out', 'debit', 'dr', 'debits', 'withdrawal', 'withdrawals', 'expense'} or nxt_clean in {'out', 'debit', 'dr', 'debits', 'withdrawal', 'withdrawals', 'expense'}:
            debit = abs(amt)
            continue
        if prev_clean in {'balance', 'bal', 'closing', 'closingbalance', 'runningbalance'} or nxt_clean in {'balance', 'bal', 'closing', 'closingbalance', 'runningbalance'}:
            balance = amt
            continue
        if amt < 0:
            debit = abs(amt)
            continue
    if credit is None and debit is None and balance is None and num_positions:
        nums = [amt for _, amt, _ in num_positions]
        if len(nums) >= 3:
            credit, debit, balance = nums[0], nums[1], nums[2]
        elif len(nums) == 2:
            if nums[0] < 0:
                debit = abs(nums[0])
            else:
                credit = nums[0]
            balance = nums[1]
        elif len(nums) == 1:
            balance = nums[0]
    if credit is not None and debit is not None and balance is None and len(num_positions) >= 2:
        balance = num_positions[-1][1]
    return {
        'txn_date': _normalize_txn_date(date_text),
        'description': ' '.join(description_bits).strip(),
        'credit': credit,
        'debit': debit,
        'balance': balance,
    }


def _extract_pdf_rows(pdf_path: str, job_id: str) -> list:
    txns = []
    with pdfplumber.open(pdf_path) as pdf:
        column_headers = {}
        column_header_top = None
        for page in pdf.pages:
            words = page.extract_words(use_text_flow=False, keep_blank_chars=False)
            words.sort(key=lambda word: (word['top'], word['x0']))
            header_rows, current, current_top = [], [], None
            for word in words:
                if current_top is None or abs(word['top'] - current_top) <= 3:
                    current.append(word)
                    current_top = word['top'] if current_top is None else (current_top + word['top']) / 2
                else:
                    header_rows.append(current)
                    current = [word]
                    current_top = word['top']
            if current:
                header_rows.append(current)
            for row in header_rows:
                labels = {word['text'].lower().rstrip(':') for word in row}
                if {'debit', 'credit', 'balance', 'date'}.issubset(labels):
                    column_header_top = row[0]['top']
                    for word in row:
                        label = word['text'].lower().rstrip(':')
                        if label in {'debit', 'credit', 'balance'}:
                            column_headers[label] = (word['x0'] + word['x1']) / 2
                    break

        columnar_statement = all(label in column_headers for label in ('debit', 'credit', 'balance'))

        if columnar_statement:
            if column_header_top < 180:
                pending_description = []
                for pno, page in enumerate(pdf.pages, start=1):
                    words = page.extract_words(use_text_flow=False, keep_blank_chars=False)
                    words.sort(key=lambda word: (word['top'], word['x0']))
                    rows, current, current_top = [], [], None
                    for word in words:
                        if current_top is None or abs(word['top'] - current_top) <= 2:
                            current.append(word)
                            current_top = word['top'] if current_top is None else (current_top + word['top']) / 2
                        else:
                            rows.append(current)
                            current = [word]
                            current_top = word['top']
                    if current:
                        rows.append(current)
                    for row in rows:
                        row.sort(key=lambda word: word['x0'])
                        if row[0]['top'] < 130 or row[0]['top'] > 790:
                            continue
                        parts = [word['text'] for word in row]
                        date_words = [word for word in row if word['x0'] < 120 and re.fullmatch(r'\d{1,2}[/-]\d{1,2}[/-]\d{2,4}', word['text'])]
                        if len(date_words) >= 2:
                            description = [word['text'] for word in row if 120 <= word['x0'] < 380 and _clean_numeric_token(word['text']) is None]
                            amounts = {'debit': None, 'credit': None, 'balance': None}
                            debit_credit_cut = (column_headers['debit'] + column_headers['credit']) / 2
                            credit_balance_cut = (column_headers['credit'] + column_headers['balance']) / 2
                            for word in row:
                                center = (word['x0'] + word['x1']) / 2
                                amount = _clean_numeric_token(word['text'])
                                if amount is None or center < column_headers['debit'] - 25:
                                    continue
                                if center < debit_credit_cut:
                                    amounts['debit'] = abs(amount)
                                elif center < credit_balance_cut:
                                    amounts['credit'] = abs(amount)
                                else:
                                    amounts['balance'] = amount
                            txns.append({
                                'txn_date': _normalize_txn_date(date_words[0]['text']),
                                'description': ' '.join(pending_description + description).strip(),
                                **amounts,
                                'source_row': f'p{pno}',
                            })
                            pending_description = []
                            continue
                        row_text = ' '.join(parts)
                        if any(marker in row_text.lower() for marker in ('opening balance', 'closing balance', 'disclaimer')) or re.search(r'\btotals?\b', row_text.lower()):
                            continue
                        narration = [word['text'] for word in row if 120 <= word['x0'] < 380 and _clean_numeric_token(word['text']) is None]
                        narration_text = ' '.join(narration).strip()
                        row_values = [word['text'] for word in row]
                        if 'ON' in row_values and any(re.fullmatch(r'\d{10,12}', value) for value in row_values) and any(re.fullmatch(r'\d{14}', value) for value in row_values):
                            continue
                        if re.fullmatch(r'\d{10,}\s+ON\s+\d{14}', narration_text, re.IGNORECASE):
                            continue
                        if narration_text and not any(label in row_text.lower() for label in ('description', 'reference')):
                            pending_description.extend(narration)
                            continue
                        if txns:
                            debit_credit_cut = (column_headers['debit'] + column_headers['credit']) / 2
                            credit_balance_cut = (column_headers['credit'] + column_headers['balance']) / 2
                            amounts = {}
                            for word in row:
                                center = (word['x0'] + word['x1']) / 2
                                amount = _clean_numeric_token(word['text'])
                                if amount is None or center < column_headers['debit'] - 25:
                                    continue
                                if center < debit_credit_cut:
                                    amounts['debit'] = abs(amount)
                                elif center < credit_balance_cut:
                                    amounts['credit'] = abs(amount)
                                else:
                                    amounts['balance'] = amount
                            if len(amounts) >= 2:
                                txns[-1].update(amounts)
                return txns

            pending_description = []
            for pno, page in enumerate(pdf.pages, start=1):
                words = page.extract_words(use_text_flow=False, keep_blank_chars=False)
                words.sort(key=lambda word: (word['top'], word['x0']))
                rows, current, current_top = [], [], None
                for word in words:
                    if current_top is None or abs(word['top'] - current_top) <= 2:
                        current.append(word)
                        current_top = word['top'] if current_top is None else (current_top + word['top']) / 2
                    else:
                        rows.append(current)
                        current = [word]
                        current_top = word['top']
                if current:
                    rows.append(current)

                for row in rows:
                    row.sort(key=lambda word: word['x0'])
                    if column_header_top < 180 and row[0]['top'] < 130:
                        continue
                    row_text = ' '.join(word['text'] for word in row)
                    row_lower = row_text.lower()
                    date_words = []
                    date_pattern = re.compile(r'\d{1,2}/[A-Za-z]{3}/\d{4}|\d{1,2}[/-]\d{1,2}[/-]\d{2,4}')
                    for word in row:
                        if word['x0'] >= 125:
                            continue
                        date_words.extend((word, match.group(0)) for match in date_pattern.finditer(word['text']))
                    if len(date_words) >= 2:
                        description = [
                            word['text'] for word in row
                            if 120 <= word['x0'] < 380 and _clean_numeric_token(word['text']) is None
                        ]
                        amounts = {'debit': None, 'credit': None, 'balance': None}
                        debit_credit_cut = (column_headers['debit'] + column_headers['credit']) / 2
                        credit_balance_cut = (column_headers['credit'] + column_headers['balance']) / 2
                        for word in row:
                            center = (word['x0'] + word['x1']) / 2
                            amount = _clean_numeric_token(word['text'])
                            if amount is None or center < column_headers['debit'] - 25:
                                continue
                            if center < debit_credit_cut:
                                amounts['debit'] = abs(amount)
                            elif center < credit_balance_cut:
                                amounts['credit'] = abs(amount)
                            else:
                                amounts['balance'] = amount
                        description_text = ' '.join(description).strip()
                        txns.append({
                            'txn_date': _normalize_txn_date(date_words[0][1]),
                            'description': description_text,
                            **amounts,
                            'source_row': f'p{pno}',
                        })
                        continue

                    if any(marker in row_lower for marker in ('opening balance', 'closing balance', 'disclaimer')) or re.search(r'\btotals?\b', row_lower):
                        continue

                    narration = [
                        word['text'] for word in row
                        if 120 <= word['x0'] < 380 and _clean_numeric_token(word['text']) is None
                    ]
                    narration_text = ' '.join(narration).strip()
                    row_values = [word['text'] for word in row]
                    if 'ON' in row_values and any(re.fullmatch(r'\d{10,12}', value) for value in row_values) and any(re.fullmatch(r'\d{14}', value) for value in row_values):
                        continue
                    if re.fullmatch(r'\d{10,}\s+ON\s+\d{14}', narration_text, re.IGNORECASE):
                        continue
                    if narration_text and not any(label in row_lower for label in ('description', 'reference', 'particulars')):
                        if column_header_top >= 180 and txns:
                            txns[-1]['description'] = (txns[-1]['description'] + ' ' + narration_text).strip()
                            has_column_amount = any(
                                _clean_numeric_token(word['text']) is not None
                                and (word['x0'] + word['x1']) / 2 >= column_headers['debit'] - 25
                                for word in row
                            )
                            if not has_column_amount:
                                continue
                        else:
                            continue

                    if txns:
                        debit_credit_cut = (column_headers['debit'] + column_headers['credit']) / 2
                        credit_balance_cut = (column_headers['credit'] + column_headers['balance']) / 2
                        amounts = {}
                        for word in row:
                            center = (word['x0'] + word['x1']) / 2
                            amount = _clean_numeric_token(word['text'])
                            if amount is None or center < column_headers['debit'] - 25:
                                continue
                            if center < debit_credit_cut:
                                amounts['debit'] = abs(amount)
                            elif center < credit_balance_cut:
                                amounts['credit'] = abs(amount)
                            else:
                                amounts['balance'] = amount
                        if len(amounts) >= 2:
                            txns[-1].update(amounts)
            return txns

        for pno, page in enumerate(pdf.pages, start=1):
            words = page.extract_words(use_text_flow=False, keep_blank_chars=False)
            if not words:
                continue
            words.sort(key=lambda w: (round(w['top'] / 3), w['x0']))
            rows, current, cy = [], [], None
            for w in words:
                if cy is None or abs(w['top'] - cy) <= 3:
                    current.append(w)
                    cy = cy if cy is not None else w['top']
                else:
                    rows.append(current)
                    current = [w]
                    cy = w['top']
            if current:
                rows.append(current)
            for row in rows:
                row.sort(key=lambda w: w['x0'])
                parts = [w['text'] for w in row]
                if not parts:
                    continue
                parsed = _parse_statement_row(parts)
                if not parsed:
                    if txns and parts:
                        txns[-1]['description'] = (txns[-1].get('description', '') + ' ' + ' '.join(parts)).strip()
                    continue
                txns.append({
                    'txn_date': parsed['txn_date'],
                    'description': parsed['description'],
                    'credit': parsed['credit'],
                    'debit': parsed['debit'],
                    'balance': parsed['balance'],
                    'source_row': f'p{pno}',
                })
    return txns


def _extract_excel_rows(file_path: str) -> list:
    wb = load_workbook(file_path, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []
    header_map = {}
    for idx, value in enumerate(rows[0]):
        if value is None:
            continue
        key = str(value).strip().lower().replace(' ', '')
        if key in {'date', 'txndate', 'transactiondate'}:
            header_map['date'] = idx
        elif key in {'description', 'details', 'narration', 'memo'}:
            header_map['description'] = idx
        elif key in {'credit', 'creditamount', 'cr', 'in', 'income', 'deposit'}:
            header_map['credit'] = idx
        elif key in {'debit', 'debitamount', 'dr', 'out', 'expense', 'withdrawal'}:
            header_map['debit'] = idx
        elif key in {'balance', 'runningbalance', 'balanceamount', 'closingbalance', 'closingbalanceamount'}:
            header_map['balance'] = idx
    extracted = []
    for row in rows[1:]:
        if not row or all(cell is None or str(cell).strip() == '' for cell in row):
            continue
        parsed = _parse_statement_row(row)
        if parsed and parsed['txn_date']:
            extracted.append({
                'txn_date': parsed['txn_date'],
                'description': parsed['description'],
                'credit': parsed['credit'],
                'debit': parsed['debit'],
                'balance': parsed['balance'],
                'source_row': 'excel',
            })
            continue
        if 'date' not in header_map:
            continue
        date_val = row[header_map.get('date', 0)]
        description = row[header_map.get('description', 1)] if 'description' in header_map else ''
        credit = row[header_map.get('credit', 2)] if 'credit' in header_map else None
        debit = row[header_map.get('debit', 3)] if 'debit' in header_map else None
        balance = row[header_map.get('balance', 4)] if 'balance' in header_map else None
        if date_val is None:
            continue
        extracted.append({
            'txn_date': _normalize_txn_date(str(date_val)),
            'description': str(description).strip(),
            'credit': _to_decimal(credit),
            'debit': _to_decimal(debit),
            'balance': _to_decimal(balance),
            'source_row': 'excel',
        })
    return extracted


def _validate(txns: list) -> list:
    issues = []
    prev = None
    for i, t in enumerate(txns):
        if t['credit'] is None and t['debit'] is None:
            issues.append({'rule_id': 'MISSING_AMOUNT', 'severity': 'blocking', 'message': 'No credit or debit amount extracted.', 'source_row': t.get('source_row', i)})
        if t['credit'] is not None and t['debit'] is not None:
            issues.append({'rule_id': 'AMBIGUOUS_CR_DR', 'severity': 'warning', 'message': 'Both credit and debit populated.', 'source_row': t.get('source_row', i)})
        if prev and prev['balance'] is not None and t['balance'] is not None:
            delta = (t['credit'] or Decimal('0')) - (t['debit'] or Decimal('0'))
            expected = prev['balance'] + delta
            if expected != t['balance']:
                issues.append({'rule_id': 'BALANCE_ARITHMETIC_MISMATCH', 'severity': 'warning', 'message': f'Expected {expected}, got {t["balance"]}.', 'source_row': t.get('source_row', i)})
        prev = t
    return issues


def _aggregate_monthly_summary(txns: list) -> list:
    by_month = defaultdict(list)
    for txn in txns:
        date = str(txn.get('txn_date', '')).strip()
        if len(date) >= 7:
            by_month[date[:7]].append(txn)
    months = []
    for month in sorted(by_month):
        rows = by_month[month]
        credits = [r['credit'] for r in rows if r['credit'] is not None]
        debits = [r['debit'] for r in rows if r['debit'] is not None]
        total_credits = sum(credits, Decimal('0'))
        total_debits = sum(debits, Decimal('0'))
        highest_credit = max(credits) if credits else None
        lowest_credit = min(credits) if credits else None
        highest_debit = max(debits) if debits else None
        lowest_debit = min(debits) if debits else None
        avg_credit = (highest_credit + lowest_credit) / Decimal('2') if highest_credit is not None and lowest_credit is not None else None
        avg_debit = (highest_debit + lowest_debit) / Decimal('2') if highest_debit is not None and lowest_debit is not None else None
        months.append({
            'month': month,
            'total_credits': total_credits,
            'total_debits': total_debits,
            'highest_credit': highest_credit,
            'lowest_credit': lowest_credit,
            'highest_debit': highest_debit,
            'lowest_debit': lowest_debit,
            'average_highest_and_lowest_credit': avg_credit,
            'average_highest_and_lowest_debit': avg_debit,
        })
    return months


def _build_workbook(txns, months, issues, out_path):
    wb = Workbook()
    hdr_font = Font(bold=True, color='FFFFFF')
    hdr_fill = PatternFill('solid', fgColor='1F7A4D')

    def add_header(ws, cols):
        ws.append(cols)
        for cell in ws[1]:
            cell.font = hdr_font
            cell.fill = hdr_fill
        ws.freeze_panes = 'A2'

    ws = wb.active
    ws.title = 'Monthly Results'
    add_header(ws, ['Month', 'Total Credits', 'Total Debits', 'Highest CR', 'Lowest CR', 'Highest DR', 'Lowest DR', 'Avg CR range', 'Avg DR range'])
    for m in months:
        ws.append([
            m['month'],
            str(m['total_credits']),
            str(m['total_debits']),
            str(m['highest_credit']) if m['highest_credit'] is not None else None,
            str(m['lowest_credit']) if m['lowest_credit'] is not None else None,
            str(m['highest_debit']) if m['highest_debit'] is not None else None,
            str(m['lowest_debit']) if m['lowest_debit'] is not None else None,
            str(m['average_highest_and_lowest_credit']) if m['average_highest_and_lowest_credit'] is not None else None,
            str(m['average_highest_and_lowest_debit']) if m['average_highest_and_lowest_debit'] is not None else None,
        ])

    ws = wb.create_sheet('Extracted Transactions')
    add_header(ws, ['Date', 'Description', 'Credit', 'Debit', 'Balance', 'Source'])
    for t in txns:
        ws.append([t['txn_date'], t['description'], str(t['credit']) if t['credit'] is not None else '0.00', str(t['debit']) if t['debit'] is not None else '0.00', str(t['balance']) if t['balance'] is not None else None, t.get('source_row', '')])

    ws = wb.create_sheet('Validation')
    add_header(ws, ['Severity', 'Rule', 'Message', 'Source Row'])
    for issue in issues:
        ws.append([issue['severity'], issue['rule_id'], issue['message'], issue.get('source_row', '')])
    if not issues:
        ws.append(['INFO', 'NO_ISSUES', 'No issues detected.', ''])

    wb.save(out_path)


def _process(job_id: str, file_path: str, workdir: str):
    try:
        if file_path.lower().endswith('.pdf'):
            txns = _extract_pdf_rows(file_path, job_id)
        else:
            txns = _extract_excel_rows(file_path)
        if not txns:
            raise ValueError('No transactions could be extracted from this file. Check that it contains readable statement rows.')
        issues = _validate(txns)
        months = _aggregate_monthly_summary(txns)
        _build_workbook(txns, months, issues, os.path.join(workdir, 'report.xlsx'))
        _jobs[job_id] = {'status': 'complete', 'transactions': txns, 'issues': issues, 'months': months}
    except Exception as exc:
        logger.exception("Statement processing failed for job %s", job_id)
        error_message = f'{type(exc).__name__}: {exc}'
        _jobs[job_id] = {
            'status': 'failed',
            'transactions': [],
            'issues': [{'rule_id': 'PROCESSING_ERROR', 'severity': 'blocking', 'message': error_message, 'source_row': 'system'}],
            'months': [],
            'error': error_message,
        }
    finally:
        try:
            os.remove(file_path)
        except FileNotFoundError:
            pass


if __name__ == '__main__':
    import uvicorn
    uvicorn.run(app, host='127.0.0.1', port=8000)
