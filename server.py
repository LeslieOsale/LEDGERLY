"""
Ledgerly — statement processing and reporting backend.
"""

import html
import io
import logging
import os
import re
import secrets
import shutil
import tempfile
import time
import uuid
from bisect import bisect_left
from collections import defaultdict
from datetime import datetime
from decimal import Decimal, InvalidOperation
from urllib.parse import urlencode, urlsplit

import pdfplumber
import pikepdf
import pypdfium2 as pdfium
from cachetools import TTLCache
from fastapi import BackgroundTasks, FastAPI, Form, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse, RedirectResponse
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

MAX_UPLOAD_BYTES = 20 * 1024 * 1024
JOB_TTL_SECONDS = 15 * 60
OCR_RENDER_DPI = 120
OCR_MAX_PAGE_DIMENSION = 2000
LOGO_URL = (
    "https://res.cloudinary.com/zjd5apys/image/upload/"
    "f_auto,q_auto,w_200/v1792681812/Ledgerly_Green_Finance_Logo.png"
)

app = FastAPI(title="Ledgerly")
logger = logging.getLogger("ledgerly.processing")
logger.setLevel(logging.INFO)
if not logger.handlers:
    log_handler = logging.StreamHandler()
    log_handler.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(name)s: %(message)s"))
    logger.addHandler(log_handler)
logger.propagate = False
_jobs: TTLCache = TTLCache(maxsize=1000, ttl=JOB_TTL_SECONDS)
_workdirs: dict[str, str] = {}
_sessions: dict[str, float] = {}
SESSION_TTL_SECONDS = 8 * 60 * 60
LOGIN_USERNAME = os.getenv("LEDGERLY_USERNAME", "admin")
LOGIN_PASSWORD = os.getenv("LEDGERLY_PASSWORD", "ledgerly123")
SESSION_COOKIE = "ledgerly_session"
PWA_ASSET_DIRECTORY = os.path.join(os.path.dirname(os.path.abspath(__file__)), "static")
PWA_ICON_FILES = {
    "icon-192.png": os.path.join(PWA_ASSET_DIRECTORY, "icons", "icon-192.png"),
    "icon-512.png": os.path.join(PWA_ASSET_DIRECTORY, "icons", "icon-512.png"),
}
PWA_PUBLIC_PATHS = {
    "/manifest.webmanifest",
    "/service-worker.js",
    "/offline.html",
    "/icons/icon-192.png",
    "/icons/icon-512.png",
}


def _session_is_valid(token: str | None) -> bool:
    if not token:
        return False
    expires_at = _sessions.get(token)
    if expires_at is None:
        return False
    if expires_at <= time.time():
        _sessions.pop(token, None)
        return False
    return True


def _safe_next_path(value: str | None) -> str:
    if not value:
        return "/"
    parsed = urlsplit(value)
    if (
        "\\" in value
        or any(ord(character) < 0x20 for character in value)
        or parsed.scheme
        or parsed.netloc
        or not parsed.path.startswith("/")
        or parsed.path.startswith("//")
    ):
        return "/"
    return value


@app.middleware("http")
async def require_login(request: Request, call_next):
    now = time.time()
    for token, expires_at in list(_sessions.items()):
        if expires_at <= now:
            _sessions.pop(token, None)

    if request.url.path in PWA_PUBLIC_PATHS:
        return await call_next(request)
    if request.url.path in {"/login", "/auth/login"}:
        response = await call_next(request)
        response.headers["Cache-Control"] = "no-store"
        return response
    if _session_is_valid(request.cookies.get(SESSION_COOKIE)):
        response = await call_next(request)
        response.headers["Cache-Control"] = "no-store"
        return response

    if request.url.path == "/api" or request.url.path.startswith("/api/"):
        return JSONResponse(
            {"detail": "Authentication required."},
            status_code=401,
            headers={"Cache-Control": "no-store"},
        )

    destination = request.url.path
    if request.url.query:
        destination = f"{destination}?{request.url.query}"
    return RedirectResponse(
        url=f"/login?{urlencode({'next': destination})}",
        status_code=303,
        headers={"Cache-Control": "no-store"},
    )


def _login_response(error: str | None = None, next_path: str = "/") -> HTMLResponse:
    error_html = f'<p class="error" role="alert">{html.escape(error)}</p>' if error else ""
    content = f"""<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover">
  <meta name="theme-color" content="#0f5132">
  <meta name="apple-mobile-web-app-capable" content="yes">
  <meta name="apple-mobile-web-app-status-bar-style" content="default">
  <meta name="apple-mobile-web-app-title" content="Ledgerly">
  <link rel="manifest" href="/manifest.webmanifest">
  <link rel="apple-touch-icon" href="/icons/icon-192.png">
  <title>Sign in — Ledgerly</title>
  <style>
    * {{ box-sizing: border-box; }}
    body {{ min-height: 100vh; margin: 0; display: grid; place-items: center; padding: 24px; color: #fff; background: linear-gradient(135deg, rgba(7, 24, 17, .68), rgba(11, 42, 30, .35)), url("https://res.cloudinary.com/dwpr0xrjq/image/upload/v1739686275/6d2d989c310abe67877ee53b4b600716_rnuws1.jpg") center / cover no-repeat fixed; font: 16px/1.5 ui-sans-serif, system-ui, -apple-system, "Segoe UI", sans-serif; }}
    .login-card {{ width: min(100%, 420px); padding: 36px; border: 1px solid rgba(255, 255, 255, .38); border-radius: 20px; background: rgba(255, 255, 255, .16); box-shadow: 0 24px 70px rgba(0, 0, 0, .3), inset 0 1px 0 rgba(255, 255, 255, .28); backdrop-filter: blur(22px) saturate(145%); -webkit-backdrop-filter: blur(22px) saturate(145%); }}
    .brand {{ display: flex; align-items: center; gap: 12px; margin-bottom: 30px; color: #fff; }}
    .brand img {{ width: 42px; height: 42px; object-fit: contain; }}
    .brand strong {{ font: 700 27px "Iowan Old Style", "Palatino Linotype", Palatino, Georgia, serif; }}
    h1 {{ margin: 0 0 7px; font: 700 30px "Iowan Old Style", "Palatino Linotype", Palatino, Georgia, serif; letter-spacing: -.03em; }}
    .intro {{ margin: 0 0 26px; color: rgba(255, 255, 255, .82); }}
    label {{ display: block; margin: 16px 0 7px; color: rgba(255, 255, 255, .94); font-size: 14px; font-weight: 650; }}
    input {{ width: 100%; min-height: 48px; padding: 11px 13px; border: 1px solid rgba(255, 255, 255, .42); border-radius: 9px; color: #fff; background: rgba(255, 255, 255, .14); font: inherit; }}
    input::placeholder {{ color: rgba(255, 255, 255, .7); }}
    input:focus {{ outline: 3px solid rgba(255, 255, 255, .24); border-color: rgba(255, 255, 255, .8); }}
    button {{ width: 100%; min-height: 48px; margin-top: 24px; border: 0; border-radius: 10px; color: #fff; background: #0f5132; font: inherit; font-size: 15px; font-weight: 650; cursor: pointer; }}
    button:hover {{ background: #146c43; }}
    .error {{ margin: 16px 0 0; color: #b3261e; font-size: 14px; }}
    .footnote {{ margin: 22px 0 0; color: rgba(255, 255, 255, .72); font-size: 12px; text-align: center; }}
    @supports not (backdrop-filter: blur(1px)) {{ .login-card {{ background: rgba(18, 38, 29, .92); }} }}
    @media (max-width: 480px) {{ .login-card {{ padding: 28px 22px; }} }}
  </style>
</head>
<body>
  <main class="login-card">
    <div class="brand"><img src="{LOGO_URL}" alt=""><strong>Ledgerly</strong></div>
    <h1>Welcome back</h1>
    <p class="intro">Sign in to access your statement workspace.</p>
    <form method="post" action="/auth/login">
      <input type="hidden" name="next" value="{html.escape(next_path, quote=True)}">
      <label for="username">Username</label>
      <input id="username" name="username" type="text" autocomplete="username" required autofocus>
      <label for="password">Password</label>
      <input id="password" name="password" type="password" autocomplete="current-password" required>
      {error_html}
      <button type="submit">Sign in</button>
    </form>
    <p class="footnote">Install with Share → Add to Home Screen on iPhone/iPad, or your browser's Install option on desktop.</p>
  </main>
</body>
</html>"""
    response = HTMLResponse(content, headers={"Cache-Control": "no-store"})
    return response


@app.get("/login", response_class=HTMLResponse)
async def login_page(request: Request, next: str = "/"):
    if _session_is_valid(request.cookies.get(SESSION_COOKIE)):
        return RedirectResponse(_safe_next_path(next), status_code=303)
    return _login_response(next_path=_safe_next_path(next))


@app.post("/auth/login")
async def authenticate(
    request: Request,
    username: str = Form(...),
    password: str = Form(...),
    next: str = Form(default="/"),
):
    username_matches = secrets.compare_digest(username.encode("utf-8"), LOGIN_USERNAME.encode("utf-8"))
    password_matches = secrets.compare_digest(password.encode("utf-8"), LOGIN_PASSWORD.encode("utf-8"))
    if not (username_matches and password_matches):
        response = _login_response("Incorrect username or password.", _safe_next_path(next))
        response.status_code = 401
        return response

    token = secrets.token_urlsafe(32)
    _sessions[token] = time.time() + SESSION_TTL_SECONDS
    response = RedirectResponse(_safe_next_path(next), status_code=303)
    response.set_cookie(
        SESSION_COOKIE,
        token,
        max_age=SESSION_TTL_SECONDS,
        httponly=True,
        samesite="lax",
        secure=request.url.scheme == "https",
        path="/",
    )
    return response


@app.post("/auth/logout")
async def logout(request: Request):
    token = request.cookies.get(SESSION_COOKIE)
    if token:
        _sessions.pop(token, None)
    response = RedirectResponse("/login", status_code=303)
    response.delete_cookie(SESSION_COOKIE, path="/", httponly=True, samesite="lax")
    return response


@app.get("/manifest.webmanifest")
async def pwa_manifest():
    return FileResponse(
        os.path.join(PWA_ASSET_DIRECTORY, "manifest.webmanifest"),
        media_type="application/manifest+json",
        headers={"Cache-Control": "public, max-age=3600"},
    )


@app.get("/service-worker.js")
async def pwa_service_worker():
    return FileResponse(
        os.path.join(PWA_ASSET_DIRECTORY, "service-worker.js"),
        media_type="application/javascript",
        headers={"Cache-Control": "no-cache"},
    )


@app.get("/offline.html")
async def pwa_offline_page():
    return FileResponse(
        os.path.join(PWA_ASSET_DIRECTORY, "offline.html"),
        media_type="text/html",
        headers={"Cache-Control": "public, max-age=3600"},
    )


@app.get("/icons/{icon_name}")
async def pwa_icon(icon_name: str):
    icon_path = PWA_ICON_FILES.get(icon_name)
    if not icon_path:
        raise HTTPException(404, "Icon not found.")
    return FileResponse(
        icon_path,
        media_type="image/png",
        headers={"Cache-Control": "public, max-age=86400"},
    )


class PasswordRequired(Exception):
    pass


class InvalidPassword(Exception):
    pass


def decrypt_pdf(pdf_bytes: bytes, password: str | None = None) -> bytes:
    try:
        with pikepdf.open(io.BytesIO(pdf_bytes), password=password or '') as pdf:
            if not pdf.is_encrypted:
                return pdf_bytes
            output = io.BytesIO()
            pdf.save(output)
            return output.getvalue()
    except pikepdf.PasswordError as exc:
        if not password:
            raise PasswordRequired('This document requires a password.') from exc
        raise InvalidPassword('Incorrect PDF password.') from exc


_HEADER_ALIASES = {
    'transaction_date': (
        'transaction_date', 'Tran Date', 'Trx. Date', 'Transaction Date',
        'Op. Date', 'Txn Date', 'Trn Dt', 'Date', 'Transaction Dt',
    ),
    'value_date': (
        'value_date', 'Value Date', 'ValueDate', 'Clearing Date', 'Value Dt',
        'Effective Date',
    ),
    'description': (
        'description', 'Tran Particulars', 'Particulars', 'Transaction Details',
        'Narration', 'Transaction Description', 'Transaction Detail', 'Details', 'Memo',
    ),
    'reference': (
        'reference', 'Instrument Id', 'Instrument ID', 'CHQ NO', 'Cheque No',
        'Cheque Number', 'Reference No', 'Ref No', 'TXN', 'TXN NO',
        'Transaction ID', 'Transaction Reference',
    ),
    'debit': (
        'debit', 'Dr', 'Withdrawal', 'Withdrawals', 'Amount Debited',
        'Money Out', 'OUT', 'Debit Amount', 'Debit Amt', 'Expense',
    ),
    'credit': (
        'credit', 'Cr', 'Deposit', 'Deposits', 'Amount Credited',
        'Money In', 'IN', 'Credit Amount', 'Credit Amt', 'Income',
    ),
    'balance': (
        'balance', 'Running Balance', 'Available Balance', 'Closing Balance',
        'TOTAL BALANCE', 'Account Balance', 'Balance Amount',
        'Closing Balance Amount',
    ),
    'currency': ('currency', 'Ccy', 'Currency Code'),
    'transaction_type': ('Transaction Type', 'Txn Type', 'Type', 'Channel'),
    'branch': ('Branch', 'Branch Name', 'Branch Code'),
}


def _normalize_header(value):
    return ''.join(char for char in str(value).lower() if char.isalnum())


def _normalize_pdf_header(value):
    value = re.sub(r'(.)\1', r'\1', str(value))
    return _normalize_header(value)


_CANONICAL_HEADERS = {
    _normalize_header(alias): canonical
    for canonical, aliases in _HEADER_ALIASES.items()
    for alias in (canonical, *aliases)
}


def _header_fields(words):
    fields = {}
    max_width = min(4, len(words))
    for width in range(max_width, 0, -1):
        for start in range(len(words) - width + 1):
            label = ' '.join(word['text'] for word in words[start:start + width])
            canonical = _CANONICAL_HEADERS.get(_normalize_pdf_header(label))
            if canonical is None and _normalize_pdf_header(label) == 'value':
                canonical = 'value_date'
            if canonical and (canonical not in fields or canonical == 'balance'):
                fields[canonical] = (
                    words[start]['x0'] + words[start + width - 1]['x1']
                ) / 2
    return fields


def _pdf_word_rows(words, tolerance=3):
    rows = []
    current = []
    current_top = None
    for word in sorted(words, key=lambda item: (item['top'], item['x0'])):
        if current_top is None or abs(word['top'] - current_top) <= tolerance:
            current.append(word)
            current_top = word['top'] if current_top is None else (current_top + word['top']) / 2
        else:
            rows.append(sorted(current, key=lambda item: item['x0']))
            current = [word]
            current_top = word['top']
    if current:
        rows.append(sorted(current, key=lambda item: item['x0']))
    return rows


def _pdf_footer_word_ids(words):
    footer_pattern = re.compile(
        r'\b(?:balance brought forward|opening balance|closing balance|disclaimer|'
        r'balance at period|computer generated statement|totals?)\b|'
        r'\bpage\s+\d+\s+of\s+\d+\b',
        re.IGNORECASE,
    )
    return {
        id(word)
        for row in _pdf_word_rows(words)
        if footer_pattern.search(' '.join(word['text'] for word in row))
        for word in row
    }


def _find_pdf_column_headers(page_words):
    for words in page_words:
        rows = _pdf_word_rows(words)
        for row in rows:
            fields = _header_fields(row)
            if all(name in fields for name in ('transaction_date', 'value_date', 'debit', 'credit', 'balance')):
                return fields, row[0]['top']

    for words in page_words:
        rows = _pdf_word_rows(words)
        for start_index in range(max(0, len(rows) - 2)):
            header_rows = rows[start_index:start_index + 3]
            if not header_rows or header_rows[0][0]['top'] > 500:
                continue
            band = [word for row in header_rows for word in row]
            labels = [
                (re.sub(r'(.)\1', r'\1', word['text']).lower().rstrip(':'),
                 (word['x0'] + word['x1']) / 2, word['top'])
                for word in band
            ]
            fields = {}
            on_word = next((item for item in labels if item[0] == 'on'), None)
            clearing_word = next((item for item in labels if item[0] == 'clearing'), None)
            date_words = [item for item in labels if item[0] == 'date']
            if on_word and date_words:
                txn_date_word = min(date_words, key=lambda item: abs(item[1] - on_word[1]))
                fields['transaction_date'] = (on_word[1] + txn_date_word[1]) / 2
                if clearing_word and len(date_words) > 1:
                    remaining_dates = [item for item in date_words if item != txn_date_word]
                    value_date_word = min(remaining_dates, key=lambda item: abs(item[1] - clearing_word[1]))
                    fields['value_date'] = (clearing_word[1] + value_date_word[1]) / 2

            for canonical, label_set in {
                'description': {'particulars', 'description', 'details'},
                'credit': {'in', 'credit', 'cr'},
                'debit': {'out', 'debit', 'dr'},
                'balance': {'balance'},
            }.items():
                matches = [item for item in labels if item[0] in label_set]
                if matches:
                    fields[canonical] = matches[-1][1] if canonical == 'balance' else matches[0][1]

            if all(name in fields for name in ('transaction_date', 'value_date', 'debit', 'credit', 'balance')):
                return fields, header_rows[0][0]['top']
    return {}, None


def _cleanup_expired_workdirs():
    for job_id, workdir in list(_workdirs.items()):
        if _jobs.get(job_id) is None:
            shutil.rmtree(workdir, ignore_errors=True)
            _workdirs.pop(job_id, None)


def _set_job_progress(job_id, stage, progress, message):
    job = _jobs.get(job_id)
    if job is None:
        return
    job['stage'] = stage
    job['progress'] = max(0, min(100, int(progress)))
    job['message'] = message

BASE_HTML = """<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover">
<meta name="theme-color" content="#0f5132">
<meta name="apple-mobile-web-app-capable" content="yes">
<meta name="apple-mobile-web-app-status-bar-style" content="default">
<meta name="apple-mobile-web-app-title" content="Ledgerly">
<link rel="manifest" href="/manifest.webmanifest">
<link rel="apple-touch-icon" href="/icons/icon-192.png">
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
  .logout-form {{ margin-left:auto; }}
  .logout-btn {{ min-height:38px; padding:8px 13px; border:1px solid var(--line-2); border-radius:9px; color:var(--green); background:#fff; font:600 13px ui-sans-serif,system-ui,sans-serif; cursor:pointer; }}
  .logout-btn:hover {{ background:var(--green-tint); }}
  .pwa-install-btn {{ min-height:38px; padding:8px 13px; border:1px solid var(--green-2); border-radius:9px; color:#fff; background:var(--green); font:600 13px ui-sans-serif,system-ui,sans-serif; cursor:pointer; }}
  .pwa-install-btn:hover {{ background:var(--green-2); }}
  .pwa-install-btn[hidden] {{ display:none; }}
  @media (max-width:420px) {{ .header-inner {{ gap:8px; }} .brand {{ gap:6px; }} .brand img {{ height:30px; }} .brand .name {{ font-size:19px; }} .logout-btn,.pwa-install-btn {{ padding:7px 8px; font-size:11px; }} }}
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
    .analysis-head {{ display:flex; align-items:flex-end; justify-content:space-between; gap:20px; margin-bottom:22px; }}
    .analysis-head h1 {{ margin-bottom:4px; }}
    .analysis-head .lead {{ margin-bottom:0; }}
    .analysis-meta {{ color:var(--muted); font-size:12px; font-family:ui-monospace,monospace; }}
    .analysis-kpis {{ grid-template-columns:repeat(4,minmax(0,1fr)); margin:0 0 18px; }}
    .analysis-kpis .kpi {{ min-width:0; border-radius:8px; box-shadow:none; }}
    .analysis-layout {{ display:grid; grid-template-columns:minmax(0,1.65fr) minmax(270px,1fr); gap:16px; align-items:stretch; }}
    .analysis-side {{ display:grid; gap:16px; grid-template-rows:1fr 1fr; }}
    .chart-panel {{ min-width:0; padding:18px 20px; background:#fff; border:1px solid var(--line); border-radius:8px; }}
    .chart-panel h2 {{ margin:0; font:700 17px ui-sans-serif,system-ui,sans-serif; letter-spacing:0; }}
    .chart-caption {{ margin:3px 0 12px; color:var(--muted); font-size:12px; }}
    .chart-svg {{ display:block; width:100%; height:auto; overflow:visible; }}
    .chart-legend {{ display:flex; flex-wrap:wrap; gap:14px; color:var(--ink-2); font-size:12px; }}
    .chart-legend span {{ display:inline-flex; align-items:center; gap:6px; }}
    .legend-swatch {{ width:9px; height:9px; border-radius:2px; display:inline-block; }}
    .chart-controls {{ display:flex; flex-wrap:wrap; gap:8px; margin:0 0 8px; }}
    .chart-controls label {{ display:inline-flex; align-items:center; gap:6px; padding:5px 8px; border:1px solid var(--line); border-radius:5px; background:#fff; color:var(--ink-2); font-size:11px; font-weight:700; cursor:pointer; }}
    .chart-controls input {{ width:14px; height:14px; margin:0; accent-color:var(--green-2); }}
    .chart-controls .legend-swatch {{ width:8px; height:8px; }}
    .analysis-table {{ margin-top:18px; }}
    .analysis-table table {{ min-width:620px; }}
    .empty-analysis {{ padding:30px 24px; border:1px dashed var(--line-2); border-radius:8px; background:rgba(255,255,255,.82); }}
    .empty-analysis h2 {{ margin-top:0; }}
    .visualization-grid {{ display:grid; grid-template-columns:minmax(0,1.5fr) minmax(280px,1fr); gap:16px; margin-top:16px; }}
    .visualization-grid .wide {{ grid-column:1 / -1; }}
    .entry-shell {{ max-width:1200px; margin:0 auto; }}
    body:has(.entry-shell)::after {{ opacity:.08; }}
    .entry-topline {{ display:flex; align-items:center; justify-content:space-between; gap:16px; padding:6px 0 20px; color:var(--muted); font-size:12px; }}
    .live-mark {{ display:inline-flex; align-items:center; gap:8px; text-transform:uppercase; font-weight:700; }}
    .live-mark i {{ width:8px; height:8px; border-radius:50%; background:#4d8d69; box-shadow:0 0 0 4px #dceee2; }}
    .entry-intro {{ max-width:760px; padding:20px 0 26px; animation:entry-rise .55s ease-out both; }}
    .entry-intro h1 {{ max-width:720px; margin-bottom:12px; font-size:44px; line-height:1.04; }}
    .entry-intro .lead {{ max-width:660px; }}
    .entry-actions {{ display:flex; align-items:center; flex-wrap:wrap; gap:12px; margin-top:22px; }}
    .entry-note {{ color:var(--muted); font-size:12px; }}
    .scenario-board {{ overflow:hidden; background:#fff; border:1px solid var(--line); border-radius:10px; box-shadow:0 18px 45px -35px rgba(18,50,34,.5); animation:entry-rise .65s .08s ease-out both; }}
    .scenario-top {{ display:flex; align-items:center; justify-content:space-between; gap:12px; padding:15px 20px; border-bottom:1px solid var(--line); }}
    .scenario-title {{ display:flex; align-items:center; gap:10px; color:var(--ink); font-size:14px; font-weight:750; }}
    .scenario-tag {{ padding:5px 8px; border-radius:4px; background:#fdf1de; color:#8d5508; font-size:10px; font-weight:800; letter-spacing:.04em; text-transform:uppercase; }}
    .scenario-period {{ color:var(--muted); font-size:12px; }}
    .scenario-stats {{ display:grid; grid-template-columns:repeat(4,minmax(0,1fr)); border-bottom:1px solid var(--line); }}
    .scenario-stat {{ min-width:0; padding:16px 20px; border-right:1px solid var(--line); }}
    .scenario-stat:last-child {{ border-right:0; }}
    .scenario-stat span {{ display:block; color:var(--muted); font-size:11px; font-weight:700; text-transform:uppercase; }}
    .scenario-stat strong {{ display:block; margin-top:6px; color:var(--ink); font:600 21px ui-monospace,monospace; white-space:nowrap; }}
    .scenario-stat small {{ display:block; margin-top:3px; color:var(--muted); font-size:11px; }}
    .scenario-charts {{ display:grid; grid-template-columns:minmax(0,1.6fr) minmax(250px,.8fr); gap:0; }}
    .scenario-chart {{ min-width:0; padding:18px 20px; }}
    .scenario-chart + .scenario-chart {{ border-left:1px solid var(--line); }}
    .scenario-chart h2 {{ margin:0; font:700 14px ui-sans-serif,system-ui,sans-serif; letter-spacing:0; }}
    .scenario-chart p {{ margin:3px 0 10px; color:var(--muted); font-size:11px; }}
    .scenario-footer {{ display:flex; align-items:center; justify-content:space-between; gap:16px; padding:13px 20px; background:#f8faf8; border-top:1px solid var(--line); color:var(--muted); font-size:11px; }}
    .entry-lower {{ display:grid; grid-template-columns:1.2fr 1fr 1fr; gap:20px; margin-top:26px; padding:20px 0 4px; border-top:1px solid var(--line); }}
    .entry-lower h2 {{ margin:0 0 6px; font:750 14px ui-sans-serif,system-ui,sans-serif; letter-spacing:0; }}
    .entry-lower p {{ margin:0; color:var(--muted); font-size:12px; }}
    .entry-lower a {{ display:inline-block; margin-top:9px; font-size:12px; font-weight:700; }}
    .flow-step {{ display:flex; align-items:center; gap:9px; margin-top:10px; color:var(--ink-2); font-size:12px; font-weight:650; }}
    .flow-step b {{ display:grid; place-items:center; width:22px; height:22px; border-radius:50%; background:#e7f2ec; color:var(--green); font-size:11px; }}
    @keyframes entry-rise {{ from {{ opacity:0; transform:translateY(12px); }} to {{ opacity:1; transform:translateY(0); }} }}
    .dashboard-page {{ --dash-bg:#070b13; --dash-panel:#0d1522; --dash-panel-raised:#111c2c; --dash-line:rgba(127,179,211,.14); --dash-cyan:#54e4e0; --dash-violet:#ae8aff; --dash-lime:#b7f477; --dash-text:#e7f0fa; --dash-muted:#899bb2; color:var(--dash-text); background-color:var(--dash-bg); background-image:radial-gradient(ellipse at 12% 0%,rgba(42,172,192,.12),transparent 38%),radial-gradient(ellipse at 92% 8%,rgba(130,92,218,.12),transparent 34%),linear-gradient(180deg,#070b13,#0a101b 58%,#070b13); background-attachment:fixed; }}
    body.dashboard-page:has(.entry-shell)::after {{ opacity:.18; mix-blend-mode:screen; }}
    .dashboard-page::before {{ content:""; position:fixed; inset:0; z-index:-1; pointer-events:none; background-image:linear-gradient(rgba(84,228,224,.025) 1px,transparent 1px),linear-gradient(90deg,rgba(84,228,224,.025) 1px,transparent 1px); background-size:42px 42px; mask-image:linear-gradient(to bottom,black,transparent 86%); }}
    .dashboard-page .site-header {{ background:rgba(7,11,19,.78); border-color:var(--dash-line); }}
    .dashboard-page .header-inner {{ max-width:1320px; }}
    .dashboard-page .menu-toggle {{ color:var(--dash-cyan); background:var(--dash-panel); border-color:var(--dash-line); }}
    .dashboard-page .brand {{ color:var(--dash-text); }}
    .dashboard-page .brand img {{ filter:brightness(1.35) saturate(1.15) drop-shadow(0 0 8px rgba(84,228,224,.18)); }}
    .dashboard-page .brand .name {{ font-family:ui-sans-serif,system-ui,-apple-system,"Segoe UI",sans-serif; letter-spacing:-.04em; }}
    .dashboard-page .brand .tag {{ color:var(--dash-muted); border-color:var(--dash-line); }}
    .dashboard-page .app-sidebar {{ background:rgba(11,17,28,.97); border-color:var(--dash-line); }}
    .dashboard-page .side-nav a {{ color:var(--dash-muted); }}
    .dashboard-page .side-nav a:hover,.dashboard-page .side-nav a[aria-current="page"] {{ color:var(--dash-cyan); background:rgba(84,228,224,.09); }}
    .dashboard-page .sidebar-credit {{ color:var(--dash-muted); border-color:var(--dash-line); }}
    .dashboard-page main {{ max-width:1320px; padding-top:34px; }}
    .dashboard-page h1,.dashboard-page h2,.dashboard-page h3 {{ font-family:ui-sans-serif,system-ui,-apple-system,"Segoe UI",sans-serif; }}
    .dashboard-page .entry-shell {{ max-width:none; }}
    .dashboard-page .entry-topline {{ padding-bottom:14px; color:var(--dash-muted); font:11px ui-monospace,"SF Mono",Menlo,monospace; letter-spacing:.08em; text-transform:uppercase; }}
    .dashboard-page .live-mark {{ color:var(--dash-cyan); }}
    .dashboard-page .live-mark i {{ background:var(--dash-lime); box-shadow:0 0 0 4px rgba(183,244,119,.1),0 0 16px rgba(183,244,119,.5); animation:dashboard-pulse 2s ease-in-out infinite; }}
    .dashboard-page .entry-hero {{ display:grid; grid-template-columns:minmax(0,1.15fr) minmax(290px,.85fr); align-items:center; gap:clamp(28px,5vw,76px); padding:4px 0 30px; }}
    .dashboard-page .entry-intro {{ max-width:850px; padding:24px 0; }}
    .dashboard-page .entry-intro h1 {{ max-width:800px; margin-bottom:14px; font-size:clamp(38px,5.3vw,64px); line-height:1.02; letter-spacing:-.055em; }}
    .dashboard-page .entry-intro h1 span {{ color:var(--dash-cyan); background:linear-gradient(100deg,#54e4e0 8%,#a7f2e7 48%,#ae8aff 100%); background-clip:text; -webkit-text-fill-color:transparent; filter:drop-shadow(0 0 24px rgba(84,228,224,.16)); }}
    .dashboard-page .entry-intro .lead {{ max-width:640px; color:#aab8ca; font-size:16px; }}
    .dashboard-page .entry-actions {{ gap:14px; }}
    .dashboard-page .btn {{ color:#071318; background:linear-gradient(135deg,#83f2dd,#58d5d9); border:1px solid rgba(125,244,229,.48); box-shadow:0 8px 26px -12px rgba(84,228,224,.6); transition:transform .18s ease,filter .18s ease,box-shadow .18s ease; }}
    .dashboard-page .btn:hover {{ transform:translateY(-2px); filter:brightness(1.08); box-shadow:0 12px 30px -12px rgba(84,228,224,.62); }}
    .dashboard-page .btn.secondary {{ color:var(--dash-text); background:rgba(17,28,44,.78); border-color:var(--dash-line); box-shadow:none; }}
    .dashboard-page .btn.secondary:hover {{ color:var(--dash-cyan); border-color:rgba(84,228,224,.4); }}
    .dashboard-page .entry-note {{ color:var(--dash-muted); font:11px ui-monospace,"SF Mono",Menlo,monospace; }}
    .dashboard-page .hero-signal {{ position:relative; display:grid; place-items:center; min-height:310px; overflow:hidden; border:1px solid var(--dash-line); border-radius:22px; background:radial-gradient(ellipse at 50% 48%,rgba(84,228,224,.1),transparent 43%),linear-gradient(rgba(84,228,224,.035) 1px,transparent 1px),linear-gradient(90deg,rgba(84,228,224,.035) 1px,transparent 1px),linear-gradient(145deg,rgba(15,26,41,.96),rgba(8,14,24,.88)); background-size:auto,28px 28px,28px 28px,auto; box-shadow:inset 0 0 60px rgba(84,228,224,.035),0 24px 54px -40px rgba(84,228,224,.32); }}
    .dashboard-page .hero-signal::before,.dashboard-page .hero-signal::after {{ content:""; position:absolute; border:1px solid rgba(84,228,224,.08); border-radius:50%; }}
    .dashboard-page .hero-signal::before {{ width:270px; height:270px; }}
    .dashboard-page .hero-signal::after {{ width:210px; height:210px; border-style:dashed; border-color:rgba(174,138,255,.2); animation:dashboard-orbit 36s linear infinite; }}
    .dashboard-page .signal-core {{ position:relative; z-index:1; display:grid; place-items:center; width:112px; height:112px; border:1px solid rgba(84,228,224,.38); border-radius:50%; background:radial-gradient(circle at 35% 30%,rgba(84,228,224,.2),transparent 60%),#0c1826; box-shadow:0 0 35px rgba(84,228,224,.14),inset 0 0 24px rgba(84,228,224,.1); }}
    .dashboard-page .signal-core::before {{ content:""; position:absolute; inset:-10px; border:1px solid rgba(84,228,224,.12); border-radius:50%; }}
    .dashboard-page .signal-core svg {{ width:42px; height:42px; fill:none; stroke:var(--dash-cyan); stroke-width:1.35; stroke-linecap:round; stroke-linejoin:round; filter:drop-shadow(0 0 8px rgba(84,228,224,.45)); }}
    .dashboard-page .signal-orbit {{ position:absolute; z-index:1; width:244px; height:244px; border:1px solid rgba(84,228,224,.15); border-radius:50%; animation:dashboard-orbit 24s linear infinite; }}
    .dashboard-page .signal-orbit::before,.dashboard-page .signal-orbit::after {{ content:""; position:absolute; width:8px; height:8px; border-radius:50%; background:var(--dash-cyan); box-shadow:0 0 14px var(--dash-cyan); }}
    .dashboard-page .signal-orbit::before {{ top:31px; left:31px; }}
    .dashboard-page .signal-orbit::after {{ right:16px; bottom:54px; width:6px; height:6px; background:var(--dash-violet); box-shadow:0 0 14px var(--dash-violet); }}
    .dashboard-page .signal-chip {{ position:absolute; z-index:2; display:grid; gap:3px; padding:9px 12px; border:1px solid rgba(127,179,211,.18); border-radius:10px; background:rgba(8,15,25,.86); box-shadow:0 10px 22px rgba(0,0,0,.2); backdrop-filter:blur(10px); }}
    .dashboard-page .signal-chip span {{ color:var(--dash-muted); font:9px ui-monospace,"SF Mono",Menlo,monospace; letter-spacing:.1em; }}
    .dashboard-page .signal-chip strong {{ color:var(--dash-text); font-size:11px; font-weight:600; }}
    .dashboard-page .signal-chip.ingest {{ top:16%; left:5%; }}
    .dashboard-page .signal-chip.review {{ top:44%; right:3%; }}
    .dashboard-page .signal-chip.export {{ bottom:12%; left:12%; }}
    .dashboard-page .scenario-board {{ position:relative; border-color:var(--dash-line); border-radius:20px; background:rgba(11,17,28,.83); box-shadow:0 26px 72px -42px rgba(0,0,0,.92),0 0 48px rgba(84,228,224,.04); backdrop-filter:blur(16px); }}
    .dashboard-page .scenario-board::before {{ content:""; position:absolute; top:0; left:12%; right:12%; height:1px; background:linear-gradient(90deg,transparent,rgba(84,228,224,.58),transparent); }}
    .dashboard-page .scenario-top {{ padding:18px 22px; border-color:var(--dash-line); }}
    .dashboard-page .scenario-title {{ color:var(--dash-text); font-size:15px; }}
    .dashboard-page .scenario-tag {{ border:1px solid rgba(174,138,255,.2); border-radius:999px; background:rgba(174,138,255,.1); color:#c2aaff; font:10px ui-monospace,"SF Mono",Menlo,monospace; letter-spacing:.06em; }}
    .dashboard-page .scenario-period {{ color:var(--dash-muted); font:10px ui-monospace,"SF Mono",Menlo,monospace; letter-spacing:.06em; }}
    .dashboard-page .scenario-stats {{ gap:12px; padding:16px 18px 18px; border-color:var(--dash-line); }}
    .dashboard-page .scenario-stat {{ position:relative; overflow:hidden; padding:16px 18px; border:1px solid var(--dash-line); border-radius:14px; background:linear-gradient(145deg,rgba(20,33,51,.88),rgba(12,21,34,.76)); transition:transform .2s ease,border-color .2s ease,box-shadow .2s ease; }}
    .dashboard-page .scenario-stat::before {{ content:""; position:absolute; top:0; left:14px; right:14px; height:1px; background:linear-gradient(90deg,transparent,var(--dash-cyan),transparent); opacity:.5; }}
    .dashboard-page .scenario-stat:nth-child(2)::before {{ background:linear-gradient(90deg,transparent,var(--dash-violet),transparent); }}
    .dashboard-page .scenario-stat:nth-child(3)::before {{ background:linear-gradient(90deg,transparent,var(--dash-lime),transparent); }}
    .dashboard-page .scenario-stat:nth-child(4)::before {{ background:linear-gradient(90deg,transparent,#79aaff,transparent); }}
    .dashboard-page .scenario-stat:hover {{ transform:translateY(-3px); border-color:rgba(84,228,224,.36); box-shadow:0 12px 30px -18px rgba(84,228,224,.3); }}
    .dashboard-page .scenario-stat:last-child {{ border-right:1px solid var(--dash-line); }}
    .dashboard-page .scenario-stat-top {{ display:flex; align-items:center; justify-content:space-between; gap:10px; }}
    .dashboard-page .scenario-stat-top svg {{ width:22px; height:22px; flex:none; fill:none; stroke:var(--dash-cyan); stroke-width:1.6; stroke-linecap:round; stroke-linejoin:round; opacity:.9; }}
    .dashboard-page .scenario-stat:nth-child(2) .scenario-stat-top svg {{ stroke:var(--dash-violet); }}
    .dashboard-page .scenario-stat:nth-child(3) .scenario-stat-top svg {{ stroke:var(--dash-lime); }}
    .dashboard-page .scenario-stat:nth-child(4) .scenario-stat-top svg {{ stroke:#79aaff; }}
    .dashboard-page .scenario-stat span {{ color:var(--dash-muted); font-size:10px; letter-spacing:.1em; }}
    .dashboard-page .scenario-stat strong {{ color:var(--dash-cyan); font:600 clamp(17px,2vw,24px) ui-monospace,"SF Mono",Menlo,monospace; letter-spacing:-.045em; }}
    .dashboard-page .scenario-stat:nth-child(2) strong {{ color:var(--dash-violet); }}
    .dashboard-page .scenario-stat:nth-child(3) strong {{ color:var(--dash-lime); }}
    .dashboard-page .scenario-stat small {{ color:var(--dash-muted); font-size:11px; }}
    .dashboard-page .scenario-charts {{ grid-template-columns:repeat(2,minmax(0,1fr)); gap:14px; padding:0 18px 18px; }}
    .dashboard-page .scenario-chart {{ padding:18px; border:1px solid var(--dash-line); border-radius:14px; background:rgba(15,24,38,.78); }}
    .dashboard-page .scenario-chart + .scenario-chart {{ border-left:1px solid var(--dash-line); }}
    .dashboard-page .scenario-chart h2 {{ color:var(--dash-text); font-size:14px; }}
    .dashboard-page .scenario-chart p {{ color:var(--dash-muted); font-size:11px; }}
    .dashboard-page .scenario-chart .chart-caption {{ color:var(--dash-muted); }}
    .dashboard-page .scenario-chart .chart-legend {{ color:#bdcad9; font-size:11px; }}
    .dashboard-page .scenario-chart .chart-legend b {{ color:var(--dash-text); }}
    .dashboard-page .scenario-chart .chart-controls {{ gap:7px; }}
    .dashboard-page .scenario-chart .chart-controls label {{ border-color:var(--dash-line); border-radius:7px; background:rgba(255,255,255,.025); color:#bdcad9; }}
    .dashboard-page .scenario-chart .chart-controls input {{ accent-color:var(--dash-cyan); }}
    .dashboard-page .scenario-chart .flow-step {{ color:#bdcad9; }}
    .dashboard-page .scenario-chart .flow-step b {{ color:var(--dash-cyan); background:rgba(84,228,224,.1); font-family:ui-monospace,"SF Mono",Menlo,monospace; }}
    .dashboard-page .scenario-footer {{ background:rgba(7,12,20,.62); border-color:var(--dash-line); color:var(--dash-muted); }}
    .dashboard-page .scenario-footer a,.dashboard-page .entry-lower a {{ color:var(--dash-cyan); }}
    .dashboard-page .entry-lower {{ gap:14px; border-color:var(--dash-line); }}
    .dashboard-page .entry-lower > div {{ padding:18px; border:1px solid var(--dash-line); border-radius:14px; background:rgba(13,21,34,.72); }}
    .dashboard-page .entry-lower > div {{ transition:transform .2s ease,border-color .2s ease,background .2s ease; }}
    .dashboard-page .entry-lower > div:hover {{ transform:translateY(-2px); border-color:rgba(84,228,224,.28); background:rgba(17,28,44,.82); }}
    .dashboard-page .entry-lower h2 {{ color:var(--dash-text); }}
    .dashboard-page .entry-lower p {{ color:var(--dash-muted); }}
    .dashboard-page :focus-visible {{ outline-color:var(--dash-cyan); }}
    .dashboard-page .entry-topline {{ position:relative; border-bottom:1px solid var(--dash-line); }}
    .dashboard-page .entry-topline::after {{ content:""; position:absolute; right:0; bottom:-1px; width:clamp(72px,12vw,160px); height:1px; background:linear-gradient(90deg,transparent,var(--dash-cyan)); opacity:.7; }}
    .dashboard-page .hero-signal {{ animation:dashboard-signal-breathe 8s ease-in-out infinite; }}
    .dashboard-page .signal-core {{ animation:dashboard-core-pulse 3.4s ease-in-out infinite; }}
    .dashboard-page .signal-chip {{ transition:border-color .2s ease,transform .2s ease,box-shadow .2s ease; }}
    .dashboard-page .hero-signal:hover .signal-chip {{ border-color:rgba(84,228,224,.32); box-shadow:0 10px 24px rgba(0,0,0,.26),0 0 18px rgba(84,228,224,.08); }}
    .dashboard-page .scenario-board {{ isolation:isolate; }}
    .dashboard-page .scenario-board::after {{ content:""; position:absolute; z-index:0; top:0; bottom:0; left:-36%; width:28%; pointer-events:none; background:linear-gradient(90deg,transparent,rgba(84,228,224,.045),transparent); transform:skewX(-18deg); animation:dashboard-sweep 12s ease-in-out infinite; }}
    .dashboard-page .scenario-board > * {{ position:relative; z-index:1; }}
    .dashboard-page .scenario-chart {{ transition:border-color .2s ease,background .2s ease,box-shadow .2s ease,transform .2s ease; }}
    .dashboard-page .scenario-chart:hover {{ transform:translateY(-2px); border-color:rgba(84,228,224,.28); background:rgba(17,28,44,.88); box-shadow:0 14px 34px -24px rgba(84,228,224,.3); }}
    .dashboard-page .scenario-stat {{ animation:dashboard-rise .55s ease-out backwards; }}
    .dashboard-page .scenario-stat:nth-child(2) {{ animation-delay:.08s; }}
    .dashboard-page .scenario-stat:nth-child(3) {{ animation-delay:.16s; }}
    .dashboard-page .scenario-stat:nth-child(4) {{ animation-delay:.24s; }}
    .dashboard-page .entry-lower > div {{ position:relative; overflow:hidden; }}
    .dashboard-page .entry-lower > div::before {{ content:""; position:absolute; top:0; left:18px; right:18px; height:1px; background:linear-gradient(90deg,transparent,rgba(84,228,224,.48),transparent); opacity:.55; }}
    @keyframes dashboard-pulse {{ 50% {{ opacity:.55; box-shadow:0 0 0 6px rgba(183,244,119,.04),0 0 8px rgba(183,244,119,.25); }} }}
    @keyframes dashboard-orbit {{ to {{ transform:rotate(360deg); }} }}
    @keyframes dashboard-signal-breathe {{ 50% {{ box-shadow:inset 0 0 76px rgba(84,228,224,.055),0 24px 60px -38px rgba(84,228,224,.42); }} }}
    @keyframes dashboard-core-pulse {{ 50% {{ box-shadow:0 0 48px rgba(84,228,224,.24),inset 0 0 30px rgba(84,228,224,.15); }} }}
    @keyframes dashboard-sweep {{ 0%,12% {{ left:-36%; opacity:0; }} 24% {{ opacity:.8; }} 54%,100% {{ left:120%; opacity:0; }} }}
    @keyframes dashboard-rise {{ from {{ opacity:0; transform:translateY(8px); }} to {{ opacity:1; transform:translateY(0); }} }}
    @media (max-width:900px) {{ .dashboard-page .scenario-stats {{ grid-template-columns:repeat(2,minmax(0,1fr)); }} .dashboard-page .scenario-stat:nth-child(2) {{ border-right:1px solid var(--dash-line); }} .dashboard-page .scenario-stat:nth-child(2n) {{ border-right:1px solid var(--dash-line); }} .dashboard-page .scenario-charts {{ grid-template-columns:1fr; }} }}
    @media (max-width:720px) {{ .dashboard-page main {{ padding-top:22px; }} .dashboard-page .entry-hero {{ grid-template-columns:1fr; gap:14px; padding-bottom:24px; }} .dashboard-page .entry-intro {{ padding:8px 0 4px; }} .dashboard-page .entry-intro h1 {{ font-size:clamp(36px,9vw,52px); }} .dashboard-page .hero-signal {{ min-height:270px; }} .dashboard-page .scenario-stat:nth-child(2n) {{ border-right:1px solid var(--dash-line); }} }}
    @media (max-width:480px) {{ .dashboard-page .entry-topline {{ font-size:9px; letter-spacing:.04em; }} .dashboard-page .hero-signal {{ min-height:235px; }} .dashboard-page .hero-signal::before {{ width:220px; height:220px; }} .dashboard-page .hero-signal::after {{ width:176px; height:176px; }} .dashboard-page .signal-orbit {{ width:202px; height:202px; }} .dashboard-page .signal-chip {{ padding:7px 9px; }} .dashboard-page .signal-chip.ingest {{ left:3%; }} .dashboard-page .signal-chip.review {{ right:2%; }} .dashboard-page .signal-chip.export {{ left:5%; }} .dashboard-page .scenario-stats {{ grid-template-columns:1fr 1fr; gap:8px; padding:12px; }} .dashboard-page .scenario-stat {{ padding:13px 12px; }} .dashboard-page .scenario-period {{ font-size:9px; }} .dashboard-page .scenario-chart {{ padding:14px; }} .dashboard-page .entry-lower > div {{ padding:15px; }} }}
    @media (prefers-reduced-motion:reduce) {{ .dashboard-page .live-mark i,.dashboard-page .hero-signal::after,.dashboard-page .signal-orbit,.dashboard-page .hero-signal,.dashboard-page .signal-core,.dashboard-page .scenario-board::after,.dashboard-page .scenario-stat {{ animation:none; }} .dashboard-page .scenario-stat,.dashboard-page .entry-lower > div,.dashboard-page .scenario-chart,.dashboard-page .signal-chip,.dashboard-page .btn {{ transition:none; }} }}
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
  dialog {{ width:min(440px,calc(100% - 32px)); max-width:calc(100% - 32px); margin:auto; padding:0; color:var(--ink); border:1px solid rgba(255,255,255,.72); border-radius:20px; background:linear-gradient(145deg,rgba(255,255,255,.88),rgba(231,242,236,.72)); box-shadow:0 28px 80px rgba(8,24,16,.3),inset 0 1px 0 rgba(255,255,255,.78); backdrop-filter:blur(24px) saturate(155%); -webkit-backdrop-filter:blur(24px) saturate(155%); }}
  dialog[open] {{ animation:modal-appear .2s cubic-bezier(.2,.8,.2,1) both; }}
  dialog::backdrop {{ background:rgba(9,24,16,.44); backdrop-filter:blur(8px) saturate(115%); }}
  dialog form {{ display:grid; gap:12px; padding:26px; }}
  dialog h2 {{ margin:0; font-family:"Iowan Old Style","Palatino Linotype",Palatino,Georgia,serif; font-size:25px; line-height:1.2; }}
  dialog p {{ margin:0; color:var(--muted); }}
  dialog label {{ color:var(--ink-2); font-size:13px; font-weight:700; }}
  dialog input {{ width:100%; padding:12px 13px; border:1px solid rgba(15,81,50,.18); border-radius:10px; background:rgba(255,255,255,.72); font:inherit; box-shadow:inset 0 1px 2px rgba(16,40,28,.05); }}
  dialog .btn-row {{ justify-content:flex-end; margin-top:8px; }}
  @keyframes modal-appear {{ from {{ opacity:0; transform:translateY(8px) scale(.98); }} to {{ opacity:1; transform:translateY(0) scale(1); }} }}
  @supports not (backdrop-filter:blur(1px)) {{ dialog {{ background:rgba(246,250,247,.98); }} }}
  @media (max-width:480px) {{ dialog form {{ padding:22px; }} }}
  @media (prefers-reduced-motion:reduce) {{ dialog[open] {{ animation:none; }} }}
  .welcome-dialog {{ width:min(760px,calc(100% - 28px)); max-width:calc(100% - 28px); max-height:calc(100dvh - 28px); overflow:auto; padding:0; border:1px solid rgba(84,228,224,.36); border-radius:20px; color:#e7f0fa; background:linear-gradient(145deg,rgba(17,28,44,.94),rgba(7,12,20,.96)); box-shadow:0 30px 100px rgba(0,0,0,.62),0 0 42px rgba(84,228,224,.1),inset 0 1px 0 rgba(255,255,255,.1); backdrop-filter:blur(24px) saturate(145%); -webkit-backdrop-filter:blur(24px) saturate(145%); }}
  .welcome-dialog::backdrop {{ background:rgba(3,8,15,.78); backdrop-filter:blur(9px) saturate(120%); }}
  .welcome-dialog[open] {{ animation:modal-appear .24s cubic-bezier(.2,.8,.2,1) both; }}
  .welcome-dialog form {{ display:grid; justify-items:center; gap:0; padding:12px; }}
  .welcome-dialog picture {{ display:block; width:100%; }}
  .welcome-dialog img {{ display:block; width:100%; max-height:calc(100dvh - 112px); object-fit:contain; border-radius:12px; }}
  .welcome-dialog-actions {{ display:flex; justify-content:flex-end; width:100%; gap:10px; padding:12px 4px 2px; }}
  .welcome-dialog-actions .btn.secondary {{ color:#bdcad9; background:rgba(17,28,44,.8); border-color:rgba(127,179,211,.24); }}
  .welcome-dialog-actions .btn.secondary:hover {{ color:#54e4e0; border-color:rgba(84,228,224,.4); }}
  @media (max-width:700px) {{ .welcome-dialog {{ width:min(455px,calc(100% - 20px)); max-width:calc(100% - 20px); max-height:calc(100dvh - 20px); border-radius:16px; }} .welcome-dialog form {{ padding:9px; }} .welcome-dialog img {{ max-height:calc(100dvh - 88px); border-radius:10px; }} .welcome-dialog-actions {{ padding:9px 2px 1px; }} }}
  @media (max-height:520px) {{ .welcome-dialog img {{ max-height:calc(100dvh - 94px); }} .welcome-dialog form {{ padding:8px; }} }}
  @media (prefers-reduced-motion:reduce) {{ .welcome-dialog[open] {{ animation:none; }} }}
  .visually-hidden {{ position:absolute; width:1px; height:1px; padding:0; margin:-1px; overflow:hidden; clip:rect(0,0,0,0); white-space:nowrap; border:0; }}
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
    .stage-list {{ display:grid; grid-template-columns:repeat(5,minmax(0,1fr)); gap:8px; margin:24px 0 0; padding:0; list-style:none; }}
    .stage-list li {{ padding:9px 5px; border-top:3px solid var(--line-2); color:var(--muted); font-size:12px; font-weight:700; text-align:center; }}
    .stage-list li.is-current {{ border-color:var(--green-3); color:var(--green); }}
    .stage-list li.is-done {{ border-color:var(--green); color:var(--ink-2); }}
    .stage-list li.is-failed {{ border-color:var(--red); color:var(--red); }}
    .stage-meter {{ width:min(100%,420px); height:8px; margin:18px auto 0; border:0; border-radius:99px; overflow:hidden; background:var(--green-lite); }}
    .stage-meter::-webkit-progress-bar {{ background:var(--green-lite); }}
    .stage-meter::-webkit-progress-value {{ background:var(--green-3); transition:width .25s ease; }}
    .stage-meter::-moz-progress-bar {{ background:var(--green-3); }}
    .page-loader {{ position:fixed; inset:0; z-index:1000; display:grid; place-items:center; padding:24px; background:rgba(246,249,247,.96); opacity:1; visibility:visible; transition:opacity .2s ease,visibility .2s ease; }}
    #page-loader.page-loader.is-hidden {{ display:none; opacity:0; visibility:hidden; pointer-events:none; }}
    .page-loader-inner {{ display:grid; justify-items:center; gap:14px; text-align:center; color:var(--ink-2); font-size:14px; font-weight:600; }}
    .page-loader-mark {{ position:relative; display:grid; place-items:center; width:128px; height:128px; }}
    .page-loader-mark::before {{ content:""; position:absolute; inset:2px; border:3px solid var(--line); border-top-color:var(--green-2); border-right-color:var(--green-3); border-radius:50%; animation:ledgerly-spin 1.2s linear infinite; }}
    .page-loader-mark img {{ width:92px; height:92px; object-fit:contain; border-radius:50%; background:#fff; }}
    @keyframes ledgerly-spin {{ to {{ transform:rotate(360deg); }} }}
    @keyframes ledgerly-progress {{ 0% {{ transform:translateX(-110%); }} 100% {{ transform:translateX(360%); }} }}
    .app-page:not(.dashboard-page) {{ --green:#54e4e0; --green-2:#54e4e0; --green-3:#54e4e0; --green-lite:rgba(84,228,224,.1); --green-tint:rgba(13,21,34,.78); --ink:#e7f0fa; --ink-2:#bdcad9; --muted:#899bb2; --line:rgba(127,179,211,.16); --line-2:rgba(127,179,211,.24); --bg:#070b13; --card:rgba(13,21,34,.78); --shadow:0 18px 48px -30px rgba(0,0,0,.8),inset 0 1px 0 rgba(255,255,255,.035); color:var(--ink); min-height:100vh; background-color:#070b13; background-image:radial-gradient(ellipse at 12% 0%,rgba(42,172,192,.13),transparent 38%),radial-gradient(ellipse at 92% 8%,rgba(130,92,218,.12),transparent 34%),linear-gradient(180deg,#070b13,#0a101b 58%,#070b13); background-attachment:fixed; }}
    .app-page:not(.dashboard-page)::before {{ content:""; position:fixed; inset:0; z-index:-1; pointer-events:none; background-image:linear-gradient(rgba(84,228,224,.025) 1px,transparent 1px),linear-gradient(90deg,rgba(84,228,224,.025) 1px,transparent 1px); background-size:42px 42px; mask-image:linear-gradient(to bottom,black,transparent 86%); }}
    .app-page:not(.dashboard-page)::after {{ opacity:.1; mix-blend-mode:screen; }}
    .app-page:not(.dashboard-page) .site-header {{ background:rgba(7,11,19,.76); border-color:var(--line); backdrop-filter:blur(18px) saturate(145%); }}
    .app-page:not(.dashboard-page) .header-inner {{ max-width:1320px; }}
    .app-page:not(.dashboard-page) .menu-toggle {{ color:#54e4e0; background:rgba(13,21,34,.78); border-color:var(--line); transition:border-color .2s ease,box-shadow .2s ease; }}
    .app-page:not(.dashboard-page) .menu-toggle:hover {{ border-color:rgba(84,228,224,.45); box-shadow:0 0 22px rgba(84,228,224,.1); }}
    .app-page:not(.dashboard-page) .pwa-install-btn {{ color:#071318; background:linear-gradient(135deg,#83f2dd,#58d5d9); border-color:rgba(125,244,229,.48); }}
    .app-page:not(.dashboard-page) .brand,.app-page:not(.dashboard-page) h1,.app-page:not(.dashboard-page) h2,.app-page:not(.dashboard-page) h3 {{ color:var(--ink); }}
    .app-page:not(.dashboard-page) .brand img {{ filter:brightness(1.35) saturate(1.15) drop-shadow(0 0 8px rgba(84,228,224,.18)); }}
    .app-page:not(.dashboard-page) .brand .name {{ font-family:ui-sans-serif,system-ui,-apple-system,"Segoe UI",sans-serif; letter-spacing:-.04em; }}
    .app-page:not(.dashboard-page) .brand .tag {{ color:var(--muted); border-color:var(--line); }}
    .app-page:not(.dashboard-page) .app-sidebar {{ background:rgba(11,17,28,.94); border-color:var(--line); backdrop-filter:blur(18px); }}
    .app-page:not(.dashboard-page) .side-nav a {{ color:var(--muted); transition:color .18s ease,background .18s ease; }}
    .app-page:not(.dashboard-page) .side-nav a:hover,.app-page:not(.dashboard-page) .side-nav a[aria-current="page"] {{ color:#54e4e0; background:rgba(84,228,224,.09); }}
    .app-page:not(.dashboard-page) .sidebar-credit {{ color:var(--muted); border-color:var(--line); }}
    .app-page:not(.dashboard-page) main {{ max-width:1200px; padding-top:38px; }}
    .app-page:not(.dashboard-page) h1,.app-page:not(.dashboard-page) h2,.app-page:not(.dashboard-page) h3 {{ font-family:ui-sans-serif,system-ui,-apple-system,"Segoe UI",sans-serif; }}
    .app-page:not(.dashboard-page) main > h1 {{ font-size:clamp(34px,5vw,52px); line-height:1.04; letter-spacing:-.05em; }}
    .app-page:not(.dashboard-page) .lead {{ color:#aab8ca; }}
    .app-page:not(.dashboard-page) .muted,.app-page:not(.dashboard-page) .subtle {{ color:var(--muted); }}
    .app-page:not(.dashboard-page) a {{ color:#54e4e0; }}
    .app-page:not(.dashboard-page) .card,.app-page:not(.dashboard-page) .kpi,.app-page:not(.dashboard-page) .chart-panel,.app-page:not(.dashboard-page) .empty-analysis,.app-page:not(.dashboard-page) .notice,.app-page:not(.dashboard-page) .transaction-disclosure summary {{ color:var(--ink); background:rgba(13,21,34,.72); border:1px solid var(--line); border-radius:14px; box-shadow:var(--shadow); backdrop-filter:blur(18px) saturate(135%); }}
    .app-page:not(.dashboard-page) .card,.app-page:not(.dashboard-page) .empty-analysis {{ position:relative; overflow:hidden; }}
    .app-page:not(.dashboard-page) .card::before,.app-page:not(.dashboard-page) .empty-analysis::before {{ content:""; position:absolute; top:0; left:8%; right:8%; height:1px; background:linear-gradient(90deg,transparent,rgba(84,228,224,.42),transparent); }}
    .app-page:not(.dashboard-page) .kpi {{ transition:transform .2s ease,border-color .2s ease,box-shadow .2s ease; }}
    .app-page:not(.dashboard-page) .kpi:hover {{ transform:translateY(-3px); border-color:rgba(84,228,224,.32); box-shadow:0 20px 46px -26px rgba(84,228,224,.18),inset 0 1px 0 rgba(255,255,255,.05); }}
    .app-page:not(.dashboard-page) .kpi .k-label {{ color:var(--muted); letter-spacing:.1em; }}
    .app-page:not(.dashboard-page) .kpi .k-value {{ color:#54e4e0; }}
    .app-page:not(.dashboard-page) .analysis-kpis .kpi {{ border-radius:14px; box-shadow:var(--shadow); }}
    .app-page:not(.dashboard-page) .analysis-meta {{ color:var(--muted); }}
    .app-page:not(.dashboard-page) .chart-panel {{ border-radius:14px; transition:transform .2s ease,border-color .2s ease,box-shadow .2s ease; }}
    .app-page:not(.dashboard-page) .chart-panel:hover {{ transform:translateY(-2px); border-color:rgba(84,228,224,.28); box-shadow:0 20px 46px -30px rgba(84,228,224,.2),inset 0 1px 0 rgba(255,255,255,.04); }}
    .app-page:not(.dashboard-page) .chart-panel h2 {{ color:var(--ink); }}
    .app-page:not(.dashboard-page) .chart-caption,.app-page:not(.dashboard-page) .chart-legend {{ color:var(--muted); }}
    .app-page:not(.dashboard-page) .chart-controls label {{ color:#bdcad9; background:rgba(255,255,255,.025); border-color:var(--line); border-radius:8px; }}
    .app-page:not(.dashboard-page) .chart-controls input {{ accent-color:#54e4e0; }}
    .app-page:not(.dashboard-page) .empty-analysis {{ border-style:solid; }}
    .app-page:not(.dashboard-page) .btn {{ color:#071318; background:linear-gradient(135deg,#83f2dd,#58d5d9); border:1px solid rgba(125,244,229,.48); box-shadow:0 8px 26px -12px rgba(84,228,224,.48); transition:transform .18s ease,filter .18s ease,box-shadow .18s ease; }}
    .app-page:not(.dashboard-page) .btn:hover {{ transform:translateY(-2px); filter:brightness(1.08); box-shadow:0 12px 30px -12px rgba(84,228,224,.62); }}
    .app-page:not(.dashboard-page) .btn.secondary {{ color:var(--ink); background:rgba(17,28,44,.78); border-color:var(--line); box-shadow:none; }}
    .app-page:not(.dashboard-page) .btn.secondary:hover {{ color:#54e4e0; border-color:rgba(84,228,224,.4); }}
    .app-page:not(.dashboard-page) .drop {{ color:var(--ink); border:1px dashed rgba(84,228,224,.48); border-radius:16px; background:radial-gradient(ellipse at 50% 0%,rgba(84,228,224,.09),transparent 68%),rgba(7,12,20,.46); transition:background .2s ease,border-color .2s ease,box-shadow .2s ease,transform .2s ease; }}
    .app-page:not(.dashboard-page) .drop:hover,.app-page:not(.dashboard-page) .drop.dragover {{ transform:translateY(-2px); border-color:#54e4e0; background:radial-gradient(ellipse at 50% 0%,rgba(84,228,224,.16),transparent 68%),rgba(7,12,20,.68); box-shadow:0 0 36px rgba(84,228,224,.09),inset 0 0 24px rgba(84,228,224,.035); }}
    .app-page:not(.dashboard-page) .drop strong {{ color:#8ef0e5; }}
    .app-page:not(.dashboard-page) .drop .hint,.app-page:not(.dashboard-page) #filename {{ color:var(--muted); }}
    .app-page:not(.dashboard-page) .table-wrap {{ background:rgba(13,21,34,.78); border-color:var(--line); box-shadow:var(--shadow); backdrop-filter:blur(16px); }}
    .app-page:not(.dashboard-page) thead th {{ color:#bdcad9; background:rgba(84,228,224,.08); border-color:var(--line); }}
    .app-page:not(.dashboard-page) tbody td {{ color:#d5e0eb; border-color:rgba(127,179,211,.1); }}
    .app-page:not(.dashboard-page) tbody tr:hover td {{ background:rgba(84,228,224,.045); }}
    .app-page:not(.dashboard-page) input,.app-page:not(.dashboard-page) select {{ color:var(--ink); background:rgba(7,12,20,.72); border-color:var(--line-2); }}
    .app-page:not(.dashboard-page) input:focus,.app-page:not(.dashboard-page) select:focus {{ outline:2px solid rgba(84,228,224,.45); outline-offset:1px; border-color:#54e4e0; }}
    .app-page:not(.dashboard-page) .notice {{ color:#bdcad9; }}
    .app-page:not(.dashboard-page) dialog {{ color:#e7edf5; border-color:rgba(255,255,255,.2); background:linear-gradient(145deg,rgba(34,49,66,.88),rgba(13,22,34,.82)); box-shadow:0 28px 80px rgba(0,0,0,.46),inset 0 1px 0 rgba(255,255,255,.12); }}
    .app-page:not(.dashboard-page) dialog p {{ color:#bdcad9; }}
    .app-page:not(.dashboard-page) dialog label {{ color:#d5e0eb; }}
    .app-page:not(.dashboard-page) dialog input {{ color:#edf4fa; background:rgba(7,12,20,.5); border-color:rgba(127,179,211,.24); }}
    .app-page:not(.dashboard-page) dialog input:focus {{ outline:2px solid rgba(84,228,224,.45); border-color:#54e4e0; }}
    .app-page:not(.dashboard-page) .transaction-disclosure summary {{ transition:border-color .2s ease,background .2s ease; }}
    .app-page:not(.dashboard-page) .transaction-disclosure summary:hover {{ border-color:rgba(84,228,224,.36); background:rgba(17,28,44,.88); }}
    .app-page:not(.dashboard-page) .transaction-disclosure .section-title {{ color:var(--ink); font-family:ui-sans-serif,system-ui,sans-serif; }}
    .app-page:not(.dashboard-page) .disclosure-action {{ color:#54e4e0; }}
    .app-page:not(.dashboard-page) .stage-list li {{ border-color:var(--line); color:var(--muted); }}
    .app-page:not(.dashboard-page) .stage-list li.is-current {{ border-color:#54e4e0; color:#54e4e0; }}
    .app-page:not(.dashboard-page) .stage-list li.is-done {{ border-color:#b7f477; color:#bdcad9; }}
    .app-page:not(.dashboard-page) .processing-mark::before {{ border-color:var(--line); border-top-color:#54e4e0; border-right-color:#ae8aff; }}
    .app-page:not(.dashboard-page) .processing-mark img,.app-page:not(.dashboard-page) .page-loader-mark img {{ background:rgba(13,21,34,.9); }}
    .app-page:not(.dashboard-page) .processing-progress,.app-page:not(.dashboard-page) .stage-meter,.app-page:not(.dashboard-page) .stage-meter::-webkit-progress-bar {{ background:rgba(84,228,224,.1); }}
    .app-page:not(.dashboard-page) .processing-progress::after,.app-page:not(.dashboard-page) .stage-meter::-webkit-progress-value,.app-page:not(.dashboard-page) .stage-meter::-moz-progress-bar {{ background:linear-gradient(90deg,#54e4e0,#ae8aff); }}
    .app-page:not(.dashboard-page) .page-loader {{ color:var(--ink); background:rgba(7,11,19,.94); backdrop-filter:blur(16px); }}
    .app-page:not(.dashboard-page) .page-loader-inner {{ color:#bdcad9; }}
    .app-page:not(.dashboard-page) .page-loader-mark::before {{ border-color:var(--line); border-top-color:#54e4e0; border-right-color:#ae8aff; }}
    .app-page:not(.dashboard-page) :focus-visible {{ outline-color:#54e4e0; }}
    @media (max-width:720px) {{ .app-page:not(.dashboard-page) main {{ padding-top:24px; }} .app-page:not(.dashboard-page) .analysis-kpis {{ grid-template-columns:repeat(2,minmax(0,1fr)); }} .app-page:not(.dashboard-page) .stage-list {{ grid-template-columns:repeat(3,minmax(0,1fr)); }} }}
    @media (prefers-reduced-motion:reduce) {{ .app-page:not(.dashboard-page) *, .app-page:not(.dashboard-page) *::before, .app-page:not(.dashboard-page) *::after {{ scroll-behavior:auto !important; animation-duration:.01ms !important; animation-iteration-count:1 !important; transition-duration:.01ms !important; }} }}
    @media (max-width:720px) {{ .app-sidebar {{ top:60px; width:min(280px,84vw); }} main {{ padding:24px 16px 56px; }} .header-inner {{ padding:9px 14px; }} .brand .tag {{ display:none; }} .table-wrap {{ overflow-x:auto; }} table {{ min-width:760px; }} .analysis-head {{ align-items:flex-start; flex-direction:column; }} .analysis-kpis {{ grid-template-columns:repeat(2,minmax(0,1fr)); }} .analysis-layout,.visualization-grid {{ grid-template-columns:1fr; }} .visualization-grid .wide {{ grid-column:auto; }} .entry-intro {{ padding:8px 0 20px; }} .entry-intro h1 {{ font-size:36px; }} .entry-topline {{ align-items:flex-start; flex-direction:column; }} .scenario-top {{ align-items:flex-start; flex-direction:column; }} .scenario-stats {{ grid-template-columns:repeat(2,minmax(0,1fr)); }} .scenario-stat:nth-child(2) {{ border-right:0; }} .scenario-stat:nth-child(-n+2) {{ border-bottom:1px solid var(--line); }} .scenario-charts {{ grid-template-columns:1fr; }} .scenario-chart + .scenario-chart {{ border-left:0; border-top:1px solid var(--line); }} .scenario-footer {{ align-items:flex-start; flex-direction:column; }} .entry-lower {{ grid-template-columns:1fr; gap:16px; }} }}
    @media print {{ .no-print {{ display:none !important; }} body {{ background:#fff; }} .app-page:not(.dashboard-page) {{ min-height:0; color:#12211a; background:#fff; }} .app-page:not(.dashboard-page)::before,.app-page:not(.dashboard-page)::after {{ display:none; }} .app-page:not(.dashboard-page) .card,.app-page:not(.dashboard-page) .kpi,.app-page:not(.dashboard-page) .chart-panel,.app-page:not(.dashboard-page) .empty-analysis,.app-page:not(.dashboard-page) .notice,.app-page:not(.dashboard-page) .transaction-disclosure summary,.app-page:not(.dashboard-page) .table-wrap {{ color:#12211a; background:#fff; backdrop-filter:none; }} .card, .table-wrap, .transaction-disclosure summary {{ box-shadow:none; }} .transaction-disclosure:not([open]) > form {{ display:block !important; }} }}
</style>
</head>
<body class="{body_class}">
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
    <form class="logout-form no-print" method="post" action="/auth/logout">
      <button class="logout-btn" type="submit">Sign out</button>
    </form>
    <button class="pwa-install-btn no-print" id="pwa-install" type="button" aria-label="Install Ledgerly" hidden>Install</button>
  </div>
</header>
<aside class="app-sidebar" id="app-sidebar">
    <nav class="side-nav" aria-label="Main navigation">
        <a href="/" {dashboard_active}><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" aria-hidden="true"><rect x="3" y="3" width="8" height="8" rx="1"/><rect x="13" y="3" width="8" height="5" rx="1"/><rect x="13" y="10" width="8" height="11" rx="1"/><rect x="3" y="13" width="8" height="8" rx="1"/></svg><span>Dashboard</span></a>
        <a href="/analysis" {home_active}><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" aria-hidden="true"><path d="M4 19V5m0 14h16M7 15l4-4 3 2 5-6"/></svg><span>Analysis</span></a>
        <a href="/visualizations" {visualizations_active}><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" aria-hidden="true"><path d="M4 19V5m0 14h16M7 15l4-4 3 2 5-6"/><circle cx="7" cy="15" r="1"/><circle cx="11" cy="11" r="1"/><circle cx="14" cy="13" r="1"/><circle cx="19" cy="7" r="1"/></svg><span>Visualizations</span></a>
        <a href="/dev.html" {dev_active}><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" aria-hidden="true"><path d="m8 8-4 4 4 4M16 8l4 4-4 4M14 4l-4 16"/></svg><span>Dev</span></a>
        <a href="/help.html" {help_active}><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" aria-hidden="true"><circle cx="12" cy="12" r="9"/><path d="M9.6 9a2.5 2.5 0 1 1 4.2 1.8c-1.1 1-1.8 1.3-1.8 2.7M12 17h.01"/></svg><span>Help</span></a>
    </nav>
    <div class="sidebar-credit">Developed by Leslie<br>2026</div>
</aside>
<main>{body}</main>
<dialog class="welcome-dialog" id="first-entry-dialog" aria-labelledby="first-entry-title" aria-describedby="first-entry-description">
  <h2 id="first-entry-title" class="visually-hidden">Welcome to Ledgerly</h2>
  <p id="first-entry-description" class="visually-hidden">A Ledgerly introduction is shown for your screen size. Skip or continue to the app.</p>
  <form method="dialog">
    <picture>
      <source media="(max-width: 700px)" srcset="https://res.cloudinary.com/zjd5apys/image/upload/v1794724405/phone.png">
      <img src="https://res.cloudinary.com/zjd5apys/image/upload/v1794724407/pc.png" alt="Welcome to Ledgerly">
    </picture>
    <div class="welcome-dialog-actions">
      <button class="btn secondary" type="submit" value="skip">Skip</button>
      <button class="btn" type="submit" value="continue">Continue</button>
    </div>
  </form>
</dialog>
<script>
    (() => {{
        const loader = document.getElementById('page-loader');
        if (!loader) return;
                const minimumLoaderMs = 500;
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
        if ('serviceWorker' in navigator) {{
            window.addEventListener('load', () => {{
                navigator.serviceWorker.register('/service-worker.js')
                    .catch(error => console.error('Ledgerly could not register its offline support:', error));
            }}, {{ once: true }});
        }}
        let deferredInstallPrompt = null;
        const installButton = document.getElementById('pwa-install');
        window.addEventListener('beforeinstallprompt', event => {{
            event.preventDefault();
            deferredInstallPrompt = event;
            if (installButton) installButton.hidden = false;
        }});
        installButton?.addEventListener('click', async () => {{
            if (!deferredInstallPrompt) return;
            await deferredInstallPrompt.prompt();
            await deferredInstallPrompt.userChoice;
            deferredInstallPrompt = null;
            installButton.hidden = true;
        }});
        window.addEventListener('appinstalled', () => {{
            deferredInstallPrompt = null;
            if (installButton) installButton.hidden = true;
        }});
        const welcomeDialog = document.getElementById('first-entry-dialog');
        const welcomeDismissalKey = 'ledgerly:first-entry-intro-dismissed';
        let welcomeWasDismissed = false;
        try {{
            welcomeWasDismissed = window.localStorage.getItem(welcomeDismissalKey) === '1';
        }} catch (error) {{
            console.warn('Could not read the welcome prompt preference:', error);
        }}
        if (welcomeDialog && !welcomeWasDismissed) {{
            welcomeDialog.addEventListener('close', () => {{
                try {{
                    window.localStorage.setItem(welcomeDismissalKey, '1');
                }} catch (error) {{
                    console.warn('Could not save the welcome prompt preference:', error);
                }}
            }}, {{ once: true }});
            window.addEventListener('load', () => {{
                window.setTimeout(() => {{
                    if (!welcomeDialog.open) welcomeDialog.showModal();
                }}, 520);
            }}, {{ once: true }});
        }}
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
                document.addEventListener('change', event => {{
                    const toggle = event.target.closest('[data-series-toggle]');
                    if (!toggle) return;
                    const chart = toggle.closest('.chart-panel, .scenario-chart');
                    if (!chart) return;
                    const series = chart.querySelectorAll('.chart-series[data-series="' + toggle.dataset.seriesToggle + '"]');
                    series.forEach(group => {{ group.style.display = toggle.checked ? '' : 'none'; }});
                }});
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
        "Dashboard": "dashboard_active",
        "Analysis": "home_active",
        "Visualizations": "visualizations_active",
        "Development": "dev_active",
        "Help": "help_active",
    }.get(title)
    navigation_state = {
        "dashboard_active": 'aria-current="page"' if active == "dashboard_active" else "",
        "home_active": 'aria-current="page"' if active == "home_active" else "",
        "visualizations_active": 'aria-current="page"' if active == "visualizations_active" else "",
        "dev_active": 'aria-current="page"' if active == "dev_active" else "",
        "help_active": 'aria-current="page"' if active == "help_active" else "",
    }
    body_class = "app-page dashboard-page" if title == "Dashboard" else "app-page"
    return HTMLResponse(BASE_HTML.format(title=title, body=body, logo=LOGO_URL, body_class=body_class, **navigation_state))


def _latest_completed_job():
    _cleanup_expired_workdirs()
    for job_id in reversed(list(_jobs.keys())):
        job = _jobs.get(job_id)
        if job and job.get('status') == 'complete':
            return job_id, job
    return None, None


def _render_line_chart(months, series, chart_label, theme='light'):
    width, height = 760, 300
    left, right, top, bottom = 68, 18, 18, 48
    plot_width = width - left - right
    plot_height = height - top - bottom
    all_values = [
        float(month[field])
        for month in months
        for _, field, _ in series
        if month.get(field) is not None
    ]
    maximum = max(all_values, default=0)
    minimum = min(all_values, default=0)
    if maximum == minimum:
        maximum = maximum + 1 if maximum >= 0 else 0
        minimum = min(0, minimum)
    span = maximum - minimum or 1
    dark = theme == 'dark'
    grid_color = '#243448' if dark else '#e5ece8'
    label_color = '#8497ad' if dark else '#66766e'
    point_fill = '#111c2c' if dark else '#fff'
    x_at = lambda index: left + (plot_width / max(1, len(months) - 1)) * index
    y_at = lambda value: top + (maximum - float(value)) / span * plot_height
    parts = [f'<svg class="chart-svg" viewBox="0 0 {width} {height}" role="img" aria-label="{html.escape(chart_label)}">']
    for tick in range(5):
        value = maximum - span * tick / 4
        y = top + plot_height * tick / 4
        parts.append(f'<line x1="{left}" y1="{y:.1f}" x2="{width-right}" y2="{y:.1f}" stroke="{grid_color}"/>')
        parts.append(f'<text x="{left-9}" y="{y+4:.1f}" text-anchor="end" fill="{label_color}" font-size="11">{html.escape(_money(Decimal(str(value))))}</text>')
    for index, month in enumerate(months):
        x = x_at(index)
        parts.append(f'<text x="{x:.1f}" y="{height-17}" text-anchor="middle" fill="{label_color}" font-size="11">{html.escape(month["month"])}</text>')
    baseline = max(top, min(top + plot_height, y_at(0)))
    group_width = min(34, plot_width / max(1, len(months)) * .62)
    bar_width = group_width / max(1, len(series))
    for series_index, (label, field, color) in enumerate(series):
        series_key = 'credits' if field == 'total_credits' or label.lower() in {'credits', 'money in'} else 'debits' if field == 'total_debits' or label.lower() in {'debits', 'money out'} else re.sub(r'[^a-z0-9]+', '-', label.lower()).strip('-')
        points = [
            (x_at(index), y_at(month[field]))
            for index, month in enumerate(months)
            if month.get(field) is not None
        ]
        if not points:
            continue
        parts.append(f'<g class="chart-series" data-series="{html.escape(series_key)}">')
        for index, month in enumerate(months):
            value = month.get(field)
            if value is None:
                continue
            x = x_at(index) - group_width / 2 + series_index * bar_width
            y = y_at(value)
            parts.append(
                f'<rect class="chart-bar" x="{x:.1f}" y="{min(y, baseline):.1f}" '
                f'width="{max(1, bar_width - 2):.1f}" height="{max(1, abs(baseline - y)):.1f}" '
                f'rx="3" fill="{color}" opacity=".18"/>'
            )
        path_commands = [f'M {points[0][0]:.1f} {points[0][1]:.1f}']
        for index in range(len(points) - 1):
            x1, y1 = points[index]
            x2, y2 = points[index + 1]
            x0, y0 = points[index - 1] if index else points[index]
            x3, y3 = points[index + 2] if index + 2 < len(points) else points[index + 1]
            control1 = (x1 + (x2 - x0) / 6, y1 + (y2 - y0) / 6)
            control2 = (x2 - (x3 - x1) / 6, y2 - (y3 - y1) / 6)
            path_commands.append(
                f'C {control1[0]:.1f} {control1[1]:.1f} {control2[0]:.1f} {control2[1]:.1f} {x2:.1f} {y2:.1f}'
            )
        path_data = ' '.join(path_commands)
        parts.append(f'<path d="{path_data}" fill="none" stroke="{color}" stroke-width="3.25" stroke-linecap="round" stroke-linejoin="round"/>')
        for x, y in points:
            parts.append(f'<circle cx="{x:.1f}" cy="{y:.1f}" r="3.5" fill="{point_fill}" stroke="{color}" stroke-width="2" stroke-linecap="round"/>')
        parts.append('</g>')
    parts.append('</svg>')
    return ''.join(parts)


def _render_pie_chart(values, chart_label, center_label='', value_format='money', theme='light'):
    dark = theme == 'dark'
    colors = (
        ['#54e4e0', '#ae8aff', '#b7f477', '#ff8b9e', '#79aaff', '#ffd166', '#72e0aa']
        if dark else
        ['#176b50', '#df8b3b', '#4d8d96', '#c45d47', '#809c55', '#496a91', '#b69a48']
    )
    ring_color = '#243448' if dark else '#e5ece8'
    label_color = '#aab8ca' if dark else '#66766e'
    center_color = '#0f1927' if dark else '#fff'
    center_text_color = '#e7f0fa' if dark else '#12211a'
    total = sum((Decimal(str(value)) for _, value in values if value is not None), Decimal('0'))
    cx = cy = 112
    radius = 82
    parts = [f'<svg class="chart-svg" viewBox="0 0 224 224" role="img" aria-label="{html.escape(chart_label)}">']
    if total <= 0:
        parts.append(f'<circle cx="{cx}" cy="{cy}" r="{radius}" fill="none" stroke="{ring_color}" stroke-width="28"/>')
        parts.append(f'<text x="{cx}" y="{cy+4}" text-anchor="middle" fill="{label_color}" font-size="13">No activity</text>')
    else:
        angle = -90.0
        for index, (_, value) in enumerate(values):
            amount = Decimal(str(value or 0))
            if amount <= 0:
                continue
            portion = float(amount / total)
            if portion >= 0.999999:
                parts.append(f'<circle cx="{cx}" cy="{cy}" r="{radius}" fill="none" stroke="{colors[index % len(colors)]}" stroke-width="28"/>')
                continue
            start_angle = angle
            end_angle = angle + portion * 360
            start_x = cx + radius * __import__('math').cos(__import__('math').radians(start_angle))
            start_y = cy + radius * __import__('math').sin(__import__('math').radians(start_angle))
            end_x = cx + radius * __import__('math').cos(__import__('math').radians(end_angle))
            end_y = cy + radius * __import__('math').sin(__import__('math').radians(end_angle))
            large_arc = 1 if portion > 0.5 else 0
            parts.append(f'<path d="M {cx} {cy} L {start_x:.2f} {start_y:.2f} A {radius} {radius} 0 {large_arc} 1 {end_x:.2f} {end_y:.2f} Z" fill="{colors[index % len(colors)]}"/>')
            angle = end_angle
        parts.append(f'<circle cx="{cx}" cy="{cy}" r="48" fill="{center_color}"/>')
        parts.append(f'<text x="{cx}" y="{cy-2}" text-anchor="middle" fill="{center_text_color}" font-size="14" font-weight="700">{html.escape(center_label or _money(total))}</text>')
        parts.append(f'<text x="{cx}" y="{cy+17}" text-anchor="middle" fill="{label_color}" font-size="10">TOTAL</text>')
    parts.append('</svg>')
    legend = '<div class="chart-legend">' + ''.join(
        f'<span><i class="legend-swatch" style="background:{colors[index % len(colors)]}"></i>{html.escape(label)} <b>{format(value, ",.0f") if value_format == "count" else _money(value)}</b> <span class="subtle">{(Decimal(str(value or 0)) * 100 / total if total else Decimal("0")):.1f}%</span></span>'
        for index, (label, value) in enumerate(values)
    ) + '</div>'
    return ''.join(parts) + legend


def _line_series_controls(credits_label='Credits', debits_label='Debits'):
    return (
        '<div class="chart-controls" role="group" aria-label="Toggle cash-flow lines">'
        f'<label><input type="checkbox" data-series-toggle="credits" checked><i class="legend-swatch" style="background:#54e4e0"></i>{html.escape(credits_label)}</label>'
        f'<label><input type="checkbox" data-series-toggle="debits" checked><i class="legend-swatch" style="background:#ae8aff"></i>{html.escape(debits_label)}</label>'
        '</div>'
    )


def _monthly_table(months, limit=None):
    shown = months[-limit:] if limit else months
    rows = ''.join(
        '<tr>'
        f'<td>{html.escape(month["month"])}</td>'
        f'<td class="num">{_money(month["total_credits"])}</td>'
        f'<td class="num">{_money(month["total_debits"])}</td>'
        f'<td class="num">{_money(month.get("closing_balance"))}</td>'
        '</tr>'
        for month in shown
    )
    return (
        '<div class="table-wrap"><table><thead><tr><th>Month</th><th class="num">Credits</th>'
        '<th class="num">Debits</th><th class="num">Closing balance</th></tr></thead>'
        f'<tbody>{rows}</tbody></table></div>'
    )


@app.get("/analysis", response_class=HTMLResponse)
@app.get("/analysis.html", response_class=HTMLResponse)
def analysis_page():
    job_id, job = _latest_completed_job()
    if not job:
        return page("Analysis", """
          <div class="analysis-head"><div><h1>Analysis</h1><p class="lead">Your statement performance, in one clear view.</p></div></div>
          <section class="empty-analysis"><h2>Your dashboard is ready</h2><p class="lead">Upload a statement to see monthly cash flow, balance trends, and transaction mix plotted automatically.</p><div class="btn-row"><a class="btn" href="/upload">Upload a statement</a><a class="btn secondary" href="/visualizations">Open visualizations</a></div></section>
        """)

    transactions = job['transactions']
    months = job['months']
    total_credits = sum((txn['credit'] or Decimal('0') for txn in transactions), Decimal('0'))
    total_debits = sum((txn['debit'] or Decimal('0') for txn in transactions), Decimal('0'))
    net = total_credits - total_debits
    affected_rows = {str(issue.get('source_row')) for issue in job['issues'] if issue.get('severity') in {'blocking', 'warning'}}
    clean_count = max(0, len(transactions) - len(affected_rows))
    warning_count = sum(issue.get('severity') == 'warning' for issue in job['issues'])
    blocking_count = sum(issue.get('severity') == 'blocking' for issue in job['issues'])
    month_cells = _monthly_table(months, limit=6)
    line = _render_line_chart(months, [('Credits', 'total_credits', '#54e4e0'), ('Debits', 'total_debits', '#ae8aff')], 'Monthly credits and debits', theme='dark')
    flow_pie = _render_pie_chart([('Credits', total_credits), ('Debits', total_debits)], 'Credit and debit composition', theme='dark')
    quality_pie = _render_pie_chart([('Clean rows', Decimal(clean_count)), ('Warnings', Decimal(warning_count)), ('Blocking', Decimal(blocking_count))], 'Transaction validation outcomes', f'{len(transactions):,}', value_format='count', theme='dark')
    return page("Analysis", f"""
      <div class="analysis-head">
        <div><h1>Analysis</h1><p class="lead">Cash flow and statement health, plotted from your latest upload.</p></div>
        <div><div class="analysis-meta">LATEST STATEMENT · {len(months)} MONTHS</div><div class="btn-row"><a class="btn" href="/visualizations/{job_id}">Explore charts</a><a class="btn secondary" href="/upload">New statement</a></div></div>
      </div>
      <section class="kpis analysis-kpis" aria-label="Statement overview">
        <div class="kpi"><div class="k-label">Transactions</div><div class="k-value">{len(transactions):,}</div><div class="k-sub">{len(months)} statement months</div></div>
        <div class="kpi"><div class="k-label">Total credits</div><div class="k-value">{_money(total_credits)}</div><div class="k-sub">Deposits and incoming transfers</div></div>
        <div class="kpi"><div class="k-label">Total debits</div><div class="k-value">{_money(total_debits)}</div><div class="k-sub">Payments and withdrawals</div></div>
        <div class="kpi"><div class="k-label">Net movement</div><div class="k-value">{_money(net)}</div><div class="k-sub">Credits less debits</div></div>
      </section>
      <section class="analysis-layout" aria-label="Cash flow and validation charts">
        <article class="chart-panel"><h2>Monthly cash flow</h2><p class="chart-caption">Credits and debits by statement month</p>{_line_series_controls()}{line}<div class="chart-legend"><span><i class="legend-swatch" style="background:#54e4e0"></i>Credits</span><span><i class="legend-swatch" style="background:#ae8aff"></i>Debits</span></div></article>
        <div class="analysis-side">
          <article class="chart-panel"><h2>Money movement</h2><p class="chart-caption">Share of total credits and debits</p>{flow_pie}</article>
          <article class="chart-panel"><h2>Statement quality</h2><p class="chart-caption">Rows by validation status</p>{quality_pie}</article>
        </div>
      </section>
      <section class="analysis-table"><div class="analysis-head"><div><h2>Monthly summary</h2><p class="chart-caption">Recent totals and ending balances</p></div><a href="/results/{job_id}">Open full statement →</a></div>{month_cells}</section>
    """)


@app.get("/", response_class=HTMLResponse)
@app.get("/index.html", response_class=HTMLResponse)
def landing():
        simulated_months = [
                {'month': '2026-01', 'total_credits': Decimal('48200'), 'total_debits': Decimal('41900'), 'closing_balance': Decimal('56300')},
                {'month': '2026-02', 'total_credits': Decimal('61400'), 'total_debits': Decimal('49300'), 'closing_balance': Decimal('68400')},
                {'month': '2026-03', 'total_credits': Decimal('52100'), 'total_debits': Decimal('46800'), 'closing_balance': Decimal('73700')},
                {'month': '2026-04', 'total_credits': Decimal('73800'), 'total_debits': Decimal('58100'), 'closing_balance': Decimal('89400')},
                {'month': '2026-05', 'total_credits': Decimal('67200'), 'total_debits': Decimal('54400'), 'closing_balance': Decimal('102200')},
                {'month': '2026-06', 'total_credits': Decimal('82600'), 'total_debits': Decimal('60700'), 'closing_balance': Decimal('124100')},
        ]
        total_credits = sum((month['total_credits'] for month in simulated_months), Decimal('0'))
        total_debits = sum((month['total_debits'] for month in simulated_months), Decimal('0'))
        net_movement = total_credits - total_debits
        cash_flow_chart = _render_line_chart(
                simulated_months,
                [('Credits', 'total_credits', '#54e4e0'), ('Debits', 'total_debits', '#ae8aff')],
                'Simulated monthly credits and debits',
                theme='dark',
        )
        balance_chart = _render_line_chart(
                simulated_months,
                [('Closing balance', 'closing_balance', '#b7f477')],
                'Simulated monthly closing balance',
                theme='dark',
        )
        movement_chart = _render_pie_chart(
                [('Credits', total_credits), ('Debits', total_debits)],
                'Simulated credit and debit composition',
                theme='dark',
        )
        return page("Dashboard", f"""
            <div class="entry-shell">
                <div class="entry-topline">
                    <span class="live-mark"><i></i> Ledgerly statement intelligence</span>
                    <span>Private processing · editable results · files auto-expire</span>
                </div>
                <div class="entry-hero">
                    <section class="entry-intro">
                        <h1>Turn statements into<br><span>clearer decisions.</span></h1>
                        <p class="lead">See where money moves. Ledgerly turns bank statements into reviewed transactions, cash-flow insights, and an Excel report your finance team can trust.</p>
                        <div class="entry-actions">
                            <a class="btn" href="/upload">Upload a statement <span aria-hidden="true">→</span></a>
                            <a class="btn secondary" href="/analysis">Explore analysis</a>
                            <span class="entry-note">PDF · XLSX · CSV &nbsp; / &nbsp; NO ACCOUNT NEEDED</span>
                        </div>
                    </section>
                    <div class="hero-signal" role="img" aria-label="Illustration of a statement passing through Ledgerly's private review process to an editable Excel report.">
                        <div class="signal-orbit" aria-hidden="true"></div>
                        <div class="signal-core" aria-hidden="true">
                            <svg viewBox="0 0 32 32"><path d="M9 4.5h9l6 6V27.5H9z"/><path d="M18 4.5v6h6M13 16h7M13 20h7M13 24h4"/></svg>
                        </div>
                        <div class="signal-chip ingest" aria-hidden="true"><span>INPUT</span><strong>PDF · XLSX · CSV</strong></div>
                        <div class="signal-chip review" aria-hidden="true"><span>REVIEW</span><strong>Balance checks</strong></div>
                        <div class="signal-chip export" aria-hidden="true"><span>OUTPUT</span><strong>Editable Excel</strong></div>
                    </div>
                </div>

                <section class="scenario-board" aria-label="Illustrative financial dashboard simulation">
                    <div class="scenario-top">
                        <div class="scenario-title"><span>Cash-flow overview</span><span class="scenario-tag">Illustrative preview</span></div>
                        <span class="scenario-period">SAMPLE SCENARIO &nbsp; / &nbsp; JAN — JUN 2026</span>
                    </div>
                    <div class="scenario-stats">
                        <div class="scenario-stat"><div class="scenario-stat-top"><span>Money in</span><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M3 17l6-6 4 3 8-8M15 6h6v6"/></svg></div><strong>{_money(total_credits)}</strong><small>Simulated six-month total</small></div>
                        <div class="scenario-stat"><div class="scenario-stat-top"><span>Money out</span><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M3 7l6 6 4-3 8 8M15 18h6v-6"/></svg></div><strong>{_money(total_debits)}</strong><small>Simulated six-month total</small></div>
                        <div class="scenario-stat"><div class="scenario-stat-top"><span>Net movement</span><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 17h5l3-10 3 10h5"/></svg></div><strong>{_money(net_movement)}</strong><small>Credits less debits</small></div>
                        <div class="scenario-stat"><div class="scenario-stat-top"><span>Transactions</span><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M7 4h10M7 8h10M7 12h6M5 3h14v18H5z"/></svg></div><strong>1,284</strong><small>Illustrative sample volume</small></div>
                    </div>
                    <div class="scenario-charts">
                        <article class="scenario-chart"><h2>Monthly cash flow</h2><p>Incoming and outgoing amounts, side by side</p>{_line_series_controls('Money in', 'Money out')}{cash_flow_chart}<div class="chart-legend"><span><i class="legend-swatch" style="background:#54e4e0"></i>Money in</span><span><i class="legend-swatch" style="background:#ae8aff"></i>Money out</span></div></article>
                        <article class="scenario-chart"><h2>Movement mix</h2><p>Simulated statement activity</p>{movement_chart}</article>
                        <article class="scenario-chart"><h2>Balance trajectory</h2><p>Illustrative month-end balances</p>{balance_chart}</article>
                        <article class="scenario-chart"><h2>What this view surfaces</h2><div class="flow-step"><b>01</b><span>Monthly inflow is ahead of outflow</span></div><div class="flow-step"><b>02</b><span>Closing balances trend upward</span></div><div class="flow-step"><b>03</b><span>Every figure can be traced to rows</span></div></article>
                    </div>
                    <div class="scenario-footer"><span>Sample values are simulated for preview; your uploaded statement replaces them with extracted data.</span><a href="/visualizations">Explore visualizations →</a></div>
                </section>

                <section class="entry-lower" aria-label="Ledgerly workflow">
                    <div><h2>From statement to signal</h2><p>Descriptions, dates, credits, debits, and balances become an editable transaction ledger.</p></div>
                    <div><h2>Review with context</h2><p>Balance checks and monthly patterns make unusual rows easier to spot and correct.</p><a href="/analysis">See analysis tools →</a></div>
                    <div><h2>Take the report with you</h2><p>Export reviewed transactions, monthly totals, closing balances, and validation notes.</p><a href="/upload">Start with a statement →</a></div>
                </section>
            </div>
        """)


@app.get("/visualizations", response_class=HTMLResponse)
def visualizations_page():
    job_id, job = _latest_completed_job()
    if not job:
        return page("Visualizations", '<h1>Visualizations</h1><p class="lead">Charts are plotted automatically after your first statement is processed.</p><section class="empty-analysis"><h2>No statement data yet</h2><p class="lead">Upload a bank statement to generate monthly cash-flow and balance charts.</p><a class="btn" href="/upload">Upload a statement</a></section>')
    return _job_visualizations(job_id, job)


@app.get("/visualizations/{job_id}", response_class=HTMLResponse)
def job_visualizations_page(job_id: str):
    _cleanup_expired_workdirs()
    job = _jobs.get(job_id)
    if not job or job.get('status') != 'complete':
        return page("Visualizations", '<h1>Charts not available</h1><p class="lead">This statement may have expired or is still processing.</p><a class="btn" href="/">Back to analysis</a>')
    return _job_visualizations(job_id, job)


def _job_visualizations(job_id, job):
    transactions = job['transactions']
    months = job['months']
    total_credits = sum((txn['credit'] or Decimal('0') for txn in transactions), Decimal('0'))
    total_debits = sum((txn['debit'] or Decimal('0') for txn in transactions), Decimal('0'))
    closing_line = _render_line_chart(months, [('Closing balance', 'closing_balance', '#b7f477')], 'Monthly closing balances', theme='dark')
    flow_line = _render_line_chart(months, [('Credits', 'total_credits', '#54e4e0'), ('Debits', 'total_debits', '#ae8aff')], 'Monthly credits and debits', theme='dark')
    flow_pie = _render_pie_chart([('Credits', total_credits), ('Debits', total_debits)], 'Credit and debit composition', theme='dark')
    month_pie = _render_pie_chart([(month['month'], month['total_credits'] + month['total_debits']) for month in months], 'Transaction value by month', theme='dark')
    return page("Visualizations", f"""
      <div class="analysis-head"><div><h1>Visualizations</h1><p class="lead">Automatic analysis for {len(transactions):,} transactions across {len(months)} months.</p></div><div class="analysis-meta">STATEMENT {html.escape(job_id[:8].upper())}<div class="btn-row"><a class="btn secondary" href="/results/{job_id}">Review statement</a><a class="btn" href="/upload">New statement</a></div></div></div>
      <section class="visualization-grid" aria-label="Statement charts">
        <article class="chart-panel"><h2>Cash flow by month</h2><p class="chart-caption">Credits compared with debits</p>{_line_series_controls()}{flow_line}<div class="chart-legend"><span><i class="legend-swatch" style="background:#54e4e0"></i>Credits</span><span><i class="legend-swatch" style="background:#ae8aff"></i>Debits</span></div></article>
        <article class="chart-panel"><h2>Credit / debit mix</h2><p class="chart-caption">Total movement in the statement</p>{flow_pie}</article>
        <article class="chart-panel"><h2>Closing balance trend</h2><p class="chart-caption">Latest available balance in each month</p>{closing_line}</article>
        <article class="chart-panel"><h2>Monthly activity share</h2><p class="chart-caption">Credits plus debits by month</p>{month_pie}</article>
        <article class="chart-panel wide"><h2>Monthly figures</h2><p class="chart-caption">Credits, debits, and closing balance</p>{_monthly_table(months)}</article>
      </section>
    """)


@app.get("/dev.html", response_class=HTMLResponse)
def development_page():
    return page("Development", """
        <style>
          .dev-profile { --dev-cyan:#54e4e0; --dev-violet:#ae8aff; --dev-lime:#b7f477; --dev-text:#e7f0fa; --dev-muted:#899bb2; --dev-line:rgba(127,179,211,.16); color:var(--dev-text); }
          .dev-shell { display:grid; grid-template-columns:220px minmax(0,1fr); overflow:hidden; border:1px solid var(--dev-line); border-radius:20px; background:rgba(8,14,24,.82); box-shadow:0 26px 72px -42px rgba(0,0,0,.92),0 0 48px rgba(84,228,224,.04); backdrop-filter:blur(16px); }
          .dev-rail { position:sticky; top:82px; align-self:start; display:flex; flex-direction:column; gap:28px; min-height:560px; padding:24px 18px; border-right:1px solid var(--dev-line); background:rgba(11,17,28,.76); }
          .dev-wordmark { display:inline-block; color:var(--dev-text); font-size:23px; font-weight:800; letter-spacing:-.06em; }
          .dev-wordmark span { color:var(--dev-cyan); }
          .dev-rail-label { display:block; margin-top:5px; color:var(--dev-muted); font:9px ui-monospace,"SF Mono",Menlo,monospace; letter-spacing:.12em; text-transform:uppercase; }
          .dev-nav { display:grid; gap:5px; }
          .dev-nav a { display:flex; align-items:center; gap:10px; padding:10px 9px; border:1px solid transparent; border-radius:9px; color:var(--dev-muted); font-size:12px; font-weight:650; transition:color .18s ease,border-color .18s ease,background .18s ease; }
          .dev-nav a span { color:var(--dev-cyan); font:10px ui-monospace,"SF Mono",Menlo,monospace; }
          .dev-nav a:hover,.dev-nav a:focus-visible { color:var(--dev-text); border-color:var(--dev-line); background:rgba(84,228,224,.06); text-decoration:none; }
          .dev-rail-foot { margin-top:auto; padding-top:16px; border-top:1px solid var(--dev-line); color:var(--dev-muted); font:9px/1.8 ui-monospace,"SF Mono",Menlo,monospace; letter-spacing:.08em; text-transform:uppercase; }
          .dev-live { display:flex; align-items:center; gap:8px; margin-bottom:5px; color:var(--dev-lime); }
          .dev-live::before { width:7px; height:7px; border-radius:50%; background:var(--dev-lime); box-shadow:0 0 12px rgba(183,244,119,.7); content:""; }
          .dev-main { min-width:0; }
          .dev-ribbon { display:flex; align-items:center; justify-content:space-between; gap:12px; padding:12px 26px; border-bottom:1px solid var(--dev-line); background:rgba(17,28,44,.48); color:var(--dev-muted); font:9px ui-monospace,"SF Mono",Menlo,monospace; letter-spacing:.1em; text-transform:uppercase; }
          .dev-ribbon-tag { padding:5px 9px; border:1px solid rgba(84,228,224,.2); border-radius:999px; background:rgba(84,228,224,.08); color:var(--dev-cyan); }
          .dev-ribbon-meta { display:flex; flex-wrap:wrap; gap:14px; justify-content:flex-end; }
          .dev-hero { padding:38px 30px 32px; border-bottom:1px solid var(--dev-line); background:radial-gradient(ellipse at 86% 0%,rgba(174,138,255,.09),transparent 38%),radial-gradient(ellipse at 10% 0%,rgba(84,228,224,.08),transparent 45%); }
          .dev-kicker,.dev-overline { color:var(--dev-cyan); font:10px ui-monospace,"SF Mono",Menlo,monospace; letter-spacing:.16em; text-transform:uppercase; }
          .dev-kicker { display:flex; align-items:center; gap:9px; margin-bottom:17px; }
          .dev-kicker::before { width:20px; height:1px; background:var(--dev-cyan); content:""; }
          .dev-hero h1 { max-width:700px; margin:0 0 16px; color:var(--dev-text); font-size:clamp(38px,6vw,64px); font-weight:780; letter-spacing:-.065em; line-height:.98; }
          .dev-hero h1 span { color:var(--dev-cyan); }
          .dev-hero .dev-lede { max-width:590px; margin:0; color:#aab8ca; font-size:15px; line-height:1.75; }
          .dev-section { padding:25px 30px; border-bottom:1px solid var(--dev-line); scroll-margin-top:82px; }
          .dev-section:last-of-type { border-bottom:0; }
          .dev-section-head { display:flex; align-items:center; gap:12px; margin-bottom:17px; }
          .dev-section-number { flex:none; padding:4px 8px; border:1px solid rgba(84,228,224,.22); border-radius:6px; background:rgba(84,228,224,.08); color:var(--dev-cyan); font:10px ui-monospace,"SF Mono",Menlo,monospace; }
          .dev-section-head h2 { margin:0; color:var(--dev-text); font-size:22px; letter-spacing:-.04em; }
          .dev-section-head h2 em { color:var(--dev-violet); font-family:"Iowan Old Style","Palatino Linotype",Palatino,Georgia,serif; font-weight:400; }
          .dev-section-rule { height:1px; flex:1; background:linear-gradient(90deg,var(--dev-line),transparent); }
          .dev-section p { max-width:72ch; margin:0 0 11px; color:#aab8ca; font-size:13px; line-height:1.8; }
          .dev-section p:last-child { margin-bottom:0; }
          .dev-section strong { color:var(--dev-text); }
          .dev-person { display:grid; grid-template-columns:minmax(180px,230px) minmax(0,1fr); border-bottom:1px solid var(--dev-line); background:rgba(17,28,44,.36); scroll-margin-top:82px; }
          .dev-portrait { position:relative; min-height:330px; overflow:hidden; border-right:1px solid var(--dev-line); background:linear-gradient(145deg,rgba(84,228,224,.12),rgba(174,138,255,.1)),#101a29; }
          .dev-portrait img { display:block; width:100%; height:100%; min-height:330px; object-fit:cover; object-position:center 16%; filter:grayscale(1) contrast(1.05); transition:filter .5s ease,transform .7s ease; }
          .dev-portrait:hover img { filter:grayscale(0) contrast(1); transform:scale(1.035); }
          .dev-portrait-label { position:absolute; top:0; left:0; padding:7px 10px; border-right:1px solid var(--dev-line); border-bottom:1px solid var(--dev-line); background:rgba(7,12,20,.84); color:var(--dev-cyan); font:9px ui-monospace,"SF Mono",Menlo,monospace; letter-spacing:.1em; text-transform:uppercase; backdrop-filter:blur(10px); }
          .dev-person-copy { display:flex; flex-direction:column; justify-content:center; padding:25px; }
          .dev-person-copy .dev-overline { margin-bottom:7px; }
          .dev-person-copy h2 { margin:0 0 8px; color:var(--dev-text); font-size:clamp(25px,3vw,34px); font-weight:780; letter-spacing:-.055em; line-height:1.05; }
          .dev-role { align-self:flex-start; margin-bottom:13px; padding:5px 9px; border:1px solid rgba(174,138,255,.24); border-radius:6px; background:rgba(174,138,255,.09); color:#c2aaff; font:9px ui-monospace,"SF Mono",Menlo,monospace; letter-spacing:.06em; text-transform:uppercase; }
          .dev-person-copy p { margin:0 0 9px; color:#aab8ca; font-size:12px; line-height:1.75; }
          .dev-vision { margin-top:6px; padding:13px 15px; border:1px solid var(--dev-line); border-left:2px solid var(--dev-lime); border-radius:0 10px 10px 0; background:rgba(7,12,20,.48); color:var(--dev-text); font-family:"Iowan Old Style","Palatino Linotype",Palatino,Georgia,serif; font-size:15px; font-style:italic; }
          .dev-vision span { display:block; margin-bottom:4px; color:var(--dev-lime); font:9px ui-monospace,"SF Mono",Menlo,monospace; letter-spacing:.12em; text-transform:uppercase; }
          .dev-principles { display:grid; grid-template-columns:repeat(3,minmax(0,1fr)); gap:10px; margin-top:16px; }
          .dev-principle { min-width:0; padding:15px; border:1px solid var(--dev-line); border-radius:12px; background:linear-gradient(145deg,rgba(20,33,51,.72),rgba(12,21,34,.6)); transition:transform .18s ease,border-color .18s ease,box-shadow .18s ease; }
          .dev-principle:hover { transform:translateY(-2px); border-color:rgba(84,228,224,.32); box-shadow:0 12px 28px -22px rgba(84,228,224,.4); }
          .dev-principle span { display:block; margin-bottom:14px; color:var(--dev-violet); font:9px ui-monospace,"SF Mono",Menlo,monospace; }
          .dev-principle h3 { margin:0 0 5px; color:var(--dev-text); font:700 15px ui-sans-serif,system-ui,sans-serif; }
          .dev-principle p { margin:0; color:var(--dev-muted); font-size:11px; line-height:1.6; }
          .dev-stack { display:grid; grid-template-columns:repeat(2,minmax(0,1fr)); gap:8px; margin-top:15px; }
          .dev-stack-item { display:flex; align-items:baseline; gap:10px; min-width:0; padding:11px 12px; border:1px solid var(--dev-line); border-radius:9px; background:rgba(17,28,44,.52); transition:border-color .18s ease,background .18s ease; }
          .dev-stack-item:hover { border-color:rgba(84,228,224,.3); background:rgba(84,228,224,.055); }
          .dev-stack-code { flex:none; color:var(--dev-cyan); font:9px ui-monospace,"SF Mono",Menlo,monospace; }
          .dev-stack-item strong { color:var(--dev-text); font-size:11px; }
          .dev-stack-item small { color:var(--dev-muted); font-size:10px; }
          .dev-next { background:radial-gradient(ellipse at 100% 100%,rgba(174,138,255,.08),transparent 45%); }
          .dev-closing { position:relative; overflow:hidden; padding:32px 24px; border-top:1px solid var(--dev-line); background:linear-gradient(135deg,rgba(84,228,224,.08),rgba(174,138,255,.07)); text-align:center; }
          .dev-closing::before { position:absolute; inset:0; background-image:linear-gradient(rgba(84,228,224,.025) 1px,transparent 1px),linear-gradient(90deg,rgba(84,228,224,.025) 1px,transparent 1px); background-size:32px 32px; content:""; pointer-events:none; }
          .dev-closing-inner { position:relative; }
          .dev-closing h2 { margin:9px 0 15px; color:var(--dev-text); font-size:clamp(20px,3vw,29px); letter-spacing:-.05em; }
          .dev-closing h2 em { color:var(--dev-cyan); font-family:"Iowan Old Style","Palatino Linotype",Palatino,Georgia,serif; font-weight:400; }
          .dev-closing-actions { display:flex; justify-content:center; flex-wrap:wrap; gap:10px; }
          .dev-closing .btn.secondary { border:1px solid var(--dev-line); background:rgba(17,28,44,.78); color:var(--dev-cyan); }
          .dev-footer { display:flex; justify-content:space-between; gap:10px; padding:13px 20px; color:var(--dev-muted); font:9px ui-monospace,"SF Mono",Menlo,monospace; letter-spacing:.07em; text-transform:uppercase; }
          .dev-footer strong { color:var(--dev-text); font-weight:600; }
          .dev-profile :focus-visible { outline:2px solid var(--dev-cyan); outline-offset:3px; }
          @media(max-width:900px) { .dev-shell { grid-template-columns:1fr; } .dev-rail { position:static; min-height:0; gap:14px; padding:17px 20px; border-right:0; border-bottom:1px solid var(--dev-line); } .dev-nav { display:flex; flex-wrap:wrap; gap:5px; } .dev-nav a { padding:7px 8px; } .dev-rail-foot { display:none; } .dev-person { grid-template-columns:minmax(170px,30%) minmax(0,1fr); } }
          @media(max-width:600px) { .dev-ribbon { align-items:flex-start; padding:11px 16px; } .dev-ribbon-meta { display:none; } .dev-hero { padding:28px 19px 24px; } .dev-section { padding:21px 19px; } .dev-person { grid-template-columns:1fr; } .dev-portrait { min-height:260px; max-height:320px; border-right:0; border-bottom:1px solid var(--dev-line); } .dev-portrait img { min-height:260px; max-height:320px; } .dev-person-copy { padding:20px; } .dev-principles,.dev-stack { grid-template-columns:1fr; } .dev-principle { padding:13px; } .dev-principle span { margin-bottom:8px; } .dev-footer { flex-direction:column; } }
          @media(prefers-reduced-motion:reduce) { .dev-profile *, .dev-profile *::before, .dev-profile *::after { animation:none!important; transition:none!important; scroll-behavior:auto!important; } }
        </style>
        <div class="dev-profile">
          <div class="dev-shell">
            <aside class="dev-rail" aria-label="Developer profile sections">
              <div><a class="dev-wordmark" href="#dev-top">Ledgerly<span>.</span></a><span class="dev-rail-label">About · Profile &amp; platform</span></div>
              <nav class="dev-nav" aria-label="On this page">
                <a href="#developer"><span>01</span> Developer</a>
                <a href="#platform"><span>02</span> Platform</a>
                <a href="#philosophy"><span>03</span> Philosophy</a>
                <a href="#technology"><span>04</span> Technology</a>
                <a href="#next"><span>05</span> What’s next</a>
              </nav>
              <div class="dev-rail-foot"><div class="dev-live">Processing overview</div>Document → Data → Workbook</div>
            </aside>
            <div class="dev-main">
              <div class="dev-ribbon"><span class="dev-ribbon-tag">About Ledgerly</span><div class="dev-ribbon-meta"><span>FinTech</span><span>Document engineering</span><span>2026</span></div></div>
              <header class="dev-hero" id="dev-top">
                <div class="dev-kicker">Financial data, re-engineered</div>
                <h1>Simplifying <span>financial</span><br>data.</h1>
                <p class="dev-lede">Engineering better possibilities — Ledgerly turns complex bank statements into structured, meaningful, accessible information.</p>
              </header>
              <section class="dev-person" id="developer" aria-labelledby="dev-person-title">
                <div class="dev-portrait"><span class="dev-portrait-label">01 / Developer</span><img src="https://res.cloudinary.com/dwpr0xrjq/image/upload/v1753267619/Leslie_Osale_j6phf5.jpg" alt="Portrait of Leslie Osale, founder and developer of Ledgerly" loading="lazy"></div>
                <div class="dev-person-copy">
                  <span class="dev-overline">Meet the developer</span>
                  <h2 id="dev-person-title">Leslie Osale</h2>
                  <span class="dev-role">Founder &amp; Developer — Ledgerly</span>
                  <p>Behind Ledgerly is Leslie Osale, an Economics graduate with a strong interest in software development, data science, financial technology and business intelligence.</p>
                  <p>Driven by curiosity and a passion for solving practical problems through technology, Leslie conceptualized and developed Ledgerly to address the inefficiencies associated with traditional bank statement processing.</p>
                  <p>Combining financial knowledge with programming and data analytics, he is building a platform that bridges the gap between financial documentation and intelligent data processing.</p>
                  <p>For Leslie, Ledgerly represents more than a software application. It is an ongoing engineering journey focused on turning practical challenges into technology-driven solutions.</p>
                  <div class="dev-vision"><span>The vision</span>Build technology that makes financial information easier to process, understand and use.</div>
                </div>
              </section>
              <section class="dev-section" id="platform" aria-labelledby="dev-platform-title">
                <div class="dev-section-head"><span class="dev-section-number">02</span><h2 id="dev-platform-title">The <em>Platform</em></h2><span class="dev-section-rule"></span></div>
                <p><strong>Ledgerly</strong> is a financial technology platform built to transform the way bank statements are processed, organized and understood.</p>
                <p>Created to address the challenges of manual financial data processing, Ledgerly combines software engineering, document processing and data analytics to turn complex bank statements into structured, meaningful and accessible financial information.</p>
                <p>PDF, Excel and CSV statements can be uploaded for transaction extraction. Password-protected PDFs prompt for a password, and scanned PDFs can be read with OCR. Extracted rows are editable, balance checks surface issues for review, and monthly summaries can be exported to Excel or printed.</p>
                <p>From transaction extraction and balance validation to monthly financial summaries and organized Excel reports, Ledgerly is designed to make financial workflows more efficient, accurate and manageable.</p>
              </section>
              <section class="dev-section" id="philosophy" aria-labelledby="dev-philosophy-title">
                <div class="dev-section-head"><span class="dev-section-number">03</span><h2 id="dev-philosophy-title">Our <em>Philosophy</em></h2><span class="dev-section-rule"></span></div>
                <p>We believe financial technology should do more than automate repetitive tasks. It should simplify complex processes, improve the accessibility of information and empower people to make better use of their data. Our approach is built around three principles:</p>
                <div class="dev-principles">
                  <article class="dev-principle"><span>P_01</span><h3>Simplicity</h3><p>Making complex financial processes easier to manage.</p></article>
                  <article class="dev-principle"><span>P_02</span><h3>Precision</h3><p>Prioritizing transaction integrity and reliable data processing.</p></article>
                  <article class="dev-principle"><span>P_03</span><h3>Innovation</h3><p>Continuously exploring better ways to transform financial information into useful insights.</p></article>
                </div>
              </section>
              <section class="dev-section" id="technology" aria-labelledby="dev-technology-title">
                <div class="dev-section-head"><span class="dev-section-number">04</span><h2 id="dev-technology-title">The <em>Technology</em></h2><span class="dev-section-rule"></span></div>
                <p>Ledgerly is engineered using a Python-based backend architecture powered by FastAPI. Its processing workflow brings together document extraction, transaction parsing, data validation and automated Excel reporting.</p>
                <div class="dev-stack" aria-label="Technology stack">
                  <div class="dev-stack-item"><span class="dev-stack-code">[PY]</span><strong>Python</strong><small>Core processing and logic</small></div>
                  <div class="dev-stack-item"><span class="dev-stack-code">[API]</span><strong>FastAPI</strong><small>Backend and request handling</small></div>
                  <div class="dev-stack-item"><span class="dev-stack-code">[PDF]</span><strong>pdfplumber &amp; pikepdf</strong><small>PDF text extraction and password handling</small></div>
                  <div class="dev-stack-item"><span class="dev-stack-code">[OCR]</span><strong>PDFium, RapidOCR &amp; ONNX Runtime</strong><small>Scanned-page rendering and text recognition</small></div>
                  <div class="dev-stack-item"><span class="dev-stack-code">[DATA]</span><strong>Transaction processing</strong><small>Parsing, validation and monthly summaries</small></div>
                  <div class="dev-stack-item"><span class="dev-stack-code">[XLS]</span><strong>openpyxl</strong><small>Excel workbook generation and reporting</small></div>
                </div>
                <p style="margin-top:14px">The platform continues to evolve, with ongoing improvements focused on extraction accuracy, performance, document compatibility and reliability. Scanned-document OCR models may need to download the first time OCR is used.</p>
              </section>
              <section class="dev-section dev-next" id="next" aria-labelledby="dev-next-title">
                <div class="dev-section-head"><span class="dev-section-number">05</span><h2 id="dev-next-title">Towards <em>what’s next</em></h2><span class="dev-section-rule"></span></div>
                <p>Ledgerly is an evolving project with ambitions beyond document conversion. Our long-term direction is to explore smarter financial reconciliation, deeper transaction analytics, automated reporting and more accessible financial data tools.</p>
              </section>
              <section class="dev-closing" aria-labelledby="dev-closing-title">
                <div class="dev-closing-inner"><span class="dev-overline">// End of profile</span><h2 id="dev-closing-title">Ledgerly. <em>Making financial data work smarter.</em></h2><div class="dev-closing-actions"><a class="btn secondary" href="#dev-top">Back to top ↑</a><a class="btn" href="/upload">Upload a statement</a></div></div>
              </section>
              <footer class="dev-footer"><span>© Ledgerly — Financial data, re-engineered</span><strong>// END_OF_PROFILE</strong></footer>
            </div>
          </div>
        </div>
    """)


@app.get("/help.html", response_class=HTMLResponse)
def help_page():
    faqs = [
        (
            "What file formats and sizes does Ledgerly support?",
            "Upload PDF, XLSX, XLS, or CSV statements up to 20 MB. Results depend on the layout and readability of the statement.",
        ),
        (
            "Can I upload a password-protected PDF?",
            "Yes. Ledgerly prompts for the PDF's document password when needed. If it is rejected, check the password and try again. Never enter your online banking password, PIN, or OTP.",
        ),
        (
            "Can Ledgerly read scanned statements?",
            "Yes. Image-only PDF pages are processed with OCR. First-time OCR use may require the server to download its English recognition models. Review OCR-extracted dates, descriptions, and amounts against the original.",
        ),
        (
            "Why did my statement fail to process?",
            "Check that the file opens normally, is no larger than 20 MB, and uses a supported format. For a protected PDF, verify its document password. Scans should be upright, clear, and legible.",
        ),
        (
            "Are extracted transactions automatically verified?",
            "Ledgerly runs validation checks, including balance arithmetic where the statement provides enough information. Review every row and any flagged issues against the original statement; you can edit rows and save them to recalculate the results.",
        ),
        (
            "What can I download after processing?",
            "Download the Excel report for the extracted transactions and monthly summaries. The results page also lets you review edits and print the available tables.",
        ),
    ]
    faq_markup = "".join(
        f"""
        <article class="support-faq-item">
          <h3><button class="support-faq-question" id="faq-question-{index}" type="button" aria-expanded="false" aria-controls="faq-answer-{index}">
            <span class="support-faq-number">Q_{index:02d}</span>
            <span class="support-faq-text">{html.escape(question)}</span>
            <span class="support-faq-toggle" aria-hidden="true">+</span>
          </button></h3>
          <div class="support-faq-answer" id="faq-answer-{index}" role="region" aria-labelledby="faq-question-{index}" hidden>
            <p>{html.escape(answer)}</p>
          </div>
        </article>"""
        for index, (question, answer) in enumerate(faqs, start=1)
    )
    return page("Help", f"""
      <style>
        .support-page {{ --support-bg:#070b13; --support-panel:#0d1522; --support-panel-raised:#111c2c; --support-line:rgba(127,179,211,.15); --support-cyan:#54e4e0; --support-violet:#ae8aff; --support-lime:#b7f477; --support-red:#ff8b91; --support-text:#e7f0fa; --support-muted:#899bb2; color:var(--support-text); }}
        .support-page [hidden] {{ display:none!important; }}
        .support-shell {{ display:grid; grid-template-columns:208px minmax(0,1fr); overflow:hidden; border:1px solid var(--support-line); border-radius:20px; background:rgba(8,14,24,.84); box-shadow:0 26px 72px -42px rgba(0,0,0,.92),0 0 48px rgba(84,228,224,.04); backdrop-filter:blur(16px); }}
        .support-rail {{ position:sticky; top:82px; align-self:start; display:flex; flex-direction:column; gap:25px; min-height:640px; padding:22px 14px; border-right:1px solid var(--support-line); background:rgba(11,17,28,.76); }}
        .support-brand {{ color:var(--support-text); font-size:21px; font-weight:800; letter-spacing:-.06em; }}
        .support-brand span {{ color:var(--support-cyan); }}
        .support-version {{ display:block; margin-top:5px; color:var(--support-muted); font:9px ui-monospace,"SF Mono",Menlo,monospace; letter-spacing:.1em; text-transform:uppercase; }}
        .support-nav-label {{ display:flex; align-items:center; gap:8px; margin-bottom:9px; color:var(--support-muted); font:9px ui-monospace,"SF Mono",Menlo,monospace; letter-spacing:.12em; text-transform:uppercase; }}
        .support-nav-label::after {{ height:1px; flex:1; background:var(--support-line); content:""; }}
        .support-nav {{ display:grid; gap:4px; }}
        .support-nav a {{ display:flex; align-items:center; gap:9px; padding:9px 7px; border-left:2px solid transparent; border-radius:0 7px 7px 0; color:var(--support-muted); font-size:11px; font-weight:650; transition:color .18s ease,border-color .18s ease,background .18s ease; }}
        .support-nav a span {{ color:#528f96; font:9px ui-monospace,"SF Mono",Menlo,monospace; }}
        .support-nav a:hover,.support-nav a:focus-visible {{ border-left-color:var(--support-cyan); background:rgba(84,228,224,.06); color:var(--support-text); text-decoration:none; }}
        .support-nav a:hover span {{ color:var(--support-cyan); }}
        .support-rail-foot {{ margin-top:auto; padding-top:14px; border-top:1px solid var(--support-line); color:var(--support-muted); font:9px/1.8 ui-monospace,"SF Mono",Menlo,monospace; letter-spacing:.07em; text-transform:uppercase; }}
        .support-status {{ display:flex; align-items:center; gap:7px; margin-bottom:4px; color:var(--support-lime); }}
        .support-status::before {{ width:6px; height:6px; border-radius:50%; background:var(--support-lime); box-shadow:0 0 10px rgba(183,244,119,.6); content:""; }}
        .support-main {{ min-width:0; }}
        .support-topbar {{ display:flex; align-items:center; gap:8px; padding:10px 20px; border-bottom:1px solid var(--support-line); background:rgba(17,28,44,.48); color:var(--support-muted); font:9px ui-monospace,"SF Mono",Menlo,monospace; letter-spacing:.09em; text-transform:uppercase; }}
        .support-topbar .support-path-separator {{ color:var(--support-cyan); }}
        .support-topbar .support-path-active {{ color:var(--support-cyan); }}
        .support-topbar .support-spacer {{ flex:1; }}
        .support-clock {{ color:var(--support-lime); white-space:nowrap; }}
        .support-hero {{ padding:30px 24px 24px; border-bottom:1px solid var(--support-line); background:radial-gradient(ellipse at 86% 0%,rgba(174,138,255,.075),transparent 40%),radial-gradient(ellipse at 8% 0%,rgba(84,228,224,.07),transparent 44%); }}
        .support-kicker {{ display:flex; align-items:center; gap:9px; margin-bottom:14px; color:var(--support-cyan); font:9px ui-monospace,"SF Mono",Menlo,monospace; letter-spacing:.13em; text-transform:uppercase; }}
        .support-kicker-tag {{ padding:4px 7px; border:1px solid rgba(84,228,224,.2); border-radius:4px; background:rgba(84,228,224,.07); }}
        .support-hero h1 {{ margin:0 0 9px; color:var(--support-text); font-size:clamp(29px,4vw,43px); font-weight:780; letter-spacing:-.06em; line-height:1.04; }}
        .support-hero h1 span {{ color:var(--support-cyan); }}
        .support-lede {{ max-width:62ch; margin:0 0 18px; color:#aab8ca; font-size:13px; line-height:1.7; }}
        .support-terminal {{ max-width:620px; border:1px solid rgba(84,228,224,.26); border-radius:11px; background:rgba(7,12,20,.62); box-shadow:0 0 24px -8px rgba(84,228,224,.15); }}
        .support-terminal-head {{ display:flex; align-items:center; gap:5px; padding:8px 10px; border-bottom:1px solid var(--support-line); background:rgba(84,228,224,.035); }}
        .support-terminal-dot {{ width:6px; height:6px; border-radius:50%; background:#78909a; opacity:.72; }}
        .support-terminal-dot:first-child {{ background:var(--support-red); }}
        .support-terminal-dot:nth-child(2) {{ background:#f6cb70; }}
        .support-terminal-dot:nth-child(3) {{ background:var(--support-lime); }}
        .support-terminal-title {{ margin-left:6px; color:var(--support-muted); font:8px ui-monospace,"SF Mono",Menlo,monospace; letter-spacing:.08em; text-transform:uppercase; }}
        .support-search-row {{ display:flex; align-items:center; gap:9px; padding:10px 12px; }}
        .support-search-prompt {{ color:var(--support-cyan); font:600 13px ui-monospace,"SF Mono",Menlo,monospace; }}
        .support-search {{ width:100%; min-width:0; padding:4px 0; border:0; outline:none; background:transparent; color:var(--support-text); font:12px ui-monospace,"SF Mono",Menlo,monospace; }}
        .support-search::placeholder {{ color:var(--support-muted); opacity:.8; }}
        .support-search:focus-visible {{ outline:2px solid var(--support-cyan); outline-offset:3px; border-radius:2px; }}
        .support-search-foot {{ padding:7px 12px; border-top:1px solid var(--support-line); color:var(--support-muted); font:8px ui-monospace,"SF Mono",Menlo,monospace; letter-spacing:.05em; }}
        .support-section {{ padding:23px 24px; border-bottom:1px solid var(--support-line); scroll-margin-top:82px; }}
        .support-section:last-of-type {{ border-bottom:0; }}
        .support-section-head {{ display:flex; align-items:center; gap:10px; margin-bottom:14px; flex-wrap:wrap; }}
        .support-section-number {{ padding:4px 7px; border:1px solid rgba(84,228,224,.22); border-radius:4px; background:rgba(84,228,224,.09); color:var(--support-cyan); font:9px ui-monospace,"SF Mono",Menlo,monospace; }}
        .support-section-head h2 {{ margin:0; color:var(--support-text); font-size:clamp(17px,2.4vw,22px); letter-spacing:-.04em; }}
        .support-section-head h2 em {{ color:var(--support-cyan); font-style:normal; }}
        .support-section-rule {{ height:1px; min-width:18px; flex:1; background:linear-gradient(90deg,var(--support-line),transparent); }}
        .support-section-meta {{ color:var(--support-muted); font:8px ui-monospace,"SF Mono",Menlo,monospace; letter-spacing:.06em; text-transform:uppercase; }}
        .support-section-intro {{ margin:0 0 13px; color:#aab8ca; font-size:12px; line-height:1.7; }}
        .support-steps,.support-troubles {{ display:grid; grid-template-columns:repeat(2,minmax(0,1fr)); gap:9px; }}
        .support-step {{ position:relative; overflow:hidden; padding:13px; border:1px solid var(--support-line); border-radius:10px; background:linear-gradient(155deg,rgba(84,228,224,.035),rgba(7,12,20,.42)); transition:transform .18s ease,border-color .18s ease,box-shadow .18s ease; }}
        .support-step::before {{ position:absolute; top:0; left:0; right:0; height:1px; background:linear-gradient(90deg,var(--support-cyan),transparent); opacity:0; content:""; transition:opacity .18s ease; }}
        .support-step:hover {{ transform:translateY(-2px); border-color:rgba(84,228,224,.32); box-shadow:0 0 25px -14px rgba(84,228,224,.4); }}
        .support-step:hover::before {{ opacity:1; }}
        .support-step-top {{ display:flex; justify-content:space-between; align-items:baseline; margin-bottom:8px; }}
        .support-step-num {{ color:rgba(84,228,224,.55); font-size:21px; font-weight:750; letter-spacing:-.06em; line-height:1; }}
        .support-step-code {{ padding:2px 5px; border:1px solid var(--support-line); color:var(--support-muted); font:8px ui-monospace,"SF Mono",Menlo,monospace; }}
        .support-step h3,.support-trouble h3 {{ margin:0 0 4px; color:var(--support-text); font-size:12px; font-weight:700; line-height:1.35; }}
        .support-step p,.support-trouble p {{ margin:0; color:var(--support-muted); font-size:10px; line-height:1.6; }}
        .support-faq {{ overflow:hidden; border:1px solid var(--support-line); border-radius:10px; background:rgba(7,12,20,.46); }}
        .support-faq-item + .support-faq-item {{ border-top:1px solid var(--support-line); }}
        .support-faq-item h3 {{ margin:0; }}
        .support-faq-question {{ display:flex; width:100%; align-items:center; gap:10px; padding:12px; border:0; background:transparent; color:#bdcad9; text-align:left; font:500 11px ui-monospace,"SF Mono",Menlo,monospace; cursor:pointer; transition:background .16s ease,color .16s ease; }}
        .support-faq-question:hover,.support-faq-question[aria-expanded="true"] {{ background:rgba(84,228,224,.055); color:var(--support-text); }}
        .support-faq-number {{ flex:none; color:var(--support-cyan); font-size:9px; }}
        .support-faq-text {{ flex:1; }}
        .support-faq-toggle {{ flex:none; color:var(--support-cyan); font-size:17px; line-height:1; transition:transform .18s ease; }}
        .support-faq-question[aria-expanded="true"] .support-faq-toggle {{ transform:rotate(45deg); }}
        .support-faq-answer {{ padding:0 12px 12px 48px; }}
        .support-faq-answer p {{ margin:0; color:var(--support-muted); font-size:11px; line-height:1.7; }}
        .support-empty {{ margin:0; padding:14px; color:var(--support-muted); font-size:11px; }}
        .support-trouble {{ display:flex; align-items:flex-start; gap:9px; padding:11px; border:1px solid var(--support-line); border-radius:9px; background:rgba(7,12,20,.42); transition:border-color .18s ease,opacity .18s ease; }}
        .support-error-tag {{ flex:none; padding:3px 5px; border:1px solid rgba(255,139,145,.26); border-radius:4px; background:rgba(255,139,145,.07); color:var(--support-red); font:8px ui-monospace,"SF Mono",Menlo,monospace; }}
        .support-trouble h3 {{ font-size:11px; }}
        .support-trouble p {{ font-size:10px; }}
        .support-contact-intro {{ margin:0 0 12px; color:var(--support-muted); font-size:11px; }}
        .support-contacts {{ display:grid; gap:8px; }}
        .support-contact-card {{ display:flex; align-items:center; justify-content:space-between; gap:12px; flex-wrap:wrap; padding:11px 12px; border:1px solid var(--support-line); border-radius:9px; background:rgba(7,12,20,.42); transition:border-color .18s ease,background .18s ease; }}
        .support-contact-card:hover {{ border-color:rgba(84,228,224,.3); background:rgba(84,228,224,.025); }}
        .support-contact-label {{ margin-bottom:3px; color:#e7cb82; font:8px ui-monospace,"SF Mono",Menlo,monospace; letter-spacing:.08em; text-transform:uppercase; }}
        .support-contact-value {{ color:var(--support-text); font:11px ui-monospace,"SF Mono",Menlo,monospace; overflow-wrap:anywhere; }}
        .support-contact-actions {{ display:flex; gap:6px; flex-wrap:wrap; }}
        .support-action {{ display:inline-flex; min-height:34px; align-items:center; justify-content:center; padding:0 10px; border:1px solid rgba(84,228,224,.3); border-radius:7px; background:rgba(84,228,224,.07); color:var(--support-cyan); font:8px ui-monospace,"SF Mono",Menlo,monospace; letter-spacing:.06em; text-transform:uppercase; cursor:pointer; transition:background .16s ease,color .16s ease,border-color .16s ease; }}
        .support-action:hover {{ border-color:var(--support-cyan); background:var(--support-cyan); color:#071318; text-decoration:none; }}
        .support-action.ghost {{ border-color:var(--support-line); background:transparent; color:var(--support-muted); }}
        .support-action.ghost:hover {{ border-color:rgba(84,228,224,.3); background:rgba(84,228,224,.07); color:var(--support-cyan); }}
        .support-feedback {{ min-height:17px; margin:7px 0 0; color:var(--support-cyan); font-size:10px; }}
        .support-report {{ position:relative; overflow:hidden; margin-top:13px; border:1px solid rgba(174,138,255,.3); border-radius:11px; background:rgba(7,12,20,.55); box-shadow:0 0 30px -20px rgba(174,138,255,.5); }}
        .support-report::before {{ position:absolute; top:0; left:0; right:0; height:2px; background:linear-gradient(90deg,var(--support-violet),var(--support-cyan),transparent); content:""; }}
        .support-report-head {{ display:flex; justify-content:space-between; gap:7px; flex-wrap:wrap; padding:10px 12px; border-bottom:1px solid var(--support-line); }}
        .support-report-head strong {{ color:var(--support-violet); font:600 9px ui-monospace,"SF Mono",Menlo,monospace; letter-spacing:.1em; text-transform:uppercase; }}
        .support-report-head span {{ color:var(--support-muted); font:8px ui-monospace,"SF Mono",Menlo,monospace; text-transform:uppercase; }}
        .support-report-body {{ padding:12px; }}
        .support-field {{ margin-bottom:10px; }}
        .support-field label {{ display:block; margin-bottom:5px; color:var(--support-muted); font:8px ui-monospace,"SF Mono",Menlo,monospace; letter-spacing:.08em; text-transform:uppercase; }}
        .support-field label::before {{ color:var(--support-cyan); content:"> "; }}
        .support-field input,.support-field select,.support-field textarea {{ width:100%; min-height:38px; padding:9px 10px; border:1px solid var(--support-line); border-radius:7px; outline:none; background:var(--support-panel); color:var(--support-text); font:11px ui-monospace,"SF Mono",Menlo,monospace; }}
        .support-field textarea {{ min-height:90px; resize:vertical; }}
        .support-field select option {{ background:var(--support-panel); color:var(--support-text); }}
        .support-field input:focus,.support-field select:focus,.support-field textarea:focus {{ border-color:rgba(84,228,224,.55); box-shadow:0 0 0 3px rgba(84,228,224,.08); }}
        .support-field input::placeholder,.support-field textarea::placeholder {{ color:var(--support-muted); opacity:.7; }}
        .support-form-foot {{ display:flex; align-items:center; gap:10px; flex-wrap:wrap; }}
        .support-form-note {{ flex:1; min-width:180px; color:var(--support-muted); font:9px/1.6 ui-monospace,"SF Mono",Menlo,monospace; }}
        .support-form-note::before {{ color:#e7cb82; content:"// "; }}
        .support-security {{ border-bottom:1px solid rgba(255,139,145,.2); background:repeating-linear-gradient(45deg,rgba(255,139,145,.018) 0,rgba(255,139,145,.018) 8px,transparent 8px,transparent 16px),rgba(122,42,42,.08); }}
        .support-security-badge {{ display:inline-flex; align-items:center; gap:6px; margin-bottom:10px; padding:4px 7px; border:1px solid rgba(255,139,145,.25); border-radius:5px; background:rgba(255,139,145,.07); color:var(--support-red); font:8px ui-monospace,"SF Mono",Menlo,monospace; letter-spacing:.08em; text-transform:uppercase; }}
        .support-security h2 {{ margin:0 0 10px; color:var(--support-red); font-size:18px; }}
        .support-security p {{ margin:0 0 8px; color:#d5aeb2; font-size:11px; line-height:1.7; }}
        .support-security p:last-child {{ margin-bottom:0; }}
        .support-security strong {{ color:#ffd0d3; }}
        .support-closing {{ position:relative; overflow:hidden; padding:27px 20px; border-bottom:1px solid var(--support-line); background:radial-gradient(ellipse at 50% 120%,rgba(84,228,224,.11),transparent 65%),rgba(11,17,28,.6); text-align:center; }}
        .support-closing-kicker {{ color:var(--support-cyan); font:8px ui-monospace,"SF Mono",Menlo,monospace; letter-spacing:.14em; text-transform:uppercase; }}
        .support-closing h2 {{ margin:8px 0 13px; color:var(--support-text); font-size:clamp(18px,3vw,25px); letter-spacing:-.045em; }}
        .support-closing h2 em {{ color:var(--support-cyan); font-style:normal; }}
        .support-footer {{ display:flex; justify-content:space-between; gap:9px; flex-wrap:wrap; padding:11px 17px; background:rgba(7,12,20,.42); color:var(--support-muted); font:8px ui-monospace,"SF Mono",Menlo,monospace; letter-spacing:.06em; text-transform:uppercase; }}
        .support-footer .support-footer-signature {{ color:var(--support-cyan); }}
        .support-page :focus-visible {{ outline:2px solid var(--support-cyan); outline-offset:3px; }}
        @media(max-width:900px) {{ .support-shell {{ grid-template-columns:1fr; }} .support-rail {{ position:static; min-height:0; gap:14px; padding:15px 18px; border-right:0; border-bottom:1px solid var(--support-line); }} .support-nav {{ display:flex; flex-wrap:wrap; gap:4px; }} .support-nav a {{ padding:7px 6px; font-size:10px; }} .support-rail-foot {{ display:none; }} }}
        @media(max-width:600px) {{ .support-topbar {{ padding:9px 14px; font-size:8px; }} .support-clock {{ display:none; }} .support-hero {{ padding:23px 16px 19px; }} .support-section {{ padding:19px 16px; }} .support-steps,.support-troubles {{ grid-template-columns:1fr; }} .support-section-meta {{ width:100%; margin-left:34px; }} .support-contact-card {{ align-items:flex-start; flex-direction:column; }} .support-contact-actions {{ width:100%; }} .support-action {{ flex:1; }} .support-form-note {{ min-width:100%; }} .support-footer {{ flex-direction:column; }} }}
        @media(prefers-reduced-motion:reduce) {{ .support-page *, .support-page *::before, .support-page *::after {{ scroll-behavior:auto!important; animation:none!important; transition:none!important; }} }}
      </style>
      <div class="support-page">
        <div class="support-shell">
          <aside class="support-rail" aria-label="Help and support sections">
            <div><a class="support-brand" href="#support-top">Ledgerly<span>_</span></a><span class="support-version">Help &amp; support</span></div>
            <nav aria-label="Support topics">
              <span class="support-nav-label">Support index</span>
              <div class="support-nav">
                <a href="#getting-started"><span>01</span> Getting started</a>
                <a href="#faq"><span>02</span> FAQs</a>
                <a href="#troubleshooting"><span>03</span> Troubleshooting</a>
                <a href="#contact"><span>04</span> Contact support</a>
                <a href="#security"><span>05</span> Security notice</a>
              </div>
            </nav>
            <div class="support-rail-foot"><div class="support-status">Support information</div>PDF · XLSX · XLS · CSV<br>Maximum upload: 20 MB</div>
          </aside>
          <div class="support-main">
            <div class="support-topbar" aria-label="Breadcrumb"><span>Ledgerly</span><span class="support-path-separator">/</span><span>Support</span><span class="support-path-separator">/</span><span class="support-path-active">Help centre</span><span class="support-spacer"></span><time class="support-clock" id="support-clock" aria-label="East Africa Time">--:--:-- EAT</time></div>
            <header class="support-hero" id="support-top">
              <div class="support-kicker"><span class="support-kicker-tag">Support centre</span><span>// Help &amp; support</span></div>
              <h1>How can we <span>help</span> you?</h1>
              <p class="support-lede">Find answers, resolve processing issues and get help turning your statement into a report you can review.</p>
              <div class="support-terminal" role="search">
                <div class="support-terminal-head"><span class="support-terminal-dot"></span><span class="support-terminal-dot"></span><span class="support-terminal-dot"></span><span class="support-terminal-title">Search support topics</span></div>
                <div class="support-search-row"><span class="support-search-prompt" aria-hidden="true">$</span><input class="support-search" id="support-search" type="search" placeholder="Search for help and answers…" aria-label="Search frequently asked questions and troubleshooting topics" autocomplete="off"></div>
                <div class="support-search-foot" id="support-search-status" role="status" aria-live="polite">Search FAQs and troubleshooting · press Esc to clear</div>
              </div>
            </header>
            <section class="support-section" id="getting-started" aria-labelledby="support-start-title">
              <div class="support-section-head"><span class="support-section-number">01</span><h2 id="support-start-title">Getting <em>started</em></h2><span class="support-section-rule"></span><span class="support-section-meta">4 steps</span></div>
              <p class="support-section-intro">Follow these steps to turn a statement into an organized, editable Excel report.</p>
              <div class="support-steps">
                <article class="support-step"><div class="support-step-top"><span class="support-step-num">01</span><span class="support-step-code">UPLOAD</span></div><h3>Choose your statement</h3><p>Upload a PDF, XLSX, XLS, or CSV file up to 20 MB.</p></article>
                <article class="support-step"><div class="support-step-top"><span class="support-step-num">02</span><span class="support-step-code">ACCESS</span></div><h3>Enter the PDF password</h3><p>If a PDF is protected, enter its document password in Ledgerly’s password prompt.</p></article>
                <article class="support-step"><div class="support-step-top"><span class="support-step-num">03</span><span class="support-step-code">REVIEW</span></div><h3>Check extracted transactions</h3><p>Review and edit dates, descriptions, credits, debits, balances, and any validation issues. OCR results need careful review.</p></article>
                <article class="support-step"><div class="support-step-top"><span class="support-step-num">04</span><span class="support-step-code">EXPORT</span></div><h3>Download your report</h3><p>Save the Excel workbook or print the available result tables.</p></article>
              </div>
            </section>
            <section class="support-section" id="faq" aria-labelledby="support-faq-title">
              <div class="support-section-head"><span class="support-section-number">02</span><h2 id="support-faq-title">Frequently asked <em>questions</em></h2><span class="support-section-rule"></span><span class="support-section-meta">{len(faqs)} topics</span></div>
              <div class="support-faq" id="support-faq-list">{faq_markup}<p class="support-empty" id="support-faq-empty" hidden>No matching FAQ topics. Try another search.</p></div>
            </section>
            <section class="support-section" id="troubleshooting" aria-labelledby="support-troubleshooting-title">
              <div class="support-section-head"><span class="support-section-number">03</span><h2 id="support-troubleshooting-title"><em>Troubleshooting</em></h2><span class="support-section-rule"></span><span class="support-section-meta">5 common issues</span></div>
              <p class="support-section-intro">Try these quick checks before contacting support.</p>
              <div class="support-troubles" id="support-troubles">
                <article class="support-trouble"><span class="support-error-tag">ERR_01</span><div><h3>Upload unsuccessful</h3><p>Use a PDF, XLSX, XLS, or CSV file no larger than 20 MB, and retry the upload.</p></div></article>
                <article class="support-trouble"><span class="support-error-tag">ERR_02</span><div><h3>Password was rejected</h3><p>Confirm the PDF’s document password. Banking PINs, online banking passwords, and OTPs are not document passwords.</p></div></article>
                <article class="support-trouble"><span class="support-error-tag">ERR_03</span><div><h3>No readable transactions found</h3><p>Check that the statement is legible and its pages are upright. For a scan, try a clearer copy or an Excel/CSV export.</p></div></article>
                <article class="support-trouble"><span class="support-error-tag">ERR_04</span><div><h3>Processing is taking longer</h3><p>Large or scanned statements can take longer. Keep the processing page open and allow the job to finish.</p></div></article>
                <article class="support-trouble"><span class="support-error-tag">ERR_05</span><div><h3>A transaction looks wrong or is missing</h3><p>Compare the output with the original statement, edit extracted rows on the results page, then save to refresh validation and totals.</p></div></article>
              </div>
              <p class="support-empty" id="support-troubles-empty" hidden>No matching troubleshooting topics. Try another search.</p>
            </section>
            <section class="support-section" id="contact" aria-labelledby="support-contact-title">
              <div class="support-section-head"><span class="support-section-number">04</span><h2 id="support-contact-title">Contact <em>support</em></h2><span class="support-section-rule"></span><span class="support-section-meta">Direct channels</span></div>
              <p class="support-contact-intro">For help with an upload or report, contact support using one of these channels.</p>
              <div class="support-contacts">
                <article class="support-contact-card"><div><div class="support-contact-label">Phone / WhatsApp</div><div class="support-contact-value">+254 705 809 412</div></div><div class="support-contact-actions"><a class="support-action" href="https://wa.me/254705809412" target="_blank" rel="noopener noreferrer">Open WhatsApp</a><button class="support-action ghost" type="button" data-copy="+254 705 809 412">Copy number</button></div></article>
                <article class="support-contact-card"><div><div class="support-contact-label">General support</div><div class="support-contact-value">osale.leslie01@gmail.com</div></div><div class="support-contact-actions"><a class="support-action" href="mailto:osale.leslie01@gmail.com?subject=Ledgerly%20Support%20Request">Email support</a><button class="support-action ghost" type="button" data-copy="osale.leslie01@gmail.com">Copy email</button></div></article>
                <article class="support-contact-card"><div><div class="support-contact-label">Management / business enquiries</div><div class="support-contact-value">managingdirector@starkvilleadventures.co.ke</div></div><div class="support-contact-actions"><a class="support-action" href="mailto:managingdirector@starkvilleadventures.co.ke?subject=Ledgerly%20Business%20Enquiry">Email management</a><button class="support-action ghost" type="button" data-copy="managingdirector@starkvilleadventures.co.ke">Copy email</button></div></article>
              </div>
              <p class="support-feedback" id="support-copy-status" role="status" aria-live="polite"></p>
              <form class="support-report" id="support-report" novalidate>
                <div class="support-report-head"><strong>Prepare a support request</strong><span>Upload · extraction · missing rows</span></div>
                <div class="support-report-body">
                  <div class="support-field"><label for="support-email">Your email</label><input id="support-email" name="email" type="email" placeholder="you@example.com" autocomplete="email" required></div>
                  <div class="support-field"><label for="support-issue-type">Issue type</label><select id="support-issue-type" name="issue_type"><option>Upload failure</option><option>PDF password issue</option><option>OCR or extraction error</option><option>Missing transactions</option><option>Processing takes too long</option><option>Other</option></select></div>
                  <div class="support-field"><label for="support-message">Describe the issue</label><textarea id="support-message" name="message" placeholder="What happened? Include the file type and processing stage if relevant." required></textarea></div>
                  <div class="support-form-foot"><button class="support-action" type="submit">Open email draft →</button><span class="support-form-note">This opens your email app; it does not send a report directly. Never include a banking PIN, password, OTP, or statement password.</span></div>
                  <p class="support-feedback" id="support-report-status" role="status" aria-live="polite"></p>
                </div>
              </form>
            </section>
            <section class="support-section support-security" id="security" aria-labelledby="support-security-title">
              <span class="support-security-badge">Important security notice</span>
              <h2 id="support-security-title">Protect your banking credentials</h2>
              <p>Never share your banking PIN, online banking password, OTP, or other banking authentication credentials with anyone.</p>
              <p>Only enter a <strong>PDF document password</strong> in Ledgerly’s password prompt when processing a protected statement. Do not email or send a statement password, banking credentials, or an unredacted statement through ordinary support channels.</p>
            </section>
            <section class="support-closing" aria-labelledby="support-closing-title"><span class="support-closing-kicker">// End of support guide</span><h2 id="support-closing-title">Making financial data <em>work smarter.</em></h2><a class="support-action" href="#support-top">↑ Back to top</a></section>
            <footer class="support-footer"><span>© 2026 Ledgerly — support centre</span><span class="support-footer-signature">// SUPPORT :: LEDGERLY</span></footer>
          </div>
        </div>
      </div>
      <script>
        (() => {{
          const search = document.getElementById('support-search');
          const searchStatus = document.getElementById('support-search-status');
          const faqItems = [...document.querySelectorAll('.support-faq-item')];
          const troubleItems = [...document.querySelectorAll('.support-trouble')];
          const faqEmpty = document.getElementById('support-faq-empty');
          const troubleEmpty = document.getElementById('support-troubles-empty');

          search.addEventListener('input', () => {{
            const query = search.value.trim().toLocaleLowerCase();
            let faqCount = 0;
            let troubleCount = 0;
            for (const item of faqItems) {{
              const matches = !query || item.textContent.toLocaleLowerCase().includes(query);
              item.hidden = !matches;
              if (!matches) {{
                const button = item.querySelector('.support-faq-question');
                button.setAttribute('aria-expanded', 'false');
                item.querySelector('.support-faq-answer').hidden = true;
              }} else if (query) {{
                faqCount += 1;
              }}
            }}
            for (const item of troubleItems) {{
              const matches = !query || item.textContent.toLocaleLowerCase().includes(query);
              item.hidden = !matches;
              if (matches && query) troubleCount += 1;
            }}
            faqEmpty.hidden = faqCount > 0 || !query;
            troubleEmpty.hidden = troubleCount > 0 || !query;
            searchStatus.textContent = query
              ? `Found ${{faqCount + troubleCount}} match${{faqCount + troubleCount === 1 ? '' : 'es'}} — FAQ: ${{faqCount}} · troubleshooting: ${{troubleCount}}`
              : 'Search FAQs and troubleshooting · press Esc to clear';
          }});
          search.addEventListener('keydown', event => {{
            if (event.key === 'Escape') {{
              search.value = '';
              search.dispatchEvent(new Event('input'));
              search.blur();
            }}
          }});

          for (const button of document.querySelectorAll('.support-faq-question')) {{
            button.addEventListener('click', () => {{
              const answer = document.getElementById(button.getAttribute('aria-controls'));
              const opening = button.getAttribute('aria-expanded') !== 'true';
              for (const other of document.querySelectorAll('.support-faq-question')) {{
                other.setAttribute('aria-expanded', 'false');
                document.getElementById(other.getAttribute('aria-controls')).hidden = true;
              }}
              button.setAttribute('aria-expanded', String(opening));
              answer.hidden = !opening;
            }});
          }}

          const copyStatus = document.getElementById('support-copy-status');
          for (const button of document.querySelectorAll('[data-copy]')) {{
            button.addEventListener('click', async () => {{
              try {{
                if (!navigator.clipboard?.writeText) throw new Error('Clipboard access is unavailable in this browser.');
                await navigator.clipboard.writeText(button.dataset.copy);
                copyStatus.textContent = 'Copied to clipboard.';
              }} catch (error) {{
                copyStatus.textContent = 'Could not copy automatically. Select and copy the contact details above.';
                console.error('Unable to copy support contact:', error);
              }}
            }});
          }}

          document.getElementById('support-report').addEventListener('submit', event => {{
            event.preventDefault();
            const form = event.currentTarget;
            const email = document.getElementById('support-email');
            const message = document.getElementById('support-message');
            if (!email.value.trim() || !email.validity.valid || !message.value.trim()) {{
              form.reportValidity();
              document.getElementById('support-report-status').textContent = 'Enter a valid email address and describe the issue.';
              return;
            }}
            const issue = document.getElementById('support-issue-type').value;
            const subject = encodeURIComponent(`Ledgerly support: ${{issue}}`);
            const body = encodeURIComponent(`Reply to: ${{email.value.trim()}}\\nIssue type: ${{issue}}\\n\\n${{message.value.trim()}}`);
            document.getElementById('support-report-status').textContent = 'Opening your email app. The request is not sent until you review and send the draft.';
            window.location.href = `mailto:osale.leslie01@gmail.com?subject=${{subject}}&body=${{body}}`;
          }});

          const clock = document.getElementById('support-clock');
          const updateClock = () => {{
            clock.textContent = new Intl.DateTimeFormat('en-GB', {{
              timeZone: 'Africa/Nairobi',
              hour: '2-digit',
              minute: '2-digit',
              second: '2-digit',
              hourCycle: 'h23'
            }}).format(new Date()) + ' EAT';
          }};
          updateClock();
          window.setInterval(updateClock, 1000);
        }})();
      </script>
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
                <div id="upload-status" class="muted" role="status" aria-live="polite"></div>
                <progress id="upload-progress" class="stage-meter" max="100" value="0" hidden></progress>
        <div id="error" class="err" role="alert"></div>
      </form>
      <dialog id="password-dialog" aria-labelledby="password-title">
        <form id="password-form">
          <h2 id="password-title">Password-protected PDF</h2>
          <p id="password-message">Enter the document password to continue.</p>
          <label for="document-password">Password</label>
          <input id="document-password" type="password" autocomplete="off" required>
          <div class="btn-row">
            <button type="button" class="btn secondary" id="password-cancel">Cancel</button>
            <button type="submit" class="btn">Continue</button>
          </div>
        </form>
      </dialog>
      <script>
        const drop = document.getElementById('drop');
        const input = document.getElementById('file-input');
        const btn = document.getElementById('submit-btn');
        const err = document.getElementById('error');
        const fname = document.getElementById('filename');
        const uploadStatus = document.getElementById('upload-status');
        const uploadProgress = document.getElementById('upload-progress');
        const passwordDialog = document.getElementById('password-dialog');
        const passwordForm = document.getElementById('password-form');
        const passwordInput = document.getElementById('document-password');
        const passwordMessage = document.getElementById('password-message');
        function askForPassword(message) {
          passwordMessage.textContent = message;
          passwordInput.value = '';
          return new Promise(resolve => {
            const onSubmit = event => {
              event.preventDefault();
              if (!passwordInput.value) { passwordInput.focus(); return; }
              passwordDialog.close('submit');
            };
            const onClose = () => {
              passwordForm.removeEventListener('submit', onSubmit);
              passwordDialog.removeEventListener('close', onClose);
              const password = passwordDialog.returnValue === 'submit' ? passwordInput.value : null;
              passwordInput.value = '';
              resolve(password);
            };
            passwordForm.addEventListener('submit', onSubmit);
            passwordDialog.addEventListener('close', onClose);
            passwordDialog.showModal();
            passwordInput.focus();
          });
        }
        document.getElementById('password-cancel').addEventListener('click', () => passwordDialog.close('cancel'));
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
                    uploadProgress.hidden = false;
                    uploadProgress.value = 0;
                    uploadStatus.textContent = 'Uploading file…';
                    sendUpload(f, null);
        });
        function sendUpload(file, password) {
                    const fd = new FormData(); fd.append('file', file);
                    if (password !== null) fd.append('password', password);
                              const xhr = new XMLHttpRequest();
                              xhr.open('POST', '/api/jobs');
                              xhr.upload.addEventListener('progress', event => {
                        if (!event.lengthComputable) return;
                        const percent = Math.round(event.loaded * 100 / event.total);
                        uploadProgress.value = percent;
                        uploadStatus.textContent = 'Uploading file… ' + percent + '%';
                    });
                    xhr.addEventListener('load', () => {
                        let j = {};
                        try { j = JSON.parse(xhr.responseText); } catch { j = { detail: 'Upload failed.' }; }
                        if (xhr.status < 200 || xhr.status >= 300) {
                            const detail = j.detail || {};
                            if (detail.code === 'password_required' || detail.code === 'invalid_password') {
                                const message = detail.code === 'invalid_password'
                                  ? 'That password did not work. Please try again.'
                                  : 'This PDF is password-protected. Enter its password to continue.';
                                askForPassword(message).then(password => {
                                    if (password === null) {
                                        window.hidePageLoader();
                                        uploadStatus.textContent = 'Upload cancelled.';
                                        btn.disabled = false; btn.textContent = 'Upload & process';
                                        return;
                                    }
                                    sendUpload(file, password);
                                });
                                return;
                            }
                            window.hidePageLoader();
                            err.textContent = typeof j.detail === 'string' ? j.detail : 'Upload failed.';
                            uploadStatus.textContent = 'Upload failed.';
                            btn.disabled = false; btn.textContent = 'Upload & process';
                            return;
                        }
                        uploadProgress.value = 100;
                        uploadStatus.textContent = 'Upload complete. Starting extraction…';
                        window.location.href = j.processing_url;
                    });
                    xhr.addEventListener('error', () => {
                        window.hidePageLoader();
                        err.textContent = 'Network error while uploading the file.';
                        uploadStatus.textContent = 'Upload failed.';
                        btn.disabled = false; btn.textContent = 'Upload & process';
                    });
                    xhr.send(fd);
        }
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
                                <ol class="stage-list" id="stage-list" aria-label="Processing stages">
                                    <li data-stage="uploading">Uploading</li>
                                    <li data-stage="uploaded">Uploaded</li>
                                    <li data-stage="extracting">Extracting</li>
                                    <li data-stage="validating">Validating</li>
                                    <li data-stage="building_report">Building report</li>
                                    <li data-stage="complete">Done</li>
                                </ol>
                                <progress id="stage-progress" class="stage-meter" max="100" value="0"></progress>
            </section>
      <script>
        const id = '{job_id}';
        const status = document.getElementById('status');
                const stageProgress = document.getElementById('stage-progress');
                const stageItems = [...document.querySelectorAll('#stage-list [data-stage]')];
                const stageOrder = ['uploading', 'uploaded', 'extracting', 'validating', 'building_report', 'complete'];
                let redirecting = false;
                function renderStage(job) {{
                    const stage = job.status === 'failed'
                        ? (job.failed_stage || 'failed')
                        : (job.stage || (job.status === 'processing' ? 'extracting' : job.status));
                    const currentIndex = stageOrder.indexOf(stage);
                    for (const item of stageItems) {{
                        const itemIndex = stageOrder.indexOf(item.dataset.stage);
                        item.classList.toggle('is-done', currentIndex > itemIndex || stage === 'complete');
                        item.classList.toggle('is-current', currentIndex === itemIndex && stage !== 'complete');
                        item.classList.toggle('is-failed', job.status === 'failed' && item.dataset.stage === job.failed_stage);
                    }}
                    stageProgress.value = job.progress || 0;
                    status.textContent = job.status === 'failed'
                        ? 'Failed during ' + (job.failed_stage || 'processing') + ': ' + (job.error || 'Unknown error.')
                        : (job.message || 'Processing…');
                }}
        async function poll() {{
                    let res;
                    try {{ res = await fetch('/api/jobs/' + id); }}
                    catch {{ status.textContent = 'Unable to reach the server while checking progress.'; window.hidePageLoader(); setTimeout(poll, 3000); return; }}
          if (res.status === 404) {{ status.textContent = 'This job has expired. Please upload again.'; window.hidePageLoader(); return; }}
          const j = await res.json();
                    renderStage(j);
                    if (j.status === 'complete' && j.results_url) {{
                        if (!redirecting) {{
                            redirecting = true;
                            window.showPageLoader();
                            setTimeout(() => window.location.href = j.results_url, 800);
                        }}
                        return;
                    }}
                    if (j.status === 'failed') {{ window.hidePageLoader(); return; }}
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
              <td class="num">{closing_balance}</td>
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
                closing_balance=_money(m.get("closing_balance")),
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
              <th class="num">Closing Balance</th>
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
                            <td><input name="value_date_{idx}" value="{html.escape(t.get('value_date') or '')}" /></td>
              <td><input name="description_{idx}" value="{html.escape(t.get('description',''))}" /></td>
                            <td><input name="reference_{idx}" value="{html.escape(t.get('reference',''))}" /></td>
                            <td><input name="currency_{idx}" value="{html.escape(t.get('currency',''))}" /></td>
                            <td><input name="transaction_type_{idx}" value="{html.escape(t.get('transaction_type',''))}" /></td>
                            <td><input name="branch_{idx}" value="{html.escape(t.get('branch',''))}" /></td>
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
                <a class="btn secondary" href="/visualizations/{job_id}">View visualizations</a>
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
                                <th>Value Date</th>
                <th>Description</th>
                                <th>Reference</th>
                                <th>Currency</th>
                                <th>Type / Channel</th>
                                <th>Branch</th>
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
                    const count = form.querySelectorAll('tbody tr').length;
          for (let i = 0; i < count; i++) {{
            rows.push({{
              txn_date: form.querySelector('[name="txn_date_' + i + '"]').value,
                            value_date: form.querySelector('[name="value_date_' + i + '"]').value || null,
              description: form.querySelector('[name="description_' + i + '"]').value,
                            reference: form.querySelector('[name="reference_' + i + '"]').value,
                            currency: form.querySelector('[name="currency_' + i + '"]').value,
                            transaction_type: form.querySelector('[name="transaction_type_' + i + '"]').value,
                            branch: form.querySelector('[name="branch_' + i + '"]').value,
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
    filename = _report_download_filename(job.get('original_filename', 'statement'))
    return FileResponse(path, filename=filename, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", headers={"Cache-Control": "no-store"})


def _report_download_filename(original_filename):
    source_name = os.path.basename(str(original_filename or '').replace('\\', '/'))
    source_stem = os.path.splitext(source_name)[0]
    safe_stem = re.sub(r'[\x00-\x1f<>:"/\\|?*]+', '_', source_stem).strip(' ._')
    return f'{safe_stem or "statement"}report.xlsx'


@app.post("/api/jobs")
async def create_job(
    file: UploadFile,
    background_tasks: BackgroundTasks,
    password: str | None = Form(default=None),
):
    _cleanup_expired_workdirs()
    if not file.filename:
        raise HTTPException(400, "Missing file.")
    file_ext = os.path.splitext(file.filename)[1].lower()
    if file_ext not in {'.pdf', '.xlsx', '.xls', '.csv'}:
        raise HTTPException(400, 'Please upload a PDF, Excel, or CSV file.')
    contents = await file.read()
    if len(contents) > MAX_UPLOAD_BYTES:
        raise HTTPException(413, 'File too large (max 20 MB).')
    if file_ext == '.pdf':
        try:
            contents = decrypt_pdf(contents, password)
            with pdfplumber.open(io.BytesIO(contents)):
                pass
        except PasswordRequired as exc:
            raise HTTPException(401, detail={
                'code': 'password_required',
                'message': str(exc),
            }) from exc
        except InvalidPassword as exc:
            raise HTTPException(401, detail={
                'code': 'invalid_password',
                'message': str(exc),
            }) from exc
        except Exception as exc:
            logger.exception(
                "Unable to validate uploaded PDF: filename=%s",
                os.path.basename(file.filename),
            )
            raise HTTPException(400, 'Could not read this PDF. Please check that it is a valid PDF file.') from exc
    job_id = uuid.uuid4().hex
    workdir = tempfile.mkdtemp(prefix=f'ledgerly_{job_id}_')
    _workdirs[job_id] = workdir
    _jobs[job_id] = {
        'status': 'processing', 'stage': 'uploaded', 'progress': 0,
        'message': 'Upload complete. Waiting to extract the statement.',
        'transactions': [], 'issues': [], 'months': [],
        'original_filename': os.path.basename(file.filename.replace('\\', '/')),
    }
    src_path = os.path.join(workdir, f'input{file_ext}')
    with open(src_path, 'wb') as fh:
        fh.write(contents)
    background_tasks.add_task(_process, job_id, src_path, workdir)
    return {'job_id': job_id, 'processing_url': f'/processing/{job_id}'}


@app.get("/api/jobs/{job_id}")
def job_status(job_id: str):
    _cleanup_expired_workdirs()
    job = _jobs.get(job_id)
    if not job:
        raise HTTPException(404, 'Job expired')
    return {
        'status': job['status'],
        'stage': job.get('stage', job['status']),
        'progress': job.get('progress', 0),
        'message': job.get('message', ''),
        'failed_stage': job.get('failed_stage'),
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
            'value_date': _normalize_txn_date(item.get('value_date', '')) if item.get('value_date') else None,
            'description': str(item.get('description', '')).strip(),
            'reference': str(item.get('reference', '')).strip(),
            'currency': str(item.get('currency', '')).strip(),
            'transaction_type': str(item.get('transaction_type', '')).strip(),
            'branch': str(item.get('branch', '')).strip(),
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
        _build_workbook(cleaned, months, issues, os.path.join(workdir, 'report.xlsx'), job.get('original_filename', 'statement'))
    _jobs[job_id] = {
        **job,
        'status': 'complete',
        'transactions': cleaned,
        'issues': issues,
        'months': months,
    }
    return {'status': 'ok', 'saved': len(cleaned), 'results_url': f'/results/{job_id}'}


def _normalize_txn_date(value):
    if not value:
        return ''
    value = str(value).strip()
    if re.match(r'^\d{4}-\d{2}-\d{2}$', value):
        return value
    numeric_date = re.fullmatch(r'(\d{1,2})[/-](\d{1,2})[/-](\d{2}|\d{4})', value)
    if numeric_date:
        day, month, year = numeric_date.groups()
        year = f'20{year}' if len(year) == 2 else year
        try:
            return datetime(int(year), int(month), int(day)).strftime('%Y-%m-%d')
        except ValueError:
            return value
    if re.match(r'^\d{1,2}/[A-Za-z]{3}/\d{4}$', value):
        return datetime.strptime(value.title(), '%d/%b/%Y').strftime('%Y-%m-%d')
    if re.match(r'^\d{1,2}-[A-Za-z]{3}-\d{4}$', value):
        return datetime.strptime(value.title(), '%d-%b-%Y').strftime('%Y-%m-%d')
    if re.match(r'^\d{1,2}-[A-Za-z]{3}-\d{2}$', value):
        return datetime.strptime(value.title(), '%d-%b-%y').strftime('%Y-%m-%d')
    if re.match(r'^\d{1,2}\s+[A-Za-z]{3,9}\s+\d{4}$', value):
        for date_format in ('%d %b %Y', '%d %B %Y'):
            try:
                return datetime.strptime(value.title(), date_format).strftime('%Y-%m-%d')
            except ValueError:
                continue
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
        if re.match(r'^\d{1,2}[/-](?:\d{1,2}|[A-Za-z]{3})[/-]\d{2,4}$', value):
            date_idx = idx
            date_text = value
            break
    if date_idx is None:
        return None
    description_bits = []
    credit = debit = balance = None
    num_positions = []
    for idx, value in enumerate(row):
        if re.match(r'^\d{1,2}[/-](?:\d{1,2}|[A-Za-z]{3})[/-]\d{2,4}$', value):
            continue
        if idx == date_idx:
            continue
        amt = _clean_numeric_token(value)
        if amt is not None:
            num_positions.append((idx, amt))
            continue
        norm = value.lower().replace('.', '').replace('-', '').replace('_', '')
        if norm not in {'in', 'out', 'credit', 'debit', 'cr', 'dr', 'balance', 'bal', 'closing', 'closingbalance', 'runningbalance', 'amount', 'amt'}:
            description_bits.append(value)
    for idx, amt in num_positions:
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
        nums = [amt for _, amt in num_positions]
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


def _extract_wrapped_pdf_page(words, headers, page_number):
    transaction_date_x = headers.get('transaction_date')
    value_date_x = headers.get('value_date')
    if transaction_date_x is None or value_date_x is None:
        return []
    date_split = (transaction_date_x + value_date_x) / 2
    date_fragment = re.compile(r'^\d{1,2}-[A-Za-z]{3}-$')
    date_full = re.compile(r'^\d{1,2}-[A-Za-z]{3}-\d{2,4}$')
    numeric_date = re.compile(r'^\d{1,2}[/-]\d{1,2}[/-]\d{2,4}$')
    starts = [
        word for word in words
        if word['x0'] < date_split and (
            date_fragment.fullmatch(word['text'])
            or date_full.fullmatch(word['text'])
            or numeric_date.fullmatch(word['text'])
        )
    ]
    if not starts:
        return []
    starts.sort(key=lambda word: word['top'])
    amount_columns = {
        name: headers[name]
        for name in ('credit', 'debit', 'balance')
        if name in headers
    }
    if len(amount_columns) != 3:
        return []
    ordered_words = sorted(words, key=lambda word: (word['top'], word['x0']))
    results = []
    top_positions = [word['top'] for word in ordered_words]

    def date_at(x, top, bottom):
        start_index = bisect_left(top_positions, max(0, top - 2))
        end_index = bisect_left(top_positions, bottom - 2)
        candidates = [
            word for word in ordered_words[start_index:end_index]
            if abs((word['x0'] + word['x1']) / 2 - x) < 18
        ]
        fragments = [word for word in candidates if date_fragment.fullmatch(word['text'])]
        if fragments:
            fragment = min(fragments, key=lambda word: word['top'])
            year_words = [
                word for word in candidates
                if re.fullmatch(r'20\d{2}', word['text'])
                and fragment['top'] < word['top'] <= fragment['top'] + 24
            ]
            if year_words:
                return _normalize_txn_date(fragment['text'] + min(year_words, key=lambda word: word['top'])['text'])
        full_dates = [
            word for word in candidates
            if date_full.fullmatch(word['text']) or numeric_date.fullmatch(word['text'])
        ]
        if full_dates:
            return _normalize_txn_date(min(full_dates, key=lambda word: word['top'])['text'])
        return None

    for index, start in enumerate(starts):
        top = start['top']
        bottom = starts[index + 1]['top'] if index + 1 < len(starts) else float('inf')
        txn_date = date_at(transaction_date_x, top, bottom)
        if not txn_date and (date_full.fullmatch(start['text']) or numeric_date.fullmatch(start['text'])):
            txn_date = _normalize_txn_date(start['text'])
        if not txn_date:
            continue
        value_date = date_at(value_date_x, top, bottom)
        group_start = bisect_left(top_positions, max(0, top - 2))
        group_end = bisect_left(top_positions, bottom - 2)
        group = ordered_words[group_start:group_end]
        footer_word_ids = _pdf_footer_word_ids(group)
        group = [word for word in group if id(word) not in footer_word_ids]
        values = {name: [] for name in amount_columns}
        description_parts = []
        reference_parts = []
        for word in group:
            center = (word['x0'] + word['x1']) / 2
            if (
                transaction_date_x is not None and abs(center - transaction_date_x) < 22
                or value_date_x is not None and abs(center - value_date_x) < 18
            ):
                continue
            if 'reference' in headers and abs(center - headers['reference']) < 35:
                reference_parts.append(word['text'])
                continue
            amount = _clean_numeric_token(word['text'])
            numeric_fragment = re.fullmatch(r'[-+]?[\d,]+\.\d*', word['text'])
            if (amount is not None or numeric_fragment) and center >= min(amount_columns.values()) - 25:
                field = min(amount_columns, key=lambda name: abs(center - amount_columns[name]))
                if abs(center - amount_columns[field]) <= 45:
                    values[field].append((word['top'], word['x0'], word['text']))
            elif center < min(amount_columns.values()) - 25:
                description_parts.append(word['text'])

        parsed_values = {name: None for name in amount_columns}
        for name, tokens in values.items():
            if not tokens:
                continue
            tokens.sort()
            raw = tokens[0][2]
            if (
                len(tokens) > 1
                and re.fullmatch(r'[\d,]+\.\d?', raw)
                and re.fullmatch(r'\d{1,2}', tokens[1][2])
                and tokens[1][0] - tokens[0][0] <= 24
            ):
                raw += tokens[1][2]
            parsed_values[name] = _clean_numeric_token(raw)
            if name == 'debit' and parsed_values[name] is not None:
                parsed_values[name] = abs(parsed_values[name])
            if name in {'credit', 'debit'} and parsed_values[name] == 0:
                parsed_values[name] = None

        results.append({
            'txn_date': txn_date,
            'value_date': value_date,
            'description': ' '.join(description_parts).strip(),
            'reference': ' '.join(reference_parts).strip(),
            'currency': '',
            'transaction_type': '',
            'branch': '',
            'credit': parsed_values['credit'],
            'debit': parsed_values['debit'],
            'balance': parsed_values['balance'],
            'source_row': f'p{page_number}',
        })
    return results


def _pdf_row_date(words, column_x):
    month_names = {
        'JAN', 'FEB', 'MAR', 'APR', 'MAY', 'JUN',
        'JUL', 'AUG', 'SEP', 'OCT', 'NOV', 'DEC',
    }
    near_words = [
        word for word in words
        if abs((word['x0'] + word['x1']) / 2 - column_x) <= 180
    ]
    full_dates = [
        word for word in near_words
        if re.fullmatch(
            r'(?:\d{1,2}[/-]\d{1,2}[/-]\d{2,4}'
            r'|\d{1,2}[-/][A-Za-z]{3}[-/]\d{2,4}'
            r'|\d{4}-\d{2}-\d{2})',
            word['text'],
        )
    ]
    if full_dates:
        word = min(full_dates, key=lambda item: abs((item['x0'] + item['x1']) / 2 - column_x))
        return _normalize_txn_date(word['text'])

    ordered = sorted(near_words, key=lambda word: word['x0'])
    date_parts = []
    for day_index, day in enumerate(ordered):
        if not re.fullmatch(r'\d{1,2}', day['text']) or not 1 <= int(day['text']) <= 31:
            continue
        for month_index in range(day_index + 1, len(ordered)):
            month = ordered[month_index]
            if month['text'].upper() not in month_names:
                continue
            for year in ordered[month_index + 1:]:
                if not re.fullmatch(r'20\d{2}', year['text']):
                    continue
                span = year['x1'] - day['x0']
                if span > 300:
                    continue
                date_text = f"{day['text']} {month['text']} {year['text']}"
                date_parts.append((
                    abs(sum((word['x0'] + word['x1']) / 2 for word in (day, month, year)) / 3 - column_x),
                    date_text,
                ))
    if date_parts:
        _, date_text = min(date_parts)
        return _normalize_txn_date(date_text)

    fragments = [
        word['text'] for word in near_words
        if re.fullmatch(r'\d{1,2}-[A-Za-z]{3}-', word['text'])
    ]
    return fragments[0] if fragments else None


def _has_split_pdf_date(words, column_x):
    month_names = {
        'JAN', 'FEB', 'MAR', 'APR', 'MAY', 'JUN',
        'JUL', 'AUG', 'SEP', 'OCT', 'NOV', 'DEC',
    }
    for row in _pdf_word_rows(words):
        near_words = [
            word for word in row
            if abs((word['x0'] + word['x1']) / 2 - column_x) <= 180
        ]
        has_day = any(
            re.fullmatch(r'\d{1,2}', word['text']) and 1 <= int(word['text']) <= 31
            for word in near_words
        )
        has_month = any(word['text'].upper() in month_names for word in near_words)
        has_year = any(re.fullmatch(r'20\d{2}', word['text']) for word in near_words)
        if has_day and has_month and has_year:
            return True
    return False


def _extract_split_date_pdf_page(words, headers, page_number, header_top=None):
    transaction_date_x = headers.get('transaction_date')
    value_date_x = headers.get('value_date')
    if transaction_date_x is None or value_date_x is None:
        return []
    amount_columns = {
        name: headers[name]
        for name in ('credit', 'debit', 'balance')
        if name in headers
    }
    if len(amount_columns) != 3:
        return []

    ordered_words = sorted(words, key=lambda word: (word['top'], word['x0']))
    rows = _pdf_word_rows(ordered_words)
    starts = []
    for row in rows:
        if page_number == 1 and header_top is not None and row[0]['top'] <= header_top:
            continue
        date = _pdf_row_date(row, transaction_date_x)
        if date:
            starts.append((row[0], date))
    if not starts:
        return []

    top_positions = [word['top'] for word in ordered_words]

    def date_at(column_x, top, bottom):
        start_index = bisect_left(top_positions, max(0, top - 2))
        end_index = bisect_left(top_positions, bottom - 2)
        parsed_dates = [
            (_pdf_row_date(row, column_x), row[0]['top'])
            for row in _pdf_word_rows(ordered_words[start_index:end_index])
            if row and _pdf_row_date(row, column_x)
        ]
        return min(parsed_dates, key=lambda item: abs(item[1] - top))[0] if parsed_dates else None

    month_names = {
        'JAN', 'FEB', 'MAR', 'APR', 'MAY', 'JUN',
        'JUL', 'AUG', 'SEP', 'OCT', 'NOV', 'DEC',
    }
    column_positions = sorted(amount_columns.values())
    results = []
    for index, (start, txn_date) in enumerate(starts):
        top = start['top']
        bottom = starts[index + 1][0]['top'] if index + 1 < len(starts) else float('inf')
        value_date = date_at(value_date_x, top, bottom) or txn_date
        group_start = bisect_left(top_positions, max(0, top - 2))
        group_end = bisect_left(top_positions, bottom - 2)
        group = ordered_words[group_start:group_end]
        footer_word_ids = _pdf_footer_word_ids(group)
        values = {name: [] for name in amount_columns}
        description_parts = []
        for word in group:
            if id(word) in footer_word_ids:
                continue
            center = (word['x0'] + word['x1']) / 2
            if (
                re.fullmatch(r'\d{1,2}|20\d{2}', word['text'])
                or word['text'].upper() in month_names
            ) and (
                abs(center - transaction_date_x) <= 180
                or abs(center - value_date_x) <= 180
            ):
                continue
            amount = _clean_numeric_token(word['text'])
            if amount is not None and center >= min(column_positions) - 25:
                field = min(amount_columns, key=lambda name: abs(center - amount_columns[name]))
                field_index = column_positions.index(amount_columns[field])
                neighbors = []
                if field_index:
                    neighbors.append(column_positions[field_index] - column_positions[field_index - 1])
                if field_index + 1 < len(column_positions):
                    neighbors.append(column_positions[field_index + 1] - column_positions[field_index])
                tolerance = max(45, min(350, min(neighbors) * 0.6)) if neighbors else 45
                if abs(center - amount_columns[field]) <= tolerance:
                    if amount < 0 and field == 'credit':
                        field = 'debit'
                    values[field].append((word['top'], word['text']))
            elif center < min(column_positions) - 25:
                description_parts.append(word['text'])

        parsed_values = {name: None for name in amount_columns}
        for name, tokens in values.items():
            if tokens:
                parsed_values[name] = _clean_numeric_token(sorted(tokens)[0][1])
                if name in {'credit', 'debit'} and parsed_values[name] is not None:
                    parsed_values[name] = abs(parsed_values[name])
                if name in {'credit', 'debit'} and parsed_values[name] == 0:
                    parsed_values[name] = None

        results.append({
            'txn_date': txn_date,
            'value_date': value_date,
            'description': ' '.join(description_parts).strip(),
            'reference': '',
            'currency': '',
            'transaction_type': '',
            'branch': '',
            'credit': parsed_values['credit'],
            'debit': parsed_values['debit'],
            'balance': parsed_values['balance'],
            'source_row': f'p{page_number}',
        })
    return results


def _correct_directions_from_balances(txns):
    dated = [txn for txn in txns if len(str(txn.get('txn_date', '')).strip()) >= 10]
    descending = len(dated) > 1 and dated[0]['txn_date'] > dated[-1]['txn_date']
    for index, txn in enumerate(txns):
        if txn.get('balance') is None:
            continue
        neighbor_index = index + 1 if descending else index - 1
        if neighbor_index < 0 or neighbor_index >= len(txns):
            continue
        neighbor = txns[neighbor_index]
        if neighbor.get('balance') is None:
            continue
        delta = txn['balance'] - neighbor['balance'] if descending else txn['balance'] - neighbor['balance']
        credit = txn.get('credit')
        debit = txn.get('debit')
        amount = credit if credit is not None else debit
        if amount is None or credit is not None and debit is not None or abs(delta) != abs(amount):
            continue
        txn['credit'] = abs(amount) if delta > 0 else None
        txn['debit'] = abs(amount) if delta < 0 else None


def _create_ocr_engine():
    try:
        import pypdfium2 as pdfium
        from rapidocr import RapidOCR
        from rapidocr.utils.typings import EngineType, LangDet, LangRec, ModelType
    except ImportError as exc:
        raise RuntimeError(
            'OCR dependencies are unavailable. Install the packages in requirements.txt.'
        ) from exc

    engine = RapidOCR(params={
        'Global.use_cls': False,
        'Global.return_word_box': True,
        'Det.lang_type': LangDet.EN,
        'Det.model_type': ModelType.TINY,
        'Det.engine_type': EngineType.ONNXRUNTIME,
        'Rec.lang_type': LangRec.EN,
        'Rec.model_type': ModelType.TINY,
        'Rec.engine_type': EngineType.ONNXRUNTIME,
        'EngineConfig.onnxruntime.intra_op_num_threads': min(4, os.cpu_count() or 1),
        'EngineConfig.onnxruntime.inter_op_num_threads': 1,
    })
    return pdfium, engine


def _ocr_pdf_page(page, engine) -> list:
    width, height = page.get_size()
    if width <= 0 or height <= 0:
        raise ValueError('Cannot OCR a PDF page with invalid dimensions.')
    scale = min(
        OCR_RENDER_DPI / 72,
        OCR_MAX_PAGE_DIMENSION / max(width, height),
    )
    bitmap = page.render(scale=scale)
    try:
        result = engine(
            bitmap.to_numpy(),
            use_cls=False,
            return_word_box=True,
        )
        if result is None:
            return []
        words = []
        word_results = result.word_results or ()
        boxes = result.boxes or ()
        for line_index, text in enumerate(result.txts or ()):
            line_words = word_results[line_index] if line_index < len(word_results) else ()
            if line_words:
                for word_text, _, polygon in line_words:
                    text_value = str(word_text).strip()
                    if not text_value:
                        continue
                    x_positions = [point[0] for point in polygon]
                    y_positions = [point[1] for point in polygon]
                    words.append({
                        'text': text_value,
                        'x0': min(x_positions) / scale,
                        'x1': max(x_positions) / scale,
                        'top': min(y_positions) / scale,
                        'bottom': max(y_positions) / scale,
                    })
                continue

            text_value = str(text).strip()
            if not text_value:
                continue
            if line_index >= len(boxes):
                continue
            polygon = boxes[line_index]
            x_positions = [point[0] for point in polygon]
            y_positions = [point[1] for point in polygon]
            words.append({
                'text': text_value,
                'x0': min(x_positions) / scale,
                'x1': max(x_positions) / scale,
                'top': min(y_positions) / scale,
                'bottom': max(y_positions) / scale,
            })
        return words
    finally:
        bitmap.close()


def _extract_pdfium_page_words(page) -> list:
    page_height = page.get_size()[1]
    text_page = page.get_textpage()
    try:
        text = text_page.get_text_range()
        character_count = text_page.count_chars()
        characters = (
            text
            if len(text) == character_count
            else ''.join(
                text_page.get_text_range(index=index, count=1)
                for index in range(character_count)
            )
        )
        words = []
        current_text = []
        current_bounds = None

        def finish_word():
            nonlocal current_text, current_bounds
            if current_text and current_bounds:
                left, top, right, bottom = current_bounds
                words.append({
                    'text': ''.join(current_text),
                    'x0': left,
                    'x1': right,
                    'top': top,
                    'bottom': bottom,
                })
            current_text = []
            current_bounds = None

        for index, character in enumerate(characters):
            if character.isspace():
                finish_word()
                continue
            char_box = text_page.get_charbox(index)
            if not char_box:
                finish_word()
                continue
            left, bottom, right, top = char_box
            char_bounds = (left, page_height - top, right, page_height - bottom)
            if current_bounds:
                gap = char_bounds[0] - current_bounds[2]
                overlap = min(current_bounds[3], char_bounds[3]) - max(current_bounds[1], char_bounds[1])
                min_height = min(
                    current_bounds[3] - current_bounds[1],
                    char_bounds[3] - char_bounds[1],
                )
                if overlap < min_height * 0.35 or gap > max(2.5, min_height * 0.65):
                    finish_word()
            if current_bounds:
                current_text.append(character)
                current_bounds = (
                    min(current_bounds[0], char_bounds[0]),
                    min(current_bounds[1], char_bounds[1]),
                    max(current_bounds[2], char_bounds[2]),
                    max(current_bounds[3], char_bounds[3]),
                )
            else:
                current_text = [character]
                current_bounds = char_bounds
        finish_word()
        return words
    finally:
        text_page.close()


def _extract_pdfplumber_page_words(pdf, page_number: int) -> list:
    page = pdf.pages[page_number - 1]
    try:
        return page.extract_words(use_text_flow=False, keep_blank_chars=False)
    finally:
        page.close()


def _extract_pdf_rows(pdf_path: str, progress_callback=None) -> list:
    txns = []
    page_words = []
    pdfium_document = pdfium.PdfDocument(pdf_path)
    total_pages = max(1, len(pdfium_document))
    pdfplumber_document = None
    ocr_engine = None
    ocr_page_count = 0
    ocr_pages = set()
    try:
        for page_number in range(1, len(pdfium_document) + 1):
            page = pdfium_document[page_number - 1]
            page_was_ocr = False
            try:
                words = _extract_pdfium_page_words(page)
                if not words:
                    if pdfplumber_document is None:
                        pdfplumber_document = pdfplumber.open(pdf_path)
                    words = _extract_pdfplumber_page_words(pdfplumber_document, page_number)
                if not words:
                    if ocr_engine is None:
                        _, ocr_engine = _create_ocr_engine()
                    words = _ocr_pdf_page(page, ocr_engine)
                    ocr_page_count += 1
                    page_was_ocr = True
                    ocr_pages.add(page_number - 1)
                page_words.append(words)
            finally:
                page.close()
            if progress_callback:
                percent = 5 + int(page_number * 45 / total_pages)
                message = (
                    f'Recognizing text on scanned page {page_number} of {total_pages}…'
                    if page_was_ocr
                    else f'Reading PDF page {page_number} of {total_pages}…'
                )
                progress_callback('extracting', percent, message)
        column_headers, column_header_top = _find_pdf_column_headers(page_words)
        if column_header_top is None or column_header_top >= 180:
            if pdfplumber_document is None:
                pdfplumber_document = pdfplumber.open(pdf_path)
            for page_index in range(len(page_words)):
                if page_index not in ocr_pages:
                    page_words[page_index] = _extract_pdfplumber_page_words(
                        pdfplumber_document,
                        page_index + 1,
                    )
            column_headers, column_header_top = _find_pdf_column_headers(page_words)
    finally:
        pdfium_document.close()
        if pdfplumber_document is not None:
            pdfplumber_document.close()

    if ocr_page_count:
        logger.info("OCR processed %d scanned PDF page(s)", ocr_page_count)

    columnar_statement = all(label in column_headers for label in ('debit', 'credit', 'balance'))

    if columnar_statement:
        wrapped_rows = []
        for pno, words in enumerate(page_words, start=1):
            if _has_split_pdf_date(words, column_headers['transaction_date']):
                page_rows = _extract_split_date_pdf_page(
                    words,
                    column_headers,
                    pno,
                    column_header_top,
                )
            else:
                page_rows = _extract_wrapped_pdf_page(words, column_headers, pno)
            wrapped_rows.extend(
                row for row in page_rows
                if row.get('credit') is not None or row.get('debit') is not None
            )
            if progress_callback:
                percent = 50 + int(pno * 40 / total_pages)
                progress_callback('extracting', percent, f'Extracting transactions from page {pno} of {total_pages}…')
        if wrapped_rows and any(txn.get('credit') is not None or txn.get('debit') is not None for txn in wrapped_rows):
            _correct_directions_from_balances(wrapped_rows)
            return wrapped_rows
        if column_header_top < 180:
            pending_description = []
            for pno, words in enumerate(page_words, start=1):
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
        for pno, words in enumerate(page_words, start=1):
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
                date_pattern = re.compile(r'\d{1,2}[-/][A-Za-z]{3}[-/]\d{2,4}|\d{1,2}[/-]\d{1,2}[/-]\d{2,4}')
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

    for pno, words in enumerate(page_words, start=1):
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
    if not txns:
        has_selectable_text = any(page_words)
        if not has_selectable_text:
            raise ValueError(
                'No readable statement text was found, even after OCR. '
                'Check the scan quality and page orientation, or upload an Excel/CSV export.'
            )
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
        canonical = _CANONICAL_HEADERS.get(_normalize_header(value))
        if canonical:
            header_map.setdefault(canonical, idx)
    extracted = []
    date_idx = header_map.get('transaction_date', header_map.get('value_date'))
    for row in rows[1:]:
        if not row or all(cell is None or str(cell).strip() == '' for cell in row):
            continue
        if date_idx is not None:
            date_val = row[date_idx] if date_idx < len(row) else None
            if date_val is None:
                continue
            value_date_idx = header_map.get('value_date')
            value_date = row[value_date_idx] if value_date_idx is not None and value_date_idx < len(row) else None

            def field_value(name):
                field_idx = header_map.get(name)
                return row[field_idx] if field_idx is not None and field_idx < len(row) else None

            extracted.append({
                'txn_date': _normalize_txn_date(str(date_val)),
                'value_date': _normalize_txn_date(str(value_date)) if value_date is not None else None,
                'description': str(field_value('description') or '').strip(),
                'reference': str(field_value('reference') or '').strip(),
                'currency': str(field_value('currency') or '').strip(),
                'transaction_type': str(field_value('transaction_type') or '').strip(),
                'branch': str(field_value('branch') or '').strip(),
                'credit': _to_decimal(field_value('credit')),
                'debit': _to_decimal(field_value('debit')),
                'balance': _to_decimal(field_value('balance')),
                'source_row': 'excel',
            })
            continue
        parsed = _parse_statement_row(row)
        if parsed and parsed['txn_date']:
            extracted.append({
                'txn_date': parsed['txn_date'],
                'value_date': None,
                'description': parsed['description'],
                'reference': '',
                'currency': '',
                'transaction_type': '',
                'branch': '',
                'credit': parsed['credit'],
                'debit': parsed['debit'],
                'balance': parsed['balance'],
                'source_row': 'excel',
            })
            continue
    return extracted


def _validate(txns: list) -> list:
    issues = []
    prev = None
    dated_txns = [
        (i, txn) for i, txn in enumerate(txns)
        if len(str(txn.get('txn_date', '')).strip()) >= 10
    ]
    dates = [str(txn.get('txn_date', '')) for _, txn in dated_txns]
    ascending_statement = all(left <= right for left, right in zip(dates, dates[1:]))
    descending_statement = (
        len(dates) > 1
        and all(left >= right for left, right in zip(dates, dates[1:]))
    )
    if ascending_statement or descending_statement:
        ordered_txns = sorted(
            enumerate(txns),
            key=lambda pair: (
                str(pair[1].get('txn_date', '')),
                -pair[0] if descending_statement else pair[0],
            ),
        )
    else:
        ordered_txns = list(enumerate(txns))
    for i, t in ordered_txns:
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
    transaction_dates = [
        str(txn.get('txn_date', '')).strip()
        for txn in txns
        if len(str(txn.get('txn_date', '')).strip()) >= 10
    ]
    descending_statement = len(transaction_dates) > 1 and transaction_dates[0] > transaction_dates[-1]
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
        ordered_month_rows = sorted(
            enumerate(rows),
            key=lambda pair: (
                str(pair[1].get('txn_date', '')),
                -pair[0] if descending_statement else pair[0],
            ),
            reverse=True,
        )
        closing_balance = next(
            (row['balance'] for _, row in ordered_month_rows if row.get('balance') is not None),
            None,
        )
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
            'closing_balance': closing_balance,
        })
    return months


_XML_ILLEGAL_CHARACTERS = re.compile(
    r'[\x00-\x08\x0B\x0C\x0E-\x1F\uD800-\uDFFF\uFFFE\uFFFF]'
)


def _append_excel_row(ws, values):
    ws.append([
        _XML_ILLEGAL_CHARACTERS.sub('', value) if isinstance(value, str) else value
        for value in values
    ])


def _build_workbook(txns, months, issues, out_path, source_filename='statement'):
    wb = Workbook()
    navy = '102235'
    teal = '167F83'
    cyan = '27B9B0'
    pale_cyan = 'E5F5F4'
    pale_blue = 'F1F5F9'
    pale_violet = 'F0ECFA'
    white = 'FFFFFF'
    muted = '607286'
    border = Side(style='thin', color='DCE5EC')
    money_format = '#,##0.00;[Red](#,##0.00);0.00'
    def style_sheet(ws, widths, print_title_rows):
        title_row = int(print_title_rows.split(':')[0])
        ws.freeze_panes = f'A{title_row + 1}'
        ws.sheet_view.showGridLines = False
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.orientation = 'landscape'
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.page_margins.left = 0.25
        ws.page_margins.right = 0.25
        ws.page_margins.top = 0.5
        ws.page_margins.bottom = 0.5
        ws.print_title_rows = print_title_rows
        for column, width in widths.items():
            ws.column_dimensions[column].width = width
    def style_table_header(ws, row_number):
        for cell in ws[row_number]:
            cell.fill = PatternFill('solid', fgColor=navy)
            cell.font = Font(name='Aptos', size=10, bold=True, color=white)
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            cell.border = Border(bottom=Side(style='medium', color=cyan))
        ws.row_dimensions[row_number].height = 30

    ws = wb.active
    ws.title = 'Monthly Results'
    ws.merge_cells('A1:J1')
    ws['A1'] = 'LEDGERLY  |  STATEMENT REPORT'
    ws['A1'].font = Font(name='Aptos Display', size=20, bold=True, color=white)
    ws['A1'].fill = PatternFill('solid', fgColor=navy)
    ws['A1'].alignment = Alignment(vertical='center')
    ws.row_dimensions[1].height = 38
    ws.merge_cells('A2:J2')
    safe_source_filename = _XML_ILLEGAL_CHARACTERS.sub(
        '',
        os.path.basename(str(source_filename or "statement")),
    )
    ws['A2'] = f'Source file: {safe_source_filename}   •   Generated {datetime.now():%d %b %Y}'
    ws['A2'].font = Font(name='Aptos', size=10, italic=True, color=muted)
    ws['A2'].alignment = Alignment(vertical='center')
    ws.row_dimensions[2].height = 24
    ws.merge_cells('A4:J4')
    ws['A4'] = 'STATEMENT OVERVIEW'
    ws['A4'].font = Font(name='Aptos', size=11, bold=True, color=white)
    ws['A4'].fill = PatternFill('solid', fgColor=teal)
    ws['A4'].alignment = Alignment(vertical='center')
    ws.row_dimensions[4].height = 23

    total_credits = sum((txn.get('credit') or Decimal('0') for txn in txns), Decimal('0'))
    total_debits = sum((txn.get('debit') or Decimal('0') for txn in txns), Decimal('0'))
    blocking_count = sum(issue.get('severity') == 'blocking' for issue in issues)
    warning_count = sum(issue.get('severity') == 'warning' for issue in issues)
    overview = [
        ('TRANSACTIONS', len(txns), 'count'),
        ('TOTAL CREDITS', total_credits, 'money'),
        ('TOTAL DEBITS', total_debits, 'money'),
        ('NET MOVEMENT', total_credits - total_debits, 'money'),
        ('VALIDATION FLAGS', len(issues), 'count'),
    ]
    for index, (label, value, value_type) in enumerate(overview):
        start_col = index * 2 + 1
        end_col = start_col + 1
        ws.merge_cells(start_row=5, start_column=start_col, end_row=5, end_column=end_col)
        ws.merge_cells(start_row=6, start_column=start_col, end_row=6, end_column=end_col)
        label_cell = ws.cell(5, start_col, label)
        label_cell.font = Font(name='Aptos', size=9, bold=True, color=muted)
        label_cell.fill = PatternFill('solid', fgColor=pale_blue)
        label_cell.alignment = Alignment(horizontal='center', vertical='center')
        value_cell = ws.cell(6, start_col, value)
        value_cell.font = Font(name='Aptos Display', size=15, bold=True, color=teal if index < 4 else '7659A6')
        value_cell.fill = PatternFill('solid', fgColor=pale_cyan if index < 4 else pale_violet)
        value_cell.alignment = Alignment(horizontal='center', vertical='center')
        if value_type == 'money':
            value_cell.number_format = money_format
    ws.row_dimensions[5].height = 21
    ws.row_dimensions[6].height = 32
    ws.merge_cells('A7:J7')
    ws['A7'] = f'Validation: {warning_count} warning(s)  •  {blocking_count} blocking issue(s)'
    ws['A7'].font = Font(name='Aptos', size=10, color=muted)
    ws['A7'].alignment = Alignment(vertical='center')
    ws.row_dimensions[7].height = 22
    ws.merge_cells('A9:J9')
    ws['A9'] = 'MONTHLY SUMMARY'
    ws['A9'].font = Font(name='Aptos', size=11, bold=True, color=white)
    ws['A9'].fill = PatternFill('solid', fgColor=teal)
    ws['A9'].alignment = Alignment(vertical='center')
    ws.row_dimensions[9].height = 23
    monthly_header_row = 10
    for column, heading in enumerate(
        ['Month', 'Total Credits', 'Total Debits', 'Highest Credit', 'Lowest Credit', 'Highest Debit', 'Lowest Debit', 'Avg. Credit Range', 'Avg. Debit Range', 'Closing Balance'],
        start=1,
    ):
        ws.cell(monthly_header_row, column, heading)
    style_table_header(ws, monthly_header_row)
    for m in months:
        _append_excel_row(ws, [
            m['month'],
            m['total_credits'],
            m['total_debits'],
            m['highest_credit'],
            m['lowest_credit'],
            m['highest_debit'],
            m['lowest_debit'],
            m['average_highest_and_lowest_credit'],
            m['average_highest_and_lowest_debit'],
            m['closing_balance'],
        ])
    monthly_last_row = ws.max_row
    if months:
        ws.auto_filter.ref = f'A{monthly_header_row}:J{monthly_last_row}'
        for row in range(monthly_header_row + 1, monthly_last_row + 1):
            for cell in ws[row]:
                cell.border = Border(bottom=border)
                if cell.column > 1:
                    cell.number_format = money_format
                if row % 2:
                    cell.fill = PatternFill('solid', fgColor=pale_blue)
        total_row = monthly_last_row + 1
        ws.cell(total_row, 1, 'ALL MONTHS')
        ws.cell(total_row, 2, total_credits)
        ws.cell(total_row, 3, total_debits)
        if months[-1].get('closing_balance') is not None:
            ws.cell(total_row, 10, months[-1]['closing_balance'])
        for cell in ws[total_row]:
            cell.fill = PatternFill('solid', fgColor=pale_cyan)
            cell.font = Font(name='Aptos', bold=True, color=navy)
            cell.border = Border(top=Side(style='medium', color=teal))
            if cell.column > 1:
                cell.number_format = money_format
        ws.print_area = f'A1:J{total_row}'
    else:
        ws.print_area = f'A1:J{monthly_last_row}'
    style_sheet(ws, {'A': 15, 'B': 17, 'C': 17, 'D': 17, 'E': 17, 'F': 17, 'G': 17, 'H': 19, 'I': 19, 'J': 18}, f'{monthly_header_row}:{monthly_header_row}')

    ws = wb.create_sheet('Extracted Transactions')
    transaction_headers = ['Date', 'Description', 'Credit', 'Debit', 'Balance', 'Source', 'Value Date', 'Reference', 'Currency', 'Transaction Type', 'Branch']
    ws.append(transaction_headers)
    style_table_header(ws, 1)
    for t in txns:
        _append_excel_row(ws, [
            t['txn_date'], t['description'],
            t['credit'] if t['credit'] is not None else Decimal('0.00'),
            t['debit'] if t['debit'] is not None else Decimal('0.00'),
            t['balance'],
            t.get('source_row', ''),
            t.get('value_date'), t.get('reference', ''), t.get('currency', ''),
            t.get('transaction_type', ''), t.get('branch', ''),
        ])
    if txns:
        ws.auto_filter.ref = f'A1:K{ws.max_row}'
        for row in range(2, ws.max_row + 1):
            for cell in ws[row]:
                cell.border = Border(bottom=border)
                if row % 2 == 0:
                    cell.fill = PatternFill('solid', fgColor=pale_blue)
            for column in (3, 4, 5):
                ws.cell(row, column).number_format = money_format
            ws.cell(row, 2).alignment = Alignment(vertical='top', wrap_text=True)
    style_sheet(ws, {'A': 14, 'B': 42, 'C': 16, 'D': 16, 'E': 16, 'F': 13, 'G': 14, 'H': 20, 'I': 12, 'J': 20, 'K': 18}, '1:1')
    ws.print_area = f'A1:K{max(1, ws.max_row)}'

    ws = wb.create_sheet('Validation')
    _append_excel_row(ws, ['Severity', 'Rule', 'Message', 'Source Row'])
    style_table_header(ws, 1)
    for issue in issues:
        _append_excel_row(ws, [
            issue['severity'],
            issue['rule_id'],
            issue['message'],
            issue.get('source_row', ''),
        ])
    if not issues:
        _append_excel_row(ws, ['INFO', 'NO_ISSUES', 'No issues detected.', ''])
    ws.auto_filter.ref = f'A1:D{ws.max_row}'
    for row in range(2, ws.max_row + 1):
        severity = str(ws.cell(row, 1).value).lower()
        row_fill = 'FDECEC' if severity == 'blocking' else 'FFF4DF' if severity == 'warning' else pale_cyan
        for cell in ws[row]:
            cell.fill = PatternFill('solid', fgColor=row_fill)
            cell.alignment = Alignment(vertical='top', wrap_text=True)
    style_sheet(ws, {'A': 16, 'B': 30, 'C': 90, 'D': 18}, '1:1')
    ws.print_area = f'A1:D{ws.max_row}'

    wb.save(out_path)


def _process(job_id: str, file_path: str, workdir: str):
    current_stage = 'extracting'
    processing_started = time.perf_counter()
    original_filename = _jobs.get(job_id, {}).get('original_filename', 'statement')
    try:
        _set_job_progress(job_id, current_stage, 2, 'Starting statement extraction…')
        if file_path.lower().endswith('.pdf'):
            txns = _extract_pdf_rows(
                file_path,
                lambda stage, progress, message: _set_job_progress(job_id, stage, progress, message),
            )
        else:
            _set_job_progress(job_id, current_stage, 20, 'Reading spreadsheet rows…')
            txns = _extract_excel_rows(file_path)
        logger.info(
            "Extracted %d transactions from %s in %.2f seconds",
            len(txns),
            original_filename,
            time.perf_counter() - processing_started,
        )
        if not txns:
            raise ValueError('No transactions could be extracted from this file. Check that it contains readable statement rows.')
        current_stage = 'validating'
        _set_job_progress(job_id, current_stage, 92, f'Validating {len(txns)} extracted transactions…')
        issues = _validate(txns)
        if issues:
            issue_counts = defaultdict(int)
            for issue in issues:
                issue_counts[issue['rule_id']] += 1
            logger.warning(
                "Statement validation found %d issue(s) for %s: counts=%s sample=%s",
                len(issues),
                original_filename,
                dict(issue_counts),
                [(issue['rule_id'], issue.get('source_row')) for issue in issues[:10]],
            )
        months = _aggregate_monthly_summary(txns)
        current_stage = 'building_report'
        _set_job_progress(job_id, current_stage, 97, 'Building the Excel report…')
        _build_workbook(txns, months, issues, os.path.join(workdir, 'report.xlsx'), original_filename)
        _jobs[job_id] = {
            'status': 'complete', 'stage': 'complete', 'progress': 100,
            'message': 'Processing complete.',
            'transactions': txns, 'issues': issues, 'months': months,
            'original_filename': original_filename,
        }
    except Exception as exc:
        logger.exception(
            "Statement processing failed: job_id=%s file=%s stage=%s",
            job_id,
            original_filename,
            current_stage,
        )
        error_message = f'{type(exc).__name__}: {exc}'
        progress = _jobs.get(job_id, {})
        _jobs[job_id] = {
            'status': 'failed',
            'stage': 'failed',
            'failed_stage': current_stage,
            'progress': progress.get('progress', 0),
            'message': f'Failed during {current_stage}.',
            'transactions': [],
            'issues': [{'rule_id': 'PROCESSING_ERROR', 'severity': 'blocking', 'message': error_message, 'source_row': 'system'}],
            'months': [],
            'error': error_message,
            'original_filename': original_filename,
        }
    finally:
        try:
            os.remove(file_path)
        except FileNotFoundError:
            pass


if __name__ == '__main__':
    import uvicorn
    uvicorn.run(app, host='127.0.0.1', port=8000)
