"""
outlook_dashboard.py — mobile-friendly Outlook dashboard with Bootstrap + Font Awesome

Uses tokens/tk.txt lines: email:refresh_token:client_id
Token exchange via /consumers/oauth2/v2.0/token with Graph Mail.Read scope.

Run:
    py outlook_dashboard.py
    → open http://localhost:5000
"""

import json
import time
from pathlib import Path

import requests
from flask import Flask, request, jsonify, render_template_string

# ====================== CONFIG ======================
TOKENS_FILE = Path("tokens/tk.txt")
HOST = "0.0.0.0"
PORT = 5000
# ====================================================

TOKEN_URL = "https://login.microsoftonline.com/consumers/oauth2/v2.0/token"
GRAPH = "https://graph.microsoft.com/v1.0"
SCOPE = "https://graph.microsoft.com/Mail.Read offline_access"

app = Flask(__name__)

# cache: email -> {access_token, expires_at}
_token_cache = {}


def log(msg):
    print(f"[{time.strftime('%H:%M:%S')}] {msg}", flush=True)


# ---------- token file ----------
def load_accounts():
    accounts = {}
    if not TOKENS_FILE.exists():
        return accounts
    for line in TOKENS_FILE.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line or line.startswith("#"):
            continue
        parts = line.split(":")
        if len(parts) < 3:
            continue
        email, rt, cid = parts[0].strip(), parts[1].strip(), parts[2].strip()
        if not email or not rt:
            continue
        accounts[email] = {"refresh_token": rt, "client_id": cid}
    return accounts


def append_account_line(email, refresh_token, client_id):
    TOKENS_FILE.parent.mkdir(exist_ok=True)
    line = f"{email}:{refresh_token}:{client_id}"
    existing = []
    if TOKENS_FILE.exists():
        existing = TOKENS_FILE.read_text(encoding="utf-8").splitlines()
    replaced = False
    new_lines = []
    for l in existing:
        if l.strip().startswith(email + ":"):
            new_lines.append(line)
            replaced = True
        else:
            new_lines.append(l)
    if not replaced:
        new_lines.append(line)
    TOKENS_FILE.write_text("\n".join(new_lines) + "\n", encoding="utf-8")


# ---------- token exchange ----------
def get_access_token(email, refresh_token, client_id):
    cached = _token_cache.get(email)
    if cached and cached["expires_at"] > time.time() + 60:
        return cached["access_token"], None

    try:
        r = requests.post(TOKEN_URL, data={
            "client_id": client_id,
            "grant_type": "refresh_token",
            "refresh_token": refresh_token,
            "scope": SCOPE,
        }, timeout=20)
    except Exception as e:
        return None, f"request error: {e}"

    if r.status_code != 200:
        try:
            body = r.json()
            err = body.get("error_description") or body.get("error") or r.text[:200]
        except Exception:
            err = r.text[:200]
        return None, f"token exchange failed ({r.status_code}): {err}"

    data = r.json()
    access = data.get("access_token")
    if not access:
        return None, "no access_token in response"

    expires_in = int(data.get("expires_in", 3600))
    _token_cache[email] = {"access_token": access,
                            "expires_at": time.time() + expires_in}
    return access, None


# ---------- graph calls ----------
def fetch_inbox(email, refresh_token, client_id, limit=40):
    access, err = get_access_token(email, refresh_token, client_id)
    if err:
        return None, err

    try:
        r = requests.get(
            f"{GRAPH}/me/mailFolders/inbox/messages",
            headers={"Authorization": f"Bearer {access}"},
            params={
                "$top": limit,
                "$select": "id,subject,from,receivedDateTime,bodyPreview,isRead,hasAttachments",
                "$orderby": "receivedDateTime desc",
            },
            timeout=20,
        )
    except Exception as e:
        return None, f"graph request error: {e}"

    if r.status_code != 200:
        try:
            err = r.json().get("error", {}).get("message") or r.text[:200]
        except Exception:
            err = r.text[:200]
        return None, f"graph {r.status_code}: {err}"

    return r.json().get("value", []), None


def fetch_message(email, refresh_token, client_id, msg_id):
    access, err = get_access_token(email, refresh_token, client_id)
    if err:
        return None, err

    try:
        r = requests.get(
            f"{GRAPH}/me/messages/{msg_id}",
            headers={"Authorization": f"Bearer {access}"},
            params={"$select": "subject,from,toRecipients,receivedDateTime,body,bodyPreview"},
            timeout=20,
        )
    except Exception as e:
        return None, f"graph error: {e}"

    if r.status_code != 200:
        return None, f"graph {r.status_code}: {r.text[:200]}"

    return r.json(), None


# ---------- HTML template ----------
TEMPLATE = r"""
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no">
<title>Outlook Dashboard</title>
<link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/css/bootstrap.min.css">
<link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.5.2/css/all.min.css">
<style>
  :root {
    --bg-dark: #0f1115;
    --bg-panel: #171a21;
    --bg-hover: #1f2430;
    --border: #262b36;
    --text-main: #e6e8ec;
    --text-dim: #8b93a1;
    --accent: #3b82f6;
    --accent-hover: #2563eb;
    --unread: #ffffff;
  }
  html, body {
    height: 100%;
    margin: 0;
    background: var(--bg-dark);
    color: var(--text-main);
    font-family: -apple-system, "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif;
    -webkit-font-smoothing: antialiased;
    overflow: hidden;
  }
  #app {
    display: flex;
    flex-direction: column;
    height: 100vh;
    height: 100dvh;
  }
  /* ---- top bar ---- */
  .topbar {
    display: flex;
    align-items: center;
    gap: 8px;
    padding: 10px 14px;
    background: var(--bg-panel);
    border-bottom: 1px solid var(--border);
    flex-shrink: 0;
    z-index: 20;
  }
  .topbar .brand {
    display: flex;
    align-items: center;
    gap: 8px;
    font-weight: 600;
    font-size: 16px;
    color: var(--text-main);
    min-width: 0;
  }
  .topbar .brand i { color: var(--accent); }
  .topbar .brand-text {
    white-space: nowrap;
    overflow: hidden;
    text-overflow: ellipsis;
  }
  .topbar .info {
    font-size: 12px;
    color: var(--text-dim);
    margin-left: 4px;
  }
  .topbar .spacer { flex: 1; }
  .btn-icon {
    background: transparent;
    border: 1px solid var(--border);
    color: var(--text-dim);
    border-radius: 8px;
    padding: 6px 10px;
    font-size: 14px;
    cursor: pointer;
    transition: all 0.15s;
  }
  .btn-icon:hover { background: var(--bg-hover); color: var(--text-main); border-color: #353b48; }
  .btn-accent {
    background: var(--accent);
    border: none;
    color: #fff;
    border-radius: 8px;
    padding: 6px 14px;
    font-size: 13px;
    font-weight: 500;
    cursor: pointer;
    display: inline-flex;
    align-items: center;
    gap: 6px;
  }
  .btn-accent:hover { background: var(--accent-hover); color: #fff; }
  .btn-accent:active { transform: scale(0.97); }

  /* ---- layout ---- */
  .workspace {
    display: flex;
    flex: 1;
    overflow: hidden;
    position: relative;
  }
  .sidebar {
    width: 260px;
    background: var(--bg-panel);
    border-right: 1px solid var(--border);
    overflow-y: auto;
    flex-shrink: 0;
  }
  .sidebar-head {
    padding: 10px 14px;
    font-size: 11px;
    text-transform: uppercase;
    letter-spacing: 0.5px;
    color: var(--text-dim);
    border-bottom: 1px solid var(--border);
    display: flex;
    align-items: center;
    justify-content: space-between;
  }
  .acct-item {
    padding: 12px 14px;
    cursor: pointer;
    border-left: 3px solid transparent;
    transition: background 0.12s, border-color 0.12s;
    display: flex;
    align-items: center;
    gap: 10px;
  }
  .acct-item:hover { background: var(--bg-hover); }
  .acct-item.active {
    background: var(--bg-hover);
    border-left-color: var(--accent);
  }
  .acct-item .av {
    width: 32px; height: 32px;
    border-radius: 50%;
    background: linear-gradient(135deg, #3b82f6, #8b5cf6);
    display: flex; align-items: center; justify-content: center;
    font-weight: 600; font-size: 13px; color: #fff;
    flex-shrink: 0;
  }
  .acct-item .acct-meta { min-width: 0; flex: 1; }
  .acct-item .acct-email {
    font-size: 13px;
    color: var(--text-main);
    white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
  }
  .acct-item .acct-sub { font-size: 11px; color: var(--text-dim); }
  .acct-item .acct-del {
    opacity: 0;
    background: transparent; border: none; color: var(--text-dim);
    padding: 4px 6px; border-radius: 6px; cursor: pointer;
  }
  .acct-item:hover .acct-del { opacity: 1; }
  .acct-item .acct-del:hover { color: #ef4444; background: rgba(239,68,68,0.1); }

  .content {
    flex: 1;
    display: flex;
    min-width: 0;
    overflow: hidden;
  }
  .msg-list {
    width: 380px;
    background: var(--bg-dark);
    border-right: 1px solid var(--border);
    overflow-y: auto;
    flex-shrink: 0;
  }
  .msg-item {
    padding: 12px 14px;
    border-bottom: 1px solid var(--border);
    cursor: pointer;
    transition: background 0.1s;
  }
  .msg-item:hover { background: var(--bg-hover); }
  .msg-item.selected { background: #223047; }
  .msg-item.unread .msg-subject { color: var(--unread); font-weight: 600; }
  .msg-row { display: flex; align-items: center; gap: 8px; margin-bottom: 3px; }
  .msg-sender {
    font-size: 13px; color: var(--text-main);
    white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
    flex: 1;
  }
  .msg-date { font-size: 11px; color: var(--text-dim); flex-shrink: 0; }
  .msg-subject {
    font-size: 13px; color: var(--text-main); margin-bottom: 3px;
    white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
  }
  .msg-preview {
    font-size: 12px; color: var(--text-dim);
    display: -webkit-box; -webkit-line-clamp: 2; -webkit-box-orient: vertical;
    overflow: hidden; line-height: 1.4;
  }
  .msg-badges { margin-left: auto; display: flex; gap: 4px; }
  .msg-badges i { font-size: 11px; color: var(--text-dim); }

  .reader {
    flex: 1;
    overflow-y: auto;
    padding: 24px 32px;
    background: var(--bg-dark);
    min-width: 0;
  }
  .reader-empty, .empty-state {
    display: flex; flex-direction: column;
    align-items: center; justify-content: center;
    height: 100%; color: var(--text-dim); gap: 12px;
    text-align: center; padding: 24px;
  }
  .empty-state i { font-size: 42px; opacity: 0.4; }
  .empty-state .t { font-size: 15px; }
  .empty-state .s { font-size: 13px; opacity: 0.75; }

  .reader-head { margin-bottom: 20px; border-bottom: 1px solid var(--border); padding-bottom: 18px; }
  .reader-subject { font-size: 22px; color: #fff; font-weight: 600; margin-bottom: 14px; line-height: 1.3; }
  .reader-meta { font-size: 13px; color: var(--text-dim); line-height: 1.7; }
  .reader-meta b { color: var(--text-main); font-weight: 500; }
  .reader-body {
    font-size: 15px; line-height: 1.75; color: var(--text-main);
    word-wrap: break-word;
  }
  .reader-body a { color: var(--accent); }
  .reader-body img { max-width: 100%; height: auto; border-radius: 6px; }
  .reader-body pre { background: #0a0d12; padding: 12px; border-radius: 6px; overflow-x: auto; border: 1px solid var(--border); }
  .reader-body table { border-collapse: collapse; max-width: 100%; }
  .reader-body td, .reader-body th { padding: 6px 10px; border: 1px solid var(--border); }

  .loading { padding: 24px; text-align: center; color: var(--text-dim); }
  .spinner {
    border: 2px solid var(--border); border-top-color: var(--accent);
    width: 22px; height: 22px; border-radius: 50%;
    animation: spin 0.8s linear infinite; margin: 0 auto 10px;
  }
  @keyframes spin { to { transform: rotate(360deg); } }

  /* ---- mobile: full-screen panes ---- */
  .mobile-back {
    display: none;
    background: transparent; border: none; color: var(--text-main);
    font-size: 18px; padding: 4px 8px; cursor: pointer;
  }

  @media (max-width: 768px) {
    .sidebar { position: absolute; inset: 0; width: 100%; z-index: 30; display: none; border-right: none; }
    .sidebar.show { display: block; }
    .msg-list { width: 100%; border-right: none; }
    .reader { display: none; padding: 16px; }
    .workspace.viewing-msg .msg-list { display: none; }
    .workspace.viewing-msg .reader { display: block; }
    .workspace.viewing-msg .sidebar { display: none; }
    .mobile-back { display: inline-block; }
    .topbar .info { display: none; }
    .topbar .brand-text { font-size: 15px; }
    .msg-list-head { display: flex; }
    .btn-accent span { display: none; }
    .btn-accent { padding: 6px 10px; }
    .reader-subject { font-size: 18px; }
  }
  @media (min-width: 769px) {
    .msg-list-head { display: none; }
  }
  .msg-list-head {
    padding: 10px 14px; background: var(--bg-panel);
    border-bottom: 1px solid var(--border);
    font-size: 13px; color: var(--text-dim);
    align-items: center; justify-content: space-between;
  }

  /* ---- modal ---- */
  .modal-backdrop-dark { background: rgba(0,0,0,0.7); }
  .modal-content {
    background: var(--bg-panel);
    border: 1px solid var(--border);
    color: var(--text-main);
    border-radius: 12px;
  }
  .modal-header { border-bottom: 1px solid var(--border); }
  .modal-footer { border-top: 1px solid var(--border); }
  .modal-content textarea {
    background: var(--bg-dark);
    border: 1px solid var(--border);
    color: var(--text-main);
    font-family: ui-monospace, SFMono-Regular, Menlo, monospace;
    font-size: 12px;
  }
  .modal-content textarea:focus {
    background: var(--bg-dark);
    color: var(--text-main);
    border-color: var(--accent);
    box-shadow: 0 0 0 0.2rem rgba(59,130,246,0.25);
  }
  .modal-content .form-text { color: var(--text-dim); }
  .btn-close { filter: invert(1) grayscale(100%); }
</style>
</head>
<body>
<div id="app">
  <!-- top bar -->
  <div class="topbar">
    <button class="btn-icon" id="btnSidebarToggle" onclick="toggleSidebar()" title="Accounts">
      <i class="fa-solid fa-bars"></i>
    </button>
    <div class="brand">
      <i class="fa-solid fa-envelope"></i>
      <span class="brand-text">Outlook Dashboard</span>
    </div>
    <span class="info" id="info"></span>
    <div class="spacer"></div>
    <button class="btn-icon" onclick="refreshAll()" title="Refresh">
      <i class="fa-solid fa-rotate"></i>
    </button>
    <button class="btn-accent" onclick="openAddModal()">
      <i class="fa-solid fa-plus"></i>
      <span>Add</span>
    </button>
  </div>

  <!-- workspace -->
  <div class="workspace" id="workspace">
    <!-- sidebar -->
    <div class="sidebar" id="sidebar">
      <div class="sidebar-head">
        <span>Accounts</span>
        <span id="acctCount" class="badge" style="background:var(--bg-hover);color:var(--text-dim);">0</span>
      </div>
      <div id="sidebarList">
        <div class="loading"><div class="spinner"></div>Loading…</div>
      </div>
    </div>

    <!-- content -->
    <div class="content">
      <div class="msg-list" id="msgListPane">
        <div class="msg-list-head">
          <span id="inboxHead">Inbox</span>
          <button class="btn-icon" onclick="refreshInbox()" title="Reload inbox">
            <i class="fa-solid fa-rotate"></i>
          </button>
        </div>
        <div id="msgList">
          <div class="empty-state">
            <i class="fa-regular fa-envelope"></i>
            <div class="t">Select an account</div>
            <div class="s">Choose an account from the sidebar</div>
          </div>
        </div>
      </div>
      <div class="reader" id="reader">
        <div class="reader-empty">
          <i class="fa-regular fa-envelope-open"></i>
          <div class="t">No message selected</div>
          <div class="s">Pick a message to read</div>
        </div>
      </div>
    </div>
  </div>
</div>

<!-- add account modal -->
<div class="modal fade" id="addModal" tabindex="-1" aria-hidden="true">
  <div class="modal-dialog modal-dialog-centered modal-lg">
    <div class="modal-content">
      <div class="modal-header">
        <h5 class="modal-title"><i class="fa-solid fa-plus"></i> Add Account(s)</h5>
        <button type="button" class="btn-close" data-bs-dismiss="modal"></button>
      </div>
      <div class="modal-body">
        <label class="form-label small">Paste lines in format <code>email:refresh_token:client_id</code></label>
        <textarea class="form-control" id="addInput" rows="6"
          placeholder="user@hotmail.com:M.C533...:your-client-id&#10;user2@outlook.com:M.C534...:your-client-id"></textarea>
        <div class="form-text">Each line replaces any existing entry for the same email.</div>
        <div id="addStatus" class="small mt-2"></div>
      </div>
      <div class="modal-footer">
        <button class="btn btn-secondary" data-bs-dismiss="modal">Cancel</button>
        <button class="btn btn-primary" onclick="saveAccounts()">Save</button>
      </div>
    </div>
  </div>
</div>

<script src="https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/js/bootstrap.bundle.min.js"></script>
<script>
// ---- state ----
let currentEmail = null;
let currentMessageId = null;
let accounts = [];
let addModalInstance = null;

// ---- helpers ----
const $ = (id) => document.getElementById(id);

function escapeHtml(s) {
  return String(s ?? '').replace(/[&<>"']/g, c => ({
    '&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'
  }[c]));
}
function escapeAttr(s) { return escapeHtml(s); }

function initials(email) {
  const local = (email || '?').split('@')[0];
  return local.slice(0, 2).toUpperCase();
}

function formatDate(iso) {
  if (!iso) return '';
  try {
    const d = new Date(iso);
    const now = new Date();
    const diffMin = Math.floor((now - d) / 60000);
    if (diffMin < 1) return 'now';
    if (diffMin < 60) return diffMin + 'm';
    if (diffMin < 1440) return Math.floor(diffMin / 60) + 'h';
    if (diffMin < 10080) return Math.floor(diffMin / 1440) + 'd';
    return d.toLocaleDateString(undefined, {month:'short', day:'numeric'});
  } catch (e) { return ''; }
}

// ---- sidebar ----
function toggleSidebar() {
  $('sidebar').classList.toggle('show');
}
function closeSidebar() {
  $('sidebar').classList.remove('show');
}

function renderSidebar() {
  const list = $('sidebarList');
  $('acctCount').textContent = accounts.length;
  if (accounts.length === 0) {
    list.innerHTML = `
      <div class="empty-state">
        <i class="fa-solid fa-user-plus"></i>
        <div class="t">No accounts</div>
        <div class="s">Tap + Add to add one</div>
      </div>`;
    return;
  }
  list.innerHTML = accounts.map(a => `
    <div class="acct-item ${a.email === currentEmail ? 'active' : ''}"
         onclick="selectAccount('${escapeAttr(a.email)}')">
      <div class="av">${escapeHtml(initials(a.email))}</div>
      <div class="acct-meta">
        <div class="acct-email">${escapeHtml(a.email)}</div>
        <div class="acct-sub">${a.messageCount !== undefined ? a.messageCount + ' messages' : ''}</div>
      </div>
      <button class="acct-del" title="Remove" onclick="event.stopPropagation(); removeAccount('${escapeAttr(a.email)}')">
        <i class="fa-solid fa-trash"></i>
      </button>
    </div>
  `).join('');
}

// ---- load accounts ----
async function loadAccounts() {
  try {
    const r = await fetch('/api/accounts');
    const data = await r.json();
    accounts = data.accounts || [];
    $('info').textContent = `${accounts.length} account${accounts.length !== 1 ? 's' : ''}`;
    renderSidebar();
    if (accounts.length > 0 && !currentEmail) {
      selectAccount(accounts[0].email);
    }
  } catch (e) {
    console.error(e);
  }
}

// ---- account selection ----
async function selectAccount(email) {
  currentEmail = email;
  currentMessageId = null;
  closeSidebar();
  $('workspace').classList.remove('viewing-msg');
  renderSidebar();
  $('inboxHead').textContent = email;
  await refreshInbox();
}

async function refreshInbox() {
  if (!currentEmail) return;
  const ml = $('msgList');
  ml.innerHTML = `<div class="loading"><div class="spinner"></div>Loading inbox…</div>`;
  $('reader').innerHTML = `<div class="reader-empty"><i class="fa-regular fa-envelope-open"></i><div class="t">No message selected</div></div>`;

  try {
    const r = await fetch(`/api/inbox?email=${encodeURIComponent(currentEmail)}`);
    const data = await r.json();
    if (data.error) {
      ml.innerHTML = `
        <div class="empty-state">
          <i class="fa-solid fa-triangle-exclamation" style="color:#f59e0b;"></i>
          <div class="t">Error loading inbox</div>
          <div class="s">${escapeHtml(data.error)}</div>
        </div>`;
      return;
    }
    renderMessages(data.messages || []);
    // update count in sidebar
    const acct = accounts.find(a => a.email === currentEmail);
    if (acct) acct.messageCount = (data.messages || []).length;
    renderSidebar();
  } catch (e) {
    ml.innerHTML = `
      <div class="empty-state">
        <i class="fa-solid fa-triangle-exclamation" style="color:#ef4444;"></i>
        <div class="t">Error</div>
        <div class="s">${escapeHtml(e.message)}</div>
      </div>`;
  }
}

function renderMessages(messages) {
  const ml = $('msgList');
  if (messages.length === 0) {
    ml.innerHTML = `
      <div class="empty-state">
        <i class="fa-regular fa-envelope"></i>
        <div class="t">Inbox is empty</div>
      </div>`;
    return;
  }
  ml.innerHTML = messages.map(m => `
    <div class="msg-item ${m.isRead ? '' : 'unread'} ${m.id === currentMessageId ? 'selected' : ''}"
         onclick="selectMessage('${escapeAttr(m.id)}')">
      <div class="msg-row">
        <div class="msg-sender">${escapeHtml(m.from || '(unknown)')}</div>
        <div class="msg-date">${formatDate(m.received)}</div>
      </div>
      <div class="msg-subject">${escapeHtml(m.subject || '(no subject)')}</div>
      <div class="msg-preview">${escapeHtml(m.preview || '')}</div>
      <div class="msg-badges">
        ${m.hasAttachments ? '<i class="fa-solid fa-paperclip"></i>' : ''}
        ${!m.isRead ? '<i class="fa-solid fa-circle" style="font-size:6px;color:var(--accent);"></i>' : ''}
      </div>
    </div>
  `).join('');
}

// ---- message view ----
async function selectMessage(msgId) {
  currentMessageId = msgId;
  // mobile: switch to reader view
  $('workspace').classList.add('viewing-msg');
  $('reader').innerHTML = `<div class="loading"><div class="spinner"></div>Loading message…</div>`;

  try {
    const r = await fetch(`/api/message?email=${encodeURIComponent(currentEmail)}&id=${encodeURIComponent(msgId)}`);
    const data = await r.json();
    if (data.error) {
      $('reader').innerHTML = `
        <div class="empty-state">
          <i class="fa-solid fa-triangle-exclamation" style="color:#f59e0b;"></i>
          <div class="t">${escapeHtml(data.error)}</div>
        </div>`;
      return;
    }
    renderMessage(data);
  } catch (e) {
    $('reader').innerHTML = `
      <div class="empty-state">
        <i class="fa-solid fa-triangle-exclamation" style="color:#ef4444;"></i>
        <div class="t">${escapeHtml(e.message)}</div>
      </div>`;
  }
}

function backToList() {
  $('workspace').classList.remove('viewing-msg');
}

function renderMessage(m) {
  const reader = $('reader');
  const from = m.from || {};
  const fromEmail = from.address || from.emailAddress?.address || '';
  const fromName = from.name || from.emailAddress?.name || '';
  const toList = (m.to || []).map(t => {
    const e = t.address || t.emailAddress?.address || '';
    const n = t.name || t.emailAddress?.name || '';
    return n ? `${n} <${e}>` : e;
  }).join(', ');

  let body = m.body || m.preview || '';
  const isHtml = /<[a-z][\s\S]*>/i.test(body);

  reader.innerHTML = `
    <button class="mobile-back" onclick="backToList()">
      <i class="fa-solid fa-arrow-left"></i> Back
    </button>
    <div class="reader-head">
      <div class="reader-subject">${escapeHtml(m.subject || '(no subject)')}</div>
      <div class="reader-meta">
        <div><b>From:</b> ${escapeHtml(fromName)} &lt;${escapeHtml(fromEmail)}&gt;</div>
        <div><b>To:</b> ${escapeHtml(toList || '(unknown)')}</div>
        <div><b>Date:</b> ${escapeHtml(new Date(m.received || '').toLocaleString())}</div>
      </div>
    </div>
    <div class="reader-body">${isHtml ? body : escapeHtml(body).replace(/\n/g, '<br>')}</div>
  `;
  // strip scripts / event handlers from rendered HTML
  reader.querySelectorAll('script').forEach(s => s.remove());
  reader.querySelectorAll('*').forEach(el => {
    [...el.attributes].forEach(attr => {
      if (attr.name.toLowerCase().startsWith('on')) el.removeAttribute(attr.name);
    });
  });
}

// ---- refresh all ----
async function refreshAll() {
  if (currentEmail) {
    await refreshInbox();
  } else {
    await loadAccounts();
  }
}

// ---- add account modal ----
function openAddModal() {
  $('addInput').value = '';
  $('addStatus').innerHTML = '';
  if (!addModalInstance) addModalInstance = new bootstrap.Modal($('addModal'));
  addModalInstance.show();
}

async function saveAccounts() {
  const txt = $('addInput').value.trim();
  const status = $('addStatus');
  if (!txt) {
    status.innerHTML = '<span style="color:#f59e0b;">Nothing to save</span>';
    return;
  }
  status.innerHTML = '<span style="color:var(--text-dim);">Saving…</span>';
  try {
    const r = await fetch('/api/add', {
      method: 'POST',
      headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({text: txt})
    });
    const data = await r.json();
    if (data.ok) {
      status.innerHTML = `<span style="color:#22c55e;"><i class="fa-solid fa-check"></i> Saved ${data.added} account(s)</span>`;
      setTimeout(() => {
        if (addModalInstance) addModalInstance.hide();
        loadAccounts();
      }, 700);
    } else {
      status.innerHTML = `<span style="color:#ef4444;">${escapeHtml(data.error || 'Failed')}</span>`;
    }
  } catch (e) {
    status.innerHTML = `<span style="color:#ef4444;">${escapeHtml(e.message)}</span>`;
  }
}

// ---- remove account ----
async function removeAccount(email) {
  if (!confirm(`Remove ${email} from tokens file?`)) return;
  try {
    const r = await fetch('/api/remove', {
      method: 'POST',
      headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({email: email})
    });
    const data = await r.json();
    if (data.ok) {
      if (currentEmail === email) {
        currentEmail = null;
        currentMessageId = null;
        $('msgList').innerHTML = `<div class="empty-state"><i class="fa-regular fa-envelope"></i><div class="t">Select an account</div></div>`;
        $('reader').innerHTML = `<div class="reader-empty"><i class="fa-regular fa-envelope-open"></i><div class="t">No message selected</div></div>`;
      }
      loadAccounts();
    } else {
      alert(data.error || 'Failed to remove');
    }
  } catch (e) {
    alert(e.message);
  }
}

// ---- boot ----
loadAccounts();
</script>
</body>
</html>
"""


# ---------- routes ----------
@app.route("/")
def index():
    return render_template_string(TEMPLATE)


@app.route("/api/accounts")
def api_accounts():
    accs = load_accounts()
    return jsonify({
        "accounts": [{"email": email} for email in accs.keys()],
        "count": len(accs),
    })


@app.route("/api/inbox")
def api_inbox():
    email = request.args.get("email", "").strip().lower()
    if not email:
        return jsonify({"error": "missing email"}), 400
    accounts = load_accounts()
    if email not in accounts:
        return jsonify({"error": f"unknown account: {email}"}), 404
    acc = accounts[email]
    msgs, err = fetch_inbox(email, acc["refresh_token"], acc["client_id"])
    if err:
        return jsonify({"error": err}), 502
    out = []
    for m in msgs or []:
        from_addr = m.get("from", {}).get("emailAddress", {})
        out.append({
            "id": m.get("id"),
            "from": from_addr.get("address") or from_addr.get("name") or "(unknown)",
            "subject": m.get("subject", ""),
            "preview": m.get("bodyPreview", ""),
            "received": m.get("receivedDateTime", ""),
            "isRead": m.get("isRead", False),
            "hasAttachments": m.get("hasAttachments", False),
        })
    return jsonify({"email": email, "messages": out, "count": len(out)})


@app.route("/api/message")
def api_message():
    email = request.args.get("email", "").strip().lower()
    msg_id = request.args.get("id", "").strip()
    if not email or not msg_id:
        return jsonify({"error": "missing email or id"}), 400
    accounts = load_accounts()
    if email not in accounts:
        return jsonify({"error": f"unknown account: {email}"}), 404
    acc = accounts[email]
    msg, err = fetch_message(email, acc["refresh_token"], acc["client_id"], msg_id)
    if err:
        return jsonify({"error": err}), 502
    from_obj = msg.get("from", {})
    from_email = from_obj.get("emailAddress", {})
    to_list = []
    for t in msg.get("toRecipients", []) or []:
        te = t.get("emailAddress", {})
        to_list.append({"name": te.get("name", ""), "address": te.get("address", "")})
    body_obj = msg.get("body", {})
    body = body_obj.get("content", "") if isinstance(body_obj, dict) else ""
    return jsonify({
        "id": msg.get("id"),
        "subject": msg.get("subject", ""),
        "from": {"name": from_email.get("name", ""), "address": from_email.get("address", "")},
        "to": to_list,
        "received": msg.get("receivedDateTime", ""),
        "body": body,
        "preview": msg.get("bodyPreview", ""),
    })


@app.route("/api/add", methods=["POST"])
def api_add():
    try:
        data = request.get_json() or {}
        text = data.get("text", "").strip()
        if not text:
            return jsonify({"ok": False, "error": "empty text"}), 400
        added = 0
        errors = []
        for line in text.splitlines():
            line = line.strip()
            if not line or line.startswith("#"):
                continue
            parts = line.split(":")
            if len(parts) < 3:
                errors.append(f"invalid: {line[:40]}...")
                continue
            email, rt, cid = parts[0].strip(), parts[1].strip(), parts[2].strip()
            if "@" not in email or not rt or not cid:
                errors.append(f"bad fields: {email}")
                continue
            append_account_line(email, rt, cid)
            added += 1
        if added == 0 and errors:
            return jsonify({"ok": False, "error": "; ".join(errors)}), 400
        return jsonify({"ok": True, "added": added, "errors": errors})
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500


@app.route("/api/remove", methods=["POST"])
def api_remove():
    try:
        data = request.get_json() or {}
        email = data.get("email", "").strip()
        if not email or not TOKENS_FILE.exists():
            return jsonify({"ok": False, "error": "not found"}), 404
        lines = TOKENS_FILE.read_text(encoding="utf-8").splitlines()
        new_lines = [l for l in lines if not l.strip().startswith(email + ":")]
        TOKENS_FILE.write_text("\n".join(new_lines) + ("\n" if new_lines else ""), encoding="utf-8")
        _token_cache.pop(email, None)
        return jsonify({"ok": True})
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500


if __name__ == "__main__":
    log(f"[*] tokens file: {TOKENS_FILE}")
    if TOKENS_FILE.exists():
        accs = load_accounts()
        log(f"[*] loaded {len(accs)} accounts")
    else:
        log(f"[!] {TOKENS_FILE} not found — add via the UI")
    log(f"[*] server: http://{HOST}:{PORT}")
    app.run(host=HOST, port=PORT, debug=False, threaded=True)
