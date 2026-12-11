#!/usr/bin/env python3
"""
Budget Table Editor Backend
FastAPI application for XLSX upload, table editing, and JSON import/export.
"""

import os
import io
import re
import csv
import glob
import uuid
import json
import hmac
import asyncio
import shutil
import secrets
import hashlib
import logging
import threading
import bcrypt
from datetime import datetime, timedelta
from pathlib import Path
from typing import Optional
from urllib.parse import quote

from fastapi import FastAPI, UploadFile, File, HTTPException, Form, Header, Depends, Request
from fastapi.staticfiles import StaticFiles
from fastapi.responses import HTMLResponse, JSONResponse, Response
from fastapi.middleware.cors import CORSMiddleware
from starlette.concurrency import run_in_threadpool
from pydantic import BaseModel

from slowapi import Limiter, _rate_limit_exceeded_handler
from slowapi.util import get_remote_address
from slowapi.errors import RateLimitExceeded

from backend.xlsx_parser import process_xlsx
from backend import registry
from backend.storage import atomic_write_text

app = FastAPI(title="Budget Table Editor", version="1.0.0")

# Setup rate limiter
limiter = Limiter(key_func=get_remote_address)
app.state.limiter = limiter
app.add_exception_handler(RateLimitExceeded, _rate_limit_exceeded_handler)

# CORS configuration — ALLOWED_ORIGINS must be set for cross-origin access (fail-closed: same-origin only)
allowed_origins_raw = os.environ.get("ALLOWED_ORIGINS", "")
if allowed_origins_raw:
    origins = [o.strip() for o in allowed_origins_raw.split(",") if o.strip()]
else:
    origins = []
    logging.warning("ALLOWED_ORIGINS not set — CORS disabled (same-origin only). Set ALLOWED_ORIGINS if cross-origin access is needed.")

allow_credentials = True
if "*" in origins:
    allow_credentials = False

app.add_middleware(
    CORSMiddleware,
    allow_origins=origins,
    allow_credentials=allow_credentials,
    allow_methods=["GET", "POST", "PUT", "DELETE", "OPTIONS"],
    allow_headers=["Content-Type", "X-Admin-Token", "X-Project-Password"],
)

# Paths whose GETs are polled/static — skipped by the audit log to cut noise.
_AUDIT_SKIP_GET = {
    "/api/auth/verify", "/api/admin/verify", "/api/registry",
    "/api/fund-names", "/api/supervisors",
}

_audit_lock = threading.Lock()
_state_lock = asyncio.Lock()
MAX_AUDIT_READ_BYTES = 4 * 1024 * 1024
MAX_PASSWORD_BYTES = 72
MAX_SUBMIT_ROWS = 10_000
MAX_SUBMIT_COLS = 200
MAX_SUBMIT_CELLS = 200_000
MAX_EXPORT_ROWS = 10_000
MAX_EXPORT_COLS = 200
MAX_EXPORT_CELLS = 200_000

# Pre-computed dummy bcrypt hash for timing-safe user login verification
_DUMMY_BCRYPT_HASH = bcrypt.hashpw(b"dummy-timing-guard", bcrypt.gensalt()).decode("utf-8")


# HTTP Security Headers + audit-log Middleware
@app.middleware("http")
async def add_security_headers(request: Request, call_next):
    # Capture actor BEFORE call_next so logout still records the real identity
    auth_before = get_current_auth_optional(request.headers.get("X-Admin-Token"))
    status_code = 500
    try:
        response = await call_next(request)
        status_code = response.status_code
        response.headers["X-Content-Type-Options"] = "nosniff"
        response.headers["X-Frame-Options"] = "DENY"
        response.headers["X-XSS-Protection"] = "1; mode=block"
        response.headers["Referrer-Policy"] = "strict-origin-when-cross-origin"
        response.headers["Content-Security-Policy"] = (
            "default-src 'self'; "
            "script-src 'self' 'unsafe-inline' https://www.googletagmanager.com; "
            "style-src 'self' 'unsafe-inline'; "
            "img-src 'self' data: https://*.google-analytics.com https://*.googletagmanager.com; "
            "connect-src 'self' https://*.google-analytics.com https://*.analytics.google.com https://*.googletagmanager.com; "
            "frame-ancestors 'none';"
        )
        return response
    finally:
        # Audit: record every API/fill action (skip polled & static GETs)
        path = request.url.path
        if (path.startswith("/api/") or path.startswith("/fill/")) and \
           not (request.method == "GET" and path in _AUDIT_SKIP_GET):
            try:
                role = getattr(request.state, "audit_role", None) or auth_before["role"]
                email = getattr(request.state, "audit_email", None)
                if email is None:
                    email = auth_before.get("email")
                detail = getattr(request.state, "audit_detail", None) or str(status_code)
                client = request.client.host if request.client else ""
                _audit(f"{request.method} {path}", role, email, client, detail=detail)
            except Exception as e:
                logger.warning("audit failed: %s", e)

# Upload directory
UPLOAD_DIR = Path(__file__).parent.parent / "uploads"
TEMPLATE_DIR = Path(__file__).parent.parent / "templates"
UPLOAD_DIR.mkdir(exist_ok=True)
TEMPLATE_DIR.mkdir(exist_ok=True)

DATA_DIR = Path(__file__).parent.parent / "data"
DATA_DIR.mkdir(exist_ok=True)

AUDIT_LOG = DATA_DIR / "audit.log"

# Logging
logger = logging.getLogger(__name__)


def _audit(action: str, role: str, email, ip: str, detail: str = ""):
    """Append one JSON line to the audit log. Thread-safe, never raises."""
    rec = {
        "ts": datetime.now().isoformat(timespec="seconds"),
        "role": role,
        "email": email or "",
        "ip": ip or "",
        "action": action,
        "detail": detail,
    }
    try:
        with _audit_lock:
            with AUDIT_LOG.open("a", encoding="utf-8") as f:
                f.write(json.dumps(rec, ensure_ascii=False) + "\n")
    except Exception as e:
        logger.warning("audit write failed: %s", e)


def _read_audit(limit: int = 500, email: str = "", action: str = ""):
    """Return the most recent audit records (newest first), reading at most MAX_AUDIT_READ_BYTES from EOF."""
    if not AUDIT_LOG.exists():
        return []
    email = (email or "").strip().lower()
    action = (action or "").strip().lower()
    out = []
    try:
        size = AUDIT_LOG.stat().st_size
        with AUDIT_LOG.open("rb") as f:
            if size > MAX_AUDIT_READ_BYTES:
                f.seek(size - MAX_AUDIT_READ_BYTES)
                f.readline()  # discard partial leading line
            raw = f.read().decode("utf-8", errors="replace")
        lines = raw.splitlines()
    except Exception as e:
        logger.warning("audit read failed: %s", e)
        return []
    for line in reversed(lines):
        if not line.strip():
            continue
        try:
            rec = json.loads(line)
        except Exception:
            continue
        if email and email not in rec.get("email", "").lower():
            continue
        if action and action not in rec.get("action", "").lower():
            continue
        out.append(rec)
        if len(out) >= limit:
            break
    return out

# Upload size limit (10 MB)
MAX_UPLOAD_BYTES = 10 * 1024 * 1024

# ── Admin & User Authentication ──────────────────────────
ADMIN_PASSWORD = os.environ.get("ADMIN_PASSWORD", "")
if not ADMIN_PASSWORD:
    raise RuntimeError("ADMIN_PASSWORD env var is required — refusing to start with an empty admin password")
ADMIN_TOKEN_EXPIRY_HOURS = int(os.environ.get("ADMIN_TOKEN_EXPIRY_HOURS", "24"))
admin_tokens: dict[str, datetime] = {}  # token → expiry datetime
users: dict[str, dict] = {}             # email → {password_hash, created_at}
user_tokens: dict[str, dict] = {}        # token → {email, expiry: datetime}


def _token_key(token: str) -> str:
    """Hash a raw bearer token before storing in memory or on disk."""
    return hashlib.sha256(token.encode("utf-8")).hexdigest()


def _generate_admin_token() -> str:
    """Generate a random bearer admin token with expiry (stored hashed)."""
    raw_token = secrets.token_hex(24)
    expiry = datetime.now() + timedelta(hours=ADMIN_TOKEN_EXPIRY_HOURS)
    admin_tokens[_token_key(raw_token)] = expiry
    _save_admin_tokens()
    return raw_token


def _validate_admin_token(token: str) -> bool:
    """Validate an admin token. Returns True if valid and not expired."""
    if not token:
        return False
    tkey = _token_key(token)
    if tkey not in admin_tokens:
        return False
    expiry = admin_tokens[tkey]
    if datetime.now() > expiry:
        del admin_tokens[tkey]
        _save_admin_tokens()
        return False
    return True


def _save_admin_tokens():
    """Prune expired admin tokens in memory and persist hashed tokens to disk."""
    now = datetime.now()
    for k in [k for k, v in admin_tokens.items() if now >= v]:
        del admin_tokens[k]
    data = {k: v.isoformat() for k, v in admin_tokens.items()}
    atomic_write_text(DATA_DIR / "admin_tokens.json",
        json.dumps(data, ensure_ascii=False), encoding='utf-8')


def _load_admin_tokens():
    """Load admin tokens from disk (transparently upgrading legacy 48-char plaintext tokens)."""
    path = DATA_DIR / "admin_tokens.json"
    if path.exists():
        try:
            data = json.loads(path.read_text(encoding='utf-8'))
            now = datetime.now()
            upgraded = False
            for token_id, expiry_str in data.items():
                expiry = datetime.fromisoformat(expiry_str)
                if now < expiry:
                    key = token_id if len(token_id) == 64 else _token_key(token_id)
                    if key != token_id:
                        upgraded = True
                    admin_tokens[key] = expiry
            if upgraded:
                _save_admin_tokens()
        except Exception as e:
            logger.warning("Failed to load admin tokens: %s", e)


def _save_users():
    """Persist users to disk."""
    atomic_write_text(DATA_DIR / "users.json",
        json.dumps(users, ensure_ascii=False, indent=2), encoding='utf-8')


def _load_users():
    """Load users from disk."""
    path = DATA_DIR / "users.json"
    if path.exists():
        try:
            data = json.loads(path.read_text(encoding='utf-8'))
            users.update(data)
        except Exception as e:
            logger.warning("Failed to load users: %s", e)


def _save_user_tokens():
    """Prune expired user tokens in memory and persist hashed tokens to disk."""
    now = datetime.now()
    for k in [k for k, v in user_tokens.items() if now >= v["expiry"]]:
        del user_tokens[k]
    data = {
        k: {"email": v["email"], "expiry": v["expiry"].isoformat()}
        for k, v in user_tokens.items()
    }
    atomic_write_text(DATA_DIR / "user_tokens.json",
        json.dumps(data, ensure_ascii=False), encoding='utf-8')


def _load_user_tokens():
    """Load user tokens from disk (transparently upgrading legacy plaintext tokens)."""
    path = DATA_DIR / "user_tokens.json"
    if path.exists():
        try:
            data = json.loads(path.read_text(encoding='utf-8'))
            now = datetime.now()
            upgraded = False
            for token_id, val in data.items():
                expiry = datetime.fromisoformat(val["expiry"])
                if now < expiry:
                    key = token_id if len(token_id) == 64 else _token_key(token_id)
                    if key != token_id:
                        upgraded = True
                    user_tokens[key] = {"email": val["email"], "expiry": expiry}
            if upgraded:
                _save_user_tokens()
        except Exception as e:
            logger.warning("Failed to load user tokens: %s", e)


def _revoke_user_tokens(email: str, keep_token: Optional[str] = None):
    """Revoke all active tokens for email (optionally preserving keep_token)."""
    keep_key = _token_key(keep_token) if keep_token else None
    tokens_to_del = [
        k for k, val in user_tokens.items()
        if val["email"] == email and k != keep_key
    ]
    for k in tokens_to_del:
        del user_tokens[k]
    if tokens_to_del:
        _save_user_tokens()


def get_current_auth_optional(x_admin_token: Optional[str] = None) -> dict:
    """Helper: returns current role and email without raising exception."""
    if x_admin_token:
        if _validate_admin_token(x_admin_token):
            return {"role": "admin", "email": None}
        tkey = _token_key(x_admin_token)
        if tkey in user_tokens:
            val = user_tokens[tkey]
            if datetime.now() < val["expiry"]:
                email = val["email"]
                if email not in users:
                    del user_tokens[tkey]
                    _save_user_tokens()
                    return {"role": "guest", "email": None}
                role = "dgbas" if users.get(email, {}).get("role") == "dgbas" else "user"
                return {"role": role, "email": email}
            else:
                del user_tokens[tkey]
                _save_user_tokens()
    return {"role": "guest", "email": None}


def get_current_auth(
    x_admin_token: Optional[str] = Header(None, alias="X-Admin-Token")
) -> dict:
    """Dependency: require valid admin or user token. Raises 401 if guest."""
    auth = get_current_auth_optional(x_admin_token)
    if auth["role"] == "guest":
        raise HTTPException(
            status_code=401,
            detail="Authentication required",
            headers={"X-Needs-Auth": "true"}
        )
    return auth


def check_admin(
    x_admin_token: Optional[str] = Header(None, alias="X-Admin-Token")
):
    """Dependency: require valid admin token. Raises 401 if invalid."""
    if not _validate_admin_token(x_admin_token or ""):
        raise HTTPException(
            status_code=401,
            detail="Admin authentication required",
            headers={"X-Needs-Admin": "true"}
        )
    return True


def check_admin_or_dgbas(
    x_admin_token: Optional[str] = Header(None, alias="X-Admin-Token")
) -> dict:
    """Dependency: require admin or 主計總處 (dgbas). Returns the auth dict."""
    auth = get_current_auth_optional(x_admin_token)
    if auth["role"] == "guest":
        raise HTTPException(
            status_code=401,
            detail="Authentication required",
            headers={"X-Needs-Admin": "true"}
        )
    if auth["role"] not in ("admin", "dgbas"):
        raise HTTPException(
            status_code=403,
            detail="需要管理員或主計總處權限",
            headers={"X-Needs-Admin": "true"}
        )
    return auth


def _guard_dgbas_target(auth: dict, target_email: str):
    """主計總處 may only manage regular users — never admins or other 主計總處."""
    if auth["role"] == "dgbas" and users.get(target_email, {}).get("role") == "dgbas":
        raise HTTPException(status_code=403, detail="主計總處不可管理其他主計總處帳號")

def _user_supervisor(email):
    """(domain, code) of the 主管機關 an admin assigned to this user, or None."""
    sup = users.get((email or "").strip().lower(), {}).get("supervisor") or {}
    return (sup.get("domain"), sup.get("code")) if sup.get("domain") and sup.get("code") else None


def _same_supervisor(auth, session):
    """A regular user may read (never write) projects owned by users under the same 主管機關."""
    if auth.get("role") != "user":
        return False
    mine = _user_supervisor(auth.get("email"))
    return mine is not None and mine == _user_supervisor(session.email)


def check_admin_or_supervisor(
    x_admin_token: Optional[str] = Header(None, alias="X-Admin-Token")
) -> dict:
    """Dependency: admin (sees everything) or a user with an assigned 主管機關 (sees only its funds)."""
    auth = get_current_auth_optional(x_admin_token)
    if auth["role"] == "admin":
        return {**auth, "supervisor": None}
    if auth["role"] == "user":
        sup = _user_supervisor(auth["email"])
        if sup:
            return {**auth, "supervisor": sup}
        raise HTTPException(status_code=403, detail="帳號尚未設定主管機關，請洽管理員")
    raise HTTPException(status_code=403, detail="需要管理員或主管機關權限")


def _fund_in_scope(auth, fund_name):
    """Admin: every fund. 主管機關 user: only funds the official registry places under them."""
    if auth.get("supervisor") is None:
        return True
    m = registry.match_fund(fund_name)
    return bool(m) and (m["domain"], m["supervisor"]) == auth["supervisor"]


# In-memory stores
sessions = {}
publish_store = {}      # share_token → session_id
published_forms = {}    # session_id → share_token
response_store = {}     # session_id → [{id, data, submitted_at, respondent}]


class SessionData(BaseModel):
    """Session data for a user's editing session."""
    id: str
    name: str
    created_at: str
    updated_at: str
    original_html: str
    original_json: list
    metadata: dict
    current_data: Optional[list] = None
    form_data: Optional[dict] = None
    email: Optional[str] = ""
    password_hash: Optional[str] = ""
    fund_col: Optional[int] = 0          # which column holds the 基金名稱 (for 彙整)
    published_at: Optional[str] = None


def _validate_password_bytes(pwd: str):
    """bcrypt 5.0 rejects passwords longer than 72 UTF-8 bytes; fail cleanly with 400."""
    if len(pwd.encode("utf-8")) > MAX_PASSWORD_BYTES:
        raise HTTPException(status_code=400, detail="密碼長度不可超過 72 位元組（約 24 個中文字）")


def _hash_password(pwd: str) -> str:
    """Hash a password with Bcrypt. Returns salted hash string."""
    if len(pwd.encode("utf-8")) > MAX_PASSWORD_BYTES:
        raise ValueError("Password exceeds 72 UTF-8 bytes")
    salt = bcrypt.gensalt()
    return bcrypt.hashpw(pwd.encode('utf-8'), salt).decode('utf-8')


def _verify_password(pwd: str, hashed: str) -> bool:
    """Verify password against a Bcrypt hash, with fallback to SHA-256 for backwards compatibility."""
    if not pwd or not hashed:
        return False
    if hashed.startswith("$2b$") or hashed.startswith("$2a$"):
        if len(pwd.encode('utf-8')) > MAX_PASSWORD_BYTES:
            return False
        try:
            return bcrypt.checkpw(pwd.encode('utf-8'), hashed.encode('utf-8'))
        except Exception:
            return False
    else:
        # Fallback to legacy SHA-256 hash comparison
        legacy_hash = hashlib.sha256(pwd.encode('utf-8')).hexdigest()
        return hmac.compare_digest(legacy_hash, hashed)


def _is_owner(auth: dict, session: SessionData) -> bool:
    return (
        auth.get("role") == "user"
        and bool(session.email)
        and session.email.strip().lower() == (auth.get("email") or "").strip().lower()
    )


def check_session_auth(
    session_id: str,
    password_header: Optional[str] = None,
    password_query: Optional[str] = None,
    x_admin_token: Optional[str] = None,
    write: bool = False
):
    if session_id not in sessions:
        raise HTTPException(status_code=404, detail="Session not found")
    session = sessions[session_id]

    # Bypass verification if the user is admin
    auth = get_current_auth_optional(x_admin_token)
    if auth["role"] == "admin":
        return session
    # 主計總處: read-only access to every project; never allowed to modify
    if auth["role"] == "dgbas":
        if write:
            raise HTTPException(status_code=403, detail="主計總處為唯讀權限，無法修改專案")
        return session

    # Owner always has access
    if _is_owner(auth, session):
        return session
    # Same 主管機關: read-only (a correct project password below still allows editing)
    if not write and _same_supervisor(auth, session):
        return session

    # Everyone else needs the project password; projects without one are owner/admin only
    if not session.password_hash:
        raise HTTPException(status_code=403, detail="無權存取此專案")
    pwd = password_header or password_query
    if not pwd:
        raise HTTPException(
            status_code=401,
            detail="Password required",
            headers={"X-Needs-Password": "true"}
        )
    _check_pwd_lockout(session_id)
    if not _verify_password(pwd, session.password_hash):
        _record_pwd_failure(session_id)
        raise HTTPException(status_code=403, detail="Incorrect password")
    _pwd_failures.pop(session_id, None)
    return session


# Per-project / per-key failed-password tracking.
# Note: in-memory, per-process; resets on restart — fine for a single uvicorn worker.
PWD_MAX_FAILURES = 10
PWD_LOCKOUT_SECONDS = 15 * 60
_pwd_failures: dict[str, list] = {}   # key → [failure datetimes]


def _check_pwd_lockout(key: str):
    cutoff = datetime.now() - timedelta(seconds=PWD_LOCKOUT_SECONDS)
    recent = [t for t in _pwd_failures.get(key, []) if t > cutoff]
    if recent:
        _pwd_failures[key] = recent
    else:
        _pwd_failures.pop(key, None)
    if len(recent) >= PWD_MAX_FAILURES:
        raise HTTPException(status_code=429, detail="密碼錯誤次數過多，請稍後再試")


def _record_pwd_failure(key: str):
    _pwd_failures.setdefault(key, []).append(datetime.now())


class SaveRequest(BaseModel):
    """Request to save edited data."""
    data: list[list[dict]]
    name: Optional[str] = None
    fund_col: Optional[int] = None


class TemplateData(BaseModel):
    """Template data for creating a new budget from existing data."""
    name: str
    data: list[list[dict]]
    metadata: Optional[dict] = None
    supervisor_name: Optional[str] = ""
    creator_email: Optional[str] = ""


# ── Persistence ──────────────────────────────────────────
PERSIST_FILES = {
    "publish_store": DATA_DIR / "publish_store.json",
    "published_forms": DATA_DIR / "published_forms.json",
    "response_store": DATA_DIR / "response_store.json",
    "sessions_index": DATA_DIR / "sessions_index.json",
}
_sessions_loaded_ok = True


def _load_persist():
    global _sessions_loaded_ok
    _sessions_loaded_ok = True
    for key, path in PERSIST_FILES.items():
        if path.exists():
            try:
                data = json.loads(path.read_text(encoding='utf-8'))
                if key == "publish_store":
                    publish_store.update(data)
                elif key == "published_forms":
                    published_forms.update(data)
                elif key == "response_store":
                    response_store.update(data)
                elif key == "sessions_index":
                    for sid in data:
                        sp = DATA_DIR / f"session_{sid}.json"
                        if sp.exists():
                            try:
                                sd = json.loads(sp.read_text(encoding='utf-8'))
                                sessions[sid] = SessionData(**sd)
                            except Exception as e:
                                logger.warning("Failed to load session %s: %s", sid, e)
                                _sessions_loaded_ok = False
            except Exception as e:
                logger.warning("Failed to load persist file %s: %s", path, e)
                if key == "sessions_index":
                    _sessions_loaded_ok = False

def _save_persist(key):
    d = {"publish_store": publish_store, "published_forms": published_forms,
         "response_store": response_store}[key]
    atomic_write_text(PERSIST_FILES[key], json.dumps(d, ensure_ascii=False, indent=2), encoding='utf-8')

def _save_session(sid):
    if sid in sessions:
        atomic_write_text(DATA_DIR / f"session_{sid}.json",
            sessions[sid].model_dump_json(indent=2), encoding='utf-8')
    idx = sorted(sessions.keys())
    atomic_write_text(PERSIST_FILES["sessions_index"],
        json.dumps(idx, ensure_ascii=False), encoding='utf-8')

def _cleanup_orphan_uploads():
    """Remove leftover temp files and uploads whose session no longer exists."""
    # Never delete session uploads if sessions_index failed to load
    can_clean_sessions = _sessions_loaded_ok and not (
        not sessions and any(DATA_DIR.glob("session_*.json"))
    )
    for f in UPLOAD_DIR.glob("*"):
        if f.name == ".gitkeep" or not f.is_file():
            continue
        # temp_ files are transient parse artifacts; never tied to a live session
        if f.name.startswith("temp_"):
            f.unlink(missing_ok=True)
            continue
        if not can_clean_sessions:
            continue
        session_prefix = f.name.split("_", 1)[0]
        if session_prefix not in sessions:
            f.unlink(missing_ok=True)


def _new_id(existing=None) -> str:
    """Generate a collision-free 8-char hex ID."""
    existing = existing or ()
    for _ in range(32):
        cid = str(uuid.uuid4())[:8]
        if cid not in existing:
            return cid
    return uuid.uuid4().hex[:12]


_load_persist()
_load_admin_tokens()
_load_users()
_load_user_tokens()
_cleanup_orphan_uploads()


# ── Authentication & User Management Endpoints ───────────

class AdminLoginRequest(BaseModel):
    password: str


class LoginRequest(BaseModel):
    email: str
    password: str


EMAIL_RE = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")


class CreateUserRequest(BaseModel):
    email: str
    password: str
    supervisor_domain: Optional[str] = ""   # registry domain: enterprise | special
    supervisor_code: Optional[str] = ""      # 主管機關編號
    agency_name: Optional[str] = ""          # 機關名稱


class UpdateUserProfileRequest(BaseModel):
    supervisor_domain: Optional[str] = ""
    supervisor_code: Optional[str] = ""
    agency_name: Optional[str] = ""
    email: Optional[str] = None
    password: Optional[str] = None


@app.post("/api/admin/login")
@limiter.limit("5/minute")
async def admin_login(request: Request, payload: AdminLoginRequest):
    """Authenticate as admin. Returns a session token (Backward compatibility)."""
    request.state.audit_email = "admin"
    if not hmac.compare_digest(payload.password.encode("utf-8"), ADMIN_PASSWORD.encode("utf-8")):
        raise HTTPException(status_code=403, detail="管理員密碼錯誤")
    request.state.audit_role = "admin"
    token = _generate_admin_token()
    return {
        "success": True,
        "token": token,
        "expires_in_hours": ADMIN_TOKEN_EXPIRY_HOURS
    }


@app.get("/api/admin/verify")
async def admin_verify(
    x_admin_token: Optional[str] = Header(None, alias="X-Admin-Token")
):
    """Check if current admin token is valid (Backward compatibility)."""
    valid = _validate_admin_token(x_admin_token or "")
    return {"authenticated": valid, "admin_required": True}


@app.post("/api/admin/logout")
async def admin_logout(
    x_admin_token: Optional[str] = Header(None, alias="X-Admin-Token")
):
    """Invalidate an admin token (Backward compatibility)."""
    if x_admin_token:
        tkey = _token_key(x_admin_token)
        if tkey in admin_tokens:
            del admin_tokens[tkey]
            _save_admin_tokens()
    return {"success": True}


@app.post("/api/auth/login")
@limiter.limit("5/minute")
async def auth_login(request: Request, payload: LoginRequest):
    """Unified login for admin and users."""
    email = payload.email.strip()
    password = payload.password
    email_lower = email.lower()
    request.state.audit_email = email_lower or "admin"

    is_admin = False
    if hmac.compare_digest(password.encode("utf-8"), ADMIN_PASSWORD.encode("utf-8")):
        if not email or email_lower == "admin":
            is_admin = True

    if is_admin:
        request.state.audit_role = "admin"
        token = _generate_admin_token()
        return {
            "success": True,
            "role": "admin",
            "token": token,
            "expires_in_hours": ADMIN_TOKEN_EXPIRY_HOURS
        }

    # Check regular user (always execute bcrypt to prevent email enumeration timing oracle)
    user_info = users.get(email_lower)
    stored_hash = user_info["password_hash"] if user_info else _DUMMY_BCRYPT_HASH
    verified = await run_in_threadpool(_verify_password, password, stored_hash)
    if user_info and verified and email_lower in users:
        # Transparently upgrade legacy SHA-256 hashes to bcrypt
        if not (stored_hash.startswith("$2b$") or stored_hash.startswith("$2a$")) and \
           len(password.encode("utf-8")) <= MAX_PASSWORD_BYTES:
            new_hash = await run_in_threadpool(_hash_password, password)
            if email_lower in users:
                users[email_lower]["password_hash"] = new_hash
                _save_users()
        raw_token = secrets.token_hex(24)
        expiry = datetime.now() + timedelta(hours=ADMIN_TOKEN_EXPIRY_HOURS)
        user_tokens[_token_key(raw_token)] = {"email": email_lower, "expiry": expiry}
        _save_user_tokens()
        role = "dgbas" if users[email_lower].get("role") == "dgbas" else "user"
        request.state.audit_role = role
        return {
            "success": True,
            "role": role,
            "email": email_lower,
            "token": raw_token,
            "expires_in_hours": ADMIN_TOKEN_EXPIRY_HOURS
        }

    raise HTTPException(status_code=403, detail="帳號或密碼錯誤")


@app.get("/api/auth/verify")
async def auth_verify(
    x_admin_token: Optional[str] = Header(None, alias="X-Admin-Token")
):
    """Check token status and return role + email."""
    auth = get_current_auth_optional(x_admin_token)
    if auth["role"] == "guest":
        return {"authenticated": False, "role": "guest", "admin_required": True}

    return {
        "authenticated": True,
        "role": auth["role"],
        "email": auth.get("email"),
        "admin_required": True
    }


@app.post("/api/auth/logout")
async def auth_logout(
    x_admin_token: Optional[str] = Header(None, alias="X-Admin-Token")
):
    """Invalidate any token (admin or user)."""
    if x_admin_token:
        tkey = _token_key(x_admin_token)
        if tkey in admin_tokens:
            del admin_tokens[tkey]
            _save_admin_tokens()
        elif tkey in user_tokens:
            del user_tokens[tkey]
            _save_user_tokens()
    return {"success": True}


class ChangePasswordRequest(BaseModel):
    old_password: str
    new_password: str


@app.put("/api/auth/change-password")
@limiter.limit("5/minute")
async def change_password(
    request: Request,
    payload: ChangePasswordRequest,
    x_admin_token: Optional[str] = Header(None, alias="X-Admin-Token")
):
    """Let an authenticated user change their own password."""
    auth = get_current_auth_optional(x_admin_token)
    if auth["role"] not in ("user", "dgbas") or not auth["email"]:
        raise HTTPException(status_code=403, detail="Only regular users can change password here")
    email = auth["email"]
    if email not in users:
        raise HTTPException(status_code=404, detail="User not found")
    if not payload.new_password:
        raise HTTPException(status_code=400, detail="新密碼不可為空")
    _validate_password_bytes(payload.new_password)
    if not await run_in_threadpool(_verify_password, payload.old_password, users[email]["password_hash"]):
        raise HTTPException(status_code=403, detail="舊密碼錯誤")
    new_hash = await run_in_threadpool(_hash_password, payload.new_password)
    async with _state_lock:
        if email not in users:
            raise HTTPException(status_code=404, detail="User not found")
        users[email]["password_hash"] = new_hash
        _save_users()
        # Revoke all other active sessions for this user
        _revoke_user_tokens(email, keep_token=x_admin_token)
    return {"success": True}


# User maintenance endpoints (Admin or 主計總處)
@app.get("/api/admin/users")
async def list_users(auth=Depends(check_admin_or_dgbas)):
    """List all registered users. Admin or 主計總處."""
    return {
        "users": [
            {
                "email": email,
                "created_at": info.get("created_at", ""),
                "supervisor": info.get("supervisor"),
                "agency_name": info.get("agency_name", ""),
                "role": info.get("role", "")
            }
            for email, info in users.items()
        ]
    }


@app.post("/api/admin/users")
async def create_user(payload: CreateUserRequest, auth=Depends(check_admin_or_dgbas)):
    """Create a new user (always a regular publishing user). Admin or 主計總處."""
    email = payload.email.strip().lower()
    if not email:
        raise HTTPException(status_code=400, detail="Email cannot be empty")

    if not EMAIL_RE.fullmatch(email):
        raise HTTPException(status_code=400, detail="Invalid email address")
    if not payload.password:
        raise HTTPException(status_code=400, detail="密碼不可為空")
    _validate_password_bytes(payload.password)

    if email in users:
        raise HTTPException(status_code=400, detail="User already exists")
    if auth["role"] == "dgbas" and any((s.email or "").strip().lower() == email for s in sessions.values()):
        raise HTTPException(status_code=403, detail="此 Email 已有既有專案歸屬，主計總處無法建立同名帳號")

    sup = _resolve_supervisor(payload.supervisor_domain, payload.supervisor_code)
    pwd_hash = await run_in_threadpool(_hash_password, payload.password)
    async with _state_lock:
        if email in users:   # re-check: another request may have created it while hashing
            raise HTTPException(status_code=400, detail="User already exists")
        users[email] = {
            "password_hash": pwd_hash,
            "created_at": datetime.now().isoformat(),
            "supervisor": sup,
            "agency_name": (payload.agency_name or "").strip()
        }
        _save_users()
    return {"success": True, "message": f"User {email} created successfully"}


@app.put("/api/admin/users/{email}/profile")
async def set_user_profile(email: str, payload: UpdateUserProfileRequest, auth=Depends(check_admin_or_dgbas)):
    """Update a user's 主管機關 and 機關名稱. Admin or 主計總處."""
    email = email.strip().lower()
    if email not in users:
        raise HTTPException(status_code=404, detail="User not found")
    _guard_dgbas_target(auth, email)
    sup = _resolve_supervisor(payload.supervisor_domain, payload.supervisor_code)
    async with _state_lock:
        if email not in users:
            raise HTTPException(status_code=404, detail="User not found")
        users[email]["supervisor"] = sup
        users[email]["agency_name"] = (payload.agency_name or "").strip()
        _save_users()
    return {"success": True, "supervisor": users[email]["supervisor"], "agency_name": users[email]["agency_name"]}


@app.delete("/api/admin/users/{email}")
async def delete_user(email: str, auth=Depends(check_admin_or_dgbas)):
    """Delete a user. Admin or 主計總處 (主計總處 cannot delete other 主計總處 or users owning projects)."""
    email = email.strip().lower()
    if email not in users:
        raise HTTPException(status_code=404, detail="User not found")
    _guard_dgbas_target(auth, email)
    if auth["role"] == "dgbas" and any((s.email or "").strip().lower() == email for s in sessions.values()):
        raise HTTPException(status_code=403, detail="該使用者名下尚有專案，主計總處無法刪除")

    async with _state_lock:
        if email not in users:
            raise HTTPException(status_code=404, detail="User not found")
        del users[email]
        _save_users()
        _revoke_user_tokens(email)

    return {"success": True, "message": f"User {email} deleted successfully"}


class SetRoleRequest(BaseModel):
    role: str = ""   # "dgbas" (主計總處) or "" (regular user)


@app.put("/api/admin/users/{email}/role")
async def set_user_role(email: str, payload: SetRoleRequest, _admin=Depends(check_admin)):
    """Grant or revoke the 主計總處 (dgbas) role. Admin only — guards against escalation."""
    email = email.strip().lower()
    if email not in users:
        raise HTTPException(status_code=404, detail="User not found")
    role = (payload.role or "").strip()
    if role not in ("", "dgbas"):
        raise HTTPException(status_code=400, detail="Invalid role")
    async with _state_lock:
        if role:
            users[email]["role"] = role
        else:
            users[email].pop("role", None)
        _save_users()
        # Revoke existing tokens so the new role takes effect on next login
        _revoke_user_tokens(email)
    return {"success": True, "role": role}


@app.get("/api/admin/audit-log")
async def get_audit_log(
    limit: int = 500,
    email: str = "",
    action: str = "",
    auth=Depends(check_admin_or_dgbas)
):
    """Return recent audit-log entries (newest first). Admin or 主計總處."""
    limit = max(1, min(limit, 2000))
    entries = await run_in_threadpool(_read_audit, limit, email, action)
    return {"entries": entries}


# ── Template locking (fixed columns, variable rows) ──────
def _template(session):
    return session.current_data or session.original_json or []


def _tcell(tpl, r, c):
    row = tpl[r] if 0 <= r < len(tpl) else None
    cell = row[c] if row and 0 <= c < len(row) else None
    return cell if isinstance(cell, dict) else None


def _is_locked(tcell):
    """Respondents may only fill template cells that are empty and not computed."""
    if tcell is None:
        return False
    return bool(tcell.get("_locked") or tcell.get("_formula") or tcell.get("_skip")
                or str(tcell.get("value") or "").strip())


def _enforce_template_locks(tpl, data):
    """Restore locked template cells (header row, prefilled labels/values) in a submission.

    Ensures respondents cannot drop locked template rows or tamper with locked cells.
    Formula cells keep the client's computed value; rows beyond the template are untouched.
    """
    if not tpl or not data:
        return data
    data[0] = [dict(c) if isinstance(c, dict) else {"value": str(c or "")} for c in (tpl[0] or [])]
    # Prevent respondents from silently dropping template rows
    while len(data) < len(tpl):
        r_idx = len(data)
        data.append([
            {"value": c.get("value", "") if (isinstance(c, dict) and _is_locked(c) and not c.get("_formula")) else ""}
            for c in (tpl[r_idx] or [])
        ])
    for r in range(1, len(tpl)):
        for c, tcell in enumerate(tpl[r] or []):
            if not isinstance(tcell, dict) or tcell.get("_formula") or not _is_locked(tcell):
                continue
            while len(data[r]) <= c:
                data[r].append({"value": ""})
            cur = data[r][c] if isinstance(data[r][c], dict) else {}
            data[r][c] = {**cur, "value": tcell.get("value", "")}
    return data


def _detect_fund_col(rows) -> int:
    """Guess which column holds the 基金名稱: header keyword first, else most registry hits, else 0."""
    if not rows:
        return 0
    def val(cell):
        return str(cell.get("value") or "").strip() if isinstance(cell, dict) else ""
    header = [val(c) for c in rows[0]]
    # ponytail: "單位" deliberately not a keyword — it usually means 計量單位, not 機關
    for kw in ("基金", "機關"):
        for i, h in enumerate(header):
            if kw in h:
                return i
    width = max((len(r) for r in rows), default=0)
    hits = [sum(1 for r in rows[1:] if c < len(r) and registry.match_fund(val(r[c]))) for c in range(width)]
    return max(range(width), key=lambda c: (hits[c], -c)) if hits and max(hits) > 0 else 0


def _row_filled(tpl, r, row, fund_col):
    """True when the respondent entered something in this row (not just the prefilled template)."""
    for c, cell in enumerate(row):
        if c == fund_col or not isinstance(cell, dict) or not str(cell.get("value") or "").strip():
            continue
        if r >= len(tpl) or not _is_locked(_tcell(tpl, r, c)):
            return True
    return False


# ── Fund / supervising-authority registry ────────────────
_active_funds_cache = None

def _load_active_funds():
    global _active_funds_cache
    if _active_funds_cache is None:
        p = Path(__file__).parent / "active_funds.json"
        if p.exists():
            _active_funds_cache = json.loads(p.read_text(encoding="utf-8"))
        else:
            _active_funds_cache = {}
    return _active_funds_cache


def _resolve_supervisor(domain, code):
    """Build a supervisor record {domain, code, name} from the registry, or None if cleared.

    Raises 400 if non-empty domain/code does not exist in the registry.
    """
    domain = (domain or "").strip()
    code = (code or "").strip()
    if not domain and not code:
        return None
    if not domain or not code:
        raise HTTPException(status_code=400, detail="主管機關類別與代碼必須同時指定")
    dd = registry.get_registry().get("domains", {}).get(domain)
    if not dd:
        raise HTTPException(status_code=400, detail="無效的主管機關類別")
    name = dd.get("supervisors", {}).get(code)
    if not name:
        raise HTTPException(status_code=400, detail="無效的主管機關代碼")
    return {"domain": domain, "code": code, "name": name}


@app.get("/api/registry")
async def get_registry_api():
    """Return the full fund/supervisor registry (official names, codes, aliases)."""
    return registry.get_registry()


def _flatten_fund_names(af):
    """Flatten active funds (both domains use {name, children} objects) to a set of names."""
    names = set()
    for dom in ("enterprise", "special"):
        for entry in af.get(dom, {}).get("funds", []):
            if isinstance(entry, str):
                names.add(entry)
            elif isinstance(entry, dict):
                names.add(entry["name"])
                for child in entry.get("children", []):
                    names.add(child)
    return names


@app.get("/api/fund-names")
async def fund_names_api():
    """Return a flat list of active fund names + aliases for autocomplete."""
    af = _load_active_funds()
    names = _flatten_fund_names(af)
    for alias in af.get("aliasMap", {}):
        names.add(alias)
    return {"names": sorted(names)}


@app.get("/api/supervisors")
async def list_supervisors_api():
    """Flat list of supervising authorities (主管機關) across both domains."""
    return {"supervisors": registry.list_supervisors()}


class SupervisorPayload(BaseModel):
    domain: str
    code: str
    name: str


@app.put("/api/admin/supervisors")
async def upsert_supervisor_api(payload: SupervisorPayload, _admin=Depends(check_admin)):
    try:
        registry.upsert_supervisor(payload.domain, payload.code.strip(), payload.name.strip())
    except (KeyError, ValueError) as e:
        raise HTTPException(status_code=400, detail=str(e))
    return {"success": True}


@app.delete("/api/admin/supervisors/{domain}/{code}")
async def delete_supervisor_api(domain: str, code: str, _admin=Depends(check_admin)):
    ref_funds = registry.supervisor_referenced_by_funds(domain, code)
    ref_users = [
        em for em, info in users.items()
        if (info.get("supervisor") or {}).get("domain") == domain
        and (info.get("supervisor") or {}).get("code") == code
    ]
    if ref_funds or ref_users:
        raise HTTPException(
            status_code=409,
            detail=f"仍有 {len(ref_funds)} 個基金與 {len(ref_users)} 位使用者參照此主管機關，無法刪除"
        )
    try:
        registry.delete_supervisor(domain, code)
    except KeyError as e:
        raise HTTPException(status_code=404, detail=str(e))
    return {"success": True}


@app.get("/api/consolidate")
async def consolidate(auth=Depends(check_admin_or_supervisor)):
    """Cross-project consolidation grouped 主管機關 → 機關 → 基金.

    Admin sees all funds; 主管機關 users see only funds belonging to their authority.
    """
    UNSET = ("zzz", "（未設定主管機關）")
    groups = {}   # (sup_code, sup_name) -> { agency -> { (fund_code, fund_name) -> node } }

    for sid, session in sessions.items():
        responses = response_store.get(sid, [])
        if not responses:
            continue
        owner = (session.email or "").strip().lower()
        uinfo = users.get(owner, {})
        sup = uinfo.get("supervisor") or {}
        sup_code = sup.get("code") or ""
        sup_key = (sup_code, sup.get("name") or "") if sup_code else UNSET
        agency = uinfo.get("agency_name") or session.email or "（未指定機關）"
        fund_col = session.fund_col or 0
        tpl = _template(session)

        for r in responses:
            rdata = r.get("data", []) or []
            header = [c.get("value", "") if isinstance(c, dict) else "" for c in (rdata[0] if rdata else [])]
            for ri in range(1, len(rdata)):
                row = rdata[ri] or []
                if not _row_filled(tpl, ri, row, fund_col):
                    continue
                cell = row[fund_col] if 0 <= fund_col < len(row) else None
                fund_raw = str(cell.get("value") or "").strip() if isinstance(cell, dict) else ""
                if not fund_raw:
                    continue
                m = registry.match_fund(fund_raw)
                if auth.get("supervisor") is not None:
                    if not m or (m["domain"], m["supervisor"]) != auth["supervisor"]:
                        continue
                fund_code = m["code"] if m else ""
                fund_name = m["name"] if m else fund_raw
                entry = {
                    "session_id": sid, "session_name": session.name,
                    "respondent": r.get("respondent", ""), "email": r.get("email", ""),
                    "submitted_at": r.get("submitted_at", ""),
                    "header": header,
                    "values": [c.get("value", "") if isinstance(c, dict) else "" for c in row],
                    "fund_raw": fund_raw,
                }
                fk = (fund_code or "zzz", fund_name)
                node = groups.setdefault(sup_key, {}).setdefault(agency, {}).setdefault(
                    fk, {"fund_code": fund_code, "fund_name": fund_name,
                         "matched": bool(m), "rows": []})
                node["rows"].append(entry)

    out_groups = []
    for sup_key in sorted(groups.keys(), key=lambda k: k[0]):
        agencies = []
        for agency in sorted(groups[sup_key].keys()):
            funds = [groups[sup_key][agency][fk] for fk in sorted(groups[sup_key][agency].keys())]
            agencies.append({"agency": agency, "funds": funds})
        out_groups.append({
            "supervisor_code": "" if sup_key[0] == "zzz" else sup_key[0],
            "supervisor_name": sup_key[1],
            "agencies": agencies,
        })
    total_rows = sum(len(f["rows"]) for g in out_groups for a in g["agencies"] for f in a["funds"])
    return {"groups": out_groups, "total_rows": total_rows}


@app.get("/api/active-funds")
async def get_active_funds_api(_admin=Depends(check_admin)):
    """Return the active funds config. Admin only."""
    return _load_active_funds()


def _validate_active_funds_payload(payload):
    if not isinstance(payload, dict):
        raise HTTPException(status_code=400, detail="active_funds 必須為 JSON 物件")
    if "aliasMap" in payload:
        am = payload["aliasMap"]
        if not isinstance(am, dict) or not all(isinstance(k, str) and isinstance(v, str) for k, v in am.items()):
            raise HTTPException(status_code=400, detail="aliasMap 格式錯誤")
    for dom in ("enterprise", "special"):
        if dom not in payload:
            continue
        dd = payload[dom]
        if not isinstance(dd, dict) or not isinstance(dd.get("funds", []), list):
            raise HTTPException(status_code=400, detail=f"{dom}.funds 格式錯誤")
        for entry in dd.get("funds", []):
            if isinstance(entry, str):
                continue
            if isinstance(entry, dict) and isinstance(entry.get("name"), str):
                kids = entry.get("children", [])
                if isinstance(kids, list) and all(isinstance(k, str) for k in kids):
                    continue
            raise HTTPException(status_code=400, detail=f"{dom}.funds 項目格式錯誤")


@app.post("/api/active-funds")
async def save_active_funds_api(request: Request, _admin=Depends(check_admin)):
    """Save updated active funds config. Admin only."""
    global _active_funds_cache
    try:
        payload = await request.json()
    except Exception:
        raise HTTPException(status_code=400, detail="Invalid JSON body")
    _validate_active_funds_payload(payload)
    p = Path(__file__).parent / "active_funds.json"
    atomic_write_text(p, json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    _active_funds_cache = payload
    return {"success": True}


@app.get("/api/fund-coverage")
async def fund_coverage_api(auth=Depends(check_admin_or_supervisor)):
    """Compare uploaded response fund names against active funds list (scoped by authority)."""
    af = _load_active_funds()
    alias_map = af.get("aliasMap", {})

    uploaded = set()
    for sid, session in sessions.items():
        responses = response_store.get(sid, [])
        fund_col = session.fund_col or 0
        tpl = _template(session)
        for r in responses:
            rdata = r.get("data", []) or []
            for ri in range(1, len(rdata)):
                row = rdata[ri] or []
                if not _row_filled(tpl, ri, row, fund_col):
                    continue
                cell = row[fund_col] if 0 <= fund_col < len(row) else None
                raw = str(cell.get("value") or "").strip() if isinstance(cell, dict) else ""
                if not raw:
                    continue
                canonical = alias_map.get(raw)
                if canonical:
                    uploaded.add(canonical)
                m = registry.match_fund(raw)
                uploaded.add(m["name"] if m else raw)

    result = {}
    for dom in ("enterprise", "special"):
        dd = af.get(dom, {})
        if auth["supervisor"] and auth["supervisor"][0] != dom:
            continue
        dom_funds = []
        total = 0
        covered = 0
        for entry in dd.get("funds", []):
            parent_in_scope = True
            # 主管機關 users only see their own funds (a parent stays if any child is theirs)
            if auth["supervisor"]:
                if isinstance(entry, str):
                    if not _fund_in_scope(auth, entry):
                        continue
                elif isinstance(entry, dict):
                    kids = [k for k in entry.get("children", []) if _fund_in_scope(auth, k)]
                    parent_in_scope = _fund_in_scope(auth, entry["name"])
                    if not kids and not parent_in_scope:
                        continue
                    entry = {**entry, "children": kids}
            if isinstance(entry, str):
                dom_funds.append({"name": entry, "uploaded": entry in uploaded})
                total += 1
                if entry in uploaded:
                    covered += 1
            elif isinstance(entry, dict):
                parent_name = entry["name"]
                children = entry.get("children", [])
                kids = [{"name": c, "uploaded": c in uploaded} for c in children]
                parent_uploaded = (parent_name in uploaded) if parent_in_scope else False
                dom_funds.append({"name": parent_name, "uploaded": parent_uploaded, "children": kids})
                if parent_in_scope:
                    total += 1
                    if parent_uploaded:
                        covered += 1
                total += len(kids)
                covered += sum(1 for k in kids if k["uploaded"])
        result[dom] = {
            "label": dd.get("label", dom),
            "total": total,
            "covered": covered,
            "funds": dom_funds,
        }
    return result


_GA_BLOCK_RE = re.compile(
    r"<!--\s*Google tag \(gtag\.js\)\s*-->.*?</script>\s*<script>.*?</script>",
    re.DOTALL,
)


def _serve_frontend(head_script: str, head_style: str, *, strip_analytics: bool = False):
    frontend_path = Path(__file__).parent.parent / "frontend" / "index.html"
    if not frontend_path.exists():
        return None
    html_text = frontend_path.read_text(encoding='utf-8')
    if strip_analytics:
        html_text = _GA_BLOCK_RE.sub("", html_text)
    # Escape "</" only inside the script body, so an injected value can't close the tag early
    body = head_script.removeprefix("<script>").removesuffix("</script>")
    safe_script = "<script>" + body.replace("</", "<\\/") + "</script>"
    html_text = html_text.replace("</head>", f"{safe_script}{head_style}</head>")
    return HTMLResponse(
        content=html_text,
        headers={
            "Cache-Control": "no-cache, no-store, must-revalidate",
            "Pragma": "no-cache",
            "Expires": "0",
        },
    )


@app.get("/")
async def root():
    """Serve the main frontend page (project management)."""
    resp = _serve_frontend(
        '<script>window.LANDING_MODE="projects";window.ADMIN_REQUIRED=true;</script>',
        '<style>#editor{display:none!important}#fill-mode{display:none!important}#fill-banner{display:none!important}</style>',
    )
    return resp if resp is not None else {"message": "Budget Table Editor API", "version": "1.0.0"}


@app.get("/create")
async def create_page():
    """Serve project creation page without listing other projects."""
    resp = _serve_frontend(
        '<script>window.LANDING_MODE="create";window.ADMIN_REQUIRED=true;</script>',
        '<style>#editor{display:none!important}#fill-mode{display:none!important}#fill-banner{display:none!important}</style>',
    )
    return resp if resp is not None else {"message": "Budget Table Editor API", "version": "1.0.0"}


@app.get("/editor/{session_id}")
async def editor_page(session_id: str):
    """Serve editor page for a specific session (GA stripped to protect session URLs & credentials)."""
    if session_id not in sessions:
        raise HTTPException(status_code=404, detail="Session not found")
    resp = _serve_frontend(
        f'<script>window.EDIT_SESSION_ID={json.dumps(session_id)};window.ADMIN_REQUIRED=true;</script>',
        '<style>#projects-section{display:none!important}#fill-mode{display:none!important}#fill-banner{display:none!important}#editor{display:block!important}</style>',
        strip_analytics=True,
    )
    if resp is None:
        raise HTTPException(status_code=404, detail="Page not found")
    return resp


async def _read_upload_bounded(file: UploadFile, max_bytes: int) -> bytes:
    """Stream-read an UploadFile, aborting immediately if size exceeds max_bytes."""
    chunks = []
    total = 0
    while True:
        chunk = await file.read(64 * 1024)
        if not chunk:
            break
        total += len(chunk)
        if total > max_bytes:
            raise HTTPException(
                status_code=413,
                detail=f"File too large. Maximum {max_bytes // (1024*1024)}MB allowed."
            )
        chunks.append(chunk)
    return b"".join(chunks)


def _validate_table_data(data, max_rows=MAX_SUBMIT_ROWS, max_cols=MAX_SUBMIT_COLS, max_cells=MAX_SUBMIT_CELLS):
    """Validate that data is a list[list[dict]] within safe size bounds."""
    if not isinstance(data, list) or len(data) > max_rows:
        raise HTTPException(status_code=400, detail=f"資料格式錯誤或超過最大列數上限（{max_rows}）")
    total_cells = 0
    for row in data:
        if not isinstance(row, list) or len(row) > max_cols:
            raise HTTPException(status_code=400, detail=f"資料列格式錯誤或超過最大欄數上限（{max_cols}）")
        total_cells += len(row)
        if total_cells > max_cells:
            raise HTTPException(status_code=413, detail=f"表格總儲存格數超出上限（{max_cells}）")
        for cell in row:
            if not isinstance(cell, dict):
                raise HTTPException(status_code=400, detail="儲存格必須為物件格式")


@app.post("/api/upload-xlsx")
@limiter.limit("10/minute")
async def upload_xlsx(
    request: Request,
    file: UploadFile = File(...),
    sheet_index: Optional[int] = Form(None),   # None = first visible sheet
    header_row: Optional[int] = Form(None),    # None = auto-detect header
    mode: str = Form("table"),  # 'table' or 'form'
    email: str = Form(""),
    password: str = Form(""),
    name: str = Form(""),
    x_admin_token: Optional[str] = Header(None, alias="X-Admin-Token")
):
    """Upload an XLSX file and convert to HTML table or form (Authenticated)."""
    auth = get_current_auth(x_admin_token)
    if auth["role"] == "dgbas":
        raise HTTPException(status_code=403, detail="主計總處為唯讀權限，無法建立專案")
    if auth["role"] == "user":
        email = auth["email"]
    else:
        email = (email or "").strip().lower()
    if not file.filename or not file.filename.lower().endswith('.xlsx'):
        raise HTTPException(status_code=400, detail="Only .xlsx files are supported")
    if password:
        _validate_password_bytes(password)

    contents = await _read_upload_bounded(file, MAX_UPLOAD_BYTES)

    session_id = _new_id(sessions)
    # Path(...).name strips any directory components from the client filename
    file_path = UPLOAD_DIR / f"{session_id}_{Path(file.filename).name}"

    try:
        file_path.write_bytes(contents)

        # Process the XLSX file in threadpool to avoid blocking the event loop
        result = await run_in_threadpool(process_xlsx, str(file_path), sheet_index, mode, header_row)

        password_hash = ""
        if password:
            password_hash = await run_in_threadpool(_hash_password, password)

        now_iso = datetime.now().isoformat()
        if mode == 'form':
            session = SessionData(
                id=session_id,
                name=name if name else file.filename,
                created_at=now_iso,
                updated_at=now_iso,
                original_html="",
                original_json=[],
                metadata=result['metadata'],
                current_data=[],
                form_data=result.get('form'),
                email=email,
                password_hash=password_hash
            )
            async with _state_lock:
                sessions[session_id] = session
                _save_session(session_id)

            return {
                "success": True,
                "session_id": session_id,
                "form": result.get('form'),
                "metadata": result['metadata']
            }
        else:
            session = SessionData(
                id=session_id,
                name=name if name else file.filename,
                created_at=now_iso,
                updated_at=now_iso,
                original_html=result['html'],
                original_json=result['json'],
                metadata=result['metadata'],
                current_data=result['json'],
                fund_col=_detect_fund_col(result['json']),
                email=email,
                password_hash=password_hash
            )
            async with _state_lock:
                sessions[session_id] = session
                _save_session(session_id)

            return {
                "success": True,
                "session_id": session_id,
                "html": result['html'],
                "json": result['json'],
                "metadata": result['metadata']
            }

    except HTTPException:
        if file_path.exists():
            file_path.unlink(missing_ok=True)
        raise
    except ValueError as e:
        sessions.pop(session_id, None)
        if file_path.exists():
            file_path.unlink(missing_ok=True)
        raise HTTPException(status_code=400, detail=str(e))
    except Exception as e:
        sessions.pop(session_id, None)
        if file_path.exists():
            file_path.unlink(missing_ok=True)
        logger.error("Error processing uploaded file (session %s): %s", session_id, e, exc_info=True)
        raise HTTPException(status_code=500, detail="無法處理此檔案，請確認為有效的 XLSX 檔案")


@app.get("/api/sessions")
async def list_sessions(auth=Depends(get_current_auth)):
    """List active editing sessions. Admin/主計總處 see all; users see own and same-authority projects."""
    if auth["role"] in ("admin", "dgbas"):
        visible_sessions = list(sessions.values())
    elif auth["role"] == "user":
        visible_sessions = [s for s in sessions.values()
                            if _is_owner(auth, s) or _same_supervisor(auth, s)]
    else:
        visible_sessions = []

    return {
        "sessions": [
            {
                "id": s.id,
                "name": s.name,
                "created_at": s.created_at,
                "updated_at": s.updated_at,
                "row_count": s.metadata.get('row_count', 0),
                "col_count": s.metadata.get('col_count', 0),
                "published": s.id in published_forms,
                "share_token": published_forms.get(s.id),
                "response_count": len(response_store.get(s.id, [])),
                "can_edit": auth["role"] == "admin" or _is_owner(auth, s),
            }
            for s in visible_sessions
        ]
    }


@app.get("/api/sessions/{session_id}")
@limiter.limit("10/minute")
async def get_session(
    request: Request,
    session_id: str,
    x_project_password: Optional[str] = Header(None, alias="X-Project-Password"),
    x_admin_token: Optional[str] = Header(None, alias="X-Admin-Token")
):
    """Get session data by ID. Protected by project password or auth."""
    session = check_session_auth(session_id, x_project_password, None, x_admin_token)
    auth = get_current_auth_optional(x_admin_token)
    can_edit = auth["role"] == "admin" or _is_owner(auth, session)
    if not can_edit and auth["role"] != "dgbas" and session.password_hash and x_project_password:
        # Enforce lockout even for same-supervisor callers to prevent password-guessing oracle
        _check_pwd_lockout(session_id)
        if await run_in_threadpool(_verify_password, x_project_password, session.password_hash):
            _pwd_failures.pop(session_id, None)
            can_edit = True
        else:
            _record_pwd_failure(session_id)
    return {
        "id": session.id,
        "name": session.name,
        "can_edit": can_edit,
        "html": session.original_html,
        "json": session.original_json,
        "current_data": session.current_data or session.original_json,
        "metadata": session.metadata,
        "form": session.form_data,
        "fund_col": session.fund_col or 0,
        "created_at": session.created_at,
        "updated_at": session.updated_at
    }


@app.post("/api/sessions/{session_id}/save")
async def save_session(
    session_id: str,
    request: SaveRequest,
    x_project_password: Optional[str] = Header(None, alias="X-Project-Password"),
    x_admin_token: Optional[str] = Header(None, alias="X-Admin-Token")
):
    """Save edited data to session. Protected by project password or auth."""
    session = check_session_auth(session_id, x_project_password, None, x_admin_token, write=True)
    if request.fund_col is not None and request.fund_col < 0:
        raise HTTPException(status_code=400, detail="fund_col must be >= 0")
    _validate_table_data(request.data)
    async with _state_lock:
        if session_id not in sessions:
            raise HTTPException(status_code=404, detail="Session not found")
        session.current_data = request.data
        if request.name:
            session.name = request.name
        if request.fund_col is not None:
            session.fund_col = request.fund_col
        session.updated_at = datetime.now().isoformat()
        _save_session(session_id)

    return {"success": True, "updated_at": session.updated_at}


@app.get("/api/sessions/{session_id}/export/json")
async def export_json(
    session_id: str,
    x_project_password: Optional[str] = Header(None, alias="X-Project-Password"),
    x_admin_token: Optional[str] = Header(None, alias="X-Admin-Token")
):
    """Export session data as JSON file. Protected by project password or auth."""
    session = check_session_auth(session_id, x_project_password, None, x_admin_token)
    data = {
        "session": {
            "id": session.id,
            "name": session.name,
            "created_at": session.created_at,
            "updated_at": session.updated_at
        },
        "metadata": session.metadata,
        "data": session.current_data or session.original_json
    }

    json_str = json.dumps(data, ensure_ascii=False, indent=2)
    filename = f"budget_export_{session.name.replace('.xlsx', '')}_{session_id}.json"
    # RFC 5987 encoding so non-ASCII (e.g. 中文) filenames survive in Content-Disposition
    disposition = f"attachment; filename=\"export_{session_id}.json\"; filename*=UTF-8''{quote(filename)}"
    return Response(
        content=json_str.encode('utf-8'),
        media_type="application/json",
        headers={"Content-Disposition": disposition}
    )


@app.post("/api/sessions/{session_id}/import/json")
async def import_json(
    session_id: str,
    file: UploadFile = File(...),
    x_project_password: Optional[str] = Header(None, alias="X-Project-Password"),
    x_admin_token: Optional[str] = Header(None, alias="X-Admin-Token")
):
    """Import JSON data into session."""
    session = check_session_auth(session_id, x_project_password, None, x_admin_token, write=True)
    try:
        content = await _read_upload_bounded(file, MAX_UPLOAD_BYTES)
        data = json.loads(content.decode('utf-8'))
        if not isinstance(data, dict) or 'data' not in data:
            raise HTTPException(status_code=400, detail="JSON 必須包含 data 欄位")
        _validate_table_data(data['data'])

        async with _state_lock:
            if session_id not in sessions:
                raise HTTPException(status_code=404, detail="Session not found")
            session.current_data = data['data']
            session.updated_at = datetime.now().isoformat()
            _save_session(session_id)

        return {"success": True, "message": "JSON imported successfully"}

    except HTTPException:
        raise
    except (json.JSONDecodeError, UnicodeDecodeError):
        raise HTTPException(status_code=400, detail="Invalid JSON file")
    except Exception as e:
        logger.error("Error importing JSON (session %s): %s", session_id, e, exc_info=True)
        raise HTTPException(status_code=500, detail="匯入 JSON 失敗")


@app.post("/api/sessions/{session_id}/reset")
async def reset_session(
    session_id: str,
    x_project_password: Optional[str] = Header(None, alias="X-Project-Password"),
    x_admin_token: Optional[str] = Header(None, alias="X-Admin-Token")
):
    """Reset session to original data. Protected by project password or auth."""
    session = check_session_auth(session_id, x_project_password, None, x_admin_token, write=True)
    session.current_data = session.original_json

    # Reset form_data to original by re-processing the uploaded file
    if session.form_data:
        files = [f for f in UPLOAD_DIR.glob(f"{session_id}_*") if f.name.lower().endswith(".xlsx")]
        if files:
            try:
                result = await run_in_threadpool(process_xlsx, str(files[0]), None, 'form', None)
                session.form_data = result.get('form')
            except Exception as e:
                logger.warning("Failed to re-process XLSX for reset (session %s): %s", session_id, e)

    session.updated_at = datetime.now().isoformat()
    _save_session(session_id)
    return {"success": True, "message": "Session reset to original data"}


class ReparseRequest(BaseModel):
    sheet_index: Optional[int] = None    # None = first visible sheet
    header_row: Optional[int] = None     # 1-based first header row; None = auto-detect


@app.post("/api/sessions/{session_id}/reparse")
async def reparse_session(
    session_id: str,
    payload: ReparseRequest,
    x_project_password: Optional[str] = Header(None, alias="X-Project-Password"),
    x_admin_token: Optional[str] = Header(None, alias="X-Admin-Token")
):
    """Re-read the uploaded XLSX with another sheet / header row. Replaces the table."""
    session = check_session_auth(session_id, x_project_password, None, x_admin_token, write=True)
    if response_store.get(session_id):
        raise HTTPException(status_code=409, detail="已有填表回應，無法變更工作表或標題列")
    files = [f for f in UPLOAD_DIR.glob(f"{session_id}_*") if f.name.lower().endswith(".xlsx")]
    if not files:
        raise HTTPException(status_code=404, detail="找不到原始 Excel 檔，請重新上傳")
    if payload.header_row is not None and payload.header_row < 1:
        raise HTTPException(status_code=400, detail="header_row must be >= 1")
    if payload.sheet_index is not None and payload.sheet_index < 0:
        raise HTTPException(status_code=400, detail="sheet_index must be >= 0")
    try:
        result = await run_in_threadpool(
            process_xlsx, str(files[0]), payload.sheet_index, 'table', payload.header_row
        )
    except ValueError as e:
        raise HTTPException(status_code=400, detail=str(e))
    except Exception as e:
        logger.error("Reparse failed (session %s): %s", session_id, e, exc_info=True)
        raise HTTPException(status_code=500, detail="無法重新解析此 Excel 檔")
    async with _state_lock:
        if session_id not in sessions:
            raise HTTPException(status_code=404, detail="Session not found")
        if response_store.get(session_id):
            raise HTTPException(status_code=409, detail="已有填表回應，無法變更工作表或標題列")
        session.original_html = result['html']
        session.original_json = result['json']
        session.current_data = result['json']
        session.metadata = result['metadata']
        session.fund_col = _detect_fund_col(result['json'])
        session.updated_at = datetime.now().isoformat()
        _save_session(session_id)
    return {"success": True, "json": result['json'], "metadata": result['metadata'], "fund_col": session.fund_col}


@app.post("/api/sessions/{session_id}/duplicate")
async def duplicate_session(
    session_id: str,
    x_project_password: Optional[str] = Header(None, alias="X-Project-Password"),
    x_admin_token: Optional[str] = Header(None, alias="X-Admin-Token")
):
    """Start a new period from a project: same table/formulas/locks/fund column, no responses, unpublished."""
    src = check_session_auth(session_id, x_project_password, None, x_admin_token, write=True)
    auth = get_current_auth_optional(x_admin_token)
    async with _state_lock:
        new_id = _new_id(sessions)
        now_iso = datetime.now().isoformat()
        copy = src.model_copy(deep=True, update={
            "id": new_id, "name": f"{src.name}（新期）", "created_at": now_iso, "updated_at": now_iso,
            "published_at": None,
            # a collaborator who unlocked with the password becomes owner of the copy
            "email": auth["email"] if auth["role"] == "user" else src.email,
        })
        sessions[new_id] = copy
        _save_session(new_id)
    # keep the original Excel so 重新解析 still works on the copy
    for f in UPLOAD_DIR.glob(f"{session_id}_*"):
        shutil.copyfile(f, UPLOAD_DIR / f"{new_id}_{f.name.removeprefix(session_id + '_')}")
    return {"success": True, "session_id": new_id}


@app.delete("/api/sessions/{session_id}")
async def delete_session(
    session_id: str,
    x_project_password: Optional[str] = Header(None, alias="X-Project-Password"),
    x_admin_token: Optional[str] = Header(None, alias="X-Admin-Token")
):
    """Delete a session and all associated data. Protected by project password or auth."""
    check_session_auth(session_id, x_project_password, None, x_admin_token, write=True)
    async with _state_lock:
        if session_id not in sessions:
            raise HTTPException(status_code=404, detail="Session not found")
        del sessions[session_id]
        _pwd_failures.pop(session_id, None)

        # Clean up session JSON file
        session_file = DATA_DIR / f"session_{session_id}.json"
        session_file.unlink(missing_ok=True)

        # Clean up publish/response stores
        if session_id in published_forms:
            token = published_forms.pop(session_id)
            publish_store.pop(token, None)
            _save_persist("publish_store")
            _save_persist("published_forms")

        if session_id in response_store:
            del response_store[session_id]
            _save_persist("response_store")

        # Clean up uploaded XLSX files
        for f in UPLOAD_DIR.glob(f"{session_id}_*"):
            f.unlink(missing_ok=True)

        _save_session(session_id)  # updates index
    return {"success": True, "message": "Session deleted"}


_TEMPLATE_ID_RE = re.compile(r"^[0-9a-f]{8,12}$")


def _template_path(template_id: str) -> Path:
    """Validate template_id format and enforce containment within TEMPLATE_DIR."""
    if not _TEMPLATE_ID_RE.fullmatch(template_id or ""):
        raise HTTPException(status_code=404, detail="Template not found")
    path = (TEMPLATE_DIR / f"template_{template_id}.json").resolve()
    if not path.is_relative_to(TEMPLATE_DIR.resolve()):
        raise HTTPException(status_code=404, detail="Template not found")
    return path


@app.post("/api/templates/save")
async def save_template(request: TemplateData, _admin=Depends(check_admin)):
    """Save current data as a reusable template. Requires admin auth."""
    _validate_table_data(request.data)
    existing_ids = {f.stem.removeprefix("template_") for f in TEMPLATE_DIR.glob("template_*.json")}
    template_id = _new_id(existing_ids)
    template_path = TEMPLATE_DIR / f"template_{template_id}.json"

    template_data = {
        "id": template_id,
        "name": request.name,
        "created_at": datetime.now().isoformat(),
        "data": request.data,
        "metadata": request.metadata or {},
        "supervisor_name": request.supervisor_name or "",
        "creator_email": request.creator_email or "",
    }

    atomic_write_text(template_path, json.dumps(template_data, ensure_ascii=False, indent=2), encoding='utf-8')

    return {"success": True, "template_id": template_id}


@app.post("/api/templates/save-from-session/{session_id}")
async def save_template_from_session(session_id: str, _admin=Depends(check_admin)):
    """Save an existing project as a reusable template."""
    if session_id not in sessions:
        raise HTTPException(status_code=404, detail="Session not found")
    s = sessions[session_id]
    email = (s.email or "").strip().lower()
    supervisor_name = ""
    if email and email in users:
        sup = users[email].get("supervisor")
        if sup:
            supervisor_name = sup.get("name", "")

    existing_ids = {f.stem.removeprefix("template_") for f in TEMPLATE_DIR.glob("template_*.json")}
    template_id = _new_id(existing_ids)
    template_path = TEMPLATE_DIR / f"template_{template_id}.json"
    tpl = {
        "id": template_id,
        "name": s.name,
        "created_at": datetime.now().isoformat(),
        "data": s.current_data or s.original_json,
        "metadata": s.metadata or {},
        "supervisor_name": supervisor_name,
        "creator_email": email,
    }
    atomic_write_text(template_path, json.dumps(tpl, ensure_ascii=False, indent=2), encoding='utf-8')
    return {"success": True, "template_id": template_id, "name": s.name}


@app.get("/api/templates")
async def list_templates(auth=Depends(check_admin_or_dgbas)):
    """List all saved templates. Admin or 主計總處."""
    templates = []
    for f in TEMPLATE_DIR.glob("template_*.json"):
        try:
            data = json.loads(f.read_text(encoding='utf-8'))
            templates.append({
                "id": data.get('id'),
                "name": data.get('name'),
                "created_at": data.get('created_at'),
                "row_count": len(data.get('data', [])),
                "supervisor_name": data.get('supervisor_name', ''),
                "creator_email": data.get('creator_email', ''),
            })
        except Exception as e:
            logger.warning("Failed to load template %s: %s", f.name, e)
            continue

    return {"templates": templates}


@app.get("/api/templates/{template_id}")
async def get_template(template_id: str, auth=Depends(check_admin_or_dgbas)):
    """Read a single template's full content (read-only). Admin or 主計總處."""
    template_path = _template_path(template_id)
    if not template_path.exists():
        raise HTTPException(status_code=404, detail="Template not found")
    return json.loads(template_path.read_text(encoding='utf-8'))


@app.delete("/api/templates/{template_id}")
async def delete_template(template_id: str, _admin=Depends(check_admin)):
    """Delete a template. Requires admin auth."""
    template_path = _template_path(template_id)
    if not template_path.exists():
        raise HTTPException(status_code=404, detail="Template not found")
    template_path.unlink()
    return {"success": True}


@app.post("/api/templates/{template_id}/load")
async def load_template(template_id: str, _admin=Depends(check_admin)):
    """Load a template and create a new session from it. Requires admin auth."""
    template_path = _template_path(template_id)
    if not template_path.exists():
        raise HTTPException(status_code=404, detail="Template not found")

    template_data = json.loads(template_path.read_text(encoding='utf-8'))

    async with _state_lock:
        session_id = _new_id(sessions)
        now_iso = datetime.now().isoformat()
        session = SessionData(
            id=session_id,
            name=template_data.get('name', 'Untitled'),
            created_at=now_iso,
            updated_at=now_iso,
            original_html="",
            original_json=template_data.get('data', []),
            metadata=template_data.get('metadata', {}),
            current_data=template_data.get('data', [])
        )
        sessions[session_id] = session
        _save_session(session_id)
    return {"success": True, "session_id": session_id}


# ========== Publish / Fill / Responses ==========

class PublishResponse(BaseModel):
    share_token: str
    fill_url: str
    published_at: str
    response_count: int

class SubmitRequest(BaseModel):
    data: list[list[dict]]   # rows of cells; rejects shapes that would crash consolidate/CSV export
    respondent: Optional[str] = ""
    email: Optional[str] = ""
    password: Optional[str] = ""


MAX_EXPORT_SPAN = 200            # max rowspan/colspan per merged cell in /api/export-xlsx
MAX_EXPORT_MERGED_CELLS = 200_000  # total merged area per export request


class ExportXlsxRequest(BaseModel):
    name: str
    data: list


class LoadResponseRequest(BaseModel):
    email: str
    password: str

@app.post("/api/sessions/{session_id}/publish")
async def publish_form(
    session_id: str,
    x_project_password: Optional[str] = Header(None, alias="X-Project-Password"),
    x_admin_token: Optional[str] = Header(None, alias="X-Admin-Token")
):
    """Publish a form for others to fill. Protected by project password or auth."""
    session = check_session_auth(session_id, x_project_password, None, x_admin_token, write=True)

    async with _state_lock:
        if session_id not in sessions:
            raise HTTPException(status_code=404, detail="Session not found")
        if session_id in published_forms:
            token = published_forms[session_id]
            pub_at = session.published_at or session.updated_at or datetime.now().isoformat()
        else:
            # Unguessable share token (≈128-bit) — this token is the only access
            # control for public fill links, so it must resist enumeration.
            token = secrets.token_urlsafe(16)
            pub_at = datetime.now().isoformat()
            session.published_at = pub_at
            publish_store[token] = session_id
            published_forms[session_id] = token
            _save_persist("publish_store")
            _save_persist("published_forms")
            _save_session(session_id)

    return PublishResponse(
        share_token=token,
        fill_url=f"/fill/{token}",
        published_at=pub_at,
        response_count=len(response_store.get(session_id, []))
    )

@app.get("/api/sessions/{session_id}/publish")
async def get_publish_status(
    session_id: str,
    x_project_password: Optional[str] = Header(None, alias="X-Project-Password"),
    x_admin_token: Optional[str] = Header(None, alias="X-Admin-Token")
):
    """Get publish status for a session. Protected by project password or auth."""
    session = check_session_auth(session_id, x_project_password, None, x_admin_token)

    if session_id in published_forms:
        token = published_forms[session_id]
        return PublishResponse(
            share_token=token,
            fill_url=f"/fill/{token}",
            published_at=session.published_at or session.updated_at or datetime.now().isoformat(),
            response_count=len(response_store.get(session_id, []))
        )
    return {"published": False}

@app.delete("/api/sessions/{session_id}/publish")
async def unpublish_form(
    session_id: str,
    x_project_password: Optional[str] = Header(None, alias="X-Project-Password"),
    x_admin_token: Optional[str] = Header(None, alias="X-Admin-Token")
):
    """Unpublish a form. Protected by project password or auth."""
    session = check_session_auth(session_id, x_project_password, None, x_admin_token, write=True)
    async with _state_lock:
        if session_id in published_forms:
            token = published_forms.pop(session_id)
            publish_store.pop(token, None)
            session.published_at = None
            _save_persist("published_forms")
            _save_persist("publish_store")
            _save_session(session_id)
    return {"success": True, "published": False}

@app.get("/fill/{token}")
async def fill_form_page(token: str):
    """Serve fill-mode HTML page (GA stripped so secret share tokens are never sent to GA)."""
    if token not in publish_store:
        raise HTTPException(status_code=404, detail="Form not found or has been unpublished")
    resp = _serve_frontend(
        f'<script>window.FILL_TOKEN={json.dumps(token)};</script>',
        '<style>#projects-section{display:none!important}#editor{display:none!important}#fill-mode{display:block!important}#fill-banner{display:block!important}</style>',
        strip_analytics=True,
    )
    if resp is None:
        raise HTTPException(status_code=404, detail="Page not found")
    return resp

@app.get("/api/fill/{token}/data")
@limiter.limit("30/minute")
async def get_fill_data(token: str, request: Request):
    """Get form data for fill mode."""
    if token not in publish_store:
        raise HTTPException(status_code=404, detail="Form not found or has been unpublished")
    session_id = publish_store[token]
    if session_id not in sessions:
        raise HTTPException(status_code=404, detail="Session not found")
    session = sessions[session_id]
    data = session.current_data or session.original_json
    return {
        "name": session.name,
        "data": data,
        "metadata": session.metadata,
        "fund_col": session.fund_col if session.fund_col is not None else 0
    }

@app.post("/api/fill/{token}/submit")
@limiter.limit("10/minute")
async def submit_fill(token: str, request: Request, payload: SubmitRequest):
    """Submit a filled form response."""
    if token not in publish_store:
        raise HTTPException(status_code=404, detail="Form not found or has been unpublished")
    session_id = publish_store[token]
    if session_id not in sessions:
        raise HTTPException(status_code=404, detail="Session not found")
    _validate_table_data(payload.data)
    if payload.password:
        _validate_password_bytes(payload.password)

    payload.data = _enforce_template_locks(_template(sessions[session_id]), payload.data)

    respondent_email = payload.email.strip().lower() if payload.email else ""
    # Email identifies a record that can be modified later, so it must come with a password;
    # otherwise anyone who knows the Email could overwrite the record (and set a password to lock the owner out)
    if respondent_email and not payload.password:
        raise HTTPException(status_code=400, detail="填寫 Email 時必須設定填表密碼")
    lock_key = f"fill:{session_id}:{respondent_email}" if respondent_email else ""

    # Pre-check existing respondent password before hashing new password
    existing_hash = None
    if respondent_email and session_id in response_store:
        for r in response_store[session_id]:
            if (r.get("email") or "").strip().lower() == respondent_email:
                existing_hash = r.get("password_hash") or ""
                break

    if existing_hash == "":
        # Legacy record submitted without a password: nobody can prove ownership, so it can't be changed online
        raise HTTPException(status_code=403, detail="此 Email 的填表紀錄未設定密碼，無法線上修改，請聯絡承辦人。")
    if existing_hash:
        _check_pwd_lockout(lock_key)
        if not payload.password or not await run_in_threadpool(_verify_password, payload.password, existing_hash):
            _record_pwd_failure(lock_key)
            raise HTTPException(
                status_code=403,
                detail="此 Email 已有填表紀錄。如欲修改，請輸入您當初設定的填表密碼。"
            )
        _pwd_failures.pop(lock_key, None)

    password_hash = ""
    if payload.password and not existing_hash:
        password_hash = await run_in_threadpool(_hash_password, payload.password)

    async with _state_lock:
        # Re-verify form is still published and session still exists after await
        if token not in publish_store or publish_store[token] != session_id or session_id not in sessions:
            raise HTTPException(status_code=404, detail="Form not found or has been unpublished")

        existing_resp = None
        if respondent_email and session_id in response_store:
            for r in response_store[session_id]:
                if (r.get("email") or "").strip().lower() == respondent_email:
                    existing_resp = r
                    break

        if existing_resp:
            if not existing_hash or existing_resp.get("password_hash") != existing_hash:
                # Record appeared or changed while we were hashing; only the verified owner may overwrite
                raise HTTPException(
                    status_code=403,
                    detail="此 Email 已有填表紀錄。如欲修改，請輸入您當初設定的填表密碼。"
                )
            existing_resp["data"] = payload.data
            existing_resp["respondent"] = payload.respondent or ""
            existing_resp["email"] = respondent_email
            existing_resp["modified"] = True
            existing_resp["modified_at"] = datetime.now().isoformat()
            _save_persist("response_store")

            return {
                "success": True,
                "response_id": existing_resp["id"],
                "message": "修正成功",
                "modified": True,
                "submitted_at": existing_resp["modified_at"]
            }

        existing_resp_ids = {r.get("id") for r in response_store.get(session_id, [])}
        resp = {
            "id": _new_id(existing_resp_ids),
            "session_id": session_id,
            "data": payload.data,
            "respondent": payload.respondent or "",
            "email": respondent_email,
            "password_hash": password_hash,
            "submitted_at": datetime.now().isoformat(),
            "modified": False,
            "modified_at": None
        }
        response_store.setdefault(session_id, []).append(resp)
        _save_persist("response_store")

    return {
        "success": True,
        "response_id": resp["id"],
        "modified": False,
        "submitted_at": resp["submitted_at"]
    }


@app.post("/api/fill/{token}/load-response")
@limiter.limit("10/minute")
async def load_filler_response(token: str, request: Request, payload: LoadResponseRequest):
    """Load a previous submission for a filler to modify."""
    if token not in publish_store:
        raise HTTPException(status_code=404, detail="Form not found")
    session_id = publish_store[token]
    email_lower = payload.email.strip().lower()
    lock_key = f"fill:{session_id}:{email_lower}"
    _check_pwd_lockout(lock_key)

    responses = response_store.get(session_id, [])
    for r in responses:
        if (r.get("email") or "").strip().lower() == email_lower:
            if await run_in_threadpool(_verify_password, payload.password, r.get("password_hash", "")):
                _pwd_failures.pop(lock_key, None)
                return {
                    "success": True,
                    "respondent": r.get("respondent", ""),
                    "data": r.get("data", [])
                }
            _record_pwd_failure(lock_key)
            raise HTTPException(status_code=403, detail="Email 或密碼錯誤，無法載入資料")

    # Run dummy bcrypt verify to reduce timing discrepancy on nonexistent emails
    await run_in_threadpool(_verify_password, payload.password, _DUMMY_BCRYPT_HASH)
    _record_pwd_failure(lock_key)
    raise HTTPException(status_code=403, detail="Email 或密碼錯誤，無法載入資料")

@app.get("/api/sessions/{session_id}/responses")
async def list_responses(
    session_id: str,
    full: bool = False,
    x_project_password: Optional[str] = Header(None, alias="X-Project-Password"),
    x_admin_token: Optional[str] = Header(None, alias="X-Admin-Token")
):
    """List all submitted responses for a session. Protected by project password or auth.
    
    Args:
        full: If true, include full response data (avoids N+1 queries).
    """
    session = check_session_auth(session_id, x_project_password, None, x_admin_token)
    responses = response_store.get(session_id, [])
    
    if full:
        return {
            "session_id": session_id,
            "count": len(responses),
            "responses": [
                {k: v for k, v in r.items() if k != "password_hash"}
                for r in responses
            ]
        }
    
    return {
        "session_id": session_id,
        "count": len(responses),
        "responses": [
            {
                "id": r["id"],
                "submitted_at": r["submitted_at"],
                "respondent": r["respondent"],
                "email": r.get("email", ""),
                "modified": r.get("modified", False),
                "modified_at": r.get("modified_at")
            }
            for r in responses
        ]
    }

@app.get("/api/sessions/{session_id}/responses/{response_id}")
async def get_response(
    session_id: str,
    response_id: str,
    x_project_password: Optional[str] = Header(None, alias="X-Project-Password"),
    x_admin_token: Optional[str] = Header(None, alias="X-Admin-Token")
):
    """Get a single response with full data. Protected by project password or auth."""
    session = check_session_auth(session_id, x_project_password, None, x_admin_token)
    responses = response_store.get(session_id, [])
    for r in responses:
        if r["id"] == response_id:
            return {k: v for k, v in r.items() if k != "password_hash"}
    raise HTTPException(status_code=404, detail="Response not found")

@app.delete("/api/sessions/{session_id}/responses/{response_id}")
async def delete_response(
    session_id: str,
    response_id: str,
    x_project_password: Optional[str] = Header(None, alias="X-Project-Password"),
    x_admin_token: Optional[str] = Header(None, alias="X-Admin-Token")
):
    """Delete a single response. Protected by project password or auth."""
    session = check_session_auth(session_id, x_project_password, None, x_admin_token, write=True)
    responses = response_store.get(session_id, [])
    for i, r in enumerate(responses):
        if r["id"] == response_id:
            del response_store[session_id][i]
            _save_persist("response_store")
            return {"success": True, "deleted": response_id}
    raise HTTPException(status_code=404, detail="Response not found")

@app.get("/api/sessions/{session_id}/responses/export/csv")
@app.post("/api/sessions/{session_id}/responses/export/csv")
async def export_responses_csv(
    session_id: str,
    x_project_password: Optional[str] = Header(None, alias="X-Project-Password"),
    x_admin_token: Optional[str] = Header(None, alias="X-Admin-Token")
):
    """Export all responses as CSV. Protected by project password or auth."""
    session = check_session_auth(session_id, x_project_password, None, x_admin_token)
    responses = response_store.get(session_id, [])
    if not responses:
        raise HTTPException(status_code=404, detail="No responses to export")

    # Build CSV: headers from original data row 0, then each response
    sess_data = session.current_data or session.original_json
    headers = [c.get("value", "") if isinstance(c, dict) else "" for c in (sess_data[0] if sess_data else [])]

    def _csv_safe(v):
        # Prevent CSV/formula injection when opened in Excel (including leading whitespace/control chars)
        s = "" if v is None else str(v)
        stripped = s.lstrip(" \t\r\n")
        if s[:1] in ("\t", "\r", "\n") or stripped[:1] in ("=", "+", "-", "@"):
            return "'" + s
        return s

    output = io.StringIO()
    writer = csv.writer(output)
    writer.writerow(["回應時間", "填表人"] + [_csv_safe(h) for h in headers])

    for r in responses:
        row_data = r.get("data", [])
        # 排除 row_data[0]（標題列），匯出所有填寫的數據列
        for ri in range(1, len(row_data)):
            row = row_data[ri]
            vals = [_csv_safe(c.get("value", "") if isinstance(c, dict) else "") for c in row]
            writer.writerow([_csv_safe(r.get("submitted_at", "")), _csv_safe(r.get("respondent", ""))] + vals)

    # Prepend UTF-8 BOM so Excel on Windows displays Chinese characters cleanly
    csv_bytes = ("\ufeff" + output.getvalue()).encode("utf-8")
    return Response(
        content=csv_bytes,
        media_type="text/csv; charset=utf-8",
        headers={"Content-Disposition": f"attachment; filename=responses_{session_id}.csv"}
    )


@app.post("/api/parse-xlsx")
@limiter.limit("10/minute")
async def parse_xlsx_only(
    request: Request,
    file: UploadFile = File(...),
    sheet_index: Optional[int] = Form(None),
    header_row: Optional[int] = Form(None),
    x_admin_token: Optional[str] = Header(None, alias="X-Admin-Token")
):
    """Parse an XLSX file and return raw JSON data without saving any session (Authenticated)."""
    get_current_auth(x_admin_token)
    return await _parse_upload(file, sheet_index, header_row)


def _matches_exported_header(file_path: str, expected_headers: list[str]) -> bool:
    """Return True if file_path's first sheet row 1 matches the collapsed template header."""
    if not expected_headers:
        return False
    import openpyxl
    wb = None
    try:
        wb = openpyxl.load_workbook(file_path, read_only=True, data_only=True)
        if not wb.worksheets:
            return False
        ws = wb.worksheets[0]
        first_row = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), None)
        if not first_row:
            return False
        actual = [str(v).strip() if v is not None else "" for v in first_row[:len(expected_headers)]]
        return len(actual) == len(expected_headers) and actual == expected_headers
    except Exception:
        return False
    finally:
        if wb:
            try:
                wb.close()
            except Exception:
                pass


@app.post("/api/fill/{token}/parse-xlsx")
@limiter.limit("10/minute")
async def fill_parse_xlsx(
    token: str,
    request: Request,
    file: UploadFile = File(...),
):
    """Parse an XLSX for anonymous respondents of a published form (fill-mode 匯入 Excel).

    Uses the project's own sheet/header settings so a filled copy of the template lines up,
    and auto-detects exported single-header workbooks so export → edit → re-import round-trips cleanly.
    """
    session = sessions.get(publish_store.get(token, ""))
    if session is None:
        raise HTTPException(status_code=404, detail="Form not found or has been unpublished")
    meta = session.metadata or {}
    hdr = meta.get("header_rows")
    tpl = _template(session)
    expected_headers = [
        str(c.get("value", "")).strip() if isinstance(c, dict) else ""
        for c in (tpl[0] if tpl else [])
    ]
    return await _parse_upload(
        file,
        meta.get("sheet_index"),
        hdr[0] if hdr else 0,
        expected_headers=expected_headers,
    )


async def _parse_upload(
    file: UploadFile,
    sheet_index: Optional[int],
    header_row: Optional[int] = None,
    *,
    expected_headers: Optional[list[str]] = None,
):
    """Shared by parse-xlsx endpoints: size-check, parse to table JSON, never keep the file."""
    if not file.filename or not file.filename.lower().endswith('.xlsx'):
        raise HTTPException(status_code=400, detail="Only .xlsx files are supported")
    contents = await _read_upload_bounded(file, MAX_UPLOAD_BYTES)

    temp_id = str(uuid.uuid4())[:8]
    temp_path = UPLOAD_DIR / f"temp_{temp_id}_{Path(file.filename).name}"
    try:
        temp_path.write_bytes(contents)

        eff_sheet = sheet_index
        eff_header = header_row
        # Round-trip support: exported XLSX has 1 sheet with combined header on row 1
        if expected_headers and eff_header and eff_header > 1:
            if await run_in_threadpool(_matches_exported_header, str(temp_path), expected_headers):
                eff_sheet = 0
                eff_header = 1

        result = await run_in_threadpool(process_xlsx, str(temp_path), eff_sheet, 'table', eff_header)
        return {
            "success": True,
            "json": result['json'],
            "metadata": result['metadata']
        }
    except ValueError as e:
        raise HTTPException(status_code=400, detail=str(e))
    except Exception as e:
        logger.error("Error parsing XLSX (%s): %s", temp_id, e, exc_info=True)
        raise HTTPException(status_code=500, detail="無法解析此 XLSX 檔案")
    finally:
        if temp_path.exists():
            temp_path.unlink(missing_ok=True)


_PLAIN_NUM_RE = re.compile(r"^[+-]?(?:\d+(?:\.\d+)?|\.\d+)$")


def _xlsx_safe_value(val):
    """Coerce cell value to a safe scalar and neutralize Excel formula injection."""
    if val is None or isinstance(val, (int, float, bool)):
        return val, False
    s = str(val)
    stripped = s.lstrip(" \t\r\n")
    if s[:1] in ("\t", "\r", "\n"):
        return "'" + s, True
    if stripped[:1] in ("=", "+", "-", "@") and not _PLAIN_NUM_RE.fullmatch(stripped):
        return "'" + s, True
    return s, False


def _build_export_xlsx(name: str, rows_data: list) -> bytes:
    """Build XLSX bytes in a worker thread with strict bounds, formula safety, and 2-pass merges."""
    import openpyxl
    from openpyxl.styles import PatternFill, Font, Alignment

    wb = openpyxl.Workbook()
    try:
        default_sheet = wb.active
        wb.remove(default_sheet)

        sheet_title = name.replace(".xlsx", "").replace(".xls", "").strip("' ")[:30]
        for char in ['\\', '/', '?', '*', ':', '[', ']']:
            sheet_title = sheet_title.replace(char, "_")
        sheet_title = sheet_title.strip("'")
        if not sheet_title.strip():
            sheet_title = "Sheet1"

        ws = wb.create_sheet(title=sheet_title)

        merged_budget = MAX_EXPORT_MERGED_CELLS
        pending_merges = []       # [(r1, c1, r2, c2)]
        occupied_merges = set()   # track merged coordinates to skip overlapping ranges
        col_widths: dict[int, int] = {}
        written_cells = 0

        # Pass 1: write values and styles (skip covered _skip cells)
        for row_idx, row in enumerate(rows_data):
            if not isinstance(row, list):
                continue
            for col_idx, c in enumerate(row):
                if not isinstance(c, dict) or c.get('_skip'):
                    continue
                written_cells += 1
                if written_cells > MAX_EXPORT_CELLS:
                    raise ValueError(f"匯出儲存格總數超過上限（{MAX_EXPORT_CELLS}）")

                r_idx = c.get('row') if c.get('row') is not None else (row_idx + 1)
                c_idx = c.get('col') if c.get('col') is not None else (col_idx + 1)
                try:
                    r_idx, c_idx = int(r_idx), int(c_idx)
                except (TypeError, ValueError):
                    continue
                if not (1 <= r_idx <= MAX_EXPORT_ROWS and 1 <= c_idx <= MAX_EXPORT_COLS):
                    continue

                raw_val = c.get('value', '')
                safe_val, force_text = _xlsx_safe_value(raw_val)
                cell = ws.cell(row=r_idx, column=c_idx, value=safe_val)
                if force_text:
                    cell.data_type = 's'

                # Track autofit width incrementally (avoids O(max_row * max_col) ws.columns blowup)
                val_str = str(safe_val or '')
                if val_str:
                    line_lens = [sum(2 if ord(ch) > 256 else 1 for ch in line) for line in val_str.split('\n')]
                    cur_max = max(line_lens) if line_lens else 0
                    if cur_max > col_widths.get(c_idx, 0):
                        col_widths[c_idx] = cur_max

                # Styles
                font_kwargs = {}
                if c.get('bold'):
                    font_kwargs['bold'] = True
                if c.get('italic'):
                    font_kwargs['italic'] = True
                color = c.get('color')
                if isinstance(color, str) and color:
                    hex_color = color.replace('#', '').strip()
                    if re.fullmatch(r'[0-9A-Fa-f]{6}', hex_color):
                        font_kwargs['color'] = "FF" + hex_color.upper()
                    elif re.fullmatch(r'[0-9A-Fa-f]{8}', hex_color):
                        font_kwargs['color'] = hex_color.upper()
                if font_kwargs:
                    cell.font = Font(**font_kwargs)

                bg = c.get('bg')
                if isinstance(bg, str) and bg:
                    hex_bg = bg.replace('#', '').strip()
                    if re.fullmatch(r'[0-9A-Fa-f]{6}', hex_bg):
                        hex_bg = "FF" + hex_bg.upper()
                    elif re.fullmatch(r'[0-9A-Fa-f]{8}', hex_bg):
                        hex_bg = hex_bg.upper()
                    else:
                        hex_bg = None
                    if hex_bg:
                        cell.fill = PatternFill(start_color=hex_bg, end_color=hex_bg, fill_type="solid")

                cell.alignment = Alignment(vertical="center", wrap_text=True)

                # Collect valid, non-overlapping merge ranges for pass 2
                try:
                    rowspan = int(c.get('rowspan') or 1)
                    colspan = int(c.get('colspan') or 1)
                except (TypeError, ValueError):
                    rowspan = colspan = 1
                rowspan = max(1, min(rowspan, MAX_EXPORT_SPAN, MAX_EXPORT_ROWS - r_idx + 1))
                colspan = max(1, min(colspan, MAX_EXPORT_SPAN, MAX_EXPORT_COLS - c_idx + 1))
                if (rowspan > 1 or colspan > 1) and rowspan * colspan <= merged_budget:
                    r2, c2 = r_idx + rowspan - 1, c_idx + colspan - 1
                    coords = [(rr, cc) for rr in range(r_idx, r2 + 1) for cc in range(c_idx, c2 + 1)]
                    if not any(pt in occupied_merges for pt in coords):
                        occupied_merges.update(coords)
                        merged_budget -= rowspan * colspan
                        pending_merges.append((r_idx, c_idx, r2, c2))

        # Pass 2: apply merges after all cell values/styles are written
        for r1, c1, r2, c2 in pending_merges:
            ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)

        # Autofit only populated columns, capped to Excel's 255 char width limit
        for c_idx, max_len in col_widths.items():
            col_letter = openpyxl.utils.get_column_letter(c_idx)
            ws.column_dimensions[col_letter].width = min(max(max_len + 3, 10), 255)

        file_stream = io.BytesIO()
        wb.save(file_stream)
        return file_stream.getvalue()
    finally:
        wb.close()


@app.post("/api/export-xlsx")
@limiter.limit("15/minute")
async def export_xlsx_api(
    request: Request,
    payload: ExportXlsxRequest
):
    """Generate and return an XLSX file from the budget table JSON data.

    Intentionally unauthenticated: anonymous fill-mode users download their
    XLSX backup here. Rate limit + strict coordinate/cell clamps guard against abuse.
    """
    try:
        xlsx_bytes = await run_in_threadpool(_build_export_xlsx, payload.name, payload.data)
        encoded_name = quote(f"{payload.name.replace('.xlsx', '')}.xlsx")
        return Response(
            content=xlsx_bytes,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": f"attachment; filename=\"export.xlsx\"; filename*=UTF-8''{encoded_name}"}
        )
    except ValueError as e:
        raise HTTPException(status_code=400, detail=str(e))
    except Exception as e:
        logger.error("Error generating XLSX: %s", e, exc_info=True)
        raise HTTPException(status_code=500, detail="產生 Excel 檔案失敗")


# Mount static files for frontend assets
frontend_dir = Path(__file__).parent.parent / "frontend"
if frontend_dir.exists():
    app.mount("/static", StaticFiles(directory=str(frontend_dir)), name="static")


if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=7860)