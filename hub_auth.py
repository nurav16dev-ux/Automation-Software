"""Hub sign-in: user accounts, passwords, two-step codes and the activity log.

Everything lives in PostgreSQL (schema app):
  app.hub_users     one row per person: username, role, password hash, 2-step key
  app.hub_sessions  signed-in browsers (only a hash of each session token is kept)
  app.hub_activity  every action taken in the hub: who, what, when, from where

Passwords are stored only as scrypt hashes. Two-step codes are the 6-digit codes
from an authenticator app (Google Authenticator, Microsoft Authenticator, ...),
standard TOTP (RFC 6238), so no SMS or email service is needed.
Passwords, codes, session tokens and uploaded file contents are never logged.
"""
import base64
import hashlib
import hmac
import json
import os
import re
import secrets
import struct
import threading
import time
from datetime import datetime, timezone
from pathlib import Path
from urllib.parse import quote

from psycopg.types.json import Jsonb

from report_database import connect_db

ISSUER = "RupeeBiz Hub"
MAIL_NAME = "RupeeBiz Automation"  # sender name and subject of the sign-in code emails
ROLES = ("employee", "admin")
PASSWORD_STAGE_MINUTES = 10      # time allowed between password and 2-step code
SESSION_HOURS = 12               # signed out after this long WITHOUT using the hub (renewed while you use it)
SESSION_COOKIE_DAYS = 30         # the browser keeps the cookie; the hub decides when the sign-in ends
MAX_FAILED = 5                   # wrong passwords / codes before the account is locked
LOCK_MINUTES = 15
MIN_PASSWORD_LENGTH = 10
FALLBACK_LOG = Path(__file__).resolve().parent / ".runtime" / "activity-fallback.log"

DDL = """
CREATE SCHEMA IF NOT EXISTS app;
CREATE TABLE IF NOT EXISTS app.hub_users (
    id serial PRIMARY KEY,
    username text NOT NULL UNIQUE,
    display_name text,
    role text NOT NULL DEFAULT 'employee' CHECK (role IN ('employee', 'admin')),
    password_hash text NOT NULL,
    totp_secret text,
    totp_enabled boolean NOT NULL DEFAULT false,
    totp_last_step bigint,
    is_active boolean NOT NULL DEFAULT true,
    failed_attempts integer NOT NULL DEFAULT 0,
    locked_until timestamptz,
    created_at timestamptz NOT NULL DEFAULT now(),
    last_login_at timestamptz
);
CREATE TABLE IF NOT EXISTS app.hub_sessions (
    token_hash text PRIMARY KEY,
    user_id integer NOT NULL REFERENCES app.hub_users(id) ON DELETE CASCADE,
    stage text NOT NULL CHECK (stage IN ('password', 'full')),
    created_at timestamptz NOT NULL DEFAULT now(),
    expires_at timestamptz NOT NULL,
    ip text,
    user_agent text,
    revoked_at timestamptz
);
CREATE TABLE IF NOT EXISTS app.hub_activity (
    id bigserial PRIMARY KEY,
    at timestamptz NOT NULL DEFAULT now(),
    user_id integer,
    username text,
    role text,
    action text NOT NULL,
    method text,
    path text,
    status integer,
    duration_ms integer,
    ip text,
    user_agent text,
    details jsonb
);
CREATE INDEX IF NOT EXISTS hub_activity_at_idx ON app.hub_activity (at DESC);
CREATE INDEX IF NOT EXISTS hub_activity_user_idx ON app.hub_activity (username, at DESC);
ALTER TABLE app.hub_users ADD COLUMN IF NOT EXISTS email text;
ALTER TABLE app.hub_sessions ADD COLUMN IF NOT EXISTS code_hash text;
ALTER TABLE app.hub_sessions ADD COLUMN IF NOT EXISTS code_expires_at timestamptz;
ALTER TABLE app.hub_sessions ADD COLUMN IF NOT EXISTS code_sent_at timestamptz;
ALTER TABLE app.hub_sessions ADD COLUMN IF NOT EXISTS last_seen_at timestamptz;
ALTER TABLE app.hub_sessions ADD COLUMN IF NOT EXISTS ended_reason text;
-- One row per sign-in: when it started, when it ended and how, and how many actions it had.
-- In pgAdmin:  SELECT * FROM app.hub_login_history ORDER BY signed_in_at DESC;
CREATE OR REPLACE VIEW app.hub_login_history AS
SELECT u.username, u.display_name, u.role,
       s.created_at AS signed_in_at,
       COALESCE(s.last_seen_at, s.created_at) AS last_active_at,
       CASE WHEN s.revoked_at IS NOT NULL THEN s.revoked_at
            WHEN s.expires_at <= now() THEN COALESCE(s.last_seen_at, s.expires_at) END AS signed_out_at,
       CASE WHEN s.revoked_at IS NOT NULL THEN COALESCE(s.ended_reason, 'Ended by an admin change')
            WHEN s.expires_at <= now() THEN 'Left without signing out (browser closed or timed out)'
            ELSE 'Still signed in' END AS how_it_ended,
       s.ip, s.user_agent,
       (SELECT count(*) FROM app.hub_activity a
         WHERE a.user_id = s.user_id AND a.at >= s.created_at
           AND a.at <= COALESCE(s.revoked_at, LEAST(s.expires_at, now()))) AS actions
FROM app.hub_sessions s JOIN app.hub_users u ON u.id = s.user_id
WHERE s.stage = 'full';
-- Who is signed in right now.
CREATE OR REPLACE VIEW app.hub_signed_in_now AS
SELECT username, display_name, role, signed_in_at, last_active_at, ip
FROM app.hub_login_history WHERE how_it_ended = 'Still signed in';
"""

_schema_ready = False
_schema_lock = threading.Lock()


def ensure_schema():
    global _schema_ready
    if _schema_ready:
        return
    with _schema_lock:
        if not _schema_ready:
            with connect_db() as conn:
                conn.execute(DDL)
                _protect_totp_secrets(conn)
            _schema_ready = True


# ---------------------------------------------------------------- passwords
def hash_password(password: str) -> str:
    salt = secrets.token_bytes(16)
    digest = hashlib.scrypt(password.encode("utf-8"), salt=salt, n=2 ** 14, r=8, p=1, dklen=32)
    return "scrypt$16384$8$1$" + base64.b64encode(salt).decode() + "$" + base64.b64encode(digest).decode()


def verify_password(password: str, stored: str) -> bool:
    try:
        scheme, n, r, p, salt, digest = stored.split("$")
        if scheme != "scrypt":
            return False
        expected = base64.b64decode(digest)
        actual = hashlib.scrypt(password.encode("utf-8"), salt=base64.b64decode(salt),
                                n=int(n), r=int(r), p=int(p), dklen=len(expected))
        return hmac.compare_digest(actual, expected)
    except Exception:
        return False


def password_problem(password: str) -> str | None:
    if len(password) < MIN_PASSWORD_LENGTH:
        return f"Use at least {MIN_PASSWORD_LENGTH} characters."
    if not (re.search(r"[A-Za-z]", password) and re.search(r"\d", password)):
        return "Use both letters and numbers."
    return None


# ---------------------------------------------------------------- two-step codes (TOTP)
def new_totp_secret() -> str:
    return base64.b32encode(secrets.token_bytes(20)).decode().rstrip("=")


def _totp(secret: str, step: int) -> str:
    key = base64.b32decode(secret + "=" * (-len(secret) % 8), casefold=True)
    digest = hmac.new(key, struct.pack(">Q", step), hashlib.sha1).digest()
    offset = digest[-1] & 0x0F
    number = (struct.unpack(">I", digest[offset:offset + 4])[0] & 0x7FFFFFFF) % 1_000_000
    return f"{number:06d}"


def check_totp(secret: str, code: str, last_step: int | None, now: float | None = None) -> int | None:
    """The time step the code belongs to, or None. A code already used is refused."""
    code = re.sub(r"\s+", "", code or "")
    if not re.fullmatch(r"\d{6}", code or "") or not secret:
        return None
    current = int((now if now is not None else time.time()) // 30)
    for step in (current - 1, current, current + 1):
        if hmac.compare_digest(_totp(secret, step), code) and (last_step is None or step > last_step):
            return step
    return None


# ---------------------------------------------------------------- 2-step keys at rest
# totp_secret is kept encrypted ("enc1:..."): a copy of the table alone cannot make codes.
# The encryption key is RUPEEBIZ_HUB_TOTP_KEY in .env if set, otherwise a key file made once
# on this PC (outside the Automation folder, so it is not copied with the code or backups).
TOTP_PREFIX = "enc1:"
TOTP_KEY_FILE = Path(os.environ.get("LOCALAPPDATA") or Path.home()) / "RupeeBiz" / "hub_totp.key"
_fernet = None


class TotpKeyError(Exception):
    pass


def _totp_cipher():
    """The Fernet cipher for 2-step keys, or None if the cryptography package is missing."""
    global _fernet
    if _fernet is not None:
        return _fernet
    try:
        from cryptography.fernet import Fernet
    except ImportError:
        print("Warning: the 'cryptography' package is missing, so 2-step keys are not encrypted. "
              "Restart run.bat to install it.")
        return None
    key = (os.environ.get("RUPEEBIZ_HUB_TOTP_KEY") or "").strip().encode()
    if not key:
        if TOTP_KEY_FILE.is_file():
            key = TOTP_KEY_FILE.read_bytes().strip()
        else:
            key = Fernet.generate_key()
            TOTP_KEY_FILE.parent.mkdir(parents=True, exist_ok=True)
            TOTP_KEY_FILE.write_bytes(key)
    _fernet = Fernet(key)
    return _fernet


def seal_totp_secret(secret):
    if not secret or str(secret).startswith(TOTP_PREFIX):
        return secret
    cipher = _totp_cipher()
    return TOTP_PREFIX + cipher.encrypt(secret.encode()).decode() if cipher else secret


def open_totp_secret(stored):
    """The plain 2-step key. A key saved before encryption (no prefix) is used as it is."""
    if not stored or not str(stored).startswith(TOTP_PREFIX):
        return stored
    cipher = _totp_cipher()
    if cipher is None:
        raise TotpKeyError("The 2-step keys are encrypted but the 'cryptography' package is missing. Restart run.bat.")
    try:
        return cipher.decrypt(stored[len(TOTP_PREFIX):].encode()).decode()
    except Exception as error:
        raise TotpKeyError("This account's 2-step key cannot be read on this PC (the encryption key changed). "
                           "Ask the admin to reset your 2-step sign-in.") from error


def _protect_totp_secrets(conn):
    """At hub start: app mode -> encrypt any plain 2-step keys; email / off -> remove them."""
    if two_step_mode() != "app":
        conn.execute("UPDATE app.hub_users SET totp_secret = NULL, totp_enabled = false, totp_last_step = NULL "
                     "WHERE totp_secret IS NOT NULL OR totp_enabled")
        return
    if _totp_cipher() is None:
        return
    rows = conn.execute("SELECT id, totp_secret FROM app.hub_users WHERE totp_secret IS NOT NULL "
                        "AND totp_secret NOT LIKE %s", (TOTP_PREFIX + "%",)).fetchall()
    for user_id, secret in rows:
        conn.execute("UPDATE app.hub_users SET totp_secret = %s WHERE id = %s", (seal_totp_secret(secret), user_id))


def otpauth_uri(username: str, secret: str) -> str:
    # Short and plain (6 digits / 30 s are the defaults), so the QR code has big, easy-to-scan squares.
    return f"otpauth://totp/RupeeBiz:{quote(username)}?secret={secret}&issuer=RupeeBiz"


# ---------------------------------------------------------------- users
def _user_row(row):
    if not row:
        return None
    keys = ("id", "username", "display_name", "role", "password_hash", "totp_secret", "totp_enabled",
            "totp_last_step", "is_active", "failed_attempts", "locked_until", "email")
    return dict(zip(keys, row))


_USER_COLUMNS = ("id, username, display_name, role, password_hash, totp_secret, totp_enabled, "
                 "totp_last_step, is_active, failed_attempts, locked_until, email")


def get_user(username: str):
    ensure_schema()
    with connect_db() as conn:
        return _user_row(conn.execute(f"SELECT {_USER_COLUMNS} FROM app.hub_users WHERE lower(username) = lower(%s)",
                                      (username.strip(),)).fetchone())


def get_user_by_id(user_id: int):
    ensure_schema()
    with connect_db() as conn:
        return _user_row(conn.execute(f"SELECT {_USER_COLUMNS} FROM app.hub_users WHERE id = %s",
                                      (user_id,)).fetchone())


def list_users():
    ensure_schema()
    with connect_db() as conn:
        return conn.execute("SELECT username, display_name, role, is_active, totp_enabled, last_login_at, "
                            "locked_until, email FROM app.hub_users ORDER BY username").fetchall()


def _clean_email(email: str | None):
    email = (email or "").strip()
    if email and not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", email):
        raise ValueError("That email address does not look right.")
    return email or None


def set_email(username: str, email: str):
    ensure_schema()
    with connect_db() as conn:
        updated = conn.execute("UPDATE app.hub_users SET email = %s WHERE lower(username) = lower(%s)",
                               (_clean_email(email), username.strip())).rowcount
    if not updated:
        raise ValueError("No such user.")


def create_user(username: str, password: str, role: str = "employee", display_name: str | None = None,
                email: str | None = None, active: bool = True):
    username = username.strip()
    if not re.fullmatch(r"[A-Za-z0-9._@-]{3,64}", username):
        raise ValueError("Username: 3-64 letters, numbers, dot, dash, underscore or @.")
    if role not in ROLES:
        raise ValueError("Role must be employee or admin.")
    problem = password_problem(password)
    if problem:
        raise ValueError(problem)
    ensure_schema()
    with connect_db() as conn:
        if conn.execute("SELECT 1 FROM app.hub_users WHERE lower(username) = lower(%s)", (username,)).fetchone():
            raise ValueError("That username is already taken.")
        conn.execute("INSERT INTO app.hub_users (username, display_name, role, password_hash, email, is_active) "
                     "VALUES (%s, %s, %s, %s, %s, %s)",
                     (username, display_name or username, role, hash_password(password), _clean_email(email), active))


def reset_password(username: str, password: str, reset_two_step: bool = False):
    problem = password_problem(password)
    if problem:
        raise ValueError(problem)
    ensure_schema()
    extra = ", totp_secret = NULL, totp_enabled = false, totp_last_step = NULL" if reset_two_step else ""
    with connect_db() as conn:
        updated = conn.execute(
            f"UPDATE app.hub_users SET password_hash = %s, failed_attempts = 0, locked_until = NULL{extra} "
            "WHERE lower(username) = lower(%s)", (hash_password(password), username.strip())).rowcount
        conn.execute("UPDATE app.hub_sessions SET revoked_at = now() WHERE revoked_at IS NULL AND user_id = "
                     "(SELECT id FROM app.hub_users WHERE lower(username) = lower(%s))", (username.strip(),))
    if not updated:
        raise ValueError("No such user.")


def set_role(username: str, role: str):
    role = (role or "").strip().lower()
    if role not in ("admin", "employee"):
        raise ValueError("Type admin or employee.")
    ensure_schema()
    with connect_db() as conn:
        updated = conn.execute("UPDATE app.hub_users SET role = %s WHERE lower(username) = lower(%s)",
                               (role, username.strip())).rowcount
    if not updated:
        raise ValueError("No such user.")


def set_active(username: str, active: bool):
    ensure_schema()
    with connect_db() as conn:
        updated = conn.execute("UPDATE app.hub_users SET is_active = %s, failed_attempts = 0, locked_until = NULL "
                               "WHERE lower(username) = lower(%s)", (active, username.strip())).rowcount
        if not active:
            conn.execute("UPDATE app.hub_sessions SET revoked_at = now() WHERE revoked_at IS NULL AND user_id = "
                         "(SELECT id FROM app.hub_users WHERE lower(username) = lower(%s))", (username.strip(),))
    if not updated:
        raise ValueError("No such user.")


def _locked(user) -> bool:
    until = user.get("locked_until")
    if until and until <= datetime.now(timezone.utc):  # lock over: start counting again
        with connect_db() as conn:
            conn.execute("UPDATE app.hub_users SET failed_attempts = 0, locked_until = NULL WHERE id = %s", (user["id"],))
        user["locked_until"] = None
        return False
    return bool(until)


def _record_failure(user_id: int):
    with connect_db() as conn:
        conn.execute(
            "UPDATE app.hub_users SET failed_attempts = failed_attempts + 1, "
            "locked_until = CASE WHEN failed_attempts + 1 >= %s THEN now() + make_interval(mins => %s) "
            "ELSE locked_until END WHERE id = %s", (MAX_FAILED, LOCK_MINUTES, user_id))


def two_step_mode() -> str:
    """RUPEEBIZ_HUB_TWO_STEP in .env: "email" (code by email), "app" (authenticator app) or "off"."""
    import os
    value = os.environ.get("RUPEEBIZ_HUB_TWO_STEP", "off").strip().lower()
    if value in {"email", "mail", "gmail"}:
        return "email"
    if value in {"app", "on", "1", "true", "yes", "totp"}:
        return "app"
    return "off"


def two_step_required() -> bool:
    return two_step_mode() != "off"


# ---------------------------------------------------------------- email codes (Gmail)
EMAIL_CODE_MINUTES = 5
EMAIL_RESEND_SECONDS = 30


def mask_email(email: str) -> str:
    name, _, domain = (email or "").partition("@")
    return (name[:1] + "***@" + domain) if domain else "***"


def _code_hash(token: str, code: str) -> str:
    return hashlib.sha256(f"{token}:{code}".encode("utf-8")).hexdigest()


def _send_mail(to_address: str, subject: str, text: str):
    """Send through Gmail with an app password (RUPEEBIZ_MAIL_FROM / RUPEEBIZ_MAIL_APP_PASSWORD)."""
    import os
    import smtplib
    from email.message import EmailMessage
    sender = os.environ.get("RUPEEBIZ_MAIL_FROM", "").strip()
    password = os.environ.get("RUPEEBIZ_MAIL_APP_PASSWORD", "").replace(" ", "").strip()
    if not sender or not password:
        raise AuthError("Email codes are switched on, but RUPEEBIZ_MAIL_FROM and RUPEEBIZ_MAIL_APP_PASSWORD "
                        "are not set in .env. Ask the admin.")
    message = EmailMessage()
    message["From"] = f"{MAIL_NAME} <{sender}>"
    message["To"] = to_address
    message["Subject"] = subject
    message.set_content(text)
    host = os.environ.get("RUPEEBIZ_MAIL_SMTP", "smtp.gmail.com").strip() or "smtp.gmail.com"
    try:
        with smtplib.SMTP_SSL(host, 465, timeout=20) as smtp:
            smtp.login(sender, password)
            smtp.send_message(message)
    except smtplib.SMTPAuthenticationError:
        raise AuthError("Gmail refused the sending account. Check RUPEEBIZ_MAIL_FROM and the app password in .env.") from None
    except (OSError, smtplib.SMTPException) as error:
        raise AuthError(f"Could not send the code email ({error.__class__.__name__}). Check the internet "
                        "connection and try again.") from None


def send_email_code(token: str, user) -> str:
    """Email a fresh 6-digit code for this half-finished sign-in. Returns the masked address."""
    email = (user.get("email") or "").strip()
    if not email:
        raise AuthError("No email address is set for this account. Ask the admin to add one in manage_users.bat.")
    with connect_db() as conn:
        row = conn.execute("SELECT code_sent_at > now() - make_interval(secs => %s) FROM app.hub_sessions "
                           "WHERE token_hash = %s", (EMAIL_RESEND_SECONDS, _token_hash(token))).fetchone()
    if row and row[0]:
        raise AuthError(f"A code was just sent. Wait {EMAIL_RESEND_SECONDS} seconds before asking for another.")
    code = f"{secrets.randbelow(1_000_000):06d}"
    _send_mail(email, f"{MAIL_NAME} sign-in code: {code}",
               f"Your {MAIL_NAME} sign-in code is {code}\n\n"
               f"It works for {EMAIL_CODE_MINUTES} minutes. If you did not try to sign in, tell your admin "
               "and change your password.\n")
    with connect_db() as conn:
        conn.execute("UPDATE app.hub_sessions SET code_hash = %s, code_sent_at = now(), "
                     "code_expires_at = now() + make_interval(mins => %s) WHERE token_hash = %s",
                     (_code_hash(token, code), EMAIL_CODE_MINUTES, _token_hash(token)))
    return mask_email(email)


def check_email_code(token: str, user_id: int, code: str):
    user = get_user_by_id(user_id)
    if not user or not user["is_active"]:
        raise AuthError("This account is not active.")
    if _locked(user):
        raise AuthError(f"Too many wrong attempts. Try again in {LOCK_MINUTES} minutes.")
    code = re.sub(r"\s+", "", code or "")
    with connect_db() as conn:
        row = conn.execute("SELECT code_hash, code_expires_at > now() FROM app.hub_sessions WHERE token_hash = %s",
                           (_token_hash(token),)).fetchone()
    if not row or not row[0]:
        raise AuthError("No code has been sent yet. Click Resend code.")
    if not row[1]:
        raise AuthError("That code has expired. Click Resend code for a new one.")
    if not re.fullmatch(r"\d{6}", code) or not hmac.compare_digest(row[0], _code_hash(token, code)):
        _record_failure(user_id)
        raise AuthError("That code is not right. Use the newest code from your email.")
    with connect_db() as conn:
        conn.execute("UPDATE app.hub_sessions SET code_hash = NULL WHERE token_hash = %s", (_token_hash(token),))
    mark_signed_in(user_id)
    return user


def mark_signed_in(user_id: int):
    with connect_db() as conn:
        conn.execute("UPDATE app.hub_users SET failed_attempts = 0, locked_until = NULL, last_login_at = now() "
                     "WHERE id = %s", (user_id,))


class AuthError(Exception):
    pass


def check_password_login(username: str, password: str):
    """The user dict if username + password are right. Raises AuthError otherwise."""
    user = get_user(username or "")
    if user and not user["is_active"] and verify_password(password or "", user["password_hash"]):
        # Right password, account not turned on yet (e.g. made with Create account).
        raise AuthError("This account is not turned on yet. Ask the admin to turn it on "
                        "(manage_users.bat, option 6).")
    if not user or not user["is_active"]:
        verify_password(password or "", hash_password("timing-equaliser"))  # same delay for unknown users
        raise AuthError("Wrong username or password.")
    if _locked(user):
        raise AuthError(f"Too many wrong attempts. Try again in {LOCK_MINUTES} minutes.")
    if not verify_password(password or "", user["password_hash"]):
        _record_failure(user["id"])
        raise AuthError("Wrong username or password.")
    return user


def start_two_step_setup(user_id: int) -> str:
    """A new 2-step key for a user who has not finished setting one up."""
    secret = new_totp_secret()
    with connect_db() as conn:
        conn.execute("UPDATE app.hub_users SET totp_secret = %s WHERE id = %s AND NOT totp_enabled",
                     (seal_totp_secret(secret), user_id))
    return secret


def check_code(user_id: int, code: str):
    """Confirm a 2-step code. Turns 2-step on after a successful first setup."""
    user = get_user_by_id(user_id)
    if not user or not user["is_active"]:
        raise AuthError("This account is not active.")
    if _locked(user):
        raise AuthError(f"Too many wrong attempts. Try again in {LOCK_MINUTES} minutes.")
    try:
        secret = open_totp_secret(user["totp_secret"])
    except TotpKeyError as error:
        raise AuthError(str(error)) from error
    step = check_totp(secret, code, user["totp_last_step"])
    if step is None:
        _record_failure(user_id)
        raise AuthError("That code is not right. Use the newest 6-digit code from your authenticator app.")
    with connect_db() as conn:
        conn.execute("UPDATE app.hub_users SET totp_enabled = true, totp_last_step = %s, failed_attempts = 0, "
                     "locked_until = NULL, last_login_at = now() WHERE id = %s", (step, user_id))
    return user


# ---------------------------------------------------------------- sessions
def _token_hash(token: str) -> str:
    return hashlib.sha256(token.encode("utf-8")).hexdigest()


def create_session(user_id: int, stage: str, ip: str | None, user_agent: str | None) -> str:
    token = secrets.token_urlsafe(32)
    minutes = PASSWORD_STAGE_MINUTES if stage == "password" else SESSION_HOURS * 60
    with connect_db() as conn:
        conn.execute("INSERT INTO app.hub_sessions (token_hash, user_id, stage, expires_at, ip, user_agent) "
                     "VALUES (%s, %s, %s, now() + make_interval(mins => %s), %s, %s)",
                     (_token_hash(token), user_id, stage, minutes, ip, (user_agent or "")[:300]))
    return token


def get_session(token: str | None):
    """{'user_id', 'username', 'role', 'display_name', 'stage', 'totp_enabled'} for a live session, else None."""
    if not token:
        return None
    ensure_schema()
    with connect_db() as conn:
        row = conn.execute(
            "SELECT s.stage, u.id, u.username, u.role, u.display_name, u.totp_enabled FROM app.hub_sessions s "
            "JOIN app.hub_users u ON u.id = s.user_id WHERE s.token_hash = %s AND s.revoked_at IS NULL "
            "AND s.expires_at > now() AND u.is_active", (_token_hash(token),)).fetchone()
    if not row:
        return None
    try:  # last time this browser did something (at most once a minute)
        with connect_db() as conn:
            # A browser in use stays signed in: each use moves the end 12 hours on,
            # so a long bulk download never signs you out half-way.
            conn.execute("UPDATE app.hub_sessions SET last_seen_at = now(), expires_at = CASE WHEN stage = 'full' "
                         "THEN GREATEST(expires_at, now() + make_interval(hours => %s)) ELSE expires_at END "
                         "WHERE token_hash = %s "
                         "AND (last_seen_at IS NULL OR last_seen_at < now() - interval '1 minute')",
                         (SESSION_HOURS, _token_hash(token)))
    except Exception:
        pass
    return dict(zip(("stage", "user_id", "username", "role", "display_name", "totp_enabled"), row))


def session_problem(token: str | None) -> str:
    """Why this browser's sign-in is not (or no longer) valid, in plain words, for the sign-in screen and the log."""
    if not token:
        return ("This browser sent no sign-in cookie. It may have been cleared, or the hub was opened at a "
                "different address (for example localhost instead of 127.0.0.1).")
    try:
        with connect_db() as conn:
            row = conn.execute(
                "SELECT s.stage, s.revoked_at, s.ended_reason, s.expires_at <= now(), "
                "to_char(COALESCE(s.last_seen_at, s.created_at), 'DD-MM-YYYY HH24:MI'), u.is_active "
                "FROM app.hub_sessions s JOIN app.hub_users u ON u.id = s.user_id WHERE s.token_hash = %s",
                (_token_hash(token),)).fetchone()
    except Exception:
        return "The hub could not check the sign-in."
    if not row:
        return "The hub database does not know this sign-in (the database may have been reset or changed)."
    stage, revoked_at, reason, expired, last_used, active = row
    if revoked_at is not None:
        return "Ended: " + (reason or "password changed or user switched off by an admin") + "."
    if not active:
        return "This user has been switched off."
    if expired:
        return f"Not used for {SESSION_HOURS} hours (last used {last_used})."
    if stage != "full":
        return ("A new sign-in was started in this browser (password entered, 2-step code not finished), "
                "which replaced this one.")
    return ""


def revoke_session(token: str | None, reason: str | None = None):
    if not token:
        return
    with connect_db() as conn:
        conn.execute("UPDATE app.hub_sessions SET revoked_at = now(), ended_reason = COALESCE(%s, ended_reason) "
                     "WHERE token_hash = %s AND revoked_at IS NULL", (reason, _token_hash(token)))


# ---------------------------------------------------------------- activity log
_SENSITIVE = re.compile(r"pass|pwd|secret|token|otp|code|credential|cookie|authorization|key", re.I)


def redact(value, key: str = ""):
    if key and _SENSITIVE.search(key):
        return "***"
    if isinstance(value, dict):
        return {k: redact(v, k) for k, v in value.items()}
    if isinstance(value, list):
        return [redact(v, key) for v in value[:50]]
    if isinstance(value, str) and len(value) > 300:
        return value[:300] + "…"
    return value


def log_activity(action: str, session=None, username: str | None = None, method: str | None = None,
                 path: str | None = None, status: int | None = None, duration_ms: int | None = None,
                 ip: str | None = None, user_agent: str | None = None, details: dict | None = None):
    """Write one activity row. Never raises: if PostgreSQL is down the row goes to a local file."""
    session = session or {}
    row = (session.get("user_id"), session.get("username") or username, session.get("role"), action[:200],
           method, (path or "")[:500], status, duration_ms, ip, (user_agent or "")[:300],
           redact(details or {}))
    try:
        ensure_schema()
        with connect_db() as conn:
            conn.execute("INSERT INTO app.hub_activity (user_id, username, role, action, method, path, status, "
                         "duration_ms, ip, user_agent, details) VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)",
                         (*row[:10], Jsonb(row[10])))
    except Exception:
        try:
            FALLBACK_LOG.parent.mkdir(parents=True, exist_ok=True)
            with FALLBACK_LOG.open("a", encoding="utf-8") as handle:
                handle.write(json.dumps({"at": datetime.now(timezone.utc).isoformat(), "user": row[1],
                                         "action": row[3], "path": row[5], "status": row[6],
                                         "ip": row[8], "details": row[10]}, default=str) + "\n")
        except Exception:
            pass


def recent_activity(limit: int = 200, username: str | None = None):
    ensure_schema()
    limit = max(1, min(int(limit), 1000))
    with connect_db() as conn:
        if username:
            rows = conn.execute("SELECT at, username, role, action, status, ip, details FROM app.hub_activity "
                                "WHERE lower(username) = lower(%s) ORDER BY at DESC LIMIT %s",
                                (username, limit)).fetchall()
        else:
            rows = conn.execute("SELECT at, username, role, action, status, ip, details FROM app.hub_activity "
                                "ORDER BY at DESC LIMIT %s", (limit,)).fetchall()
    return [{"at": at.isoformat(), "username": user, "role": role, "action": action, "status": status,
             "ip": ip, "details": details} for at, user, role, action, status, ip, details in rows]


def my_audit_history(user_id, limit: int = 200, username: str | None = None):
    """Audit History page rows for one person: sign-ins and sign-outs, page visits, buttons
    clicked and the hub's own audit notes (one line per bulk run, not one per API)."""
    ensure_schema()
    limit = max(1, min(int(limit), 500))
    with connect_db() as conn:
        rows = conn.execute(
            "SELECT at, method, action, details FROM app.hub_activity "
            "WHERE (user_id = %s OR (user_id IS NULL AND lower(username) = lower(%s))) AND ("
            "  method IN ('PAGE', 'AUDIT')"
            "  OR action LIKE 'Signed in%%' OR action = 'Signed out' OR action LIKE 'Sign-in failed%%')"
            "ORDER BY at DESC LIMIT %s",
            (user_id, username or "", limit)).fetchall()
    history = []
    for at, method, action, details in rows:
        details = details or {}
        if method == "PAGE":
            event, text = "Navigation", "Opened " + action.removeprefix("Opened page: ")
        elif method == "AUDIT":
            event, text = action.removeprefix("Audit: "), details.get("text", "")
            event = event.replace("OCPM Fetch", "Balance Fetch").replace("OCPM fetch", "Balance fetch")  # older lines
        elif action.startswith("Signed in"):
            event, text = "Login", action
        elif action == "Signed out":
            event, text = "Logout", "Signed out"
        else:  # Sign-in failed (...)
            event, text = "Login failed", action
        history.append({"at": at.isoformat(), "event": event, "details": text})
    return history


# ---------------------------------------------------------------- ASGI middleware
SESSION_COOKIE = "rb_hub_session"  # its own name: ReeBootz and the Reports Dashboard on 127.0.0.1 use "rb_session"
# ---------------------------------------------------------------- sign-in switch
# False = normal sign-in (keep it False on main and Varun).
# True  = sign-in paused (only for the MyNewBranch branch): nobody has to sign in, every
#         request is treated as the local admin, and only this PC itself may open the hub;
#         other computers on the network get "403 sign-in is paused".
LOGIN_PAUSED = False
PAUSED_SESSION = {"stage": "full", "user_id": None, "username": "local", "role": "admin",
                  "display_name": "Local (sign-in paused)", "totp_enabled": True}
_LOCAL_CLIENTS = {"127.0.0.1", "::1", "localhost"}


def paused_request_allowed(ip: str) -> bool:
    """While sign-in is paused, only requests made on this PC itself are served."""
    return (ip or "") in _LOCAL_CLIENTS


_OPEN_PATHS = {"/api/activity/page", "/api/activity/audit", "/api/activity/mine", "/api/auth/me", "/api/auth/login", "/api/auth/signup", "/api/auth/logout", "/api/auth/totp/setup", "/api/auth/totp/verify",
               "/api/auth/email/resend", "/api/auth/email/verify"}
_QUIET = re.compile(r"^/api/(auth/me|providers/downloads/jobs/[^/]+|.*/jobs/[^/]+)$")  # status polling: not logged
_BODY_LIMIT = 64 * 1024


def _cookie(scope, name):
    for key, value in scope.get("headers", []):
        if key == b"cookie":
            for part in value.decode("latin-1").split(";"):
                k, _, v = part.strip().partition("=")
                if k == name:
                    return v
    return None


def _header(scope, name):
    for key, value in scope.get("headers", []):
        if key == name:
            return value.decode("latin-1")
    return ""


def _form_details(content_type: str, body: bytes, truncated: bool):
    """Field names and values of a request (never files' contents; secrets masked)."""
    try:
        if "application/json" in content_type and not truncated:
            data = json.loads(body.decode("utf-8") or "null")
            return {"fields": data if isinstance(data, dict) else {"value": data}}
        if "application/x-www-form-urlencoded" in content_type and not truncated:
            from urllib.parse import parse_qs
            return {"fields": {k: v[0] if len(v) == 1 else v for k, v in parse_qs(body.decode("utf-8")).items()}}
        if "multipart/form-data" in content_type:
            fields, files = {}, []
            for part in re.split(rb"\r\n--", body):
                head, _, value = part.partition(b"\r\n\r\n")
                name = re.search(rb'name="([^"]*)"', head)
                if not name:
                    continue
                filename = re.search(rb'filename="([^"]*)"', head)
                if filename:
                    files.append({"field": name.group(1).decode("utf-8", "replace"),
                                  "file": filename.group(1).decode("utf-8", "replace")})
                elif len(value) < 2000:
                    fields[name.group(1).decode("utf-8", "replace")] = value.split(b"\r\n--")[0].decode("utf-8", "replace").strip()
            return {"fields": fields, "files": files}
    except Exception:
        pass
    return {}


class HubSecurityMiddleware:
    """Signs people in and writes every action to app.hub_activity.

    Pages and pictures load freely (the login screen is part of index.html); every
    /api/ call needs a signed-in browser that passed both password and 2-step code."""

    def __init__(self, app):
        self.app = app

    async def __call__(self, scope, receive, send):
        if scope["type"] != "http":
            return await self.app(scope, receive, send)
        from starlette.concurrency import run_in_threadpool
        path, method = scope.get("path", ""), scope.get("method", "GET")
        ip = (scope.get("client") or ("", 0))[0]
        agent = _header(scope, b"user-agent")
        token = _cookie(scope, SESSION_COOKIE)
        session = None
        if LOGIN_PAUSED:
            if not paused_request_allowed(ip):
                return await _json(send, 403, {"detail": "Sign-in is paused on this hub, so it only opens on the hub PC itself."})
            session = dict(PAUSED_SESSION)
            scope.setdefault("state", {})["hub_session"] = session
        elif path.startswith("/api/"):
            try:
                session = await run_in_threadpool(get_session, token)
            except Exception:
                return await _json(send, 503, {"detail": "The hub database (PostgreSQL) is not reachable, so nobody can sign in. Start PostgreSQL and try again."})
            scope.setdefault("state", {})["hub_session"] = session
            if path not in _OPEN_PATHS and (not session or session["stage"] != "full"):
                problem = ""
                if token:  # an ended or half-finished sign-in (page loads before sign-in are not logged)
                    problem = await run_in_threadpool(session_problem, token)
                    await run_in_threadpool(log_activity, "Blocked: not signed in", session, None, method, path, 401, 0,
                                            ip, agent, {"reason": problem})
                elif session is None:
                    problem = session_problem(None)
                return await _json(send, 401, {"detail": "Please sign in.", "login": True, "reason": problem})
        if not path.startswith("/api/") or path in _OPEN_PATHS or (method == "GET" and _QUIET.match(path)):
            return await self.app(scope, receive, send)

        captured, truncated = bytearray(), False

        async def tee():
            nonlocal truncated
            message = await receive()
            if message.get("type") == "http.request":
                chunk = message.get("body", b"")
                room = _BODY_LIMIT - len(captured)
                captured.extend(chunk[:max(room, 0)])
                truncated = truncated or len(chunk) > room
            return message

        status = {"code": 500}

        async def watch(message):
            if message["type"] == "http.response.start":
                status["code"] = message["status"]
            await send(message)

        started = time.monotonic()
        try:
            await self.app(scope, tee, watch)
        finally:
            details = _form_details(_header(scope, b"content-type"), bytes(captured), truncated)
            query = scope.get("query_string", b"").decode("latin-1")
            if query:
                from urllib.parse import parse_qs
                details["query"] = {k: v[0] for k, v in parse_qs(query).items()}
            route = scope.get("route")
            action = f"{method} {getattr(route, 'path', path)}"
            if scope.get("path_params"):
                details["params"] = dict(scope["path_params"])
            await run_in_threadpool(log_activity, action, session, None, method, path, status["code"],
                                    int((time.monotonic() - started) * 1000), ip, agent, details)


async def _json(send, status, payload):
    body = json.dumps(payload).encode("utf-8")
    await send({"type": "http.response.start", "status": status,
                "headers": [(b"content-type", b"application/json"), (b"cache-control", b"no-store")]})
    await send({"type": "http.response.body", "body": body})
