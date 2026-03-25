from __future__ import annotations

import json
import os
from contextlib import contextmanager
from pathlib import Path


BASE_DIR = Path(__file__).resolve().parent.parent
APP_DATA_DIR = BASE_DIR / "storage" / "app_data"
APP_DATA_DIR.mkdir(parents=True, exist_ok=True)

USERS_FILE = APP_DATA_DIR / "users.json"
PAYMENTS_FILE = APP_DATA_DIR / "payments.json"
SUBSCRIPTIONS_FILE = APP_DATA_DIR / "subscriptions.json"
EVENTS_FILE = APP_DATA_DIR / "events.json"

DATABASE_URL = (os.getenv("DATABASE_URL", "") or "").strip()

_POSTGRES_READY = False
_PSYCOPG_IMPORT_ERROR: Exception | None = None

try:
    import psycopg
    from psycopg.rows import dict_row
except Exception as exc:  # pragma: no cover - depends on deploy env
    psycopg = None
    dict_row = None
    _PSYCOPG_IMPORT_ERROR = exc


def using_postgres() -> bool:
    return bool(DATABASE_URL)


def load_json_file(path: Path, default):
    if not path.exists():
        return default
    try:
        with path.open("r", encoding="utf-8") as fh:
            return json.load(fh)
    except Exception:
        return default


def save_json_file(path: Path, data) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8") as fh:
        json.dump(data, fh, ensure_ascii=False, indent=2)


def _require_psycopg() -> None:
    if psycopg is None:
        raise RuntimeError(
            "DATABASE_URL esta configurado pero falta instalar psycopg. "
            f"Detalle: {_PSYCOPG_IMPORT_ERROR}"
        )


@contextmanager
def _pg_connection():
    _require_psycopg()
    conn = psycopg.connect(DATABASE_URL, autocommit=True, row_factory=dict_row)
    try:
        yield conn
    finally:
        conn.close()


def init_auth_billing_storage() -> None:
    global _POSTGRES_READY
    if not using_postgres() or _POSTGRES_READY:
        return
    with _pg_connection() as conn:
        with conn.cursor() as cur:
            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS auth_users (
                    email TEXT PRIMARY KEY,
                    data JSONB NOT NULL DEFAULT '{}'::jsonb,
                    created_at TIMESTAMPTZ,
                    updated_at TIMESTAMPTZ
                )
                """
            )
            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS auth_tokens (
                    id BIGSERIAL PRIMARY KEY,
                    email TEXT NOT NULL,
                    token_type TEXT NOT NULL,
                    token_hash TEXT NOT NULL,
                    expires_at TIMESTAMPTZ NOT NULL,
                    used_at TIMESTAMPTZ,
                    payload JSONB NOT NULL DEFAULT '{}'::jsonb,
                    created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
                )
                """
            )
            cur.execute(
                """
                CREATE UNIQUE INDEX IF NOT EXISTS idx_auth_tokens_email_type_active
                ON auth_tokens (email, token_type)
                WHERE used_at IS NULL
                """
            )
            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS billing_payments (
                    payment_id TEXT PRIMARY KEY,
                    email TEXT NOT NULL,
                    plan TEXT,
                    amount NUMERIC(12, 2),
                    status TEXT NOT NULL,
                    kind TEXT NOT NULL,
                    starts_at TIMESTAMPTZ,
                    ends_at TIMESTAMPTZ,
                    data JSONB NOT NULL DEFAULT '{}'::jsonb,
                    created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
                    updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
                )
                """
            )
            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS billing_subscriptions (
                    id TEXT PRIMARY KEY,
                    email TEXT NOT NULL,
                    plan TEXT NOT NULL,
                    status TEXT NOT NULL,
                    started_at TIMESTAMPTZ,
                    ends_at TIMESTAMPTZ,
                    renewed_at TIMESTAMPTZ,
                    payment_id TEXT,
                    data JSONB NOT NULL DEFAULT '{}'::jsonb,
                    updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
                )
                """
            )
            cur.execute(
                """
                CREATE INDEX IF NOT EXISTS idx_billing_subscriptions_email
                ON billing_subscriptions (email)
                """
            )
            cur.execute(
                """
                CREATE TABLE IF NOT EXISTS app_events (
                    id BIGSERIAL PRIMARY KEY,
                    event_type TEXT NOT NULL,
                    level TEXT NOT NULL,
                    message TEXT,
                    metadata JSONB NOT NULL DEFAULT '{}'::jsonb,
                    created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
                )
                """
            )
    _POSTGRES_READY = True


def _extract_active_token(user: dict, token_type: str) -> dict | None:
    key = "password_reset" if token_type == "password_reset" else "email_verification"
    token = user.get(key)
    if not isinstance(token, dict):
        return None
    if not token.get("token_hash"):
        return None
    return token


def _sync_user_tokens(cur, email: str, user: dict) -> None:
    active_tokens = {
        token_type: token
        for token_type in ("password_reset", "email_verification")
        if (token := _extract_active_token(user, token_type))
    }
    cur.execute("DELETE FROM auth_tokens WHERE email = %s", (email,))
    for token_type, token in active_tokens.items():
        cur.execute(
            """
            INSERT INTO auth_tokens (email, token_type, token_hash, expires_at, used_at, payload, created_at)
            VALUES (%s, %s, %s, %s, %s, %s::jsonb, %s)
            """,
            (
                email,
                token_type,
                token.get("token_hash"),
                token.get("expires_at"),
                token.get("used_at"),
                json.dumps(token, ensure_ascii=False),
                token.get("created_at"),
            ),
        )


def _merge_user_with_tokens(user: dict, tokens: list[dict]) -> dict:
    merged = dict(user)
    merged["password_reset"] = None
    merged["email_verification"] = None
    for token in tokens:
        token_type = (token.get("token_type") or "").strip()
        payload = token.get("payload") or {}
        if token_type == "password_reset":
            merged["password_reset"] = payload
        elif token_type == "email_verification":
            merged["email_verification"] = payload
    return merged


def load_users() -> dict:
    if not using_postgres():
        raw = load_json_file(USERS_FILE, {"users": {}})
        users = raw.get("users")
        return users if isinstance(users, dict) else {}

    init_auth_billing_storage()
    users: dict[str, dict] = {}
    with _pg_connection() as conn:
        with conn.cursor() as cur:
            cur.execute("SELECT email, data FROM auth_users ORDER BY email")
            rows = cur.fetchall()
            cur.execute(
                """
                SELECT email, token_type, payload
                FROM auth_tokens
                ORDER BY email, created_at DESC
                """
            )
            token_rows = cur.fetchall()

    tokens_by_email: dict[str, list[dict]] = {}
    for row in token_rows:
        tokens_by_email.setdefault(row["email"], []).append(row)

    for row in rows:
        email = row["email"]
        data = row["data"] or {}
        users[email] = _merge_user_with_tokens(data, tokens_by_email.get(email, []))
    return users


def save_users(users: dict) -> None:
    if not using_postgres():
        save_json_file(USERS_FILE, {"users": users})
        return

    init_auth_billing_storage()
    with _pg_connection() as conn:
        with conn.cursor() as cur:
            cur.execute("SELECT email FROM auth_users")
            existing_emails = {row["email"] for row in cur.fetchall()}
            incoming_emails = set(users.keys())

            for email in existing_emails - incoming_emails:
                cur.execute("DELETE FROM auth_tokens WHERE email = %s", (email,))
                cur.execute("DELETE FROM auth_users WHERE email = %s", (email,))

            for email, user in users.items():
                user_payload = dict(user)
                user_payload.pop("password_reset", None)
                user_payload.pop("email_verification", None)
                cur.execute(
                    """
                    INSERT INTO auth_users (email, data, created_at, updated_at)
                    VALUES (%s, %s::jsonb, %s, %s)
                    ON CONFLICT (email)
                    DO UPDATE SET
                        data = EXCLUDED.data,
                        created_at = EXCLUDED.created_at,
                        updated_at = EXCLUDED.updated_at
                    """,
                    (
                        email,
                        json.dumps(user_payload, ensure_ascii=False),
                        user.get("created_at"),
                        user.get("updated_at"),
                    ),
                )
                _sync_user_tokens(cur, email, user)


def load_payments() -> list[dict]:
    if not using_postgres():
        raw = load_json_file(PAYMENTS_FILE, {"payments": []})
        items = raw.get("payments")
        return items if isinstance(items, list) else []

    init_auth_billing_storage()
    with _pg_connection() as conn:
        with conn.cursor() as cur:
            cur.execute(
                """
                SELECT payment_id, email, plan, amount, status, kind, starts_at, ends_at, data, created_at, updated_at
                FROM billing_payments
                ORDER BY created_at ASC
                """
            )
            rows = cur.fetchall()
    items: list[dict] = []
    for row in rows:
        payload = dict(row.get("data") or {})
        payload.update(
            {
                "payment_id": row["payment_id"],
                "email": row["email"],
                "plan": row["plan"],
                "amount": float(row["amount"]) if row["amount"] is not None else None,
                "status": row["status"],
                "kind": row["kind"],
                "starts_at": row["starts_at"].isoformat() if row["starts_at"] else None,
                "ends_at": row["ends_at"].isoformat() if row["ends_at"] else None,
                "created_at": row["created_at"].isoformat() if row["created_at"] else None,
                "updated_at": row["updated_at"].isoformat() if row["updated_at"] else None,
            }
        )
        items.append(payload)
    return items


def save_payments(items: list[dict]) -> None:
    if not using_postgres():
        save_json_file(PAYMENTS_FILE, {"payments": items})
        return

    init_auth_billing_storage()
    with _pg_connection() as conn:
        with conn.cursor() as cur:
            cur.execute("DELETE FROM billing_payments")
            for item in items:
                payload = dict(item)
                payment_id = payload.pop("payment_id", None)
                if not payment_id:
                    continue
                cur.execute(
                    """
                    INSERT INTO billing_payments
                    (payment_id, email, plan, amount, status, kind, starts_at, ends_at, data, created_at, updated_at)
                    VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s::jsonb, %s, %s)
                    """,
                    (
                        payment_id,
                        item.get("email"),
                        item.get("plan"),
                        item.get("amount"),
                        item.get("status"),
                        item.get("kind"),
                        item.get("starts_at"),
                        item.get("ends_at"),
                        json.dumps(payload, ensure_ascii=False),
                        item.get("created_at"),
                        item.get("updated_at"),
                    ),
                )


def load_subscriptions() -> list[dict]:
    if not using_postgres():
        raw = load_json_file(SUBSCRIPTIONS_FILE, {"subscriptions": []})
        items = raw.get("subscriptions")
        return items if isinstance(items, list) else []

    init_auth_billing_storage()
    with _pg_connection() as conn:
        with conn.cursor() as cur:
            cur.execute(
                """
                SELECT id, email, plan, status, started_at, ends_at, renewed_at, payment_id, data, updated_at
                FROM billing_subscriptions
                ORDER BY updated_at ASC
                """
            )
            rows = cur.fetchall()
    items: list[dict] = []
    for row in rows:
        payload = dict(row.get("data") or {})
        payload.update(
            {
                "id": row["id"],
                "email": row["email"],
                "plan": row["plan"],
                "status": row["status"],
                "started_at": row["started_at"].isoformat() if row["started_at"] else None,
                "ends_at": row["ends_at"].isoformat() if row["ends_at"] else None,
                "renewed_at": row["renewed_at"].isoformat() if row["renewed_at"] else None,
                "payment_id": row["payment_id"],
                "updated_at": row["updated_at"].isoformat() if row["updated_at"] else None,
            }
        )
        items.append(payload)
    return items


def save_subscriptions(items: list[dict]) -> None:
    if not using_postgres():
        save_json_file(SUBSCRIPTIONS_FILE, {"subscriptions": items})
        return

    init_auth_billing_storage()
    with _pg_connection() as conn:
        with conn.cursor() as cur:
            cur.execute("DELETE FROM billing_subscriptions")
            for item in items:
                payload = dict(item)
                subscription_id = payload.pop("id", None)
                if not subscription_id:
                    continue
                cur.execute(
                    """
                    INSERT INTO billing_subscriptions
                    (id, email, plan, status, started_at, ends_at, renewed_at, payment_id, data, updated_at)
                    VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s::jsonb, %s)
                    """,
                    (
                        subscription_id,
                        item.get("email"),
                        item.get("plan"),
                        item.get("status"),
                        item.get("started_at"),
                        item.get("ends_at"),
                        item.get("renewed_at"),
                        item.get("payment_id"),
                        json.dumps(payload, ensure_ascii=False),
                        item.get("updated_at"),
                    ),
                )


def load_events() -> list[dict]:
    if not using_postgres():
        raw = load_json_file(EVENTS_FILE, {"events": []})
        items = raw.get("events")
        return items if isinstance(items, list) else []

    init_auth_billing_storage()
    with _pg_connection() as conn:
        with conn.cursor() as cur:
            cur.execute(
                """
                SELECT event_type, level, message, metadata, created_at
                FROM app_events
                ORDER BY created_at ASC
                """
            )
            rows = cur.fetchall()
    return [
        {
            "event_type": row["event_type"],
            "level": row["level"],
            "message": row["message"],
            "metadata": row["metadata"] or {},
            "at": row["created_at"].isoformat() if row["created_at"] else None,
        }
        for row in rows
    ]


def save_events(items: list[dict]) -> None:
    if not using_postgres():
        save_json_file(EVENTS_FILE, {"events": items})
        return

    init_auth_billing_storage()
    with _pg_connection() as conn:
        with conn.cursor() as cur:
            cur.execute("TRUNCATE TABLE app_events RESTART IDENTITY")
            for item in items:
                cur.execute(
                    """
                    INSERT INTO app_events (event_type, level, message, metadata, created_at)
                    VALUES (%s, %s, %s, %s::jsonb, %s)
                    """,
                    (
                        item.get("event_type"),
                        item.get("level") or "info",
                        item.get("message") or "",
                        json.dumps(item.get("metadata") or {}, ensure_ascii=False),
                        item.get("at"),
                    ),
                )
