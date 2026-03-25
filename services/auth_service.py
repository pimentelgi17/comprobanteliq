from __future__ import annotations

import base64
import hashlib
import hmac
import os
import secrets
from datetime import timedelta

from .billing_service import normalize_plan_key, sync_user_plan_fields
from .common import dt_from_iso, dt_to_iso, new_entity_id, utcnow
from .email_service import APP_BASE_URL, send_password_reset_email, send_verification_email, send_welcome_email
from .logging_service import log_event
from .storage import load_users, save_users


PASSWORD_ITERATIONS = int(os.getenv("PASSWORD_HASH_ITERATIONS", "390000") or "390000")
PASSWORD_RESET_HOURS = int(os.getenv("PASSWORD_RESET_HOURS", "2") or "2")
VERIFY_EMAIL_HOURS = int(os.getenv("VERIFY_EMAIL_HOURS", "48") or "48")


def normalize_email(email: str | None) -> str:
    return (email or "").strip().lower()


def validate_registration(name: str, email: str, password: str) -> str | None:
    if not (name or "").strip():
        return "Ingresá tu nombre."
    if "@" not in normalize_email(email):
        return "Ingresá un email válido."
    if len(password or "") < 8:
        return "La contraseña debe tener al menos 8 caracteres."
    return None


def hash_password(password: str) -> str:
    salt = secrets.token_bytes(16)
    digest = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt, PASSWORD_ITERATIONS)
    return "pbkdf2_sha256${iterations}${salt}${digest}".format(
        iterations=PASSWORD_ITERATIONS,
        salt=base64.b64encode(salt).decode("ascii"),
        digest=base64.b64encode(digest).decode("ascii"),
    )


def verify_password(password: str, hashed_value: str | None) -> bool:
    if not hashed_value:
        return False
    if hashed_value.startswith("pbkdf2_sha256$"):
        try:
            _, iterations, salt_b64, digest_b64 = hashed_value.split("$", 3)
            salt = base64.b64decode(salt_b64.encode("ascii"))
            expected = base64.b64decode(digest_b64.encode("ascii"))
            current = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt, int(iterations))
            return hmac.compare_digest(current, expected)
        except Exception:
            return False
    if "$" in hashed_value:
        try:
            salt, expected = hashed_value.split("$", 1)
            current = hashlib.sha256(f"{salt}:{password}".encode("utf-8")).hexdigest()
            return hmac.compare_digest(current, expected)
        except Exception:
            return False
    return False


def _hash_token(raw_token: str) -> str:
    return hashlib.sha256(raw_token.encode("utf-8")).hexdigest()


def _new_token_record(hours: int) -> tuple[str, dict]:
    raw_token = secrets.token_urlsafe(32)
    expires_at = utcnow() + timedelta(hours=hours)
    record = {
        "token_hash": _hash_token(raw_token),
        "expires_at": dt_to_iso(expires_at),
        "created_at": dt_to_iso(utcnow()),
        "used_at": None,
    }
    return raw_token, record


def create_user(*, name: str, email: str, password: str, role: str = "accountant") -> tuple[dict | None, str | None]:
    error = validate_registration(name, email, password)
    if error:
        return None, error

    users = load_users()
    norm_email = normalize_email(email)
    if norm_email in users:
        return None, "Ese email ya está registrado."

    now = utcnow()
    raw_verify_token, verify_record = _new_token_record(VERIFY_EMAIL_HOURS)
    user = {
        "id": new_entity_id("usr"),
        "name": (name or "").strip(),
        "email": norm_email,
        "password_hash": hash_password(password),
        "role": (role or "accountant").strip().lower(),
        "plan": normalize_plan_key("free"),
        "quota_total": 10,
        "quota_used": 0,
        "trial_started_at": dt_to_iso(now),
        "trial_ends_at": dt_to_iso(now + timedelta(days=7)),
        "paid_until": None,
        "created_at": dt_to_iso(now),
        "updated_at": dt_to_iso(now),
        "last_payment_id": None,
        "subscription_status": "inactive",
        "subscription_started_at": None,
        "email_verified_at": None,
        "email_verification": verify_record,
        "password_reset": None,
    }
    sync_user_plan_fields(user, "free", paid_until=None, payment_id=None)
    users[norm_email] = user
    save_users(users)

    send_welcome_email(norm_email, user["name"])
    verification_url = f"{APP_BASE_URL}/verify-email?token={raw_verify_token}&email={norm_email}"
    send_verification_email(norm_email, verification_url)
    log_event("auth.register", message="Usuario registrado.", metadata={"email": norm_email, "role": user["role"]})
    return user, None


def authenticate_user(email: str, password: str) -> tuple[dict | None, str | None]:
    users = load_users()
    norm_email = normalize_email(email)
    user = users.get(norm_email)
    if not user:
        log_event("auth.login_failed", level="warning", message="Usuario inexistente.", metadata={"email": norm_email})
        return None, "No existe una cuenta para ese email."
    if not verify_password(password, user.get("password_hash")):
        log_event("auth.login_failed", level="warning", message="Contraseña incorrecta.", metadata={"email": norm_email})
        return None, "La contraseña es incorrecta."
    if not str(user.get("password_hash") or "").startswith("pbkdf2_sha256$"):
        user["password_hash"] = hash_password(password)
        user["updated_at"] = dt_to_iso(utcnow())
        users[norm_email] = user
        save_users(users)
    log_event("auth.login_success", message="Login exitoso.", metadata={"email": norm_email})
    return user, None


def create_password_reset(email: str) -> bool:
    users = load_users()
    norm_email = normalize_email(email)
    user = users.get(norm_email)
    if not user:
        log_event("auth.password_reset_requested", level="warning", message="Solicitud para email inexistente.", metadata={"email": norm_email})
        return False
    raw_token, record = _new_token_record(PASSWORD_RESET_HOURS)
    user["password_reset"] = record
    user["updated_at"] = dt_to_iso(utcnow())
    users[norm_email] = user
    save_users(users)
    reset_url = f"{APP_BASE_URL}/reset-password?token={raw_token}&email={norm_email}"
    send_password_reset_email(norm_email, reset_url)
    log_event("auth.password_reset_requested", message="Solicitud de recuperación creada.", metadata={"email": norm_email})
    return True


def reset_password(email: str, token: str, new_password: str) -> tuple[bool, str]:
    if len(new_password or "") < 8:
        return False, "La contraseña debe tener al menos 8 caracteres."
    users = load_users()
    norm_email = normalize_email(email)
    user = users.get(norm_email)
    if not user:
        return False, "El enlace de recuperación no es válido."
    password_reset = user.get("password_reset") or {}
    if not password_reset:
        return False, "El enlace de recuperación no es válido."
    if password_reset.get("used_at"):
        return False, "Este enlace ya fue utilizado."
    expires_at = dt_from_iso(password_reset.get("expires_at"))
    if not expires_at or expires_at <= utcnow():
        return False, "El enlace de recuperación ya venció."
    if not hmac.compare_digest(password_reset.get("token_hash") or "", _hash_token(token)):
        return False, "El enlace de recuperación no es válido."
    user["password_hash"] = hash_password(new_password)
    user["password_reset"]["used_at"] = dt_to_iso(utcnow())
    user["updated_at"] = dt_to_iso(utcnow())
    users[norm_email] = user
    save_users(users)
    log_event("auth.password_reset_completed", message="Contraseña actualizada.", metadata={"email": norm_email})
    return True, "La contraseña se actualizó correctamente."


def verify_email(email: str, token: str) -> tuple[bool, str]:
    users = load_users()
    norm_email = normalize_email(email)
    user = users.get(norm_email)
    if not user:
        return False, "El enlace de verificación no es válido."
    verification = user.get("email_verification") or {}
    if not verification:
        return False, "El enlace de verificación no es válido."
    if verification.get("used_at"):
        return False, "Este enlace ya fue utilizado."
    expires_at = dt_from_iso(verification.get("expires_at"))
    if not expires_at or expires_at <= utcnow():
        return False, "El enlace de verificación ya venció."
    if not hmac.compare_digest(verification.get("token_hash") or "", _hash_token(token)):
        return False, "El enlace de verificación no es válido."
    user["email_verified_at"] = dt_to_iso(utcnow())
    user["email_verification"]["used_at"] = dt_to_iso(utcnow())
    user["updated_at"] = dt_to_iso(utcnow())
    users[norm_email] = user
    save_users(users)
    log_event("auth.email_verified", message="Email verificado.", metadata={"email": norm_email})
    return True, "Tu email fue verificado correctamente."
