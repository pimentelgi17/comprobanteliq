from __future__ import annotations

from datetime import timedelta

from .common import dt_from_iso, dt_to_iso, new_entity_id, utcnow
from .email_service import send_payment_confirmation_email, send_subscription_activated_email
from .logging_service import log_event
from .storage import load_payments, load_subscriptions, load_users, save_payments, save_subscriptions, save_users


PLAN_ALIASES = {
    "demo": "free",
    "free": "free",
    "basico": "basic",
    "basic": "basic",
    "estudio": "growth",
    "growth": "growth",
    "enterprise": "enterprise",
    "empresas": "enterprise",
    "owner": "owner",
    "paid": "growth",
}

PLAN_DEFINITIONS = {
    "free": {
        "label": "Free",
        "monthly_pdf_limit": 10,
        "client_limit": 1,
        "can_upload": True,
        "can_history": False,
        "can_filters": False,
        "can_excel": False,
        "can_reports": False,
    },
    "basic": {
        "label": "Basic",
        "monthly_pdf_limit": 80,
        "client_limit": 1,
        "can_upload": True,
        "can_history": False,
        "can_filters": False,
        "can_excel": False,
        "can_reports": False,
    },
    "growth": {
        "label": "Growth",
        "monthly_pdf_limit": 200,
        "client_limit": 15,
        "can_upload": True,
        "can_history": True,
        "can_filters": True,
        "can_excel": True,
        "can_reports": True,
    },
    "enterprise": {
        "label": "Enterprise",
        "monthly_pdf_limit": 1000,
        "client_limit": 200,
        "can_upload": True,
        "can_history": True,
        "can_filters": True,
        "can_excel": True,
        "can_reports": True,
    },
    "owner": {
        "label": "Modo interno",
        "monthly_pdf_limit": 0,
        "client_limit": 0,
        "can_upload": True,
        "can_history": True,
        "can_filters": True,
        "can_excel": True,
        "can_reports": True,
    },
}


def normalize_plan_key(value: str | None) -> str:
    clean = (value or "").strip().lower()
    return PLAN_ALIASES.get(clean, "free")


def plan_definition(plan_key: str | None) -> dict:
    return PLAN_DEFINITIONS.get(normalize_plan_key(plan_key), PLAN_DEFINITIONS["free"])


def current_month_key() -> str:
    return utcnow().strftime("%Y-%m")


def sync_user_plan_fields(user: dict, plan_key: str, *, paid_until: str | None = None, payment_id: str | None = None) -> dict:
    normalized = normalize_plan_key(plan_key)
    user["plan"] = normalized
    user["subscription_plan"] = normalized
    user["subscription_status"] = "active" if normalized in {"basic", "growth", "enterprise", "owner"} and paid_until else "inactive"
    user["subscription_started_at"] = user.get("subscription_started_at") or dt_to_iso(utcnow())
    user["paid_until"] = paid_until
    user["last_payment_id"] = payment_id
    user["updated_at"] = dt_to_iso(utcnow())
    return user


def activate_subscription(email: str, *, plan_key: str, payment_id: str | None, paid_access_days: int) -> dict:
    users = load_users()
    norm_email = (email or "").strip().lower()
    user = users.get(norm_email)
    if not user:
        raise ValueError("Usuario no encontrado.")

    now = utcnow()
    current_paid_until = dt_from_iso(user.get("paid_until"))
    starts_at = current_paid_until if current_paid_until and current_paid_until > now else now
    paid_until = starts_at + timedelta(days=paid_access_days)

    sync_user_plan_fields(user, plan_key, paid_until=dt_to_iso(paid_until), payment_id=payment_id)
    users[norm_email] = user
    save_users(users)

    subscriptions = load_subscriptions()
    subscriptions = [item for item in subscriptions if item.get("email") != norm_email]
    subscriptions.append(
        {
            "id": new_entity_id("sub"),
            "email": norm_email,
            "plan": normalize_plan_key(plan_key),
            "status": "active",
            "started_at": dt_to_iso(starts_at),
            "ends_at": dt_to_iso(paid_until),
            "renewed_at": dt_to_iso(now),
            "payment_id": payment_id,
            "updated_at": dt_to_iso(now),
        }
    )
    save_subscriptions(subscriptions)

    if payment_id:
        record_payment(
            email=norm_email,
            payment_id=payment_id,
            plan_key=plan_key,
            amount=None,
            status="approved",
            kind="subscription",
        )

    paid_until_label = paid_until.astimezone().strftime("%d/%m/%Y")
    plan_label = plan_definition(plan_key).get("label") or normalize_plan_key(plan_key).upper()
    send_payment_confirmation_email(norm_email, plan_label, paid_until_label)
    send_subscription_activated_email(norm_email, plan_label, paid_until_label)
    log_event(
        "billing.subscription_activated",
        message="Suscripción activada.",
        metadata={"email": norm_email, "plan": normalize_plan_key(plan_key), "payment_id": payment_id},
    )
    return user


def record_payment(
    *,
    email: str,
    payment_id: str,
    plan_key: str | None,
    amount: float | None,
    status: str,
    kind: str,
    starts_at: str | None = None,
    ends_at: str | None = None,
) -> dict:
    payments = load_payments()
    existing = next((item for item in payments if item.get("payment_id") == payment_id), None)
    record = existing or {"id": new_entity_id("pay"), "payment_id": payment_id, "created_at": dt_to_iso(utcnow())}
    record.update(
        {
            "email": (email or "").strip().lower(),
            "plan": normalize_plan_key(plan_key),
            "amount": amount,
            "status": (status or "").strip().lower(),
            "kind": kind,
            "starts_at": starts_at,
            "ends_at": ends_at,
            "updated_at": dt_to_iso(utcnow()),
        }
    )
    if existing is None:
        payments.append(record)
    save_payments(payments)
    log_event(
        "billing.payment",
        message="Pago registrado.",
        metadata={"email": record["email"], "payment_id": payment_id, "status": record["status"], "plan": record["plan"]},
    )
    return record
