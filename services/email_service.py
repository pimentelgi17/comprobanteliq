from __future__ import annotations

import json
import os
import urllib.error
import urllib.request

from .logging_service import log_event


RESEND_API_KEY = (os.getenv("RESEND_API_KEY", "") or "").strip()
EMAIL_FROM = (os.getenv("EMAIL_FROM", "") or "").strip()
APP_BASE_URL = (os.getenv("APP_BASE_URL", "http://localhost:8000") or "http://localhost:8000").rstrip("/")


def _email_enabled() -> bool:
    return bool(RESEND_API_KEY and EMAIL_FROM)


def send_email(*, to_email: str, subject: str, html: str, tags: list[dict[str, str]] | None = None) -> bool:
    if not _email_enabled():
        log_event(
            "email.skipped",
            level="warning",
            message="Email no enviado porque falta configurar Resend.",
            metadata={"to_email": to_email, "subject": subject},
        )
        return False

    payload = {
        "from": EMAIL_FROM,
        "to": [to_email],
        "subject": subject,
        "html": html,
    }
    if tags:
        payload["tags"] = tags

    data = json.dumps(payload).encode("utf-8")
    req = urllib.request.Request(
        url="https://api.resend.com/emails",
        data=data,
        headers={
            "Authorization": f"Bearer {RESEND_API_KEY}",
            "Content-Type": "application/json",
        },
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=20) as resp:
            resp.read()
        log_event("email.sent", message="Email enviado.", metadata={"to_email": to_email, "subject": subject})
        return True
    except urllib.error.HTTPError as exc:
        body = exc.read().decode("utf-8", errors="ignore")
        log_event(
            "email.error",
            level="error",
            message="Resend devolvió error.",
            metadata={"to_email": to_email, "subject": subject, "status": exc.code, "body": body},
        )
        return False
    except Exception as exc:
        log_event(
            "email.error",
            level="error",
            message="No se pudo enviar email.",
            metadata={"to_email": to_email, "subject": subject, "error": str(exc)},
        )
        return False


def send_welcome_email(to_email: str, name: str) -> bool:
    return send_email(
        to_email=to_email,
        subject="Bienvenido a Pimex Agro",
        html=f"""
        <h1>Bienvenido a Pimex Agro</h1>
        <p>Hola {name or "!"}</p>
        <p>Tu cuenta fue creada correctamente y ya podes empezar a usar la plataforma.</p>
        <p><a href="{APP_BASE_URL}/ingresar">Ingresar a Pimex Agro</a></p>
        """,
        tags=[{"name": "type", "value": "welcome"}],
    )


def send_verification_email(to_email: str, verification_url: str) -> bool:
    return send_email(
        to_email=to_email,
        subject="Verificá tu email en Pimex Agro",
        html=f"""
        <h1>Verificá tu email</h1>
        <p>Para validar tu cuenta, hace click en el siguiente enlace:</p>
        <p><a href="{verification_url}">Verificar email</a></p>
        """,
        tags=[{"name": "type", "value": "email_verification"}],
    )


def send_password_reset_email(to_email: str, reset_url: str) -> bool:
    return send_email(
        to_email=to_email,
        subject="Recuperá tu contraseña en Pimex Agro",
        html=f"""
        <h1>Recuperación de contraseña</h1>
        <p>Recibimos una solicitud para cambiar tu contraseña.</p>
        <p><a href="{reset_url}">Restablecer contraseña</a></p>
        <p>Si no fuiste vos, podés ignorar este email.</p>
        """,
        tags=[{"name": "type", "value": "password_reset"}],
    )


def send_payment_confirmation_email(to_email: str, plan_label: str, paid_until_label: str | None) -> bool:
    expiry = f"<p>Tu acceso queda activo hasta {paid_until_label}.</p>" if paid_until_label else ""
    return send_email(
        to_email=to_email,
        subject="Pago confirmado en Pimex Agro",
        html=f"""
        <h1>Pago confirmado</h1>
        <p>Confirmamos tu pago para el plan {plan_label}.</p>
        {expiry}
        <p><a href="{APP_BASE_URL}/planes">Ver estado de tu plan</a></p>
        """,
        tags=[{"name": "type", "value": "payment_confirmation"}],
    )


def send_subscription_activated_email(to_email: str, plan_label: str, paid_until_label: str | None) -> bool:
    expiry = f"<p>La suscripción está activa hasta {paid_until_label}.</p>" if paid_until_label else ""
    return send_email(
        to_email=to_email,
        subject="Suscripción activada en Pimex Agro",
        html=f"""
        <h1>Suscripción activada</h1>
        <p>Tu plan {plan_label} ya está activo.</p>
        {expiry}
        <p><a href="{APP_BASE_URL}/panel">Ir al panel</a></p>
        """,
        tags=[{"name": "type", "value": "subscription_activated"}],
    )


def send_subscription_expiring_email(to_email: str, plan_label: str, paid_until_label: str | None) -> bool:
    expiry = f" vence el {paid_until_label}" if paid_until_label else ""
    return send_email(
        to_email=to_email,
        subject="Tu suscripción está por vencer",
        html=f"""
        <h1>Tu suscripción está por vencer</h1>
        <p>El plan {plan_label}{expiry}.</p>
        <p><a href="{APP_BASE_URL}/planes">Renovar suscripción</a></p>
        """,
        tags=[{"name": "type", "value": "subscription_expiring"}],
    )
