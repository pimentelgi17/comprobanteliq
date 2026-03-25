
from fastapi import Request
from fastapi.responses import HTMLResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates



from fastapi.responses import FileResponse, RedirectResponse, JSONResponse
from pathlib import Path
import shutil
import base64
import json
import os
import time
import zipfile
import csv
import hashlib
import hmac
import math
import secrets
import urllib.error
import urllib.parse
import urllib.request
import unicodedata

from openai import OpenAI
import fitz  # PyMuPDF
import pdfplumber
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import re
from typing import Optional, List

from arca_csv import ArcaRow, load_headers, load_headers_compras, save_arca_csv, timestamped_filename
from iva_simple_txt import build_iva_simple_txt_lines, build_iva_simple_compras_txt_lines

from fastapi.middleware.cors import CORSMiddleware
from starlette.middleware.sessions import SessionMiddleware

from fastapi import FastAPI, UploadFile, File, HTTPException, Form
from dotenv import load_dotenv
from datetime import datetime, timedelta, timezone
from services.auth_service import (
    authenticate_user as auth_authenticate_user,
    create_password_reset as auth_create_password_reset,
    create_user as auth_create_user,
    hash_password as auth_hash_password,
    normalize_email as auth_normalize_email,
    reset_password as auth_reset_password,
    verify_email as auth_verify_email,
    verify_password as auth_verify_password,
)
from services.billing_service import (
    PLAN_DEFINITIONS as SERVICE_PLAN_DEFINITIONS,
    activate_subscription as billing_activate_subscription,
    current_month_key as billing_current_month_key,
    normalize_plan_key as billing_normalize_plan_key,
    plan_definition as billing_plan_definition,
    record_payment as billing_record_payment,
)
from services.common import dt_from_iso as svc_dt_from_iso, dt_to_iso as svc_dt_to_iso, new_entity_id as svc_new_entity_id, utcnow as svc_utcnow
from services.logging_service import log_event
from services.storage import init_auth_billing_storage, load_users as storage_load_users, save_users as storage_save_users


load_dotenv()
init_auth_billing_storage()




app = FastAPI(title="Control de Comprobantes")
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],  # desarrollo
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)
app.add_middleware(
    SessionMiddleware,
    secret_key=os.getenv("SESSION_SECRET", "pimex-demo-secret"),
    same_site="lax",
)


# --- UI (Templates + Static) ---
BASE = Path(__file__).resolve().parent

# /static -> css, js, imágenes
app.mount("/static", StaticFiles(directory=BASE / "static"), name="static")

# /templates -> html
templates = Jinja2Templates(directory=str(BASE / "templates"))

DEMO_DAYS = 7
DEMO_LIQUIDACIONES = 10
PAID_ACCESS_DAYS = int(os.getenv("PAID_ACCESS_DAYS", "30") or 30)
MP_SUBSCRIPTION_PRICE = float(os.getenv("MP_SUBSCRIPTION_PRICE", "24900") or 24900)
MP_PLAN_NAME = os.getenv("MP_PLAN_NAME", "Pimex Agro mensual").strip() or "Pimex Agro mensual"
APP_BASE_URL = (os.getenv("APP_BASE_URL", "http://localhost:8000") or "http://localhost:8000").rstrip("/")
MP_ACCESS_TOKEN = (os.getenv("MP_ACCESS_TOKEN", "") or "").strip()
OWNER_FREE_ACCESS = (os.getenv("OWNER_FREE_ACCESS", "true") or "true").strip().lower() in {"1", "true", "yes", "si"}
PDF_PACK_DEFINITIONS = {
    "pack_30": {
        "label": "30 PDFs extra",
        "price_label": "4 USD",
        "pdfs": 30,
        "checkout_price": float(os.getenv("MP_PACK_30_PRICE", "4000") or 4000),
    },
    "pack_50": {
        "label": "50 PDFs extra",
        "price_label": "6 USD",
        "pdfs": 50,
        "checkout_price": float(os.getenv("MP_PACK_50_PRICE", "6000") or 6000),
    },
    "pack_100": {
        "label": "100 PDFs extra",
        "price_label": "11 USD",
        "pdfs": 100,
        "checkout_price": float(os.getenv("MP_PACK_100_PRICE", "11000") or 11000),
    },
}

PLAN_DEFINITIONS = SERVICE_PLAN_DEFINITIONS

APP_DATA_DIR = BASE / "storage" / "app_data"
APP_DATA_DIR.mkdir(parents=True, exist_ok=True)
USERS_FILE = APP_DATA_DIR / "users.json"
CLIENTS_FILE = APP_DATA_DIR / "clients.json"
BATCHES_FILE = APP_DATA_DIR / "batches.json"
COMPROBANTES_FILE = APP_DATA_DIR / "comprobantes.json"
EXPORTS_FILE = APP_DATA_DIR / "exports.json"


def _utcnow() -> datetime:
    return svc_utcnow()


def _dt_to_iso(value: datetime | None) -> str | None:
    return svc_dt_to_iso(value)


def _dt_from_iso(value: str | None) -> datetime | None:
    return svc_dt_from_iso(value)


def _load_json_file(path: Path, default):
    if not path.exists():
        return default
    try:
        with path.open("r", encoding="utf-8") as fh:
            return json.load(fh)
    except Exception:
        return default


def _save_json_file(path: Path, data) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8") as fh:
        json.dump(data, fh, ensure_ascii=False, indent=2)


def _load_users() -> dict:
    return storage_load_users()


def _save_users(users: dict) -> None:
    storage_save_users(users)


def _load_list_file(path: Path, key: str) -> list[dict]:
    raw = _load_json_file(path, {key: []})
    items = raw.get(key)
    return items if isinstance(items, list) else []


def _save_list_file(path: Path, key: str, items: list[dict]) -> None:
    _save_json_file(path, {key: items})


def _normalize_email(email: str | None) -> str:
    return auth_normalize_email(email)


def _normalize_cuit(value: str | None) -> str:
    digits = "".join(ch for ch in str(value or "") if ch.isdigit())
    if len(digits) == 11:
        return f"{digits[:2]}-{digits[2:10]}-{digits[10:]}"
    return (value or "").strip()


def _effective_plan_key(user: dict | None) -> str:
    if not user:
        return "free"
    if user.get("owner_bypass"):
        return "owner"
    raw = user.get("subscription_plan") or user.get("plan") or "free"
    return billing_normalize_plan_key(raw)


def _plan_definition(user: dict | None) -> dict:
    return billing_plan_definition(_effective_plan_key(user))


def _plan_monthly_usage(user: dict | None) -> int:
    if not user or user.get("owner_bypass"):
        return 0
    scope_id = _user_scope_id(user)
    now_month = _utcnow().strftime("%Y-%m")
    total = 0
    for batch in _load_batches_registry():
        if batch.get("user_id") != scope_id:
            continue
        ref = _dt_from_iso(batch.get("processed_at")) or _dt_from_iso(batch.get("updated_at")) or _dt_from_iso(batch.get("created_at"))
        if not ref or ref.strftime("%Y-%m") != now_month:
            continue
        total += int(batch.get("ocr_listos", 0) or 0)
    return total


def _current_month_key() -> str:
    return billing_current_month_key()


def _extra_pdf_credits_for_month(user: dict | None, month_key: str | None = None) -> int:
    if not user:
        return 0
    target_month = month_key or _current_month_key()
    raw = (user or {}).get("extra_pdf_credits") or {}
    if not isinstance(raw, dict):
        return 0
    try:
        return int(raw.get(target_month, 0) or 0)
    except Exception:
        return 0


def _new_entity_id(prefix: str) -> str:
    return svc_new_entity_id(prefix)


def _hash_password(password: str) -> str:
    return auth_hash_password(password)


def _verify_password(password: str, hashed_value: str | None) -> bool:
    return auth_verify_password(password, hashed_value)


def _role_label(role: str | None) -> str:
    return "Contador" if (role or "").strip().lower() == "accountant" else "Productor"


def _is_local_request(request: Request) -> bool:
    host = ((request.client.host if request.client else "") or "").strip()
    return host in {"127.0.0.1", "::1", "localhost"}


def _owner_bypass_user(request: Request) -> dict | None:
    if not OWNER_FREE_ACCESS or not _is_local_request(request):
        return None
    return {
        "name": "Gisele",
        "email": "owner@local",
        "role": "owner",
        "plan": "owner",
        "quota_total": 0,
        "quota_used": 0,
        "trial_started_at": None,
        "trial_ends_at": None,
        "paid_until": None,
        "owner_bypass": True,
    }


def _is_owner_mode_enabled(request: Request) -> bool:
    return bool(request.session.get("owner_mode"))


def _user_access_state(user: dict | None) -> dict:
    if not user:
        return {
            "plan": "anon",
            "plan_label": "Invitado",
            "can_upload": False,
            "is_demo": False,
            "is_paid": False,
            "demo_days_left": 0,
            "trial_ends_at": None,
            "paid_until": None,
            "quota_total": 0,
            "quota_used": 0,
            "quota_remaining": 0,
            "status_text": "Iniciá sesión para usar la plataforma.",
            "checkout_enabled": bool(MP_ACCESS_TOKEN),
            "checkout_label": "Activar plan con Mercado Pago",
            "checkout_message": "Configurá Mercado Pago para habilitar el cobro online." if not MP_ACCESS_TOKEN else "",
        }

    if user.get("owner_bypass"):
        return {
            "plan": "owner",
            "plan_label": "Modo interno",
            "can_upload": True,
            "is_demo": False,
            "is_paid": True,
            "demo_days_left": 0,
            "trial_ends_at": None,
            "paid_until": None,
            "quota_total": 0,
            "quota_used": 0,
            "quota_remaining": 999999,
            "client_limit": 0,
            "client_count": len(_list_user_clients(user)),
            "features": {
                "history": True,
                "filters": True,
                "excel": True,
                "reports": True,
            },
            "status_text": "Modo interno activo. Tenes acceso libre para usar y seguir probando la app.",
            "checkout_enabled": False,
            "checkout_label": "Modo interno activo",
            "checkout_message": "Este acceso libre es solo para uso local tuyo.",
        }

    now = _utcnow()
    plan = _effective_plan_key(user)
    plan_def = _plan_definition(user)
    trial_ends_at = _dt_from_iso(user.get("trial_ends_at"))
    paid_until = _dt_from_iso(user.get("paid_until"))
    client_count = len(_list_user_clients(user))
    client_limit = int(plan_def.get("client_limit", 0) or 0)
    is_paid = plan in {"basic", "growth", "enterprise"} and paid_until is not None and paid_until >= now
    is_demo = plan == "free" and not is_paid
    if is_demo:
        quota_total = DEMO_LIQUIDACIONES
        if int(user.get("quota_total", 0) or 0) != DEMO_LIQUIDACIONES:
            user["quota_total"] = DEMO_LIQUIDACIONES
        quota_used = int(user.get("quota_used", 0) or 0)
    elif is_paid:
        quota_total = int(plan_def.get("monthly_pdf_limit", 0) or 0) + _extra_pdf_credits_for_month(user)
        quota_used = _plan_monthly_usage(user)
    else:
        quota_total = int(plan_def.get("monthly_pdf_limit", 0) or 0)
        quota_used = 0
    quota_remaining = max(quota_total - quota_used, 0) if quota_total > 0 else 999999
    features = {
        "history": bool(plan_def.get("can_history")),
        "filters": bool(plan_def.get("can_filters")),
        "excel": bool(plan_def.get("can_excel")),
        "reports": bool(plan_def.get("can_reports")),
    }
    demo_active_by_date = trial_ends_at is not None and trial_ends_at >= now
    demo_active = is_demo and demo_active_by_date and quota_remaining > 0
    days_left = 0
    if trial_ends_at and trial_ends_at >= now:
        delta = trial_ends_at - now
        days_left = max(0, math.ceil(delta.total_seconds() / 86400))

    if is_paid:
        plan_label = plan_def.get("label") or "Suscripcion activa"
        status_text = f"Suscripción activa hasta {paid_until.astimezone().strftime('%d/%m/%Y')}."
        plan_label = "Suscripción activa"
        can_upload = True
    elif demo_active:
        status_text = (
            f"Prueba gratis activa: te quedan {quota_remaining} liquidaciones y {days_left} día(s) de prueba."
        )
        plan_label = "Prueba gratis"
        can_upload = True
    elif quota_remaining <= 0:
        status_text = "Consumiste las 10 liquidaciones de la prueba gratis. Activá tu plan para seguir."
        plan_label = "Prueba gratis agotada"
        can_upload = False
    else:
        status_text = "Tu prueba gratis de 7 días venció. Activá tu plan para seguir usando Pimex Agro."
        plan_label = "Prueba gratis vencida"
        can_upload = False

    if is_paid:
        plan_label = plan_def.get("label") or plan_label
        if quota_total > 0 and quota_remaining <= 0:
            status_text = (
                f"{plan_label} activo hasta {paid_until.astimezone().strftime('%d/%m/%Y')}, "
                f"pero ya consumiste tus {quota_total} PDFs del mes."
            )
            can_upload = False
        else:
            status_text = (
                f"{plan_label} activo hasta {paid_until.astimezone().strftime('%d/%m/%Y')}. "
                f"Llevas {quota_used} de {quota_total} PDFs este mes."
            )
            can_upload = True
    elif demo_active:
        plan_label = plan_def.get("label") or plan_label
    elif plan in {"basic", "growth", "enterprise"}:
        plan_label = plan_def.get("label") or plan_label
        status_text = f"{plan_label} vencido. Activa nuevamente tu suscripcion para seguir procesando."
        can_upload = False

    return {
        "plan": plan,
        "plan_label": plan_label,
        "can_upload": can_upload,
        "is_demo": is_demo,
        "is_paid": is_paid,
        "demo_days_left": days_left,
        "trial_ends_at": _dt_to_iso(trial_ends_at),
        "paid_until": _dt_to_iso(paid_until),
        "quota_total": quota_total,
        "quota_used": quota_used,
        "quota_remaining": quota_remaining,
        "status_text": status_text,
        "checkout_enabled": bool(MP_ACCESS_TOKEN),
        "checkout_label": "Activar plan con Mercado Pago" if MP_ACCESS_TOKEN else "Quiero mi plan",
        "checkout_message": "" if MP_ACCESS_TOKEN else "Elegi un plan y coordinamos la activacion desde la seccion Planes.",
        "client_limit": client_limit,
        "client_count": client_count,
        "features": features,
    }


def _public_user(user: dict | None) -> dict | None:
    if not user:
        return None
    state = _user_access_state(user)
    return {
        "name": user.get("name") or "",
        "email": user.get("email") or "",
        "role": user.get("role") or "producer",
        "role_label": _role_label(user.get("role")),
        "is_owner_bypass": bool(user.get("owner_bypass")),
        "access": state,
    }


def _user_scope_id(user: dict | None) -> str:
    return _normalize_email((user or {}).get("email"))


def _is_accountant_user(user: dict | None) -> bool:
    if not user:
        return False
    role = (user.get("role") or "").strip().lower()
    return role in {"accountant", "owner"}


def _load_clients() -> list[dict]:
    return _load_list_file(CLIENTS_FILE, "clients")


def _save_clients(items: list[dict]) -> None:
    _save_list_file(CLIENTS_FILE, "clients", items)


def _load_batches_registry() -> list[dict]:
    return _load_list_file(BATCHES_FILE, "batches")


def _save_batches_registry(items: list[dict]) -> None:
    _save_list_file(BATCHES_FILE, "batches", items)


def _load_comprobantes_registry() -> list[dict]:
    return _load_list_file(COMPROBANTES_FILE, "comprobantes")


def _save_comprobantes_registry(items: list[dict]) -> None:
    _save_list_file(COMPROBANTES_FILE, "comprobantes", items)


def _load_exports_registry() -> list[dict]:
    return _load_list_file(EXPORTS_FILE, "exports")


def _save_exports_registry(items: list[dict]) -> None:
    _save_list_file(EXPORTS_FILE, "exports", items)


def _sort_by_updated_desc(items: list[dict]) -> list[dict]:
    return sorted(
        items,
        key=lambda item: (
            _dt_from_iso(item.get("updated_at")) or _dt_from_iso(item.get("created_at")) or datetime.min.replace(tzinfo=timezone.utc)
        ),
        reverse=True,
    )


def _uses_single_workspace(access: dict | None) -> bool:
    return ((access or {}).get("plan") or "").strip().lower() in {"free", "basic"}


def _list_user_clients(user: dict, include_inactive: bool = True) -> list[dict]:
    scope_id = _user_scope_id(user)
    clients = [item for item in _load_clients() if item.get("user_id") == scope_id]
    if not include_inactive:
        clients = [item for item in clients if item.get("activo", True)]
    return _sort_by_updated_desc(clients)


def _ensure_single_workspace_client(user: dict) -> dict:
    clients = _list_user_clients(user)
    if clients:
        return clients[0]
    workspace_name = (user.get("name") or "").strip() or "Mi espacio de trabajo"
    client = _create_client_for_user(
        user=user,
        nombre_razon_social=workspace_name,
        cuit="",
        tipo="espacio_unico",
        observaciones="Espacio unico generado automaticamente para plan individual.",
        activo=True,
    )
    return client


def _get_client_for_user(client_id: str, user: dict) -> dict:
    clean = (client_id or "").strip()
    if not clean:
        raise HTTPException(status_code=400, detail="cliente_id es obligatorio.")
    for item in _load_clients():
        if item.get("id") == clean and item.get("user_id") == _user_scope_id(user):
            return item
    raise HTTPException(status_code=404, detail="Cliente no encontrado.")


def _create_client_for_user(
    user: dict,
    nombre_razon_social: str,
    cuit: str,
    tipo: str,
    observaciones: str,
    activo: bool = True,
) -> dict:
    now = _dt_to_iso(_utcnow())
    client = {
        "id": _new_entity_id("cli"),
        "user_id": _user_scope_id(user),
        "nombre_razon_social": (nombre_razon_social or "").strip(),
        "cuit": _normalize_cuit(cuit),
        "tipo": (tipo or "").strip() or "cliente",
        "observaciones": (observaciones or "").strip(),
        "activo": bool(activo),
        "created_at": now,
        "updated_at": now,
    }
    items = _load_clients()
    items.append(client)
    _save_clients(items)
    return client


def _find_batch_record(batch_id: str) -> dict | None:
    clean = (batch_id or "").strip()
    if not clean:
        return None
    for item in _load_batches_registry():
        if item.get("id") == clean:
            return item
    return None


def _save_batch_record(record: dict) -> dict:
    items = _load_batches_registry()
    updated = []
    found = False
    for item in items:
        if item.get("id") == record.get("id"):
            updated.append(record)
            found = True
        else:
            updated.append(item)
    if not found:
        updated.append(record)
    _save_batches_registry(updated)
    return record


def _upsert_batch_record(user: dict, client: dict, batch_id: str, **changes) -> dict:
    now = _dt_to_iso(_utcnow())
    record = _find_batch_record(batch_id) or {
        "id": batch_id,
        "user_id": _user_scope_id(user),
        "client_id": client.get("id"),
        "created_at": now,
    }
    record.update(changes)
    record["user_id"] = _user_scope_id(user)
    record["client_id"] = client.get("id")
    record["updated_at"] = now
    return _save_batch_record(record)


def _list_batches_for_client(client_id: str) -> list[dict]:
    items = [item for item in _load_batches_registry() if item.get("client_id") == client_id]
    return _sort_by_updated_desc(items)


def _batch_client_id(batch_id: str) -> str | None:
    record = _find_batch_record(batch_id)
    client_id = (record or {}).get("client_id")
    return (client_id or "").strip() or None


def _upsert_comprobante_record(batch_id: str, client_id: str, user: dict, archivo: str, data: dict) -> dict:
    items = _load_comprobantes_registry()
    now = _dt_to_iso(_utcnow())
    record = None
    for item in items:
        if item.get("batch_id") == batch_id and item.get("archivo") == archivo:
            record = item
            break
    if record is None:
        record = {
            "id": _new_entity_id("cbte"),
            "batch_id": batch_id,
            "client_id": client_id,
            "user_id": _user_scope_id(user),
            "archivo": archivo,
            "created_at": now,
        }
        items.append(record)

    record.update(data)
    record["batch_id"] = batch_id
    record["client_id"] = client_id
    record["user_id"] = _user_scope_id(user)
    record["archivo"] = archivo
    record["updated_at"] = now
    _save_comprobantes_registry(items)
    return record


def _register_export_record(
    *,
    user: dict,
    client_id: str,
    batch_id: str,
    export_kind: str,
    file_format: str,
    filename: str,
    extra: dict | None = None,
) -> dict:
    now = _dt_to_iso(_utcnow())
    record = {
        "id": _new_entity_id("exp"),
        "user_id": _user_scope_id(user),
        "client_id": client_id,
        "batch_id": batch_id,
        "export_kind": export_kind,
        "file_format": file_format,
        "filename": filename,
        "created_at": now,
        "updated_at": now,
    }
    if extra:
        record.update(extra)
    items = _load_exports_registry()
    items.append(record)
    _save_exports_registry(items)
    return record


def _session_user(request: Request) -> dict | None:
    email = _normalize_email(request.session.get("user_email"))
    if not email:
        return None
    return _load_users().get(email)


def _current_user(request: Request) -> dict | None:
    if _is_owner_mode_enabled(request):
        owner_user = _owner_bypass_user(request)
        if owner_user:
            return owner_user
    user = _session_user(request)
    if user:
        return user
    return _owner_bypass_user(request)


def _set_session_user(request: Request, user: dict) -> None:
    request.session["user_email"] = _normalize_email(user.get("email"))


def _clear_session_user(request: Request) -> None:
    request.session.pop("user_email", None)
    request.session.pop("last_client_id", None)
    request.session.pop("last_batch_id", None)
    request.session.pop("owner_mode", None)


def _set_owner_mode(request: Request, enabled: bool) -> None:
    if enabled:
        request.session["owner_mode"] = True
        request.session.pop("user_email", None)
    else:
        request.session.pop("owner_mode", None)


def _set_last_client_id(request: Request, client_id: str | None) -> None:
    clean = (client_id or "").strip()
    if clean:
        request.session["last_client_id"] = clean


def _get_last_client_id(request: Request) -> str | None:
    clean = (request.session.get("last_client_id") or "").strip()
    return clean or None


def _set_last_batch_id(request: Request, batch_id: str | None) -> None:
    clean = (batch_id or "").strip()
    if clean:
        request.session["last_batch_id"] = clean


def _get_last_batch_id(request: Request) -> str | None:
    clean = (request.session.get("last_batch_id") or "").strip()
    return clean or None


def _template_context(request: Request, **extra) -> dict:
    user = _current_user(request)
    access = _user_access_state(user)
    single_workspace_mode = _uses_single_workspace(access)
    context = {
        "request": request,
        "current_user": _public_user(user),
        "is_authenticated": bool(user),
        "can_view_reports": bool((access.get("features") or {}).get("reports")),
        "can_manage_clients": bool(_is_accountant_user(user) and not single_workspace_mode),
        "single_workspace_mode": single_workspace_mode,
        "is_accountant": _is_accountant_user(user),
        "owner_free_access": OWNER_FREE_ACCESS and _is_local_request(request),
        "owner_mode_active": _is_owner_mode_enabled(request),
    }
    context.update(extra)
    return context


def _require_user(request: Request) -> dict:
    user = _current_user(request)
    if not user:
        raise HTTPException(status_code=401, detail="Necesitás iniciar sesión.")
    return user


def _require_paid_user(request: Request) -> dict:
    user = _require_user(request)
    access = _user_access_state(user)
    if not access.get("is_paid"):
        raise HTTPException(
            status_code=403,
            detail="Los reportes avanzados están disponibles solo con la suscripción activa.",
        )
    return user


def _require_plan_feature(request: Request, feature: str, detail: str) -> tuple[dict, dict]:
    user = _require_user(request)
    access = _user_access_state(user)
    features = access.get("features") or {}
    if not features.get(feature):
        raise HTTPException(status_code=403, detail=detail)
    return user, access


def _require_accountant_user(request: Request) -> dict:
    user = _require_user(request)
    if not _is_accountant_user(user):
        raise HTTPException(status_code=403, detail="Esta seccion esta disponible solo para contadores.")
    return user


def _ensure_page_user(request: Request):
    user = _current_user(request)
    if user:
        return user
    return RedirectResponse("/registro", status_code=303)


def _batch_owner_path(batch_base_dir: Path) -> Path:
    return batch_base_dir / "owner.json"


def _read_batch_owner(batch_base_dir: Path) -> dict:
    return _load_json_file(_batch_owner_path(batch_base_dir), {})


def _write_batch_owner(batch_base_dir: Path, user: dict, client: dict | None = None) -> None:
    if user.get("owner_bypass"):
        return
    owner_path = _batch_owner_path(batch_base_dir)
    current = _load_json_file(owner_path, {}) if owner_path.exists() else {}
    _save_json_file(
        owner_path,
        {
            **current,
            "email": _normalize_email(user.get("email")),
            "name": user.get("name") or "",
            "client_id": (client or {}).get("id"),
            "client_nombre": (client or {}).get("nombre_razon_social"),
            "created_at": current.get("created_at") or _dt_to_iso(_utcnow()),
        },
    )


def _assert_batch_access(batch_id: str, user: dict) -> None:
    if user.get("owner_bypass"):
        return
    record = _find_batch_record(batch_id)
    if record:
        if record.get("user_id") != _user_scope_id(user):
            raise HTTPException(status_code=403, detail="Este lote pertenece a otro usuario.")
        client_id = (record.get("client_id") or "").strip()
        if client_id:
            _get_client_for_user(client_id, user)
        return
    batch_base_dir = _batch_base_dir(batch_id)
    owner = _read_batch_owner(batch_base_dir)
    owner_email = _normalize_email(owner.get("email"))
    current_email = _normalize_email(user.get("email"))
    if owner_email and owner_email != current_email:
        raise HTTPException(status_code=403, detail="Este lote pertenece a otro usuario.")


def _register_demo_user(name: str, email: str, password: str, role: str) -> dict:
    user, error = auth_create_user(name=name, email=email, password=password, role=role)
    if error or not user:
        raise HTTPException(status_code=400, detail=error or "No se pudo crear el usuario.")
    return user


def _save_user(user: dict) -> dict:
    users = _load_users()
    user["updated_at"] = _dt_to_iso(_utcnow())
    users[_normalize_email(user.get("email"))] = user
    _save_users(users)
    return user


def _activate_paid_plan(email: str, payment_id: str | None = None, plan_key: str = "estudio") -> dict:
    try:
        return billing_activate_subscription(
            email,
            plan_key=plan_key,
            payment_id=payment_id,
            paid_access_days=PAID_ACCESS_DAYS,
        )
    except ValueError as exc:
        raise HTTPException(status_code=404, detail=str(exc))


def _activate_pdf_pack(email: str, pack_key: str, payment_id: str | None = None) -> dict:
    pack = PDF_PACK_DEFINITIONS.get((pack_key or "").strip().lower())
    if not pack:
        raise HTTPException(status_code=400, detail="Pack invalido.")
    users = _load_users()
    norm_email = _normalize_email(email)
    user = users.get(norm_email)
    if not user:
        raise HTTPException(status_code=404, detail="Usuario no encontrado.")
    now = _utcnow()
    month_key = _current_month_key()
    credits = user.get("extra_pdf_credits") or {}
    if not isinstance(credits, dict):
        credits = {}
    credits[month_key] = int(credits.get(month_key, 0) or 0) + int(pack.get("pdfs") or 0)
    user["extra_pdf_credits"] = credits
    user["last_payment_id"] = payment_id
    user["updated_at"] = _dt_to_iso(now)
    users[norm_email] = user
    _save_users(users)
    return user


def _mercado_pago_request(method: str, path: str, payload: dict | None = None) -> dict:
    if not MP_ACCESS_TOKEN:
        raise HTTPException(status_code=500, detail="Falta configurar MP_ACCESS_TOKEN.")

    data = None
    headers = {
        "Authorization": f"Bearer {MP_ACCESS_TOKEN}",
        "Accept": "application/json",
    }
    if payload is not None:
        data = json.dumps(payload).encode("utf-8")
        headers["Content-Type"] = "application/json"

    req = urllib.request.Request(
        url=f"https://api.mercadopago.com{path}",
        data=data,
        headers=headers,
        method=method.upper(),
    )
    try:
        with urllib.request.urlopen(req, timeout=20) as resp:
            return json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as exc:
        body = exc.read().decode("utf-8", errors="ignore")
        raise HTTPException(status_code=502, detail=f"Mercado Pago devolvió error: {body or exc.reason}")
    except Exception as exc:
        raise HTTPException(status_code=502, detail=f"No se pudo conectar con Mercado Pago: {exc}")


def _create_checkout_preference(user: dict, plan_key: str) -> dict:
    clean_plan = billing_normalize_plan_key(plan_key or "growth")
    if clean_plan not in {"basic", "growth", "enterprise"}:
        raise HTTPException(status_code=400, detail="Plan invalido.")
    plan_name = billing_plan_definition(clean_plan).get("label") or clean_plan.title()
    payload = {
        "items": [
            {
                "title": f"{MP_PLAN_NAME} - {plan_name}",
                "description": f"Acceso pago a Pimex Agro ({plan_name}) luego del demo.",
                "quantity": 1,
                "currency_id": "ARS",
                "unit_price": MP_SUBSCRIPTION_PRICE,
            }
        ],
        "payer": {
            "email": user.get("email"),
            "name": user.get("name") or "",
        },
        "external_reference": f"{_normalize_email(user.get('email'))}|{clean_plan}",
        "back_urls": {
            "success": f"{APP_BASE_URL}/billing/resultado",
            "pending": f"{APP_BASE_URL}/billing/resultado",
            "failure": f"{APP_BASE_URL}/billing/resultado",
        },
        "auto_return": "approved",
        "statement_descriptor": "PIMEXAGRO",
    }
    return _mercado_pago_request("POST", "/checkout/preferences", payload)


def _create_pack_checkout_preference(user: dict, pack_key: str) -> dict:
    pack = PDF_PACK_DEFINITIONS.get((pack_key or "").strip().lower())
    if not pack:
        raise HTTPException(status_code=400, detail="Pack invalido.")
    payload = {
        "items": [
            {
                "title": f"Pimex Agro - {pack['label']}",
                "description": f"Pack adicional de {pack['pdfs']} PDFs para ampliar el cupo mensual.",
                "quantity": 1,
                "currency_id": "ARS",
                "unit_price": float(pack["checkout_price"]),
            }
        ],
        "payer": {
            "email": user.get("email"),
            "name": user.get("name") or "",
        },
        "external_reference": f"{_normalize_email(user.get('email'))}|pack:{pack_key}",
        "back_urls": {
            "success": f"{APP_BASE_URL}/billing/resultado",
            "pending": f"{APP_BASE_URL}/billing/resultado",
            "failure": f"{APP_BASE_URL}/billing/resultado",
        },
        "auto_return": "approved",
        "statement_descriptor": "PIMEXAGRO",
    }
    return _mercado_pago_request("POST", "/checkout/preferences", payload)


def _client_stats(client: dict) -> dict:
    batches = _list_batches_for_client(client.get("id"))
    total_lotes = len(batches)
    last_batch = batches[0] if batches else None
    last_processed_at = None
    status_label = "Sin procesar"
    if last_batch:
        last_processed_at = last_batch.get("processed_at") or last_batch.get("updated_at")
        errores = int(last_batch.get("ocr_errores", 0) or 0)
        procesados = int(last_batch.get("ocr_listos", 0) or 0)
        if errores > 0:
            status_label = "Errores"
        elif procesados > 0:
            status_label = "Completo"
        else:
            status_label = "Sin procesar"
    return {
        "lotes": total_lotes,
        "ultimo_procesamiento": last_processed_at,
        "estado_label": status_label,
        "ultimo_lote": last_batch,
    }


def _client_detail_payload(client: dict) -> dict:
    stats = _client_stats(client)
    batches = _list_batches_for_client(client.get("id"))
    periods = _client_periods_payload(client.get("id"))
    exports = [
        item for item in _sort_by_updated_desc(_load_exports_registry())
        if item.get("client_id") == client.get("id")
    ][:10]
    active_batch = next((item for item in batches if item.get("status") in {"uploaded", "processing", "processed", "exported"}), None)
    return {
        "client": client,
        "stats": stats,
        "batches": batches[:10],
        "periods": periods,
        "exports": exports,
        "active_batch": active_batch,
    }


def _short_date_label(value: str | None) -> str:
    parsed = _dt_from_iso(value)
    if not parsed:
        return "-"
    return parsed.astimezone().strftime("%d/%m/%Y")


def _short_datetime_label(value: str | None) -> str:
    parsed = _dt_from_iso(value)
    if not parsed:
        return "-"
    return parsed.astimezone().strftime("%d/%m/%Y %H:%M")


def _batch_status_label(record: dict) -> str:
    status = (record.get("status") or "").strip().lower()
    errores = int(record.get("ocr_errores", 0) or 0)
    listos = int(record.get("ocr_listos", 0) or 0)
    if status == "exported":
        return "Exportado"
    if errores > 0:
        return "Pendiente revision"
    if listos > 0:
        return "Procesado"
    if status == "processing":
        return "En proceso"
    if status == "uploaded":
        return "Cargado"
    return "Sin procesar"


def _dashboard_mode(user: dict, access: dict) -> str:
    if user.get("owner_bypass") or access.get("is_paid"):
        return "subscribed"
    if access.get("can_upload"):
        return "trial"
    return "free"


def _dashboard_processing_href(request: Request, clients: list[dict]) -> str:
    last_client_id = _get_last_client_id(request)
    if last_client_id and any(item.get("id") == last_client_id for item in clients):
        return f"/clientes/{last_client_id}"
    if clients:
        return f"/clientes/{clients[0].get('id')}"
    return "/clientes"


def _dashboard_processed_this_month(user: dict) -> int:
    scope_id = _user_scope_id(user)
    now_month = _utcnow().strftime("%Y-%m")
    total = 0
    for batch in _load_batches_registry():
        if batch.get("user_id") != scope_id:
            continue
        ref = _dt_from_iso(batch.get("processed_at")) or _dt_from_iso(batch.get("updated_at")) or _dt_from_iso(batch.get("created_at"))
        if not ref or ref.strftime("%Y-%m") != now_month:
            continue
        total += int(batch.get("ocr_listos", 0) or 0)
    return total


def _read_batch_cached_rows(batch_id: str) -> list[dict]:
    batch_base_dir = _batch_base_dir(batch_id)
    cache_dir = batch_base_dir / "ocr_cache"
    if not cache_dir.exists():
        return []
    rows: list[dict] = []
    for cache_file in sorted(cache_dir.glob("*.json")):
        try:
            cached = json.loads(cache_file.read_text(encoding="utf-8")) or {}
            rows.append(cached.get("arca", cached))
        except Exception:
            continue
    return rows


def _sum_gastos_from_cached_row(a: dict) -> float:
    fila = _build_gastos_compras_row(a)
    if fila is None:
        return 0.0
    return (
        float(fila.neto_105 or 0)
        + float(fila.iva_105 or 0)
        + float(fila.neto_21 or 0)
        + float(fila.iva_21 or 0)
        + float(getattr(fila, "importe_otros_tributos", None) or 0)
    )


def _dashboard_latest_period_summary(client: dict | None) -> dict | None:
    if not client:
        return None
    for batch in _list_batches_for_client(client.get("id")):
        period_key = _infer_batch_period(batch)
        if not period_key:
            continue
        rows = _read_batch_cached_rows(batch.get("id"))
        if not rows:
            continue
        ventas_netas = 0.0
        gastos_total = 0.0
        for row in rows:
            ventas_netas += float(_money(row.get("neto_105")) or 0) + float(_money(row.get("neto_21")) or 0)
            gastos_total += _sum_gastos_from_cached_row(row)
        return {
            "period_key": period_key,
            "period_label": _human_period_label(period_key),
            "ventas_netas": round(ventas_netas, 2),
            "gastos_total": round(gastos_total, 2),
        }
    return None


def _dashboard_batch_period_summary(batch: dict | None) -> dict | None:
    if not batch:
        return None
    period_key = _infer_batch_period(batch)
    rows = _read_batch_cached_rows(batch.get("id"))
    if not period_key or not rows:
        return None
    ventas_netas = 0.0
    gastos_total = 0.0
    for row in rows:
        ventas_netas += float(_money(row.get("neto_105")) or 0) + float(_money(row.get("neto_21")) or 0)
        gastos_total += _sum_gastos_from_cached_row(row)
    return {
        "period_key": period_key,
        "period_label": _human_period_label(period_key),
        "ventas_netas": round(ventas_netas, 2),
        "gastos_total": round(gastos_total, 2),
        "procesadas": int(batch.get("ocr_listos", 0) or 0),
    }


def _dashboard_recent_activity(user: dict, clients: list[dict]) -> list[dict]:
    scope_id = _user_scope_id(user)
    clients_by_id = {item.get("id"): item for item in clients}
    events = []

    for batch in _load_batches_registry():
        if batch.get("user_id") != scope_id:
            continue
        ref = _dt_from_iso(batch.get("updated_at")) or _dt_from_iso(batch.get("created_at"))
        if not ref:
            continue
        client = clients_by_id.get(batch.get("client_id")) or {}
        status_label = _batch_status_label(batch)
        title = "Liquidacion procesada" if int(batch.get("ocr_listos", 0) or 0) > 0 else "Proceso iniciado"
        events.append(
            {
                "sort_at": ref,
                "title": title,
                "client_name": client.get("nombre_razon_social") or "Cliente sin nombre",
                "period_label": _human_period_label(_infer_batch_period(batch)),
                "status_label": status_label,
                "date_label": ref.astimezone().strftime("%d/%m/%Y"),
                "href": f"/clientes/{client.get('id')}" if client.get("id") else "/clientes",
            }
        )

    for export in _load_exports_registry():
        if export.get("user_id") != scope_id:
            continue
        ref = _dt_from_iso(export.get("updated_at")) or _dt_from_iso(export.get("created_at"))
        if not ref:
            continue
        client = clients_by_id.get(export.get("client_id")) or {}
        fmt = ((export.get("file_format") or "").strip() or "archivo").upper()
        kind = (export.get("export_kind") or "").strip().lower()
        status_label = f"{fmt} listo"
        if kind == "reporte_origen_destino":
            title = "Reporte exportado"
        elif kind == "comprobantes_filtrados":
            title = "Exportacion filtrada"
        else:
            title = "Exportacion generada"
        events.append(
            {
                "sort_at": ref,
                "title": title,
                "client_name": client.get("nombre_razon_social") or "Cliente sin nombre",
                "period_label": _human_period_label(export.get("period") or (_infer_batch_period(_find_batch_record(export.get("batch_id")) or {}) or "")),
                "status_label": status_label,
                "date_label": ref.astimezone().strftime("%d/%m/%Y"),
                "href": f"/clientes/{client.get('id')}" if client.get("id") else "/clientes",
            }
        )

    events.sort(key=lambda item: item.get("sort_at") or datetime.min.replace(tzinfo=timezone.utc), reverse=True)
    return events[:6]


def _dashboard_recent_clients_summary(user: dict, clients: list[dict]) -> list[dict]:
    scope_id = _user_scope_id(user)
    clients_by_id = {item.get("id"): item for item in clients}
    latest_by_client: dict[str, dict] = {}

    for batch in _load_batches_registry():
        if batch.get("user_id") != scope_id:
            continue
        client_id = (batch.get("client_id") or "").strip()
        if not client_id:
            continue
        ref = _dt_from_iso(batch.get("updated_at")) or _dt_from_iso(batch.get("created_at"))
        if not ref:
            continue
        current = latest_by_client.get(client_id)
        current_ref = None
        if current:
            current_ref = _dt_from_iso(current.get("updated_at")) or _dt_from_iso(current.get("created_at"))
        if current is None or (current_ref and ref > current_ref) or current_ref is None:
            latest_by_client[client_id] = batch

    items = []
    for client_id, batch in latest_by_client.items():
        client = clients_by_id.get(client_id) or {}
        summary = _dashboard_batch_period_summary(batch)
        if not summary:
            continue
        ref = _dt_from_iso(batch.get("updated_at")) or _dt_from_iso(batch.get("created_at"))
        items.append(
            {
                "sort_at": ref,
                "client_name": client.get("nombre_razon_social") or "Cliente sin nombre",
                "period_label": summary.get("period_label") or "-",
                "procesadas": int(summary.get("procesadas", 0) or 0),
                "ventas_netas": float(summary.get("ventas_netas", 0) or 0),
                "gastos_total": float(summary.get("gastos_total", 0) or 0),
                "href": f"/clientes/{client_id}",
            }
        )

    items.sort(key=lambda item: item.get("sort_at") or datetime.min.replace(tzinfo=timezone.utc), reverse=True)
    return items[:5]


def _dashboard_payload(request: Request, user: dict) -> dict:
    access = _user_access_state(user)
    mode = _dashboard_mode(user, access)
    features = access.get("features") or {}
    single_workspace_mode = _uses_single_workspace(access)
    has_history = bool(features.get("history"))
    has_reports = bool(features.get("reports"))
    workspace_display_name = "Espacio principal" if single_workspace_mode else ""
    clients = _list_user_clients(user, include_inactive=False)
    processing_href = _dashboard_processing_href(request, clients)
    processed_this_month = _dashboard_processed_this_month(user)
    current_client = next((item for item in clients if item.get("id") == _get_last_client_id(request)), None)
    if single_workspace_mode and not current_client and clients:
        current_client = clients[0]
    client_count = len(clients)
    quota_total = int(access.get("quota_total", 0) or 0)
    quota_used = int(access.get("quota_used", 0) or 0)
    quota_remaining = int(access.get("quota_remaining", 0) or 0)
    progress_percent = 0
    if quota_total > 0:
        progress_percent = max(0, min(100, round((quota_used / quota_total) * 100)))

    usage_summary = (
        f"{quota_used} de {quota_total} liquidaciones usadas"
        if quota_total > 0
        else "Acceso libre para seguir probando la plataforma"
    )
    usage_note = (
        f"Te quedan {quota_remaining} liquidaciones disponibles."
        if quota_total > 0
        else "No tenes limite activo en este modo."
    )

    if mode in {"trial", "free"}:
        summary_cards = [
            {"label": "Liquidaciones usadas", "value": f"{quota_used} / {quota_total or DEMO_LIQUIDACIONES}", "meta": "consumo actual", "tone": "green"},
            {"label": "Liquidaciones disponibles", "value": str(quota_remaining), "meta": "saldo restante", "tone": "neutral"},
            {"label": "Clientes activos", "value": str(client_count), "meta": "en tu espacio", "tone": "neutral"},
            {"label": "Estado del plan", "value": "Prueba gratis" if mode == "trial" else "Sin suscripcion", "meta": access.get("plan_label") or "-", "tone": "soft"},
        ]
    else:
        monthly_capacity = quota_total if quota_total > 0 else "Libre"
        available_capacity = quota_remaining if quota_total > 0 else "Libre"
        if single_workspace_mode:
            summary_cards = [
                {"label": "PDFs procesados", "value": str(processed_this_month), "meta": "PDFs procesados", "tone": "green"},
                {"label": "Restantes", "value": str(available_capacity), "meta": "restantes", "tone": "soft"},
                {"label": "Capacidad del plan", "value": str(monthly_capacity), "meta": "Por mes", "tone": "warm"},
                {"label": "Uso del mes", "value": f"{quota_used} / {quota_total}", "meta": "Uso del mes", "tone": "accent"},
            ]
        else:
            summary_cards = [
                {"label": "Clientes activos", "value": str(client_count), "meta": "espacios en uso", "tone": "green"},
                {"label": "Liquidaciones este mes", "value": str(processed_this_month), "meta": "procesadas este mes", "tone": "neutral"},
                {"label": "Capacidad mensual", "value": str(monthly_capacity), "meta": "incluidas en tu plan", "tone": "neutral"},
                {"label": "Disponible", "value": str(available_capacity), "meta": "saldo del periodo", "tone": "soft"},
            ]

    quick_actions = [
        {
            "title": "Espacio de trabajo" if single_workspace_mode else "Clientes",
            "description": "Accede a tu espacio operativo principal." if single_workspace_mode else "Gestiona espacios de trabajo y accede a cada cliente.",
            "href": processing_href if single_workspace_mode else "/clientes",
            "badge": "Unico" if single_workspace_mode else (f"{client_count} activo(s)" if client_count else "Crear primero"),
            "locked": False,
        },
        {
            "title": "Procesamientos",
            "description": "Carga PDFs y continua donde dejaste el ultimo periodo.",
            "href": processing_href,
            "badge": "Acceso rapido",
            "locked": False,
        },
        {
            "title": "Historial",
            "description": "Consulta periodos ya procesados y sus exportaciones.",
            "href": processing_href if has_history else "/planes",
            "badge": "Por periodo" if has_history else "Disponible en Plan Crecimiento",
            "locked": not has_history,
        },
        {
            "title": "Reportes",
            "description": "Origen, destino y vistas avanzadas de analisis.",
            "href": "/reportes" if has_reports else "/planes",
            "badge": "" if has_reports else "Disponible en Plan Crecimiento",
            "locked": not has_reports,
        },
        {
            "title": "Plan y consumo",
            "description": "Revisa cupo, estado actual y lo que incluye tu cuenta.",
            "href": "/planes",
            "badge": access.get("plan_label") or "-",
            "locked": False,
        },
    ]

    included_features = [
        {"label": "Procesamiento de PDFs y exportacion CSV/TXT", "available": True},
        {"label": "Historial por periodo", "available": has_history},
        {"label": "Gestion multi-cliente", "available": int(access.get("client_limit", 0) or 0) > 1},
        {"label": "Reportes avanzados", "available": has_reports},
    ]

    payload = {
        "mode": mode,
        "welcome_name": (user.get("name") or "").strip(),
        "role_label": _role_label(user.get("role")),
        "summary_cards": summary_cards,
        "usage": {
            "badge": access.get("plan_label") or "-",
            "title": "Plan y consumo",
            "summary": usage_summary,
            "note": usage_note,
            "used": quota_used,
            "total": quota_total,
            "remaining": quota_remaining,
            "progress_percent": progress_percent,
            "status_text": access.get("status_text") or "",
        },
        "primary_action": {
            "title": "Proba Pimex Agro con hasta 10 liquidaciones incluidas",
            "body": "Procesa PDFs, exporta CSV y TXT y conoce el flujo completo de trabajo.",
            "button_label": "Ir a procesar liquidaciones",
            "button_href": processing_href,
        },
        "upgrade_cta": {
            "title": "Desbloquea la version completa",
            "items": [
                "gestion multi-cliente",
                "mas capacidad mensual",
                "historial completo",
                "reportes avanzados",
            ],
            "button_label": "Ver planes",
            "button_href": "/planes",
        },
        "subscribed_actions": (
            [
                {"title": "Procesar PDFs", "description": "Subi el periodo, analiza el lote y continua el flujo operativo.", "href": processing_href},
                {"title": "Exportaciones", "description": "Accede a CSV equivalentes a ARCA y TXT para Libro IVA Digital.", "href": processing_href},
                {"title": "Plan y consumo", "description": "Revisa cupo mensual, estado del plan y funcionalidades incluidas.", "href": "/planes"},
            ]
            if single_workspace_mode
            else [
                {"title": "Procesar liquidaciones", "description": "Entra al flujo operativo del cliente activo.", "href": processing_href},
                {"title": "Ver clientes", "description": "Administra multiples clientes y su documentacion.", "href": "/clientes"},
                {"title": "Consultar historial", "description": "Revisa periodos previos y comprobantes guardados.", "href": processing_href},
                {"title": "Abrir reportes", "description": "Visualiza reportes y exportaciones avanzadas.", "href": "/reportes" if has_reports else "/planes"},
            ]
        ),
        "recent_activity": _dashboard_recent_activity(user, clients),
        "recent_clients_summary": _dashboard_recent_clients_summary(user, clients) if not single_workspace_mode else [],
        "quick_actions": quick_actions,
        "plan_features": included_features,
        "processing_href": processing_href,
        "current_client_name": workspace_display_name or (current_client or {}).get("nombre_razon_social") or "",
        "workspace_display_name": workspace_display_name,
        "latest_period_summary": _dashboard_latest_period_summary(current_client),
        "single_workspace_mode": single_workspace_mode,
        "clients_preview": [
            {
                "id": item.get("id"),
                "name": workspace_display_name or item.get("nombre_razon_social") or "Cliente",
                "href": f"/clientes/{item.get('id')}",
                "is_active": item.get("id") == ((current_client or {}).get("id") or _get_last_client_id(request)),
            }
            for item in clients[:6]
        ],
    }
    return payload


def _pricing_payload(request: Request) -> dict:
    user = _current_user(request)
    access = _user_access_state(user)
    is_authenticated = bool(user)
    return {
        "current_plan_key": access.get("plan") or "anon",
        "current_plan_label": access.get("plan_label") or "Invitado",
        "checkout_enabled": bool(access.get("checkout_enabled")),
        "checkout_message": access.get("checkout_message") or "",
        "plans": [
            {
                "key": "basic",
                "name": "Basic",
                "price": "29 USD",
                "period": "/ mes",
                "description": "Ideal para un uso individual, con un espacio simple de trabajo y operacion controlada.",
                "badge": "",
                "cta_label": "Elegir plan",
                "cta_style": "outline",
                "features": [
                    "Espacio unico de trabajo",
                    "Hasta 80 PDFs por mes",
                    "Procesamiento de liquidaciones en PDF",
                    "Exportacion CSV",
                    "Exportacion TXT",
                    "Sin gestion de cartera de clientes",
                    "Sin base de datos historica",
                    "Sin filtros avanzados",
                    "Sin reportes",
                    "Soporte por mail",
                ],
            },
            {
                "key": "growth",
                "name": "Growth",
                "price": "69 USD",
                "period": "/ mes",
                "description": "Pensado para contadores y estudios que necesitan operar con multiples clientes, historial real y reportes.",
                "badge": "Mas elegido",
                "cta_label": "Elegir plan",
                "cta_style": "solid",
                "features": [
                    "Gestion de hasta 15 clientes",
                    "Hasta 200 PDFs por mes",
                    "Procesamiento de liquidaciones en PDF",
                    "Exportacion CSV",
                    "Exportacion TXT",
                    "Exportacion Excel",
                    "Guardado en base de datos",
                    "Historial por periodo",
                    "Filtros por cliente, comprobante y periodo",
                    "Reportes de ventas",
                    "Reportes de origen / destino",
                    "Soporte prioritario",
                ],
            },
            {
                "key": "enterprise",
                "name": "Enterprise",
                "price": "Solicitar presupuesto",
                "period": "",
                "description": "Para estudios o equipos con una operacion mas intensiva.",
                "badge": "",
                "cta_label": "Solicitar presupuesto",
                "cta_style": "outline",
                "features": [
                    "Pensado para necesidades que superan el esquema estandar del plan Crecimiento",
                    "Capacidad y condiciones personalizadas segun uso",
                    "Ideal para casos de procesamiento recurrente de mayor escala",
                ],
            },
        ],
        "packs": [
            {
                "key": key,
                "label": pack["label"],
                "price": pack["price_label"],
                "cta_label": "Comprar pack",
            }
            for key, pack in PDF_PACK_DEFINITIONS.items()
        ],
        "disclaimer": "Si necesitas mas capacidad mensual, podes ampliar tu cupo con packs adicionales de procesamiento o solicitar un presupuesto personalizado.",
        "is_authenticated": is_authenticated,
    }


def _period_from_iso_date(value: str | None) -> str | None:
    raw = (value or "").strip()
    if not raw:
        return None
    try:
        if re.fullmatch(r"\d{2}/\d{2}/\d{4}", raw):
            parsed = datetime.strptime(raw, "%d/%m/%Y")
        elif re.fullmatch(r"\d{2}-\d{2}-\d{4}", raw):
            parsed = datetime.strptime(raw, "%d-%m-%Y")
        elif "T" in raw:
            parsed = datetime.fromisoformat(raw.replace("Z", "+00:00"))
        else:
            parsed = datetime.strptime(raw, "%Y-%m-%d")
    except Exception:
        return None
    return parsed.strftime("%Y-%m")


def _fecha_sort_components(value: str | None) -> tuple[int, int, int]:
    raw = (value or "").strip()
    if not raw:
        return (9999, 12, 31)
    try:
        if re.fullmatch(r"\d{2}/\d{2}/\d{4}", raw):
            parsed = datetime.strptime(raw, "%d/%m/%Y")
        elif re.fullmatch(r"\d{2}-\d{2}-\d{4}", raw):
            parsed = datetime.strptime(raw, "%d-%m-%Y")
        elif "T" in raw:
            parsed = datetime.fromisoformat(raw.replace("Z", "+00:00"))
        else:
            parsed = datetime.strptime(raw, "%Y-%m-%d")
        return (parsed.year, parsed.month, parsed.day)
    except Exception:
        return (9999, 12, 31)


def _comprobante_sort_key(item: dict):
    return (
        _fecha_sort_components(item.get("fecha_emision")),
        item.get("numero_comprobante") or "",
        item.get("archivo") or "",
    )


def _list_client_comprobantes(client_id: str) -> list[dict]:
    items = [
        item for item in _load_comprobantes_registry()
        if item.get("client_id") == client_id
    ]
    return sorted(items, key=_comprobante_sort_key)


def _filter_client_comprobantes(
    client_id: str,
    *,
    period: str | None = None,
    buyer: str | None = None,
    comprobante_number: str | None = None,
    batch_id: str | None = None,
) -> dict:
    period_clean = (period or "").strip()
    buyer_clean = (buyer or "").strip().lower()
    number_clean = (comprobante_number or "").strip().lower()
    number_digits = _normalize_comprobante_number(comprobante_number)
    batch_clean = (batch_id or "").strip()

    items = _list_client_comprobantes(client_id)
    available_periods = sorted(
        {
            period_value for period_value in (_period_from_iso_date(item.get("fecha_emision")) for item in items)
            if period_value
        },
        reverse=True,
    )
    available_buyers = sorted(
        {
            (item.get("denominacion_comprador") or "").strip()
            for item in items
            if (item.get("denominacion_comprador") or "").strip()
        }
    )

    filtered = []
    for item in items:
        item_period = _period_from_iso_date(item.get("fecha_emision"))
        item_buyer = (item.get("denominacion_comprador") or "").strip().lower()
        item_number = (item.get("numero_comprobante") or "").strip().lower()
        item_number_digits = _normalize_comprobante_number(item.get("numero_comprobante"))
        item_batch = (item.get("batch_id") or "").strip()

        if period_clean and item_period != period_clean:
            continue
        if buyer_clean and buyer_clean not in item_buyer:
            continue
        if number_clean and number_clean not in item_number and (not number_digits or number_digits not in item_number_digits):
            continue
        if batch_clean and item_batch != batch_clean:
            continue
        filtered.append(item)

    return {
        "items": filtered,
        "total": len(filtered),
        "available_periods": available_periods,
        "available_buyers": available_buyers[:50],
        "filters": {
            "period": period_clean,
            "buyer": buyer or "",
            "comprobante_number": comprobante_number or "",
            "batch_id": batch_clean,
        },
    }


def _normalize_period(value: str | None) -> str | None:
    raw = (value or "").strip()
    if not raw:
        return None
    if re.fullmatch(r"\d{4}-\d{2}", raw):
        return raw
    if re.fullmatch(r"\d{2}/\d{4}", raw):
        month, year = raw.split("/", 1)
        return f"{year}-{month}"
    return None


def _normalize_comprobante_number(value: str | None) -> str:
    return "".join(ch for ch in str(value or "") if ch.isdigit())


def _human_period_label(period: str | None) -> str:
    clean = _normalize_period(period)
    if not clean:
        return "Sin periodo"
    year, month = clean.split("-", 1)
    month_names = {
        "01": "Enero",
        "02": "Febrero",
        "03": "Marzo",
        "04": "Abril",
        "05": "Mayo",
        "06": "Junio",
        "07": "Julio",
        "08": "Agosto",
        "09": "Septiembre",
        "10": "Octubre",
        "11": "Noviembre",
        "12": "Diciembre",
    }
    return f"{month_names.get(month, month)} {year}"


def _infer_batch_period(record: dict) -> str | None:
    clean = _normalize_period(record.get("period"))
    if clean:
        return clean
    periods = sorted(
        {
            period_value for period_value in (
                _period_from_iso_date(item.get("fecha_emision"))
                for item in _load_comprobantes_registry()
                if item.get("batch_id") == record.get("id")
            )
            if period_value
        }
    )
    return periods[0] if periods else None


def _find_batch_for_client_period(client_id: str, period: str) -> dict | None:
    period_clean = _normalize_period(period)
    if not period_clean:
        return None
    for record in _list_batches_for_client(client_id):
        if _infer_batch_period(record) == period_clean:
            return record
    return None


def _client_periods_payload(client_id: str) -> list[dict]:
    grouped: dict[str, dict] = {}
    for batch in _list_batches_for_client(client_id):
        period_key = _infer_batch_period(batch) or "sin-periodo"
        bucket = grouped.get(period_key)
        if bucket is None:
            bucket = {
                "period_key": period_key,
                "period_label": _human_period_label(period_key),
                "pdf_count": 0,
                "ocr_listos": 0,
                "ocr_errores": 0,
                "status": batch.get("status") or "-",
                "batch_id": batch.get("id"),
                "updated_at": batch.get("updated_at"),
            }
            grouped[period_key] = bucket

        bucket["pdf_count"] += int(batch.get("pdf_count", 0) or 0)
        bucket["ocr_listos"] += int(batch.get("ocr_listos", 0) or 0)
        bucket["ocr_errores"] += int(batch.get("ocr_errores", 0) or 0)
        if (_dt_from_iso(batch.get("updated_at")) or datetime.min.replace(tzinfo=timezone.utc)) > (
            _dt_from_iso(bucket.get("updated_at")) or datetime.min.replace(tzinfo=timezone.utc)
        ):
            bucket["status"] = batch.get("status") or bucket["status"]
            bucket["batch_id"] = batch.get("id")
            bucket["updated_at"] = batch.get("updated_at")

    return sorted(grouped.values(), key=lambda item: item.get("period_key") or "", reverse=True)


def _report_clients_payload(user: dict) -> list[dict]:
    clients = _sort_by_updated_desc(_list_user_clients(user, include_inactive=False))
    payload: list[dict] = []
    for client in clients:
        payload.append(
            {
                "id": client.get("id"),
                "name": client.get("nombre_razon_social") or "Cliente sin nombre",
                "cuit": client.get("cuit") or "",
                "periods": [
                    {
                        "period_key": item.get("period_key"),
                        "period_label": item.get("period_label"),
                        "batch_id": item.get("batch_id"),
                    }
                    for item in _client_periods_payload(client.get("id"))
                    if item.get("period_key") and item.get("period_key") != "sin-periodo"
                ],
            }
        )
    return payload


def _resolve_report_batch(
    user: dict,
    *,
    client_id: str | None = None,
    period: str | None = None,
    batch_id: str | None = None,
) -> tuple[dict | None, dict | None]:
    clients = {item.get("id"): item for item in _list_user_clients(user, include_inactive=False)}
    selected_client_id = (client_id or "").strip() or None
    if not selected_client_id:
        selected_client_id = next(iter(clients.keys()), None)
    client = clients.get(selected_client_id) if selected_client_id else None
    if not client:
        return None, None

    selected_batch_id = (batch_id or "").strip() or None
    if selected_batch_id:
        try:
            _assert_batch_access(selected_batch_id, user)
            batch = _find_batch_record(selected_batch_id)
            if batch and batch.get("client_id") == client.get("id"):
                return client, batch
        except HTTPException:
            pass

    period_clean = _normalize_period(period)
    if period_clean:
        batch = _find_batch_for_client_period(client.get("id"), period_clean)
        if batch:
            return client, batch

    batches = _list_batches_for_client(client.get("id"))
    return client, (batches[0] if batches else None)


def _build_sales_report_rows(rows: list[dict]) -> list[dict]:
    items: list[dict] = []
    for row in rows:
        neto = float(_money(row.get("neto_105")) or 0) + float(_money(row.get("neto_21")) or 0)
        iva = float(_money(row.get("iva_105")) or 0) + float(_money(row.get("iva_21")) or 0)
        no_gravado = float(_money(row.get("importe_no_gravado")) or 0)
        total = neto + iva + no_gravado
        items.append(
            {
                "fecha": _safe_str(row.get("fecha_emision")),
                "cliente": _safe_str(row.get("denominacion_comprador") or row.get("denominacion")),
                "tipo_comprobante": _safe_str(row.get("tipo_comprobante") or row.get("tipo")),
                "comprobante": _safe_str(row.get("numero_comprobante") or row.get("nro")),
                "neto": round(neto, 2),
                "iva": round(iva, 2),
                "total": round(total, 2),
                "archivo": _safe_str(row.get("pdf")),
                "origen": _safe_str((row.get("reportes") or {}).get("origen") or row.get("origen")),
                "destino": _safe_str((row.get("reportes") or {}).get("destino") or row.get("destino")),
            }
        )
    return sorted(
        items,
        key=lambda item: (
            _fecha_sort_components(item.get("fecha")),
            item.get("comprobante") or "",
            item.get("archivo") or "",
        ),
    )


def _build_purchases_report_rows(rows: list[dict]) -> list[dict]:
    items: list[dict] = []
    for row in rows:
        fila = _build_gastos_compras_row(row)
        if fila is None:
            continue
        neto = float(fila.neto_105 or 0) + float(fila.neto_21 or 0)
        iva = float(fila.iva_105 or 0) + float(fila.iva_21 or 0)
        otros = float(fila.importe_otros_tributos or 0)
        items.append(
            {
                "fecha": _safe_str(fila.fecha_emision),
                "proveedor": _safe_str(fila.denominacion_comprador),
                "tipo_comprobante": "Compras / gastos",
                "comprobante": _safe_str(fila.numero_comprobante),
                "neto": round(neto, 2),
                "iva": round(iva, 2),
                "otros_tributos": round(otros, 2),
                "total": round(neto + iva + otros, 2),
            }
        )
    return sorted(
        items,
        key=lambda item: (
            _fecha_sort_components(item.get("fecha")),
            item.get("comprobante") or "",
            item.get("proveedor") or "",
        ),
    )


def _build_route_summary_rows(sales_rows: list[dict]) -> list[dict]:
    buckets: dict[tuple[str, str], float] = {}
    total_monto = 0.0
    for item in sales_rows:
        origen = item.get("origen") or "Sin origen"
        destino = item.get("destino") or "Sin destino"
        monto = float(item.get("total") or 0)
        total_monto += monto
        buckets[(origen, destino)] = buckets.get((origen, destino), 0.0) + monto

    out: list[dict] = []
    for (origen, destino), monto in sorted(buckets.items(), key=lambda pair: pair[1], reverse=True):
        out.append(
            {
                "origen": origen,
                "destino": destino,
                "monto": round(monto, 2),
                "participacion": round((monto / total_monto) * 100, 2) if total_monto else 0.0,
            }
        )
    return out


def _report_export_cards(batch_id: str | None) -> list[dict]:
    if not batch_id:
        return []
    labels = {
        "arca": ("CSV Ventas", "CSV listo para usar en sistemas contables.", "csv"),
        "iva_simple": ("TXT Libro IVA Digital", "ZIP TXT listo para Libro IVA Digital.", "txt"),
        "reporte_origen_destino": ("Excel jurisdiccion", "Control por origen y destino del lote.", "xlsx"),
        "reporte_ventas": ("CSV Ventas del periodo", "Resumen exportable de ventas del periodo.", "csv"),
        "reporte_compras": ("CSV Compras del periodo", "Resumen exportable de compras del periodo.", "csv"),
    }
    cards: list[dict] = []
    seen: set[str] = set()
    for item in _sort_by_updated_desc(_load_exports_registry()):
        if item.get("batch_id") != batch_id:
            continue
        kind = (item.get("export_kind") or "").strip()
        if kind in seen or kind not in labels:
            continue
        seen.add(kind)
        label, help_text, tone = labels[kind]
        cards.append(
            {
                "kind": kind,
                "label": label,
                "description": help_text,
                "filename": item.get("filename") or "",
                "download_url": f"/descargar/{item.get('filename')}" if item.get("filename") else "",
                "tone": tone,
            }
        )
    return cards


def _client_recent_report_exports(client_id: str, limit: int = 3) -> list[dict]:
    items: list[dict] = []
    for item in _sort_by_updated_desc(_load_exports_registry()):
        if item.get("client_id") != client_id:
            continue
        export_kind = (item.get("export_kind") or "").strip().lower()
        if export_kind not in {"reporte_origen_destino", "reporte_ventas", "reporte_compras"}:
            continue
        batch = _find_batch_record(item.get("batch_id") or "")
        period_key = _infer_batch_period(batch) if batch else None
        items.append(
            {
                **item,
                "period_key": period_key,
                "period_label": _human_period_label(period_key),
                "consulted_at_label": _short_datetime_label(item.get("created_at") or item.get("updated_at")),
            }
        )
        if len(items) >= limit:
            break
    return items


def _report_history_payload(user: dict, client_id: str | None = None, period: str | None = None) -> list[dict]:
    clients = {item.get("id"): item for item in _list_user_clients(user, include_inactive=False)}
    items: list[dict] = []
    for batch in _sort_by_updated_desc(_load_batches_registry()):
        if batch.get("user_id") != _user_scope_id(user):
            continue
        if client_id and batch.get("client_id") != client_id:
            continue
        period_key = _infer_batch_period(batch)
        if period and period_key != _normalize_period(period):
            continue
        client = clients.get(batch.get("client_id"))
        items.append(
            {
                "batch_id": batch.get("id"),
                "client_name": (client or {}).get("nombre_razon_social") or "Cliente",
                "period_label": _human_period_label(period_key),
                "processed_at": _short_date_label(batch.get("processed_at") or batch.get("updated_at")),
                "status_label": _batch_status_label(batch),
                "detail_href": f"/clientes/{batch.get('client_id')}" if batch.get("client_id") else "/clientes",
            }
        )
    return items[:10]


def _build_reports_dashboard_payload(
    user: dict,
    *,
    client_id: str | None = None,
    period: str | None = None,
    tipo: str | None = None,
    batch_id: str | None = None,
) -> dict:
    tipo_clean = (tipo or "ambos").strip().lower()
    if tipo_clean not in {"ventas", "compras", "ambos"}:
        tipo_clean = "ambos"

    clients_payload = _report_clients_payload(user)
    client, batch = _resolve_report_batch(user, client_id=client_id, period=period, batch_id=batch_id)
    selected_client_id = (client or {}).get("id")
    selected_period = _infer_batch_period(batch) if batch else _normalize_period(period)

    rows = _read_batch_cached_rows(batch.get("id")) if batch else []
    ventas_rows = _build_sales_report_rows(rows)
    compras_rows = _build_purchases_report_rows(rows)
    rutas_rows = _build_route_summary_rows(ventas_rows)

    ventas_netas = round(sum(float(item.get("neto") or 0) for item in ventas_rows), 2)
    ventas_iva = round(sum(float(item.get("iva") or 0) for item in ventas_rows), 2)
    ventas_total = round(sum(float(item.get("total") or 0) for item in ventas_rows), 2)
    compras_netas = round(sum(float(item.get("neto") or 0) for item in compras_rows), 2)
    compras_iva = round(sum(float(item.get("iva") or 0) for item in compras_rows), 2)
    compras_otros_tributos = round(sum(float(item.get("otros_tributos") or 0) for item in compras_rows), 2)
    compras_total = round(sum(float(item.get("total") or 0) for item in compras_rows), 2)
    resultado_neto = round(ventas_netas - compras_netas, 2)
    comprobantes_total = len(rows)

    if tipo_clean == "ventas":
        compras_visible = []
        ventas_visible = ventas_rows
    elif tipo_clean == "compras":
        ventas_visible = []
        compras_visible = compras_rows
    else:
        ventas_visible = ventas_rows
        compras_visible = compras_rows

    return {
        "selected": {
            "client_id": selected_client_id,
            "period": selected_period,
            "tipo": tipo_clean,
            "batch_id": (batch or {}).get("id"),
            "client_name": (client or {}).get("nombre_razon_social") or "",
            "period_label": _human_period_label(selected_period),
        },
        "filters": {
            "clients": clients_payload,
            "periods": next((item.get("periods") for item in clients_payload if item.get("id") == selected_client_id), []),
        },
        "summary": {
            "ventas_netas": ventas_netas,
            "ventas_iva": ventas_iva,
            "ventas_total": ventas_total,
            "compras_netas": compras_netas,
            "compras_iva": compras_iva,
            "compras_otros_tributos": compras_otros_tributos,
            "compras_total": compras_total,
            "resultado_neto": resultado_neto,
            "comprobantes_total": comprobantes_total,
        },
        "ventas_items": ventas_visible,
        "compras_items": compras_visible,
        "origen_destino_items": rutas_rows,
        "exports": _report_export_cards((batch or {}).get("id")),
        "history": _report_history_payload(user, client_id=selected_client_id, period=selected_period),
        "batch_id": (batch or {}).get("id"),
        "totales": {
            "comprobantes": comprobantes_total,
            "con_origen": sum(1 for item in ventas_rows if item.get("origen")),
            "con_destino": sum(1 for item in ventas_rows if item.get("destino")),
            "rutas_completas": sum(1 for item in ventas_rows if item.get("origen") and item.get("destino")),
        },
        "items": ventas_rows,
    }


def _delete_batch_dir(batch_id: str) -> None:
    batch_dir = _batch_base_dir(batch_id)
    if batch_dir.exists():
        shutil.rmtree(batch_dir, ignore_errors=True)


def _delete_period_for_client(client_id: str, period: str) -> None:
    period_clean = _normalize_period(period)
    if not period_clean:
        raise HTTPException(status_code=400, detail="Periodo invalido.")

    batches = _load_batches_registry()
    batch_ids_to_remove = [
        item.get("id")
        for item in batches
        if item.get("client_id") == client_id and _infer_batch_period(item) == period_clean
    ]

    if not batch_ids_to_remove:
        raise HTTPException(status_code=404, detail="No encontramos ese periodo para este cliente.")

    for batch_id in batch_ids_to_remove:
        _delete_batch_dir(batch_id)

    _save_batches_registry([item for item in batches if item.get("id") not in batch_ids_to_remove])
    _save_comprobantes_registry([
        item for item in _load_comprobantes_registry()
        if item.get("batch_id") not in batch_ids_to_remove
    ])
    _save_exports_registry([
        item for item in _load_exports_registry()
        if item.get("batch_id") not in batch_ids_to_remove
    ])

# --- Páginas (UI Cliente) ---
@app.get("/", response_class=HTMLResponse)
@app.get("/inicio", response_class=HTMLResponse)
def pagina_inicio(request: Request):
    return templates.TemplateResponse("inicio.html", _template_context(request))

@app.get("/comprobantes", response_class=HTMLResponse)
def pagina_comprobantes(request: Request):
    maybe_user = _ensure_page_user(request)
    if isinstance(maybe_user, RedirectResponse):
        return maybe_user
    if _is_accountant_user(maybe_user):
        access = _user_access_state(maybe_user)
        if _uses_single_workspace(access):
            workspace = _ensure_single_workspace_client(maybe_user)
            _set_last_client_id(request, workspace.get("id"))
            return RedirectResponse(f"/clientes/{workspace.get('id')}", status_code=303)
        target_client_id = _get_last_client_id(request)
        if target_client_id:
            return RedirectResponse(f"/clientes/{target_client_id}", status_code=303)
        return RedirectResponse("/clientes", status_code=303)
    billing_status = (request.query_params.get("billing") or "").strip().lower()
    return templates.TemplateResponse(
        "comprobantes.html",
        _template_context(request, billing_status=billing_status),
    )


@app.get("/clientes", response_class=HTMLResponse)
def pagina_clientes(request: Request, q: str | None = None):
    user = _require_accountant_user(request)
    access = _user_access_state(user)
    if _uses_single_workspace(access):
        workspace = _ensure_single_workspace_client(user)
        _set_last_client_id(request, workspace.get("id"))
        return RedirectResponse(f"/clientes/{workspace.get('id')}", status_code=303)
    query = (q or "").strip().lower()
    clients = _list_user_clients(user)
    if query:
        clients = [
            item for item in clients
            if query in (item.get("nombre_razon_social") or "").lower()
            or query in (item.get("cuit") or "").lower()
            or query in (item.get("tipo") or "").lower()
        ]
    clients_view = []
    for client in clients:
        stats = _client_stats(client)
        clients_view.append({**client, "stats": stats})
    return templates.TemplateResponse(
        "clientes.html",
        _template_context(request, clients=clients_view, search_query=q or ""),
    )


@app.post("/clientes")
async def crear_cliente(
    request: Request,
    nombre_razon_social: str = Form(...),
    cuit: str = Form(...),
    tipo: str = Form("productor"),
    observaciones: str = Form(""),
    activo: str = Form("true"),
):
    user = _require_accountant_user(request)
    access = _user_access_state(user)
    if _uses_single_workspace(access):
        workspace = _ensure_single_workspace_client(user)
        _set_last_client_id(request, workspace.get("id"))
        return RedirectResponse(f"/clientes/{workspace['id']}", status_code=303)
    client_limit = int(access.get("client_limit", 0) or 0)
    client_count = len(_list_user_clients(user))
    if client_limit > 0 and client_count >= client_limit:
        raise HTTPException(
            status_code=403,
            detail=f"Tu plan permite hasta {client_limit} cliente(s). Cambia de plan para agregar mas.",
        )
    nombre = (nombre_razon_social or "").strip()
    if not nombre:
        raise HTTPException(status_code=400, detail="El nombre o razon social es obligatorio.")
    client = _create_client_for_user(
        user=user,
        nombre_razon_social=nombre,
        cuit=cuit,
        tipo=tipo,
        observaciones=observaciones,
        activo=str(activo).strip().lower() not in {"0", "false", "off"},
    )
    _set_last_client_id(request, client.get("id"))
    return RedirectResponse(f"/clientes/{client['id']}", status_code=303)


@app.get("/clientes/{client_id}", response_class=HTMLResponse)
def pagina_cliente_detalle(request: Request, client_id: str, billing: str | None = None):
    user = _require_accountant_user(request)
    access = _user_access_state(user)
    features = access.get("features") or {}
    single_workspace_mode = _uses_single_workspace(access)
    client = _get_client_for_user(client_id, user)
    _set_last_client_id(request, client_id)
    detail = _client_detail_payload(client)
    if not features.get("history"):
        detail["periods"] = []
        detail["exports"] = []
    return templates.TemplateResponse(
        "cliente_detalle.html",
        _template_context(
            request,
            client=detail["client"],
            client_display_name="Espacio principal" if single_workspace_mode else (detail["client"].get("nombre_razon_social") or "Cliente"),
            client_stats=detail["stats"],
            client_batches=detail["batches"],
            client_periods=detail["periods"],
            client_exports=detail["exports"],
            client_report_exports=_client_recent_report_exports(detail["client"].get("id"), limit=3),
            active_batch=detail["active_batch"],
            billing_status=(billing or "").strip().lower(),
        ),
    )


@app.get("/api/clientes/{client_id}/comprobantes")
def api_clientes_comprobantes(
    request: Request,
    client_id: str,
    period: str | None = None,
    buyer: str | None = None,
    comprobante_number: str | None = None,
    batch_id: str | None = None,
):
    user = _require_accountant_user(request)
    access = _user_access_state(user)
    features = access.get("features") or {}
    if not features.get("history"):
        raise HTTPException(status_code=403, detail="El historial por periodo esta disponible desde Plan Crecimiento.")
    if (period or buyer or comprobante_number) and not features.get("filters"):
        raise HTTPException(status_code=403, detail="Los filtros avanzados estan disponibles desde Plan Crecimiento.")
    client = _get_client_for_user(client_id, user)
    result = _filter_client_comprobantes(
        client.get("id"),
        period=period,
        buyer=buyer,
        comprobante_number=comprobante_number,
        batch_id=batch_id,
    )
    result["client"] = {
        "id": client.get("id"),
        "nombre_razon_social": client.get("nombre_razon_social"),
    }
    return result


@app.get("/api/clientes/{client_id}/comprobantes/export")
def export_clientes_comprobantes(
    request: Request,
    client_id: str,
    format: str = "xlsx",
    period: str | None = None,
    buyer: str | None = None,
    comprobante_number: str | None = None,
    batch_id: str | None = None,
):
    user = _require_accountant_user(request)
    access = _user_access_state(user)
    features = access.get("features") or {}
    if not features.get("history"):
        raise HTTPException(status_code=403, detail="El historial por periodo esta disponible desde Plan Crecimiento.")
    if (period or buyer or comprobante_number) and not features.get("filters"):
        raise HTTPException(status_code=403, detail="Los filtros avanzados estan disponibles desde Plan Crecimiento.")
    client = _get_client_for_user(client_id, user)
    result = _filter_client_comprobantes(
        client.get("id"),
        period=period,
        buyer=buyer,
        comprobante_number=comprobante_number,
        batch_id=batch_id,
    )
    items = result.get("items") or []
    if not items:
        raise HTTPException(status_code=400, detail="No hay comprobantes para exportar con esos filtros.")

    headers = None
    registros = []
    errores = []
    grouped: dict[str, list[dict]] = {}
    for item in items:
        grouped.setdefault(item.get("batch_id") or "", []).append(item)

    for grouped_batch_id, batch_items in grouped.items():
        if not grouped_batch_id:
            continue
        batch_base_dir = _batch_base_dir(grouped_batch_id)
        pdf_dir = batch_base_dir / "pdfs"
        pdfs = [pdf_dir / item.get("archivo") for item in batch_items if item.get("archivo")]
        pdfs = [pdf_path for pdf_path in pdfs if pdf_path.exists()]
        if not pdfs:
            continue
        batch_headers, batch_registros, batch_errores = _build_export_registros(batch_base_dir, pdfs)
        if headers is None:
            headers = batch_headers
        registros.extend(batch_registros)
        errores.extend(batch_errores)

    if not registros or not headers:
        raise HTTPException(status_code=400, detail="No pudimos reconstruir la exportacion desde el cache del periodo.")

    df = pd.DataFrame(registros, columns=headers)
    fmt = (format or "xlsx").strip().lower()
    if fmt not in {"xlsx", "csv"}:
        raise HTTPException(status_code=400, detail="Formato invalido. Usa xlsx o csv.")
    if fmt == "xlsx" and not features.get("excel"):
        raise HTTPException(status_code=403, detail="La exportacion Excel esta disponible desde Plan Crecimiento.")

    ts = datetime.now().strftime("%Y%m%d-%H%M%S")
    period_label = _normalize_period(period) or "historico"
    out_path = REP_DIR / f"comprobantes_filtrados_{client.get('id')}_{period_label}_{ts}.{fmt}"
    if fmt == "csv":
        df.to_csv(out_path, index=False, encoding="utf-8-sig", quoting=csv.QUOTE_MINIMAL)
    else:
        with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
            df.to_excel(writer, index=False, sheet_name="Comprobantes")

    unique_batch_ids = sorted({item.get("batch_id") for item in items if item.get("batch_id")})
    if len(unique_batch_ids) == 1:
        _register_export_record(
            user=user,
            client_id=client.get("id"),
            batch_id=unique_batch_ids[0],
            export_kind="comprobantes_filtrados",
            file_format=fmt,
            filename=out_path.name,
            extra={"period": _normalize_period(period), "buyer": buyer or "", "comprobante_number": comprobante_number or ""},
        )

    return FileResponse(
        out_path,
        filename=out_path.name,
        media_type="text/csv" if fmt == "csv" else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.post("/clientes/{client_id}/periodos/{period}/eliminar")
def eliminar_periodo_cliente(request: Request, client_id: str, period: str):
    user = _require_accountant_user(request)
    client = _get_client_for_user(client_id, user)
    _delete_period_for_client(client.get("id"), period)
    return {
        "ok": True,
        "client_id": client.get("id"),
        "period": _normalize_period(period),
    }

@app.get("/reportes", response_class=HTMLResponse)
def pagina_reportes(request: Request):
    try:
        user, _ = _require_plan_feature(request, "reports", "Los reportes avanzados estan disponibles desde Plan Crecimiento.")
    except HTTPException:
        return RedirectResponse("/comprobantes?billing=reports_locked", status_code=303)
    initial_client_id = (request.query_params.get("client_id") or _get_last_client_id(request) or "").strip() or None
    initial_period = (request.query_params.get("period") or "").strip() or None
    initial_tipo = (request.query_params.get("tipo") or "ambos").strip().lower()
    initial_payload = _build_reports_dashboard_payload(
        user,
        client_id=initial_client_id,
        period=initial_period,
        tipo=initial_tipo,
    )
    selected = initial_payload.get("selected") or {}
    if selected.get("client_id"):
        _set_last_client_id(request, selected.get("client_id"))
    if selected.get("batch_id"):
        _set_last_batch_id(request, selected.get("batch_id"))
    return templates.TemplateResponse(
        "reportes.html",
        _template_context(
            request,
            report_filters=initial_payload.get("filters") or {},
            report_selected=selected,
            report_initial=initial_payload,
        ),
    )


@app.get("/planes", response_class=HTMLResponse)
def pagina_planes(request: Request):
    return templates.TemplateResponse(
        "planes.html",
        _template_context(request, pricing=_pricing_payload(request)),
    )


@app.get("/api/reportes/origen-destino")
def api_reporte_origen_destino(
    request: Request,
    batch_id: str | None = None,
    client_id: str | None = None,
    period: str | None = None,
    tipo: str | None = None,
):
    user, _ = _require_plan_feature(request, "reports", "Los reportes avanzados estan disponibles desde Plan Crecimiento.")
    payload = _build_reports_dashboard_payload(
        user,
        batch_id=(batch_id or _get_last_batch_id(request) or "").strip() or None,
        client_id=(client_id or _get_last_client_id(request) or "").strip() or None,
        period=period,
        tipo=tipo,
    )
    selected = payload.get("selected") or {}
    if selected.get("batch_id"):
        _set_last_batch_id(request, selected.get("batch_id"))
    if selected.get("client_id"):
        _set_last_client_id(request, selected.get("client_id"))
    return payload


def _export_report_dataframe(
    *,
    items: list[dict],
    filename_prefix: str,
    export_kind: str,
    user: dict,
    batch_id: str | None,
    client_id: str | None,
    file_format: str = "csv",
):
    if not items:
        raise HTTPException(400, "No hay datos para exportar con los filtros seleccionados.")
    ts = datetime.now().strftime("%Y%m%d-%H%M%S")
    out_path = REP_DIR / f"{filename_prefix}_{ts}.{file_format}"
    df = pd.DataFrame(items)
    if file_format == "csv":
        df.to_csv(out_path, index=False, encoding="utf-8-sig", quoting=csv.QUOTE_MINIMAL)
        media_type = "text/csv"
    else:
        with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
            df.to_excel(writer, index=False, sheet_name="Reporte")
        media_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    if batch_id and client_id:
        _register_export_record(
            user=user,
            client_id=client_id,
            batch_id=batch_id,
            export_kind=export_kind,
            file_format=file_format,
            filename=out_path.name,
        )
    return FileResponse(out_path, filename=out_path.name, media_type=media_type)


def _write_jurisdiccion_excel(out_path: Path, items: list[dict]) -> None:
    export_rows = [
        {
            "Origen": item.get("origen") or "",
            "Destino": item.get("destino") or "",
            "Monto": float(item.get("monto") or 0),
            "% Participacion": float(item.get("participacion") or 0) / 100.0,
        }
        for item in items
    ]
    df = pd.DataFrame(export_rows, columns=["Origen", "Destino", "Monto", "% Participacion"])
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="OrigenDestino", startrow=4)

    wb = load_workbook(out_path)
    ws = wb["OrigenDestino"]

    title_fill = PatternFill("solid", fgColor="F6FBF8")
    header_fill = PatternFill("solid", fgColor="E5F1EA")
    subtle_fill = PatternFill("solid", fgColor="FAFCFB")
    title_font = Font(bold=True, color="21372B", size=22)
    subtitle_font = Font(color="5D7268", size=12)
    header_font = Font(bold=True, color="31473B", size=11)
    body_font = Font(color="31473B", size=12)
    money_fmt = '$ #,##0'
    pct_fmt = "0.00%"
    thin = Side(style="thin", color="D7E2DC")

    ws.merge_cells("A1:D1")
    ws.merge_cells("A2:D2")
    ws["A1"] = "Reporte por jurisdiccion"
    ws["A2"] = "Origen, destino, monto y participacion del periodo analizado."

    for cell_ref in ("A1", "A2"):
        cell = ws[cell_ref]
        cell.fill = title_fill
        cell.alignment = Alignment(horizontal="left", vertical="center")

    ws["A1"].font = title_font
    ws["A2"].font = subtitle_font

    widths = {"A": 34, "B": 28, "C": 18, "D": 18}
    for col, width in widths.items():
        ws.column_dimensions[col].width = width

    for row_idx in range(1, ws.max_row + 1):
        ws.row_dimensions[row_idx].height = 26
    ws.row_dimensions[1].height = 32
    ws.row_dimensions[2].height = 24

    header_row = 5
    for cell in ws[header_row]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="left", vertical="center")
        cell.border = Border(top=thin, bottom=thin)

    for row in ws.iter_rows(min_row=header_row + 1, max_row=ws.max_row, min_col=1, max_col=4):
        for cell in row:
            cell.alignment = Alignment(horizontal="left", vertical="center")
            cell.border = Border(bottom=thin)
            cell.font = body_font
            cell.fill = subtle_fill
        row[2].number_format = money_fmt
        row[3].number_format = pct_fmt

    ws.freeze_panes = "A6"
    wb.save(out_path)


def _write_jurisdiccion_detail_excel(out_path: Path, items: list[dict]) -> None:
    export_rows = [
        {
            "fecha_emision": item.get("fecha_emision") or "",
            "numero_comprobante": item.get("numero_comprobante") or "",
            "cuit_comprador": item.get("cuit_comprador") or "",
            "denominacion_comprador": item.get("denominacion_comprador") or "",
            "grano": item.get("grano") or "",
            "origen": item.get("origen") or "",
            "destino": item.get("destino") or "",
            "procedencia_mercaderia": item.get("procedencia_mercaderia") or "",
        }
        for item in items
    ]
    df = pd.DataFrame(
        export_rows,
        columns=[
            "fecha_emision",
            "numero_comprobante",
            "cuit_comprador",
            "denominacion_comprador",
            "grano",
            "origen",
            "destino",
            "procedencia_mercaderia",
        ],
    )
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="OrigenDestino")

    wb = load_workbook(out_path)
    ws = wb["OrigenDestino"]
    widths = {
        "A": 16,
        "B": 22,
        "C": 18,
        "D": 32,
        "E": 18,
        "F": 28,
        "G": 24,
        "H": 28,
    }
    header_fill = PatternFill("solid", fgColor="E5F1EA")
    header_font = Font(bold=True, color="31473B", size=11)
    thin = Side(style="thin", color="D7E2DC")

    for col, width in widths.items():
        ws.column_dimensions[col].width = width

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="left", vertical="center")
        cell.border = Border(bottom=thin)

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for cell in row:
            cell.alignment = Alignment(horizontal="left", vertical="center")
            cell.border = Border(bottom=thin)

    ws.freeze_panes = "A2"
    wb.save(out_path)


def _report_export_context(
    request: Request,
    *,
    client_id: str | None = None,
    period: str | None = None,
    batch_id: str | None = None,
    tipo: str = "ambos",
) -> tuple[dict, dict, dict, Path, list[Path]]:
    user, _ = _require_plan_feature(request, "reports", "Los reportes avanzados estan disponibles desde Plan Crecimiento.")
    payload = _build_reports_dashboard_payload(user, client_id=client_id, period=period, batch_id=batch_id, tipo=tipo)
    selected = payload.get("selected") or {}
    selected_batch_id = (selected.get("batch_id") or "").strip()
    if not selected_batch_id:
        raise HTTPException(400, "No encontramos un lote para exportar con esos filtros.")
    batch_base_dir = _batch_base_dir(selected_batch_id)
    pdf_dir = batch_base_dir / "pdfs"
    pdfs = sorted(pdf_dir.glob("*.pdf"))
    if not pdfs:
        raise HTTPException(400, "No hay PDFs disponibles en ese lote para exportar.")
    return user, payload, selected, batch_base_dir, pdfs


def _sorted_export_records(
    headers: list[str], registros: list[list[str | int | float]]
) -> list[list[str | int | float]]:
    def _norm_header(value: str) -> str:
        return unicodedata.normalize("NFKD", str(value or "")).encode("ascii", "ignore").decode("ascii").lower()

    fecha_idx = next(
        (
            idx
            for idx, header in enumerate(headers)
            if "fecha" in _norm_header(header) and "emisi" in _norm_header(header)
        ),
        None,
    )
    numero_idx = next(
        (
            idx
            for idx, header in enumerate(headers)
            if "comprobante" in _norm_header(header) and "numero" in _norm_header(header)
        ),
        None,
    )
    if fecha_idx is None:
        return registros
    return sorted(
        registros,
        key=lambda row: (
            _fecha_sort_components(row[fecha_idx] if fecha_idx < len(row) else ""),
            str(row[numero_idx] if numero_idx is not None and numero_idx < len(row) else ""),
        ),
    )


def _is_reducible_financial_header(header: str) -> bool:
    key = unicodedata.normalize("NFKD", str(header or "")).encode("ascii", "ignore").decode("ascii").lower()
    if any(token in key for token in ["numero de comprobante", "nro. doc", "tipo de comprobante", "punto de venta", "fecha de emision"]):
        return False
    hints = [
        "importe ",
        "importe de ",
        "neto gravado",
        "total neto gravado",
        "total iva",
        "credito fiscal computable",
        "otros tributos",
        "tipo de cambio",
    ]
    return any(hint in key for hint in hints)


def _reduce_export_columns(headers: list[str], registros: list[list[str | int | float]]) -> tuple[list[str], list[list[str | int | float]]]:
    if not headers:
        return [], []
    keep_indexes: list[int] = []
    for idx, header in enumerate(headers):
        column_values = [row[idx] if idx < len(row) else "" for row in registros]
        if _is_reducible_financial_header(header):
            has_non_zero = any(abs(float(_money(value) or 0)) > 0.0000001 for value in column_values)
            if has_non_zero:
                keep_indexes.append(idx)
            continue
        has_content = any(str(value or "").strip() for value in column_values)
        if has_content:
            keep_indexes.append(idx)
    reduced_headers = [headers[idx] for idx in keep_indexes]
    reduced_rows = [[row[idx] if idx < len(row) else "" for idx in keep_indexes] for row in registros]
    return reduced_headers, reduced_rows


def _write_reduced_export_excel(out_path: Path, *, title: str, headers: list[str], registros: list[list[str | int | float]]) -> None:
    reduced_headers, reduced_rows = _reduce_export_columns(headers, registros)
    if not reduced_headers or not reduced_rows:
        raise HTTPException(400, "No hay datos para armar el Excel.")

    df = pd.DataFrame(reduced_rows, columns=reduced_headers)
    sheet_name = "Reporte"
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=sheet_name, startrow=1)

    wb = load_workbook(out_path)
    ws = wb[sheet_name]

    ws.cell(row=1, column=1, value=title)
    if len(reduced_headers) > 1:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(reduced_headers))

    title_fill = PatternFill("solid", fgColor="EEF5EF")
    header_fill = PatternFill("solid", fgColor="DDEADF")
    title_font = Font(bold=True, color="203629", size=14)
    header_font = Font(bold=True, color="294437")
    thin = Side(style="thin", color="D6E2D8")

    title_cell = ws.cell(row=1, column=1)
    title_cell.fill = title_fill
    title_cell.font = title_font
    title_cell.alignment = Alignment(horizontal="left", vertical="center")
    title_cell.border = Border(bottom=thin)

    for cell in ws[2]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="left", vertical="center")
        cell.border = Border(bottom=thin)

    for col_idx, header in enumerate(reduced_headers, start=1):
        is_money_col = _is_reducible_financial_header(header)
        values = [str(header)]
        for row_idx in range(3, ws.max_row + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.alignment = Alignment(horizontal="left", vertical="center")
            cell.border = Border(bottom=thin)
            if is_money_col:
                raw_value = _money(cell.value)
                if raw_value is not None:
                    cell.value = float(raw_value)
                    cell.number_format = '#,##0.00'
            values.append(str(cell.value or ""))
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(len(max(values, key=len)) + 2, 14), 32)

    ws.freeze_panes = "A3"
    wb.save(out_path)


def _register_report_export(
    *,
    user: dict,
    selected: dict,
    export_kind: str,
    file_format: str,
    filename: str,
    extra: dict | None = None,
) -> None:
    if selected.get("batch_id") and selected.get("client_id"):
        _register_export_record(
            user=user,
            client_id=selected.get("client_id"),
            batch_id=selected.get("batch_id"),
            export_kind=export_kind,
            file_format=file_format,
            filename=filename,
            extra=extra or {},
        )


@app.get("/reportes/ventas/export")
def export_reporte_ventas(
    request: Request,
    formato: str = "csv",
    client_id: str | None = None,
    period: str | None = None,
    batch_id: str | None = None,
):
    user, _, selected, batch_base_dir, pdfs = _report_export_context(
        request,
        client_id=client_id,
        period=period,
        batch_id=batch_id,
        tipo="ventas",
    )
    headers, registros, errores = _build_export_registros(batch_base_dir, pdfs)
    if not registros:
        raise HTTPException(400, "No hay ventas para exportar en ese periodo.")

    formato_norm = (formato or "csv").strip().lower()
    selected_batch_id = selected.get("batch_id") or "sin_lote"

    if formato_norm == "csv":
        filename = timestamped_filename(f"reporte_ventas_arca_{selected_batch_id}", "csv")
        out_path = REP_DIR / filename
        save_arca_csv(out_path, headers, registros)
        _register_report_export(
            user=user,
            selected=selected,
            export_kind="reporte_ventas",
            file_format="csv",
            filename=filename,
            extra={"source": "arca", "rows": len(registros), "errors": len(errores)},
        )
        return FileResponse(out_path, filename=filename, media_type="text/csv")

    if formato_norm == "txt":
        cbte_lines, alicuotas_lines = build_iva_simple_txt_lines(headers, registros)
        if not cbte_lines:
            raise HTTPException(400, "No hay ventas validas para generar el TXT.")
        cbte_name = "LIBRO_IVA_DIGITAL_VENTAS_CBTE.txt"
        alicuotas_name = "LIBRO_IVA_DIGITAL_VENTAS_ALICUOTAS.txt"
        filename = timestamped_filename(f"reporte_ventas_iva_simple_{selected_batch_id}", "zip")
        zip_path = REP_DIR / filename
        with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr(cbte_name, "\n".join(cbte_lines) + "\n")
            zf.writestr(alicuotas_name, ("\n".join(alicuotas_lines) + "\n") if alicuotas_lines else "")
        _register_report_export(
            user=user,
            selected=selected,
            export_kind="reporte_ventas",
            file_format="txt_zip",
            filename=filename,
            extra={"source": "iva_simple", "rows": len(cbte_lines), "errors": len(errores)},
        )
        return FileResponse(zip_path, filename=filename, media_type="application/zip")

    if formato_norm == "xlsx":
        filename = timestamped_filename(f"reporte_ventas_reducido_{selected_batch_id}", "xlsx")
        out_path = REP_DIR / filename
        _write_reduced_export_excel(
            out_path,
            title=f"Ventas del periodo - {selected.get('client_name') or 'Cliente'}",
            headers=headers,
            registros=registros,
        )
        _register_report_export(
            user=user,
            selected=selected,
            export_kind="reporte_ventas",
            file_format="xlsx",
            filename=filename,
            extra={"source": "reducido", "rows": len(registros), "errors": len(errores)},
        )
        return FileResponse(out_path, filename=filename, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    raise HTTPException(400, "Formato invalido. Usa csv, txt o xlsx.")


@app.get("/reportes/compras/export")
def export_reporte_compras(
    request: Request,
    formato: str = "csv",
    client_id: str | None = None,
    period: str | None = None,
    batch_id: str | None = None,
):
    user, _, selected, batch_base_dir, pdfs = _report_export_context(
        request,
        client_id=client_id,
        period=period,
        batch_id=batch_id,
        tipo="compras",
    )
    headers, registros, errores = _build_export_registros_compras_gastos(batch_base_dir, pdfs)
    if not registros:
        raise HTTPException(400, "No hay compras o gastos para exportar en ese periodo.")

    formato_norm = (formato or "csv").strip().lower()
    selected_batch_id = selected.get("batch_id") or "sin_lote"

    if formato_norm == "csv":
        filename = timestamped_filename(f"reporte_compras_arca_{selected_batch_id}", "csv")
        out_path = REP_DIR / filename
        save_arca_csv(out_path, headers, registros)
        _register_report_export(
            user=user,
            selected=selected,
            export_kind="reporte_compras",
            file_format="csv",
            filename=filename,
            extra={"source": "arca_compras", "rows": len(registros), "errors": len(errores)},
        )
        return FileResponse(out_path, filename=filename, media_type="text/csv")

    if formato_norm == "txt":
        cbte_lines, alicuotas_lines = build_iva_simple_compras_txt_lines(headers, registros)
        if not cbte_lines:
            raise HTTPException(400, "No hay compras validas para generar el TXT.")
        cbte_name = "LIBRO_IVA_DIGITAL_COMPRAS_ORDINARIAS_CBTE.txt"
        alicuotas_name = "LIBRO_IVA_DIGITAL_COMPRAS_ORDINARIAS_ALICUOTAS.txt"
        filename = timestamped_filename(f"reporte_compras_iva_simple_{selected_batch_id}", "zip")
        zip_path = REP_DIR / filename
        with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr(cbte_name, "\n".join(cbte_lines) + "\n")
            zf.writestr(alicuotas_name, ("\n".join(alicuotas_lines) + "\n") if alicuotas_lines else "")
        _register_report_export(
            user=user,
            selected=selected,
            export_kind="reporte_compras",
            file_format="txt_zip",
            filename=filename,
            extra={"source": "iva_simple_compras", "rows": len(cbte_lines), "errors": len(errores)},
        )
        return FileResponse(zip_path, filename=filename, media_type="application/zip")

    if formato_norm == "xlsx":
        filename = timestamped_filename(f"reporte_compras_reducido_{selected_batch_id}", "xlsx")
        out_path = REP_DIR / filename
        _write_reduced_export_excel(
            out_path,
            title=f"Compras del periodo - {selected.get('client_name') or 'Cliente'}",
            headers=headers,
            registros=registros,
        )
        _register_report_export(
            user=user,
            selected=selected,
            export_kind="reporte_compras",
            file_format="xlsx",
            filename=filename,
            extra={"source": "reducido", "rows": len(registros), "errors": len(errores)},
        )
        return FileResponse(out_path, filename=filename, media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    raise HTTPException(400, "Formato invalido. Usa csv, txt o xlsx.")


@app.get("/reportes/origen-destino/export")
def export_reporte_origen_destino(
    request: Request,
    formato: str = "xlsx",
    batch_id: str | None = None,
    client_id: str | None = None,
    period: str | None = None,
):
    user, _ = _require_plan_feature(request, "reports", "Los reportes avanzados estan disponibles desde Plan Crecimiento.")
    payload = _build_reports_dashboard_payload(
        user,
        batch_id=(batch_id or _get_last_batch_id(request) or "").strip() or None,
        client_id=(client_id or _get_last_client_id(request) or "").strip() or None,
        period=period,
        tipo="ambos",
    )
    selected = payload.get("selected") or {}
    items = payload.get("origen_destino_items") or []
    if not items:
        raise HTTPException(400, "No hay datos para exportar en este reporte.")

    formato_norm = (formato or "xlsx").strip().lower()
    if formato_norm not in {"xlsx", "csv"}:
        raise HTTPException(400, "Formato invalido. Usa xlsx o csv.")

    ts = datetime.now().strftime("%Y%m%d-%H%M%S")
    base_name = f"reporte_origen_destino_{selected.get('batch_id') or 'sin_lote'}_{ts}"
    out_path = REP_DIR / f"{base_name}.{formato_norm}"

    if formato_norm == "csv":
        df = pd.DataFrame(
            [
                {
                    "Origen": item.get("origen") or "",
                    "Destino": item.get("destino") or "",
                    "Monto": float(item.get("monto") or 0),
                    "% Participacion": float(item.get("participacion") or 0),
                }
                for item in items
            ]
        )
        df.to_csv(out_path, index=False, encoding="utf-8-sig", quoting=csv.QUOTE_MINIMAL)
    else:
        raw_report = _build_origen_destino_report(batch_id=selected.get("batch_id"), user=user)
        raw_items = raw_report.get("items") or []
        _write_jurisdiccion_detail_excel(out_path, raw_items)

    effective_batch_id = selected.get("batch_id")
    if effective_batch_id:
        effective_client_id = selected.get("client_id") or _batch_client_id(effective_batch_id)
        if effective_client_id:
            _register_export_record(
                user=user,
                client_id=effective_client_id,
                batch_id=effective_batch_id,
                export_kind="reporte_origen_destino",
                file_format=formato_norm,
                filename=out_path.name,
                extra={"report_batch_id": effective_batch_id},
            )

    return FileResponse(
        out_path,
        filename=out_path.name,
        media_type="text/csv" if formato_norm == "csv" else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
@app.get("/login-productores")
def login_productores(request: Request):
    if _session_user(request):
        return RedirectResponse("/comprobantes", status_code=303)
    return templates.TemplateResponse("login_productores.html", _template_context(request, error=None))


@app.post("/login-productores")
async def login_productores_submit(
    request: Request,
    email: str = Form(...),
    password: str = Form(...),
):
    user, error = auth_authenticate_user(email, password)
    if not user:
        return templates.TemplateResponse(
            "login_productores.html",
            _template_context(request, error="Email o contraseña incorrectos."),
            status_code=400,
        )
    _set_session_user(request, user)
    return RedirectResponse("/comprobantes", status_code=303)


@app.get("/ingresar")
def ingresar(request: Request):
    if _session_user(request):
        return RedirectResponse("/panel", status_code=303)
    return templates.TemplateResponse("login_contadores.html", _template_context(request, error=None))


@app.post("/ingresar")
async def ingresar_submit(
    request: Request,
    email: str = Form(...),
    password: str = Form(...),
):
    user, error = auth_authenticate_user(email, password)
    if not user:
        return templates.TemplateResponse(
            "login_contadores.html",
            _template_context(request, error="Email o contraseña incorrectos."),
            status_code=400,
        )
    _set_session_user(request, user)
    return RedirectResponse("/panel", status_code=303)


@app.get("/login-contadores")
def login_contadores_legacy(request: Request):
    return RedirectResponse("/ingresar", status_code=303)


@app.post("/login-contadores")
async def login_contadores_submit_legacy(
    request: Request,
    email: str = Form(...),
    password: str = Form(...),
):
    return await ingresar_submit(request=request, email=email, password=password)


@app.get("/registro")
def registro(request: Request):
    if _session_user(request):
        return RedirectResponse("/panel", status_code=303)
    return templates.TemplateResponse("registro.html", _template_context(request, error=None))


@app.post("/registro")
async def registro_submit(
    request: Request,
    name: str = Form(...),
    email: str = Form(...),
    password: str = Form(...),
):
    norm_email = _normalize_email(email)
    users = _load_users()
    if not name.strip():
        return templates.TemplateResponse(
            "registro.html",
            _template_context(request, error="Ingresá tu nombre."),
            status_code=400,
        )
    if not norm_email:
        return templates.TemplateResponse(
            "registro.html",
            _template_context(request, error="Ingresá un email válido."),
            status_code=400,
        )
    if len(password or "") < 8:
        return templates.TemplateResponse(
            "registro.html",
            _template_context(request, error="La contraseña debe tener al menos 6 caracteres."),
            status_code=400,
        )
    if norm_email in users:
        return templates.TemplateResponse(
            "registro.html",
            _template_context(request, error="Ese email ya está registrado."),
            status_code=400,
        )

    user, error = auth_create_user(name=name, email=norm_email, password=password, role="accountant")
    if error or not user:
        return templates.TemplateResponse(
            "registro.html",
            _template_context(request, error=error or "No se pudo crear la cuenta."),
            status_code=400,
        )
    _set_session_user(request, user)
    return RedirectResponse("/panel", status_code=303)

@app.get("/reset-password")
def reset_password(request: Request, token: str | None = None, email: str | None = None, message: str | None = None):
    return templates.TemplateResponse(
        "reset_password.html",
        _template_context(
            request,
            token=(token or "").strip(),
            email=(email or "").strip(),
            message=(message or "").strip(),
            error=None,
        ),
    )


@app.post("/reset-password")
async def reset_password_submit(
    request: Request,
    email: str = Form(...),
    token: str = Form(""),
    password: str = Form(""),
):
    clean_token = (token or "").strip()
    clean_email = _normalize_email(email)
    if clean_token:
        ok, message = auth_reset_password(clean_email, clean_token, password)
        if ok:
            return templates.TemplateResponse(
                "reset_password.html",
                _template_context(request, token="", email=clean_email, message=message, error=None),
            )
        return templates.TemplateResponse(
            "reset_password.html",
            _template_context(request, token=clean_token, email=clean_email, message=None, error=message),
            status_code=400,
        )

    auth_create_password_reset(clean_email)
    return templates.TemplateResponse(
        "reset_password.html",
        _template_context(
            request,
            token="",
            email=clean_email,
            message="Si el email existe, enviamos un enlace para recuperar la contrasena.",
            error=None,
        ),
    )


@app.get("/verify-email")
def verify_email(request: Request, token: str, email: str):
    ok, message = auth_verify_email(email, token)
    return RedirectResponse(
        f"/reset-password?message={urllib.parse.quote(message)}",
        status_code=303,
    )

@app.get("/dashboard-contador")
def dashboard_contador(request: Request):
    return RedirectResponse("/panel", status_code=303)


@app.get("/panel", response_class=HTMLResponse)
def panel_principal(request: Request):
    user = _current_user(request)
    if not user:
        return RedirectResponse("/ingresar", status_code=303)
    if not _is_accountant_user(user):
        return RedirectResponse("/comprobantes", status_code=303)
    return templates.TemplateResponse(
        "dashboard_contador.html",
        _template_context(request, dashboard=_dashboard_payload(request, user)),
    )

@app.get("/dashboard-productor")
def dashboard_productor(request: Request):
    maybe_user = _ensure_page_user(request)
    if isinstance(maybe_user, RedirectResponse):
        return maybe_user
    return templates.TemplateResponse("dashboard_productor.html", _template_context(request))


@app.get("/logout")
def logout(request: Request):
    _clear_session_user(request)
    return RedirectResponse("/inicio", status_code=303)


@app.get("/__owner__/modo-interno")
def activar_modo_interno(request: Request):
    if not OWNER_FREE_ACCESS or not _is_local_request(request):
        raise HTTPException(status_code=403, detail="El modo interno solo esta disponible en uso local.")
    _set_owner_mode(request, True)
    return RedirectResponse("/panel", status_code=303)


@app.get("/modo-cuenta")
def volver_a_modo_cuenta(request: Request):
    _set_owner_mode(request, False)
    return RedirectResponse("/ingresar", status_code=303)


@app.get("/api/account-status")
def api_account_status(request: Request):
    user = _require_user(request)
    return {"user": _public_user(user)}


@app.post("/api/billing/create-preference")
async def api_create_billing_preference(request: Request):
    user = _require_user(request)
    access = _user_access_state(user)
    payload = {}
    try:
        payload = await request.json()
    except Exception:
        payload = {}
    plan_key = billing_normalize_plan_key(payload.get("plan_key") or request.query_params.get("plan_key") or "growth")
    pack_key = (payload.get("pack_key") or request.query_params.get("pack_key") or "").strip().lower()
    if pack_key:
        if pack_key not in PDF_PACK_DEFINITIONS:
            raise HTTPException(status_code=400, detail="Pack invalido.")
        request.session["pending_checkout_kind"] = "pack"
        request.session["pending_pack_key"] = pack_key
        request.session.pop("pending_plan_key", None)
        preference = _create_pack_checkout_preference(user, pack_key)
    else:
        if access.get("is_paid") and plan_key == (access.get("plan") or "").strip().lower():
            return JSONResponse({"message": "Tu suscripción ya está activa."}, status_code=200)
        if plan_key not in {"basic", "growth", "enterprise"}:
            raise HTTPException(status_code=400, detail="Plan invalido.")
        request.session["pending_checkout_kind"] = "plan"
        request.session["pending_plan_key"] = plan_key
        request.session.pop("pending_pack_key", None)
        preference = _create_checkout_preference(user, plan_key)
    return {
        "id": preference.get("id"),
        "init_point": preference.get("init_point"),
        "sandbox_init_point": preference.get("sandbox_init_point"),
    }


@app.get("/billing/resultado")
def billing_resultado(
    request: Request,
    payment_id: str | None = None,
    collection_id: str | None = None,
    status: str | None = None,
    collection_status: str | None = None,
):
    user = _current_user(request)
    if not user:
        return RedirectResponse("/registro", status_code=303)

    payment_ref = payment_id or collection_id
    payment_status = (status or collection_status or "").strip().lower()
    approved = payment_status == "approved"
    checkout_kind = (request.session.get("pending_checkout_kind") or "plan").strip().lower()
    plan_key = billing_normalize_plan_key(request.session.get("pending_plan_key") or "growth")
    pack_key = (request.session.get("pending_pack_key") or "").strip().lower()

    if payment_ref and MP_ACCESS_TOKEN:
        payment_data = _mercado_pago_request("GET", f"/v1/payments/{payment_ref}")
        payment_status = (payment_data.get("status") or "").strip().lower()
        approved = payment_status == "approved"
        if approved:
            external_reference_raw = (payment_data.get("external_reference") or "").strip()
            external_reference_email, _, external_reference_target = external_reference_raw.partition("|")
            external_reference = _normalize_email(external_reference_email)
            if external_reference and external_reference != _normalize_email(user.get("email")):
                raise HTTPException(status_code=403, detail="El pago pertenece a otro usuario.")
            clean_external_target = (external_reference_target or "").strip().lower()
            if clean_external_target.startswith("pack:"):
                checkout_kind = "pack"
                pack_key = clean_external_target.split(":", 1)[1].strip().lower()
            elif clean_external_target in {"basic", "growth", "enterprise"}:
                checkout_kind = "plan"
                plan_key = clean_external_target

    if approved:
        if checkout_kind == "pack" and pack_key in PDF_PACK_DEFINITIONS:
            _activate_pdf_pack(user.get("email"), pack_key, payment_ref)
        else:
            updated_user = _activate_paid_plan(user.get("email"), payment_ref, plan_key=plan_key)
            billing_record_payment(
                email=updated_user.get("email") or user.get("email") or "",
                payment_id=payment_ref or _new_entity_id("pay"),
                plan_key=plan_key,
                amount=MP_SUBSCRIPTION_PRICE,
                status="approved",
                kind="subscription",
                starts_at=updated_user.get("subscription_started_at"),
                ends_at=updated_user.get("paid_until"),
            )
        request.session.pop("pending_checkout_kind", None)
        request.session.pop("pending_plan_key", None)
        request.session.pop("pending_pack_key", None)
        return RedirectResponse("/planes?billing=approved", status_code=303)
    if payment_status == "pending":
        return RedirectResponse("/planes?billing=pending", status_code=303)
    return RedirectResponse("/planes?billing=failure", status_code=303)

# --- rutas de carpetas
BASE = Path(__file__).resolve().parent
PDF_DIR = BASE / "storage" / "uploads" / "pdfs"
XLS_DIR = BASE / "storage" / "uploads" / "excels"
REP_DIR = BASE / "storage" / "reportes"

# --- batches (lotes) ---
BATCH_ROOT = BASE / "storage" / "batches"
BATCH_ROOT.mkdir(parents=True, exist_ok=True)


def new_batch_id():
    return f"{datetime.now().strftime('%Y%m%d-%H%M%S')}-{secrets.token_hex(2)}"

def _batch_base_dir(batch_id: str) -> Path:
    clean = (batch_id or "").strip()
    if not clean:
        raise HTTPException(status_code=400, detail="batch_id es obligatorio")
    folder = clean if clean.startswith("batch_") else f"batch_{clean}"
    return BATCH_ROOT / folder


def _batch_ocr_status_path(batch_base_dir: Path) -> Path:
    return batch_base_dir / "ocr_status.json"


def _read_batch_ocr_status(batch_base_dir: Path) -> dict:
    status_path = _batch_ocr_status_path(batch_base_dir)
    if not status_path.exists():
        return {}
    try:
        return json.loads(status_path.read_text(encoding="utf-8")) or {}
    except Exception:
        return {}


def _write_batch_ocr_status(batch_base_dir: Path, data: dict) -> None:
    status_path = _batch_ocr_status_path(batch_base_dir)
    try:
        status_path.write_text(
            json.dumps(data or {}, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
    except Exception as exc:
        print(f"[batch-status] no se pudo guardar ocr_status.json: {exc}")

def _pdf_cache_signature(pdf_path: Path) -> str:
    st = pdf_path.stat()
    return f"{st.st_size}:{st.st_mtime_ns}"


def _human_tipo(tipo_value: str | None) -> str | None:
    if tipo_value is None:
        return None
    raw = str(tipo_value).strip()
    if not raw:
        return None
    if raw == "33":
        return "Liq. de granos"
    low = raw.lower()
    if "liquidaci" in low and "grano" in low:
        return "Liq. de granos"
    return raw


def _batch_summary(batch_id: str) -> dict:
    batch_base_dir = _batch_base_dir(batch_id)
    batch_dir = batch_base_dir / "pdfs"
    cache_dir = batch_base_dir / "ocr_cache"
    batch_record = _find_batch_record(batch_id) or {}

    if not batch_dir.exists():
        raise HTTPException(status_code=404, detail="Batch no encontrado")

    pdfs = sorted(batch_dir.glob("*.pdf"))
    items = []
    ocr_listos = 0
    status = _read_batch_ocr_status(batch_base_dir)
    ocr_errores = int(status.get("errores", 0) or 0)
    csv_exportado = bool(status.get("csv_exportado", False))

    for pdf_path in pdfs:
        cache_file = cache_dir / f"{pdf_path.stem}.json"
        tipo = None
        estado_key = "subido"
        estado = "PDF subido (falta OCR)"

        if cache_file.exists():
            try:
                cached = json.loads(cache_file.read_text(encoding="utf-8")) or {}
                a = cached.get("arca", cached)
                tipo = _human_tipo(a.get("tipo_comprobante") or a.get("tipo"))
                estado_key = "ocr_listo"
                estado = "PDF analizado"
                ocr_listos += 1
            except Exception:
                estado_key = "error_cache"
                estado = "Cache OCR con error"

        items.append(
            {
                "archivo": pdf_path.name,
                "tipo": tipo,
                "estado_key": estado_key,
                "estado": estado,
            }
        )

    pendientes_ocr = max(len(items) - ocr_listos, 0)
    listo_exportar = len(items) > 0 and pendientes_ocr == 0 and ocr_errores == 0

    return {
        "batch_id": batch_id,
        "client_id": batch_record.get("client_id"),
        "totales": {
            "pdfs": len(items),
            "ocr_listos": ocr_listos,
            "pendientes_ocr": pendientes_ocr,
            "ocr_errores": ocr_errores,
            "listo_exportar": listo_exportar,
            "csv_exportado": csv_exportado,
        },
        "items": items,
    }

ARCHIVE_DIR = BASE / "storage" / "archive_pdfs"
ARCHIVE_DIR.mkdir(parents=True, exist_ok=True)

def archive_existing_pdfs():
    ts = datetime.now().strftime("%Y%m%d-%H%M%S")
    dest = ARCHIVE_DIR / f"lote_{ts}"
    dest.mkdir(parents=True, exist_ok=True)
    for p in PDF_DIR.glob("*.pdf"):
        shutil.move(str(p), str(dest / p.name))

# crea carpetas si no existen
for d in (PDF_DIR, XLS_DIR, REP_DIR):
    d.mkdir(parents=True, exist_ok=True)
# ===== Helpers OCR (Vision + PyMuPDF) =====


def pdf_page_to_png(pdf_path: Path, out_path: Path, dpi: int = 200, page_index: int = 0):
    """Exporta una página del PDF a PNG."""
    if not pdf_path.exists():
        raise FileNotFoundError(f"No encontré el PDF en:\n{pdf_path}")

    doc = fitz.open(pdf_path)
    if doc.page_count == 0:
        raise ValueError("El PDF no tiene páginas.")
    if page_index < 0 or page_index >= doc.page_count:
        raise ValueError(f"Página fuera de rango. PDF tiene {doc.page_count} páginas.")

    page = doc[page_index]
    pix = page.get_pixmap(dpi=dpi)
    pix.save(str(out_path))
    doc.close()

# (opcional) para no tocar llamadas viejas:
def pdf_first_page_to_png(pdf_path: Path, out_path: Path, dpi: int = 200):
    return pdf_page_to_png(pdf_path, out_path, dpi=dpi, page_index=0)


def _openai_client() -> OpenAI:
    api_key = os.getenv("OPENAI_API_KEY")
    if not api_key:
        raise HTTPException(status_code=500, detail="Falta la variable de entorno OPENAI_API_KEY")
    return OpenAI(api_key=api_key)


def _openai_json_with_retry(client: OpenAI, **kwargs):
    max_attempts = 8
    for attempt in range(max_attempts):
        try:
            return client.chat.completions.create(**kwargs)
        except Exception as exc:
            msg = str(exc).lower()
            is_rate_limit = ("rate limit" in msg) or ("rate_limit_exceeded" in msg) or ("429" in msg)
            is_server_error = ("server_error" in msg) or ("error code: 500" in msg) or (" 500 " in f" {msg} ")
            is_transient_network = (
                "timed out" in msg
                or "timeout" in msg
                or "connection" in msg
                or "temporarily unavailable" in msg
                or "try again" in msg
            )
            retryable = is_rate_limit or is_server_error or is_transient_network
            if not retryable:
                raise
            wait_s = min(12.0, 0.8 * (2 ** attempt))
            print(
                f"[openai] retry intento={attempt+1}/{max_attempts} "
                f"espera={wait_s:.1f}s motivo={'429' if is_rate_limit else '500/red'}"
            )
            time.sleep(wait_s)

    raise HTTPException(
        status_code=503,
        detail="OpenAI no respondio de forma estable tras varios reintentos. Reintenta OCR Lote en 1-2 minutos.",
    )


def openai_extract_from_page(image_path: Path) -> dict:
    """Usa OpenAI visión para extraer campos de la tabla OPERACIÓN de una página de PDF convertida a PNG."""
    with image_path.open("rb") as f:
        b64_image = base64.b64encode(f.read()).decode("utf-8")

    client = _openai_client()
    prompt = (
        "Lee la tabla OPERACIÓN del comprobante. Devuelve JSON con las claves: "
        "subtotal_neto, alicuota_iva, importe_iva, total_operacion_c_iva, coe, numero, fecha. "
        "No calcules valores. Si un dato no aparece claro devuelve null. "
        "Los importes deben conservar exactamente el número leído (con coma o punto según el PDF)."
    )

    resp = _openai_json_with_retry(
        client=client,
        model="gpt-4o-mini",
        temperature=0,
        messages=[
            {
                "role": "system",
                "content": "Eres un asistente que extrae datos de comprobantes y responde solo con JSON válido.",
            },
            {
                "role": "user",
                "content": [
                    {"type": "text", "text": prompt},
                    {
                        "type": "image_url",
                        "image_url": {
                            "url": f"data:image/png;base64,{b64_image}",
                        },
                    },
                ],
            },
        ],
        response_format={"type": "json_object"},
        max_tokens=500,
    )

    try:
        return json.loads(resp.choices[0].message.content)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"No se pudo interpretar la respuesta de OpenAI: {exc}")


def parse_campos(texto: str):
    # --- NETO ---
    neto = _last_amount_in_line_from(r"(?:Subtotal|Importe\s*Neto)\s*[:\-]?\s*", texto)

    # --- IVA (tiene que descartar el 10.5 y agarrar el importe) ---
    iva = None
    m = re.search(r"Importe\s+IVA[^\r\n]*", texto, re.I)
    if m:
        line = m.group(0)
        # saco todos los números
        nums = re.findall(r"\$?\s*(?:\d{1,3}(?:[.,]\d{3})+|\d+)[.,]\d{2}", line)
        # filtro para descartar el 10.5
        nums = [n for n in nums if not re.match(r"^\s*10[.,]5\s*$", n)]
        if nums:
            iva = _money(nums[-1])   # último monto de esa línea

    # --- TOTAL (Importe Neto a Pagar, corto la línea antes de que aparezca 'IVA' o 'Pago') ---
    total = _last_amount_in_line_from(r"Importe\s*Neto\s*a\s*Pagar\s*[:\-]?\s*", texto)

    # --- Número / clave8 ---
    coe = re.search(r"C\.O\.E\.\s*:\s*([\d\.]+)", texto)
    numero = None
    if not coe:
        numero = re.search(
            r"(?:Comprobante|Factura|N[º°]|Nro\.?)\s*[:\-]?\s*([0-9]{3,5}[- ]?[0-9]{4,8})|([0-9]{4}-[0-9]{8})|\b(\d{8,12})\b",
            texto
        )
    clave8 = _last8(coe.group(1) if coe else (numero.group(1) or numero.group(2) or numero.group(3)) if numero else None)

    return {"clave8": clave8, "neto": neto, "iva": iva, "total": total}




@app.get("/api")
def home():
    return {"mensaje": "Bienvenido al Control de Comprobantes"}


@app.get("/batch-resumen")
def batch_resumen(request: Request, batch_id: str):
    user = _require_user(request)
    _assert_batch_access(batch_id, user)
    _set_last_batch_id(request, batch_id)
    client_id = _batch_client_id(batch_id)
    if client_id:
        _set_last_client_id(request, client_id)
    return _batch_summary(batch_id)


@app.post("/subir-pdf")
async def subir_pdfs(
    request: Request,
    pdfs: List[UploadFile] = File(...),
    batch_id: str | None = Form(None),
    client_id: str | None = Form(None),
    period: str | None = Form(None),
):
    user = _require_user(request)
    access = _user_access_state(user)
    valid_uploads = [pdf for pdf in pdfs if pdf.filename and pdf.filename.lower().endswith(".pdf")]

    if not access.get("can_upload"):
        raise HTTPException(status_code=403, detail=access.get("status_text"))

    if access.get("is_demo") and len(valid_uploads) > access.get("quota_remaining", 0):
        raise HTTPException(
            status_code=403,
            detail=f"Te quedan {access.get('quota_remaining', 0)} liquidaciones disponibles en la demo.",
        )
    if access.get("is_paid") and access.get("quota_total", 0) and len(valid_uploads) > access.get("quota_remaining", 0):
        raise HTTPException(
            status_code=403,
            detail=(
                f"Tu plan permite {access.get('quota_total', 0)} PDFs por mes y te quedan "
                f"{access.get('quota_remaining', 0)} disponibles."
            ),
        )

    client = None
    clean_client_id = (client_id or "").strip()
    period_clean = _normalize_period(period)
    if _is_accountant_user(user):
        if batch_id:
            record = _find_batch_record(batch_id)
            record_client_id = (record or {}).get("client_id")
            if record_client_id and clean_client_id and clean_client_id != record_client_id:
                raise HTTPException(status_code=400, detail="El lote ya pertenece a otro cliente.")
            effective_client_id = record_client_id or clean_client_id
            client = _get_client_for_user(effective_client_id, user)
            existing_period = _infer_batch_period(record or {})
            if existing_period and period_clean and existing_period != period_clean:
                raise HTTPException(status_code=400, detail="El periodo no coincide con el que ya tiene este lote.")
            period_clean = existing_period or period_clean
        else:
            client = _get_client_for_user(clean_client_id, user)
            if not period_clean:
                raise HTTPException(status_code=400, detail="Necesitas indicar el periodo de trabajo.")
            period_batch = _find_batch_for_client_period(client.get("id"), period_clean)
            if period_batch:
                batch_id = period_batch.get("id")
    elif clean_client_id:
        client = _get_client_for_user(clean_client_id, user)

    if not batch_id:
        batch_id = new_batch_id()

    batch_base_dir = _batch_base_dir(batch_id)
    _assert_batch_access(batch_id, user)
    batch_dir = batch_base_dir / "pdfs"
    status_path = _batch_ocr_status_path(batch_base_dir)
    batch_dir.mkdir(parents=True, exist_ok=True)
    PDF_DIR.mkdir(parents=True, exist_ok=True)
    _write_batch_owner(batch_base_dir, user, client=client)

    if client:
        batch_record = _upsert_batch_record(
            user,
            client,
            batch_id,
            period=period_clean,
            status="uploaded",
            batch_folder=batch_base_dir.name,
            pdf_count=len(valid_uploads),
            ocr_listos=0,
            ocr_errores=0,
        )
        _set_last_client_id(request, client.get("id"))
    else:
        batch_record = _find_batch_record(batch_id)

    if status_path.exists():
        try:
            status_path.unlink()
        except Exception:
            pass

    guardados = []
    legacy_guardados = 0

    for pdf in pdfs:
        if not pdf.filename:
            continue

        # acepta .PDF / .pdf
        if not pdf.filename.lower().endswith(".pdf"):
            continue

        content = await pdf.read()
        if not content:
            continue

        # 1) carpeta vieja (legacy para /ocr-pdf)
        try:
            (PDF_DIR / pdf.filename).write_bytes(content)
            legacy_guardados += 1
        except Exception as exc:
            print(f"[subir-pdf] legacy no guardado para {pdf.filename}: {exc}")

        # 2) carpeta del lote (batch)
        (batch_dir / pdf.filename).write_bytes(content)

        guardados.append(pdf.filename)
        if client:
            _upsert_comprobante_record(
                batch_id=batch_id,
                client_id=client.get("id"),
                user=user,
                archivo=pdf.filename,
                data={
                    "estado": "subido",
                    "tipo": None,
                    "fecha_emision": None,
                    "cuit_comprador": None,
                    "denominacion_comprador": None,
                },
            )

    if not guardados:
        raise HTTPException(status_code=400, detail="No se subieron PDFs válidos")

    if access.get("is_demo"):
        users = _load_users()
        email = _normalize_email(user.get("email"))
        current_user = users.get(email) or user
        current_user["quota_used"] = int(current_user.get("quota_used", 0) or 0) + len(guardados)
        current_user["updated_at"] = _dt_to_iso(_utcnow())
        users[email] = current_user
        _save_users(users)

    print(
        f"[subir-pdf] batch_id={batch_id} pdfs_recibidos={len(pdfs)} "
        f"guardados_batch={len(guardados)} guardados_legacy={legacy_guardados}"
    )
    if client:
        _upsert_batch_record(
            user,
            client,
            batch_id,
            period=period_clean,
            status="uploaded",
            batch_folder=batch_base_dir.name,
            pdf_count=len(list(batch_dir.glob("*.pdf"))),
            ocr_listos=(batch_record or {}).get("ocr_listos", 0),
            ocr_errores=(batch_record or {}).get("ocr_errores", 0),
        )
    _set_last_batch_id(request, batch_id)
    return {
        "batch_id": batch_id,
        "client_id": (client or {}).get("id"),
        "archivos_subidos": guardados,
        "cantidad": len(guardados),
    }


@app.post("/subir-excel")
async def subir_excel(xls: UploadFile = File(...)):
    name = xls.filename.lower()
    if not (name.endswith(".xlsx") or name.endswith(".xls")):
        raise HTTPException(status_code=400, detail="Debe ser un Excel (.xlsx/.xls)")
    destino = XLS_DIR / xls.filename
    with destino.open("wb") as f:
        shutil.copyfileobj(xls.file, f)
    return {"archivo": xls.filename, "estado": "guardado", "ruta": str(destino)}

@app.post("/ocr-pdf")
async def ocr_pdf(nombre_pdf: str | None = None):
    """
    Un solo OCR: devuelve campos de OPERACIÓN (visión) + campos ARCA (incluye deducciones y retención IVA).
    Si no pasás nombre_pdf, usa el PDF más reciente.
    """
    # 1) Elegir PDF
    if nombre_pdf:
        pdf_path = PDF_DIR / nombre_pdf
        if not pdf_path.exists():
            raise HTTPException(404, "PDF no encontrado en storage/uploads/pdfs")
    else:
        pdfs = sorted(PDF_DIR.glob("*.pdf"), key=lambda p: p.stat().st_mtime, reverse=True)
        if not pdfs:
            raise HTTPException(400, "No hay PDFs subidos")
        pdf_path = pdfs[0]

    # 2) OCR visión para tabla OPERACIÓN (lo que ya tenías)
    png_path = pdf_path.with_name("tmp_primera_pagina.png")
    pdf_first_page_to_png(pdf_path, png_path)
    campos_operacion = openai_extract_from_page(png_path)

    # 3) Lectura ARCA completa (texto/tablas + fallback a visión si falta algo)
    fila_arca = parse_pdf_for_arca(pdf_path)

    # 4) Devolver todo junto
    return {
        "pdf": pdf_path.name,
        "operacion": campos_operacion,
        "arca": {
            "fecha_emision": fila_arca.fecha_emision,
            "tipo_comprobante": fila_arca.tipo_comprobante,
            "punto_venta": fila_arca.punto_venta,
            "numero_comprobante": fila_arca.numero_comprobante,
            "numero_hasta": _last8(fila_arca.numero_comprobante),
            "neto_105": fila_arca.neto_105,
            "iva_105": fila_arca.iva_105,
            "neto_21": fila_arca.neto_21,
            "iva_21": fila_arca.iva_21,
            "importe_no_gravado": fila_arca.importe_no_gravado,
            "deducciones_total": fila_arca.deducciones_total,
            "deducciones_items": fila_arca.deducciones_items or [],
            "retencion_iva": fila_arca.retencion_iva,
            "importe_neto_a_pagar": fila_arca.importe_neto_a_pagar,
            "cuit_comprador": fila_arca.cuit_comprador,
            "denominacion_comprador": fila_arca.denominacion_comprador,
        },
        "reportes": fila_arca.reportes or {},
        "preview_png": str(png_path.relative_to(BASE)),
        "pagina_procesada": 1,
    }

@app.post("/ocr-lote")
async def ocr_lote(
    request: Request,
    batch_id: str = Form(...),
    force_reprocess: bool = Form(False),
):
    user = _require_user(request)
    _assert_batch_access(batch_id, user)
    batch_record = _find_batch_record(batch_id)
    client = None
    if batch_record and batch_record.get("client_id"):
        client = _get_client_for_user(batch_record.get("client_id"), user)
        _set_last_client_id(request, client.get("id"))
    batch_base_dir = _batch_base_dir(batch_id)
    batch_dir = batch_base_dir / "pdfs"
    if not batch_dir.exists():
        raise HTTPException(404, "Batch no encontrado")

    pdfs = sorted(batch_dir.glob("*.pdf"))
    if not pdfs:
        raise HTTPException(400, "No hay PDFs en ese batch")

    # carpeta cache del OCR
    cache_dir = batch_base_dir / "ocr_cache"
    cache_dir.mkdir(parents=True, exist_ok=True)
    if client:
        _upsert_batch_record(user, client, batch_id, status="processing", batch_folder=batch_base_dir.name, pdf_count=len(pdfs))

    resultados = []
    ok_count = 0
    reused_count = 0
    print(f"[ocr-lote] batch_id={batch_id} pdfs_en_batch={len(pdfs)}")

    for pdf_path in pdfs:
        try:
            cache_file = cache_dir / f"{pdf_path.stem}.json"
            pdf_sig = _pdf_cache_signature(pdf_path)

            if (not force_reprocess) and cache_file.exists():
                try:
                    cached = json.loads(cache_file.read_text(encoding="utf-8")) or {}
                    if (
                        cached.get("_pdf_sig") == pdf_sig
                        and (
                            cached.get("neto_105") is not None
                            or cached.get("iva_105") is not None
                            or cached.get("neto_21") is not None
                            or cached.get("iva_21") is not None
                        )
                    ):
                        resultados.append({"pdf": pdf_path.name, "ok": True, "reused_cache": True})
                        ok_count += 1
                        reused_count += 1
                        continue
                except Exception:
                    pass

            # tu OCR “viejo” + parser ARCA (como ya lo tenés)
            fila_arca = parse_pdf_for_arca(pdf_path)

            data = {
                "pdf": pdf_path.name,
                "fecha_emision": fila_arca.fecha_emision,
                "tipo": fila_arca.tipo_comprobante,
                "tipo_comprobante": fila_arca.tipo_comprobante,
                "pv": fila_arca.punto_venta,
                "punto_venta": fila_arca.punto_venta,
                "nro": fila_arca.numero_comprobante,
                "numero_comprobante": fila_arca.numero_comprobante,
                "neto_105": fila_arca.neto_105,
                "iva_105": fila_arca.iva_105,
                "neto_21": fila_arca.neto_21,
                "iva_21": fila_arca.iva_21,
                "importe_no_gravado": fila_arca.importe_no_gravado,
                "deducciones": fila_arca.deducciones_total,
                "deducciones_total": fila_arca.deducciones_total,
                "deducciones_items": fila_arca.deducciones_items or [],
                "retencion_iva": fila_arca.retencion_iva,
                "importe_neto_a_pagar": fila_arca.importe_neto_a_pagar,
                "cuit": fila_arca.cuit_comprador,
                "cuit_comprador": fila_arca.cuit_comprador,
                "denominacion": fila_arca.denominacion_comprador,
                "denominacion_comprador": fila_arca.denominacion_comprador,
                "reportes": fila_arca.reportes or {},
                "destino": (fila_arca.reportes or {}).get("destino") if isinstance(fila_arca.reportes, dict) else None,
                "origen": (fila_arca.reportes or {}).get("origen") if isinstance(fila_arca.reportes, dict) else None,
                "procedencia_mercaderia": (fila_arca.reportes or {}).get("procedencia_mercaderia") if isinstance(fila_arca.reportes, dict) else None,
                "grano": (fila_arca.reportes or {}).get("grano") if isinstance(fila_arca.reportes, dict) else None,
                "_pdf_sig": pdf_sig,
            }

            # ✅ guardar cache por pdf (NO volver a llamar OpenAI en export)
            cache_file.write_text(
                json.dumps(data, ensure_ascii=False, indent=2),
                encoding="utf-8"
            )

            if client:
                _upsert_comprobante_record(
                    batch_id=batch_id,
                    client_id=client.get("id"),
                    user=user,
                    archivo=pdf_path.name,
                    data={
                        "estado": "procesado",
                        "tipo": data.get("tipo_comprobante") or data.get("tipo"),
                        "fecha_emision": data.get("fecha_emision"),
                        "numero_comprobante": data.get("numero_comprobante"),
                        "cuit_comprador": data.get("cuit_comprador"),
                        "denominacion_comprador": data.get("denominacion_comprador"),
                        "origen": data.get("origen"),
                        "destino": data.get("destino"),
                        "grano": data.get("grano"),
                        "reportes": data.get("reportes") or {},
                    },
                )

            resultados.append({"pdf": pdf_path.name, "ok": True})
            ok_count += 1

        except Exception as e:
            resultados.append({"pdf": pdf_path.name, "ok": False, "error": str(e)})
            if client:
                _upsert_comprobante_record(
                    batch_id=batch_id,
                    client_id=client.get("id"),
                    user=user,
                    archivo=pdf_path.name,
                    data={"estado": "error", "error": str(e)},
                )
            print(f"[ocr-lote] error pdf={pdf_path.name}: {e}")
        finally:
            # Suaviza picos de TPM al procesar lotes grandes.
            time.sleep(0.25)

    print(
        f"[ocr-lote] batch_id={batch_id} procesados={len(resultados)} "
        f"con_cache={ok_count} reutilizados={reused_count} errores={len(resultados) - ok_count}"
    )

    prev_status = _read_batch_ocr_status(batch_base_dir)
    _write_batch_ocr_status(
        batch_base_dir,
        {
            "batch_id": batch_id,
            "pdfs_en_lote": len(pdfs),
            "procesados": len(resultados),
            "con_cache": ok_count,
            "errores": len(resultados) - ok_count,
            "csv_exportado": bool(prev_status.get("csv_exportado", False)),
        },
    )

    if client:
        _upsert_batch_record(
            user,
            client,
            batch_id,
            status="processed" if (len(resultados) - ok_count) == 0 else "processed_with_errors",
            batch_folder=batch_base_dir.name,
            pdf_count=len(pdfs),
            ocr_listos=ok_count,
            ocr_errores=len(resultados) - ok_count,
            processed_at=_dt_to_iso(_utcnow()),
        )

    _set_last_batch_id(request, batch_id)
    return {
        "batch_id": batch_id,
        "client_id": (client or {}).get("id"),
        "pdfs_en_lote": len(pdfs),
        "procesados": len(resultados),
        "con_cache": ok_count,
        "reutilizados": reused_count,
        "errores": [r for r in resultados if not r.get("ok")],
        "resultados": resultados,
    }


@app.post("/export-arca")
async def export_arca(
    request: Request,
    batch_id: str = Form(...),
    export_mode: str = Form("unificado"),  # unificado | sin_ajuste | con_ajuste
):
    user = _require_user(request)
    _assert_batch_access(batch_id, user)
    batch_record = _find_batch_record(batch_id)
    client = None
    if batch_record and batch_record.get("client_id"):
        client = _get_client_for_user(batch_record.get("client_id"), user)
        _set_last_client_id(request, client.get("id"))
    batch_base_dir = _batch_base_dir(batch_id)
    batch_dir = batch_base_dir / "pdfs"
    if not batch_dir.exists():
        raise HTTPException(404, "Batch no encontrado")

    pdfs_all = sorted(batch_dir.glob("*.pdf"))
    if not pdfs_all:
        raise HTTPException(400, "No hay PDFs en ese batch")

    mode = (export_mode or "unificado").strip().lower()
    if mode not in {"unificado", "sin_ajuste", "con_ajuste"}:
        raise HTTPException(400, "export_mode inválido (usar: unificado, sin_ajuste, con_ajuste)")

    if mode == "unificado":
        pdfs = pdfs_all
    elif mode == "sin_ajuste":
        pdfs = [p for p in pdfs_all if not _pdf_has_ajuste(p)]
    else:
        pdfs = [p for p in pdfs_all if _pdf_has_ajuste(p)]

    if not pdfs:
        raise HTTPException(400, f"No hay PDFs para export_mode={mode} en ese lote")

    headers, registros, errores = _build_export_registros(batch_base_dir, pdfs)

    if not registros:
        raise HTTPException(
            status_code=400,
            detail={
                "mensaje": "No hay cache (corré OCR Lote antes de exportar).",
                "errores": errores,
            },
        )

    nombre_archivo = timestamped_filename(f"arca_{mode}_{batch_id}", "csv")
    out_path = REP_DIR / nombre_archivo
    save_arca_csv(out_path, headers, registros)
    print(
        f"[export-arca] batch_id={batch_id} filas_generadas={len(registros)} "
        f"errores={len(errores)} export_mode={mode} reporte={nombre_archivo}"
    )

    prev_status = _read_batch_ocr_status(batch_base_dir)
    _write_batch_ocr_status(
        batch_base_dir,
        {
            "batch_id": batch_id,
            "pdfs_en_lote": len(pdfs_all),
            "procesados": prev_status.get("procesados", len(registros)),
            "con_cache": prev_status.get("con_cache", len(registros)),
            "errores": prev_status.get("errores", 0),
            "csv_exportado": True,
            "export_mode": mode,
            "reporte": nombre_archivo,
        },
    )

    if client:
        _register_export_record(
            user=user,
            client_id=client.get("id"),
            batch_id=batch_id,
            export_kind="arca",
            file_format="csv",
            filename=nombre_archivo,
            extra={"export_mode": mode, "rows": len(registros)},
        )
        _upsert_batch_record(
            user,
            client,
            batch_id,
            status="exported",
            batch_folder=batch_base_dir.name,
            pdf_count=len(pdfs_all),
            ocr_listos=prev_status.get("con_cache", len(registros)),
            ocr_errores=prev_status.get("errores", 0),
            last_export_at=_dt_to_iso(_utcnow()),
        )

    return {
        "batch_id": batch_id,
        "client_id": (client or {}).get("id"),
        "export_mode": mode,
        "pdfs_en_lote": len(pdfs_all),
        "pdfs_filtrados": len(pdfs),
        "pdfs_con_cache": len(registros),
        "filas_generadas": len(registros),
        "errores": errores,
        "reporte": nombre_archivo,
        "url_descarga": f"/descargar/{nombre_archivo}",
    }


@app.post("/export-iva-simple-txt")
async def export_iva_simple_txt(
    request: Request,
    batch_id: str = Form(...),
    export_mode: str = Form("unificado"),  # unificado | sin_ajuste | con_ajuste
):
    user = _require_user(request)
    _assert_batch_access(batch_id, user)
    batch_record = _find_batch_record(batch_id)
    client = None
    if batch_record and batch_record.get("client_id"):
        client = _get_client_for_user(batch_record.get("client_id"), user)
        _set_last_client_id(request, client.get("id"))
    batch_base_dir = _batch_base_dir(batch_id)
    batch_dir = batch_base_dir / "pdfs"
    if not batch_dir.exists():
        raise HTTPException(404, "Batch no encontrado")

    pdfs_all = sorted(batch_dir.glob("*.pdf"))
    if not pdfs_all:
        raise HTTPException(400, "No hay PDFs en ese batch")

    mode = (export_mode or "unificado").strip().lower()
    if mode not in {"unificado", "sin_ajuste", "con_ajuste"}:
        raise HTTPException(400, "export_mode inválido (usar: unificado, sin_ajuste, con_ajuste)")

    if mode == "unificado":
        pdfs = pdfs_all
    elif mode == "sin_ajuste":
        pdfs = [p for p in pdfs_all if not _pdf_has_ajuste(p)]
    else:
        pdfs = [p for p in pdfs_all if _pdf_has_ajuste(p)]

    if not pdfs:
        raise HTTPException(400, f"No hay PDFs para export_mode={mode} en ese lote")

    headers, registros, errores = _build_export_registros(batch_base_dir, pdfs)
    if not registros:
        raise HTTPException(
            status_code=400,
            detail={
                "mensaje": "No hay cache (corré OCR Lote antes de exportar).",
                "errores": errores,
            },
        )

    cbte_lines, alicuotas_lines = build_iva_simple_txt_lines(headers, registros)
    if not cbte_lines:
        raise HTTPException(400, "No hay comprobantes válidos para generar TXT IVA Simple")

    cbte_name = "LIBRO_IVA_DIGITAL_VENTAS_CBTE.txt"
    alicuotas_name = "LIBRO_IVA_DIGITAL_VENTAS_ALICUOTAS.txt"
    zip_name = timestamped_filename(f"iva_simple_{mode}_{batch_id}", "zip")
    zip_path = REP_DIR / zip_name

    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(cbte_name, "\n".join(cbte_lines) + "\n")
        zf.writestr(alicuotas_name, ("\n".join(alicuotas_lines) + "\n") if alicuotas_lines else "")

    print(
        f"[export-iva-simple-txt] batch_id={batch_id} filas={len(cbte_lines)} "
        f"alicuotas={len(alicuotas_lines)} errores={len(errores)} zip={zip_name}"
    )

    if client:
        _register_export_record(
            user=user,
            client_id=client.get("id"),
            batch_id=batch_id,
            export_kind="iva_simple",
            file_format="txt_zip",
            filename=zip_name,
            extra={"export_mode": mode, "rows": len(cbte_lines)},
        )
        _upsert_batch_record(
            user,
            client,
            batch_id,
            status="exported",
            batch_folder=batch_base_dir.name,
            pdf_count=len(pdfs_all),
            ocr_listos=len(registros),
            ocr_errores=len(errores),
            last_export_at=_dt_to_iso(_utcnow()),
        )

    return {
        "batch_id": batch_id,
        "client_id": (client or {}).get("id"),
        "export_mode": mode,
        "filas_generadas": len(cbte_lines),
        "alicuotas_generadas": len(alicuotas_lines),
        "errores": errores,
        "reporte": zip_name,
        "archivos": [cbte_name, alicuotas_name],
        "url_descarga": f"/descargar/{zip_name}",
    }


@app.post("/export-arca-compras-gastos")
async def export_arca_compras_gastos(
    request: Request,
    batch_id: str = Form(...),
    export_mode: str = Form("unificado"),
):
    user = _require_user(request)
    _assert_batch_access(batch_id, user)
    batch_base_dir = _batch_base_dir(batch_id)
    batch_dir = batch_base_dir / "pdfs"
    if not batch_dir.exists():
        raise HTTPException(404, "Batch no encontrado")

    pdfs_all = sorted(batch_dir.glob("*.pdf"))
    if not pdfs_all:
        raise HTTPException(400, "No hay PDFs en ese batch")

    mode = (export_mode or "unificado").strip().lower()
    if mode not in {"unificado", "sin_ajuste", "con_ajuste"}:
        raise HTTPException(400, "export_mode inválido (usar: unificado, sin_ajuste, con_ajuste)")

    if mode == "unificado":
        pdfs = pdfs_all
    elif mode == "sin_ajuste":
        pdfs = [p for p in pdfs_all if not _pdf_has_ajuste(p)]
    else:
        pdfs = [p for p in pdfs_all if _pdf_has_ajuste(p)]

    if not pdfs:
        raise HTTPException(400, f"No hay PDFs para export_mode={mode} en ese lote")

    headers, registros, errores = _build_export_registros_compras_gastos(batch_base_dir, pdfs)
    if not registros:
        raise HTTPException(
            status_code=400,
            detail={
                "mensaje": "No encontramos deducciones con gasto para armar compras-gastos en este lote.",
                "errores": errores,
            },
        )

    nombre_archivo = timestamped_filename(f"arca_compras_gastos_{mode}_{batch_id}", "csv")
    out_path = REP_DIR / nombre_archivo
    save_arca_csv(out_path, headers, registros)

    return {
        "batch_id": batch_id,
        "export_mode": mode,
        "filas_generadas": len(registros),
        "errores": errores,
        "reporte": nombre_archivo,
        "url_descarga": f"/descargar/{nombre_archivo}",
    }


@app.post("/export-iva-simple-compras-gastos-txt")
async def export_iva_simple_compras_gastos_txt(
    request: Request,
    batch_id: str = Form(...),
    export_mode: str = Form("unificado"),
):
    user = _require_user(request)
    _assert_batch_access(batch_id, user)
    batch_base_dir = _batch_base_dir(batch_id)
    batch_dir = batch_base_dir / "pdfs"
    if not batch_dir.exists():
        raise HTTPException(404, "Batch no encontrado")

    pdfs_all = sorted(batch_dir.glob("*.pdf"))
    if not pdfs_all:
        raise HTTPException(400, "No hay PDFs en ese batch")

    mode = (export_mode or "unificado").strip().lower()
    if mode not in {"unificado", "sin_ajuste", "con_ajuste"}:
        raise HTTPException(400, "export_mode inválido (usar: unificado, sin_ajuste, con_ajuste)")

    if mode == "unificado":
        pdfs = pdfs_all
    elif mode == "sin_ajuste":
        pdfs = [p for p in pdfs_all if not _pdf_has_ajuste(p)]
    else:
        pdfs = [p for p in pdfs_all if _pdf_has_ajuste(p)]

    if not pdfs:
        raise HTTPException(400, f"No hay PDFs para export_mode={mode} en ese lote")

    headers, registros, errores = _build_export_registros_compras_gastos(batch_base_dir, pdfs)
    if not registros:
        raise HTTPException(
            status_code=400,
            detail={
                "mensaje": "No encontramos deducciones con gasto para armar compras-gastos en este lote.",
                "errores": errores,
            },
        )

    cbte_lines, alicuotas_lines = build_iva_simple_compras_txt_lines(headers, registros)
    if not cbte_lines:
        raise HTTPException(400, "No hay comprobantes válidos para generar TXT IVA Simple compras-gastos")

    cbte_name = "LIBRO_IVA_DIGITAL_COMPRAS_ORDINARIAS_CBTE.txt"
    alicuotas_name = "LIBRO_IVA_DIGITAL_COMPRAS_ORDINARIAS_ALICUOTAS.txt"
    zip_name = timestamped_filename(f"iva_simple_compras_gastos_{mode}_{batch_id}", "zip")
    zip_path = REP_DIR / zip_name

    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(cbte_name, "\n".join(cbte_lines) + "\n")
        zf.writestr(alicuotas_name, ("\n".join(alicuotas_lines) + "\n") if alicuotas_lines else "")

    return {
        "batch_id": batch_id,
        "export_mode": mode,
        "filas_generadas": len(cbte_lines),
        "alicuotas_generadas": len(alicuotas_lines),
        "errores": errores,
        "reporte": zip_name,
        "archivos": [cbte_name, alicuotas_name],
        "url_descarga": f"/descargar/{zip_name}",
    }


@app.post("/export-iva-simple-ventas-compras-txt")
async def export_iva_simple_ventas_compras_txt(
    request: Request,
    batch_id: str = Form(...),
    export_mode: str = Form("unificado"),
):
    user = _require_user(request)
    _assert_batch_access(batch_id, user)
    batch_base_dir = _batch_base_dir(batch_id)
    batch_dir = batch_base_dir / "pdfs"
    if not batch_dir.exists():
        raise HTTPException(404, "Batch no encontrado")

    pdfs_all = sorted(batch_dir.glob("*.pdf"))
    if not pdfs_all:
        raise HTTPException(400, "No hay PDFs en ese batch")

    mode = (export_mode or "unificado").strip().lower()
    if mode not in {"unificado", "sin_ajuste", "con_ajuste"}:
        raise HTTPException(400, "export_mode inválido (usar: unificado, sin_ajuste, con_ajuste)")

    if mode == "unificado":
        pdfs = pdfs_all
    elif mode == "sin_ajuste":
        pdfs = [p for p in pdfs_all if not _pdf_has_ajuste(p)]
    else:
        pdfs = [p for p in pdfs_all if _pdf_has_ajuste(p)]

    if not pdfs:
        raise HTTPException(400, f"No hay PDFs para export_mode={mode} en ese lote")

    ventas_headers, ventas_registros, ventas_errores = _build_export_registros(batch_base_dir, pdfs)
    if not ventas_registros:
        raise HTTPException(
            status_code=400,
            detail={
                "mensaje": "No hay comprobantes de ventas listos para exportar.",
                "errores": ventas_errores,
            },
        )

    ventas_cbte, ventas_alic = build_iva_simple_txt_lines(ventas_headers, ventas_registros)
    compras_headers, compras_registros, compras_errores = _build_export_registros_compras_gastos(batch_base_dir, pdfs)
    compras_cbte, compras_alic = [], []
    if compras_registros:
        compras_cbte, compras_alic = build_iva_simple_compras_txt_lines(compras_headers, compras_registros)

    zip_name = timestamped_filename(f"iva_simple_ventas_compras_{mode}_{batch_id}", "zip")
    zip_path = REP_DIR / zip_name

    archivos = []
    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        ventas_cbte_name = "LIBRO_IVA_DIGITAL_VENTAS_CBTE.txt"
        ventas_alic_name = "LIBRO_IVA_DIGITAL_VENTAS_ALICUOTAS.txt"
        zf.writestr(ventas_cbte_name, "\n".join(ventas_cbte) + "\n")
        zf.writestr(ventas_alic_name, ("\n".join(ventas_alic) + "\n") if ventas_alic else "")
        archivos.extend([ventas_cbte_name, ventas_alic_name])

        if compras_cbte:
            compras_cbte_name = "LIBRO_IVA_DIGITAL_COMPRAS_ORDINARIAS_CBTE.txt"
            compras_alic_name = "LIBRO_IVA_DIGITAL_COMPRAS_ORDINARIAS_ALICUOTAS.txt"
            zf.writestr(compras_cbte_name, "\n".join(compras_cbte) + "\n")
            zf.writestr(compras_alic_name, ("\n".join(compras_alic) + "\n") if compras_alic else "")
            archivos.extend([compras_cbte_name, compras_alic_name])

    return {
        "batch_id": batch_id,
        "export_mode": mode,
        "ventas_filas_generadas": len(ventas_cbte),
        "ventas_alicuotas_generadas": len(ventas_alic),
        "compras_filas_generadas": len(compras_cbte),
        "compras_alicuotas_generadas": len(compras_alic),
        "errores": {
            "ventas": ventas_errores,
            "compras": compras_errores,
        },
        "reporte": zip_name,
        "archivos": archivos,
        "url_descarga": f"/descargar/{zip_name}",
    }

# ========= Helpers =========


from datetime import datetime


def _build_export_registros(batch_base_dir: Path, pdfs: list[Path]):
    headers = load_headers()
    registros = []
    errores = []

    cache_dir = batch_base_dir / "ocr_cache"
    for pdf_path in pdfs:
        try:
            cache_file = cache_dir / f"{pdf_path.stem}.json"

            if cache_file.exists():
                cached = json.loads(cache_file.read_text(encoding="utf-8")) or {}
                a = cached.get("arca", cached)
                tipo_raw = str(a.get("tipo_comprobante") or a.get("tipo") or "")
                tipo_digits = "".join(ch for ch in tipo_raw if ch.isdigit())
                pv_raw = a.get("punto_venta") or a.get("pv")
                if tipo_digits.startswith("33"):
                    pv_raw = "00"
                fila = ArcaRow(
                    fecha_emision=a.get("fecha_emision"),
                    tipo_comprobante=tipo_raw,
                    punto_venta=pv_raw,
                    numero_comprobante=a.get("numero_comprobante") or a.get("nro"),
                    neto_105=_money(a.get("neto_105")),
                    iva_105=_money(a.get("iva_105")),
                    neto_21=_money(a.get("neto_21")),
                    iva_21=_money(a.get("iva_21")),
                    importe_no_gravado=_money(a.get("importe_no_gravado")),
                    deducciones_total=_money(a.get("deducciones_total") or a.get("deducciones")),
                    retencion_iva=_money(a.get("retencion_iva")),
                    importe_neto_a_pagar=_money(a.get("importe_neto_a_pagar")),
                    cuit_comprador=a.get("cuit_comprador") or a.get("cuit"),
                    denominacion_comprador=a.get("denominacion_comprador") or a.get("denominacion"),
                )
            else:
                errores.append(
                    {
                        "archivo": pdf_path.name,
                        "error": "No hay cache (corré OCR Lote antes de exportar).",
                    }
                )
                print(f"[export] sin_cache pdf={pdf_path.name}")
                continue

            registros.append(fila.to_record(headers))
        except Exception as exc:
            errores.append({"archivo": pdf_path.name, "error": str(exc)})
            print(f"[export] error pdf={pdf_path.name}: {exc}")

    return headers, _sorted_export_records(headers, registros), errores


def _build_gastos_compras_row(a: dict) -> ArcaRow | None:
    items = a.get("deducciones_items")
    if not isinstance(items, list) or not items:
        return None

    neto_105 = 0.0
    iva_105 = 0.0
    neto_21 = 0.0
    iva_21 = 0.0
    otros_tributos = 0.0
    found_any = False

    for item in items:
        if not isinstance(item, dict):
            continue
        base = _money(item.get("base_calculo")) or 0.0
        alic = _money(item.get("alicuota"))
        iva = _money(item.get("importe_iva")) or 0.0
        ded = _money(item.get("deducciones"))
        if abs(base) < 0.0000001 and abs(iva) < 0.0000001 and (ded is None or abs(ded) < 0.0000001):
            continue

        found_any = True
        if alic is not None and abs(alic - 10.5) < 0.25:
            neto_105 += base
            iva_105 += iva
        elif alic is not None and abs(alic - 21.0) < 0.25:
            neto_21 += base
            iva_21 += iva
        elif alic is not None and abs(alic) < 0.01:
            otros_tributos += base or (ded or 0.0)
        else:
            otros_tributos += ded if ded is not None else (base + iva)

    if not found_any:
        return None

    numero_completo = str(a.get("numero_comprobante") or a.get("nro") or "")
    numero_digitos = re.sub(r"\D", "", numero_completo)
    punto_venta = numero_digitos[:4] if len(numero_digitos) >= 12 else (a.get("punto_venta") or a.get("pv") or "")

    fecha = str(a.get("fecha_emision") or "").strip()
    if re.match(r"^\d{2}/\d{2}/\d{4}$", fecha):
        dd, mm, yyyy = fecha.split("/")
        fecha = f"{yyyy}-{mm}-{dd}"

    return ArcaRow(
        fecha_emision=fecha,
        tipo_comprobante="1",
        punto_venta=punto_venta,
        numero_comprobante=numero_completo,
        neto_105=neto_105 or None,
        iva_105=iva_105 or None,
        neto_21=neto_21 or None,
        iva_21=iva_21 or None,
        importe_otros_tributos=otros_tributos or None,
        cuit_comprador=a.get("cuit_comprador") or a.get("cuit"),
        denominacion_comprador=a.get("denominacion_comprador") or a.get("denominacion"),
        deducciones_items=items,
    )


def _extract_deducciones_items_from_pdf(pdf_path: Path) -> list[dict]:
    try:
        with pdfplumber.open(pdf_path) as pdf:
            out: list[dict] = []
            for page in pdf.pages:
                text = page.extract_text() or ""
                out.extend(_extract_deducciones_items(page, text))
            return out
    except Exception:
        return []


def _build_export_registros_compras_gastos(batch_base_dir: Path, pdfs: list[Path]):
    headers = load_headers_compras()
    registros = []
    errores = []

    cache_dir = batch_base_dir / "ocr_cache"
    for pdf_path in pdfs:
        try:
            cache_file = cache_dir / f"{pdf_path.stem}.json"
            if not cache_file.exists():
                errores.append(
                    {
                        "archivo": pdf_path.name,
                        "error": "No hay cache (corré OCR Lote antes de exportar).",
                    }
                )
                continue

            cached = json.loads(cache_file.read_text(encoding="utf-8")) or {}
            a = cached.get("arca", cached)
            if not isinstance(a.get("deducciones_items"), list) or not a.get("deducciones_items"):
                a["deducciones_items"] = _extract_deducciones_items_from_pdf(pdf_path)
            fila = _build_gastos_compras_row(a)
            if fila is None:
                continue
            registros.append(fila.to_record(headers))
        except Exception as exc:
            errores.append({"archivo": pdf_path.name, "error": str(exc)})
            print(f"[export-compras-gastos] error pdf={pdf_path.name}: {exc}")

    return headers, _sorted_export_records(headers, registros), errores


def _iter_batch_dirs_sorted() -> list[Path]:
    if not BATCH_ROOT.exists():
        return []

    def _batch_sort_key(path: Path) -> tuple[int, str]:
        name = path.name.replace("batch_", "", 1)
        if re.fullmatch(r"\d{8}-\d{6}", name):
            return (1, name)
        return (0, name)

    return sorted(
        [p for p in BATCH_ROOT.iterdir() if p.is_dir()],
        key=_batch_sort_key,
        reverse=True,
    )


def _find_latest_ready_batch_dir(user: dict | None = None) -> Path | None:
    for batch_dir in _iter_batch_dirs_sorted():
        batch_id = batch_dir.name.replace("batch_", "", 1)
        if user:
            record = _find_batch_record(batch_id)
            if record and record.get("user_id") != _user_scope_id(user):
                continue
            if not record and not user.get("owner_bypass"):
                owner = _read_batch_owner(batch_dir)
                if _normalize_email(owner.get("email")) != _user_scope_id(user):
                    continue
        cache_dir = batch_dir / "ocr_cache"
        if not cache_dir.exists():
            continue

        cache_files = list(cache_dir.glob("*.json"))
        if not cache_files:
            continue

        status = _read_batch_ocr_status(batch_dir)
        procesados = int(status.get("procesados", 0) or 0)
        if procesados > 0 or cache_files:
            return batch_dir

    return None


def _batch_dir_for_report(batch_id: str | None = None, user: dict | None = None) -> Path:
    if batch_id:
        batch_dir = _batch_base_dir(batch_id)
        if not batch_dir.exists():
            raise HTTPException(404, "Batch no encontrado")
        if user:
            _assert_batch_access(batch_id, user)
        return batch_dir

    latest = _find_latest_ready_batch_dir(user=user)
    if not latest:
        raise HTTPException(
            status_code=404,
            detail="Todavia no hay lotes analizados para generar este reporte.",
        )
    return latest


def _safe_str(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


def _extract_report_route_fields_from_pdf(pdf_path: Path) -> dict:
    with pdfplumber.open(pdf_path) as pdf:
        destino = None
        procedencia_mercaderia = None
        puerto = None

        for page in pdf.pages:
            text = page.extract_text() or ""
            if not destino:
                destino = _extract_destino_report(text, page)
            if not procedencia_mercaderia:
                procedencia_mercaderia = _extract_procedencia_mercaderia(text) or _find(
                    [
                        r"Procedencia[^\r\n]*?:\s*([^\r\n]+)",
                        r"Procedencia\s+de\s+la\s+Mercader[ií]a[^\r\n]*\s+Localidad\s*:\s*([^\r\n]+)",
                    ],
                    text,
                    prefer_last=True,
                )
            if not puerto:
                puerto = _extract_puerto(page, text) or _find(
                    [r"Puerto[^\r\n]*?:\s*([^\r\n]+)"],
                    text,
                    prefer_last=True,
                )

        origen = procedencia_mercaderia or puerto
        return {
            "destino": destino.strip() if isinstance(destino, str) else destino,
            "origen": origen.strip() if isinstance(origen, str) else origen,
            "procedencia_mercaderia": procedencia_mercaderia.strip() if isinstance(procedencia_mercaderia, str) else procedencia_mercaderia,
            "puerto": puerto.strip() if isinstance(puerto, str) else puerto,
        }


def _enrich_cache_with_report_fields(batch_dir: Path, pdf_path: Path, cached: dict) -> dict:
    reportes = cached.get("reportes") if isinstance(cached.get("reportes"), dict) else {}
    arca = cached.get("arca") if isinstance(cached.get("arca"), dict) else cached

    origen = reportes.get("origen") or arca.get("origen") or arca.get("procedencia_mercaderia") or arca.get("puerto")
    destino = reportes.get("destino") or arca.get("destino")

    if origen and destino and reportes:
        return cached

    nuevos_reportes = _extract_report_route_fields_from_pdf(pdf_path)

    cached["reportes"] = {
        "destino": nuevos_reportes.get("destino"),
        "origen": nuevos_reportes.get("origen"),
        "procedencia_mercaderia": nuevos_reportes.get("procedencia_mercaderia"),
        "precio_tn": reportes.get("precio_tn"),
        "grano": reportes.get("grano") or arca.get("grano"),
        "flete_tn": reportes.get("flete_tn"),
        "cantidad_kg": reportes.get("cantidad_kg"),
        "precio_kg": reportes.get("precio_kg"),
    }

    cached.update(
        {
            "destino": nuevos_reportes.get("destino"),
            "origen": nuevos_reportes.get("origen"),
            "procedencia_mercaderia": nuevos_reportes.get("procedencia_mercaderia"),
            "grano": reportes.get("grano") or arca.get("grano"),
            "cantidad_kg": reportes.get("cantidad_kg"),
            "precio_kg": reportes.get("precio_kg"),
        }
    )

    return cached


def _build_origen_destino_report(batch_id: str | None = None, user: dict | None = None) -> dict:
    batch_dir = _batch_dir_for_report(batch_id, user=user)
    cache_dir = batch_dir / "ocr_cache"
    pdf_dir = batch_dir / "pdfs"
    if not cache_dir.exists():
        raise HTTPException(404, "El lote seleccionado no tiene cache OCR.")

    rows = []
    errores = []

    for cache_file in sorted(cache_dir.glob("*.json")):
        try:
            cached = json.loads(cache_file.read_text(encoding="utf-8")) or {}
            pdf_name = _safe_str(cached.get("pdf")) or f"{cache_file.stem}.pdf"
            pdf_path = pdf_dir / pdf_name

            reportes = cached.get("reportes") if isinstance(cached.get("reportes"), dict) else {}
            arca = cached.get("arca") if isinstance(cached.get("arca"), dict) else cached

            origen = reportes.get("origen") or arca.get("origen") or arca.get("procedencia_mercaderia") or arca.get("puerto")
            destino = reportes.get("destino") or arca.get("destino")

            if pdf_path.exists() and (not origen or not destino):
                cached = _enrich_cache_with_report_fields(batch_dir, pdf_path, cached)
                try:
                    cache_file.write_text(
                        json.dumps(cached, ensure_ascii=False, indent=2),
                        encoding="utf-8",
                    )
                except Exception:
                    pass
                reportes = cached.get("reportes") if isinstance(cached.get("reportes"), dict) else {}
                arca = cached.get("arca") if isinstance(cached.get("arca"), dict) else cached
                origen = reportes.get("origen") or arca.get("origen") or arca.get("procedencia_mercaderia") or arca.get("puerto")
                destino = reportes.get("destino") or arca.get("destino")

            row = {
                "archivo": pdf_name,
                "fecha_emision": _safe_str(arca.get("fecha_emision")),
                "numero_comprobante": _safe_str(arca.get("numero_comprobante") or arca.get("nro")),
                "cuit_comprador": _safe_str(arca.get("cuit_comprador") or arca.get("cuit")),
                "denominacion_comprador": _safe_str(arca.get("denominacion_comprador") or arca.get("denominacion")),
                "grano": _safe_str(reportes.get("grano") or arca.get("grano")),
                "origen": _safe_str(origen),
                "destino": _safe_str(destino),
                "procedencia_mercaderia": _safe_str(reportes.get("procedencia_mercaderia") or arca.get("procedencia_mercaderia")),
            }
            rows.append(row)
        except Exception as exc:
            errores.append({"archivo": cache_file.name, "error": str(exc)})

    total = len(rows)
    con_origen = sum(1 for row in rows if row["origen"])
    con_destino = sum(1 for row in rows if row["destino"])
    rutas_completas = sum(1 for row in rows if row["origen"] and row["destino"])

    return {
        "batch_id": batch_dir.name.replace("batch_", "", 1),
        "batch_folder": batch_dir.name,
        "totales": {
            "comprobantes": total,
            "con_origen": con_origen,
            "con_destino": con_destino,
            "rutas_completas": rutas_completas,
            "pendientes": max(total - rutas_completas, 0),
        },
        "errores": errores,
        "items": rows,
    }

# convierte "37.939.673,04" -> 37939673.04
def _money(s):
    if s is None:
        return None
    if isinstance(s, (int, float)):
        return float(s)

    import re
    s = str(s).strip()
    s = re.sub(r"[^\d,.\-]", "", s)

    if not s:
        return None

    # Si tiene coma y punto, el decimal es el ÚLTIMO que aparece
    if "," in s and "." in s:
        last_comma = s.rfind(",")
        last_dot = s.rfind(".")
        if last_dot > last_comma:
            # 1,234.56 -> decimal punto
            s = s.replace(",", "")
        else:
            # 1.234,56 -> decimal coma
            s = s.replace(".", "").replace(",", ".")
    else:
        # Solo coma: asumir coma decimal
        if "," in s:
            s = s.replace(".", "")  # por si vino algún punto suelto
            s = s.replace(",", ".")
        # Solo punto: ya está ok

    try:
        return float(s)
    except:
        return None

TIPO_MAP = {
    "consignación de granos": "33",
    "liquidación primaria de granos": "33",
}


def map_tipo_cbte_a_codigo(tipo_comprobante: str | None) -> str | None:
    if not tipo_comprobante:
        return None
    t = tipo_comprobante.lower()
    for clave, codigo in TIPO_MAP.items():
        if clave in t:
            return codigo
    return None



# últimos 8 dígitos (clave de cruce)
def _last8(s: str|None):
    if not s: return None
    digs = re.sub(r"\D", "", str(s))
    return digs[-8:] if len(digs) >= 8 else (digs or None)

def _find(patterns, text, prefer_last=False):
    import re
    hits=[]
    for p in patterns:
        m = re.findall(p, text, flags=re.IGNORECASE | re.DOTALL)
        if m: hits.extend(m if isinstance(m, list) else [m])
    if not hits: return None
    return hits[-1] if prefer_last else hits[0]
def _last_amount_in_line_from(label_regex: str, text: str):
    # normalizo NBSP y tabs
    t = text.replace("\u00a0", " ").replace("\t", " ")
    # busco la línea completa donde aparece la etiqueta
    m = re.search(label_regex + r"[^\r\n]*", t, re.I)
    if not m:
        return None
    line = m.group(0)
    # saco el ÚLTIMO monto de esa línea (por si hay otros antes)
    nums = re.findall(
        r"[$]?\s*[0-9]{1,3}(?:[.,]\d{3})*(?:[.,]\d{2})|[$]?\s*\d+(?:[.,]\d{2})?",
        line
    )
    if not nums:
        return None
    return _money(nums[-1])

def _first_amount_in_line_from(label_regex: str, text: str):
    t = text.replace("\u00a0", " ").replace("\t", " ")
    m = re.search(label_regex + r"[^\r\n]*", t, re.I)
    if not m:
        return None
    line = m.group(0)
    nums = re.findall(
        r"[$]?\s*[0-9]{1,3}(?:[.,]\d{3})*(?:[.,]\d{2})|[$]?\s*\d+(?:[.,]\d{2})?",
        line
    )
    if not nums:
        return None
    return _money(nums[0])

def _first_amount_after_label(label_regex: str, text: str):
    t = text.replace("\u00a0", " ").replace("\t", " ")
    m = re.search(label_regex + r"[^\r\n]*", t, re.I)
    if not m:
        return None
    line = m.group(0)

    nums = re.findall(
        r"\$?\s*(?:\d{1,3}(?:[.,]\d{3})+|\d+)[.,]\d{2}",
        line
    )
    if not nums:
        return None
    return _money(nums[0])


def parse_pdf(path: Path) -> dict:
    # Extrae texto de la primera página (sin Vision) y reusa el parser existente
    with pdfplumber.open(path) as pdf:
        if not pdf.pages:
            raise ValueError("El PDF no tiene páginas.")
        texto = pdf.pages[0].extract_text() or ""

    campos = parse_campos(texto)

    if not campos["clave8"]:
        numero = re.search(
            r"(?:Comprobante|Factura|N[º°]|Nro\.?)\s*[:\-]?\s*([0-9]{3,5}[- ]?[0-9]{4,8})"
            r"|([0-9]{4}-[0-9]{8})"
            r"|\b(\d{8,12})\b",
            texto
        )
        if numero:
            campos["clave8"] = _last8(
                numero.group(1) or numero.group(2) or numero.group(3)
            )

    return {
        "archivo": path.name,
        "clave8": campos["clave8"],
        "neto": campos["neto"],
        "iva": campos["iva"],
        "total": campos["total"]
    }


# ========= ARCA =========


def _normalize_date(raw: str | None) -> Optional[str]:
    if not raw:
        return None
    raw = raw.replace("\\", "/").replace("-", "/")
    m = re.search(r"(\d{1,2})/(\d{1,2})/(\d{2,4})", raw)
    if not m:
        return None
    d, mth, y = m.groups()
    if len(y) == 2:
        y = "20" + y
    return f"{d.zfill(2)}/{mth.zfill(2)}/{y}"

def _norm_ws(s: str | None) -> str:
    """Normaliza whitespace para regex robusto."""
    return re.sub(r"\s+", " ", (s or "").replace("\u00a0", " ")).strip()


def _clean_place_candidate(s: str | None, allow_puerto: bool = False) -> str | None:
    if not s:
        return None
    cand = _norm_ws(s)
    cand = re.sub(r"^[\s:;\-]+|[\s:;\-]+$", "", cand)
    cand = re.sub(r"[^0-9A-ZÁÉÍÓÚÜÑa-záéíóúüñ\-\s]", " ", cand)
    cand = _norm_ws(cand)
    if not cand:
        return None

    up = cand.upper()
    banned = [
        "LIQUIDACION",
        "LIQUIDACIÓN",
        "PRIMARIA",
        "GRANOS",
        "ADMINISTRACION",
        "ADMINISTRACIÓN",
        "FEDERAL",
        "INGRESOS",
        "PUBLICOS",
        "PÚBLICOS",
        "OPERACION",
        "OPERACIÓN",
        "CONDICIONES",
        "MERCADERIA",
        "MERCADERÍA",
        "FECHA",
        "CUIT",
        "COMPRADOR",
        "VENDEDOR",
    ]
    if not allow_puerto:
        banned.append("PUERTO")
    if any(b in up for b in banned):
        return None

    if len(cand) > 40:
        return None

    return cand


def _extract_destino(text: str, page=None) -> str | None:
    """
    'Destino' suele venir arriba a la derecha, al lado de la fecha (ej: '09/01/2026 PEHUAJO'),
    o explícito como 'Destino: PEHUAJO'.
    """
    t = (text or "").replace("\u00a0", " ")

    m = re.search(r"\bDestino\b\s*[:\-]?\s*([^\r\n]+)", t, re.I)
    if m:
        cand = _clean_place_candidate(m.group(1), allow_puerto=True)
        if cand:
            return cand

    # Fecha + localidad (fecha primero)
    tt = _norm_ws(t)
    for mm in re.finditer(r"\b\d{1,2}/\d{1,2}/\d{2,4}\s*[,;:]?\s*([A-ZÁÉÍÓÚÜÑ][A-ZÁÉÍÓÚÜÑ\s\-]{2,})",
    tt):
        cand = _clean_place_candidate(mm.group(1), allow_puerto=True)
        if cand:
            return cand

    # Localidad + fecha (localidad primero)
    for mm in re.finditer(r"\b([A-ZÁÉÍÓÚÜÑ][A-ZÁÉÍÓÚÜÑ\s\-]{2,})\s*[,;:]?\s*\d{1,2}/\d{1,2}/\d{2,4}\b",
    tt):
        cand = _clean_place_candidate(mm.group(1), allow_puerto=True)
        if cand:
            return cand

    return None


def _extract_destino_report(text: str, page=None) -> str | None:
    """
    Variante más tolerante para reportes:
    acepta destinos en la primera línea junto a la fecha y permite valores con PUERTO.
    """
    t = (text or "").replace("\u00a0", " ")
    lines = [line.strip() for line in t.splitlines() if line and line.strip()]

    for line in lines[:4]:
        m = re.match(r"^\d{1,2}/\d{1,2}/\d{2,4}\s*[,;:\-]\s*(.+?)\s*$", line)
        if m:
            cand = _clean_place_candidate(m.group(1), allow_puerto=True)
            if cand:
                return cand

    for line in lines[:12]:
        m = re.search(r"\bDestino\b\s*[:\-]?\s*(.+)$", line, re.I)
        if m:
            cand = _clean_place_candidate(m.group(1), allow_puerto=True)
            if cand:
                return cand

    return _extract_destino(t, page)


def _extract_procedencia_mercaderia(text: str) -> str | None:
    """
    Captura 'Procedencia de la Mercadería' cuando viene como bloque + 'Localidad: XXX'.
    """
    t = (text or "").replace("\u00a0", " ")
    m = re.search(
        r"Procedencia\s+de\s+la\s+Mercader[ií]a.*?(?:Localidad\s*:\s*([^\r\n]+))",
        t,
        re.I | re.S,
    )
    if m:
        return _clean_place_candidate(m.group(1))
    return None


def _extract_table_column_value(page, header_contains: str) -> str | None:
    """
    Busca en tablas una columna cuyo header contenga 'header_contains' (case-insensitive)
    y devuelve el primer valor no vacío debajo de ese header.
    """
    try:
        tables = page.extract_tables() or []
    except Exception:
        return None

    def norm(x: str | None) -> str:
        return re.sub(r"\s+", " ", (x or "")).strip().lower()

    key = header_contains.strip().lower()
    for tbl in tables:
        if not tbl or len(tbl) < 2:
            continue
        headers = [norm(c) for c in (tbl[0] or [])]
        idx = next((i for i, h in enumerate(headers) if key in h), None)
        if idx is None:
            continue
        for row in tbl[1:]:
            if not row or idx >= len(row):
                continue
            v = _norm_ws(row[idx])
            if v:
                return v
    return None


def _extract_puerto(page, text: str) -> str | None:
    """
    'Puerto' suele venir como columna (sin 'Puerto:').
    Primero intenta tables; después coordenadas (header 'Puerto' y valor debajo).
    """
    v = _extract_table_column_value(page, "puerto")
    if v:
        return _clean_place_candidate(v) or v

    # Fallback coordenadas
    try:
        words = page.extract_words() or []
    except Exception:
        words = []

    def is_puerto_header(w) -> bool:
        return (w.get("text") or "").strip().lower() == "puerto"

    headers = [w for w in words if is_puerto_header(w)]
    if not headers:
        # último intento por regex 'Puerto' (sin ':')
        m = re.search(r"\bPuerto\b\s+([^\r\n]+)", text or "", re.I)
        return _clean_place_candidate(m.group(1)) if m else None

    # tomar el header más arriba (menor top)
    h = sorted(headers, key=lambda x: x.get("top", 1e9))[0]
    x0 = float(h.get("x0", 0)) - 5
    x1 = float(h.get("x1", 0)) + 250
    y_min = float(h.get("bottom", h.get("top", 0))) + 1

    below = [
        w for w in words
        if float(w.get("top", 0)) >= y_min
        and float(w.get("x0", 0)) >= x0
        and float(w.get("x1", 0)) <= x1
        and _norm_ws(w.get("text")) != ""
    ]
    if not below:
        return None

    # elegir línea más cercana al header
    best_top = min(float(w.get("top", 0)) for w in below)
    line_words = [w for w in below if abs(float(w.get("top", 0)) - best_top) <= 2.5]
    line_words = sorted(line_words, key=lambda x: float(x.get("x0", 0)))
    val = _norm_ws(" ".join(w.get("text", "") for w in line_words))
    return _clean_place_candidate(val) or val or None

def _extract_grano(page, text: str | None = None) -> str | None:
    """
    Extrae 'Grano' de la tabla de condiciones (ej: '23 - SOJA').
    1) Regex en texto (más simple y suele venir aunque la tabla falle).
    2) Fallback por coordenadas: columna debajo del header 'Grano', cortada por 'Flete'.
    """
    # 1) Regex directo (si extract_text lo trae)
    if text:
        tt = _norm_ws(text)
        m = re.search(
            r"\b\d{1,3}\s*-\s*[A-ZÁÉÍÓÚÜÑ]{3,}(?:\s+[A-ZÁÉÍÓÚÜÑ]{3,})*\b",
            tt,
        )
        if m:
            return m.group(0).strip()

    # 2) Coordenadas
    try:
        words = page.extract_words() or []
    except Exception:
        return None
    if not words:
        return None

    def is_word(w, s: str) -> bool:
        return (w.get("text") or "").strip().lower() == s.lower()

    # header "Grano"
    gr_headers = [w for w in words if is_word(w, "grano")]
    if not gr_headers:
        return None
    h = sorted(gr_headers, key=lambda w: float(w.get("top", 1e9)))[0]

    h_top = float(h.get("top", 0.0))
    h_bottom = float(h.get("bottom", h.get("top", 0.0)))
    col_x0 = float(h.get("x0", 0.0)) - 3

    # cortar columna en el inicio de "Flete" (no en "por")
    header_row = [w for w in words if abs(float(w.get("top", 0.0)) - h_top) <= 3.0]
    flete_words = [w for w in header_row if is_word(w, "flete")]
    if flete_words:
        col_x1 = float(min(flete_words, key=lambda w: float(w.get("x0", 1e9))).get("x0", 0.0)) - 3
    else:
        # fallback si no encuentra "Flete"
        col_x1 = float(h.get("x1", 0.0)) + 220

    y_min = h_bottom + 1

    below = [
        w for w in words
        if float(w.get("top", 0.0)) >= y_min
        and float(w.get("x0", 0.0)) >= col_x0
        and float(w.get("x1", 0.0)) <= col_x1
        and (w.get("text") or "").strip()
    ]
    if not below:
        return None

    best_top = min(float(w.get("top", 0.0)) for w in below)
    line = [w for w in below if abs(float(w.get("top", 0.0)) - best_top) <= 3.0]
    line.sort(key=lambda w: float(w.get("x0", 0.0)))

    tokens = []
    for w in line:
        tx = _norm_ws(w.get("text", ""))
        tx = tx.strip(",;:").strip()
        if not tx:
            continue
        # filtrar basura típica
        if tx in {"$", "AR$"}:
            continue
        tokens.append(tx)

    val = _norm_ws(" ".join(tokens))
    if not val or val == "$":
        return None

    # si por alguna razón quedó mezclado, quedate con patrón "NN - PALABRA"
    m2 = re.search(
        r"\b\d{1,3}\s*-\s*[A-ZÁÉÍÓÚÜÑ]{3,}(?:\s+[A-ZÁÉÍÓÚÜÑ]{3,})*\b",
        val,
    )
    return m2.group(0).strip() if m2 else val
def _extract_cantidad_kg(page, text: str | None = None) -> str | None:
    """
    cantidad_kg:
    1) Preferir tabla 'OPERACIÓN' (headers incluyen Cantidad + Precio/Kg).
    2) Fallback coordenadas: columna bajo 'Cantidad' cortada por 'Precio/Kg' (misma fila de headers).
    """
    def norm(s: str | None) -> str:
        return re.sub(r"\s+", " ", (s or "").replace("\u00a0", " ")).strip().lower()

    def extract_digits(val: str) -> str | None:
        m = re.search(r"(\d[\d\.\,]*)", val)
        return m.group(1) if m else None

    # 1) TABLAS (si existe)
    try:
        tables = page.extract_tables() or []
    except Exception:
        tables = []

    for tbl in tables:
        if not tbl or len(tbl) < 2:
            continue
        headers = [norm(c) for c in (tbl[0] or [])]
        has_cantidad = any("cantidad" in h for h in headers)
        has_precio_kg = any(("precio" in h and "kg" in h) or "precio/kg" in h.replace(" ", "") for h in headers)
        if not (has_cantidad and has_precio_kg):
            continue

        idx = next((i for i, h in enumerate(headers) if "cantidad" in h), None)
        if idx is None:
            continue

        for row in tbl[1:]:
            if not row or idx >= len(row):
                continue
            v = _norm_ws(row[idx])
            if v:
                return extract_digits(v) or v

    # 2) COORDENADAS (OPERACIÓN)
    try:
        words = page.extract_words() or []
    except Exception:
        return None
    if not words:
        return None

    def wtxt(w) -> str:
        return (w.get("text") or "").strip()

    def is_precio_kg_word(w) -> bool:
        tx = wtxt(w).lower().replace(" ", "")
        return tx in {"precio/kg", "precio\\kg"} or tx.startswith("precio/kg")

    # Buscar un header "Cantidad" cuya fila también tenga "Precio/Kg"
    cantidad_headers = [w for w in words if wtxt(w).lower() == "cantidad"]
    precio_headers = [w for w in words if is_precio_kg_word(w)]

    if not cantidad_headers or not precio_headers:
        return None

    chosen_cant = None
    chosen_precio = None

    for ch in sorted(cantidad_headers, key=lambda w: float(w.get("top", 1e9))):
        ch_top = float(ch.get("top", 0.0))
        row = [w for w in words if abs(float(w.get("top", 0.0)) - ch_top) <= 3.0]
        ph = [w for w in row if is_precio_kg_word(w)]
        if ph:
            chosen_cant = ch
            chosen_precio = min(ph, key=lambda w: float(w.get("x0", 1e9)))
            break

    if chosen_cant is None or chosen_precio is None:
        return None

    col_x0 = float(chosen_cant.get("x0", 0.0)) - 3
    col_x1 = float(chosen_precio.get("x0", 0.0)) - 3
    y_min = float(chosen_cant.get("bottom", chosen_cant.get("top", 0.0))) + 1

    below = [
        w for w in words
        if float(w.get("top", 0.0)) >= y_min
        and float(w.get("x0", 0.0)) >= col_x0
        and float(w.get("x1", 0.0)) <= col_x1
        and wtxt(w)
    ]
    if not below:
        return None

    best_top = min(float(w.get("top", 0.0)) for w in below)
    line = [w for w in below if abs(float(w.get("top", 0.0)) - best_top) <= 3.0]
    line.sort(key=lambda w: float(w.get("x0", 0.0)))

    raw = _norm_ws(" ".join(wtxt(w) for w in line))
    return extract_digits(raw) or raw or None

def _extract_precio_kg(page, text: str | None = None) -> str | None:
    """
    Lee 'Precio/Kg' desde la tabla OPERATION (columna Precio/Kg -> valor de la primera fila).
    Evita tomar Subtotal/IVA/Operación c/IVA.
    """
    # 1) Tablas (lo más confiable si sale bien)
    try:
        tables = page.extract_tables() or []
    except Exception:
        tables = []

    def norm(s: str | None) -> str:
        return re.sub(r"\s+", " ", (s or "").replace("\u00a0", " ")).strip().lower()

    for tbl in tables:
        if not tbl or len(tbl) < 2:
            continue
        headers = [norm(c) for c in (tbl[0] or [])]
        idx = None
        for i, h in enumerate(headers):
            if ("precio" in h) and ("kg" in h):
                idx = i
                break
        if idx is None:
            continue
        for row in tbl[1:]:
            if not row or idx >= len(row):
                continue
            v = _norm_ws(row[idx])
            if v:
                return v

    # 2) Fallback coordenadas: header "Precio/Kg" y corte en "Subtotal"
    try:
        words = page.extract_words() or []
    except Exception:
        return None
    if not words:
        return None

    def wtxt(w) -> str:
        return (w.get("text") or "").strip()

    def is_header_precio_kg(w) -> bool:
        tx = wtxt(w).lower().replace(" ", "")
        return tx in {"precio/kg", "precio\\kg"} or tx.startswith("precio/kg")

    headers = [w for w in words if is_header_precio_kg(w)]
    if not headers:
        # a veces viene separado como "Precio/Kg" literal en un solo token, o como "Precio/Kg"
        headers = [w for w in words if wtxt(w).lower() == "precio/kg"]
    if not headers:
        return None

    h = sorted(headers, key=lambda w: float(w.get("top", 1e9)))[0]
    h_top = float(h.get("top", 0.0))
    h_bottom = float(h.get("bottom", h.get("top", 0.0)))
    col_x0 = float(h.get("x0", 0.0)) - 3

    header_row = [w for w in words if abs(float(w.get("top", 0.0)) - h_top) <= 3.0]
    subtotal_headers = [w for w in header_row if wtxt(w).strip().lower() == "subtotal"]
    if subtotal_headers:
        col_x1 = float(min(subtotal_headers, key=lambda w: float(w.get("x0", 1e9))).get("x0", 0.0)) - 3
    else:
        col_x1 = float(h.get("x1", 0.0)) + 200

    y_min = h_bottom + 1

    below = [
    w for w in words
    if float(w.get("top", 0.0)) >= y_min
    and float(w.get("x0", 0.0)) >= col_x0
    and float(w.get("x1", 0.0)) <= col_x1
    and wtxt(w)
]
    if not below:
        return None

    best_top = min(float(w.get("top", 0.0)) for w in below)
    line = [w for w in below if abs(float(w.get("top", 0.0)) - best_top) <= 3.0]
    line.sort(key=lambda w: float(w.get("x0", 0.0)))

    # Puede venir como "$" "428.61" separado
    raw = _norm_ws(" ".join(wtxt(w) for w in line))
    m = re.search(r"(\d[\d\.,]*\d)", raw)
    if m:
        return m.group(1)
    return raw or None


def _extract_neto_iva_105_from_operacion_table(page) -> tuple[Optional[str], Optional[str]]:
    """
    Prioriza la fila de OPERACION para tomar:
    - Subtotal -> neto_105
    - Importe IVA -> iva_105
    Filtra preferentemente alicuota 10,5.
    """
    try:
        tables = page.extract_tables() or []
    except Exception:
        tables = []

    def norm(s: str | None) -> str:
        return re.sub(r"\s+", " ", (s or "").replace("\u00a0", " ")).strip().lower()

    def money_token(v: str | None) -> str | None:
        if v is None:
            return None
        txt = str(v).replace("\u00a0", " ")
        toks = re.findall(r"(?:\d{1,3}(?:[.,]\d{3})+|\d+)[.,]\d{2}", txt)
        return toks[-1] if toks else None

    for tbl in tables:
        if not tbl or len(tbl) < 2:
            continue

        headers = [norm(c) for c in (tbl[0] or [])]
        idx_subtotal = next((i for i, h in enumerate(headers) if "subtotal" in h), None)
        idx_iva = next((i for i, h in enumerate(headers) if ("importe" in h and "iva" in h)), None)
        idx_alic = next((i for i, h in enumerate(headers) if ("alicuota" in h and "iva" in h)), None)
        has_operacion_shape = any("cantidad" in h for h in headers) and any("precio" in h and "kg" in h for h in headers)

        if idx_subtotal is None or idx_iva is None or not has_operacion_shape:
            continue

        for row in tbl[1:]:
            if not row:
                continue

            sub_raw = row[idx_subtotal] if idx_subtotal < len(row) else None
            iva_raw = row[idx_iva] if idx_iva < len(row) else None
            neto_txt = money_token(sub_raw)
            iva_txt = money_token(iva_raw)
            neto = _money(neto_txt)
            iva = _money(iva_txt)
            if neto is None or iva is None:
                continue

            row_text = " ".join((c or "") for c in row)
            is_105 = False
            if idx_alic is not None and idx_alic < len(row):
                al_raw = row[idx_alic]
                al_val = _money(al_raw)
                if al_val is not None:
                    is_105 = abs(al_val - 10.5) < 0.25
                else:
                    is_105 = bool(re.search(r"10[.,]5", str(al_raw or ""), re.I))
            else:
                is_105 = bool(re.search(r"10[.,]5", row_text, re.I))

            if is_105:
                return neto_txt, iva_txt

        # Si no encontro explicitamente 10,5, usa la primera fila valida de esa tabla.
        for row in tbl[1:]:
            if not row:
                continue
            sub_raw = row[idx_subtotal] if idx_subtotal < len(row) else None
            iva_raw = row[idx_iva] if idx_iva < len(row) else None
            neto_txt = money_token(sub_raw)
            iva_txt = money_token(iva_raw)
            if _money(neto_txt) is not None and _money(iva_txt) is not None:
                return neto_txt, iva_txt

    return None, None


def _extract_neto_iva_105_from_operacion_block(text: str) -> tuple[Optional[str], Optional[str]]:
    """
    Toma neto/iva SOLO del bloque OPERACION, cortando antes de DEDUCCIONES.
    Devuelve montos como texto crudo (sin perder digitos).
    """
    if not text:
        return None, None

    t = str(text).replace("\u00a0", " ")
    m = re.search(
        r"OPERACI[ÓO]N(.*?)(?:DEDUCCIONES|RETENCIONES|IMPORTES\s+TOTALES\s+DE\s+LA\s+LIQUIDACI[ÓO]N|$)",
        t,
        re.I | re.S,
    )
    if not m:
        return None, None
    block = m.group(1)

    # Busca header de Subtotal/Importe IVA y toma la primera linea de datos debajo.
    mline = re.search(
        r"Subtotal[^\r\n]*Importe\s+IVA[^\r\n]*[\r\n]+([^\r\n]+)",
        block,
        re.I,
    )
    if not mline:
        return None, None

    row = mline.group(1)
    nums = re.findall(r"(?:\d{1,3}(?:[.,]\d{3})+|\d+)[.,]\d{2}", row)
    if len(nums) < 3:
        return None, None

    # Ej fila: PrecioKg, Subtotal, Importe IVA, Operacion c/IVA -> tomamos -3 y -2
    neto_txt = nums[-3]
    iva_txt = nums[-2]
    return neto_txt, iva_txt

def _extract_comprador_from_layout(page) -> dict:
    """
    Cuando el PDF trae COMPRADOR y VENDEDOR en columnas, extrae el COMPRADOR por coordenadas (x0).
    Devuelve: {"cuit_comprador": str|None, "denominacion_comprador": str|None}
    """
    try:
        words = page.extract_words()
    except Exception:
        return {"cuit_comprador": None, "denominacion_comprador": None}

    # Buscar posiciones de "COMPRADOR" y "VENDEDOR"
    x_comp = None
    x_vend = None
    y_comp = None
    y_vend = None
    for w in words:
        t = (w.get("text") or "").strip().upper()
        if t == "COMPRADOR" and x_comp is None:
            x_comp = w.get("x0")
            y_comp = w.get("top")
        if t == "VENDEDOR" and x_vend is None:
            x_vend = w.get("x0")
            y_vend = w.get("top")

    if x_comp is None or x_vend is None:
        return {"cuit_comprador": None, "denominacion_comprador": None}

    # Umbral para separar columnas
    mid = (x_comp + x_vend) / 2.0
    comprador_es_izq = x_comp < x_vend

    def side_of(x0: float) -> str:
        # devuelve "comp" o "vend" según la columna
        is_left = x0 < mid
        if comprador_es_izq:
            return "comp" if is_left else "vend"
        else:
            return "comp" if not is_left else "vend"

    # Agrupar por línea (aprox por 'top')
    y_header = min(float(y_comp or 0.0), float(y_vend or 0.0))
    y_cut = None
    for w in words:
        top = float(w.get("top", 0.0))
        if top <= y_header + 5:
            continue
        t = (w.get("text") or "").strip().upper()
        if "EMITI" in t and "CORREDOR" in t:
            y_cut = top
            break

    import collections
    lines = collections.defaultdict(list)
    for w in words:
        top = w.get("top")
        if top is None:
            continue
        ftop = float(top)
        if ftop < y_header - 2:
            continue
        if y_cut is not None and ftop >= y_cut:
            continue
        key = round(ftop / 2) * 2  # agrupa líneas
        lines[key].append(w)

    cuit_comp = None
    razon_comp = None

    for key in sorted(lines):
        ws = sorted(lines[key], key=lambda x: x.get("x0", 0))
        line_text = " ".join(w.get("text", "") for w in ws).upper()

        # ---- CUIT comprador ----
        if ("C.U.I.T" in line_text or "CUIT" in line_text) and cuit_comp is None:
            comp_ws = [w for w in ws if side_of(w.get("x0", 0)) == "comp"]
            # típico: ["C.U.I.T.:", "3060..."]
            for w in comp_ws:
                digits = re.sub(r"\D", "", w.get("text", ""))
                if len(digits) == 11:
                    cuit_comp = digits
                    break

        # ---- Razón Social comprador ----
        if ("RAZÓN" in line_text or "RAZON" in line_text) and razon_comp is None:
            comp_ws = [w for w in ws if side_of(w.get("x0", 0)) == "comp"]
            # eliminar etiquetas
            filtered = []
            for w in comp_ws:
                t = (w.get("text") or "").strip()
                up = t.upper().replace("Ó", "O")
                if up in ("RAZON", "RAZÓN", "SOCIAL", "SOCIAL:", "RAZON", "RAZÓN", "RAZON", "RAZÓN", "RAZÓN", "RAZON") or up.endswith("SOCIAL:") or up.endswith("RAZÓN") or up.endswith("RAZON"):
                    continue
                if up in ("RAZÓN", "RAZON", "SOCIAL:"):
                    continue
                if up == "RAZÓN" or up == "RAZON" or up == "SOCIAL:":
                    continue
                if up.startswith("RAZ") or up.startswith("SOC"):
                    # cubre "Razón" "Social:" en tokens raros
                    continue
                filtered.append(t)

            # si quedó algo razonable, lo tomo
            candidate = " ".join(filtered).strip(" :")
            if candidate and len(candidate) >= 3:
                razon_comp = candidate

    return {"cuit_comprador": cuit_comp, "denominacion_comprador": razon_comp}



def _extract_arca_text_fields(page) -> dict:
    text = page.extract_text() or ""

    def summary_amount(label_regex: str):
        return _last_amount_in_line_from(label_regex, text)

    # ================= FECHA =================
    fecha = None
    m = re.search(
        r"Fecha\s+de\s+Emisi[oó]n[^\r\n]*?(\d{1,2}[/-]\d{1,2}[/-]\d{2,4})",
        text,
        re.I
    )
    if m:
        fecha = _normalize_date(m.group(1))
    else:
        fecha = _normalize_date(_find([r"\b\d{1,2}/\d{1,2}/\d{2,4}\b"], text))

    # ================= TIPO COMPROBANTE =================
    tipo_cbte = None
    m = re.search(
        r"Tipo\s+de\s+Comprobante\s*[:\-]?\s*([^\r\n]+)",
        text,
        re.I
    )
    if m:
        tipo_cbte = m.group(1).strip()

    # ================= PUNTO DE VENTA =================
    punto_venta = _find(
        [r"Punto\s*de\s*Venta\s*[:\-]?\s*(\d{3,5})"],
        text
    )

    # ================= COE / NÚMERO =================
    coe = _find(
        [
            r"C\.O\.E\.\s*[:\-]?\s*([\d\.]+)",
            r"Codigo\s+de\s+Operacion\s+Electronica\s*[:\-]?\s*([\d\.]+)",
        ],
        text,
        prefer_last=True
    )
    coe_digits = re.sub(r"\D", "", coe) if coe else None
    numero_cbte = coe_digits

    if not numero_cbte:
        numero_cbte = _find(
            [
                r"N[uú]mero\s+de\s+Comprobante[^\r\n]*?(\d{4}-\d{8})",
                r"Comprobante\s*[:\-]?\s*(\d{4}-\d{8})",
                r"(?:Factura|Comprobante|N[º°]|Nro\.?)[^\r\n]*?(\d{4}[- ]?\d{6,8})",
            ],
            text,
            prefer_last=True
        )

        if numero_cbte:
            ig = re.search(r"Ingresos\s+Brutos[^\r\n]*?(\d+)", text, re.I)
            if ig and re.sub(r"\D", "", ig.group(1)) == re.sub(r"\D", "", numero_cbte):
                numero_cbte = None

    # ================= IMPORTES =================
    neto_105_bloque, iva_105_bloque = _extract_neto_iva_105_from_operacion_block(text)
    neto_105_tabla, iva_105_tabla = _extract_neto_iva_105_from_operacion_table(page)

    neto_105 = (
        neto_105_bloque
        if neto_105_bloque is not None
        else (neto_105_tabla if neto_105_tabla is not None else _last_amount_in_line_from(
        r"Neto\s+Gravado[^\r\n]*10[.,]5",
        text
    ))
    )
    iva_105 = (
        iva_105_bloque
        if iva_105_bloque is not None
        else (iva_105_tabla if iva_105_tabla is not None else _last_amount_in_line_from(
        r"IVA[^\r\n]*10[.,]5",
        text
    ))
    )

    deducciones = summary_amount(r"Total\s+Deducciones\s*[:\-]?\s*")
    if deducciones is None:
        deducciones = _sum_deducciones(page, text)
    deducciones_items = _extract_deducciones_items(page, text)

    retencion_iva = _retencion_iva_strict(page, text)
    if retencion_iva is None:
        retencion_iva = _retencion_iva_from_tables(page)


    importe_neto_a_pagar = _first_amount_after_label(
        r"Importe\s+Neto\s+a\s+Pagar\s*[:\-]?\s*",
        text
    )

        # ================= CUIT + RAZÓN SOCIAL (prioridad por layout si hay 2 columnas) =================
    layout_comp = _extract_comprador_from_layout(page)

    cuit_comprador = layout_comp.get("cuit_comprador")
    if not cuit_comprador:
        cuit_comprador = _find(
            [
                r"C\.\s*U\.\s*I\.\s*T\.\s*[:\-]?\s*([\d\-\.]+)",
                r"CUIT\s*[:\-]?\s*([\d\-\.]+)",
            ],
            text,
            prefer_last=False
        )
        if cuit_comprador:
            cuit_comprador = re.sub(r"\D", "", cuit_comprador)

    denom_comprador = layout_comp.get("denominacion_comprador")
    if not denom_comprador:
        denom_comprador = _find(
            [
                r"Raz[oó]n\s+Social[^\r\n]*?:\s*([^\r\n]+)",
                r"Raz[oó]n\s+Social\s*\n\s*([^\r\n]+)",
            ],
            text,
            prefer_last=False
        )
        if isinstance(denom_comprador, str):
            denom_comprador = denom_comprador.strip()
            if re.search(r"emiti[oó]\s+corredor|corredor", denom_comprador, re.I):
                denom_comprador = None



    # ================= DATOS EXTRA =================
    destino = _extract_destino_report(text, page)

    procedencia_mercaderia = _extract_procedencia_mercaderia(text)
    if not procedencia_mercaderia:
        procedencia_mercaderia = _find(
            [
                r"Procedencia[^\r\n]*?:\s*([^\r\n]+)",
                r"Procedencia\s+de\s+la\s+Mercader[ií]a[^\r\n]*\s+Localidad\s*:\s*([^\r\n]+)",
            ],
            text,
            prefer_last=True
        )

    puerto = _extract_puerto(page, text)
    if not puerto:
        puerto = _find([r"Puerto[^\r\n]*?:\s*([^\r\n]+)"], text, prefer_last=True)

    # 'origen' en estos comprobantes suele equivaler a la procedencia (y si no, al puerto)
    origen = procedencia_mercaderia or puerto

    # fallback legacy (algunos PDFs muestran localidad pegada a una fecha)
    if not origen:
        m_origen = re.search(
            r"([A-ZÁÉÍÓÚÜÑ\s]{3,})[,\s]+\d{1,2}[/-]\d{1,2}[/-]\d{2,4}",
            text
        )
        if m_origen:
            origen = _clean_place_candidate(m_origen.group(1).strip()) or m_origen.group(1).strip()

    precio_tn = _first_amount_in_line_from(
    r"Precio[^\r\n]*\bT\s*\.??\s*N\b[^\r\n]*[:\-]?\s*",
    text
)
    toneladas = _find(
        [
            r"Toneladas[^\r\n]*?:\s*([\d.,]+)",
            r"Tn[^\r\n]*?:\s*([\d.,]+)",
        ],
        text,
        prefer_last=True
    )
    grado = _find([r"Grado[^\r\n]*?:\s*([^\r\n]+)"], text, prefer_last=True)
    grano = _extract_grano(page, text) or _find([r"Grano[^\r\n]*?:\s*([^\r\n]+)"], text, prefer_last=True)
    flete_tn = summary_amount(
        r"Flete[^\r\n]*T\s*\.?\s*N[^\r\n]*[:\-]?\s*"
    )
    puerto = _find([r"Puerto[^\r\n]*?:\s*([^\r\n]+)"], text, prefer_last=True)
    cantidad_kg = _extract_cantidad_kg(page, text) or _find(
    [
        r"Cantidad\s*Kg[^\r\n]*?:\s*([\d.,]+)",
        r"Peso\s*Kg[^\r\n]*?:\s*([\d.,]+)",  # ✅ suma este patrón
        r"Kg\s*[^\r\n]*?:\s*([\d.,]+)",
    ],
    text,
    prefer_last=True
)
    precio_kg = _extract_precio_kg(page, text) or summary_amount(r"Precio[^\r\n]*Kg[^\r\n]*[:\-]?\s*")

    return {
        "fecha_emision": fecha,
        "tipo_comprobante": tipo_cbte,
        "punto_venta": punto_venta,
        "numero_comprobante": numero_cbte,
        "neto_105": neto_105,
        "iva_105": iva_105,
        "deducciones_total": deducciones,
        "deducciones_items": deducciones_items,
        "retencion_iva": retencion_iva,
        "importe_neto_a_pagar": importe_neto_a_pagar,
        "coe_last8": _last8(coe_digits) if coe_digits else _last8(numero_cbte),
        "cuit_comprador": cuit_comprador,
        "denominacion_comprador": denom_comprador,
        "destino": destino.strip() if isinstance(destino, str) else destino,
        "origen": origen,
        "procedencia_mercaderia": procedencia_mercaderia,
        "precio_tn": _money(precio_tn),
        "toneladas": _money(toneladas),
        "grado": grado.strip() if isinstance(grado, str) else grado,
        "grano": grano.strip() if isinstance(grano, str) else grano,
        "flete_tn": _money(flete_tn),
        "puerto": puerto.strip() if isinstance(puerto, str) else puerto,
        "cantidad_kg": _money(cantidad_kg),
        "precio_kg": _money(precio_kg),
    }



def _sum_deducciones(page, text: str) -> Optional[float]:
    table_total = _deducciones_from_tables(page)
    if table_total is not None:
        return table_total
    if "DEDUCCIONES" in text.upper():
        section = text.upper().split("DEDUCCIONES", 1)[-1]
        nums = re.findall(r"[$]?\s*[0-9]{1,3}(?:[.,]\d{3})*(?:[.,]\d{2})", section)
        vals = [_money(n) for n in nums]
        vals = [v for v in vals if v is not None]
        if vals:
            return sum(vals)
    return None


def _deducciones_from_tables(page) -> Optional[float]:
    try:
        tables = page.extract_tables()
    except Exception:
        return None
    for tbl in tables or []:
        if not tbl:
            continue
        headers = [(c or "").strip().lower() for c in tbl[0]]
        if any("deducciones" in h for h in headers):
            idx = None
            for i, h in enumerate(headers):
                if "deducciones" in h:
                    idx = i
                    break
            if idx is None:
                idx = len(headers) - 1
            valores = []
            for row in tbl[1:]:
                if idx < len(row):
                    valores.append(_money(row[idx]))
            vals = [v for v in valores if v is not None]
            if vals:
                return sum(vals)
    return None


def _extract_deducciones_items(page, text: str) -> list[dict]:
    items = _extract_deducciones_items_from_tables(page)
    if items:
        return items
    return _extract_deducciones_items_from_text(text)


def _extract_deducciones_items_from_tables(page) -> list[dict]:
    try:
        tables = page.extract_tables() or []
    except Exception:
        return []

    def norm(value: str | None) -> str:
        return re.sub(r"\s+", " ", (value or "").replace("\u00a0", " ")).strip().lower()

    out: list[dict] = []
    for tbl in tables:
        if not tbl or len(tbl) < 2:
            continue
        headers = [norm(c) for c in (tbl[0] or [])]
        if not headers:
            continue
        if not any("base" in h and "calculo" in h for h in headers):
            continue
        if not any("alicuota" in h for h in headers):
            continue
        if not any("deducciones" in h for h in headers):
            continue

        idx_concepto = next((i for i, h in enumerate(headers) if "concepto" in h), None)
        idx_detalle = next((i for i, h in enumerate(headers) if "detalle" in h), None)
        idx_base = next((i for i, h in enumerate(headers) if "base" in h and "calculo" in h), None)
        idx_alic = next((i for i, h in enumerate(headers) if "alicuota" in h), None)
        idx_iva = next((i for i, h in enumerate(headers) if "importe" in h and "iva" in h), None)
        idx_ded = next((i for i, h in enumerate(headers) if "deducciones" in h), None)
        if idx_base is None or idx_alic is None or idx_ded is None:
            continue

        for row in tbl[1:]:
            if not row:
                continue
            base = _money(row[idx_base] if idx_base < len(row) else None)
            alic = _money(row[idx_alic] if idx_alic < len(row) else None)
            iva = _money(row[idx_iva] if idx_iva is not None and idx_iva < len(row) else None)
            ded = _money(row[idx_ded] if idx_ded < len(row) else None)
            if base is None and iva is None and ded is None:
                continue
            out.append(
                {
                    "concepto": (row[idx_concepto] if idx_concepto is not None and idx_concepto < len(row) else None),
                    "detalle": (row[idx_detalle] if idx_detalle is not None and idx_detalle < len(row) else None),
                    "base_calculo": base,
                    "alicuota": alic,
                    "importe_iva": iva,
                    "deducciones": ded,
                }
            )
    return out


def _extract_deducciones_items_from_text(text: str) -> list[dict]:
    if not text:
        return []

    match = re.search(
        r"DEDUCCIONES(.*?)(?:RETENCIONES|IMPORTES\s+TOTALES\s+DE\s+LA\s+LIQUIDACI[ÓO]N|FIRMA\s+COMPRADOR|$)",
        str(text).replace("\u00a0", " "),
        re.I | re.S,
    )
    if not match:
        return []

    block = match.group(1)
    lines = [re.sub(r"\s+", " ", line).strip() for line in block.splitlines()]
    amount_pattern = r"(?:\d{1,3}(?:[.,]\d{3})+|\d+)[.,]\d{2}"
    out: list[dict] = []

    for line in lines:
        if not line or "concepto" in line.lower() or "base cálculo" in line.lower() or "base calculo" in line.lower():
            continue
        amounts = re.findall(amount_pattern, line)
        if len(amounts) < 3:
            continue
        alic_match = re.search(r"(\d{1,2}(?:[.,]\d+)?)\s*%", line)
        if not alic_match:
            continue
        base_txt, iva_txt, ded_txt = amounts[-3], amounts[-2], amounts[-1]
        detail_raw = line[: line.find(base_txt)].strip(" -$")
        detail_raw = re.sub(r"^Otras Deducciones\s*", "", detail_raw, flags=re.I).strip()
        out.append(
            {
                "concepto": "Otras Deducciones",
                "detalle": detail_raw or None,
                "base_calculo": _money(base_txt),
                "alicuota": _money(alic_match.group(1)),
                "importe_iva": _money(iva_txt),
                "deducciones": _money(ded_txt),
            }
        )

    return out
def _extract_decimal_amounts(text: str) -> list[float]:
    """
    Extrae importes con 2 decimales (no alícuotas tipo 5% o 10.5%).
    Acepta: 2,887,730.33 / 2.887.730,33 / 0.00
    """
    if not text:
        return []

    t = str(text).replace("\u00a0", " ").replace("\n", " ").replace("\t", " ")
    # elimina porcentajes explícitos (5%, 10.5%, etc.)
    t = re.sub(r"\b\d+(?:[.,]\d+)?\s*%", " ", t)

    # solo números con 2 decimales
    tokens = re.findall(r"(?:\d{1,3}(?:[.,]\d{3})+|\d+)[.,]\d{2}", t)

    vals = []
    for tok in tokens:
        v = _money(tok)
        if v is not None:
            vals.append(v)
    return vals


def _retencion_iva_strict(page, text: str) -> Optional[float]:
    """
    Retención IVA robusta:
    1) tabla RETENCIONES, columna 'Retenciones' (con lookahead por celdas partidas)
    2) fallback por bloque de texto RETENCIONES
    """
    # ---------- 1) Tablas ----------
    try:
        tables = page.extract_tables() or []
    except Exception:
        tables = []

    def norm(s):
        return re.sub(r"\s+", " ", (s or "")).strip().lower()

    for tbl in tables:
        if not tbl or not tbl[0]:
            continue

        headers = [norm(c) for c in tbl[0]]
        if not any("retenc" in h for h in headers):
            continue

        idx_ret = next((i for i, h in enumerate(headers) if "retenciones" in h), None)
        if idx_ret is None:
            idx_ret = len(headers) - 1

        for r in range(1, len(tbl)):
            row = tbl[r] or []
            row_text = norm(" ".join((c or "") for c in row))

            # fila objetivo: I.V.A + retención
            if (("i.v.a" in row_text) or (" iva " in f" {row_text} ")) and ("retenc" in row_text):
                # tomar celda de "Retenciones"
                cell = row[idx_ret] if idx_ret < len(row) else ""
                vals = _extract_decimal_amounts(cell)

                # si en esa celda no vino el número (celda partida), mirar próximas 2 filas misma columna
                if not vals:
                    for rr in (r + 1, r + 2):
                        if rr < len(tbl):
                            nxt = tbl[rr] or []
                            nxt_cell = nxt[idx_ret] if idx_ret < len(nxt) else ""
                            vals.extend(_extract_decimal_amounts(nxt_cell))

                # fallback: toda la fila
                if not vals:
                    vals = _extract_decimal_amounts(" ".join((c or "") for c in row))

                # elegir último no-cero
                non_zero = [v for v in vals if abs(v) > 1e-9]
                if non_zero:
                    return non_zero[-1]
                if vals:
                    return vals[-1]

    # ---------- 2) Fallback texto ----------
    t = (text or "").replace("\u00a0", " ")
    msec = re.search(
        r"RETENCIONES(.*?)(?:IMPORTES\s+TOTALES\s+DE\s+LA\s+LIQUIDACI[ÓO]N|$)",
        t,
        re.I | re.S
    )
    if not msec:
        return None

    sec = msec.group(1)
    mrow = re.search(r"(?:I\.?\s*V\.?\s*A\.?.{0,120})?Retenci[oó]n\s+IVA.{0,300}", sec, re.I | re.S)
    if not mrow:
        return None

    vals = _extract_decimal_amounts(mrow.group(0))
    non_zero = [v for v in vals if abs(v) > 1e-9]
    if non_zero:
        return non_zero[-1]
    if vals:
        return vals[-1]

    return None

def _cell_only_currency(s: str) -> bool:
    if s is None:
        return False
    x = re.sub(r"\s+", "", str(s)).upper()
    return x in {"$", "ARS$", "AR$", "USD$", "US$"}


def _extract_money_values(text: str) -> list[float]:
    """
    Extrae montos monetarios y evita porcentajes (ej: 5%).
    """
    if not text:
        return []

    t = str(text).replace("\u00a0", " ").replace("\n", " ").replace("\t", " ")
    vals = []

    # Solo montos con decimal o miles (evita enteros sueltos como '5')
    pattern = r"\$?\s*(?:\d{1,3}(?:[.,]\d{3})+|\d+[.,]\d{2})"

    for m in re.finditer(pattern, t):
        raw = m.group(0).strip()

        # Si está seguido por %, es alícuota, no importe
        after = t[m.end(): m.end() + 2]
        if "%" in after:
            continue

        v = _money(raw)
        if v is not None:
            vals.append(v)

    return vals


def _retencion_iva_from_tables(page) -> Optional[float]:
    """
    Busca la fila I.V.A./Retención IVA en tabla RETENCIONES.
    Soporta celdas partidas: '$' en una celda/línea y monto en otra.
    """
    try:
        tables = page.extract_tables()
    except Exception:
        return None

    def norm(s):
        return re.sub(r"\s+", " ", (s or "")).strip().lower()

    for tbl in tables or []:
        if not tbl or not tbl[0]:
            continue

        headers = [norm(c) for c in tbl[0]]
        if not any("retenc" in h for h in headers):
            continue

        for row in tbl[1:]:
            if not row:
                continue

            row_text = " ".join((c or "") for c in row)
            row_text_norm = norm(row_text)

            is_iva_row = (
                ("i.v.a" in row_text_norm or " iva " in f" {row_text_norm} ")
                and "retenc" in row_text_norm
            )
            if not is_iva_row:
                continue

            vals = []
            for i, cell in enumerate(row):
                c = (cell or "").replace("\u00a0", " ").strip()

                # Caso: "$" separado del número
                if _cell_only_currency(c) and i + 1 < len(row):
                    c = f"{c} {(row[i+1] or '').strip()}"

                vals.extend(_extract_money_values(c))

            # Último no-cero = normalmente columna "Retenciones"
            non_zero = [v for v in vals if abs(v) > 1e-9]
            if non_zero:
                return non_zero[-1]
            if vals:
                return vals[-1]

    return None


def openai_extract_arca_fields(image_path: Path) -> dict:
    with image_path.open("rb") as f:
        b64_image = base64.b64encode(f.read()).decode("utf-8")

    client = _openai_client()
    prompt = (
        "Vas a leer UNA liquidación ARCA (imagen de la primera página). "
        "Respondé SOLO con JSON válido (sin texto extra).\n\n"

        "OBJETIVO: extraer campos para CSV ARCA y controles.\n\n"

        "REGLAS CLAVE (no fallar):\n"
        "1) 'Razón Social_comprador' = tomarla EXCLUSIVAMENTE del bloque 'COMPRADOR' -> 'Razón Social'. "
        "   NO usar nombres del VENDEDOR.\n"
        "2) 'cuit_comprador' = EXCLUSIVAMENTE del bloque 'COMPRADOR' -> 'C.U.I.T.' (11 dígitos).\n"
        "3) 'importe_neto_a_pagar' = tomar EXCLUSIVAMENTE de la tabla 'IMPORTES TOTALES DE LA LIQUIDACIÓN' "
        "   en la fila 'Importe Neto a Pagar'. NO usar 'Pago según condiciones'.\n"
        "4) Deducciones: en la tabla 'IMPORTES TOTALES DE LA LIQUIDACIÓN' existe 'Total Deducciones'. "
        "   Devolver ese importe exacto en 'deducciones_total'.\n"
        "5) Retenciones: NO uses 'Total Retenciones Afip' como retención de IVA. "
        "   En vez de eso, devolvé el detalle en 'retenciones_items' (lista).\n\n"
        "6) neto_105: el valor de \"Neto Gravado IVA 10,5%\".\n"
        "7) iva_105: el valor de \"IVA 10,5%\" (importe, no la alicuota).\n\n"
        "8) destino: la localidad que aparece arriba a la derecha junto a la fecha (ej: '09/01/2026, PEHUAJO').\n\n"

        "DEVOLVER ESTE JSON EXACTO (mismas claves):\n"
        "{\n"
        '  "fecha_emision": string|null,\n'
        '  "destino": string|null,\n'
        '  "tipo_comprobante": string|null,\n'
        '  "punto_venta": string|null,\n'
        '  "numero_comprobante": string|null,\n'
        '  "neto_105": string|null,\n'
        '  "iva_105": string|null,\n'
        '  "deducciones_total": string|null,\n'
        '  "importe_neto_a_pagar": string|null,\n'
        '  "cuit_comprador": string|null,\n'
        '  "Razón Social_comprador": string|null,\n'
        '  "retenciones_items": [\n'
        '     {"tipo": string, "importe": string}\n'
        "  ]\n"
        "}\n\n"

        "IMPORTANTE:\n"
        "- No calcules ni sumes nada.\n"
        "- Devolvé los importes COMO SE VEN (con coma/punto y 2 decimales).\n"
        "- Si un dato no se ve claro, devolver null.\n"
    )

    resp = _openai_json_with_retry(
        client=client,
        model="gpt-4o-mini",
        temperature=0,
        messages=[
            {"role": "system", "content": "Eres un asistente que extrae datos de comprobantes ARCA y responde solo con JSON válido."},
            {"role": "user", "content": [
                {"type": "text", "text": prompt},
                {"type": "image_url", "image_url": {"url": f"data:image/png;base64,{b64_image}"}},
            ]},
        ],
        response_format={"type": "json_object"},
        max_tokens=500,
    )

    try:
        return json.loads(resp.choices[0].message.content)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"No se pudo interpretar la respuesta de OpenAI: {exc}")


def openai_extract_arca_fields_ajuste(image_path: Path) -> dict:
    with image_path.open("rb") as f:
        b64_image = base64.b64encode(f.read()).decode("utf-8")

    client = _openai_client()
    prompt = (
        "Vas a leer UNA liquidación ARCA (imagen de la primera página). "
        "Este PDF puede ser un 'AJUSTE UNIFICADO' con AJUSTE DÉBITO y/o AJUSTE CRÉDITO.\n"
        "Respondé SOLO con JSON válido (sin texto extra).\n\n"

        "OBJETIVO: extraer campos para CSV ARCA y controles SIN ROMPER el formato normal.\n\n"

        "REGLAS CLAVE (no fallar):\n"
        "1) 'Razón Social_comprador' = tomarla EXCLUSIVAMENTE del bloque 'COMPRADOR' -> 'Razón Social'. "
        "   NO usar nombres del VENDEDOR.\n"
        "2) 'cuit_comprador' = EXCLUSIVAMENTE del bloque 'COMPRADOR' -> 'C.U.I.T.' (11 dígitos).\n"
        "3) 'importe_neto_a_pagar' = EXCLUSIVAMENTE de la tabla 'IMPORTES TOTALES DE LA LIQUIDACIÓN' "
        "   en la fila 'Importe Neto a Pagar'. NO usar 'Pago según condiciones'.\n"
        "4) 'deducciones_total' = de la tabla 'IMPORTES TOTALES DE LA LIQUIDACIÓN' -> 'Total Deducciones'.\n"
        "5) Retenciones: NO uses 'Total Retenciones Afip' como retención de IVA. "
        "   Devolvé el detalle en 'retenciones_items' (lista).\n"
        "6) neto_105: el valor de 'Neto Gravado IVA 10,5%'.\n"
        "7) iva_105: el valor de 'IVA 10,5%' (importe, no la alicuota).\n\n"

        "CASO AJUSTE UNIFICADO:\n"
        "- Si aparece 'Tipo de operación: Ajuste unificado', devolvé 'tipo_operacion' = 'ajuste_unificado'.\n"
        "- Si no aparece, 'tipo_operacion' = 'normal'.\n"
        "- Puede existir 'AJUSTE DÉBITO' y/o 'AJUSTE CRÉDITO'.\n\n"

        "IMPORTANTE:\n"
        "- No inventes.\n"
        "- No calcules sumas que no estén explícitas.\n"
        "- Devolvé los importes COMO SE VEN (coma/punto y 2 decimales).\n"
        "- Si un dato no se ve claro, devolver null.\n\n"

        "DEVOLVER ESTE JSON EXACTO:\n"
        "{\n"
        '  "tipo_operacion": "normal"|"ajuste_unificado"|null,\n'
        '  "fecha_emision": string|null,\n'
        '  "tipo_comprobante": string|null,\n'
        '  "punto_venta": string|null,\n'
        '  "numero_comprobante": string|null,\n'
        '  "neto_105": string|null,\n'
        '  "iva_105": string|null,\n'
        '  "deducciones_total": string|null,\n'
        '  "importe_neto_a_pagar": string|null,\n'
        '  "cuit_comprador": string|null,\n'
        '  "Razón Social_comprador": string|null,\n'
        '  "retenciones_items": [\n'
        '     {"tipo": string, "importe": string}\n'
        "  ]\n"
        "}\n"
    )

    resp = _openai_json_with_retry(
        client=client,
        model="gpt-4o-mini",
        temperature=0,
        messages=[
            {"role": "system", "content": "Eres un asistente que extrae datos de comprobantes ARCA y responde solo con JSON válido."},
            {"role": "user", "content": [
                {"type": "text", "text": prompt},
                {"type": "image_url", "image_url": {"url": f"data:image/png;base64,{b64_image}"}},
            ]},
        ],
        response_format={"type": "json_object"},
        max_tokens=900,
    )

    try:
        return json.loads(resp.choices[0].message.content)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"No se pudo interpretar la respuesta de OpenAI: {exc}")

   

def _pick_best_text(values: list[str | None]) -> str | None:
    """Primer valor no vacío."""
    for v in values:
        if v not in (None, ""):
            return v
    return None

def _pick_best_money(values: list[float | None]) -> float | None:
    """
    Prioriza:
    1) un valor distinto de 0
    2) si todos son 0 o None, devuelve el último no-None
    """
    non_null = [v for v in values if v is not None]
    if not non_null:
        return None
    non_zero = [v for v in non_null if abs(v) > 0.0000001]
    if non_zero:
        return non_zero[-1]  # el último no-cero (suele ser la página donde aparece)
    return non_null[-1]      # último no-None

def _detect_ajuste_unificado_in_pdf(pdf) -> bool:
    for p in pdf.pages:
        try:
            t = (p.extract_text() or "").lower()
            if "tipo de operación" in t and "ajuste unificado" in t:
                return True
        except Exception:
            pass
    return False

def _detect_ajuste_sign_in_pdf(pdf) -> Optional[int]:
    """
    Devuelve:
    +1 si el comprobante es solo AJUSTE DEBITO
    -1 si es solo AJUSTE CREDITO
    None si no aplica o si tiene ambos.
    """
    has_debito = False
    has_credito = False
    for p in pdf.pages:
        try:
            t = (p.extract_text() or "").upper()
        except Exception:
            continue
        t = (
            t.replace("Á", "A")
            .replace("É", "E")
            .replace("Í", "I")
            .replace("Ó", "O")
            .replace("Ú", "U")
        )
        if "AJUSTE DEBITO" in t:
            has_debito = True
        if "AJUSTE CREDITO" in t:
            has_credito = True
    if has_debito and not has_credito:
        return 1
    if has_credito and not has_debito:
        return -1
    return None

def _pdf_has_ajuste(pdf_path: Path) -> bool:
    try:
        with pdfplumber.open(pdf_path) as pdf:
            for p in pdf.pages:
                t = (p.extract_text() or "").upper()
                t = (
                    t.replace("Á", "A")
                    .replace("É", "E")
                    .replace("Í", "I")
                    .replace("Ó", "O")
                    .replace("Ú", "U")
                )
                if "AJUSTE DEBITO" in t or "AJUSTE CREDITO" in t or "AJUSTE UNIFICADO" in t:
                    return True
    except Exception:
        return False
    return False


def _extract_ajuste_debito_credito_totals(pdf) -> tuple[Optional[float], Optional[float], Optional[float]]:
    """
    Ajuste unificado:
    - usa AJUSTES POR IMPORTE para calcular gravado/no gravado
    - firma por página: DEBITO(+) / CREDITO(-)
    """
    total_neto_gravado = 0.0
    total_iva = 0.0
    total_no_gravado = 0.0
    found_any = False

    def _norm_upper(text: str) -> str:
        t = (text or "").upper()
        return (
            t.replace("Á", "A")
            .replace("É", "E")
            .replace("Í", "I")
            .replace("Ó", "O")
            .replace("Ú", "U")
        )

    for p in pdf.pages:
        try:
            t = p.extract_text() or ""
        except Exception:
            continue

        m = re.search(r"AJUSTES\s+POR\s+IMPORTE(.*?)(?:OPERACI[ÓO]N|OPERACIÃ“N)", t, re.I | re.S)
        if not m:
            continue
        block = m.group(1)

        neto_blk = 0.0
        iva_blk = 0.0
        no_grav_blk = 0.0
        found_row = False
        for line in block.splitlines():
            nums = re.findall(r"(?:\d{1,3}(?:[.,]\d{3})+|\d+)[.,]\d{2}", line or "")
            if len(nums) < 3:
                continue
            importe = _money(nums[-3])
            alic = _money(nums[-2])
            iva = _money(nums[-1])
            if importe is None or alic is None or iva is None:
                continue
            found_row = True
            if abs(iva) < 0.0000001 or abs(alic) < 0.0000001:
                no_grav_blk += importe
            else:
                neto_blk += importe
                iva_blk += iva

        if not found_row:
            continue

        t_norm = _norm_upper(t)
        if "AJUSTE CREDITO" in t_norm:
            sign = -1.0
        elif "AJUSTE DEBITO" in t_norm:
            sign = 1.0
        else:
            sign = 1.0

        total_neto_gravado += sign * neto_blk
        total_iva += sign * iva_blk
        total_no_gravado += sign * no_grav_blk
        found_any = True

    if not found_any:
        return None, None, None
    return total_neto_gravado, total_iva, total_no_gravado


def _extract_ajuste_debito_credito_totals_v2(pdf) -> tuple[Optional[float], Optional[float], Optional[float], Optional[float], Optional[float]]:
    """
    Igual objetivo que la funcion legacy, pero con signo por SECCION:
    - AJUSTE DEBITO => +
    - AJUSTE CREDITO => -
    """
    total_neto_105 = 0.0
    total_iva_105 = 0.0
    total_neto_21 = 0.0
    total_iva_21 = 0.0
    total_no_gravado = 0.0
    found_any = False

    def _norm_upper(text: str) -> str:
        t = (text or "").upper()
        return (
            t.replace("Á", "A")
            .replace("É", "E")
            .replace("Í", "I")
            .replace("Ó", "O")
            .replace("Ú", "U")
            .replace("Ã", "A")
            .replace("Ã‰", "E")
            .replace("Ã", "I")
            .replace("Ã“", "O")
            .replace("Ãš", "U")
        )

    for p in pdf.pages:
        try:
            t = p.extract_text() or ""
        except Exception:
            continue

        t_norm = _norm_upper(t)
        headers = list(re.finditer(r"AJUSTE\s+DEBITO|AJUSTE\s+CREDITO", t_norm, re.I))
        if not headers:
            any_adj = re.search(r"AJUSTE", t_norm, re.I)
            headers = [any_adj] if any_adj else []

        for i, hm in enumerate(headers):
            if not hm:
                continue
            start = hm.start()
            end = headers[i + 1].start() if i + 1 < len(headers) and headers[i + 1] else len(t)
            chunk = t[start:end]

            m = re.search(r"AJUSTES\s+POR\s+IMPORTE(.*?)(?:OPERACI[ÓO]N|OPERACION|OPERACI[ÃÓ]N)", chunk, re.I | re.S)
            if not m:
                continue

            block = m.group(1)
            neto_105_blk = 0.0
            iva_105_blk = 0.0
            neto_21_blk = 0.0
            iva_21_blk = 0.0
            no_grav_blk = 0.0
            found_row = False

            for line in block.splitlines():
                nums = re.findall(r"(?:\d{1,3}(?:[.,]\d{3})+|\d+)[.,]\d{2}", line or "")
                if len(nums) < 3:
                    continue
                importe = _money(nums[-3])
                alic = _money(nums[-2])
                iva = _money(nums[-1])
                if importe is None or alic is None or iva is None:
                    continue
                found_row = True
                if abs(iva) < 0.0000001 or abs(alic) < 0.0000001:
                    no_grav_blk += importe
                elif abs(alic - 10.5) < 0.05:
                    neto_105_blk += importe
                    iva_105_blk += iva
                elif abs(alic - 21.0) < 0.05:
                    neto_21_blk += importe
                    iva_21_blk += iva
                else:
                    # Fallback: si viene otra alicuota no contemplada, por ahora
                    # la tratamos como 21 para no perderla en export.
                    neto_21_blk += importe
                    iva_21_blk += iva

            if not found_row:
                continue

            sec = _norm_upper(hm.group(0))
            if "CREDITO" in sec:
                sign = -1.0
            elif "DEBITO" in sec:
                sign = 1.0
            else:
                sign = 1.0

            total_neto_105 += sign * neto_105_blk
            total_iva_105 += sign * iva_105_blk
            total_neto_21 += sign * neto_21_blk
            total_iva_21 += sign * iva_21_blk
            total_no_gravado += sign * no_grav_blk
            found_any = True

    if not found_any:
        return None, None, None, None, None
    return total_neto_105, total_iva_105, total_neto_21, total_iva_21, total_no_gravado

def parse_pdf_for_arca(pdf_path: Path) -> ArcaRow:
    with pdfplumber.open(pdf_path) as pdf:
        if not pdf.pages:
            raise ValueError("El PDF no tiene páginas.")

        # ✅ Detectar ajuste unificado en cualquier página
        is_ajuste_unificado = _detect_ajuste_unificado_in_pdf(pdf)

        # 1) Extraer por texto TODAS las páginas
        pages_text_fields = []
        for page in pdf.pages:
            pages_text_fields.append(_extract_arca_text_fields(page))

        # 2) Si faltan cosas, usar visión (pero solo cuando hace falta)
        #    Tip: para ajuste unificado, suele faltar en pág 1 y aparecer en pág 2,
        #    así que primero intentamos resolver solo con texto.
        def missing_any(k: str) -> bool:
            return all((d.get(k) in (None, "")) for d in pages_text_fields)

        needs_vision = any(
            missing_any(k)
            for k in [
    "tipo_comprobante",
    "deducciones_total",
    "retencion_iva",
    "neto_105",
    "iva_105",
    "fecha_emision",
    "numero_comprobante",
    "importe_neto_a_pagar",
    "cuit_comprador",
    "denominacion_comprador",
    "destino",  # ✅ ESTA LÍNEA
]
        )

        vision_fields = {}
        if needs_vision:
            # Si hay varias páginas, normalmente con AJUSTE UNIFICADO
            # la "buena" es la 2 (index 1). Exportamos esa si existe.
            page_index_for_vision = 1 if (is_ajuste_unificado and len(pdf.pages) > 1) else 0
            png_path = pdf_path.with_name(pdf_path.stem + f"_arca_p{page_index_for_vision+1}.png")
            pdf_page_to_png(pdf_path, png_path, dpi=200, page_index=page_index_for_vision)

            if is_ajuste_unificado:
                vision_fields = openai_extract_arca_fields_ajuste(png_path)
            else:
                vision_fields = openai_extract_arca_fields(png_path)

        # 3) Funciones de pick que miran TODAS las páginas
        def pick(field_name: str) -> str | None:
            vals = [d.get(field_name) for d in pages_text_fields]
            v = _pick_best_text(vals)
            return v if v not in (None, "") else (vision_fields.get(field_name) if vision_fields else None)

        def pick_money(field_name: str) -> float | None:
            vals = []
            for d in pages_text_fields:
                vals.append(_money(d.get(field_name)))
            v = _pick_best_money(vals)
            if v is None and vision_fields:
                return _money(vision_fields.get(field_name))
            return v

        def pick_list(field_name: str) -> list[dict]:
            for d in pages_text_fields:
                value = d.get(field_name)
                if isinstance(value, list) and value:
                    return value
            vision_value = vision_fields.get(field_name) if vision_fields else None
            if isinstance(vision_value, list):
                return vision_value
            return []

        # 4) Número comprobante (COE) consistente
        numero = pick("numero_comprobante")
        if not numero and vision_fields.get("numero_comprobante"):
            numero = str(vision_fields.get("numero_comprobante"))

        origen_val = pick("origen") or pick("procedencia_mercaderia") or pick("puerto")

        reportes = {
            "destino": pick("destino"),
            "origen": origen_val,
            "procedencia_mercaderia": pick("procedencia_mercaderia"),
            "precio_tn": pick_money("precio_tn"),
            "grano": pick("grano"),
            "flete_tn": pick_money("flete_tn"),
            "cantidad_kg": pick_money("cantidad_kg"),
            "precio_kg": pick_money("precio_kg"),
        }

        neto_105_val = pick_money("neto_105")
        iva_105_val = pick_money("iva_105")
        neto_21_val = pick_money("neto_21")
        iva_21_val = pick_money("iva_21")
        importe_no_gravado_val = pick_money("importe_no_gravado")
        # Si hay bloques de AJUSTE DEBITO/CREDITO, se aplica + debito y - credito.
        # Si no hay, se mantiene la lectura normal.
        neto_105_aj, iva_105_aj, neto_21_aj, iva_21_aj, no_gravado_aj = _extract_ajuste_debito_credito_totals_v2(pdf)
        if neto_105_aj is not None:
            neto_105_val = neto_105_aj
        if iva_105_aj is not None:
            iva_105_val = iva_105_aj
        if neto_21_aj is not None:
            neto_21_val = neto_21_aj
        if iva_21_aj is not None:
            iva_21_val = iva_21_aj
        if no_gravado_aj is not None:
            importe_no_gravado_val = no_gravado_aj
        # Fallback de signo para comprobantes de solo credito/debito
        if neto_105_aj is None and iva_105_aj is None and neto_21_aj is None and iva_21_aj is None and no_gravado_aj is None:
            sign_doc = _detect_ajuste_sign_in_pdf(pdf)
            if sign_doc == -1:
                if neto_105_val is not None:
                    neto_105_val = -abs(neto_105_val)
                if iva_105_val is not None:
                    iva_105_val = -abs(iva_105_val)
                if neto_21_val is not None:
                    neto_21_val = -abs(neto_21_val)
                if iva_21_val is not None:
                    iva_21_val = -abs(iva_21_val)
            elif sign_doc == 1:
                if neto_105_val is not None:
                    neto_105_val = abs(neto_105_val)
                if iva_105_val is not None:
                    iva_105_val = abs(iva_105_val)
                if neto_21_val is not None:
                    neto_21_val = abs(neto_21_val)
                if iva_21_val is not None:
                    iva_21_val = abs(iva_21_val)

        return ArcaRow(
            fecha_emision=pick("fecha_emision"),
            tipo_comprobante=map_tipo_cbte_a_codigo(pick("tipo_comprobante")),
            punto_venta=str(pick("punto_venta") or ""),
            numero_comprobante=str(numero) if numero else None,

            # ✅ ahora toma neto/iva aunque estén en pág 2
            neto_105=neto_105_val,
            iva_105=iva_105_val,
            neto_21=neto_21_val,
            iva_21=iva_21_val,
            importe_no_gravado=importe_no_gravado_val,

            # ✅ deducciones: si pág 1 es 0 y pág 2 tiene valor, se queda con pág 2
            deducciones_total=pick_money("deducciones_total"),

            retencion_iva=pick_money("retencion_iva"),

            # ✅ importante: puede haber varios "Importe Neto a Pagar"; se queda con el último no-cero
            importe_neto_a_pagar=pick_money("importe_neto_a_pagar"),

            cuit_comprador=pick("cuit_comprador"),
            denominacion_comprador=pick("denominacion_comprador"),

            reportes=reportes,
            deducciones_items=pick_list("deducciones_items"),
        )


def _map_excel_columns(df: pd.DataFrame):
    """Mapea nombres típicos de tu planilla (como N/Grav. 10,5 – IVA 10,5 – Total)."""
    low = {c.lower().strip(): c for c in df.columns}
    def pick(cands):
        for k in cands:
            if k in low: return low[k]
        return None

    col_num   = pick(["numero","número","nro","nº","comprobante"])
    col_neto  = pick(["n/grav. 10,5","n/grav. 10,5.","neto","importe neto","subtotal"])
    col_iva   = pick(["iva 10,5","iva","importe iva"])
    col_total = pick(["total","importe total","total a pagar"])

    return col_num, col_neto, col_iva, col_total

def _to_float(x):
    import pandas as _pd
    if _pd.isna(x): return None
    try: return float(x)
    except:
        s = str(x).replace(".", "").replace(",", ".")
        try: return float(s)
        except: return None

# ========= /procesar =========
@app.post("/procesar")
async def procesar(excel_nombre: str | None = None, tolerancia: float = 1.0):
    # 1) Excel a usar (si no pasan nombre, agarro el último .xlsx subido)
    if excel_nombre:
        excel_path = XLS_DIR / excel_nombre
        if not excel_path.exists():
            raise HTTPException(404, "Excel no encontrado en storage\\uploads\\excels")
    else:
        excels = sorted(XLS_DIR.glob("*.xlsx"), key=lambda p: p.stat().st_mtime, reverse=True)
        if not excels: raise HTTPException(400, "Subí un Excel primero en /subir-excel")
        excel_path = excels[0]

    # 2) PDFs a procesar
    pdfs = sorted(PDF_DIR.glob("*.pdf"))
    if not pdfs: raise HTTPException(400, "Subí PDFs primero en /subir-pdf")

    # 3) Parsear PDFs
    regs, errores = [], []
    for p in pdfs:
        try:
            regs.append(parse_pdf(p))
        except Exception as e:
            errores.append({"archivo": p.name, "error": str(e)})

    df_pdf = pd.DataFrame(regs)
    if df_pdf.empty: raise HTTPException(400, "No se pudieron leer datos de PDFs")

    # 4) Leer Excel y mapear columnas
    df_x = pd.read_excel(excel_path)
    c_num, c_neto, c_iva, c_total = _map_excel_columns(df_x)
    faltan = [n for n,c in {"numero":c_num,"neto":c_neto,"iva":c_iva,"total":c_total}.items() if c is None]
    if faltan:
        raise HTTPException(400, f"Faltan columnas en el Excel: {faltan}")

    df_x = df_x.rename(columns={c_num:"numero_x", c_neto:"neto_x", c_iva:"iva_x", c_total:"total_x"})
    df_x["clave8"]  = df_x["numero_x"].apply(_last8)
    df_x["neto_x"]  = df_x["neto_x"].apply(_to_float)
    df_x["iva_x"]   = df_x["iva_x"].apply(_to_float)
    df_x["total_x"] = df_x["total_x"].apply(_to_float)

    # 5) Merge por últimos 8 dígitos
    merged = df_pdf.merge(df_x[["clave8","neto_x","iva_x","total_x"]], on="clave8", how="left")

    def ok(a,b):
        if a is None or b is None: return False
        return abs(a-b) <= tolerancia

    merged["ok_neto"]  = merged.apply(lambda r: ok(r["neto"], r["neto_x"]), axis=1)
    merged["ok_iva"]   = merged.apply(lambda r: ok(r["iva"],  r["iva_x"]), axis=1)
    merged["ok_total"] = merged.apply(lambda r: ok(r["total"],r["total_x"]), axis=1)

    def estado(r):
        if pd.isna(r["neto_x"]) and pd.isna(r["iva_x"]) and pd.isna(r["total_x"]):
            return "SIN_MATCH"
        if r["ok_neto"] and r["ok_iva"] and r["ok_total"]:
            return "OK"
        return "DIFERENCIAS"

    merged["estado"] = merged.apply(estado, axis=1)

    resumen = merged[["archivo","clave8","neto","iva","total","neto_x","iva_x","total_x",
                      "ok_neto","ok_iva","ok_total","estado"]].copy()
    difs = resumen[resumen["estado"]=="DIFERENCIAS"].copy()

    # 6) Guardar reporte
    ts = datetime.now().strftime("%Y%m%d-%H%M%S")
    out = REP_DIR / f"reporte_{ts}.xlsx"
    with pd.ExcelWriter(out, engine="openpyxl") as w:
        resumen.to_excel(w, index=False, sheet_name="Resumen")
        difs.to_excel(w, index=False, sheet_name="Diferencias")

    totales = {
        "total_pdfs": int(len(resumen)),
        "ok": int((resumen["estado"]=="OK").sum()),
        "con_diferencias": int((resumen["estado"]=="DIFERENCIAS").sum()),
        "sin_match": int((resumen["estado"]=="SIN_MATCH").sum()),
    }

    return {
        "excel_usado": excel_path.name,
        "reporte": out.name,
        "url_descarga": f"/descargar/{out.name}",
        "totales": totales,
        "muestras": {
            "ok": resumen[resumen["estado"]=="OK"].head(3).to_dict("records"),
            "diferencias": difs.head(3).to_dict("records"),
            "sin_match": resumen[resumen["estado"]=="SIN_MATCH"].head(3).to_dict("records"),
        }
    }

# ========= descargar reporte (si no lo tenías) =========
@app.get("/descargar/{nombre}")
def descargar(nombre: str):
    path = REP_DIR / nombre
    if not path.exists():
        raise HTTPException(status_code=404, detail="Reporte no encontrado")
    suffix = path.suffix.lower()
    if suffix == ".csv":
        media_type = "text/csv"
    elif suffix == ".zip":
        media_type = "application/zip"
    elif suffix == ".txt":
        media_type = "text/plain; charset=utf-8"
    else:
        media_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    return FileResponse(
        path,
        filename=nombre,
        media_type=media_type,
        headers={
            "Cache-Control": "no-store, no-cache, must-revalidate, max-age=0",
            "Pragma": "no-cache",
            "Expires": "0",
        },
    )
