
from fastapi import Request
from fastapi.responses import HTMLResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates



from fastapi.responses import FileResponse
from pathlib import Path
import shutil
import base64
import json
import os
import time
import zipfile
import csv

from openai import OpenAI
import fitz  # PyMuPDF
import pdfplumber
import pandas as pd
import re
from typing import Optional

from arca_csv import ArcaRow, load_headers, save_arca_csv, timestamped_filename
from iva_simple_txt import build_iva_simple_txt_lines

from fastapi.middleware.cors import CORSMiddleware

from fastapi import FastAPI, UploadFile, File, HTTPException, Form




app = FastAPI(title="Control de Comprobantes")
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],  # desarrollo
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


# --- UI (Templates + Static) ---
BASE = Path(__file__).resolve().parent

# /static -> css, js, imágenes
app.mount("/static", StaticFiles(directory=BASE / "static"), name="static")

# /templates -> html
templates = Jinja2Templates(directory=str(BASE / "templates"))

# --- Páginas (UI Cliente) ---
@app.get("/", response_class=HTMLResponse)
@app.get("/inicio", response_class=HTMLResponse)
def pagina_inicio(request: Request):
    return templates.TemplateResponse("inicio.html", {"request": request})

@app.get("/comprobantes", response_class=HTMLResponse)
def pagina_comprobantes(request: Request):
    return templates.TemplateResponse("comprobantes.html", {"request": request})

@app.get("/reportes", response_class=HTMLResponse)
def pagina_reportes(request: Request):
    return templates.TemplateResponse("reportes.html", {"request": request})


@app.get("/api/reportes/origen-destino")
def api_reporte_origen_destino(batch_id: str | None = None):
    return _build_origen_destino_report(batch_id=batch_id)


@app.get("/reportes/origen-destino/export")
def export_reporte_origen_destino(
    formato: str = "xlsx",
    batch_id: str | None = None,
):
    reporte = _build_origen_destino_report(batch_id=batch_id)
    items = reporte.get("items") or []
    if not items:
        raise HTTPException(400, "No hay datos para exportar en este reporte.")

    formato_norm = (formato or "xlsx").strip().lower()
    if formato_norm not in {"xlsx", "csv"}:
        raise HTTPException(400, "Formato invalido. Usa xlsx o csv.")

    ts = datetime.now().strftime("%Y%m%d-%H%M%S")
    base_name = f"reporte_origen_destino_{reporte['batch_id']}_{ts}"
    out_path = REP_DIR / f"{base_name}.{formato_norm}"
    df = pd.DataFrame(items)

    columnas = [
        "archivo",
        "fecha_emision",
        "numero_comprobante",
        "cuit_comprador",
        "denominacion_comprador",
        "grano",
        "origen",
        "destino",
        "procedencia_mercaderia",
    ]
    df = df[columnas]

    if formato_norm == "csv":
        df.to_csv(out_path, index=False, encoding="utf-8-sig", quoting=csv.QUOTE_MINIMAL)
    else:
        with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
            df.to_excel(writer, index=False, sheet_name="OrigenDestino")

    return FileResponse(
        out_path,
        filename=out_path.name,
        media_type="text/csv" if formato_norm == "csv" else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
# main.py
from fastapi import Request

@app.get("/login-productores")
def login_productores(request: Request):
    return templates.TemplateResponse("login_productores.html", {"request": request})

@app.get("/login-contadores")
def login_contadores(request: Request):
    return templates.TemplateResponse("login_contadores.html", {"request": request})

from fastapi import Request

@app.get("/registro")
def registro(request: Request):
    return templates.TemplateResponse("registro.html", {"request": request})

@app.get("/reset-password")
def reset_password(request: Request):
    return templates.TemplateResponse("reset_password.html", {"request": request})

from fastapi import Request

@app.get("/dashboard-contador")
def dashboard_contador(request: Request):
    return templates.TemplateResponse("dashboard_contador.html", {"request": request})

from fastapi import Request

@app.get("/dashboard-productor")
def dashboard_productor(request: Request):
    return templates.TemplateResponse("dashboard_productor.html", {"request": request})

# --- rutas de carpetas
BASE = Path(__file__).resolve().parent
PDF_DIR = BASE / "storage" / "uploads" / "pdfs"
XLS_DIR = BASE / "storage" / "uploads" / "excels"
REP_DIR = BASE / "storage" / "reportes"

# --- batches (lotes) ---
BATCH_ROOT = BASE / "storage" / "batches"
BATCH_ROOT.mkdir(parents=True, exist_ok=True)

from datetime import datetime
def new_batch_id():
    return datetime.now().strftime("%Y%m%d-%H%M%S")

from datetime import datetime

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
def batch_resumen(batch_id: str):
    return _batch_summary(batch_id)


from fastapi import Form
from typing import List

@app.post("/subir-pdf")
async def subir_pdfs(
    pdfs: List[UploadFile] = File(...),
    batch_id: str | None = Form(None),
):
    if not batch_id:
        batch_id = new_batch_id()

    batch_base_dir = _batch_base_dir(batch_id)
    batch_dir = batch_base_dir / "pdfs"
    status_path = _batch_ocr_status_path(batch_base_dir)
    batch_dir.mkdir(parents=True, exist_ok=True)
    PDF_DIR.mkdir(parents=True, exist_ok=True)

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

    if not guardados:
        raise HTTPException(status_code=400, detail="No se subieron PDFs válidos")

    print(
        f"[subir-pdf] batch_id={batch_id} pdfs_recibidos={len(pdfs)} "
        f"guardados_batch={len(guardados)} guardados_legacy={legacy_guardados}"
    )
    return {"batch_id": batch_id, "archivos_subidos": guardados, "cantidad": len(guardados)}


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
            "retencion_iva": fila_arca.retencion_iva,
            "importe_neto_a_pagar": fila_arca.importe_neto_a_pagar,
            "cuit_comprador": fila_arca.cuit_comprador,
            "denominacion_comprador": fila_arca.denominacion_comprador,
        },
        "reportes": fila_arca.reportes or {},
        "preview_png": str(png_path.relative_to(BASE)),
        "pagina_procesada": 1,
    }

from fastapi import Form
import json

@app.post("/ocr-lote")
async def ocr_lote(
    batch_id: str = Form(...),
    force_reprocess: bool = Form(False),
):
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

            resultados.append({"pdf": pdf_path.name, "ok": True})
            ok_count += 1

        except Exception as e:
            resultados.append({"pdf": pdf_path.name, "ok": False, "error": str(e)})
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

    return {
        "batch_id": batch_id,
        "pdfs_en_lote": len(pdfs),
        "procesados": len(resultados),
        "con_cache": ok_count,
        "reutilizados": reused_count,
        "errores": [r for r in resultados if not r.get("ok")],
        "resultados": resultados,
    }


@app.post("/export-arca")
async def export_arca(
    batch_id: str = Form(...),
    export_mode: str = Form("unificado"),  # unificado | sin_ajuste | con_ajuste
):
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

    return {
        "batch_id": batch_id,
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
    batch_id: str = Form(...),
    export_mode: str = Form("unificado"),  # unificado | sin_ajuste | con_ajuste
):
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

    return headers, registros, errores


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


def _find_latest_ready_batch_dir() -> Path | None:
    for batch_dir in _iter_batch_dirs_sorted():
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


def _batch_dir_for_report(batch_id: str | None = None) -> Path:
    if batch_id:
        batch_dir = _batch_base_dir(batch_id)
        if not batch_dir.exists():
            raise HTTPException(404, "Batch no encontrado")
        return batch_dir

    latest = _find_latest_ready_batch_dir()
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


def _build_origen_destino_report(batch_id: str | None = None) -> dict:
    batch_dir = _batch_dir_for_report(batch_id)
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
    return FileResponse(path, filename=nombre, media_type=media_type)
