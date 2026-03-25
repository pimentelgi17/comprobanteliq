from __future__ import annotations

import csv
import unicodedata
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Iterable, List

BASE = Path(__file__).resolve().parent
STORAGE = BASE / "storage"
TEMPLATE_HINTS = [
    STORAGE / "uploads" / "plantilla_arca.csv",
    STORAGE / "uploads" / "arca.csv",
    STORAGE / "arca_template.csv",
]
COMPRAS_TEMPLATE_HINTS = [
    STORAGE / "uploads" / "plantilla_arca_compras.csv",
    STORAGE / "uploads" / "arca_compras.csv",
    STORAGE / "arca_compras_template.csv",
]

# Cabecera por defecto (formato NUEVO ARCA)
DEFAULT_HEADERS: List[str] = [
    "Fecha de EmisiÃ³n",
    "Tipo de Comprobante",
    "Punto de Venta",
    "NÃºmero de Comprobante",
    "NÃºmero de Comprobante Hasta",
    "Tipo Doc. Comprador",
    "Nro. Doc. Comprador",
    "DenominaciÃ³n Comprador",
    "Fecha de Vencimiento del Pago",
    "Importe Total",
    "Moneda Original",
    "Tipo de Cambio",
    "Importe No Gravado",
    "Importe Exento",
    "Importe de Per. o Pagos a Cta. de Otros Imp. Nac.",
    "Importe de Percepciones de Ingresos Brutos",
    "Importe de Impuestos Municipales",
    "PercepciÃ³n a No Categorizados",
    "Importe de Impuestos Internos",
    "Importe Otros Tributos",
    "Neto Gravado IVA 0%",
    "Neto Gravado IVA 2,5%",
    "Importe IVA 2,5%",
    "Neto Gravado IVA 5%",
    "Importe IVA 5%",
    "Neto Gravado IVA 10,5%",
    "Importe IVA 10,5%",
    "Neto Gravado IVA 21%",
    "Importe IVA 21%",
    "Neto Gravado IVA 27%",
    "Importe IVA 27%",
    "Total Neto Gravado",
    "Total IVA",
]

DEFAULT_HEADERS_COMPRAS: List[str] = [
    "Fecha de Emisión",
    "Tipo de Comprobante",
    "Punto de Venta",
    "Número de Comprobante",
    "Tipo Doc. Vendedor",
    "Nro. Doc. Vendedor",
    "Denominación Vendedor",
    "Importe Total",
    "Moneda Original",
    "Tipo de Cambio",
    "Importe No Gravado",
    "Importe Exento",
    "Crédito Fiscal Computable",
    "Importe de Per. o Pagos a Cta. de Otros Imp. Nac.",
    "Importe de Percepciones de Ingresos Brutos",
    "Importe de Impuestos Municipales",
    "Importe de Percepciones o Pagos a Cuenta de IVA",
    "Importe de Impuestos Internos",
    "Importe Otros Tributos",
    "Neto Gravado IVA 0%",
    "Neto Gravado IVA 2,5%",
    "Importe IVA 2,5%",
    "Neto Gravado IVA 5%",
    "Importe IVA 5%",
    "Neto Gravado IVA 10,5%",
    "Importe IVA 10,5%",
    "Neto Gravado IVA 21%",
    "Importe IVA 21%",
    "Neto Gravado IVA 27%",
    "Importe IVA 27%",
    "Total Neto Gravado",
    "Total IVA",
]


@dataclass
class ArcaRow:
    fecha_emision: str | None = None
    tipo_comprobante: str | None = None
    punto_venta: str | None = None
    numero_comprobante: str | None = None
    neto_105: float | None = None
    iva_105: float | None = None
    neto_21: float | None = None
    iva_21: float | None = None
    importe_no_gravado: float | None = None
    deducciones_total: float | None = None
    importe_otros_tributos: float | None = None
    retencion_iva: float | None = None
    importe_neto_a_pagar: float | None = None
    cuit_comprador: str | None = None
    denominacion_comprador: str | None = None
    coe_last8: str | None = None
    reportes: dict | None = None
    deducciones_items: list[dict] | None = None

    def to_record(self, headers: Iterable[str]) -> list[str | int | float]:
        pv = (self.punto_venta or "").strip()
        tipo_digits = "".join(ch for ch in str(self.tipo_comprobante or "") if ch.isdigit())
        # En liquidaciones de granos (tipo 33), ARCA espera PV en cero.
        if tipo_digits.startswith("33"):
            pv = "00"
        elif pv == "" or pv == "0":
            pv = "00"
        pv = pv.zfill(2)

        # nÃºmero corto (8 dÃ­gitos) para ARCA
        nro8 = (self.coe_last8 or "").strip()
        if not nro8 and self.numero_comprobante:
            import re
            digs = re.sub(r"\D", "", str(self.numero_comprobante))
            nro8 = digs[-8:] if len(digs) >= 8 else digs

        neto_105 = self.neto_105 or 0.0
        iva_105 = self.iva_105 or 0.0
        neto_21 = self.neto_21 or 0.0
        iva_21 = self.iva_21 or 0.0
        importe_otros_tributos = self.importe_otros_tributos or 0.0
        neto_gravado_total = neto_105 + neto_21
        iva_total = iva_105 + iva_21

        no_iva_case = abs(iva_total) < 0.0000001 and abs(neto_gravado_total) > 0.0000001
        if self.importe_no_gravado is not None:
            importe_no_gravado = self.importe_no_gravado
            neto_gravado_105 = neto_105
            iva_105_val = iva_105
            neto_gravado_21 = neto_21
            iva_21_val = iva_21
        else:
            importe_no_gravado = neto_gravado_total if no_iva_case else 0.0
            neto_gravado_105 = 0.0 if no_iva_case else neto_105
            iva_105_val = 0.0 if no_iva_case else iva_105
            neto_gravado_21 = 0.0 if no_iva_case else neto_21
            iva_21_val = 0.0 if no_iva_case else iva_21
        total_neto_gravado = neto_gravado_105 + neto_gravado_21
        total_iva = iva_105_val + iva_21_val
        importe_total_calc = importe_no_gravado + total_neto_gravado + total_iva + importe_otros_tributos

        mapping = {
            "fecha de emision": self.fecha_emision or "",
            "tipo de comprobante": self.tipo_comprobante or "",
            "punto de venta": pv,

            "numero de comprobante": str(nro8),
            "numero de comprobante hasta": str(nro8),

            "tipo doc. comprador": "80",
            "nro. doc. comprador": self.cuit_comprador or "",
            "denominacion comprador": self.denominacion_comprador or "",
            "codigo de documento del vendedor": "80",
            "identificacion del vendedor": self.cuit_comprador or "",
            "apellido y nombre o denominacion del vendedor": self.denominacion_comprador or "",
            "tipo doc. vendedor": "80",
            "nro. doc. vendedor": self.cuit_comprador or "",
            "denominacion vendedor": self.denominacion_comprador or "",
            "tipo doc. proveedor": "80",
            "nro. doc. proveedor": self.cuit_comprador or "",
            "denominacion proveedor": self.denominacion_comprador or "",

            "fecha de vencimiento del pago": "",

            "importe total": importe_total_calc,
            "importe total de la operacion": importe_total_calc,
            "moneda original": "PES",
            "moneda": "PES",
            "tipo de cambio": 1,

            "importe no gravado": importe_no_gravado,
            "importe de conceptos que no integran el precio neto gravado": importe_no_gravado,
            "importe exento": 0,
            "importe exento de iva": 0,

            "importe de per. o pagos a cta. de otros imp. nac.": 0,
            "importe de percepciones o pagos a cuenta de iva": 0,
            "importe de percepciones de ingresos brutos": 0,
            "importe de percepciones de impuestos municipales": 0,
            "importe de impuestos municipales": 0,
            "percepciÃ³n a no categorizados": 0,
            "importe de impuestos internos": 0,
            "cantidad de alicuotas": 0,
            "codigo de operacion": "",
            "credito fiscal computable": total_iva,
            "otros tributos": importe_otros_tributos,
            "importe otros tributos": importe_otros_tributos,
            "cuit emisor/corredor": "",
            "denominacion emisor/corredor": "",
            "iva comision": 0,

            "neto gravado iva 10,5%": neto_gravado_105,
            "importe iva 10,5%": iva_105_val,
            "neto gravado iva 21%": neto_gravado_21,
            "importe iva 21%": iva_21_val,

            "total neto gravado": total_neto_gravado,
            "total iva": total_iva,
        }

        record = []
        for h in headers:
            key = _norm_header_key(h)
            if key in mapping and mapping[key] is not None:
                v = mapping[key]
                # clave: que comprobante y CUIT salgan como texto (sin notaciÃ³n cientÃ­fica)
                if "numero de comprobante" in key or "nro. doc." in key:
                    record.append(str(v))
                else:
                    record.append(v)
                continue

            record.append(0 if _is_numeric_header(key) else "")

        return record


def _is_numeric_header(header_lower: str) -> bool:
    NUMERIC_HINTS = [
        "importe",
        "iva",
        "neto",
        "tributo",
        "percepciÃ³n",
        "percepcion",
        "retenciÃ³n",
        "retencion",
        "total",
        "cotizaciÃ³n",
        "cotizacion",
        "monto",
        "alÃ­cuota",
        "alicuota",
        "porcentaje",
        "exento",
        "gravado",
    ]
    return any(k in header_lower for k in NUMERIC_HINTS)


def load_headers(template: Path | None = None) -> list[str]:
    """Obtiene las columnas del CSV ARCA (usa plantilla si existe, si no, fallback)."""
    candidates = []
    if template:
        candidates.append(template)
    candidates.extend(TEMPLATE_HINTS)

    for hint in candidates:
        if hint and hint.exists():
            with hint.open("r", encoding="utf-8-sig", newline="") as f:
                reader = csv.reader(f, delimiter=";")
                try:
                    headers = next(reader)
                    if headers:
                        return [h.strip() for h in headers]
                except StopIteration:
                    pass

    return DEFAULT_HEADERS.copy()


def load_headers_compras(template: Path | None = None) -> list[str]:
    """Obtiene columnas ARCA para compras (usa plantilla si existe, si no, fallback)."""
    candidates = []
    if template:
        candidates.append(template)
    candidates.extend(COMPRAS_TEMPLATE_HINTS)

    for hint in candidates:
        if hint and hint.exists():
            with hint.open("r", encoding="utf-8-sig", newline="") as f:
                reader = csv.reader(f, delimiter=";")
                try:
                    headers = next(reader)
                    if headers:
                        return [h.strip() for h in headers]
                except StopIteration:
                    pass

    return DEFAULT_HEADERS_COMPRAS.copy()


def save_arca_csv(path: Path, headers: list[str], rows: list[list[str | int | float]]):
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f, delimiter=";")
        writer.writerow(headers)
        for row in rows:
            writer.writerow([_format_value(v) for v in row])


def _format_value(value: str | int | float | None):
    if value is None:
        return ""
    if isinstance(value, (int, float)):
        return f"{value:.2f}".replace(".", ",")
    return str(value)


def timestamped_filename(prefix: str, suffix: str) -> str:
    ts = datetime.now().strftime("%Y%m%d-%H%M%S")
    return f"{prefix}_{ts}.{suffix.lstrip('.')}"

def _norm_header_key(header: str) -> str:
    s = (header or "").strip().lower()
    # Corrige mojibake comun (utf-8 leido como latin-1)
    s = (
        s.replace("ã¡", "a")
        .replace("ã©", "e")
        .replace("ã­", "i")
        .replace("ã³", "o")
        .replace("ãº", "u")
        .replace("Ã¡", "a")
        .replace("Ã©", "e")
        .replace("Ã­", "i")
        .replace("Ã³", "o")
        .replace("Ãº", "u")
        .replace("º", "o")
    )
    s = "".join(ch for ch in unicodedata.normalize("NFKD", s) if not unicodedata.combining(ch))
    return s
