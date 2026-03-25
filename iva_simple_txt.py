from __future__ import annotations

import csv
import re
import unicodedata
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path


def build_iva_simple_txt_lines(
    headers: list[str], rows: list[list[str | int | float]]
) -> tuple[list[str], list[str]]:
    cbte_lines: list[str] = []
    alicuotas_lines: list[str] = []

    for row in rows:
        record = {_norm(h): (row[i] if i < len(row) else "") for i, h in enumerate(headers)}

        fecha = _to_fecha_yyyymmdd(_pick(record, "fecha de emision"))
        tipo = _zfill_digits(_pick(record, "tipo de comprobante"), 3)
        pv = _zfill_digits(_pick(record, "punto de venta"), 5)
        if tipo == "033":
            pv = "00000"
        nro_desde = _zfill_digits(_pick(record, "numero de comprobante"), 20)
        nro_hasta = _zfill_digits(_pick(record, "numero de comprobante hasta"), 20) or nro_desde
        tipo_doc = _zfill_digits(
            _pick(
                record,
                "tipo doc. comprador",
                "tipo doc comprador",
                "tipo doc. vendedor",
                "tipo doc vendedor",
                "codigo de documento del vendedor",
                "tipo doc. proveedor",
                "tipo doc proveedor",
            ),
            2,
        ) or "80"
        nro_doc = _zfill_digits(
            _pick(
                record,
                "nro. doc. comprador",
                "nro doc comprador",
                "nro. doc. vendedor",
                "nro doc vendedor",
                "identificacion del vendedor",
                "nro. doc. proveedor",
                "nro doc proveedor",
            ),
            20,
        )
        denominacion = _rpad_text(
            _pick(
                record,
                "denominacion comprador",
                "denominacion vendedor",
                "apellido y nombre o denominacion del vendedor",
                "denominacion proveedor",
            ),
            30,
        )

        importe_total = _to_decimal(_pick(record, "importe total", "importe total de la operacion"))
        imp_no_gravado = _to_decimal(
            _pick(record, "importe no gravado", "importe de conceptos que no integran el precio neto gravado")
        )
        percep_no_cat = _to_decimal(_pick(record, "percepcion a no categorizados"))
        imp_exento = _to_decimal(_pick(record, "importe exento", "importe exento de iva"))
        per_otros_imp_nac = _to_decimal(
            _pick(
                record,
                "importe de per. o pagos a cta. de otros imp. nac.",
                "importe de percepciones o pagos a cuenta de iva",
            )
        )
        per_iibb = _to_decimal(_pick(record, "importe de percepciones de ingresos brutos"))
        imp_mun = _to_decimal(
            _pick(record, "importe de impuestos municipales", "importe de percepciones de impuestos municipales")
        )
        imp_int = _to_decimal(_pick(record, "importe de impuestos internos"))
        imp_otros_tributos = _to_decimal(_pick(record, "importe otros tributos"))
        fecha_vto = _to_fecha_yyyymmdd(_pick(record, "fecha de vencimiento del pago"), allow_empty=True)

        total_neto_gravado = _to_decimal(_pick(record, "total neto gravado"))
        total_iva = _to_decimal(_pick(record, "total iva"))
        neto_105 = _to_decimal(_pick(record, "neto gravado iva 10,5%"))
        iva_105 = _to_decimal(_pick(record, "importe iva 10,5%"))
        neto_21 = _to_decimal(_pick(record, "neto gravado iva 21%"))
        iva_21 = _to_decimal(_pick(record, "importe iva 21%"))
        if _same_money(importe_total, total_neto_gravado + total_iva):
            importe_total = importe_total + per_otros_imp_nac

        has_gravado = (
            not _is_zero(neto_105)
            or not _is_zero(iva_105)
            or not _is_zero(neto_21)
            or not _is_zero(iva_21)
            or not _is_zero(total_neto_gravado)
            or not _is_zero(total_iva)
        )
        # Caso mixto (gravado + no gravado): conservar no gravado del CSV.
        # Solo si NO hay gravado, usar todo el total como no gravado.
        if not has_gravado and _is_zero(imp_otros_tributos):
            imp_no_gravado = importe_total

        alic_rows = _build_alicuotas(
            tipo=tipo,
            pv=pv,
            nro_desde=nro_desde,
            neto_105=neto_105,
            iva_105=iva_105,
            neto_21=neto_21,
            iva_21=iva_21,
            has_gravado=has_gravado,
        )
        cbte_lines.append(
            (
                f"{fecha}"
                f"{tipo}"
                f"{pv}"
                f"{nro_desde}"
                f"{nro_hasta}"
                f"{tipo_doc}"
                f"{nro_doc}"
                f"{denominacion}"
                f"{_fmt_amount_15(importe_total)}"
                f"{_fmt_amount_15(imp_no_gravado)}"
                f"{_fmt_amount_15(percep_no_cat)}"
                f"{_fmt_amount_15(imp_exento)}"
                f"{_fmt_amount_15(per_otros_imp_nac)}"
                f"{_fmt_amount_15(per_iibb)}"
                f"{_fmt_amount_15(imp_mun)}"
                f"{_fmt_amount_15(imp_int)}"
                f"{_fmt_moneda(_pick(record, 'moneda original'))}"
                f"{_fmt_tipo_cambio_10(_to_decimal(_pick(record, 'tipo de cambio'), Decimal('1')))}"
                f"{min(len(alic_rows), 9)}"
                f" "
                f"{_fmt_amount_15(imp_otros_tributos)}"
                f"{fecha_vto}"
            )
        )
        alicuotas_lines.extend(alic_rows)

    return cbte_lines, alicuotas_lines


def compare_exact(expected: str, actual: str) -> tuple[bool, str]:
    if expected == actual:
        return True, "OK"
    min_len = min(len(expected), len(actual))
    first_diff = next((i for i in range(min_len) if expected[i] != actual[i]), min_len)
    if first_diff < min_len:
        msg = (
            f"Mismatch en pos {first_diff + 1}: "
            f"esperado='{expected[first_diff]}' generado='{actual[first_diff]}'"
        )
    else:
        msg = "Mismatch por largo"
    msg += f" | len_esperado={len(expected)} len_generado={len(actual)}"
    return False, msg


def generate_from_csv_path(csv_path: Path | str) -> tuple[list[str], list[str]]:
    p = Path(csv_path)
    with p.open("r", encoding="utf-8-sig", newline="") as fh:
        reader = csv.reader(fh, delimiter=";")
        headers = next(reader)
        rows = list(reader)
    return build_iva_simple_txt_lines(headers, rows)


def build_iva_simple_compras_txt_lines(
    headers: list[str], rows: list[list[str | int | float]]
) -> tuple[list[str], list[str]]:
    cbte_lines: list[str] = []
    alicuotas_lines: list[str] = []

    for row in rows:
        record = {_norm(h): (row[i] if i < len(row) else "") for i, h in enumerate(headers)}

        fecha = _to_fecha_yyyymmdd(_pick(record, "fecha de emision"))
        tipo = _zfill_digits(_pick(record, "tipo de comprobante"), 3) or "001"
        pv = _zfill_digits(_pick(record, "punto de venta"), 5)
        nro = _zfill_digits(_pick(record, "numero de comprobante"), 20)
        despacho = " " * 16
        tipo_doc = _zfill_digits(_pick(record, "tipo doc. vendedor", "tipo doc vendedor"), 2) or "80"
        nro_doc = _zfill_digits(_pick(record, "nro. doc. vendedor", "nro doc vendedor"), 20)
        denominacion = _rpad_text(_pick(record, "denominacion vendedor"), 30)

        importe_total = _to_decimal(_pick(record, "importe total"))
        imp_no_gravado = _to_decimal(_pick(record, "importe no gravado"))
        percep_no_cat = _to_decimal(_pick(record, "percepcion a no categorizados"))
        imp_exento = _to_decimal(_pick(record, "importe exento"))
        per_otros_imp_nac = _to_decimal(_pick(record, "importe de per. o pagos a cta. de otros imp. nac."))
        per_iibb = _to_decimal(_pick(record, "importe de percepciones de ingresos brutos"))
        imp_mun = _to_decimal(_pick(record, "importe de impuestos municipales"))
        per_iva = _to_decimal(_pick(record, "importe de percepciones o pagos a cuenta de iva"))
        imp_int = _to_decimal(_pick(record, "importe de impuestos internos"))
        # Libro IVA Digital Compras Ordinarias: estos importes no gravados por otros impuestos
        # no participan en el TXT que subimos a ARCA, aunque sí queden en el CSV.
        imp_otros_tributos = Decimal("0")
        cred_fiscal = _to_decimal(_pick(record, "credito fiscal computable", "total iva"))
        moneda = _fmt_moneda(_pick(record, "moneda original"))
        tipo_cambio = _fmt_tipo_cambio_10(_to_decimal(_pick(record, "tipo de cambio"), Decimal("1")))

        neto_105 = _to_decimal(_pick(record, "neto gravado iva 10,5%"))
        iva_105 = _to_decimal(_pick(record, "importe iva 10,5%"))
        neto_21 = _to_decimal(_pick(record, "neto gravado iva 21%"))
        iva_21 = _to_decimal(_pick(record, "importe iva 21%"))
        importe_total = neto_105 + iva_105 + neto_21 + iva_21

        alic_rows = _build_compras_alicuotas(tipo, pv, nro, tipo_doc, nro_doc, neto_105, iva_105, neto_21, iva_21)
        cantidad_alic = str(min(len(alic_rows), 9))
        codigo_operacion = " "
        cuit_corredor = "0" * 11
        denom_corredor = " " * 30
        iva_comision = Decimal("0")

        cbte_lines.append(
            (
                f"{fecha}"
                f"{tipo}"
                f"{pv}"
                f"{nro}"
                f"{despacho}"
                f"{tipo_doc}"
                f"{nro_doc}"
                f"{denominacion}"
                f"{_fmt_amount_15(importe_total)}"
                f"{_fmt_amount_15(imp_no_gravado)}"
                f"{_fmt_amount_15(percep_no_cat)}"
                f"{_fmt_amount_15(imp_exento)}"
                f"{_fmt_amount_15(per_otros_imp_nac)}"
                f"{_fmt_amount_15(per_iibb)}"
                f"{_fmt_amount_15(imp_mun)}"
                f"{_fmt_amount_15(imp_int)}"
                f"{moneda}"
                f"{tipo_cambio}"
                f"{cantidad_alic}"
                f"{codigo_operacion}"
                f"{_fmt_amount_15(cred_fiscal)}"
                f"{_fmt_amount_15(imp_otros_tributos)}"
                f"{cuit_corredor}"
                f"{denom_corredor}"
                f"{_fmt_amount_15(iva_comision)}"
            )
        )
        alicuotas_lines.extend(alic_rows)

    return cbte_lines, alicuotas_lines


def _build_alicuotas(
    tipo: str,
    pv: str,
    nro_desde: str,
    neto_105: Decimal,
    iva_105: Decimal,
    neto_21: Decimal,
    iva_21: Decimal,
    has_gravado: bool,
) -> list[str]:
    if not has_gravado:
        return [f"{tipo}{pv}{nro_desde}{_fmt_amount_15(Decimal('0'))}0003{_fmt_amount_15(Decimal('0'))}"]

    out: list[str] = []
    if not _is_zero(neto_105) or not _is_zero(iva_105):
        out.append(f"{tipo}{pv}{nro_desde}{_fmt_amount_15(neto_105)}0004{_fmt_amount_15(iva_105)}")
    if not _is_zero(neto_21) or not _is_zero(iva_21):
        out.append(f"{tipo}{pv}{nro_desde}{_fmt_amount_15(neto_21)}0005{_fmt_amount_15(iva_21)}")
    if not out:
        out.append(f"{tipo}{pv}{nro_desde}{_fmt_amount_15(Decimal('0'))}0003{_fmt_amount_15(Decimal('0'))}")
    return out


def _build_compras_alicuotas(
    tipo: str,
    pv: str,
    nro: str,
    tipo_doc: str,
    nro_doc: str,
    neto_105: Decimal,
    iva_105: Decimal,
    neto_21: Decimal,
    iva_21: Decimal,
) -> list[str]:
    out: list[str] = []
    if not _is_zero(neto_105) or not _is_zero(iva_105):
        out.append(f"{tipo}{pv}{nro}{tipo_doc}{nro_doc}{_fmt_amount_15(neto_105)}0004{_fmt_amount_15(iva_105)}")
    if not _is_zero(neto_21) or not _is_zero(iva_21):
        out.append(f"{tipo}{pv}{nro}{tipo_doc}{nro_doc}{_fmt_amount_15(neto_21)}0005{_fmt_amount_15(iva_21)}")
    return out


def _pick(values: dict[str, object], *keys: str) -> object:
    for key in keys:
        v = values.get(_norm(key))
        if v is not None:
            return v
    return ""


def _norm(text: str) -> str:
    s = (text or "").strip().lower()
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


def _to_decimal(value: object, default: Decimal = Decimal("0")) -> Decimal:
    if value is None:
        return default
    if isinstance(value, Decimal):
        return value
    if isinstance(value, (int, float)):
        return Decimal(str(value))
    s = str(value).strip()
    if not s:
        return default
    s = re.sub(r"[^\d,.\-]", "", s)
    if not s:
        return default
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(".", "").replace(",", ".")
    try:
        return Decimal(s)
    except InvalidOperation:
        return default


def _to_fecha_yyyymmdd(value: object, allow_empty: bool = False) -> str:
    s = str(value or "").strip()
    if not s:
        return "00000000" if allow_empty else "00000000"
    m = re.match(r"^(\d{2})/(\d{2})/(\d{4})$", s)
    if m:
        d, mo, y = m.groups()
        return f"{y}{mo}{d}"
    m = re.match(r"^(\d{4})-(\d{2})-(\d{2})$", s)
    if m:
        y, mo, d = m.groups()
        return f"{y}{mo}{d}"
    digits = re.sub(r"\D", "", s)
    if len(digits) == 8:
        return digits
    return "00000000"


def _zfill_digits(value: object, width: int) -> str:
    digits = re.sub(r"\D", "", str(value or ""))
    if len(digits) > width:
        digits = digits[-width:]
    return digits.zfill(width)


def _rpad_text(value: object, width: int) -> str:
    s = str(value or "").strip().upper()
    s = "".join(ch for ch in unicodedata.normalize("NFKD", s) if not unicodedata.combining(ch))
    s = re.sub(r"[^A-Z0-9 .,&/-]", "", s)
    if len(s) > width:
        s = s[:width]
    return s.ljust(width, " ")


def _fmt_amount_15(value: Decimal) -> str:
    cents = int((abs(value) * Decimal("100")).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    if value < 0:
        return f"-{cents:014d}"
    return f"{cents:015d}"


def _fmt_moneda(value: object) -> str:
    s = re.sub(r"[^A-Z]", "", str(value or "").upper())
    if not s:
        s = "PES"
    return s[:3].ljust(3, " ")


def _fmt_tipo_cambio_10(value: Decimal) -> str:
    # Formato IVA Simple: 10 enteros sin separador, 6 decimales implicitos
    scaled = int((abs(value) * Decimal("1000000")).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    return f"{scaled:010d}"


def _same_money(a: Decimal, b: Decimal) -> bool:
    return (a - b).copy_abs() <= Decimal("0.005")


def _is_zero(value: Decimal) -> bool:
    return value.copy_abs() <= Decimal("0.005")
