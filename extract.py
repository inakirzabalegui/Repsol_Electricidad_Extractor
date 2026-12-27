#!/usr/bin/env python3
"""Extractor de facturas de luz de Repsol.

Uso:
    python3 extract.py            # extrae y genera Excel
    python3 extract.py --rename   # además renombra los PDFs originales
"""
from __future__ import annotations

import argparse
import re
import sys
from dataclasses import dataclass
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from bloque_common import (
    _find_first, _find_amount, _all_amounts, _num_es,
    _date_to_yyyymmdd, _periodo_str,
    _meses_anio_from_iso,
    build_unified_filename,
    run_extractor,
)

ROOT = Path(__file__).resolve().parent
INBOUND = ROOT / "Inbound"
XLS_DIR = ROOT / "XLS"

EMPRESA = "repsol"
SERVICIO = "electricidad"
XLSX_NAME = f"facturas_{SERVICIO}.xlsx"

EUR_NUM = r"\d{1,3}(?:\.\d{3})*,\d{2}"
EUR_NUM_FACTURA_PAT = r"\d{10,12}"


def detect(text: str) -> bool:
    t = text[:4000].lower()
    if "repsol" not in t:
        return False
    # Disambiguate from gas: electricity bills have CUPS starting with ES...KR (electric)
    # and use kWh/potencia; gas mentions m3 + hidrocarburos.
    if "hidrocarburos" in t or "factura de gas" in t:
        return False
    return "kwh" in t or "potencia" in t or "tarifa 2.0" in t or "tarifa 3.0" in t


@dataclass
class Invoice:
    archivo_original: str
    nombre_propuesto: str
    n_factura: str
    n_contrato: str
    n_contador: str
    cups: str
    fecha_emision: str
    periodo_facturado: str
    periodo_ini_yyyymmdd: str
    periodo_fin_yyyymmdd: str
    meses: str
    anio: str
    consumo_kwh: float | None
    termino_fijo_eur: float | None
    energia_eur: float | None
    otros_conceptos_eur: float | None
    potencia_contratada: str
    iva_eur: float | None
    impuesto_electrico_eur: float | None
    total_factura_eur: float | None


def _normalize_cups(s: str) -> str:
    s = "ES" + s[2:].replace("O", "0")
    m = re.match(r"^ES(\d+)([A-Z]{2}\d[A-Z])$", s)
    if not m:
        return s
    digits, suffix = m.group(1), m.group(2)
    if len(digits) == 16:
        return s
    if len(digits) == 17 and digits.startswith("00"):
        digits = digits[1:]
    return f"ES{digits}{suffix}"


def _format_potencia(p: str, v: str) -> str:
    p_n = _num_es(p) if "," in p else float(p.replace(".", ""))
    v_n = _num_es(v) if "," in v else float(v.replace(".", ""))
    if abs(p_n - v_n) < 1e-6:
        return f"{p_n:g} kW"
    return f"Punta: {p_n:g} kW / Valle: {v_n:g} kW"


def parse_invoice(text: str, source_filename: str) -> Invoice:
    flat = re.sub(r"[ \t]+", " ", text)

    n_factura = (
        _find_first(rf"N[ºo\*°\?2]\s*(?:de\s*)?factura[^\d]{{0,12}}({EUR_NUM_FACTURA_PAT})", flat)
        or _find_first(rf"Fecha\s*y\s*N[ºo\*°\?2]\s*Factura[^/]*/\s*({EUR_NUM_FACTURA_PAT})", flat)
        or _find_first(rf"\b(610\d{{8}})\b", flat)
    )

    n_contrato = (
        _find_first(rf"N[ºo\*°\?2]\s*(?:de\s*)?Contrato[^\d]{{0,12}}(43\d{{8}})", flat)
        or _find_first(r"\b(43\d{8})\b", flat)
    )

    cups_raw = _find_first(r"CUPS[\s:.\-]{0,4}(ES[O0\d]{16,18}[A-Z]{2}\d[A-Z])", flat)
    cups = _normalize_cups(cups_raw) if cups_raw else None

    n_contador = _find_first(
        r"N[^a-zA-Z0-9\n]?\s*(?:de\s*)?contador[\s\S]{0,300}?\b([D0O]\d{9})\b", flat,
    )
    if n_contador:
        n_contador = re.sub(r"^[DO]", "0", n_contador)

    periodo = ""
    periodo_ini_yyyymmdd = ""
    periodo_fin_yyyymmdd = ""
    meses = ""
    anio = ""
    period_dates: tuple[str, str] | None = None

    m_b = re.search(
        r"Periodo\s+de\s+facturaci[oó]n\s*[:\s]\s*(\d{2}/\d{2}/\d{4})\s*[-–]\s*(\d{2}/\d{2}/\d{4})",
        flat, re.IGNORECASE,
    )
    if m_b:
        ini, fin = m_b.group(1), m_b.group(2)
        period_dates = (ini, fin)
        periodo = _periodo_str(ini, fin)
        periodo_ini_yyyymmdd = _date_to_yyyymmdd(ini)
        periodo_fin_yyyymmdd = _date_to_yyyymmdd(fin)
        meses, anio = _meses_anio_from_iso(ini, fin)

    if not period_dates:
        m_a = re.search(
            r"Periodo\s+de\s+Facturaci[oó]n[^d]*del\s+(\d{2}\.\d{2}\.\d{4})\s+al\s+(\d{2}\.\d{2}\.\d{4})",
            flat, re.IGNORECASE,
        )
        if m_a:
            ini, fin = m_a.group(1), m_a.group(2)
            period_dates = (ini.replace(".", "/"), fin.replace(".", "/"))
            periodo = _periodo_str(*period_dates)
            periodo_ini_yyyymmdd = _date_to_yyyymmdd(period_dates[0])
            periodo_fin_yyyymmdd = _date_to_yyyymmdd(period_dates[1])
            meses, anio = _meses_anio_from_iso(*period_dates)

    fecha_emision = (
        _find_first(r"Fecha\s+de\s+emisi[oó]n\s*[:\s]*(\d{2}/\d{2}/\d{4})", flat)
        or _find_first(r"Fecha\s*y\s*N[ºo\*°\?2]\s*Factura\s*[:\s]*(\d{2}\.\d{2}\.\d{4})", flat)
        or _find_first(r"Fecha\s+de\s+cobro\s*[:\s]*(\d{2}/\d{2}/\d{4})", flat)
    )
    if fecha_emision and "." in fecha_emision:
        fecha_emision = fecha_emision.replace(".", "/")

    consumo_kwh = _find_amount(
        r"Consumo\s+en\s+este\s+periodo\s+([\d\.]+(?:,\d+)?)\s*k[wW]h", flat,
    )
    if consumo_kwh is None:
        m = re.search(
            r"Consumo\s+del\s+periodo[^\n]*?(\d{1,4})\s*k[wW]h\s+(\d{1,4})\s*k[wW]h\s+(\d{1,4})\s*k[wW]h",
            flat, re.IGNORECASE,
        )
        if m:
            consumo_kwh = float(int(m.group(1)) + int(m.group(2)) + int(m.group(3)))
    if consumo_kwh is None:
        partials = re.findall(
            r"Consumo\s+(?:Punta|Llano|Valle)\s+([\d\.]+,\d+)\s*k[wW]h", flat, re.IGNORECASE,
        )
        if len(partials) >= 3:
            consumo_kwh = round(sum(_num_es(p) for p in partials), 2)

    termino_fijo = _find_amount(
        rf"(?:^|\n)\s*(?:[^\n]{{0,4}})?T[eé]rmino\s+fijo\s+({EUR_NUM})\s*€", flat,
    )
    if termino_fijo is None:
        partials = re.findall(
            rf"T[eé]rmino\s+fijo\s+(?:punta|valle)[^\n]*?({EUR_NUM})\s", flat, re.IGNORECASE,
        )
        if len(partials) >= 2:
            termino_fijo = round(_num_es(partials[0]) + _num_es(partials[1]), 2)

    energia = _find_amount(rf"(?:^|\n)\s*(?:[^\n]{{0,4}})?Energ[ií]a\s+({EUR_NUM})\s*€", flat)
    if energia is None:
        partials = re.findall(
            rf"Consumo\s+(?:Punta|Llano|Valle)\s+[\d\.]+(?:,\d+)?\s*k[wW]+h\s*x\s*[\d\.,]+\s*€/k[wW]+h\s+({EUR_NUM})",
            flat, re.IGNORECASE,
        )
        if len(partials) >= 3:
            energia = round(sum(_num_es(p) for p in partials), 2)

    otros = _find_amount(
        rf"(?:^|\n)\s*(?:[^\n]{{0,4}})?Otros\s+conceptos\s+({EUR_NUM})\s*€", flat,
    )
    distribuidora = _find_amount(rf"Conceptos\s+de\s+distribuidora\s+({EUR_NUM})\s*€", flat)
    if otros is not None and distribuidora is not None:
        otros_total: float | None = round(otros + distribuidora, 2)
    elif otros is not None:
        otros_total = otros
    elif distribuidora is not None:
        otros_total = distribuidora
    else:
        equipos = _find_amount(rf"Equipos\s+de\s+medida\s+({EUR_NUM})", flat)
        bono = _find_amount(rf"Financiaci[oó]n\s+Bono\s+Social[^\n]*?({EUR_NUM})\s", flat)
        if equipos is not None and bono is not None:
            otros_total = round(equipos + bono, 2)
        elif equipos is not None:
            otros_total = equipos
        elif bono is not None:
            otros_total = bono
        else:
            otros_total = None

    potencia = ""
    pm = re.search(r"Punta\s*=\s*(\d+(?:[,.]\d+)?)\s*k[wW]", flat)
    pn = re.search(r"Valle\s*=\s*(\d+(?:[,.]\d+)?)\s*k[wW]", flat)
    if pm and pn:
        potencia = _format_potencia(pm.group(1), pn.group(1))
    if not potencia:
        pm2 = re.search(
            r"Potencia\s+contratada\s+(\d+(?:[,.]\d+)?)\s*k[wW]\s+(\d+(?:[,.]\d+)?)\s*k[wW]",
            flat, re.IGNORECASE,
        )
        if pm2:
            potencia = _format_potencia(pm2.group(1), pm2.group(2))

    iva = _find_amount(
        rf"IVA\s*[\(\[]?\s*(?:\d{{1,2}}|Q1|2I|Z1)\s*%[\)\]]?\s*de\s*{EUR_NUM}\s+({EUR_NUM})", flat,
    )
    if iva is None:
        iva = _find_amount(rf"Importe\s+IVA[^\d]{{0,12}}({EUR_NUM})", flat)
    if iva is None:
        m_pct = re.search(
            rf"IVA\s*[\(\[]?\s*(\d{{1,2}})\s*%[\)\]]?\s*de\s*({EUR_NUM})", flat, re.IGNORECASE,
        )
        if m_pct:
            iva = round(int(m_pct.group(1)) / 100 * _num_es(m_pct.group(2)), 2)

    impuesto = _find_amount(
        rf"Impuesto\s+El[eé]ctrico\s+({EUR_NUM})\s*€?\s+{EUR_NUM}\s*x", flat,
    )
    if impuesto is None:
        impuesto = _find_amount(
            rf"Impuesto\s+El[eé]ctrico\s+{EUR_NUM}\s*x\s*[\d\.,]+\s*%\s+({EUR_NUM})", flat,
        )
    if impuesto is None:
        impuestos_total = _find_amount(
            rf"(?:^|\n)\s*(?:[^\n]{{0,4}})?Impuestos\s+({EUR_NUM})\s*€", flat,
        )
        if impuestos_total is not None and iva is not None:
            impuesto = round(impuestos_total - iva, 2)

    total = _find_amount(rf"TOTAL\s+FACTURA[^\d]{{0,8}}({EUR_NUM})\s*€", flat)
    if total is None:
        total = _find_amount(rf"Total\s+factura[^\d]{{0,8}}({EUR_NUM})", flat)

    nombre_propuesto = build_unified_filename(
        "repsol", "electricidad", n_factura,
        period_dates[0] if period_dates else "",
        period_dates[1] if period_dates else "",
    )

    return Invoice(
        archivo_original=source_filename,
        nombre_propuesto=nombre_propuesto,
        n_factura=n_factura or "",
        n_contrato=n_contrato or "",
        n_contador=n_contador or "",
        cups=cups or "",
        fecha_emision=fecha_emision or "",
        periodo_facturado=periodo,
        periodo_ini_yyyymmdd=periodo_ini_yyyymmdd,
        periodo_fin_yyyymmdd=periodo_fin_yyyymmdd,
        meses=meses,
        anio=anio,
        consumo_kwh=consumo_kwh,
        termino_fijo_eur=termino_fijo,
        energia_eur=energia,
        otros_conceptos_eur=otros_total,
        potencia_contratada=potencia,
        iva_eur=iva,
        impuesto_electrico_eur=impuesto,
        total_factura_eur=total,
    )


COLUMNS = [
    ("archivo_original", "Archivo original"),
    ("nombre_propuesto", "Nombre propuesto"),
    ("n_factura", "Nº de factura"),
    ("n_contrato", "Nº Contrato"),
    ("n_contador", "Nº de contador"),
    ("cups", "CUPS"),
    ("fecha_emision", "Fecha de Emisión"),
    ("periodo_facturado", "Periodo facturado"),
    ("meses", "Meses"),
    ("anio", "Año"),
    ("consumo_kwh", "Consumo en este periodo (kWh)"),
    ("termino_fijo_eur", "Término fijo (€)"),
    ("energia_eur", "Energía (€)"),
    ("otros_conceptos_eur", "Otros conceptos (€)"),
    ("potencia_contratada", "Potencia contratada"),
    ("iva_eur", "IVA 21% (€)"),
    ("impuesto_electrico_eur", "Impuesto Eléctrico (€)"),
    ("total_factura_eur", "Total factura (€)"),
]

EUR_FMT = '#,##0.00 "€"'
COLUMN_FORMATS = {
    "consumo_kwh": '#,##0.00 "kWh"',
    "termino_fijo_eur": EUR_FMT,
    "energia_eur": EUR_FMT,
    "otros_conceptos_eur": EUR_FMT,
    "iva_eur": EUR_FMT,
    "impuesto_electrico_eur": EUR_FMT,
    "total_factura_eur": EUR_FMT,
}


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--rename", action="store_true",
                        help="Renombrar los PDFs originales tras generar el Excel")
    args = parser.parse_args()
    sys.exit(run_extractor(INBOUND, XLS_DIR, SERVICIO, parse_invoice, COLUMNS, COLUMN_FORMATS, rename=args.rename))
