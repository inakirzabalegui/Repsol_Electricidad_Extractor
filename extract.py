#!/usr/bin/env python3
"""Extractor de facturas de luz de Repsol.

Lee PDFs de Inbound/, extrae los campos de cada factura (con OCR si el PDF es
escaneado) y vuelca el resultado a XLS/facturas_repsol_electricidad.xlsx.

Uso:
    python3 extract.py            # extrae y genera Excel
    python3 extract.py --rename   # además renombra los PDFs originales
"""
from __future__ import annotations

import argparse
import re
import subprocess
import sys
import tempfile
from dataclasses import dataclass
from pathlib import Path

import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment

ROOT = Path(__file__).resolve().parent
INBOUND = ROOT / "Inbound"
XLS_DIR = ROOT / "XLS"
OUTPUT_XLSX = XLS_DIR / "facturas_repsol_electricidad.xlsx"

MES_NOMBRE = {
    1: "Enero", 2: "Febrero", 3: "Marzo", 4: "Abril", 5: "Mayo", 6: "Junio",
    7: "Julio", 8: "Agosto", 9: "Septiembre", 10: "Octubre",
    11: "Noviembre", 12: "Diciembre",
}


# ---------- text extraction ----------

def extract_text(pdf_path: Path) -> str:
    """Return the concatenated text of every page; OCR per page if needed."""
    chunks: list[str] = []
    with pdfplumber.open(pdf_path) as pdf:
        n_pages = len(pdf.pages)
        for i, page in enumerate(pdf.pages):
            txt = page.extract_text() or ""
            if not txt.strip():
                txt = ocr_page(pdf_path, i + 1)
            chunks.append(txt)
    return "\n".join(chunks)


def ocr_page(pdf_path: Path, page_num: int) -> str:
    with tempfile.TemporaryDirectory(dir=str(ROOT)) as tmpdir:
        prefix = Path(tmpdir) / "page"
        subprocess.run(
            ["pdftoppm", "-r", "300", "-f", str(page_num), "-l", str(page_num),
             "-png", str(pdf_path), str(prefix)],
            check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
        )
        pngs = sorted(Path(tmpdir).glob("page-*.png"))
        if not pngs:
            return ""
        out_base = Path(tmpdir) / "out"
        subprocess.run(
            ["tesseract", str(pngs[0]), str(out_base), "-l", "spa"],
            check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
        )
        return out_base.with_suffix(".txt").read_text(encoding="utf-8")


# ---------- parsing helpers ----------

def _num_es(s: str) -> float:
    """'1.234,56' -> 1234.56; tolera punto-mil y coma decimal."""
    s = s.replace(".", "").replace(",", ".")
    return float(s)


def _find_first(pattern: str, text: str) -> str | None:
    m = re.search(pattern, text, re.IGNORECASE)
    return m.group(1).strip() if m else None


def _find_amount(pattern: str, text: str) -> float | None:
    m = re.search(pattern, text, re.IGNORECASE)
    return _num_es(m.group(1)) if m else None


def _all_amounts(pattern: str, text: str) -> list[float]:
    return [_num_es(g) for g in re.findall(pattern, text, re.IGNORECASE)]


# Tesseract a veces:
# - convierte 'º' o '°' en '?' (N° -> N?)
# - confunde 'O' con '0' dentro del CUPS (ES0021... -> ESO021...)
# - convierte '21' en 'Q1' o '01' dentro de "(21 %)"
# - lee '0' como 'D' al inicio del número de contador
# Las regex absorben estas variantes con clases tolerantes.
EUR_NUM = r"\d{1,3}(?:\.\d{3})*,\d{2}"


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

    cups_raw = _find_first(
        r"CUPS[\s:.\-]{0,4}(ES[O0\d]{16,18}[A-Z]{2}\d[A-Z])",
        flat,
    )
    cups = _normalize_cups(cups_raw) if cups_raw else None

    # En Layout A está en la misma línea ("N* de contador: 0060020221") pero en
    # Layout B la etiqueta y el valor caen en filas distintas de un bloque
    # multicolumna ("Nº de contador  Nº contrato de acceso  Referencia:…\n
    # 0060020221  131561133  Identificación:…"), así que dejamos un gap amplio
    # con [\s\S] (= '.' permitiendo saltos) y exigimos exactamente 10 dígitos.
    # OCR del marcador 'º' es muy variable: lo lee como '*', 'º', '°', '?',
    # '2', '"', '\'' o `'`. Aceptamos cualquier no-alfanumérico de un carácter.
    n_contador = (
        _find_first(
            r"N[^a-zA-Z0-9\n]?\s*(?:de\s*)?contador[\s\S]{0,300}?\b([D0O]\d{9})\b",
            flat,
        )
    )
    if n_contador:
        n_contador = re.sub(r"^[DO]", "0", n_contador)

    # ---------- periodo facturado ----------
    periodo = ""
    meses = ""
    anio = ""
    period_dates: tuple[str, str] | None = None

    # Layout B: "Periodo de facturación 04/06/2025 - 06/07/2025"
    m_b = re.search(
        r"Periodo\s+de\s+facturaci[oó]n\s*[:\s]\s*(\d{2}/\d{2}/\d{4})\s*[-–]\s*(\d{2}/\d{2}/\d{4})",
        flat, re.IGNORECASE,
    )
    if m_b:
        ini, fin = m_b.group(1), m_b.group(2)
        period_dates = (ini, fin)
        periodo = f"{ini} - {fin}"
        meses, anio = _meses_anio_from_iso(ini, fin)

    # Layout A: "Periodo de Facturación: del 07.01.2025 al 13.02.2025"
    if not period_dates:
        m_a = re.search(
            r"Periodo\s+de\s+Facturaci[oó]n[^d]*del\s+(\d{2}\.\d{2}\.\d{4})\s+al\s+(\d{2}\.\d{2}\.\d{4})",
            flat, re.IGNORECASE,
        )
        if m_a:
            ini, fin = m_a.group(1), m_a.group(2)
            period_dates = (ini.replace(".", "/"), fin.replace(".", "/"))
            periodo = f"{period_dates[0]} - {period_dates[1]}"
            meses, anio = _meses_anio_from_iso(*period_dates)

    # ---------- fecha de emisión ----------
    # Layout B reciente trae explícitamente "Fecha de emisión".
    # Layout B antiguo (junio/agosto 25) sólo trae "Fecha de cobro" — la usamos
    # como fallback porque la emisión es típicamente 1 día antes del cobro.
    # Layout A trae "Fecha y N* Factura: DD.MM.YYYY / ...".
    fecha_emision = (
        _find_first(r"Fecha\s+de\s+emisi[oó]n\s*[:\s]*(\d{2}/\d{2}/\d{4})", flat)
        or _find_first(
            r"Fecha\s*y\s*N[ºo\*°\?2]\s*Factura\s*[:\s]*(\d{2}\.\d{2}\.\d{4})", flat,
        )
        or _find_first(r"Fecha\s+de\s+cobro\s*[:\s]*(\d{2}/\d{2}/\d{4})", flat)
    )
    if fecha_emision and "." in fecha_emision:
        fecha_emision = fecha_emision.replace(".", "/")

    # ---------- consumo en kWh ----------
    consumo_kwh = _find_amount(
        r"Consumo\s+en\s+este\s+periodo\s+([\d\.]+(?:,\d+)?)\s*k[wW]h",
        flat,
    )
    if consumo_kwh is None:
        # Layout A: línea "Consumo del periodo (Real) hasta DD.MM.YYYY  P kWh  L kWh  V kWh"
        m = re.search(
            r"Consumo\s+del\s+periodo[^\n]*?(\d{1,4})\s*k[wW]h\s+(\d{1,4})\s*k[wW]h\s+(\d{1,4})\s*k[wW]h",
            flat, re.IGNORECASE,
        )
        if m:
            consumo_kwh = float(int(m.group(1)) + int(m.group(2)) + int(m.group(3)))

    if consumo_kwh is None:
        # Fallback: sumar las tres líneas Consumo Punta/Llano/Valle del bloque cálculos
        partials = re.findall(
            r"Consumo\s+(?:Punta|Llano|Valle)\s+([\d\.]+,\d+)\s*k[wW]h",
            flat, re.IGNORECASE,
        )
        if len(partials) >= 3:
            consumo_kwh = round(sum(_num_es(p) for p in partials), 2)

    # ---------- término fijo ----------
    termino_fijo = _find_amount(
        rf"(?:^|\n)\s*(?:[^\n]{{0,4}})?T[eé]rmino\s+fijo\s+({EUR_NUM})\s*€",
        flat,
    )
    if termino_fijo is None:
        # Layout A: sumar punta + valle
        partials = re.findall(
            rf"T[eé]rmino\s+fijo\s+(?:punta|valle)[^\n]*?({EUR_NUM})\s",
            flat, re.IGNORECASE,
        )
        if len(partials) >= 2:
            termino_fijo = round(_num_es(partials[0]) + _num_es(partials[1]), 2)

    # ---------- energía ----------
    energia = _find_amount(
        rf"(?:^|\n)\s*(?:[^\n]{{0,4}})?Energ[ií]a\s+({EUR_NUM})\s*€",
        flat,
    )
    if energia is None:
        # Layout A: sumar Punta + Llano + Valle. Las líneas pueden ser
        # "Consumo Punta 157 kwh x 0,17238 €/kwh 27,06" (sin decimales en kWh).
        # OCR a veces duplica letras dentro de 'kWh' ('kwWh', 'kKWh'); usamos
        # `[wW]+` para tolerar la doble.
        partials = re.findall(
            rf"Consumo\s+(?:Punta|Llano|Valle)\s+[\d\.]+(?:,\d+)?\s*k[wW]+h\s*x\s*[\d\.,]+\s*€/k[wW]+h\s+({EUR_NUM})",
            flat, re.IGNORECASE,
        )
        if len(partials) >= 3:
            energia = round(sum(_num_es(p) for p in partials), 2)

    # ---------- otros conceptos ----------
    # Layout B (nuevo): "Otros conceptos X,XX €"  — y a veces además
    # "Conceptos de distribuidora Y,YY €" como bloque separado.
    otros = _find_amount(
        rf"(?:^|\n)\s*(?:[^\n]{{0,4}})?Otros\s+conceptos\s+({EUR_NUM})\s*€",
        flat,
    )
    distribuidora = _find_amount(
        rf"Conceptos\s+de\s+distribuidora\s+({EUR_NUM})\s*€",
        flat,
    )
    if otros is not None and distribuidora is not None:
        otros_total = round(otros + distribuidora, 2)
    elif otros is not None:
        otros_total = otros
    elif distribuidora is not None:
        otros_total = distribuidora
    else:
        # Layout A: Equipos de medida + Financiación Bono Social
        equipos = _find_amount(
            rf"Equipos\s+de\s+medida\s+({EUR_NUM})", flat,
        )
        bono = _find_amount(
            rf"Financiaci[oó]n\s+Bono\s+Social[^\n]*?({EUR_NUM})\s",
            flat,
        )
        if equipos is not None and bono is not None:
            otros_total = round(equipos + bono, 2)
        elif equipos is not None:
            otros_total = equipos
        elif bono is not None:
            otros_total = bono
        else:
            otros_total = None

    # ---------- potencia contratada ----------
    # Layout A: "Potencias Contratadas: Punta=5kW; Valle=5kw"
    # Layout B: "Potencia contratada 5kW 5kW"
    potencia = ""
    m = re.search(r"Punta\s*=\s*(\d+(?:[,.]\d+)?)\s*k[wW]", flat)
    n = re.search(r"Valle\s*=\s*(\d+(?:[,.]\d+)?)\s*k[wW]", flat)
    if m and n:
        potencia = _format_potencia(m.group(1), n.group(1))
    if not potencia:
        m = re.search(
            r"Potencia\s+contratada\s+(\d+(?:[,.]\d+)?)\s*k[wW]\s+(\d+(?:[,.]\d+)?)\s*k[wW]",
            flat, re.IGNORECASE,
        )
        if m:
            potencia = _format_potencia(m.group(1), m.group(2))

    # ---------- IVA (21% o 10%) ----------
    # Repsol aplica 21% por defecto, pero ha habido periodos con 10% por
    # rebajas regulatorias del Gobierno; aceptamos cualquier porcentaje.
    # OCR del paréntesis/porcentaje muy variable: (21 %), [21 %), (Q1 %), (10 %)…
    iva = _find_amount(
        rf"IVA\s*[\(\[]?\s*(?:\d{{1,2}}|Q1|2I|Z1)\s*%[\)\]]?\s*de\s*{EUR_NUM}\s+({EUR_NUM})",
        flat,
    )
    if iva is None:
        iva = _find_amount(
            rf"Importe\s+IVA[^\d]{{0,12}}({EUR_NUM})",
            flat,
        )
    if iva is None:
        # Fallback: en facturas con desglose en columnas reflowed (MARZO 26),
        # la cifra de IVA está separada del label, pero "(X %) de YYY,YY" sí
        # aparece junto. Calculamos IVA = pct × base.
        m_pct = re.search(
            rf"IVA\s*[\(\[]?\s*(\d{{1,2}})\s*%[\)\]]?\s*de\s*({EUR_NUM})",
            flat, re.IGNORECASE,
        )
        if m_pct:
            iva = round(int(m_pct.group(1)) / 100 * _num_es(m_pct.group(2)), 2)

    # ---------- impuesto eléctrico ----------
    # Layout B: "Impuesto Eléctrico 2,47€ 48,38 x 5,11269632%"
    impuesto = _find_amount(
        rf"Impuesto\s+El[eé]ctrico\s+({EUR_NUM})\s*€?\s+{EUR_NUM}\s*x",
        flat,
    )
    if impuesto is None:
        # Layout A: "Impuesto Eléctrico 224,99 x 5,11269632% 11,50"
        impuesto = _find_amount(
            rf"Impuesto\s+El[eé]ctrico\s+{EUR_NUM}\s*x\s*[\d\.,]+\s*%\s+({EUR_NUM})",
            flat,
        )
    if impuesto is None:
        # Fallback (column-reflow OCR): IE = total Impuestos − IVA.
        impuestos_total = _find_amount(
            rf"(?:^|\n)\s*(?:[^\n]{{0,4}})?Impuestos\s+({EUR_NUM})\s*€",
            flat,
        )
        if impuestos_total is not None and iva is not None:
            impuesto = round(impuestos_total - iva, 2)

    # ---------- total factura ----------
    total = _find_amount(
        rf"TOTAL\s+FACTURA[^\d]{{0,8}}({EUR_NUM})\s*€",
        flat,
    )
    if total is None:
        total = _find_amount(
            rf"Total\s+factura[^\d]{{0,8}}({EUR_NUM})",
            flat,
        )

    nombre_propuesto = _build_filename(n_factura, period_dates)

    return Invoice(
        archivo_original=source_filename,
        nombre_propuesto=nombre_propuesto,
        n_factura=n_factura or "",
        n_contrato=n_contrato or "",
        n_contador=n_contador or "",
        cups=cups or "",
        fecha_emision=fecha_emision or "",
        periodo_facturado=periodo,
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


# El número de factura observado en todas las muestras tiene 11 dígitos y
# empieza por '610', pero dejamos el ancla flexible para soportar futuros
# formatos.
EUR_NUM_FACTURA_PAT = r"\d{10,12}"


def _normalize_cups(s: str) -> str:
    """Normaliza el CUPS aplicando heurísticas para errores OCR típicos.

    El CUPS español tiene 22 chars: ES + 16 dígitos + 2 letras + 1 dígito + 1 letra.
    OCR confunde el primer '0' con 'O', y a veces inserta un '0' duplicado, así
    que recibimos cosas como 'ESO0021…KR1F' (23 chars) que hay que rebajar a 22.
    """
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


def _meses_anio_from_iso(ini: str, fin: str) -> tuple[str, str]:
    """('07/01/2025', '13/02/2025') -> ('Enero-Febrero', '2025')."""
    sep = "/" if "/" in ini else "."
    d_i, m_i, y_i = ini.split(sep)
    d_f, m_f, y_f = fin.split(sep)
    nm_i = MES_NOMBRE[int(m_i)]
    nm_f = MES_NOMBRE[int(m_f)]
    meses = nm_i if nm_i == nm_f else f"{nm_i}-{nm_f}"
    anio = y_i if y_i == y_f else f"{y_i}-{y_f}"
    return meses, anio


def _build_filename(
    n_factura: str | None, period_dates: tuple[str, str] | None,
) -> str:
    if not (n_factura and period_dates):
        return ""
    ini, fin = period_dates
    ini_clean = ini.replace("/", "").replace(".", "")
    fin_clean = fin.replace("/", "").replace(".", "")
    return f"Factura_Luz_Bloque_{n_factura}_{ini_clean}-{fin_clean}.pdf"


# ---------- excel ----------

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


def write_excel(invoices: list[Invoice], out_path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Facturas"

    headers = [label for _, label in COLUMNS]
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")

    eur_fields = {
        "termino_fijo_eur", "energia_eur", "otros_conceptos_eur",
        "iva_eur", "impuesto_electrico_eur", "total_factura_eur",
    }

    for inv in sorted(invoices, key=lambda i: (i.anio, i.fecha_emision)):
        row = [getattr(inv, key) for key, _ in COLUMNS]
        ws.append(row)

    for col_idx, (key, _) in enumerate(COLUMNS, start=1):
        if key in eur_fields:
            for row_idx in range(2, ws.max_row + 1):
                ws.cell(row=row_idx, column=col_idx).number_format = '#,##0.00 "€"'
        if key == "consumo_kwh":
            for row_idx in range(2, ws.max_row + 1):
                ws.cell(row=row_idx, column=col_idx).number_format = '#,##0.00 "kWh"'

    for col_idx, (_, label) in enumerate(COLUMNS, start=1):
        max_len = len(label)
        for row_idx in range(2, ws.max_row + 1):
            v = ws.cell(row=row_idx, column=col_idx).value
            if v is not None:
                max_len = max(max_len, len(str(v)))
        ws.column_dimensions[
            ws.cell(row=1, column=col_idx).column_letter
        ].width = min(max_len + 2, 50)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


# ---------- main ----------

def main(rename: bool) -> int:
    pdfs = sorted(p for p in INBOUND.glob("*.pdf"))
    if not pdfs:
        print(f"No se encontraron PDFs en {INBOUND}", file=sys.stderr)
        return 1

    invoices: list[Invoice] = []
    for pdf in pdfs:
        print(f"Procesando: {pdf.name}")
        try:
            text = extract_text(pdf)
            inv = parse_invoice(text, pdf.name)
            invoices.append(inv)
            missing = [
                label for key, label in COLUMNS
                if getattr(inv, key) in (None, "")
            ]
            if missing:
                print(f"  ⚠️  Campos vacíos: {', '.join(missing)}")
        except Exception as e:
            print(f"  ❌ Error procesando {pdf.name}: {e}", file=sys.stderr)

    write_excel(invoices, OUTPUT_XLSX)
    print(f"\nExcel generado: {OUTPUT_XLSX} ({len(invoices)} facturas)")

    if rename:
        rename_pdfs(invoices)

    return 0


def rename_pdfs(invoices: list[Invoice]) -> None:
    print("\nRenombrando PDFs originales...")
    for inv in invoices:
        if not inv.nombre_propuesto:
            print(f"  ⚠️  {inv.archivo_original}: no se pudo construir nombre, se omite")
            continue
        src = INBOUND / inv.archivo_original
        dst = INBOUND / inv.nombre_propuesto
        if src == dst:
            continue
        if dst.exists():
            print(f"  ⚠️  Destino ya existe, se omite: {dst.name}")
            continue
        src.rename(dst)
        print(f"  {inv.archivo_original}  ->  {inv.nombre_propuesto}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--rename", action="store_true",
                        help="Renombrar los PDFs originales tras generar el Excel")
    args = parser.parse_args()
    sys.exit(main(rename=args.rename))
