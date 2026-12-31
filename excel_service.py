"""
excel_service.py
=================

Generación del libro Excel en formato matriz (Nombres x Fechas) a partir de
los datos que viven en MongoDB.

A diferencia de la primera versión, este módulo **no lee ni escribe ningún
archivo local**: construye el ``.xlsx`` completamente en memoria
(``io.BytesIO``) para que el endpoint de descarga de FastAPI lo transmita.

Mantiene el formato acordado:
- Hoja ``Asistencia``.
- Fila 1: ``Nombres``, fechas ``DD-MMM`` (ej. ``05-Ene``) y ``Total``.
- ``✔`` verde y centrado para las presencias; celda vacía para ausencias.
- Total con fórmula ``COUNTIF``.
- Encabezado azul ``#1F4E78`` con letra blanca negrita, primera columna
  negrita, paneles inmovilizados en ``B2`` y filas intercaladas grises.

También contiene los utilidades de fechas en español que comparte la API.
"""

from __future__ import annotations

from datetime import date, datetime
from io import BytesIO
from typing import Any, Iterable

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# Constantes de formato
# ---------------------------------------------------------------------------

SHEET_NAME = "Asistencia"
NAME_HEADER = "Nombres"
TOTAL_HEADER = "Total"
CHECK_MARK = "✔"

# Abreviaturas de meses en español (formato DD-MMM, ej. 05-Ene).
MONTH_ABBR = (
    "Ene", "Feb", "Mar", "Abr", "May", "Jun",
    "Jul", "Ago", "Sep", "Oct", "Nov", "Dic",
)

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(bold=True, color="FFFFFF")
HEADER_ALIGN = Alignment(horizontal="center", vertical="center")

NAME_FONT = Font(bold=True, color="1F1F1F")
NAME_ALIGN = Alignment(horizontal="left", vertical="center", indent=1)

CHECK_FONT = Font(bold=True, color="00B050")
CHECK_ALIGN = Alignment(horizontal="center", vertical="center")

TOTAL_FONT = Font(bold=True, color="1F4E78")

ZEBRA_FILL = PatternFill("solid", fgColor="F2F2F2")
WHITE_FILL = PatternFill("solid", fgColor="FFFFFF")

_THIN_SIDE = Side(style="thin", color="D9D9D9")
CELL_BORDER = Border(
    left=_THIN_SIDE, right=_THIN_SIDE, top=_THIN_SIDE, bottom=_THIN_SIDE
)

NAME_COLUMN_WIDTH = 30
DATE_COLUMN_WIDTH = 11
TOTAL_COLUMN_WIDTH = 10


# ---------------------------------------------------------------------------
# Fechas
# ---------------------------------------------------------------------------

class InvalidDateError(ValueError):
    """La fecha recibida no tiene el formato esperado."""


def parse_iso_date(value: str | date | datetime | None) -> date:
    """Convierte un string ``AAAA-MM-DD`` (o date/datetime) a ``date``.

    Si el valor es vacío o ``None`` se usa la fecha de hoy.
    """
    if value is None or value == "":
        return date.today()
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    try:
        return datetime.strptime(str(value).strip(), "%Y-%m-%d").date()
    except ValueError as exc:
        raise InvalidDateError(
            f"Fecha inválida: {value!r}. Usá el formato AAAA-MM-DD."
        ) from exc


def format_date_label(value: date) -> str:
    """Etiqueta de columna, ej. ``05-Ene``."""
    return f"{value.day:02d}-{MONTH_ABBR[value.month - 1]}"


def date_label_from_iso(fecha_iso: str) -> str:
    """Atajo: ISO -> etiqueta DD-MMM."""
    return format_date_label(parse_iso_date(fecha_iso))


# ---------------------------------------------------------------------------
# Estilos de celdas
# ---------------------------------------------------------------------------

def _row_is_zebra(excel_row: int) -> bool:
    """La primera persona (fila 2) va blanca; la fila 3 gris, etc."""
    return (excel_row - 2) % 2 == 1


def _style_header(cell: Any) -> None:
    cell.fill = HEADER_FILL
    cell.font = HEADER_FONT
    cell.alignment = HEADER_ALIGN
    cell.border = CELL_BORDER


def _style_name(cell: Any, zebra: bool) -> None:
    cell.font = NAME_FONT
    cell.alignment = NAME_ALIGN
    cell.border = CELL_BORDER
    cell.fill = ZEBRA_FILL if zebra else WHITE_FILL


def _style_date(cell: Any, zebra: bool, present: bool) -> None:
    cell.border = CELL_BORDER
    cell.alignment = CHECK_ALIGN
    cell.fill = ZEBRA_FILL if zebra else WHITE_FILL
    cell.font = CHECK_FONT if present else Font(color="1F1F1F")


def _style_total(cell: Any, zebra: bool) -> None:
    cell.font = TOTAL_FONT
    cell.alignment = CHECK_ALIGN
    cell.border = CELL_BORDER
    cell.fill = ZEBRA_FILL if zebra else WHITE_FILL


# ---------------------------------------------------------------------------
# Construcción de la matriz en memoria
# ---------------------------------------------------------------------------

def construir_libro(
    personas: Iterable[tuple[str, str]],
    fechas_iso: list[str],
    presentes_por_fecha: dict[str, set[str]],
) -> BytesIO:
    """Construye el ``.xlsx`` de la matriz y lo devuelve en un ``BytesIO``.

    Parámetros
    ----------
    personas:
        Iterable de tuplas ``(persona_id, nombre)`` ya ordenadas como deben
        aparecer las filas.
    fechas_iso:
        Lista de fechas ``AAAA-MM-DD`` ordenadas (una columna por fecha).
    presentes_por_fecha:
        Mapa ``fecha_iso -> set(persona_id)`` con las presencias.
    """
    personas = list(personas)
    fechas_iso = list(fechas_iso)

    wb = Workbook()
    ws = wb.active
    ws.title = SHEET_NAME

    total_col = 2 + len(fechas_iso)

    # --- Encabezados -------------------------------------------------------
    ws.cell(row=1, column=1, value=NAME_HEADER)
    for indice, fecha_iso in enumerate(fechas_iso):
        columna = 2 + indice
        ws.cell(row=1, column=columna, value=date_label_from_iso(fecha_iso))
    ws.cell(row=1, column=total_col, value=TOTAL_HEADER)

    for columna in range(1, total_col + 1):
        _style_header(ws.cell(row=1, column=columna))

    # --- Anchos de columna -------------------------------------------------
    ws.column_dimensions["A"].width = NAME_COLUMN_WIDTH
    for indice in range(len(fechas_iso)):
        letra = get_column_letter(2 + indice)
        ws.column_dimensions[letra].width = DATE_COLUMN_WIDTH
    ws.column_dimensions[get_column_letter(total_col)].width = TOTAL_COLUMN_WIDTH

    # --- Filas de personas -------------------------------------------------
    for fila, (persona_id, nombre) in enumerate(personas, start=2):
        zebra = _row_is_zebra(fila)

        nombre_cell = ws.cell(row=fila, column=1, value=nombre)
        _style_name(nombre_cell, zebra)

        for indice, fecha_iso in enumerate(fechas_iso):
            columna = 2 + indice
            presente = persona_id in presentes_por_fecha.get(fecha_iso, set())
            cell = ws.cell(
                row=fila,
                column=columna,
                value=CHECK_MARK if presente else None,
            )
            _style_date(cell, zebra, presente)

        total_cell = ws.cell(row=fila, column=total_col)
        if fechas_iso:
            ultima_fecha_letra = get_column_letter(total_col - 1)
            total_cell.value = (
                f'=COUNTIF(B{fila}:{ultima_fecha_letra}{fila},"{CHECK_MARK}")'
            )
        else:
            total_cell.value = 0
        _style_total(total_cell, zebra)

    # --- Vista -------------------------------------------------------------
    ws.freeze_panes = "B2"
    ws.sheet_view.showGridLines = False

    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer
