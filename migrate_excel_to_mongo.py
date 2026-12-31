"""
migrate_excel_to_mongo.py
=========================

Script **opcional** para importar los datos de la primera versión (el libro
local ``data/Registro_Asistencia_2027.xlsx``) a MongoDB Atlas.

La app ya no usa ese archivo en tiempo de ejecución: la persistencia es
MongoDB y el Excel se genera en memoria al descargar. Este script existe por
si ya tenías un libro con personas y marcas y querés llevarlo a la base.

Uso local (con el venv activado y ``MONGODB_URI`` en ``.env``)::

    python migrate_excel_to_mongo.py
    python migrate_excel_to_mongo.py ruta/al/Libro.xlsx
    MIGRATE_YEAR=2027 python migrate_excel_to_mongo.py

Es idempotente: las personas se reutilizan por nombre (insensible a
mayúsculas) y las asistencias se hacen con upsert, de modo que podés
ejecutarlo más de una vez sin duplicar datos.

Las columnas de fecha del Excel tienen formato ``DD-MMM`` (sin año, p. ej.
``05-Ene``); por eso se asumen del año ``MIGRATE_YEAR`` (2027 por defecto).
"""

from __future__ import annotations

import os
import re
import sys
from datetime import date
from pathlib import Path

from openpyxl import load_workbook

import db
from excel_service import CHECK_MARK, MONTH_ABBR, SHEET_NAME, TOTAL_HEADER

BASE_DIR = Path(__file__).resolve().parent
DEFAULT_XLSX = BASE_DIR / "data" / "Registro_Asistencia_2027.xlsx"
YEAR = int(os.getenv("MIGRATE_YEAR", "2027"))

_MES_A_NUM = {abbr: i + 1 for i, abbr in enumerate(MONTH_ABBR)}


def _parse_fecha(texto: str) -> str | None:
    """Convierte un encabezado DD-MMM (o AAAA-MM-DD) a ISO."""
    texto = str(texto).strip()
    if not texto or texto.casefold() == TOTAL_HEADER.casefold():
        return None

    # Ya viene como ISO.
    m = re.fullmatch(r"(\d{4})-(\d{2})-(\d{2})", texto)
    if m:
        return texto

    # Formato DD-MMM (ej. 05-Ene).
    m = re.fullmatch(r"(\d{1,2})-([A-Za-zÁÉÍÓÚáéíóú]{3})\.?", texto)
    if not m:
        print(f"  · encabezado de fecha no reconocido, se omite: {texto!r}")
        return None

    dia = int(m.group(1))
    mes_texto = m.group(2)[:3].capitalize()
    mes = _MES_A_NUM.get(mes_texto)
    if mes is None:
        # Intento con la abreviatura en minúsculas por si hay variantes.
        for abbr, num in _MES_A_NUM.items():
            if abbr.casefold() == mes_texto.casefold():
                mes = num
                break
    if mes is None:
        print(f"  · mes no reconocido en {texto!r}, se omite.")
        return None

    return date(YEAR, mes, dia).isoformat()


def _obtener_o_crear_persona(nombre: str) -> str:
    """Devuelve el id (hex) de la persona; la crea si no existe."""
    limpio = " ".join(str(nombre).split())
    col = db.get_db()[db.PERSONAS]

    existente = col.find_one(
        {"nombre": {"$regex": "^" + re.escape(limpio) + "$", "$options": "i"}},
        {"_id": 1},
    )
    if existente is not None:
        return str(existente["_id"])

    persona = db.crear_persona(limpio)
    return str(persona["_id"])


def migrar(ruta_xlsx: Path) -> None:
    if not ruta_xlsx.exists():
        raise SystemExit(
            f"No se encontró el libro: {ruta_xlsx}\n"
            "Pasá la ruta como argumento o copiá el archivo a "
            "data/Registro_Asistencia_2027.xlsx."
        )

    print(f"Abriendo {ruta_xlsx} ...")
    wb = load_workbook(ruta_xlsx, data_only=False)
    ws = wb[SHEET_NAME] if SHEET_NAME in wb.sheetnames else wb.active

    # Mapeo columna -> fecha ISO a partir de la fila de encabezados.
    col_fecha: dict[int, str] = {}
    for col in range(2, ws.max_column + 1):
        valor = ws.cell(row=1, column=col).value
        if valor is None:
            continue
        iso = _parse_fecha(str(valor))
        if iso:
            col_fecha[col] = iso

    print(f"Columnas de fecha detectadas: {len(col_fecha)}")

    personas = 0
    asistencias = 0

    for fila in range(2, ws.max_row + 1):
        nombre = ws.cell(row=fila, column=1).value
        if nombre is None or not str(nombre).strip():
            continue

        persona_id = _obtener_o_crear_persona(str(nombre))
        personas += 1

        for col, iso in col_fecha.items():
            valor = ws.cell(row=fila, column=col).value
            if valor is not None and str(valor).strip() == CHECK_MARK:
                db.upsert_asistencia(persona_id, iso, True)
                asistencias += 1

    print(
        f"✅ Migración completada: {personas} personas procesadas y "
        f"{asistencias} asistencias con ✔ importadas."
    )
    print("   (Las personas existentes se reutilizaron y las marcas se "
          "actualizaron con upsert.)")


if __name__ == "__main__":
    ruta = Path(sys.argv[1]) if len(sys.argv) > 1 else DEFAULT_XLSX
    # Verifica conexión / índices antes de empezar.
    db.init_db()
    migrar(ruta)
