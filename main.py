"""
main.py
=======

Aplicación web local / serverless de Registro de Asistencia 2027.

- Expone la API JSON que consume el frontend vanilla (``static/index.html``).
- Persiste en MongoDB Atlas a través de :mod:`db`.
- Genera el Excel de descarga en memoria con :mod:`excel_service`.
- Sirve el propio frontend en la ruta ``/``.

Para desarrollo local:

    uvicorn main:app --reload

o:

    python main.py

Variables de entorno (ver ``.env.example``):
    MONGODB_URI   Cadena de conexión de MongoDB Atlas.
"""

from __future__ import annotations

from contextlib import asynccontextmanager
from pathlib import Path
from typing import Any

from fastapi import FastAPI
from fastapi.responses import FileResponse, JSONResponse, StreamingResponse
from pydantic import BaseModel, Field
from pymongo.errors import PyMongoError

import db
import excel_service as excel

BASE_DIR = Path(__file__).resolve().parent
STATIC_DIR = BASE_DIR / "static"
INDEX_FILE = STATIC_DIR / "index.html"

XLSX_MEDIA_TYPE = (
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)
XLSX_FILENAME = "Registro_Asistencia_2027.xlsx"


# ---------------------------------------------------------------------------
# Ciclo de vida
# ---------------------------------------------------------------------------

@asynccontextmanager
async def lifespan(app: FastAPI):
    # Los índices se crean de forma idempotente. Si Mongo no está disponible
    # (por ejemplo, falta MONGODB_URI en el primer arranque), no impedimos
    # servir el frontend: la API devolverá un error claro en cada petición.
    try:
        db.init_db()
    except Exception as exc:  # noqa: BLE001 - queremos registrar cualquier causa
        print(f"[startup] No se pudo inicializar MongoDB: {exc}")
    yield


app = FastAPI(
    title="Registro de Asistencia 2027",
    description=(
        "App simple para registrar asistencia a reuniones, con datos en "
        "MongoDB Atlas y exportación a Excel."
    ),
    version="2.0.0",
    lifespan=lifespan,
)


# ---------------------------------------------------------------------------
# Modelos de entrada
# ---------------------------------------------------------------------------

class AttendancePayload(BaseModel):
    persona_id: str = Field(..., min_length=1)
    date: str | None = Field(None, description="Fecha AAAA-MM-DD (por defecto hoy).")
    present: bool = True


class PersonPayload(BaseModel):
    name: str = Field(..., min_length=1, max_length=120)
    date: str | None = Field(None, description="Fecha AAAA-MM-DD (por defecto hoy).")
    present: bool = Field(True, description="Si queda marcada presente al crearla.")


# ---------------------------------------------------------------------------
# Manejadores de errores -> mensajes legibles para el frontend
# ---------------------------------------------------------------------------

@app.exception_handler(excel.InvalidDateError)
async def handle_fecha_invalida(_request, exc: Exception) -> JSONResponse:
    return JSONResponse(status_code=400, content={"detail": str(exc)})


@app.exception_handler(db.NombreInvalido)
async def handle_nombre_invalido(_request, exc: Exception) -> JSONResponse:
    return JSONResponse(status_code=400, content={"detail": str(exc)})


@app.exception_handler(db.PersonaNoEncontrada)
async def handle_persona_no_encontrada(_request, exc: Exception) -> JSONResponse:
    return JSONResponse(status_code=404, content={"detail": str(exc)})


@app.exception_handler(db.PersonaDuplicada)
async def handle_persona_duplicada(_request, exc: Exception) -> JSONResponse:
    return JSONResponse(status_code=409, content={"detail": str(exc)})


@app.exception_handler(db.ErrorConfiguracion)
async def handle_configuracion(_request, exc: Exception) -> JSONResponse:
    return JSONResponse(status_code=503, content={"detail": str(exc)})


@app.exception_handler(db.ErrorBaseDatos)
async def handle_error_db(_request, exc: Exception) -> JSONResponse:
    return JSONResponse(status_code=502, content={"detail": str(exc)})


@app.exception_handler(PyMongoError)
async def handle_pymongo(_request, exc: PyMongoError) -> JSONResponse:
    # Errores de red / servidor / selección de servidor de Mongo.
    return JSONResponse(
        status_code=503,
        content={
            "detail": (
                "No se pudo conectar con MongoDB. Verificá MONGODB_URI, que "
                "el clúster de Atlas esté activo y que tu IP esté permitida "
                "(Network Access). Detalle técnico: " + str(exc)[:300]
            )
        },
    )


# ---------------------------------------------------------------------------
# Utilidad de estado (misma forma que consumía el frontend de Excel)
# ---------------------------------------------------------------------------

def _resolver_iso(date_value: str | None) -> str:
    return excel.parse_iso_date(date_value).isoformat()


def _build_state(fecha_iso: str) -> dict[str, Any]:
    """Arma la respuesta completa para una fecha (personas + presencia)."""
    personas = db.list_personas()
    fechas = db.list_fechas()
    mapa_presentes = db.mapa_presentes(fecha_iso)

    people: list[dict[str, Any]] = []
    total_presentes = 0
    for persona in personas:
        persona_id = str(persona["_id"])
        present = bool(mapa_presentes.get(persona_id, False))
        if present:
            total_presentes += 1
        people.append(
            {
                "id": persona_id,
                "name": persona["nombre"],
                "present": present,
            }
        )

    return {
        "date": fecha_iso,
        "label": excel.date_label_from_iso(fecha_iso),
        "date_exists": fecha_iso in fechas,
        "total_present": total_presentes,
        "total_people": len(people),
        "dates": [excel.date_label_from_iso(f) for f in fechas],
        "people": people,
    }


# ---------------------------------------------------------------------------
# Frontend
# ---------------------------------------------------------------------------

@app.get("/", include_in_schema=False)
async def index() -> FileResponse:
    return FileResponse(INDEX_FILE, media_type="text/html; charset=utf-8")


# ---------------------------------------------------------------------------
# API (mismos paths que la versión en Excel + DELETE de personas)
# ---------------------------------------------------------------------------

@app.get("/api/state")
def get_state(date: str | None = None) -> dict[str, Any]:
    """Personas, estado de asistencia y totales para una fecha."""
    fecha_iso = _resolver_iso(date)
    return _build_state(fecha_iso)


@app.post("/api/attendance")
def post_attendance(payload: AttendancePayload) -> dict[str, Any]:
    """Marca / desmarca Presente a una persona (upsert inmediato)."""
    fecha_iso = _resolver_iso(payload.date)
    db.upsert_asistencia(payload.persona_id, fecha_iso, payload.present)
    return _build_state(fecha_iso)


@app.post("/api/people", status_code=201)
def post_person(payload: PersonPayload) -> dict[str, Any]:
    """Agrega una persona nueva y opcionalmente la marca presente."""
    fecha_iso = _resolver_iso(payload.date)
    persona = db.crear_persona(payload.name)
    if payload.present:
        db.upsert_asistencia(str(persona["_id"]), fecha_iso, True)
    return _build_state(fecha_iso)


@app.delete("/api/people/{persona_id}")
def delete_person(persona_id: str, date: str | None = None) -> dict[str, Any]:
    """Elimina una persona y sus asistencias (confirmación en el frontend)."""
    fecha_iso = _resolver_iso(date)
    db.eliminar_persona(persona_id)
    return _build_state(fecha_iso)


@app.get("/api/download")
def download_excel() -> StreamingResponse:
    """Genera en memoria la matriz Excel desde MongoDB y la descarga."""
    personas_docs = db.list_personas()
    fechas = db.list_fechas()
    presentes = db.presentes_por_fecha()

    personas = [(str(p["_id"]), p["nombre"]) for p in personas_docs]
    buffer = excel.construir_libro(personas, fechas, presentes)

    def _iter_chunks():
        while True:
            chunk = buffer.read(8192)
            if not chunk:
                break
            yield chunk

    headers = {
        "Content-Disposition": f'attachment; filename="{XLSX_FILENAME}"'
    }
    return StreamingResponse(
        _iter_chunks(),
        media_type=XLSX_MEDIA_TYPE,
        headers=headers,
    )


# ---------------------------------------------------------------------------
# Ejecución directa: python main.py
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    import uvicorn

    uvicorn.run("main:app", host="127.0.0.1", port=8000, reload=False)
