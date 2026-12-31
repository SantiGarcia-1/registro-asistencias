"""
main.py
=======

Aplicación web (local y serverless en Vercel) de Registro de Asistencia 2027.

- Expone la API JSON que consume el frontend vanilla (``static/index.html``).
- Persiste en MongoDB Atlas a través de :mod:`db`.
- Genera el Excel de descarga en memoria con :mod:`excel_service`.
- Sirve el propio frontend en la ruta ``/``.

Diseñado para funcionar tanto con ``uvicorn main:app`` en local como con el
runtime Python de Vercel (entrypoint ``api/index.py``). Por eso:

- Las rutas de archivos se resuelven con rutas absolutas a partir de
  ``Path(__file__).resolve()`` y no del directorio de trabajo actual.
- Un middleware normaliza la ruta por si el gateway / runtime de Vercel
  reenvía el path con el prefijo de la función (``/api/index``).
"""

from __future__ import annotations

import os
import sys
from contextlib import asynccontextmanager
from pathlib import Path
from typing import Any
from urllib.parse import parse_qs

from fastapi import FastAPI, Request
from fastapi.responses import FileResponse, JSONResponse, StreamingResponse
from pydantic import BaseModel, Field
from pymongo.errors import PyMongoError

import db
import excel_service as excel

# ---------------------------------------------------------------------------
# Rutas absolutas de archivos estáticos
# ---------------------------------------------------------------------------

MAIN_FILE = Path(__file__).resolve()
BASE_DIR = MAIN_FILE.parent


def _candidate_index_files() -> list[Path]:
    """Posibles ubicaciones de static/index.html en local y en Vercel."""
    candidatos: list[Path] = []

    # 1) Junto a este archivo y subiendo por los directorios padres.
    for directorio in (BASE_DIR, *BASE_DIR.parents):
        candidatos.append(directorio / "static" / "index.html")

    # 2) Directorio de trabajo actual (por si el runtime cambia el cwd).
    candidatos.append(Path.cwd() / "static" / "index.html")

    # 3) Rutas típicas del bundle de Vercel / AWS Lambda.
    candidatos.extend(
        [
            Path("/var/task/static/index.html"),
            Path("/var/task/api/../static/index.html"),
            Path("/var/task/main.py").parent / "static" / "index.html",
        ]
    )

    # Quitar duplicados conservando el orden.
    vistos: set[str] = set()
    unicos: list[Path] = []
    for ruta in candidatos:
        clave = str(ruta)
        if clave not in vistos:
            vistos.add(clave)
            unicos.append(ruta)
    return unicos


def find_index_file() -> Path:
    """Devuelve el primer index.html existente; si no, la ruta preferida."""
    for ruta in _candidate_index_files():
        try:
            if ruta.is_file():
                return ruta
        except OSError:
            continue
    return BASE_DIR / "static" / "index.html"


INDEX_FILE = find_index_file()
STATIC_DIR = INDEX_FILE.parent

XLSX_MEDIA_TYPE = (
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)
XLSX_FILENAME = "Registro_Asistencia_2027.xlsx"


# ---------------------------------------------------------------------------
# Middleware: normalización de ruta detrás del gateway de Vercel
# ---------------------------------------------------------------------------

# Prefijos con los que el runtime puede montar la función y que FastAPI
# no conoce (nuestras rutas reales empiezan por "/" y "/api/...").
_FUNC_PREFIXES = (
    "/api/index.py",
    "/api/index",
    "/index.py",
)

# Cabeceras donde Vercel / proxies pueden conservar la ruta original.
_ORIGINAL_PATH_HEADERS = (
    "x-vercel-original-path",
    "x-original-path",
    "x-original-uri",
    "x-forwarded-path",
)


class NormalizePathMiddleware:
    """ASGI puro: corrige ``scope['path']`` antes del enrutado de FastAPI.

    Además expone cabeceras ``x-debug-*`` y un JSON con ``?__debug=1`` para
    poder diagnosticar en producción cómo reescribe la ruta el runtime.
    """

    def __init__(self, app: Any) -> None:
        self.app = app

    async def __call__(self, scope: dict[str, Any], receive: Any, send: Any) -> None:
        debug: dict[str, str] = {}

        if scope.get("type") == "http":
            headers = {
                k.decode("latin1").lower(): v.decode("latin1")
                for k, v in scope.get("headers", [])
            }
            raw_path = scope.get("path") or "/"
            query_string = scope.get("query_string", b"").decode("latin1")
            query_params = parse_qs(query_string)
            path_param = (query_params.get("__path") or [None])[0]

            path = raw_path
            header_usado = ""

            # 0) Vercel reescribe hacia /api/index?__path=<ruta original>
            #    porque el runtime Python entrega siempre la ruta de la función.
            if path_param:
                path = path_param if path_param.startswith("/") else "/" + path_param

            # 1) Si el gateway conservó una ruta original útil en una cabecera.
            if not path_param:
                for header in _ORIGINAL_PATH_HEADERS:
                    original = headers.get(header)
                    if not original:
                        continue
                    candidato = original.split("?", 1)[0].strip()
                    # Evita confundir la ruta lógica de la función (/api/index).
                    if candidato.startswith("/") and "/api/index" not in candidato:
                        path = candidato
                        header_usado = header
                        break

            # 2) Quitar prefijos lógicos con los que el runtime monte la función.
            for prefijo in (*_FUNC_PREFIXES, "/index"):
                if path == prefijo:
                    path = "/"
                    break
                if path.startswith(prefijo + "/"):
                    path = path[len(prefijo):] or "/"
                    break

            if not path.startswith("/"):
                path = "/" + path

            scope["path"] = path
            debug = {
                "raw": raw_path,
                "final": path,
                "header": header_usado,
                "query": query_string[:160],
            }

            # Diagnóstico completo bajo demanda, antes de entrar al router.
            if b"__debug=1" in scope.get("query_string", b""):
                from fastapi.responses import JSONResponse as _JSON

                await _JSON(
                    {
                        "scope_path": raw_path,
                        "scope_root_path": scope.get("root_path"),
                        "path_despues_normalizar": path,
                        "query_string": debug["query"],
                        "header_original_usado": header_usado,
                        "headers": headers,
                    }
                )(scope, receive, send)
                return

        async def _send_con_debug(message: dict[str, Any]) -> None:
            if message.get("type") == "http.response.start" and debug:
                encabezados = message.setdefault("headers", [])
                encabezados.append((b"x-debug-raw-path", debug["raw"].encode("latin1")))
                encabezados.append((b"x-debug-final-path", debug["final"].encode("latin1")))
                encabezados.append((b"x-debug-orig-header", debug["header"].encode("latin1")))
            await send(message)

        await self.app(scope, receive, _send_con_debug)


# ---------------------------------------------------------------------------
# Ciclo de vida
# ---------------------------------------------------------------------------

@asynccontextmanager
async def lifespan(app: FastAPI):
    # Los índices se crean de forma idempotente. Si Mongo no está disponible
    # (falta MONGODB_URI, IP no permitida, etc.) no impedimos servir el HTML:
    # la API devolverá un error claro en cada petición.
    try:
        db.init_db()
    except Exception as exc:  # noqa: BLE001
        print(f"[startup] No se pudo inicializar MongoDB: {exc}")
    yield


app = FastAPI(
    title="Registro de Asistencia 2027",
    description=(
        "App simple para registrar asistencia a reuniones, con datos en "
        "MongoDB Atlas y exportación a Excel."
    ),
    version="2.1.0",
    lifespan=lifespan,
)
app.add_middleware(NormalizePathMiddleware)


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
async def handle_fecha_invalida(_request: Request, exc: Exception) -> JSONResponse:
    return JSONResponse(status_code=400, content={"detail": str(exc)})


@app.exception_handler(db.NombreInvalido)
async def handle_nombre_invalido(_request: Request, exc: Exception) -> JSONResponse:
    return JSONResponse(status_code=400, content={"detail": str(exc)})


@app.exception_handler(db.PersonaNoEncontrada)
async def handle_persona_no_encontrada(_request: Request, exc: Exception) -> JSONResponse:
    return JSONResponse(status_code=404, content={"detail": str(exc)})


@app.exception_handler(db.PersonaDuplicada)
async def handle_persona_duplicada(_request: Request, exc: Exception) -> JSONResponse:
    return JSONResponse(status_code=409, content={"detail": str(exc)})


@app.exception_handler(db.ErrorConfiguracion)
async def handle_configuracion(_request: Request, exc: Exception) -> JSONResponse:
    return JSONResponse(status_code=503, content={"detail": str(exc)})


@app.exception_handler(db.ErrorBaseDatos)
async def handle_error_db(_request: Request, exc: Exception) -> JSONResponse:
    return JSONResponse(status_code=502, content={"detail": str(exc)})


@app.exception_handler(PyMongoError)
async def handle_pymongo(_request: Request, exc: PyMongoError) -> JSONResponse:
    return JSONResponse(
        status_code=503,
        content={
            "detail": (
                "No se pudo conectar con MongoDB. Verificá MONGODB_URI, que el "
                "clúster de Atlas esté activo y que tu IP esté permitida "
                "(Network Access). Detalle técnico: " + str(exc)[:300]
            )
        },
    )


# ---------------------------------------------------------------------------
# Utilidad de estado (misma forma que consumía el frontend)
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
# Diagnóstico (útil si el deploy vuelve a enrutar raro)
# ---------------------------------------------------------------------------

@app.get("/api/debug", include_in_schema=False)
def debug_info(request: Request) -> dict[str, Any]:
    return {
        "ok": True,
        "version": app.version,
        "cwd": os.getcwd(),
        "main_file": str(MAIN_FILE),
        "index_file": str(INDEX_FILE),
        "index_exists": INDEX_FILE.is_file(),
        "static_dir": str(STATIC_DIR),
        "static_dir_exists": STATIC_DIR.is_dir(),
        "python": sys.version.split()[0],
        "mongodb_uri_set": bool(os.getenv("MONGODB_URI")),
        "scope_path": request.scope.get("path"),
        "root_path": request.scope.get("root_path"),
        "url_path": request.url.path,
        "vercel_headers": {
            k: v
            for k, v in request.headers.items()
            if k.lower().startswith("x-vercel")
            or k.lower() in ("x-forwarded-prefix", "x-original-uri")
        },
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
# Respaldo SPA: cualquier ruta no API desconocida devuelve el index.
# Debe ir AL FINAL para no pisar las rutas explícitas.
# ---------------------------------------------------------------------------

@app.api_route("/{full_path:path}", methods=["GET"], include_in_schema=False)
async def spa_fallback(full_path: str) -> Any:
    # Las rutas de API que no matchearon mantienen su 404 JSON.
    if full_path.startswith("api/") or full_path == "api":
        return JSONResponse({"detail": "Not Found"}, status_code=404)
    if not INDEX_FILE.is_file():
        return JSONResponse(
            status_code=500,
            content={
                "detail": (
                    "No se encontró static/index.html en el despliegue. "
                    f"Ruta buscada: {INDEX_FILE}"
                )
            },
        )
    return FileResponse(INDEX_FILE, media_type="text/html; charset=utf-8")


# ---------------------------------------------------------------------------
# Ejecución directa: python main.py
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    import uvicorn

    uvicorn.run("main:app", host="127.0.0.1", port=8000, reload=False)
