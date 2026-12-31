"""
db.py
=====

Capa de persistencia en MongoDB (MongoDB Atlas) para el Registro de
Asistencia 2027.

La conexión se lee de la variable de entorno ``MONGODB_URI`` (el desarrollo
local puede cargarla desde un archivo ``.env`` gracias a python-dotenv).
La base de datos se llama siempre ``asistencias_2027`` y contiene dos
colecciones:

- ``personas``:     ``{_id, nombre: str, creada_en: datetime}``
- ``asistencias``:  ``{_id, fecha: "AAAA-MM-DD", persona_id: str,
                       presente: bool}``

El módulo no contiene lógica de presentación ni de Excel: solo operaciones
sobre la base. Las fechas viajan como cadenas ISO ``AAAA-MM-DD``.
"""

from __future__ import annotations

import os
import re
import threading
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from dotenv import load_dotenv
from pymongo import ASCENDING, MongoClient
from pymongo.errors import DuplicateKeyError

# ---------------------------------------------------------------------------
# Configuración
# ---------------------------------------------------------------------------

BASE_DIR = Path(__file__).resolve().parent

# En desarrollo local leemos .env del proyecto; en Vercel las variables
# vienen configuradas en el panel y load_dotenv no hace nada si no existe.
load_dotenv(BASE_DIR / ".env")

DB_NAME = "asistencias_2027"
PERSONAS = "personas"
ASISTENCIAS = "asistencias"

# Tiempo máximo de selección de servidor para que un problema de red / IP
# no permitida en Atlas devuelva un error rápido en vez de colgar la función.
_SERVER_SELECTION_TIMEOUT_MS = 8000

_client_lock = threading.Lock()
_client: MongoClient | None = None


# ---------------------------------------------------------------------------
# Excepciones de dominio
# ---------------------------------------------------------------------------

class ErrorBaseDatos(Exception):
    """Error general de la capa de datos."""


class ErrorConfiguracion(ErrorBaseDatos):
    """Falta o es inválida la configuración de MongoDB (MONGODB_URI)."""


class NombreInvalido(ErrorBaseDatos):
    """El nombre de la persona está vacío o excede el largo permitido."""


class PersonaDuplicada(ErrorBaseDatos):
    """Ya existe una persona con un nombre equivalente."""


class PersonaNoEncontrada(ErrorBaseDatos):
    """El identificador de persona no corresponde a nadie registrado."""


# ---------------------------------------------------------------------------
# Cliente / base de datos
# ---------------------------------------------------------------------------

def _obtener_uri() -> str:
    uri = os.getenv("MONGODB_URI", "").strip()
    if not uri:
        raise ErrorConfiguracion(
            "Falta configurar la variable de entorno MONGODB_URI con la "
            "cadena de conexión de MongoDB Atlas. Copiá .env.example a .env "
            "y completala (en Vercel configurala en Settings → Environment "
            "Variables)."
        )
    return uri


def get_client() -> MongoClient:
    """Devuelve el cliente Mongo singleton (recomendado para serverless)."""
    global _client
    if _client is None:
        with _client_lock:
            if _client is None:
                _client = MongoClient(
                    _obtener_uri(),
                    maxPoolSize=10,
                    retryWrites=True,
                    serverSelectionTimeoutMS=_SERVER_SELECTION_TIMEOUT_MS,
                    connectTimeoutMS=8000,
                )
    return _client


def get_db():
    """Devuelve el handle de la base de datos principal."""
    return get_client()[DB_NAME]


def init_db() -> None:
    """Crea índices (idempotente). Se llama al arrancar la app."""
    database = get_db()

    # Unicidad exacta del nombre a nivel base (la validación de la app
    # además considera mayúsculas/minúsculas con una búsqueda previa).
    database[PERSONAS].create_index(
        "nombre", name="idx_personas_nombre_unico", unique=True
    )
    database[PERSONAS].create_index("creada_en", name="idx_personas_creada_en")

    # Una sola asistencia por persona y fecha; habilita el upsert inmediato.
    database[ASISTENCIAS].create_index(
        [("fecha", ASCENDING), ("persona_id", ASCENDING)],
        name="idx_asistencias_fecha_persona_unica",
        unique=True,
    )
    database[ASISTENCIAS].create_index(
        "persona_id", name="idx_asistencias_persona"
    )


# ---------------------------------------------------------------------------
# Personas
# ---------------------------------------------------------------------------

def _normalizar_nombre(nombre: str | None) -> str:
    if nombre is None:
        raise NombreInvalido("El nombre es obligatorio.")
    limpio = " ".join(str(nombre).split())
    if not limpio:
        raise NombreInvalido("El nombre no puede estar vacío.")
    if len(limpio) > 120:
        raise NombreInvalido("El nombre es demasiado largo (máximo 120 caracteres).")
    return limpio


def crear_persona(nombre: str | None) -> dict[str, Any]:
    """Crea una persona nueva evitando duplicados (insensible a mayúsculas).

    Devuelve el documento insertado (con ``_id``).
    """
    limpio = _normalizar_nombre(nombre)
    coleccion = get_db()[PERSONAS]

    # Comprobación previa case-insensitive (los acentos se respetan, igual
    # que en la versión original basada en Excel).
    existente = coleccion.find_one(
        {
            "nombre": {
                "$regex": "^" + re.escape(limpio) + "$",
                "$options": "i",
            }
        },
        {"nombre": 1},
    )
    if existente is not None:
        raise PersonaDuplicada(
            f"Ya existe una persona registrada como «{existente['nombre']}»."
        )

    documento = {
        "nombre": limpio,
        "creada_en": datetime.now(timezone.utc),
    }
    try:
        resultado = coleccion.insert_one(documento)
    except DuplicateKeyError as exc:
        # Resguardo ante una carrera concurrente entre la búsqueda y el alta.
        existente = coleccion.find_one({"nombre": limpio}, {"nombre": 1})
        nombre_existente = existente["nombre"] if existente else limpio
        raise PersonaDuplicada(
            f"Ya existe una persona registrada como «{nombre_existente}»."
        ) from exc

    documento["_id"] = resultado.inserted_id
    return documento


def list_personas() -> list[dict[str, Any]]:
    """Todas las personas en orden de alta (estable por fecha y _id)."""
    return list(
        get_db()[PERSONAS]
        .find({})
        .sort([("creada_en", ASCENDING), ("_id", ASCENDING)])
    )


def eliminar_persona(persona_id: str) -> None:
    """Elimina una persona y todas sus asistencias (borrado en cascada)."""
    from bson import ObjectId
    from bson.errors import InvalidId

    try:
        oid = ObjectId(str(persona_id))
    except (InvalidId, TypeError) as exc:
        raise PersonaNoEncontrada("Identificador de persona inválido.") from exc

    database = get_db()
    resultado = database[PERSONAS].delete_one({"_id": oid})
    if resultado.deleted_count == 0:
        raise PersonaNoEncontrada("La persona no existe o ya fue eliminada.")

    database[ASISTENCIAS].delete_many({"persona_id": str(persona_id)})


# ---------------------------------------------------------------------------
# Asistencias
# ---------------------------------------------------------------------------

def _persona_existe(persona_id: str) -> bool:
    from bson import ObjectId
    from bson.errors import InvalidId

    try:
        oid = ObjectId(str(persona_id))
    except (InvalidId, TypeError):
        return False
    return get_db()[PERSONAS].find_one({"_id": oid}, {"_id": 1}) is not None


def upsert_asistencia(persona_id: str, fecha_iso: str, presente: bool) -> None:
    """Crea o actualiza la asistencia de una persona en una fecha (upsert).

    Marcar y desmarcar escriben inmediatamente; desmarcar guarda
    ``presente=False`` para conservar la fecha tocada (equivalente a la
    columna del Excel).
    """
    persona_id = str(persona_id)
    if not _persona_existe(persona_id):
        raise PersonaNoEncontrada("La persona no existe en el registro.")

    get_db()[ASISTENCIAS].update_one(
        {"fecha": fecha_iso, "persona_id": persona_id},
        {"$set": {"presente": bool(presente)}},
        upsert=True,
    )


def list_fechas() -> list[str]:
    """Fechas ISO distintas con algún registro, ordenadas cronológicamente."""
    fechas = get_db()[ASISTENCIAS].distinct("fecha")
    return sorted(f for f in fechas if isinstance(f, str) and f)


def mapa_presentes(fecha_iso: str) -> dict[str, bool]:
    """Mapa ``persona_id -> presente`` para una fecha concreta."""
    resultado: dict[str, bool] = {}
    cursor = get_db()[ASISTENCIAS].find(
        {"fecha": fecha_iso}, {"persona_id": 1, "presente": 1}
    )
    for doc in cursor:
        resultado[str(doc["persona_id"])] = bool(doc.get("presente", False))
    return resultado


def presentes_por_fecha() -> dict[str, set[str]]:
    """Conjunto de personas presentes por fecha (para exportar a Excel).

    Solo trae los documentos con ``presente=True``: las celdas ausentes se
    representan vacías en la matriz.
    """
    resultado: dict[str, set[str]] = {}
    cursor = get_db()[ASISTENCIAS].find(
        {"presente": True}, {"fecha": 1, "persona_id": 1}
    )
    for doc in cursor:
        fecha = doc.get("fecha")
        persona_id = str(doc.get("persona_id"))
        if isinstance(fecha, str) and fecha:
            resultado.setdefault(fecha, set()).add(persona_id)
    return resultado
