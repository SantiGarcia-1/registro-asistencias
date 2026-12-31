"""
api/index.py
============

Entrada de la Serverless Function de Python en Vercel.

La aplicación FastAPI vive en ``main.py`` (raíz del repositorio); este archivo
solo expone el objeto ``app`` que espera el runtime de Vercel.

Notas de robustez:
- La raíz del proyecto se descubre buscando hacia arriba el directorio que
  contiene ``main.py``, porque el directorio de trabajo en Vercel puede no ser
  la raíz y ``__file__`` puede quedar dentro del bundle de la función.
- ``main.py`` se carga por ruta absoluta con un nombre de módulo único para
  evitar colisiones con un posible módulo ``main`` del propio runtime.
- Si el import falla, en vez de un error 500 opaco se expone una mini-app que
  devuelve el detalle (útil para diagnosticar el deploy).

En desarrollo local no hace falta este archivo: conviene ejecutar
``uvicorn main:app --reload`` o ``python main.py``.
"""

from __future__ import annotations

import importlib.util
import sys
import traceback
from pathlib import Path


def _descubrir_raiz() -> Path:
    actual = Path(__file__).resolve().parent
    for directorio in (actual, *actual.parents):
        if (directorio / "main.py").is_file():
            return directorio
    # Estructura estándar: <raíz>/api/index.py
    return actual.parent


ROOT_DIR = _descubrir_raiz()

# Permite que main.py haga `import db` / `import excel_service`.
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))


def _cargar_app_desde_main():
    """Carga <ROOT>/main.py por ruta absoluta y devuelve su `app`.

    Se usa un nombre de módulo único para no depender de ``sys.path`` ni de
    que el nombre ``main`` esté libre en el runtime de Vercel.
    """
    main_path = ROOT_DIR / "main.py"
    if not main_path.is_file():
        raise FileNotFoundError(f"No se encontró main.py en {main_path}")

    nombre_unico = "registro_asistencia_main"
    spec = importlib.util.spec_from_file_location(nombre_unico, main_path)
    if spec is None or spec.loader is None:
        raise ImportError(f"No se pudo crear el módulo desde {main_path}")
    modulo = importlib.util.module_from_spec(spec)
    sys.modules[nombre_unico] = modulo
    spec.loader.exec_module(modulo)

    # Por si el runtime / analizador estático espera el nombre `main`.
    sys.modules.setdefault("main", modulo)
    return modulo.app


try:
    app = _cargar_app_desde_main()  # noqa: F811

except Exception as _error:  # pragma: no cover - solo en despliegues rotos
    _traceback = traceback.format_exc()

    from fastapi import FastAPI  # noqa: E402
    from fastapi.responses import JSONResponse  # noqa: E402

    app = FastAPI(title="Asistencia 2027 · error de arranque")

    @app.api_route(
        "/{ruta:path}",
        methods=["GET", "POST", "PUT", "PATCH", "DELETE", "OPTIONS"],
    )
    def _error_de_arranque(ruta: str):  # noqa: ANN202
        return JSONResponse(
            status_code=500,
            content={
                "detail": (
                    "La función de Vercel no pudo cargar main:app. Revisá que "
                    "main.py, db.py, excel_service.py, requirements.txt y "
                    "static/index.html estén incluidos en el despliegue."
                ),
                "error": str(_error),
                "root_detectada": str(ROOT_DIR),
                "main_existe": (ROOT_DIR / "main.py").is_file(),
                "static_existe": (ROOT_DIR / "static" / "index.html").is_file(),
                "traceback": _traceback[-4000:],
            },
        )
