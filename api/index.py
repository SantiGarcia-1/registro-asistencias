"""
api/index.py
============

Punto de entrada de la Serverless Function de Python en Vercel.

Toda la aplicación FastAPI vive en ``main.py`` (raíz del repositorio); este
archivo solo expone el objeto ``app`` que espera el runtime de Vercel y se
asegura de que la raíz del proyecto esté en ``sys.path`` para poder importar
``main``, ``db`` y ``excel_service``.

En desarrollo local NO se usa este archivo: conviene ejecutar
``uvicorn main:app --reload`` o ``python main.py``.
"""

import sys
from pathlib import Path

ROOT_DIR = Path(__file__).resolve().parent.parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

from main import app  # noqa: E402,F401  (import después de ajustar sys.path)
