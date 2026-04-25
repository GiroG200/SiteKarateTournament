"""Configuración central de la aplicación."""
from __future__ import annotations

import os
from pathlib import Path

from dotenv import load_dotenv

BASE_DIR = Path(__file__).resolve().parent.parent
load_dotenv(BASE_DIR / ".env")

DATABASE = BASE_DIR / "competidores.db"
UPLOAD_FOLDER = BASE_DIR / "uploads"
SECRET_KEY = os.getenv("SECRET_KEY", "karate-secret-key")
MAX_CONTENT_LENGTH = 16 * 1024 * 1024

UPLOAD_FOLDER.mkdir(exist_ok=True)
