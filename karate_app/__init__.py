"""Fábrica principal de la aplicación Flask."""
from __future__ import annotations

from pathlib import Path
from datetime import datetime
from flask import Flask

from .auth import register_auth_hooks
from .config import MAX_CONTENT_LENGTH, SECRET_KEY
from .db import init_db
from .routes import register_routes
from .services import limpiar_genero_en_texto


def create_app():
    """Construye la aplicación Flask y registra sus componentes principales."""
    base_dir = Path(__file__).resolve().parent.parent
    app = Flask(
        __name__,
        template_folder=str(base_dir / "templates"),
        static_folder=str(base_dir / "static"),
    )
    app.config["SECRET_KEY"] = SECRET_KEY
    app.config["MAX_CONTENT_LENGTH"] = MAX_CONTENT_LENGTH

    @app.template_filter("fecha_cl")
    def fecha_cl(valor):
        """Formatea fechas a dd-mm-aaaa para visualización."""
        if not valor:
            return ""
        try:
            if isinstance(valor, str):
                valor = datetime.strptime(valor, "%Y-%m-%d")
            return valor.strftime("%d-%m-%Y")
        except Exception:
            return valor

    # init_db usa conexión sqlite directa, así que puede correr aquí.
    init_db(limpiar_genero_en_texto)

    register_auth_hooks(app)
    register_routes(app)
    return app
