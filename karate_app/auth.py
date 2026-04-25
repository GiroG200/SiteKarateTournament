"""Decoradores, hooks y contexto de autenticación."""
from __future__ import annotations

from functools import wraps

from flask import flash, g, redirect, session, url_for

from .db import get_db


def login_required(view):
    """Exige sesión iniciada antes de ejecutar la vista protegida."""
    @wraps(view)
    def wrapped_view(*args, **kwargs):
        if not session.get("user_id"):
            flash("Debes iniciar sesión para continuar.", "warning")
            return redirect(url_for("login"))
        return view(*args, **kwargs)
    return wrapped_view


def admin_required(view):
    """Exige que la sesión corresponda a un usuario con rol administrador."""
    @wraps(view)
    def wrapped_view(*args, **kwargs):
        if not session.get("user_id"):
            flash("Debes iniciar sesión para continuar.", "warning")
            return redirect(url_for("login"))
        if session.get("rol") != "admin":
            flash("No tienes permisos para entrar a esa sección.", "danger")
            return redirect(url_for("home"))
        return view(*args, **kwargs)
    return wrapped_view


def inject_auth_context():
    """Expone datos de sesión a todas las plantillas del sistema."""
    from .services import smtp_configurado

    return {
        "usuario_actual": getattr(g, "usuario_actual", None),
        "rol_actual": session.get("rol"),
        "es_admin": session.get("rol") == "admin",
        "logueado": bool(session.get("user_id")),
        "smtp_configurado": smtp_configurado(),
        "solicitudes_torneo_pendientes": (get_db().execute("SELECT COUNT(*) AS total FROM torneo_solicitudes WHERE estado = 'pendiente'").fetchone()["total"] if session.get("rol") == "admin" else 0),
    }


def load_logged_in_user():
    """Carga el usuario autenticado actual y lo deja disponible en g."""
    user_id = session.get("user_id")
    g.usuario_actual = None
    if user_id:
        g.usuario_actual = get_db().execute(
            "SELECT id, usuario, nombre, apellido, dojo, ciudad, comuna, correo_electronico, logo_dojo_path, rol FROM usuarios WHERE id = ?",
            (user_id,),
        ).fetchone()


def register_auth_hooks(app):
    """Registra hooks de autenticación y cierre de base de datos en la app."""
    from .db import close_db

    app.teardown_appcontext(close_db)
    app.before_request(load_logged_in_user)
    app.context_processor(inject_auth_context)
