"""Decoradores, hooks y contexto de autenticación."""
from __future__ import annotations

from functools import wraps

from flask import flash, g, redirect, request, session, url_for

from .db import get_db


MENU_PERMISOS = [
    {"key": "home", "label": "Inicio", "endpoints": ["home"]},
    {"key": "competidores", "label": "Competidores", "endpoints": ["index", "editar", "eliminar", "exportar"]},
    {"key": "nuevo_competidor", "label": "Nuevo competidor", "endpoints": ["nuevo"]},
    {"key": "carga_masiva", "label": "Carga masiva", "endpoints": ["subir_excel", "ver_resultado_importacion", "descargar_errores_importacion", "aplicar_correccion_importacion", "aplicar_correccion_importacion_todos", "descargar_plantilla"]},
    {"key": "solicitar_torneo", "label": "Solicitar torneo", "endpoints": ["solicitar_torneo"]},
    {"key": "dashboard", "label": "Dashboard", "endpoints": ["dashboard"]},
    {"key": "torneos", "label": "Torneos", "endpoints": ["torneos", "nuevo_torneo", "ver_torneo", "editar_torneo", "eliminar_torneo", "subir_excel_torneo", "exportar_torneo", "vista_previa_llaves_torneo", "exportar_llaves_torneo", "generar_combates_torneo_view"]},
    {"key": "categorias", "label": "Categorías", "endpoints": ["categorias", "guardar_categoria", "eliminar_categoria", "importar_categorias", "niveles", "guardar_nivel", "eliminar_nivel", "importar_niveles"]},
    {"key": "estadisticas", "label": "Estadísticas", "endpoints": ["estadisticas_torneos"]},
    {"key": "control_torneos", "label": "Control torneos", "endpoints": ["notificaciones_torneos", "guardar_notificacion_torneo", "correo_prueba_torneo", "ejecutar_notificaciones_torneos"]},
    {"key": "solicitudes_torneo", "label": "Solicitudes torneo", "endpoints": ["solicitudes_torneo", "resolver_solicitud_torneo"]},
    {"key": "clubes", "label": "Clubes / Dojos", "endpoints": ["clubes"]},
    {"key": "usuarios", "label": "Usuarios", "endpoints": ["usuarios", "actualizar_rol_usuario"]},
    {"key": "roles", "label": "Roles", "endpoints": ["roles", "guardar_roles"]},
    {"key": "solicitudes_categorias", "label": "Solicitudes categorías", "endpoints": ["solicitudes_categorias", "resolver_solicitud_categoria", "solicitar_categorias_extra"]},
    {"key": "combates", "label": "Combates", "endpoints": ["combates_torneo", "guardar_resultado_combate_view"]},
    {"key": "vista_tv", "label": "Vista TV", "endpoints": ["torneo_live", "api_torneo_live"]},
    {"key": "portal_publico", "label": "Portal público", "endpoints": ["portal_publico_torneo"]},
    {"key": "diplomas", "label": "Diplomas", "endpoints": ["exportar_diplomas_torneo"]},
]

ROLES_SISTEMA = ["admin", "basico", "juez", "operador", "tv"]
ROL_PENDIENTE = "pendiente"

def menu_key_por_endpoint(endpoint):
    for menu in MENU_PERMISOS:
        if endpoint in menu["endpoints"]:
            return menu["key"]
    return None

def tiene_permiso_menu(menu_key, rol=None):
    rol = rol or session.get("rol")
    if not rol:
        return False
    if rol == "admin":
        return True
    db = get_db()
    row = db.execute(
        "SELECT permitido FROM rol_permisos WHERE rol = ? AND menu_key = ?",
        (rol, menu_key),
    ).fetchone()
    return bool(row and int(row["permitido"] or 0) == 1)


def login_required(view):
    """Exige sesión iniciada antes de ejecutar la vista protegida."""
    @wraps(view)
    def wrapped_view(*args, **kwargs):
        if not session.get("user_id"):
            flash("Debes iniciar sesión para continuar.", "warning")
            return redirect(url_for("login"))
        if session.get("rol") == "pendiente" and request.endpoint not in {"home", "logout", "cambiar_password_inicial", "static"}:
            flash("Tu cuenta aún no tiene un rol asignado. El administrador debe aprobar tu acceso.", "warning")
            return redirect(url_for("home"))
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
            menu_key = menu_key_por_endpoint(view.__name__) or menu_key_por_endpoint(getattr(view, "__name__", ""))
            if not menu_key or not tiene_permiso_menu(menu_key):
                flash("No tienes permisos para entrar a esa sección.", "danger")
                return redirect(url_for("home"))
        return view(*args, **kwargs)
    return wrapped_view


def inject_auth_context():
    """Expone datos de sesión a todas las plantillas del sistema."""
    from .services import smtp_configurado

    usuario_actual = getattr(g, "usuario_actual", None)
    usuarios_pendientes = 0
    if session.get("rol") == "admin":
        try:
            usuarios_pendientes = get_db().execute("SELECT COUNT(*) AS total FROM usuarios WHERE rol = 'pendiente' OR COALESCE(estado_aprobacion, 'aprobado') = 'pendiente'").fetchone()["total"]
        except Exception:
            usuarios_pendientes = 0

    return {
        "usuario_actual": usuario_actual,
        "rol_actual": session.get("rol"),
        "es_admin": session.get("rol") == "admin",
        "usuario_pendiente_aprobacion": session.get("rol") == "pendiente",
        "logueado": bool(session.get("user_id")),
        "smtp_configurado": smtp_configurado(),
        "solicitudes_torneo_pendientes": (get_db().execute("SELECT COUNT(*) AS total FROM torneo_solicitudes WHERE estado = 'pendiente'").fetchone()["total"] if session.get("rol") == "admin" else 0),
        "usuarios_pendientes_aprobacion": usuarios_pendientes,
        "puede_ver_menu": tiene_permiso_menu,
        "menus_permisos": MENU_PERMISOS,
    }


def load_logged_in_user():
    """Carga el usuario autenticado actual y lo deja disponible en g."""
    user_id = session.get("user_id")
    g.usuario_actual = None
    if user_id:
        g.usuario_actual = get_db().execute(
            "SELECT id, usuario, nombre, apellido, dojo, ciudad, comuna, correo_electronico, logo_dojo_path, rol, COALESCE(estado_aprobacion, 'aprobado') AS estado_aprobacion FROM usuarios WHERE id = ?",
            (user_id,),
        ).fetchone()


def register_auth_hooks(app):
    """Registra hooks de autenticación y cierre de base de datos en la app."""
    from .db import close_db

    app.teardown_appcontext(close_db)
    app.before_request(load_logged_in_user)
    app.context_processor(inject_auth_context)
