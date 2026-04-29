"""Definición de rutas HTTP de la aplicación."""
from __future__ import annotations

import inspect
import os
import re
import secrets
from datetime import datetime
from io import BytesIO
from pathlib import Path

import pandas as pd
from flask import flash, jsonify, redirect, render_template, request, send_file, session, url_for
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from werkzeug.security import check_password_hash, generate_password_hash
from werkzeug.utils import secure_filename

from .auth import MENU_PERMISOS, ROLES_SISTEMA, admin_required, login_required, menu_key_por_endpoint, tiene_permiso_menu
from .config import UPLOAD_FOLDER
from .db import get_db
from .services import (
    actualizar_resultado_importacion_sesion,
    aplicar_sugerencias_a_fila_error,
    asignar_competidor_a_torneo,
    autocorregir_categorias_competidor,
    calcular_edad_desde_fecha_nacimiento,
    construir_error_importacion,
    crear_o_actualizar_competidor_por_nombre,
    crear_solicitudes_categoria_extra,
    dataframe_errores_importacion,
    enviar_correo,
    enviar_correo_prueba,
    generar_combates_torneo,
    generar_diplomas_torneo_pdf,
    generar_diplomas_lugares_torneo_pdf,
    generar_diplomas_torneo_zip_por_categoria,
    generar_excel_en_memoria,
    generar_zip_llaves_torneo,
    guardar_categoria_catalogo,
    guardar_club,
    guardar_resultado_importacion_en_sesion,
    guardar_torneo_y_asignaciones,
    importar_competidores_a_torneo_desde_dataframe,
    insertar_competidor,
    limpiar_genero_en_texto,
    normalizar_texto,
    obtener_categorias,
    obtener_categorias_extra_competidor,
    obtener_categorias_sugeridas,
    obtener_combates_torneo,
    obtener_clubes,
    obtener_dashboard_data,
    obtener_historial_combates,
    obtener_medallero,
    obtener_resumen_live,
    detectar_categorias_pocas_y_fusiones,
    obtener_ranking_dojos,
    obtener_resultado_importacion_sesion,
    obtener_vista_previa_llaves_torneo,
    opciones_categoria_kata,
    opciones_categoria_kumite,
    preparar_competidor_form_data,
    preparar_dataframe_categorias,
    preparar_dataframe_importacion,
    procesar_notificaciones_torneos,
    registrar_resultado_combate,
    resolver_solicitud_categoria_extra,
    smtp_configurado,
    validar_competidor_data,
)


def _correos_admin_registro(db):
    """Obtiene destinatarios para avisar solicitudes nuevas de usuario."""
    correos = []
    env_admin = normalizar_texto(os.getenv("ADMIN_EMAIL") or os.getenv("SMTP_ADMIN") or os.getenv("SITE_ADMIN_EMAIL"))
    if env_admin:
        correos.extend([c.strip() for c in env_admin.split(",") if c.strip()])
    try:
        rows = db.execute("SELECT correo_electronico FROM usuarios WHERE rol = 'admin' AND correo_electronico IS NOT NULL AND TRIM(correo_electronico) != ''").fetchall()
        correos.extend([r["correo_electronico"] for r in rows if normalizar_texto(r["correo_electronico"])])
    except Exception:
        pass
    seen = set()
    unicos = []
    for correo in correos:
        key = correo.lower()
        if key not in seen:
            seen.add(key)
            unicos.append(correo)
    return unicos


def _notificar_admin_nuevo_usuario(db, nombre, apellido, usuario, dojo, correo_electronico):
    """Envía aviso al administrador cuando un registro queda pendiente de aprobación."""
    if not smtp_configurado():
        return False, "SMTP no configurado"
    destinatarios = _correos_admin_registro(db)
    if not destinatarios:
        return False, "No hay correo de administrador configurado"
    asunto = "Nuevo usuario pendiente de rol"
    cuerpo = (
        "Hola administrador,\n\n"
        "Hay un nuevo usuario registrado en el sistema y necesita aprobación de rol.\n\n"
        f"Nombre: {nombre} {apellido}\n"
        f"Usuario: {usuario}\n"
        f"Dojo: {dojo}\n"
        f"Correo: {correo_electronico}\n\n"
        "Ingresa al módulo Usuarios y asigna el rol correspondiente lo antes posible.\n"
    )
    enviados = 0
    errores = []
    for destinatario in destinatarios:
        try:
            enviar_correo(destinatario, asunto, cuerpo)
            enviados += 1
        except Exception as exc:
            errores.append(f"{destinatario}: {exc}")
    if enviados:
        return True, f"Aviso enviado a {enviados} administrador(es)"
    return False, "; ".join(errores) if errores else "No se pudo enviar aviso"


def _form_context(db, item=None, accion="Crear"):
    """Construye el contexto del formulario con las categorías sugeridas según datos del competidor."""
    current = item or {}
    sugeridas = obtener_categorias_sugeridas(
        db,
        edad=current.get("edad") or calcular_edad_desde_fecha_nacimiento(current.get("fecha_nacimiento")),
        peso=current.get("peso"),
        sexo=current.get("sexo"),
        kata=current.get("kata", "NO"),
        kumite=current.get("kumite", "NO"),
        categoria_actual_kata=current.get("categoria_kata", ""),
        categoria_actual_kumite=current.get("categoria_kumite", ""),
    )
    categorias_extra = []
    if current.get("id"):
        categorias_extra = obtener_categorias_extra_competidor(db, current.get("id"))
    return {
        "item": item,
        "accion": accion,
        "categorias_kata": opciones_categoria_kata(db),
        "categorias_kumite": opciones_categoria_kumite(db),
        "categorias_kata_filtradas": sugeridas["kata"],
        "categorias_kumite_filtradas": sugeridas["kumite"],
        "categorias_extra": categorias_extra,
    }


def api_categorias_sugeridas():
    """Entrega categorías sugeridas para el formulario según edad, peso y sexo."""
    db = get_db()
    payload = request.get_json(silent=True) or request.args
    fecha_nacimiento = payload.get("fecha_nacimiento")
    edad = payload.get("edad")
    if fecha_nacimiento:
        edad = calcular_edad_desde_fecha_nacimiento(fecha_nacimiento)
    sugeridas = obtener_categorias_sugeridas(
        db,
        edad=edad,
        peso=payload.get("peso"),
        sexo=payload.get("sexo"),
        kata=payload.get("kata", "NO"),
        kumite=payload.get("kumite", "NO"),
        categoria_actual_kata=payload.get("categoria_kata", ""),
        categoria_actual_kumite=payload.get("categoria_kumite", ""),
    )
    return jsonify(sugeridas)




def guardar_logo_dojo_upload(logo_dojo, dojo):
    if not logo_dojo or not logo_dojo.filename:
        raise ValueError("Debes cargar el logo del dojo.")

    base_dir = Path("static") / "logos"
    base_dir.mkdir(parents=True, exist_ok=True)

    extension = Path(logo_dojo.filename).suffix.lower() or ".png"
    nombre_archivo = secure_filename(f"{dojo}_{secrets.token_hex(8)}{extension}")
    ruta = base_dir / nombre_archivo

    logo_dojo.save(ruta)
    return str(ruta).replace("\\", "/")




def root():
    """Redirige al inicio correcto según exista o no una sesión activa."""
    if session.get("user_id"):
        return redirect(url_for("home"))
    return redirect(url_for("login"))




def _render_import_result_from_session():
    """Renderiza la última pantalla de importación guardada en sesión."""
    payload = obtener_resultado_importacion_sesion()
    if not payload:
        flash("No hay resultados de importación recientes para mostrar.", "warning")
        return redirect(url_for("home"))
    return render_template("import_result.html", **payload)


def _aplicar_fila_corregida(db, error_entry, contexto):
    """Aplica las sugerencias de una fila fallida y persiste el registro según el contexto."""
    fila = aplicar_sugerencias_a_fila_error(error_entry)
    errores = validar_competidor_data(db, fila)
    if errores:
        raise ValueError(" | ".join(errores))

    scope = (contexto or {}).get("scope", "general")
    if scope == "torneo":
        torneo_id = (contexto or {}).get("torneo_id")
        competidor_id, _ = crear_o_actualizar_competidor_por_nombre(db, fila)
        asignar_competidor_a_torneo(db, torneo_id, competidor_id)
        total = db.execute("SELECT COUNT(*) AS total FROM torneo_competidores WHERE torneo_id = ?", (torneo_id,)).fetchone()["total"]
        db.execute("UPDATE torneos SET cantidad_participantes = ?, actualizado_en = ? WHERE id = ?", (total, datetime.now().strftime("%Y-%m-%d %H:%M:%S"), torneo_id))
    else:
        crear_o_actualizar_competidor_por_nombre(db, fila)


def ver_resultado_importacion():
    """Muestra la última pantalla de importación almacenada en sesión."""
    return _render_import_result_from_session()


def aplicar_correccion_importacion(error_index):
    """Aplica la corrección sugerida para una única fila fallida."""
    payload = obtener_resultado_importacion_sesion()
    errores = payload.get("errores", [])
    if error_index < 0 or error_index >= len(errores):
        flash("La fila solicitada ya no está disponible.", "warning")
        return redirect(url_for("ver_resultado_importacion"))

    error_entry = errores[error_index]
    if not error_entry.get("can_apply"):
        flash("Esa fila no tiene una sugerencia automática para aplicar.", "warning")
        return redirect(url_for("ver_resultado_importacion"))

    db = get_db()
    try:
        _aplicar_fila_corregida(db, error_entry, payload.get("contexto"))
        db.commit()
        errores.pop(error_index)
        payload["errores"] = errores
        payload["resumen"]["errores"] = len(errores)
        payload["resumen"]["corregidos_aplicados"] = payload["resumen"].get("corregidos_aplicados", 0) + 1
        actualizar_resultado_importacion_sesion(payload)
        flash("Se aplicó la sugerencia de la fila seleccionada.", "success")
    except Exception as exc:
        db.rollback()
        flash(f"No se pudo aplicar el cambio: {exc}", "danger")
    return redirect(url_for("ver_resultado_importacion"))


def aplicar_correccion_importacion_todos():
    """Aplica todas las sugerencias automáticas disponibles sobre las filas con error."""
    payload = obtener_resultado_importacion_sesion()
    errores = payload.get("errores", [])
    if not errores:
        flash("No hay filas pendientes para corregir.", "warning")
        return redirect(url_for("ver_resultado_importacion"))

    db = get_db()
    pendientes = []
    aplicados = 0
    for error_entry in errores:
        if not error_entry.get("can_apply"):
            pendientes.append(error_entry)
            continue
        try:
            _aplicar_fila_corregida(db, error_entry, payload.get("contexto"))
            aplicados += 1
        except Exception as exc:
            error_entry.setdefault("detalle", []).append(f"No se pudo aplicar automáticamente: {exc}")
            pendientes.append(error_entry)

    try:
        db.commit()
    except Exception as exc:
        db.rollback()
        flash(f"No se pudieron guardar los cambios: {exc}", "danger")
        return redirect(url_for("ver_resultado_importacion"))

    payload["errores"] = pendientes
    payload["resumen"]["errores"] = len(pendientes)
    payload["resumen"]["corregidos_aplicados"] = payload["resumen"].get("corregidos_aplicados", 0) + aplicados
    actualizar_resultado_importacion_sesion(payload)
    flash(f"Se aplicaron {aplicados} corrección(es) automáticas.", "success")
    return redirect(url_for("ver_resultado_importacion"))


def login():
    """Permite iniciar sesión con usuario o correo y fuerza cambio inicial si corresponde."""
    if session.get("user_id"):
        return redirect(url_for("home"))

    if request.method == "POST":
        identificador = normalizar_texto(request.form.get("usuario")).lower()
        password = request.form.get("password") or ""
        db = get_db()
        user = db.execute(
            "SELECT * FROM usuarios WHERE lower(usuario) = ? OR lower(correo_electronico) = ?",
            (identificador, identificador),
        ).fetchone()

        if not user or not check_password_hash(user["password_hash"], password):
            flash("Usuario o contraseña incorrectos.", "danger")
            return render_template("login.html")

        session.clear()
        session["user_id"] = user["id"]
        session["rol"] = user["rol"]
        flash(f"Bienvenido, {user['nombre']}.", "success")

        if int(user["debe_cambiar_password"] or 0) == 1:
            flash("Debes cambiar tu contraseña temporal antes de continuar.", "warning")
            return redirect(url_for("cambiar_password_inicial"))

        return redirect(url_for("home"))

    return render_template("login.html")


def registro():
    """Registra un usuario básico nuevo dentro del sistema."""
    if request.method == "POST":
        db = get_db()

        nombre = normalizar_texto(request.form.get("nombre"))
        apellido = normalizar_texto(request.form.get("apellido"))
        dojo = normalizar_texto(request.form.get("dojo"))
        ciudad = normalizar_texto(request.form.get("ciudad"))
        comuna = normalizar_texto(request.form.get("comuna"))
        correo_electronico = normalizar_texto(request.form.get("correo_electronico")).lower()
        usuario = normalizar_texto(request.form.get("usuario")).lower()
        logo_dojo = request.files.get("logo_dojo")

        if not all([nombre, apellido, dojo, ciudad, comuna, correo_electronico, usuario]):
            flash("Completa todos los campos obligatorios.", "danger")
            return render_template("registro.html")

        if not logo_dojo or not logo_dojo.filename:
            flash("Debes cargar el logo del dojo.", "danger")
            return render_template("registro.html")

        duplicado = db.execute(
            "SELECT id FROM usuarios WHERE lower(usuario) = ? OR lower(correo_electronico) = ?",
            (usuario, correo_electronico),
        ).fetchone()
        if duplicado:
            flash("Ya existe un usuario registrado con ese usuario o correo electrónico.", "danger")
            return render_template("registro.html")

        try:
            ruta_logo = guardar_logo_dojo_upload(logo_dojo, dojo)
        except Exception as exc:
            flash(str(exc), "danger")
            return render_template("registro.html")

        password_temporal = secrets.token_urlsafe(8)
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        try:
            db.execute(
                "INSERT OR IGNORE INTO clubes (nombre, ciudad, comuna, contacto, correo, creado_en, actualizado_en) VALUES (?, ?, ?, ?, ?, ?, ?)",
                (dojo, ciudad, comuna, f"{nombre} {apellido}", correo_electronico, now, now),
            )
            club = db.execute("SELECT id FROM clubes WHERE nombre = ?", (dojo,)).fetchone()
            club_id = club["id"] if club else None
            db.execute(
                """
                INSERT INTO usuarios (
                    nombre, apellido, dojo, ciudad, comuna, club_id,
                    correo_electronico, usuario, password_hash,
                    rol, estado_aprobacion, logo_dojo_path, debe_cambiar_password,
                    creado_en, actualizado_en
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    nombre, apellido, dojo, ciudad, comuna, club_id,
                    correo_electronico, usuario, generate_password_hash(password_temporal),
                    "pendiente", "pendiente", ruta_logo, 1, now, now,
                ),
            )
            db.commit()
        except Exception as exc:
            db.rollback()
            flash(f"No se pudo registrar el usuario: {exc}", "danger")
            return render_template("registro.html")

        try:
            if smtp_configurado():
                cuerpo = (
                    f"Hola {nombre},\n\n"
                    f"Tu usuario es: {usuario}\n"
                    f"Tu contraseña temporal es: {password_temporal}\n\n"
                    "Cuando ingreses al sistema deberás cambiar tu contraseña.\n"
                    "Tu cuenta quedará pendiente hasta que el administrador asigne tu rol."
                )
                enviar_correo(correo_electronico, "Acceso al sistema de torneos", cuerpo)
                flash("Usuario registrado correctamente. Se envió la contraseña temporal al correo electrónico. La cuenta queda pendiente de aprobación del administrador.", "success")
            else:
                flash(
                    f"Usuario registrado, pero el correo no está configurado. Contraseña temporal: {password_temporal}. La cuenta queda pendiente de aprobación del administrador.",
                    "warning",
                )
        except Exception as exc:
            flash(
                f"Usuario registrado, pero no fue posible enviar el correo: {exc}. Contraseña temporal: {password_temporal}. La cuenta queda pendiente de aprobación del administrador.",
                "warning",
            )

        ok_admin, detalle_admin = _notificar_admin_nuevo_usuario(db, nombre, apellido, usuario, dojo, correo_electronico)
        if ok_admin:
            flash("Se avisó al administrador que debe asignar el rol.", "info")
        else:
            flash(f"No se pudo avisar automáticamente al administrador: {detalle_admin}.", "warning")

        return redirect(url_for("login"))

    return render_template("registro.html")


def cambiar_password_inicial():
    """Obliga al usuario a reemplazar su contraseña temporal por una definitiva."""
    if not session.get("user_id"):
        flash("Debes iniciar sesión.", "warning")
        return redirect(url_for("login"))

    db = get_db()
    user = db.execute("SELECT * FROM usuarios WHERE id = ?", (session["user_id"],)).fetchone()
    if not user:
        session.clear()
        flash("La sesión no es válida.", "danger")
        return redirect(url_for("login"))

    if request.method == "POST":
        password_actual = request.form.get("password_actual", "")
        password_nueva = request.form.get("password_nueva", "")
        password_confirmar = request.form.get("password_confirmar", "")

        if not password_actual or not password_nueva or not password_confirmar:
            flash("Todos los campos son obligatorios.", "danger")
            return render_template("cambiar_password_inicial.html")
        if not check_password_hash(user["password_hash"], password_actual):
            flash("La contraseña actual no es correcta.", "danger")
            return render_template("cambiar_password_inicial.html")
        if len(password_nueva) < 8:
            flash("La nueva contraseña debe tener al menos 8 caracteres.", "danger")
            return render_template("cambiar_password_inicial.html")
        if password_nueva != password_confirmar:
            flash("La confirmación de la nueva contraseña no coincide.", "danger")
            return render_template("cambiar_password_inicial.html")
        if password_actual == password_nueva:
            flash("La nueva contraseña no puede ser igual a la actual.", "danger")
            return render_template("cambiar_password_inicial.html")

        db.execute(
            "UPDATE usuarios SET password_hash = ?, debe_cambiar_password = 0, actualizado_en = ? WHERE id = ?",
            (generate_password_hash(password_nueva), datetime.now().strftime("%Y-%m-%d %H:%M:%S"), user["id"]),
        )
        db.commit()
        flash("Tu contraseña fue actualizada correctamente.", "success")
        return redirect(url_for("home"))

    return render_template("cambiar_password_inicial.html")


def olvide_password():
    """Genera una contraseña temporal nueva y obliga cambio al siguiente ingreso."""
    if request.method == "POST":
        identificador = normalizar_texto(request.form.get("identificador")).lower()
        if not identificador:
            flash("Ingresa tu usuario o correo electrónico.", "danger")
            return render_template("olvide_password.html")

        db = get_db()
        user = db.execute(
            "SELECT * FROM usuarios WHERE lower(usuario) = ? OR lower(correo_electronico) = ?",
            (identificador, identificador),
        ).fetchone()
        if not user:
            flash("No existe un usuario con esos datos.", "danger")
            return render_template("olvide_password.html")
        if not normalizar_texto(user["correo_electronico"]):
            flash("El usuario no tiene correo electrónico registrado.", "danger")
            return render_template("olvide_password.html")

        password_temporal = secrets.token_urlsafe(8)
        db.execute(
            "UPDATE usuarios SET password_hash = ?, debe_cambiar_password = 1, actualizado_en = ? WHERE id = ?",
            (generate_password_hash(password_temporal), datetime.now().strftime("%Y-%m-%d %H:%M:%S"), user["id"]),
        )
        db.commit()

        try:
            if smtp_configurado():
                cuerpo = (
                    f"Hola {user['nombre']},\n\n"
                    f"Tu nueva contraseña temporal es: {password_temporal}\n\n"
                    "Cuando ingreses al sistema deberás cambiar tu contraseña."
                )
                enviar_correo(user["correo_electronico"], "Recuperación de acceso", cuerpo)
                flash("Se envió una nueva contraseña temporal a tu correo electrónico.", "success")
            else:
                flash(f"SMTP no configurado. Contraseña temporal: {password_temporal}", "warning")
        except Exception as exc:
            flash(f"No fue posible enviar el correo: {exc}. Contraseña temporal: {password_temporal}", "warning")

        return redirect(url_for("login"))

    return render_template("olvide_password.html")


def logout():
    """Cierra la sesión actual y vuelve a la pantalla de acceso."""
    session.clear()
    flash("Sesión cerrada correctamente.", "info")
    return redirect(url_for("login"))



@login_required
def home():
    """Muestra el panel principal con indicadores, accesos rápidos y torneos disponibles para usuarios básicos."""
    db = get_db()
    dashboard = obtener_dashboard_data(db)

    total_competidores = dashboard["global_metrics"]["total"]
    total_torneos = dashboard["global_metrics"]["torneos"]
    proximos_torneos = dashboard["proximos_torneos"]

    ultimos_competidores = db.execute(
        "SELECT * FROM competidores ORDER BY COALESCE(actualizado_en, creado_en) DESC, nombre ASC LIMIT 5"
    ).fetchall()

    es_admin_home = session.get("rol") == "admin"
    usuario_pendiente = session.get("rol") == "pendiente"

    total_usuarios = (
        db.execute("SELECT COUNT(*) AS total FROM usuarios").fetchone()["total"]
        if es_admin_home else None
    )

    torneos_con_alerta = (
        db.execute("SELECT COUNT(*) AS total FROM torneos WHERE notificaciones_activas = 1").fetchone()["total"]
        if es_admin_home else None
    )

    torneos_disponibles_basico = []
    if not es_admin_home and not usuario_pendiente:
        torneos_disponibles_basico = db.execute(
            """
            SELECT
                id,
                nombre_torneo,
                fecha_torneo
            FROM torneos
            ORDER BY COALESCE(fecha_torneo, '') DESC, id DESC
            """
        ).fetchall()

    return render_template(
        "home.html",
        total_competidores=total_competidores,
        total_torneos=total_torneos,
        proximos_torneos=proximos_torneos,
        ultimos_competidores=ultimos_competidores,
        total_usuarios=total_usuarios,
        torneos_con_alerta=torneos_con_alerta,
        global_metrics=dashboard["global_metrics"],
        torneos_disponibles_basico=torneos_disponibles_basico,
        es_admin=es_admin_home,
        usuario_pendiente_aprobacion=usuario_pendiente,
    )


@login_required
def index():

    """Lista competidores con búsqueda y filtros simples."""
    db = get_db()
    q = normalizar_texto(request.args.get("q"))
    filtro_dojo = normalizar_texto(request.args.get("dojo"))
    filtro_modalidad = normalizar_texto(request.args.get("modalidad"))

    query = "SELECT * FROM competidores WHERE 1=1"
    params = []
    if q:
        query += " AND (nombre LIKE ? OR dojo LIKE ? OR categoria_kata LIKE ? OR categoria_kumite LIKE ?)"
        like = f"%{q}%"
        params.extend([like, like, like, like])
    if filtro_dojo:
        query += " AND dojo = ?"
        params.append(filtro_dojo)
    if filtro_modalidad == "kata":
        query += " AND kata = 'SI'"
    elif filtro_modalidad == "kumite":
        query += " AND kumite = 'SI'"
    query += " ORDER BY nombre ASC"

    competidores = db.execute(query, params).fetchall()
    dojos = db.execute("SELECT DISTINCT dojo FROM competidores WHERE dojo IS NOT NULL AND dojo != '' ORDER BY dojo ASC").fetchall()
    total = db.execute("SELECT COUNT(*) AS total FROM competidores").fetchone()["total"]
    return render_template("index.html", competidores=competidores, dojos=dojos, total=total, q=q, filtro_dojo=filtro_dojo, filtro_modalidad=filtro_modalidad)


@login_required
def nuevo():
    """Crea un competidor individual desde el formulario principal."""
    db = get_db()
    torneo_id = request.args.get("torneo_id", type=int)
    torneo_config = None
    if torneo_id:
        torneo_config = db.execute(
            "SELECT id, kata_activo, kumite_activo, categorias_extra FROM torneos WHERE id = ?",
            (torneo_id,),
        ).fetchone()
    if request.method == "POST":
        data = preparar_competidor_form_data(request.form)
        if not data["nombre"]:
            flash("El nombre es obligatorio.", "danger")
            contexto_form = _form_context(db, data, "Crear")
            if torneo_config:
                if not torneo_config["kata_activo"]:
                    contexto_form["categorias_kata_filtradas"] = []
                    contexto_form["categorias_kata"] = []
                if not torneo_config["kumite_activo"]:
                    contexto_form["categorias_kumite_filtradas"] = []
                    contexto_form["categorias_kumite"] = []
            return render_template("form.html", torneo_config=torneo_config, torneo_id=torneo_id, **contexto_form)

        errores = validar_competidor_data(db, data)
        if errores:
            for error in errores:
                flash(error, "danger")
            contexto_form = _form_context(db, data, "Crear")
            if torneo_config:
                if not torneo_config["kata_activo"]:
                    contexto_form["categorias_kata_filtradas"] = []
                    contexto_form["categorias_kata"] = []
                if not torneo_config["kumite_activo"]:
                    contexto_form["categorias_kumite_filtradas"] = []
                    contexto_form["categorias_kumite"] = []
            return render_template("form.html", torneo_config=torneo_config, torneo_id=torneo_id, **contexto_form)

        competidor_id = insertar_competidor(db, data)
        if torneo_id:
            asignar_competidor_a_torneo(db, torneo_id, competidor_id)
        db.commit()
        flash("Competidor guardado correctamente.", "success")
        return redirect(url_for("index"))
    contexto_form = _form_context(db, None, "Crear")
    if torneo_config:
        if not torneo_config["kata_activo"]:
            contexto_form["categorias_kata_filtradas"] = []
            contexto_form["categorias_kata"] = []
        if not torneo_config["kumite_activo"]:
            contexto_form["categorias_kumite_filtradas"] = []
            contexto_form["categorias_kumite"] = []
    return render_template("form.html", torneo_config=torneo_config, torneo_id=torneo_id, **contexto_form)


@login_required
def editar(item_id):
    """Edita un competidor existente."""
    db = get_db()
    item = db.execute("SELECT * FROM competidores WHERE id = ?", (item_id,)).fetchone()
    if not item:
        flash("Competidor no encontrado.", "danger")
        return redirect(url_for("index"))

    if request.method == "POST":
        ahora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        data = preparar_competidor_form_data(request.form)
        if not data["nombre"]:
            flash("El nombre es obligatorio.", "danger")
            return render_template("form.html", **_form_context(db, data, "Editar"))

        errores = validar_competidor_data(db, data)
        if errores:
            for error in errores:
                flash(error, "danger")
            return render_template("form.html", **_form_context(db, data, "Editar"))

        db.execute(
            """
            UPDATE competidores
            SET nombre=?, rut=?, fecha_nacimiento=?, edad=?, peso=?, sexo=?, categoria_kata=?, categoria_kumite=?, kata=?, kumite=?, dojo=?, actualizado_en=?
            WHERE id=?
            """,
            (
                data["nombre"], data.get("rut", ""), data.get("fecha_nacimiento", ""), data["edad"], data["peso"], data["sexo"], data["categoria_kata"], data["categoria_kumite"],
                data["kata"], data["kumite"], data["dojo"], ahora, item_id,
            )
        )
        db.commit()
        flash("Competidor actualizado correctamente.", "success")
        return redirect(url_for("index"))

    return render_template("form.html", **_form_context(db, item, "Editar"))


@login_required
def eliminar(item_id):
    """Elimina un competidor del padrón general."""
    db = get_db()
    db.execute("DELETE FROM competidores WHERE id = ?", (item_id,))
    db.commit()
    flash("Competidor eliminado.", "warning")
    return redirect(url_for("index"))


@login_required
def subir_excel():
    """Importa competidores en lote desde un archivo Excel o CSV."""
    if request.method == "POST":
        archivo = request.files.get("archivo")
        if not archivo or archivo.filename == "":
            flash("Debes seleccionar un archivo Excel o CSV.", "danger")
            return redirect(url_for("subir_excel"))
        nombre = archivo.filename.lower()
        try:
            df = pd.read_csv(archivo) if nombre.endswith(".csv") else pd.read_excel(archivo)
            df = preparar_dataframe_importacion(df)
            db = get_db()
            insertados = 0
            errores = []
            autocorregidos = 0
            for idx, row in df.iterrows():
                fila = preparar_competidor_form_data(row.to_dict())
                ajuste = autocorregir_categorias_competidor(db, fila)
                fila = ajuste["data"]
                if ajuste["cambios"]:
                    autocorregidos += 1
                fila_errores = validar_competidor_data(db, fila)
                if fila_errores:
                    errores.append(
                        construir_error_importacion(
                            fila=idx + 2,
                            nombre=fila.get("nombre", "Sin nombre"),
                            detalle=list(fila_errores),
                            row_data=fila,
                            sugerencias_map=ajuste.get("sugerencias_map"),
                            valores_originales=ajuste.get("valores_originales"),
                        )
                    )
                    continue
                insertar_competidor(db, fila)
                insertados += 1
            db.commit()

            if errores:
                payload = {
                    "titulo": "Resultado de importación",
                    "subtitulo": "Competidores generales",
                    "resumen": {"insertados": insertados, "errores": len(errores), "autocorregidos": autocorregidos, "corregidos_aplicados": 0},
                    "errores": errores,
                    "download_url": url_for("descargar_errores_importacion"),
                    "volver_url": url_for("subir_excel"),
                    "volver_texto": "Volver a importar",
                    "destino_url": url_for("index"),
                    "destino_texto": "Ir a competidores",
                    "contexto": {"scope": "general"},
                    "nombre_archivo_errores": "errores_importacion_competidores.xlsx",
                }
                guardar_resultado_importacion_en_sesion(payload)
                return redirect(url_for("ver_resultado_importacion"))

            payload = {
                "titulo": "Resultado de importación",
                "subtitulo": "Competidores generales",
                "resumen": {
                    "insertados": insertados,
                    "errores": len(errores),
                    "autocorregidos": autocorregidos,
                    "corregidos_aplicados": 0,
                },
                "errores": errores,
                "download_url": url_for("descargar_errores_importacion"),
                "volver_url": url_for("subir_excel"),
                "volver_texto": "Volver a importar",
                "destino_url": url_for("index"),
                "destino_texto": "Ir a competidores",
                "contexto": {"scope": "general"},
                "nombre_archivo_errores": "errores_importacion_competidores.xlsx",
            }
            guardar_resultado_importacion_en_sesion(payload)
            return redirect(url_for("ver_resultado_importacion"))
        except Exception as exc:
            flash(f"No se pudo procesar el archivo: {exc}", "danger")
            return redirect(url_for("subir_excel"))
    return render_template("upload.html")


@login_required
def descargar_errores_importacion():
    """Descarga en Excel el último lote de filas con error de importación."""
    df = dataframe_errores_importacion()
    if df.empty:
        flash("No hay errores recientes para descargar.", "warning")
        return redirect(url_for("home"))
    output = generar_excel_en_memoria(df, "Errores")
    filename = session.get("last_import_errors_filename", "errores_importacion.xlsx")
    return enviar_archivo_compatible(output, filename, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@admin_required
def exportar():
    """Exporta todos los competidores del sistema a un archivo Excel."""
    db = get_db()
    rows = db.execute(
        "SELECT nombre AS 'Nombre', rut AS 'Rut', fecha_nacimiento AS 'Fecha Nacimiento', edad AS 'Edad', peso AS 'Peso', sexo AS 'Sexo', categoria_kata AS 'Categoria Kata', categoria_kumite AS 'Categoria Kumite', kata AS 'Kata', kumite AS 'Kumite', dojo AS 'Dojo' FROM competidores ORDER BY nombre ASC"
    ).fetchall()
    df = pd.DataFrame([dict(r) for r in rows])
    output = generar_excel_en_memoria(df, "Competidores")
    return enviar_archivo_compatible(output, "competidores_karate.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@admin_required
def categorias():
    """Administra el catálogo de categorías de Kata y Kumite con paginación."""
    db = get_db()
    editar_id = request.args.get("editar_id", type=int)
    categoria_edicion = None
    if editar_id:
        categoria_edicion = db.execute(
            "SELECT * FROM categorias_competencia WHERE id = ?",
            (editar_id,),
        ).fetchone()
        if not categoria_edicion:
            flash("La categoría solicitada no existe.", "warning")

    per_page = 10
    kata_page = max(request.args.get("kata_page", 1, type=int), 1)
    kumite_page = max(request.args.get("kumite_page", 1, type=int), 1)

    total_kata = db.execute(
        "SELECT COUNT(*) AS total FROM categorias_competencia WHERE modalidad = 'KATA' AND activo = 1"
    ).fetchone()["total"]
    total_kumite = db.execute(
        "SELECT COUNT(*) AS total FROM categorias_competencia WHERE modalidad = 'KUMITE' AND activo = 1"
    ).fetchone()["total"]

    kata_pages = max((total_kata + per_page - 1) // per_page, 1)
    kumite_pages = max((total_kumite + per_page - 1) // per_page, 1)

    kata_page = min(kata_page, kata_pages)
    kumite_page = min(kumite_page, kumite_pages)

    categorias_kata = db.execute(
        """
        SELECT *
        FROM categorias_competencia
        WHERE modalidad = 'KATA' AND activo = 1
        ORDER BY nombre ASC
        LIMIT ? OFFSET ?
        """,
        (per_page, (kata_page - 1) * per_page),
    ).fetchall()

    categorias_kumite = db.execute(
        """
        SELECT *
        FROM categorias_competencia
        WHERE modalidad = 'KUMITE' AND activo = 1
        ORDER BY nombre ASC
        LIMIT ? OFFSET ?
        """,
        (per_page, (kumite_page - 1) * per_page),
    ).fetchall()

    return render_template(
        "categorias.html",
        categoria_edicion=categoria_edicion,
        categorias_kata=categorias_kata,
        categorias_kumite=categorias_kumite,
        total_kata=total_kata,
        total_kumite=total_kumite,
        kata_page=kata_page,
        kumite_page=kumite_page,
        kata_pages=kata_pages,
        kumite_pages=kumite_pages,
    )


@admin_required
def guardar_categoria():
    """Crea o actualiza una categoría del catálogo de competencia."""
    db = get_db()
    categoria_id = request.form.get("categoria_id", type=int)
    modalidad = request.form.get("modalidad")
    nombre = request.form.get("nombre")
    tipo_categoria = request.form.get("tipo_categoria")
    edad_desde = request.form.get("edad_desde")
    edad_hasta = request.form.get("edad_hasta")

    try:
        guardar_categoria_catalogo(
            db,
            modalidad,
            nombre,
            categoria_id=categoria_id,
            tipo_categoria=tipo_categoria,
            edad_desde=edad_desde,
            edad_hasta=edad_hasta,
        )
        db.commit()
        flash("Categoría guardada correctamente.", "success")
    except Exception as exc:
        db.rollback()
        flash(str(exc), "danger")
    return redirect(url_for("categorias"))


@admin_required
def eliminar_categoria(categoria_id):
    """Marca una categoría como inactiva para evitar su uso futuro."""
    db = get_db()
    db.execute(
        "UPDATE categorias_competencia SET activo = 0, actualizado_en = ? WHERE id = ?",
        (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), categoria_id),
    )
    db.commit()
    flash("Categoría desactivada correctamente.", "warning")
    return redirect(url_for("categorias"))


@admin_required
def importar_categorias():
    """Importa un catálogo de categorías de Kata o Kumite desde archivo."""
    modalidad = normalizar_texto(request.form.get("modalidad_importar") or request.form.get("modalidad")).upper()
    archivo = request.files.get("archivo_categorias") or request.files.get("archivo_niveles") or request.files.get("archivo")
    if modalidad not in ["KATA", "KUMITE"]:
        flash("Debes seleccionar una modalidad válida.", "danger")
        return redirect(url_for("categorias"))
    if not archivo or archivo.filename == "":
        flash("Debes seleccionar un archivo para importar categorías.", "danger")
        return redirect(url_for("categorias"))

    try:
        df = pd.read_csv(archivo) if archivo.filename.lower().endswith(".csv") else pd.read_excel(archivo)
        categorias_extraidas = preparar_dataframe_categorias(df)
        db = get_db()
        for nombre_categoria in categorias_extraidas:
            guardar_categoria_catalogo(db, modalidad, nombre_categoria)
        db.commit()
        flash(f"Se importaron {len(categorias_extraidas)} categorías para {modalidad}.", "success")
    except Exception as exc:
        flash(f"No se pudieron importar las categorías: {exc}", "danger")
    return redirect(url_for("categorias"))


# Alias históricos para mantener compatibilidad con plantillas o enlaces antiguos.
niveles = categorias
guardar_nivel = guardar_categoria
eliminar_nivel = eliminar_categoria
importar_niveles = importar_categorias


@admin_required
def torneos():
    """Lista torneos registrados y su información principal."""
    db = get_db()
    rows = db.execute("SELECT *, cantidad_participantes AS asignados FROM torneos ORDER BY COALESCE(fecha_torneo, '9999-12-31') ASC, nombre_torneo ASC").fetchall()
    return render_template("torneos.html", torneos=rows)


@admin_required
def nuevo_torneo():
    """Crea un torneo nuevo y permite asignar competidores existentes o nuevos."""
    db = get_db()
    competidores = db.execute("SELECT * FROM competidores ORDER BY nombre ASC").fetchall()
    if request.method == "POST":
        try:
            torneo_id, resumen = guardar_torneo_y_asignaciones(db, creado_por_usuario_id=session.get("user_id"))
            db.commit()
            flash(f"Torneo creado correctamente. Asignados: {resumen['asignados']}. Nuevos: {resumen['creados']}. Actualizados: {resumen['actualizados']}.", "success")
            return redirect(url_for("ver_torneo", torneo_id=torneo_id))
        except Exception as exc:
            db.rollback()
            flash(str(exc), "danger")
    return render_template("torneo_form.html", torneo=None, competidores=competidores, seleccionados=[], categorias_kata=opciones_categoria_kata(db), categorias_kumite=opciones_categoria_kumite(db), niveles_kata=opciones_categoria_kata(db), niveles_kumite=opciones_categoria_kumite(db))


@login_required
def ver_torneo(torneo_id):
    """Muestra el detalle de un torneo y sus competidores asignados."""
    db = get_db()
    torneo = db.execute("SELECT * FROM torneos WHERE id = ?", (torneo_id,)).fetchone()
    if not torneo:
        flash("El torneo no existe.", "danger")
        return redirect(url_for("torneos") if session.get("rol") == "admin" else url_for("solicitar_torneo"))
    if session.get("rol") != "admin" and torneo["creado_por_usuario_id"] != session.get("user_id") and not tiene_permiso_menu("torneos"):
        flash("No tienes permisos para ver este torneo.", "danger")
        return redirect(url_for("home"))
    competidores = db.execute(
        """
        SELECT c.*
        FROM competidores c
        INNER JOIN torneo_competidores tc ON tc.competidor_id = c.id
        WHERE tc.torneo_id = ?
        ORDER BY c.nombre ASC
        """,
        (torneo_id,),
    ).fetchall()
    todos = db.execute("SELECT * FROM competidores ORDER BY nombre ASC").fetchall()
    metricas_torneo = obtener_dashboard_data(db, torneo_id)["torneo_metrics"]
    vista_previa_llaves = obtener_vista_previa_llaves_torneo(db, torneo_id)
    vista_previa_llaves = obtener_vista_previa_llaves_torneo(db, torneo_id)
    cantidad_categorias = vista_previa_llaves["total_llaves"] if isinstance(vista_previa_llaves, dict) else len(vista_previa_llaves) if vista_previa_llaves else 0
    alertas_categorias = detectar_categorias_pocas_y_fusiones(db, torneo_id)
    medallero_torneo = obtener_medallero(db, torneo_id)
    ranking_torneo = obtener_ranking_dojos(db, torneo_id)
    return render_template("torneo_detalle.html", torneo=torneo, participantes=competidores, todos_competidores=todos, categorias_kata=opciones_categoria_kata(db), categorias_kumite=opciones_categoria_kumite(db), niveles_kata=opciones_categoria_kata(db), niveles_kumite=opciones_categoria_kumite(db), smtp_configurado=smtp_configurado(), metricas_torneo=metricas_torneo, cantidad_categorias=cantidad_categorias, alertas_categorias=alertas_categorias, medallero_torneo=medallero_torneo, ranking_torneo=ranking_torneo)


@admin_required
def editar_torneo(torneo_id):
    """Edita la información general de un torneo y sus asignaciones."""
    db = get_db()
    torneo = db.execute("SELECT * FROM torneos WHERE id = ?", (torneo_id,)).fetchone()
    if not torneo:
        flash("El torneo no existe.", "danger")
        return redirect(url_for("torneos"))

    competidores = db.execute("SELECT * FROM competidores ORDER BY nombre ASC").fetchall()
    seleccionados = [row["competidor_id"] for row in db.execute("SELECT competidor_id FROM torneo_competidores WHERE torneo_id = ?", (torneo_id,)).fetchall()]

    if request.method == "POST":
        try:
            torneo_id, resumen = guardar_torneo_y_asignaciones(db, torneo_id=torneo_id)
            db.commit()
            flash(f"Torneo actualizado. Asignados: {resumen['asignados']}. Nuevos: {resumen['creados']}. Actualizados: {resumen['actualizados']}.", "success")
            return redirect(url_for("ver_torneo", torneo_id=torneo_id))
        except Exception as exc:
            db.rollback()
            flash(str(exc), "danger")
    return render_template("torneo_form.html", torneo=torneo, competidores=competidores, seleccionados=seleccionados, categorias_kata=opciones_categoria_kata(db), categorias_kumite=opciones_categoria_kumite(db), niveles_kata=opciones_categoria_kata(db), niveles_kumite=opciones_categoria_kumite(db))


@admin_required
def eliminar_torneo(torneo_id):
    """Elimina un torneo y sus asignaciones relacionadas."""
    db = get_db()
    db.execute("DELETE FROM torneos WHERE id = ?", (torneo_id,))
    db.commit()
    flash("Torneo eliminado correctamente.", "warning")
    return redirect(url_for("torneos"))


@login_required
def solicitar_torneo():
    """Permite a un usuario básico enviar una solicitud de creación de torneo."""
    if session.get("rol") == "admin":
        return redirect(url_for("nuevo_torneo"))
    if request.method == "POST":
        nombre_torneo = normalizar_texto(request.form.get("nombre_torneo"))
        fecha_torneo = normalizar_texto(request.form.get("fecha_torneo"))
        cantidad_participantes = request.form.get("cantidad_participantes", type=int) or 0
        sensei = normalizar_texto(request.form.get("sensei_responsable"))
        telefono = normalizar_texto(request.form.get("telefono_sensei_responsable"))
        correo_sensei = normalizar_texto(request.form.get("correo_sensei_responsable"))
        if not nombre_torneo:
            flash("El nombre del torneo es obligatorio.", "danger")
            return render_template("torneo_solicitud_form.html")
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        db = get_db()
        db.execute(
            """
            INSERT INTO torneo_solicitudes (usuario_id, nombre_torneo, fecha_torneo, cantidad_participantes, sensei_responsable, telefono_sensei_responsable, correo_sensei_responsable, estado, creado_en, actualizado_en)
            VALUES (?, ?, ?, ?, ?, ?, ?, 'pendiente', ?, ?)
            """,
            (session.get("user_id"), nombre_torneo, fecha_torneo, cantidad_participantes, sensei, telefono, correo_sensei, now, now),
        )
        db.commit()
        flash("Tu solicitud de torneo fue enviada al administrador.", "success")
        return redirect(url_for("solicitar_torneo"))
    db = get_db()
    solicitudes_propias = db.execute(
        """
        SELECT ts.*, t.nombre_torneo AS torneo_aprobado_nombre
        FROM torneo_solicitudes ts
        LEFT JOIN torneos t ON t.id = ts.torneo_id
        WHERE ts.usuario_id = ?
        ORDER BY ts.creado_en DESC
        """,
        (session.get("user_id"),),
    ).fetchall()
    return render_template("torneo_solicitud_form.html", solicitudes_propias=solicitudes_propias)


@admin_required
def solicitudes_torneo():
    """Lista solicitudes de torneos para aprobación o rechazo por un administrador."""
    db = get_db()
    solicitudes = db.execute(
        """
        SELECT ts.*, u.nombre, u.apellido, u.dojo, u.logo_dojo_path, u.correo_electronico
        FROM torneo_solicitudes ts
        INNER JOIN usuarios u ON u.id = ts.usuario_id
        ORDER BY CASE ts.estado WHEN 'pendiente' THEN 0 WHEN 'aprobada' THEN 1 ELSE 2 END, COALESCE(ts.fecha_torneo, '9999-12-31') ASC, ts.creado_en DESC
        """
    ).fetchall()
    return render_template("solicitudes_torneo.html", solicitudes=solicitudes)


@admin_required
def resolver_solicitud_torneo(solicitud_id):
    """Aprueba o rechaza una solicitud de torneo; al aprobarla crea el torneo real."""
    accion = normalizar_texto(request.form.get("accion")).lower()
    observacion = normalizar_texto(request.form.get("observacion_admin"))
    db = get_db()
    solicitud = db.execute("SELECT * FROM torneo_solicitudes WHERE id = ?", (solicitud_id,)).fetchone()
    if not solicitud:
        flash("La solicitud no existe.", "danger")
        return redirect(url_for("solicitudes_torneo"))
    if solicitud["estado"] != "pendiente":
        flash("La solicitud ya fue resuelta.", "warning")
        return redirect(url_for("solicitudes_torneo"))
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    if accion == "aprobar":
        cur = db.execute(
            """
            INSERT INTO torneos (nombre_torneo, fecha_torneo, cantidad_participantes, sensei_responsable, telefono_sensei_responsable, correo_sensei_responsable, creado_por_usuario_id, creado_en, actualizado_en)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (solicitud["nombre_torneo"], solicitud["fecha_torneo"], solicitud["cantidad_participantes"], solicitud["sensei_responsable"], solicitud["telefono_sensei_responsable"], solicitud["correo_sensei_responsable"], solicitud["usuario_id"], now, now),
        )
        torneo_id = cur.lastrowid
        db.execute(
            "UPDATE torneo_solicitudes SET estado='aprobada', observacion_admin=?, torneo_id=?, resuelto_en=?, resuelto_por=?, actualizado_en=? WHERE id=?",
            (observacion, torneo_id, now, session.get("user_id"), now, solicitud_id),
        )
        db.commit()
        flash("Solicitud aprobada y torneo creado correctamente.", "success")
        return redirect(url_for("ver_torneo", torneo_id=torneo_id))

    db.execute(
        "UPDATE torneo_solicitudes SET estado='rechazada', observacion_admin=?, resuelto_en=?, resuelto_por=?, actualizado_en=? WHERE id=?",
        (observacion, now, session.get("user_id"), now, solicitud_id),
    )
    db.commit()
    flash("Solicitud de torneo rechazada.", "warning")
    return redirect(url_for("solicitudes_torneo"))


@admin_required
def subir_excel_torneo(torneo_id):
    """Importa competidores directamente a un torneo específico."""
    db = get_db()
    torneo = db.execute("SELECT * FROM torneos WHERE id = ?", (torneo_id,)).fetchone()
    if not torneo:
        flash("El torneo no existe.", "danger")
        return redirect(url_for("torneos"))

    archivo = request.files.get("archivo")
    if not archivo or archivo.filename == "":
        flash("Debes seleccionar un archivo Excel o CSV.", "danger")
        return redirect(url_for("ver_torneo", torneo_id=torneo_id))

    try:
        df = pd.read_csv(archivo) if archivo.filename.lower().endswith(".csv") else pd.read_excel(archivo)
        df = preparar_dataframe_importacion(df)
        resumen = importar_competidores_a_torneo_desde_dataframe(db, torneo_id, df)
        db.commit()

        mensaje = f"Importación completada. Creados: {resumen['creados']}. Actualizados: {resumen['actualizados']}. Nuevos en torneo: {resumen['asignados_nuevos']}."
        errores_formateados = resumen["errores"]
        if errores_formateados:
            payload = {
                "titulo": "Resultado de importación del torneo",
                "subtitulo": f"Torneo: {torneo['nombre_torneo']}",
                "resumen": {
                    "creados": resumen["creados"],
                    "actualizados": resumen["actualizados"],
                    "asignados_nuevos": resumen["asignados_nuevos"],
                    "total_torneo": resumen["total_torneo"],
                    "errores": len(errores_formateados),
                    "corregidos_aplicados": 0,
                },
                "errores": errores_formateados,
                "download_url": url_for("descargar_errores_importacion"),
                "volver_url": url_for("ver_torneo", torneo_id=torneo_id),
                "volver_texto": "Volver al torneo",
                "destino_url": url_for("ver_torneo", torneo_id=torneo_id),
                "destino_texto": "Ir al detalle del torneo",
                "contexto": {"scope": "torneo", "torneo_id": torneo_id},
                "nombre_archivo_errores": f"errores_importacion_torneo_{torneo_id}.xlsx",
            }
            guardar_resultado_importacion_en_sesion(payload)
            return redirect(url_for("ver_resultado_importacion"))
        flash(mensaje, "success")
    except Exception as exc:
        db.rollback()
        flash(f"No se pudo importar el archivo al torneo: {exc}", "danger")
    return redirect(url_for("ver_torneo", torneo_id=torneo_id))


@admin_required
def exportar_torneo(torneo_id):
    """Exporta solo los competidores asociados al torneo indicado."""
    db = get_db()
    torneo = db.execute("SELECT * FROM torneos WHERE id = ?", (torneo_id,)).fetchone()
    if not torneo:
        flash("El torneo no existe.", "danger")
        return redirect(url_for("torneos"))
    rows = db.execute(
        """
        SELECT c.nombre, c.edad, c.peso, c.sexo, c.categoria_kata AS 'Categoria Kata',
               c.categoria_kumite AS 'Categoria Kumite', c.kata AS Kata, c.kumite AS Kumite, c.dojo AS Dojo
        FROM competidores c
        INNER JOIN torneo_competidores tc ON tc.competidor_id = c.id
        WHERE tc.torneo_id = ?
        ORDER BY c.nombre ASC
        """,
        (torneo_id,),
    ).fetchall()
    df = pd.DataFrame([dict(row) for row in rows])
    output = generar_excel_en_memoria(df, "Competidores Torneo")
    nombre_limpio = re.sub(r"[^A-Za-z0-9_-]+", "_", normalizar_texto(torneo["nombre_torneo"])).strip("_") or "torneo"
    nombre_archivo = f"{nombre_limpio}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    return enviar_archivo_compatible(output, nombre_archivo, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")




@admin_required
def vista_previa_llaves_torneo(torneo_id):
    """Muestra una vista previa web de las llaves del torneo antes de exportarlas."""
    db = get_db()
    modalidad = request.args.get("modalidad", "")
    categoria = request.args.get("categoria", "")
    try:
        preview_data = obtener_vista_previa_llaves_torneo(db, torneo_id, modalidad_filtro=modalidad, categoria_filtro=categoria)
        return render_template("llaves_preview.html", **preview_data)
    except Exception as exc:
        flash(f"No fue posible previsualizar las llaves: {exc}", "danger")
        return redirect(url_for("ver_torneo", torneo_id=torneo_id))


@admin_required
def exportar_llaves_torneo(torneo_id):
    """Exporta en un archivo ZIP las llaves del torneo agrupadas por modalidad y categoría."""
    db = get_db()
    torneo = db.execute("SELECT * FROM torneos WHERE id = ?", (torneo_id,)).fetchone()
    if not torneo:
        flash("El torneo no existe.", "danger")
        return redirect(url_for("torneos"))
    try:
        output, cantidad_archivos = generar_zip_llaves_torneo(db, torneo_id)
        nombre_limpio = re.sub(r"[^A-Za-z0-9_-]+", "_", normalizar_texto(torneo["nombre_torneo"])).strip("_") or "torneo"
        nombre_archivo = f"llaves_{nombre_limpio}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.zip"
        return enviar_archivo_compatible(output, nombre_archivo, "application/zip")
    except Exception as exc:
        flash(f"No fue posible generar las llaves: {exc}", "danger")
        return redirect(url_for("ver_torneo", torneo_id=torneo_id))


@admin_required
def generar_combates_torneo_view(torneo_id):
    """Regenera todos los combates del torneo a partir de las llaves actuales."""
    db = get_db()
    torneo = db.execute("SELECT * FROM torneos WHERE id = ?", (torneo_id,)).fetchone()
    if not torneo:
        flash("El torneo no existe.", "danger")
        return redirect(url_for("torneos"))
    try:
        total = generar_combates_torneo(db, torneo_id)
        db.commit()
        flash(f"Se regeneraron {total} combate(s) para el torneo.", "success")
    except Exception as exc:
        db.rollback()
        flash(f"No fue posible generar los combates: {exc}", "danger")
    return redirect(url_for("combates_torneo", torneo_id=torneo_id))


@login_required
def combates_torneo(torneo_id):
    """Muestra los combates del torneo organizados por modalidad, categoría y ronda."""
    db = get_db()
    torneo = db.execute("SELECT * FROM torneos WHERE id = ?", (torneo_id,)).fetchone()
    if not torneo:
        flash("El torneo no existe.", "danger")
        return redirect(url_for("torneos"))
    grouped = obtener_combates_torneo(db, torneo_id)
    return render_template("combates.html", torneo=torneo, grupos=grouped)


@login_required
def guardar_resultado_combate_view(combate_id):
    """Guarda el ganador de un combate y avanza automáticamente la llave."""
    db = get_db()
    combate = db.execute("SELECT * FROM combates WHERE id = ?", (combate_id,)).fetchone()
    if not combate:
        flash("El combate no existe.", "danger")
        return redirect(url_for("torneos"))
    ganador_id = request.form.get("ganador_id", type=int)
    try:
        registrar_resultado_combate(db, combate_id, ganador_id)
        db.commit()
        flash("Resultado guardado y llave actualizada.", "success")
    except Exception as exc:
        db.rollback()
        flash(f"No fue posible guardar el resultado: {exc}", "danger")
    return redirect(url_for("combates_torneo", torneo_id=combate["torneo_id"]))


def torneo_live(torneo_id):
    """Muestra una vista pública tipo TV con los combates del torneo."""
    db = get_db()
    torneo = db.execute("SELECT * FROM torneos WHERE id = ?", (torneo_id,)).fetchone()
    if not torneo:
        flash("El torneo no existe.", "danger")
        return redirect(url_for("root"))
    live = obtener_resumen_live(db, torneo_id)
    medallero = obtener_medallero(db, torneo_id)
    return render_template("torneo_live.html", torneo=torneo, grupos=live["grupos"], historial=live["historial"], proximo=live["proximo"], medallero=medallero)


def portal_publico_torneo(torneo_id):
    """Entrega un portal externo simple con participantes, métricas y acceso a la vista en vivo."""
    db = get_db()
    torneo = db.execute("SELECT * FROM torneos WHERE id = ?", (torneo_id,)).fetchone()
    if not torneo:
        flash("El torneo no existe.", "danger")
        return redirect(url_for("root"))
    participantes = db.execute(
        """
        SELECT c.*
        FROM competidores c
        INNER JOIN torneo_competidores tc ON tc.competidor_id = c.id
        WHERE tc.torneo_id = ?
        ORDER BY c.nombre ASC
        """,
        (torneo_id,),
    ).fetchall()
    dashboard_data = obtener_dashboard_data(db, torneo_id=torneo_id)
    return render_template(
        "portal_publico.html",
        torneo=torneo,
        participantes=participantes,
        resumen=dashboard_data["torneo_metrics"],
    )


@admin_required
def exportar_diplomas_torneo(torneo_id):
    """Descarga diplomas de participación o premiación del torneo."""
    db = get_db()
    torneo = db.execute("SELECT * FROM torneos WHERE id = ?", (torneo_id,)).fetchone()
    if not torneo:
        flash("El torneo no existe.", "danger")
        return redirect(url_for("torneos"))
    try:
        plantilla = request.args.get("plantilla", "clasica")
        modo = request.args.get("modo", "pdf")
        nombre_limpio = re.sub(r"[^A-Za-z0-9_-]+", "_", normalizar_texto(torneo["nombre_torneo"])).strip("_") or "torneo"
        fecha_zip = datetime.now().strftime('%Y%m%d_%H%M%S')
        if modo == "categoria":
            output, _ = generar_diplomas_torneo_zip_por_categoria(db, torneo_id, plantilla=plantilla)
            return enviar_archivo_compatible(output, f"diplomas_participacion_por_categoria_{nombre_limpio}_{fecha_zip}.zip", "application/zip")
        if modo == "lugares":
            output = generar_diplomas_lugares_torneo_pdf(db, torneo_id, plantilla=plantilla)
            return enviar_archivo_compatible(output, f"diplomas_lugares_{nombre_limpio}_{fecha_zip}.pdf", "application/pdf")
        if modo == "todo":
            output, _ = generar_diplomas_torneo_zip_por_categoria(db, torneo_id, plantilla=plantilla, incluir_lugares=True)
            return enviar_archivo_compatible(output, f"diplomas_participacion_y_lugares_{nombre_limpio}_{fecha_zip}.zip", "application/zip")
        output = generar_diplomas_torneo_pdf(db, torneo_id, plantilla=plantilla)
        return enviar_archivo_compatible(output, f"diplomas_participacion_{nombre_limpio}_{fecha_zip}.pdf", "application/pdf")
    except Exception as exc:
        flash(f"No fue posible generar los diplomas: {exc}", "danger")
        return redirect(url_for("ver_torneo", torneo_id=torneo_id))



@admin_required
def dashboard():
    """Muestra un dashboard ejecutivo con métricas globales y por torneo."""
    db = get_db()
    torneo_id = request.args.get("torneo_id", type=int)
    dashboard_data = obtener_dashboard_data(db, torneo_id=torneo_id)
    dashboard_data["ranking_global"] = obtener_ranking_dojos(db)
    dashboard_data["ranking_torneo"] = obtener_ranking_dojos(db, torneo_id) if torneo_id else []
    dashboard_data["medallero_global"] = obtener_medallero(db)
    dashboard_data["medallero_torneo"] = obtener_medallero(db, torneo_id) if torneo_id else []
    return render_template("dashboard.html", torneo_id=torneo_id, **dashboard_data)


@admin_required
def estadisticas_torneos():
    """Genera estadísticas básicas para un torneo seleccionado."""
    db = get_db()
    dashboard_data = obtener_dashboard_data(db, torneo_id=request.args.get("torneo_id", type=int))
    return render_template("estadisticas.html", torneos=dashboard_data["torneos"], torneo=dashboard_data["torneo"], resumen=dashboard_data["torneo_metrics"], torneo_id=request.args.get("torneo_id", type=int))


@admin_required
def notificaciones_torneos():
    """Muestra el panel de control de avisos previos a torneos."""
    db = get_db()
    torneos_rows = db.execute("SELECT *, cantidad_participantes AS asignados FROM torneos ORDER BY COALESCE(fecha_torneo, '9999-12-31') ASC, nombre_torneo ASC").fetchall()
    return render_template("notificaciones_torneos.html", torneos=torneos_rows)


@admin_required
def guardar_notificacion_torneo(torneo_id):
    """Guarda la configuración de aviso para un torneo específico."""
    db = get_db()
    torneo = db.execute("SELECT * FROM torneos WHERE id = ?", (torneo_id,)).fetchone()
    if not torneo:
        flash("Torneo no encontrado.", "danger")
        return redirect(url_for("notificaciones_torneos"))

    correo = normalizar_texto(request.form.get("correo_sensei_responsable"))
    dias_aviso = request.form.get("dias_aviso", type=int)
    activo = 1 if request.form.get("notificaciones_activas") == "on" else 0
    if dias_aviso is None or dias_aviso < 0:
        dias_aviso = 7

    db.execute(
        """
        UPDATE torneos
        SET correo_sensei_responsable = ?, dias_aviso = ?, notificaciones_activas = ?, actualizado_en = ?
        WHERE id = ?
        """,
        (correo, dias_aviso, activo, datetime.now().strftime("%Y-%m-%d %H:%M:%S"), torneo_id),
    )
    db.commit()
    flash("Control de notificación actualizado.", "success")
    return redirect(url_for("notificaciones_torneos"))


@admin_required
def correo_prueba_torneo(torneo_id):
    """Envía un correo de prueba al sensei responsable del torneo."""
    if not smtp_configurado():
        flash("Debes configurar SMTP_HOST, SMTP_PORT y SMTP_FROM para poder enviar correos.", "danger")
        return redirect(url_for("ver_torneo", torneo_id=torneo_id))

    db = get_db()
    torneo = db.execute("SELECT * FROM torneos WHERE id = ?", (torneo_id,)).fetchone()
    if not torneo:
        flash("Torneo no encontrado.", "danger")
        return redirect(url_for("torneos"))

    correo = normalizar_texto(torneo["correo_sensei_responsable"])
    if not correo:
        flash("El torneo no tiene correo del sensei configurado.", "warning")
        return redirect(url_for("ver_torneo", torneo_id=torneo_id))

    try:
        enviar_correo_prueba(correo, torneo["nombre_torneo"])
        flash(f"Correo de prueba enviado correctamente a {correo}.", "success")
    except Exception as exc:
        flash(f"No se pudo enviar el correo de prueba: {exc}", "danger")

    return redirect(url_for("ver_torneo", torneo_id=torneo_id))


@admin_required
def ejecutar_notificaciones_torneos():
    """Ejecuta manualmente el proceso de notificaciones pendientes."""
    if not smtp_configurado():
        flash("Debes configurar SMTP_HOST, SMTP_PORT y SMTP_FROM para poder enviar correos.", "danger")
        return redirect(url_for("notificaciones_torneos"))

    db = get_db()
    resumen = procesar_notificaciones_torneos(db)
    db.commit()
    flash(f"Correos enviados: {resumen['enviados']}. Torneos omitidos: {resumen['omitidos']}.", "success")
    for error in resumen["errores"]:
        flash(error, "warning")
    return redirect(url_for("notificaciones_torneos"))


@admin_required
def usuarios():
    """Lista usuarios registrados y permite revisar su rol actual."""
    db = get_db()
    users = db.execute("SELECT id, usuario, nombre, apellido, dojo, ciudad, comuna, correo_electronico, rol, COALESCE(estado_aprobacion, 'aprobado') AS estado_aprobacion, creado_en FROM usuarios ORDER BY CASE WHEN rol = 'pendiente' OR COALESCE(estado_aprobacion, 'aprobado') = 'pendiente' THEN 0 ELSE 1 END, nombre ASC, apellido ASC").fetchall()
    pendientes = db.execute("SELECT COUNT(*) AS total FROM usuarios WHERE rol = 'pendiente' OR COALESCE(estado_aprobacion, 'aprobado') = 'pendiente'").fetchone()["total"]
    return render_template("usuarios.html", usuarios=users, roles=ROLES_SISTEMA, usuarios_pendientes=pendientes)


@admin_required
def actualizar_rol_usuario(usuario_id):
    """Cambia el rol de un usuario respetando que siempre exista un admin."""
    nuevo_rol = normalizar_texto(request.form.get("rol"))
    if nuevo_rol not in ROLES_SISTEMA:
        flash("Rol no válido.", "danger")
        return redirect(url_for("usuarios"))

    db = get_db()
    usuario = db.execute("SELECT * FROM usuarios WHERE id = ?", (usuario_id,)).fetchone()
    if not usuario:
        flash("Usuario no encontrado.", "danger")
        return redirect(url_for("usuarios"))

    admins = db.execute("SELECT COUNT(*) AS total FROM usuarios WHERE rol = 'admin'").fetchone()["total"]
    if usuario["rol"] == "admin" and nuevo_rol != "admin" and admins <= 1:
        flash("Debe existir al menos un administrador.", "danger")
        return redirect(url_for("usuarios"))

    ahora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    db.execute("UPDATE usuarios SET rol = ?, estado_aprobacion = 'aprobado', actualizado_en = ? WHERE id = ?", (nuevo_rol, ahora, usuario_id))
    db.commit()

    if session.get("user_id") == usuario_id:
        session["rol"] = nuevo_rol

    flash("Rol actualizado correctamente. El usuario ya queda aprobado para navegar según sus permisos.", "success")
    return redirect(url_for("usuarios"))


@admin_required
def roles():
    """Gestiona qué pantallas del menú puede revisar cada rol."""
    db = get_db()
    permisos = {}
    for row in db.execute("SELECT rol, menu_key, permitido FROM rol_permisos").fetchall():
        permisos.setdefault(row["rol"], {})[row["menu_key"]] = int(row["permitido"] or 0)
    return render_template("roles.html", roles=ROLES_SISTEMA, menus=MENU_PERMISOS, permisos=permisos)


@admin_required
def guardar_roles():
    """Guarda matriz de permisos por rol y pantalla."""
    db = get_db()
    ahora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    try:
        for rol in ROLES_SISTEMA:
            for menu in MENU_PERMISOS:
                key = menu["key"]
                permitido = 1 if request.form.get(f"permiso__{rol}__{key}") == "1" else 0
                if rol == "admin":
                    permitido = 1
                db.execute(
                    """
                    INSERT INTO rol_permisos (rol, menu_key, permitido, actualizado_en)
                    VALUES (?, ?, ?, ?)
                    ON CONFLICT(rol, menu_key) DO UPDATE SET permitido = excluded.permitido, actualizado_en = excluded.actualizado_en
                    """,
                    (rol, key, permitido, ahora),
                )
        db.commit()
        flash("Permisos de roles actualizados correctamente.", "success")
    except Exception as exc:
        db.rollback()
        flash(f"No se pudieron guardar los permisos: {exc}", "danger")
    return redirect(url_for("roles"))


@login_required
def solicitar_categorias_extra(competidor_id):
    """Permite solicitar categorías extra para un competidor ya registrado."""
    db = get_db()
    competidor = db.execute("SELECT * FROM competidores WHERE id = ?", (competidor_id,)).fetchone()
    if not competidor:
        flash("El competidor no existe.", "danger")
        return redirect(url_for("index"))

    aprobadas = obtener_categorias_extra_competidor(db, competidor_id)
    pendientes = db.execute(
        """
        SELECT s.*, u.nombre AS usuario_nombre, u.apellido AS usuario_apellido
        FROM categoria_solicitudes s
        LEFT JOIN usuarios u ON u.id = s.usuario_id
        WHERE s.competidor_id = ?
        ORDER BY CASE s.estado WHEN 'pendiente' THEN 0 WHEN 'aprobada' THEN 1 ELSE 2 END, s.creado_en DESC
        """,
        (competidor_id,),
    ).fetchall()

    if request.method == "POST":
        kata = request.form.getlist("categoria_kata_extra[]")
        kumite = request.form.getlist("categoria_kumite_extra[]")
        observacion = request.form.get("observacion", "")
        total = 0
        try:
            total += crear_solicitudes_categoria_extra(db, competidor_id, session.get("user_id"), "KATA", kata, observacion)
            total += crear_solicitudes_categoria_extra(db, competidor_id, session.get("user_id"), "KUMITE", kumite, observacion)
            db.commit()
            if total:
                flash(f"Se enviaron {total} solicitud(es) para revisión del administrador.", "success")
            else:
                flash("No había categorías nuevas para solicitar.", "warning")
            return redirect(url_for("solicitar_categorias_extra", competidor_id=competidor_id))
        except Exception as exc:
            db.rollback()
            flash(str(exc), "danger")

    return render_template(
        "solicitudes_categorias_form.html",
        competidor=competidor,
        aprobadas=aprobadas,
        pendientes=pendientes,
        categorias_kata=opciones_categoria_kata(db),
        categorias_kumite=opciones_categoria_kumite(db),
    )


@admin_required
def solicitudes_categorias():
    """Lista solicitudes de categorías extra para su aprobación administrativa."""
    db = get_db()
    estado = normalizar_texto(request.args.get("estado", "pendiente")).lower() or "pendiente"
    if estado not in {"pendiente", "aprobada", "rechazada", "todas"}:
        estado = "pendiente"
    query = """
        SELECT s.*, c.nombre AS competidor_nombre, c.dojo AS competidor_dojo,
               u.nombre AS usuario_nombre, u.apellido AS usuario_apellido
        FROM categoria_solicitudes s
        INNER JOIN competidores c ON c.id = s.competidor_id
        LEFT JOIN usuarios u ON u.id = s.usuario_id
    """
    params = []
    if estado != "todas":
        query += " WHERE s.estado = ?"
        params.append(estado)
    query += " ORDER BY CASE s.estado WHEN 'pendiente' THEN 0 WHEN 'aprobada' THEN 1 ELSE 2 END, s.creado_en DESC"
    rows = db.execute(query, params).fetchall()
    return render_template("solicitudes_categorias_admin.html", solicitudes=rows, filtro_estado=estado)


@admin_required
def resolver_solicitud_categoria(solicitud_id):
    """Aprueba o rechaza una solicitud de categoría extra."""
    accion = request.form.get("accion", "")
    db = get_db()
    try:
        resolver_solicitud_categoria_extra(db, solicitud_id, accion, session.get("user_id"))
        db.commit()
        flash(f"Solicitud {accion}da correctamente.", "success")
    except Exception as exc:
        db.rollback()
        flash(str(exc), "danger")
    return redirect(url_for("solicitudes_categorias"))


@login_required
def descargar_plantilla():
    """Genera una plantilla base con listas desplegables de categorías desde la base de datos."""
    db = get_db()
    categorias_kata = [item["nombre"] for item in obtener_categorias(db, modalidad="KATA")]
    categorias_kumite = [item["nombre"] for item in obtener_categorias(db, modalidad="KUMITE")]

    wb = Workbook()
    ws = wb.active
    ws.title = "Plantilla"

    columnas = [
        "Nombre", "Fecha Nacimiento", "Edad", "Peso", "Sexo",
        "Categoria Kata", "Categoria Kumite", "Kata", "Kumite", "Dojo"
    ]
    ws.append(columnas)

    for idx, col in enumerate(columnas, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = 28 if idx in (1, 6, 7, 10) else 16

    listas = wb.create_sheet("Listas")
    listas.sheet_state = "hidden"
    listas["A1"] = "Categorias Kata"
    listas["B1"] = "Categorias Kumite"
    listas["C1"] = "Sexo"
    listas["D1"] = "Kata"
    listas["E1"] = "Kumite"
    for i, valor in enumerate(categorias_kata, start=2):
        listas[f"A{i}"] = valor
    for i, valor in enumerate(categorias_kumite, start=2):
        listas[f"B{i}"] = valor
    for i, valor in enumerate(["Masculino", "Femenino"], start=2):
        listas[f"C{i}"] = valor
    for i, valor in enumerate(["NO", "SI"], start=2):
        listas[f"D{i}"] = valor
        listas[f"E{i}"] = valor

    rango_kata = f"=Listas!$A$2:$A${max(len(categorias_kata)+1, 2)}"
    rango_kumite = f"=Listas!$B$2:$B${max(len(categorias_kumite)+1, 2)}"
    rango_sexo = "=Listas!$C$2:$C$3"
    rango_kata_flag = "=Listas!$D$2:$D$3"
    rango_kumite_flag = "=Listas!$E$2:$E$3"

    dv_kata = DataValidation(type="list", formula1=rango_kata, allow_blank=True)
    dv_kumite = DataValidation(type="list", formula1=rango_kumite, allow_blank=True)
    dv_sexo = DataValidation(type="list", formula1=rango_sexo, allow_blank=True)
    dv_kata_flag = DataValidation(type="list", formula1=rango_kata_flag, allow_blank=True)
    dv_kumite_flag = DataValidation(type="list", formula1=rango_kumite_flag, allow_blank=True)
    ws.add_data_validation(dv_kata)
    ws.add_data_validation(dv_kumite)
    ws.add_data_validation(dv_sexo)
    ws.add_data_validation(dv_kata_flag)
    ws.add_data_validation(dv_kumite_flag)
    dv_sexo.add("E2:E500")
    dv_kata.add("F2:F500")
    dv_kumite.add("G2:G500")
    dv_kata_flag.add("H2:H500")
    dv_kumite_flag.add("I2:I500")

    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return enviar_archivo_compatible(output, "plantilla_competidores_karate.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")




def enviar_archivo_compatible(file_obj, nombre, mimetype):
    """Envía archivos compatible con Flask antiguo y nuevo."""
    params = inspect.signature(send_file).parameters

    if "download_name" in params:
        return send_file(
            file_obj,
            as_attachment=True,
            download_name=nombre,
            mimetype=mimetype,
        )

    return send_file(
        file_obj,
        as_attachment=True,
        attachment_filename=nombre,
        mimetype=mimetype,
    )


@admin_required
def clubes():
    """Administra clubes/dojos y su relación con competidores."""
    db = get_db()
    if request.method == "POST":
        try:
            guardar_club(
                db,
                request.form.get("nombre"),
                request.form.get("ciudad"),
                request.form.get("comuna"),
                request.form.get("contacto"),
                request.form.get("correo"),
                request.form.get("club_id", type=int),
            )
            db.commit()
            flash("Club guardado correctamente.", "success")
            return redirect(url_for("clubes"))
        except Exception as exc:
            db.rollback()
            flash(str(exc), "danger")
    return render_template("clubes.html", clubes=obtener_clubes(db))


def api_torneo_live(torneo_id):
    """API liviana para refrescar la pantalla TV sin recargar manualmente."""
    db = get_db()
    live = obtener_resumen_live(db, torneo_id)
    return jsonify({
        "proximo": dict(live["proximo"]) if live["proximo"] else None,
        "historial": [dict(row) for row in live["historial"]],
        "medallero": obtener_medallero(db, torneo_id),
    })


def register_routes(app):
    """Registra todas las rutas y preserva los endpoints históricos del proyecto."""
    @app.before_request
    def forzar_cambio_password():
        rutas_libres = {"login", "logout", "registro", "olvide_password", "cambiar_password_inicial", "root"}
        endpoint = request.endpoint or ""
        if endpoint.startswith("static") or endpoint in rutas_libres:
            return None
        if not session.get("user_id"):
            return None
        db = get_db()
        usuario = db.execute("SELECT debe_cambiar_password FROM usuarios WHERE id = ?", (session["user_id"],)).fetchone()
        if usuario and int(usuario["debe_cambiar_password"] or 0) == 1:
            return redirect(url_for("cambiar_password_inicial"))
        menu_key = menu_key_por_endpoint(endpoint)
        if menu_key and not tiene_permiso_menu(menu_key):
            flash("No tienes permisos para entrar a esa sección.", "danger")
            return redirect(url_for("home"))
        return None

    app.add_url_rule("/", endpoint="root", view_func=root)
    app.add_url_rule("/login", endpoint="login", view_func=login, methods=["GET", "POST"])
    app.add_url_rule("/registro", endpoint="registro", view_func=registro, methods=["GET", "POST"])
    app.add_url_rule("/cambiar-password", endpoint="cambiar_password_inicial", view_func=cambiar_password_inicial, methods=["GET", "POST"])
    app.add_url_rule("/olvide-password", endpoint="olvide_password", view_func=olvide_password, methods=["GET", "POST"])
    app.add_url_rule("/logout", endpoint="logout", view_func=logout)
    app.add_url_rule("/home", endpoint="home", view_func=home)
    app.add_url_rule("/competidores", endpoint="index", view_func=index)
    app.add_url_rule("/nuevo", endpoint="nuevo", view_func=nuevo, methods=["GET", "POST"])
    app.add_url_rule("/editar/<int:item_id>", endpoint="editar", view_func=editar, methods=["GET", "POST"])
    app.add_url_rule("/eliminar/<int:item_id>", endpoint="eliminar", view_func=eliminar, methods=["POST"])
    app.add_url_rule("/subir-excel", endpoint="subir_excel", view_func=subir_excel, methods=["GET", "POST"])
    app.add_url_rule("/import-result", endpoint="ver_resultado_importacion", view_func=ver_resultado_importacion)
    app.add_url_rule("/import-errors/download", endpoint="descargar_errores_importacion", view_func=descargar_errores_importacion)
    app.add_url_rule("/import-errors/apply/<int:error_index>", endpoint="aplicar_correccion_importacion", view_func=aplicar_correccion_importacion, methods=["POST"])
    app.add_url_rule("/import-errors/apply-all", endpoint="aplicar_correccion_importacion_todos", view_func=aplicar_correccion_importacion_todos, methods=["POST"])
    app.add_url_rule("/exportar", endpoint="exportar", view_func=exportar)
    app.add_url_rule("/categorias", endpoint="categorias", view_func=categorias)
    app.add_url_rule("/categorias/guardar", endpoint="guardar_categoria", view_func=guardar_categoria, methods=["POST"])
    app.add_url_rule("/categorias/<int:categoria_id>/eliminar", endpoint="eliminar_categoria", view_func=eliminar_categoria, methods=["POST"])
    app.add_url_rule("/categorias/importar", endpoint="importar_categorias", view_func=importar_categorias, methods=["POST"])
    # Rutas históricas
    app.add_url_rule("/niveles", endpoint="niveles", view_func=categorias)
    app.add_url_rule("/niveles/guardar", endpoint="guardar_nivel", view_func=guardar_categoria, methods=["POST"])
    app.add_url_rule("/niveles/<int:categoria_id>/eliminar", endpoint="eliminar_nivel", view_func=eliminar_categoria, methods=["POST"])
    app.add_url_rule("/niveles/importar", endpoint="importar_niveles", view_func=importar_categorias, methods=["POST"])
    app.add_url_rule("/torneos", endpoint="torneos", view_func=torneos)
    app.add_url_rule("/solicitar-torneo", endpoint="solicitar_torneo", view_func=solicitar_torneo, methods=["GET", "POST"])
    app.add_url_rule("/solicitudes-torneo", endpoint="solicitudes_torneo", view_func=solicitudes_torneo)
    app.add_url_rule("/solicitudes-torneo/<int:solicitud_id>/resolver", endpoint="resolver_solicitud_torneo", view_func=resolver_solicitud_torneo, methods=["POST"])
    app.add_url_rule("/torneos/nuevo", endpoint="nuevo_torneo", view_func=nuevo_torneo, methods=["GET", "POST"])
    app.add_url_rule("/torneos/<int:torneo_id>", endpoint="ver_torneo", view_func=ver_torneo)
    app.add_url_rule("/torneos/<int:torneo_id>/editar", endpoint="editar_torneo", view_func=editar_torneo, methods=["GET", "POST"])
    app.add_url_rule("/torneos/<int:torneo_id>/eliminar", endpoint="eliminar_torneo", view_func=eliminar_torneo, methods=["POST"])
    app.add_url_rule("/torneos/<int:torneo_id>/subir-excel", endpoint="subir_excel_torneo", view_func=subir_excel_torneo, methods=["POST"])
    app.add_url_rule("/torneos/<int:torneo_id>/exportar", endpoint="exportar_torneo", view_func=exportar_torneo)
    app.add_url_rule("/torneos/<int:torneo_id>/llaves/preview", endpoint="vista_previa_llaves_torneo", view_func=vista_previa_llaves_torneo)
    app.add_url_rule("/torneos/<int:torneo_id>/llaves", endpoint="exportar_llaves_torneo", view_func=exportar_llaves_torneo)
    app.add_url_rule("/torneos/<int:torneo_id>/combates/generar", endpoint="generar_combates_torneo_view", view_func=generar_combates_torneo_view, methods=["POST"])
    app.add_url_rule("/torneos/<int:torneo_id>/combates", endpoint="combates_torneo", view_func=combates_torneo, methods=["GET"])
    app.add_url_rule("/combates/<int:combate_id>/resultado", endpoint="guardar_resultado_combate_view", view_func=guardar_resultado_combate_view, methods=["POST"])
    app.add_url_rule("/torneos/<int:torneo_id>/live", endpoint="torneo_live", view_func=torneo_live, methods=["GET"])
    app.add_url_rule("/api/torneos/<int:torneo_id>/live", endpoint="api_torneo_live", view_func=api_torneo_live, methods=["GET"])
    app.add_url_rule("/public/torneos/<int:torneo_id>", endpoint="portal_publico_torneo", view_func=portal_publico_torneo, methods=["GET"])
    app.add_url_rule("/torneos/<int:torneo_id>/diplomas", endpoint="exportar_diplomas_torneo", view_func=exportar_diplomas_torneo, methods=["GET"])
    app.add_url_rule("/dashboard", endpoint="dashboard", view_func=dashboard, methods=["GET"])
    app.add_url_rule("/estadisticas", endpoint="estadisticas_torneos", view_func=estadisticas_torneos, methods=["GET"])
    app.add_url_rule("/notificaciones-torneos", endpoint="notificaciones_torneos", view_func=notificaciones_torneos, methods=["GET"])
    app.add_url_rule("/notificaciones-torneos/<int:torneo_id>", endpoint="guardar_notificacion_torneo", view_func=guardar_notificacion_torneo, methods=["POST"])
    app.add_url_rule("/torneos/<int:torneo_id>/correo-prueba", endpoint="correo_prueba_torneo", view_func=correo_prueba_torneo, methods=["POST"])
    app.add_url_rule("/notificaciones-torneos/ejecutar", endpoint="ejecutar_notificaciones_torneos", view_func=ejecutar_notificaciones_torneos, methods=["POST"])
    app.add_url_rule("/clubes", endpoint="clubes", view_func=clubes, methods=["GET", "POST"])
    app.add_url_rule("/usuarios", endpoint="usuarios", view_func=usuarios)
    app.add_url_rule("/usuarios/<int:usuario_id>/rol", endpoint="actualizar_rol_usuario", view_func=actualizar_rol_usuario, methods=["POST"])
    app.add_url_rule("/roles", endpoint="roles", view_func=roles, methods=["GET"])
    app.add_url_rule("/roles/guardar", endpoint="guardar_roles", view_func=guardar_roles, methods=["POST"])
    app.add_url_rule("/competidores/<int:competidor_id>/solicitudes-categorias", endpoint="solicitar_categorias_extra", view_func=solicitar_categorias_extra, methods=["GET", "POST"])
    app.add_url_rule("/solicitudes-categorias", endpoint="solicitudes_categorias", view_func=solicitudes_categorias)
    app.add_url_rule("/solicitudes-categorias/<int:solicitud_id>/resolver", endpoint="resolver_solicitud_categoria", view_func=resolver_solicitud_categoria, methods=["POST"])
    app.add_url_rule("/descargar-plantilla", endpoint="descargar_plantilla", view_func=descargar_plantilla)
    app.add_url_rule("/api/categorias-sugeridas", endpoint="api_categorias_sugeridas", view_func=api_categorias_sugeridas, methods=["GET", "POST"])
