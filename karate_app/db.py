"""Acceso a base de datos SQLite y creación de esquema."""
from __future__ import annotations

import sqlite3
from datetime import datetime

from flask import g
from werkzeug.security import generate_password_hash

from .config import DATABASE
from .constants import KATA_CATEGORIAS, KUMITE_NIVELES


def get_db():
    """Entrega una conexión SQLite reutilizable durante la petición actual."""
    if "db" not in g:
        g.db = sqlite3.connect(DATABASE)
        g.db.row_factory = sqlite3.Row
        g.db.execute("PRAGMA foreign_keys = ON")
    return g.db


def close_db(error=None):
    """Cierra la conexión SQLite abierta al finalizar la petición."""
    db = g.pop("db", None)
    if db is not None:
        db.close()


def table_exists(cursor, table_name):
    row = cursor.execute(
        "SELECT name FROM sqlite_master WHERE type='table' AND name = ?",
        (table_name,),
    ).fetchone()
    return row is not None


def get_columns(cursor, table_name):
    if not table_exists(cursor, table_name):
        return []
    return [row[1] for row in cursor.execute(f"PRAGMA table_info({table_name})").fetchall()]


def ensure_column(cursor, table_name, column_name, column_def):
    columns = get_columns(cursor, table_name)
    if column_name not in columns:
        cursor.execute(f"ALTER TABLE {table_name} ADD COLUMN {column_name} {column_def}")


def migrate_competidor_category_columns(cursor):
    columns = get_columns(cursor, "competidores")
    if not columns:
        return

    ensure_column(cursor, "competidores", "categoria_kata", "TEXT")
    ensure_column(cursor, "competidores", "categoria_kumite", "TEXT")
    columns = get_columns(cursor, "competidores")

    if "nivel_kata" in columns:
        cursor.execute(
            """
            UPDATE competidores
            SET categoria_kata = COALESCE(NULLIF(TRIM(categoria_kata), ''), nivel_kata)
            WHERE nivel_kata IS NOT NULL AND TRIM(nivel_kata) != ''
            """
        )
    if "nivel_kumite" in columns:
        cursor.execute(
            """
            UPDATE competidores
            SET categoria_kumite = COALESCE(NULLIF(TRIM(categoria_kumite), ''), nivel_kumite)
            WHERE nivel_kumite IS NOT NULL AND TRIM(nivel_kumite) != ''
            """
        )


def migrate_competencia_catalog_table(cursor):
    cursor.execute(
        """
        CREATE TABLE IF NOT EXISTS categorias_competencia (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            modalidad TEXT NOT NULL,
            nombre TEXT NOT NULL,
            tipo_categoria TEXT DEFAULT 'No Oficial',
            edad_desde INTEGER,
            edad_hasta INTEGER,
            activo INTEGER DEFAULT 1,
            creado_en TEXT,
            actualizado_en TEXT,
            UNIQUE(modalidad, nombre)
        )
        """
    )

    ensure_column(cursor, "categorias_competencia", "activo", "INTEGER DEFAULT 1")
    ensure_column(cursor, "categorias_competencia", "tipo_categoria", "TEXT DEFAULT 'No Oficial'")
    ensure_column(cursor, "categorias_competencia", "edad_desde", "INTEGER")
    ensure_column(cursor, "categorias_competencia", "edad_hasta", "INTEGER")

    if table_exists(cursor, "niveles_competencia"):
        cursor.execute(
            """
            INSERT OR IGNORE INTO categorias_competencia (modalidad, nombre, activo, creado_en, actualizado_en)
            SELECT modalidad, nombre, COALESCE(activo, 1), creado_en, actualizado_en
            FROM niveles_competencia
            """
        )



def migrate_clubes_table(cursor):
    cursor.execute(
        """
        CREATE TABLE IF NOT EXISTS clubes (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nombre TEXT NOT NULL UNIQUE,
            ciudad TEXT,
            comuna TEXT,
            contacto TEXT,
            correo TEXT,
            creado_en TEXT,
            actualizado_en TEXT
        )
        """
    )
    ensure_column(cursor, "competidores", "club_id", "INTEGER")
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    if table_exists(cursor, "competidores"):
        for row in cursor.execute("SELECT DISTINCT TRIM(dojo) FROM competidores WHERE dojo IS NOT NULL AND TRIM(dojo) != ''").fetchall():
            nombre = row[0]
            cursor.execute("INSERT OR IGNORE INTO clubes (nombre, creado_en, actualizado_en) VALUES (?, ?, ?)", (nombre, now, now))
        cursor.execute(
            """
            UPDATE competidores
            SET club_id = (SELECT id FROM clubes WHERE clubes.nombre = TRIM(competidores.dojo))
            WHERE club_id IS NULL AND dojo IS NOT NULL AND TRIM(dojo) != ''
            """
        )


def init_db(clean_text_fn):
    """Crea tablas base, migra columnas faltantes y deja datos iniciales mínimos."""
    db = sqlite3.connect(DATABASE)
    cursor = db.cursor()

    cursor.execute(
        """
        CREATE TABLE IF NOT EXISTS competidores (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nombre TEXT NOT NULL,
            rut TEXT,
            fecha_nacimiento TEXT,
            edad INTEGER,
            peso REAL,
            sexo TEXT,
            categoria_kata TEXT,
            categoria_kumite TEXT,
            kata TEXT DEFAULT 'NO',
            kumite TEXT DEFAULT 'NO',
            dojo TEXT,
            creado_en TEXT,
            actualizado_en TEXT
        )
        """
    )
    cursor.execute(
        """
        CREATE TABLE IF NOT EXISTS usuarios (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            usuario TEXT NOT NULL UNIQUE,
            password_hash TEXT NOT NULL,
            nombre TEXT NOT NULL,
            apellido TEXT NOT NULL,
            dojo TEXT,
            ciudad TEXT,
            comuna TEXT,
            correo_electronico TEXT,
            logo_dojo_path TEXT,
            rol TEXT NOT NULL DEFAULT 'basico',
            estado_aprobacion TEXT DEFAULT 'aprobado',
            debe_cambiar_password INTEGER DEFAULT 0,
            creado_en TEXT,
            actualizado_en TEXT
        )
        """
    )
    cursor.execute(
        """
        CREATE TABLE IF NOT EXISTS torneos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nombre_torneo TEXT NOT NULL,
            fecha_torneo TEXT,
            cantidad_participantes INTEGER,
            sensei_responsable TEXT,
            telefono_sensei_responsable TEXT,
            correo_sensei_responsable TEXT,
            kata_activo INTEGER DEFAULT 1,
            kumite_activo INTEGER DEFAULT 1,
            categorias_extra INTEGER DEFAULT 0,
            notificaciones_activas INTEGER DEFAULT 0,
            dias_aviso INTEGER DEFAULT 7,
            ultima_notificacion TEXT,
            creado_por_usuario_id INTEGER,
            creado_en TEXT,
            actualizado_en TEXT,
            FOREIGN KEY (creado_por_usuario_id) REFERENCES usuarios(id)
        )
        """
    )
    cursor.execute(
        """
        CREATE TABLE IF NOT EXISTS torneo_competidores (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            torneo_id INTEGER NOT NULL,
            competidor_id INTEGER NOT NULL,
            creado_en TEXT,
            UNIQUE(torneo_id, competidor_id),
            FOREIGN KEY (torneo_id) REFERENCES torneos(id) ON DELETE CASCADE,
            FOREIGN KEY (competidor_id) REFERENCES competidores(id) ON DELETE CASCADE
        )
        """
    )
    cursor.execute(
        """
        CREATE TABLE IF NOT EXISTS combates (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            torneo_id INTEGER NOT NULL,
            modalidad TEXT NOT NULL,
            categoria TEXT NOT NULL,
            ronda INTEGER NOT NULL,
            posicion INTEGER NOT NULL,
            competidor1_id INTEGER,
            competidor2_id INTEGER,
            ganador_id INTEGER,
            estado TEXT NOT NULL DEFAULT 'pendiente',
            creado_en TEXT,
            actualizado_en TEXT,
            FOREIGN KEY (torneo_id) REFERENCES torneos(id) ON DELETE CASCADE,
            FOREIGN KEY (competidor1_id) REFERENCES competidores(id) ON DELETE SET NULL,
            FOREIGN KEY (competidor2_id) REFERENCES competidores(id) ON DELETE SET NULL,
            FOREIGN KEY (ganador_id) REFERENCES competidores(id) ON DELETE SET NULL
        )
        """
    )
    cursor.execute(
        """
        CREATE TABLE IF NOT EXISTS competidor_categorias_extra (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            competidor_id INTEGER NOT NULL,
            modalidad TEXT NOT NULL,
            categoria TEXT NOT NULL,
            estado TEXT NOT NULL DEFAULT 'aprobada',
            creado_en TEXT,
            actualizado_en TEXT,
            UNIQUE(competidor_id, modalidad, categoria),
            FOREIGN KEY (competidor_id) REFERENCES competidores(id) ON DELETE CASCADE
        )
        """
    )
    cursor.execute(
        """
        CREATE TABLE IF NOT EXISTS categoria_solicitudes (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            competidor_id INTEGER NOT NULL,
            usuario_id INTEGER NOT NULL,
            modalidad TEXT NOT NULL,
            categoria_solicitada TEXT NOT NULL,
            estado TEXT NOT NULL DEFAULT 'pendiente',
            observacion TEXT,
            resuelto_por INTEGER,
            resuelto_en TEXT,
            creado_en TEXT,
            actualizado_en TEXT,
            FOREIGN KEY (competidor_id) REFERENCES competidores(id) ON DELETE CASCADE,
            FOREIGN KEY (usuario_id) REFERENCES usuarios(id) ON DELETE CASCADE,
            FOREIGN KEY (resuelto_por) REFERENCES usuarios(id)
        )
        """
    )
    cursor.execute(
        """
        CREATE TABLE IF NOT EXISTS torneo_solicitudes (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            usuario_id INTEGER NOT NULL,
            nombre_torneo TEXT NOT NULL,
            fecha_torneo TEXT,
            cantidad_participantes INTEGER,
            sensei_responsable TEXT,
            telefono_sensei_responsable TEXT,
            correo_sensei_responsable TEXT,
            estado TEXT NOT NULL DEFAULT 'pendiente',
            observacion_admin TEXT,
            torneo_id INTEGER,
            creado_en TEXT,
            actualizado_en TEXT,
            resuelto_en TEXT,
            resuelto_por INTEGER,
            FOREIGN KEY (usuario_id) REFERENCES usuarios(id) ON DELETE CASCADE,
            FOREIGN KEY (torneo_id) REFERENCES torneos(id) ON DELETE SET NULL,
            FOREIGN KEY (resuelto_por) REFERENCES usuarios(id)
        )
        """
    )

    ensure_column(cursor, "usuarios", "correo_electronico", "TEXT")
    ensure_column(cursor, "usuarios", "logo_dojo_path", "TEXT")
    ensure_column(cursor, "usuarios", "debe_cambiar_password", "INTEGER DEFAULT 0")
    ensure_column(cursor, "usuarios", "club_id", "INTEGER")
    ensure_column(cursor, "usuarios", "estado_aprobacion", "TEXT DEFAULT 'aprobado'")
    cursor.execute("UPDATE usuarios SET estado_aprobacion = 'aprobado' WHERE estado_aprobacion IS NULL OR estado_aprobacion = ''")
    ensure_column(cursor, "competidores", "fecha_nacimiento", "TEXT")
    ensure_column(cursor, "competidores", "rut", "TEXT")
    ensure_column(cursor, "competidores", "club_id", "INTEGER")
    ensure_column(cursor, "torneos", "correo_sensei_responsable", "TEXT")
    ensure_column(cursor, "torneos", "kata_activo", "INTEGER DEFAULT 1")
    ensure_column(cursor, "torneos", "kumite_activo", "INTEGER DEFAULT 1")
    ensure_column(cursor, "torneos", "categorias_extra", "INTEGER DEFAULT 0")
    ensure_column(cursor, "torneos", "notificaciones_activas", "INTEGER DEFAULT 0")
    ensure_column(cursor, "torneos", "dias_aviso", "INTEGER DEFAULT 7")
    ensure_column(cursor, "torneos", "ultima_notificacion", "TEXT")
    ensure_column(cursor, "torneos", "creado_por_usuario_id", "INTEGER")
    ensure_column(cursor, "torneo_solicitudes", "observacion_admin", "TEXT")
    ensure_column(cursor, "torneo_solicitudes", "torneo_id", "INTEGER")
    ensure_column(cursor, "torneo_solicitudes", "resuelto_en", "TEXT")
    ensure_column(cursor, "torneo_solicitudes", "resuelto_por", "INTEGER")

    migrate_competidor_category_columns(cursor)
    migrate_competencia_catalog_table(cursor)
    migrate_clubes_table(cursor)

    cursor.execute(
        """
        CREATE TABLE IF NOT EXISTS rol_permisos (
            rol TEXT NOT NULL,
            menu_key TEXT NOT NULL,
            permitido INTEGER NOT NULL DEFAULT 0,
            actualizado_en TEXT,
            PRIMARY KEY (rol, menu_key)
        )
        """
    )

    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    roles_default = ["admin", "basico", "juez", "operador", "tv"]
    menus_default = [
        "home", "competidores", "nuevo_competidor", "carga_masiva", "solicitar_torneo",
        "dashboard", "torneos", "categorias", "estadisticas", "control_torneos",
        "solicitudes_torneo", "clubes", "usuarios", "roles", "solicitudes_categorias",
        "combates", "vista_tv", "portal_publico", "diplomas"
    ]
    permisos_por_rol = {
        "admin": menus_default,
        "basico": ["home", "competidores", "nuevo_competidor", "carga_masiva", "solicitar_torneo"],
        "operador": ["home", "competidores", "nuevo_competidor", "carga_masiva", "torneos", "combates", "vista_tv", "diplomas"],
        "juez": ["home", "torneos", "combates", "vista_tv"],
        "tv": ["home", "vista_tv", "portal_publico"]
    }
    for rol in roles_default:
        for menu in menus_default:
            permitido = 1 if menu in permisos_por_rol.get(rol, []) else 0
            cursor.execute(
                "INSERT OR IGNORE INTO rol_permisos (rol, menu_key, permitido, actualizado_en) VALUES (?, ?, ?, ?)",
                (rol, menu, permitido, now),
            )
    if table_exists(cursor, "usuarios"):
        for row in cursor.execute("SELECT id, TRIM(dojo), ciudad, comuna, correo_electronico FROM usuarios WHERE dojo IS NOT NULL AND TRIM(dojo) != ''").fetchall():
            uid, nombre_dojo, ciudad_u, comuna_u, correo_u = row
            cursor.execute(
                "INSERT OR IGNORE INTO clubes (nombre, ciudad, comuna, correo, creado_en, actualizado_en) VALUES (?, ?, ?, ?, ?, ?)",
                (nombre_dojo, ciudad_u, comuna_u, correo_u, now, now),
            )
            cursor.execute(
                "UPDATE usuarios SET club_id = (SELECT id FROM clubes WHERE nombre = ?) WHERE id = ? AND (club_id IS NULL OR club_id = '')",
                (nombre_dojo, uid),
            )


    for modalidad, defaults in (("KATA", KATA_CATEGORIAS), ("KUMITE", KUMITE_NIVELES)):
        existentes = {
            row[0] for row in cursor.execute(
                "SELECT nombre FROM categorias_competencia WHERE modalidad = ?", (modalidad,)
            ).fetchall()
        }
        for category_name in [clean_text_fn(value) for value in defaults]:
            if category_name not in existentes:
                cursor.execute(
                    """
                    INSERT OR IGNORE INTO categorias_competencia (modalidad, nombre, activo, creado_en, actualizado_en)
                    VALUES (?, ?, 1, ?, ?)
                    """,
                    (modalidad, category_name, now, now),
                )

    total_users = cursor.execute("SELECT COUNT(*) FROM usuarios").fetchone()[0]
    if total_users == 0:
        cursor.execute(
            """
            INSERT INTO usuarios (
                usuario, password_hash, nombre, apellido, dojo, ciudad, comuna,
                correo_electronico, rol, estado_aprobacion, logo_dojo_path, debe_cambiar_password, creado_en, actualizado_en
            )
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                "admin",
                generate_password_hash("admin123"),
                "Administrador",
                "General",
                "",
                "",
                "",
                "",
                "admin",
                "aprobado",
                "",
                0,
                now,
                now,
            ),
        )

    db.commit()
    db.close()
