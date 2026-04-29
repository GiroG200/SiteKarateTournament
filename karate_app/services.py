"""Funciones de negocio y utilidades transversales del sistema."""
from __future__ import annotations

import json
import math
import os
import re
import smtplib
import tempfile
import uuid
import zipfile
from collections import Counter
from difflib import SequenceMatcher, get_close_matches
from datetime import date, datetime
from email.message import EmailMessage
from io import BytesIO
from pathlib import Path

import pandas as pd
from flask import request, session
from openpyxl import Workbook
from openpyxl.styles import Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .constants import KATA_CATEGORIAS, KUMITE_NIVELES


def normalizar_texto(valor):
    """Convierte un valor arbitrario a texto limpio sin espacios laterales."""
    if pd.isna(valor) or valor is None:
        return ""
    return str(valor).strip()


def calcular_edad_desde_fecha_nacimiento(fecha_nacimiento, referencia=None):
    """Calcula la edad exacta en años usando la fecha de nacimiento en formato ISO."""
    fecha = parsear_fecha_nacimiento(fecha_nacimiento)
    if not fecha:
        return None
    referencia = referencia or date.today()
    edad = referencia.year - fecha.year - ((referencia.month, referencia.day) < (fecha.month, fecha.day))
    return max(edad, 0)


def parsear_fecha_nacimiento(valor):
    """Convierte distintos formatos de fecha de nacimiento a date."""
    if valor is None:
        return None
    if isinstance(valor, datetime):
        return valor.date()
    if isinstance(valor, date):
        return valor
    if pd.isna(valor):
        return None
    texto = normalizar_texto(valor)
    if not texto:
        return None
    try:
        return pd.to_datetime(texto, dayfirst=False, errors='coerce').date()
    except Exception:
        return None


def normalizar_fecha_nacimiento(valor):
    """Normaliza una fecha de nacimiento al formato YYYY-MM-DD cuando es válida."""
    fecha = parsear_fecha_nacimiento(valor)
    return fecha.isoformat() if fecha else ''


def normalizar_si_no(valor):
    """Lleva distintos equivalentes de sí/no a los valores SI o NO."""
    texto = normalizar_texto(valor).upper()
    return "SI" if texto in ["SI", "SÍ", "YES", "Y", "X", "TRUE", "1"] else "NO"


def limpiar_genero_en_texto(valor):
    """Normaliza abreviaturas de género y etiquetas Sub14/Sub21 dentro de un texto."""
    if pd.isna(valor) or valor is None:
        return valor

    texto = str(valor)
    texto = re.sub(r"\b[Mm]as\s+[Mm]as\b", "Masculino", texto)
    texto = re.sub(r"\b[Mm]asc\b", "Masculino", texto)
    texto = re.sub(r"\b[Mm]as\b", "Masculino", texto)
    texto = re.sub(r"\b[Ff]em\b", "Femenino", texto)
    texto = re.sub(r"\bSub\s*14\b", "Sub14", texto, flags=re.IGNORECASE)
    texto = re.sub(r"\bSub\s*21\b", "Sub21", texto, flags=re.IGNORECASE)
    return texto


def limpiar_sexo(valor):
    """Normaliza variantes de sexo a Masculino/Femenino."""
    texto = normalizar_texto(valor).upper()
    if texto in ["MASCULINO", "MASC", "MAS", "HOMBRE", "VARON", "VARÓN"]:
        return "Masculino"
    if texto in ["FEMENINO", "FEM", "MUJER"]:
        return "Femenino"
    return normalizar_texto(valor)


def normalizar_clave_categoria(valor):
    """Genera una clave comparable para detectar categorías similares aun con variaciones menores."""
    texto = limpiar_genero_en_texto(normalizar_texto(valor)).upper()
    texto = re.sub(r"[^A-Z0-9]+", " ", texto)
    texto = re.sub(r"\s+", " ", texto).strip()
    return texto


def resolver_categoria_catalogo(db, modalidad, valor, autocorregir=True):
    """Busca una categoría en el catálogo y, si es posible, autocorrige variantes cercanas."""
    original = limpiar_genero_en_texto(normalizar_texto(valor))
    if not original:
        return {"valor": "", "autocorregida": False, "sugerencia": None}

    opciones = [row["nombre"] for row in obtener_categorias(db, modalidad)]
    if not opciones:
        return {"valor": original, "autocorregida": False, "sugerencia": None}

    # Coincidencia exacta sin importar mayúsculas/minúsculas.
    exact_map = {normalizar_texto(op).casefold(): op for op in opciones}
    if original.casefold() in exact_map:
        return {"valor": exact_map[original.casefold()], "autocorregida": False, "sugerencia": None}

    # Coincidencia por clave normalizada.
    normalized_map = {}
    for op in opciones:
        normalized_map.setdefault(normalizar_clave_categoria(op), op)
    clave = normalizar_clave_categoria(original)
    if clave in normalized_map:
        return {"valor": normalized_map[clave], "autocorregida": normalized_map[clave] != original, "sugerencia": normalized_map[clave]}

    # Búsqueda difusa para sugerir o autocorregir categorías muy cercanas.
    normalized_options = list(normalized_map.keys())
    coincidencias = get_close_matches(clave, normalized_options, n=1, cutoff=0.72)
    if coincidencias:
        sugerida = normalized_map[coincidencias[0]]
        ratio = SequenceMatcher(None, clave, coincidencias[0]).ratio()
        if autocorregir and ratio >= 0.86:
            return {"valor": sugerida, "autocorregida": True, "sugerencia": sugerida}
        return {"valor": original, "autocorregida": False, "sugerencia": sugerida}

    return {"valor": original, "autocorregida": False, "sugerencia": None}


def autocorregir_categorias_competidor(db, data):
    """Autocorrige categorías contra el catálogo cuando la coincidencia es suficientemente confiable.

    Además de los mensajes legibles para el usuario, devuelve un mapa estructurado de
    sugerencias para poder aplicarlas luego fila por fila desde la pantalla de errores.
    """
    cambios = []
    sugerencias = []
    sugerencias_map = {}
    valores_originales = {}

    kata_valor = normalizar_texto(data.get("categoria_kata"))
    if kata_valor:
        valores_originales["categoria_kata"] = kata_valor
        resultado = resolver_categoria_catalogo(db, "KATA", kata_valor, autocorregir=True)
        if resultado["autocorregida"] and resultado["valor"] != kata_valor:
            cambios.append(f"Categoria Kata: '{kata_valor}' → '{resultado['valor']}'")
            data["categoria_kata"] = resultado["valor"]
        elif resultado["sugerencia"] and resultado["sugerencia"] != kata_valor:
            sugerencias.append(f"Categoria Kata sugerida: {resultado['sugerencia']}")
            sugerencias_map["categoria_kata"] = resultado["sugerencia"]

    kumite_valor = normalizar_texto(data.get("categoria_kumite"))
    if kumite_valor:
        valores_originales["categoria_kumite"] = kumite_valor
        resultado = resolver_categoria_catalogo(db, "KUMITE", kumite_valor, autocorregir=True)
        if resultado["autocorregida"] and resultado["valor"] != kumite_valor:
            cambios.append(f"Categoria Kumite: '{kumite_valor}' → '{resultado['valor']}'")
            data["categoria_kumite"] = resultado["valor"]
        elif resultado["sugerencia"] and resultado["sugerencia"] != kumite_valor:
            sugerencias.append(f"Categoria Kumite sugerida: {resultado['sugerencia']}")
            sugerencias_map["categoria_kumite"] = resultado["sugerencia"]

    return {
        "data": data,
        "cambios": cambios,
        "sugerencias": sugerencias,
        "sugerencias_map": sugerencias_map,
        "valores_originales": valores_originales,
    }


def limpiar_columnas(df):
    """Limpia nombres de columnas y elimina columnas vacías tipo Unnamed."""
    df.columns = [str(column).strip() for column in df.columns]
    valid_columns = []
    for column in df.columns:
        if column.upper().startswith("UNNAMED"):
            continue
        valid_columns.append(column)
    return df[valid_columns]


def obtener_categorias(db, modalidad=None, solo_activos=True):
    """Obtiene el catálogo de categorías según modalidad y estado."""
    query = "SELECT * FROM categorias_competencia WHERE 1=1"
    params = []
    if modalidad:
        query += " AND modalidad = ?"
        params.append(normalizar_texto(modalidad).upper())
    if solo_activos:
        query += " AND activo = 1"
    query += " ORDER BY nombre COLLATE NOCASE ASC"
    return db.execute(query, params).fetchall()


def opciones_categoria_kata(db=None):
    """Entrega las opciones disponibles de Categoria Kata para formularios."""
    if db is not None:
        rows = obtener_categorias(db, "KATA")
        if rows:
            return [row["nombre"] for row in rows]
    return [limpiar_genero_en_texto(value) for value in KATA_CATEGORIAS]


def opciones_categoria_kumite(db=None):
    """Entrega las opciones disponibles de Categoria Kumite o el catálogo por defecto."""
    if db is not None:
        rows = obtener_categorias(db, "KUMITE")
        if rows:
            return [row["nombre"] for row in rows]
    return [limpiar_genero_en_texto(value) for value in KUMITE_NIVELES]


def guardar_categoria_catalogo(db, modalidad, nombre, categoria_id=None, tipo_categoria=None, edad_desde=None, edad_hasta=None):
    """Crea o actualiza una categoría dentro del catálogo de competencia."""
    modalidad = normalizar_texto(modalidad).upper()
    nombre = limpiar_genero_en_texto(normalizar_texto(nombre))
    tipo_categoria = normalizar_texto(tipo_categoria or "No Oficial")

    if modalidad not in ["KATA", "KUMITE"]:
        raise ValueError("La modalidad debe ser KATA o KUMITE.")
    if tipo_categoria not in ["Oficial", "No Oficial"]:
        raise ValueError("Debes seleccionar si la categoría es Oficial o No Oficial.")
    if not nombre:
        raise ValueError("El nombre de la categoría es obligatorio.")

    try:
        edad_desde = int(edad_desde)
        edad_hasta = int(edad_hasta)
    except (TypeError, ValueError):
        raise ValueError("La edad desde y edad hasta son obligatorias y deben ser numéricas.")

    if edad_desde < 0 or edad_hasta < 0:
        raise ValueError("Las edades no pueden ser negativas.")
    if edad_desde > edad_hasta:
        raise ValueError("La edad desde no puede ser mayor que la edad hasta.")

    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    if categoria_id:
        db.execute(
            """
            UPDATE categorias_competencia
            SET modalidad = ?, nombre = ?, tipo_categoria = ?, edad_desde = ?, edad_hasta = ?, actualizado_en = ?
            WHERE id = ?
            """,
            (modalidad, nombre, tipo_categoria, edad_desde, edad_hasta, now, categoria_id),
        )
    else:
        db.execute(
            """
            INSERT INTO categorias_competencia (
                modalidad, nombre, tipo_categoria, edad_desde, edad_hasta, activo, creado_en, actualizado_en
            )
            VALUES (?, ?, ?, ?, ?, 1, ?, ?)
            """,
            (modalidad, nombre, tipo_categoria, edad_desde, edad_hasta, now, now),
        )


def extraer_categorias_desde_dataframe(df):
    """Lee un archivo de categorías y devuelve una lista única de nombres válidos."""
    df = limpiar_columnas(df).copy()
    if df.empty:
        raise ValueError("El archivo no contiene datos.")

    lower_columns = {str(column).strip().lower(): column for column in df.columns}
    target_column = None
    for candidate in ["nombre", "nivel", "descripcion", "descripción"]:
        if candidate in lower_columns:
            target_column = lower_columns[candidate]
            break
    if target_column is None:
        target_column = df.columns[0]

    levels = []
    seen = set()
    for value in df[target_column].tolist():
        text = limpiar_genero_en_texto(normalizar_texto(value))
        if text and text.lower() not in seen:
            seen.add(text.lower())
            levels.append(text)

    if not levels:
        raise ValueError("No se encontraron nombres de categorías válidos en el archivo.")
    return levels


def preparar_dataframe_categorias(df):
    """Prepara un DataFrame de categorías para su posterior importación."""
    return extraer_categorias_desde_dataframe(df)


def preparar_dataframe_importacion(df):
    """Normaliza el archivo de importación de competidores al formato interno esperado."""
    df = limpiar_columnas(df).copy()
    column_map = {
        "Nombre": "nombre",
        "Nombre ": "nombre",
        "Fecha Nacimiento": "fecha_nacimiento",
        "Fecha de Nacimiento": "fecha_nacimiento",
        "Fecha nacimiento": "fecha_nacimiento",
        "Edad": "edad",
        "Peso": "peso",
        "Sexo": "sexo",
        "Categoria Kata": "categoria_kata",
        "Nivel Kata": "categoria_kata",
        "Categoria Kumite": "categoria_kumite",
        "Nivel Kumite": "categoria_kumite",
        "Kata": "kata",
        "Kumite": "kumite",
        "Dojo": "dojo",
    }
    rename = {column: column_map[column] for column in df.columns if column in column_map}
    df = df.rename(columns=rename)

    required_columns = ["nombre", "peso", "sexo", "categoria_kata", "categoria_kumite", "kata", "kumite", "dojo"]
    missing = [column for column in required_columns if column not in df.columns]
    if missing:
        raise ValueError(f"Faltan columnas obligatorias en el archivo: {missing}")

    if "fecha_nacimiento" not in df.columns:
        df["fecha_nacimiento"] = ""
    df["nombre"] = df["nombre"].apply(normalizar_texto)
    df["sexo"] = df["sexo"].apply(limpiar_sexo)
    df["categoria_kata"] = df["categoria_kata"].apply(limpiar_genero_en_texto)
    df["categoria_kumite"] = df["categoria_kumite"].apply(limpiar_genero_en_texto)
    df["kata"] = df["kata"].apply(normalizar_si_no)
    df["kumite"] = df["kumite"].apply(normalizar_si_no)
    df["dojo"] = df["dojo"].apply(normalizar_texto)
    df["fecha_nacimiento"] = df["fecha_nacimiento"].apply(normalizar_fecha_nacimiento)
    if "edad" not in df.columns:
        df["edad"] = None
    df["edad"] = pd.to_numeric(df["edad"], errors="coerce")
    df["edad"] = df.apply(lambda row: calcular_edad_desde_fecha_nacimiento(row.get("fecha_nacimiento")) if normalizar_texto(row.get("fecha_nacimiento")) else row.get("edad"), axis=1)
    df["peso"] = pd.to_numeric(df["peso"], errors="coerce")

    return df[df["nombre"] != ""].copy()


def preparar_competidor_form_data(source):
    """Normaliza la entrada de un formulario o fila de importación de competidor."""
    fecha_nacimiento = normalizar_fecha_nacimiento(source.get("fecha_nacimiento") or source.get("fecha de nacimiento") or source.get("Fecha Nacimiento") or source.get("Fecha de Nacimiento"))
    edad_calculada = calcular_edad_desde_fecha_nacimiento(fecha_nacimiento)
    data = {
        "nombre": normalizar_texto(source.get("nombre")),
        "rut": normalizar_texto(source.get("rut") or source.get("RUT") or source.get("Rut")),
        "fecha_nacimiento": fecha_nacimiento,
        "edad": edad_calculada if edad_calculada is not None else (source.get("edad") or None),
        "peso": source.get("peso") or None,
        "sexo": limpiar_sexo(source.get("sexo")),
        "categoria_kata": limpiar_genero_en_texto(source.get("categoria_kata") or source.get("nivel_kata")),
        "categoria_kumite": limpiar_genero_en_texto(source.get("categoria_kumite") or source.get("nivel_kumite")),
        "kata": normalizar_si_no(source.get("kata", "NO")),
        "kumite": normalizar_si_no(source.get("kumite", "NO")),
        "dojo": normalizar_texto(source.get("dojo")),
    }
    if data["kata"] != "SI":
        data["categoria_kata"] = ""
    if data["kumite"] != "SI":
        data["categoria_kumite"] = ""
    return data


def _sex_tag_for_category(sexo):
    """Mapea el sexo del competidor a la etiqueta abreviada usada por las categorías."""
    sexo_txt = limpiar_sexo(sexo).lower()
    if sexo_txt.startswith("masculino"):
        return "Masc"
    if sexo_txt.startswith("femenino"):
        return "Fem"
    return "Mixto"


AGE_STAGE_RULES = [
    ("5", 0, 5),
    ("6-7", 6, 7),
    ("8-9", 8, 9),
    ("Sub12", 10, 11),
    ("Sub14", 12, 13),
    ("Cadete", 14, 15),
    ("Junior", 16, 17),
    ("Sub21", 18, 20),
    ("Senior", 21, 34),
    ("Master35", 35, 44),
    ("Master45", 45, 120),
]


def _age_stage(age):
    """Clasifica la edad en un tramo deportivo base."""
    try:
        age_value = int(float(age))
    except (TypeError, ValueError):
        return None
    for label, min_age, max_age in AGE_STAGE_RULES:
        if min_age <= age_value <= max_age:
            return label
    return None


def _next_age_stage(stage):
    """Devuelve el siguiente tramo etario para ofrecer la categoría inmediata superior."""
    order = [label for label, _, _ in AGE_STAGE_RULES]
    if stage not in order:
        return None
    idx = order.index(stage)
    return order[idx + 1] if idx + 1 < len(order) else None


def _extract_age_tag(category_name):
    """Detecta el tramo etario descrito en una categoría."""
    text = limpiar_genero_en_texto(normalizar_texto(category_name))
    text_upper = text.upper()
    patterns = [
        ("Master45", ["+45"]),
        ("Master35", ["MASTER", "+35"]),
        ("Senior", ["SENIOR"]),
        ("Sub21", ["SUB21", "U21"]),
        ("Junior", ["JUNIOR"]),
        ("Cadete", ["CADETE"]),
        ("Sub14", ["SUB14", "U14"]),
        ("Sub12", ["SUB12", "U12"]),
        ("8-9", ["8-9"]),
        ("6-7", ["6-7"]),
        ("5", ["5 AÑOS", "<5"]),
    ]
    for label, tokens in patterns:
        if any(token in text_upper for token in tokens):
            return label
    return None


def _categoria_matches_sex(category_name, sexo):
    """Verifica si la categoría corresponde al sexo del competidor."""
    text_upper = normalizar_texto(category_name).upper()
    sex_tag = _sex_tag_for_category(sexo)
    if "MIXTO" in text_upper:
        return True
    if "MASC" in text_upper and sex_tag == "Masc":
        return True
    if "FEM" in text_upper and sex_tag == "Fem":
        return True
    if all(token not in text_upper for token in ["MASC", "FEM", "MIXTO"]):
        return True
    return False


def _extract_weight_value(category_name):
    """Extrae el número de peso desde la categoría de kumite para ordenar los tramos."""
    match = re.search(r'([+-])\s*(\d+)\s*KG', normalizar_texto(category_name).upper())
    if not match:
        return None
    sign, value = match.groups()
    return (sign, int(value))


def _filter_kata_categories(options, edad, sexo):
    """Filtra categorías kata según edad/sexo y deja visible la categoría inmediata siguiente."""
    stage = _age_stage(edad)
    next_stage = _next_age_stage(stage) if stage else None
    team_stage = None
    try:
        age_value = int(float(edad))
    except (TypeError, ValueError):
        age_value = None
    if age_value is not None:
        if 14 <= age_value <= 17:
            team_stage = "EquipoJuvenil"
        elif 18 <= age_value <= 20:
            team_stage = "EquipoSub21"
        elif age_value >= 21:
            team_stage = "EquipoSenior"

    filtered = []
    for option in options:
        if not _categoria_matches_sex(option, sexo):
            continue
        age_tag = _extract_age_tag(option)
        text_upper = option.upper()
        is_team = "EQUIPO" in text_upper
        if is_team:
            if team_stage == "EquipoJuvenil" and "JUVENIL" in text_upper:
                filtered.append(option)
            elif team_stage == "EquipoSub21" and "SUB21" in text_upper:
                filtered.append(option)
            elif team_stage == "EquipoSenior" and "SENIOR" in text_upper:
                filtered.append(option)
            continue
        if age_tag in {stage, next_stage}:
            filtered.append(option)
    return filtered


def _filter_kumite_categories(options, edad, sexo, peso):
    """Filtra categorías kumite por edad/sexo/peso mostrando el tramo actual y el siguiente."""
    stage = _age_stage(edad)
    next_stage = _next_age_stage(stage) if stage else None
    sex_tag = _sex_tag_for_category(sexo)
    try:
        weight_value = float(peso)
    except (TypeError, ValueError):
        weight_value = None

    grouped = {}
    passthrough = []
    for option in options:
        if not _categoria_matches_sex(option, sexo):
            continue
        age_tag = _extract_age_tag(option)
        if age_tag not in {stage, next_stage}:
            continue
        weight_data = _extract_weight_value(option)
        if weight_data is None:
            passthrough.append(option)
            continue
        grouped.setdefault((age_tag, sex_tag), []).append((weight_data, option))

    result = list(passthrough)
    for _, values in grouped.items():
        values.sort(key=lambda item: item[0][1])
        current = None
        next_option = None
        if weight_value is None:
            current = values[0][1]
            next_option = values[1][1] if len(values) > 1 else None
        else:
            for idx, ((sign, limit), option) in enumerate(values):
                if sign == '-' and weight_value <= limit:
                    current = option
                    next_option = values[idx + 1][1] if idx + 1 < len(values) else None
                    break
                if sign == '+' and weight_value > limit:
                    current = option
                    next_option = None
                    break
            if current is None:
                current = values[-1][1]
        if current:
            result.append(current)
        if next_option:
            result.append(next_option)

    # Mantener orden original sin duplicados.
    seen = set()
    ordered = []
    for option in options:
        if option in result and option not in seen:
            ordered.append(option)
            seen.add(option)
    return ordered


def obtener_categorias_sugeridas(db, edad=None, peso=None, sexo='', kata='NO', kumite='NO', categoria_actual_kata='', categoria_actual_kumite=''):
    """Devuelve las categorías visibles para el formulario según datos físicos del competidor."""
    kata_options = opciones_categoria_kata(db)
    kumite_options = opciones_categoria_kumite(db)
    suggested_kata = kata_options if normalizar_si_no(kata) != 'SI' else _filter_kata_categories(kata_options, edad, sexo)
    suggested_kumite = kumite_options if normalizar_si_no(kumite) != 'SI' else _filter_kumite_categories(kumite_options, edad, sexo, peso)

    if categoria_actual_kata and categoria_actual_kata not in suggested_kata:
        suggested_kata.append(categoria_actual_kata)
    if categoria_actual_kumite and categoria_actual_kumite not in suggested_kumite:
        suggested_kumite.append(categoria_actual_kumite)

    if normalizar_si_no(kata) == 'SI' and not suggested_kata:
        suggested_kata = kata_options
    if normalizar_si_no(kumite) == 'SI' and not suggested_kumite:
        suggested_kumite = kumite_options

    return {
        'kata': suggested_kata,
        'kumite': suggested_kumite,
    }


def validar_categoria_por_parametros(db, modalidad, categoria, edad, peso, sexo, modalidad_activa):
    """Valida que la categoría elegida esté dentro del conjunto sugerido por edad/peso/sexo."""
    categoria = normalizar_texto(categoria)
    if not categoria or normalizar_si_no(modalidad_activa) != 'SI':
        return None
    sugeridas = obtener_categorias_sugeridas(
        db,
        edad=edad,
        peso=peso,
        sexo=sexo,
        kata='SI' if modalidad == 'KATA' else 'NO',
        kumite='SI' if modalidad == 'KUMITE' else 'NO',
        categoria_actual_kata=categoria if modalidad == 'KATA' else '',
        categoria_actual_kumite=categoria if modalidad == 'KUMITE' else '',
    )
    opciones = sugeridas['kata' if modalidad == 'KATA' else 'kumite']
    if opciones and categoria not in opciones:
        return f"La {'Categoria Kata' if modalidad == 'KATA' else 'Categoria Kumite'} no corresponde a la edad, peso y sexo del competidor."
    return None


def validar_competidor_data(db, data):
    """Valida reglas de negocio de un competidor contra el catálogo de categorías."""
    errors = []
    kata_active = normalizar_si_no(data.get("kata", "NO")) == "SI"
    kumite_active = normalizar_si_no(data.get("kumite", "NO")) == "SI"
    kata_level = normalizar_texto(data.get("categoria_kata"))
    kumite_level = normalizar_texto(data.get("categoria_kumite"))

    kata_catalog = set(opciones_categoria_kata(db))
    kumite_catalog = set(opciones_categoria_kumite(db))

    if kata_active and not kata_level:
        errors.append("Si seleccionas Kata = SI, debes elegir una Categoria Kata.")
    if kumite_active and not kumite_level:
        errors.append("Si seleccionas Kumite = SI, debes elegir una Categoria Kumite.")
    if not kata_active and kata_level:
        errors.append("No puedes guardar una Categoria Kata si Kata está en NO.")
    if not kumite_active and kumite_level:
        errors.append("No puedes guardar una Categoria Kumite si Kumite está en NO.")
    if kata_level and kata_catalog and kata_level not in kata_catalog:
        sugerida = resolver_categoria_catalogo(db, "KATA", kata_level, autocorregir=False).get("sugerencia")
        mensaje = "La Categoria Kata seleccionada no existe en el módulo de categorías."
        if sugerida:
            mensaje += f" Sugerencia: {sugerida}."
        errors.append(mensaje)
    if kumite_level and kumite_catalog and kumite_level not in kumite_catalog:
        sugerida = resolver_categoria_catalogo(db, "KUMITE", kumite_level, autocorregir=False).get("sugerencia")
        mensaje = "La Categoria Kumite seleccionada no existe en el módulo de categorías."
        if sugerida:
            mensaje += f" Sugerencia: {sugerida}."
        errors.append(mensaje)
    regla_kata = validar_categoria_por_parametros(db, "KATA", kata_level, data.get("edad"), data.get("peso"), data.get("sexo"), data.get("kata"))
    if regla_kata:
        errors.append(regla_kata)
    regla_kumite = validar_categoria_por_parametros(db, "KUMITE", kumite_level, data.get("edad"), data.get("peso"), data.get("sexo"), data.get("kumite"))
    if regla_kumite:
        errors.append(regla_kumite)
    return errors


def insertar_competidor(db, data):
    """Inserta un nuevo competidor y devuelve su identificador."""
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    cursor = db.execute(
        """
        INSERT INTO competidores
        (nombre, rut, fecha_nacimiento, edad, peso, sexo, categoria_kata, categoria_kumite, kata, kumite, dojo, club_id, creado_en, actualizado_en)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (
            data.get("nombre", ""),
            data.get("rut", ""),
            data.get("fecha_nacimiento", ""),
            data.get("edad"),
            data.get("peso"),
            data.get("sexo", ""),
            data.get("categoria_kata", ""),
            data.get("categoria_kumite", ""),
            normalizar_si_no(data.get("kata", "NO")),
            normalizar_si_no(data.get("kumite", "NO")),
            data.get("dojo", ""),
            obtener_o_crear_club_id(db, data.get("dojo")),
            now,
            now,
        ),
    )
    return cursor.lastrowid


def buscar_competidor_por_nombre(db, nombre):
    """Busca un competidor por nombre exacto normalizado para evitar duplicados."""
    normalized_name = normalizar_texto(nombre).lower()
    if not normalized_name:
        return None
    return db.execute(
        "SELECT * FROM competidores WHERE lower(trim(nombre)) = ? LIMIT 1",
        (normalized_name,),
    ).fetchone()


def crear_o_actualizar_competidor_por_nombre(db, data):
    """Actualiza un competidor existente por nombre o crea uno nuevo si no existe."""
    existing = buscar_competidor_por_nombre(db, data.get("nombre"))
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    if existing:
        db.execute(
            """
            UPDATE competidores
            SET rut=?, fecha_nacimiento=?, edad=?, peso=?, sexo=?, categoria_kata=?, categoria_kumite=?, dojo=?, club_id=?,
                kata=?, kumite=?, actualizado_en=?
            WHERE id=?
            """,
            (
                data.get("rut", ""),
                data.get("fecha_nacimiento", ""),
                data.get("edad"),
                data.get("peso"),
                data.get("sexo", ""),
                data.get("categoria_kata", ""),
                data.get("categoria_kumite", ""),
                data.get("dojo", ""),
                obtener_o_crear_club_id(db, data.get("dojo")),
                normalizar_si_no(data.get("kata", "NO")),
                normalizar_si_no(data.get("kumite", "NO")),
                now,
                existing["id"],
            ),
        )
        return existing["id"], "actualizado"

    return insertar_competidor(db, data), "creado"


def asignar_competidor_a_torneo(db, torneo_id, competidor_id):
    """Asocia un competidor a un torneo sin duplicar la relación."""
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    db.execute(
        "INSERT OR IGNORE INTO torneo_competidores (torneo_id, competidor_id, creado_en) VALUES (?, ?, ?)",
        (torneo_id, competidor_id, now),
    )




def obtener_categorias_extra_aprobadas(db, competidor_ids=None, torneo_id=None):
    """Obtiene categorías extra aprobadas indexadas por competidor.

    Puede filtrar por una lista de competidores o por torneo. La salida es un
    diccionario del tipo {competidor_id: {"KATA": [..], "KUMITE": [..]}}.
    """
    params = []
    where = ["estado = 'aprobada'"]
    if torneo_id is not None:
        where.append("competidor_id IN (SELECT competidor_id FROM torneo_competidores WHERE torneo_id = ?)")
        params.append(torneo_id)
    elif competidor_ids is not None:
        ids = [int(cid) for cid in competidor_ids if cid is not None]
        if not ids:
            return {}
        where.append(f"competidor_id IN ({','.join(['?']*len(ids))})")
        params.extend(ids)

    rows = db.execute(
        f"""
        SELECT competidor_id, modalidad, categoria
        FROM competidor_categorias_extra
        WHERE {' AND '.join(where)}
        ORDER BY competidor_id ASC, modalidad ASC, categoria ASC
        """,
        tuple(params),
    ).fetchall()

    resultado = {}
    for row in rows:
        bucket = resultado.setdefault(row['competidor_id'], {'KATA': [], 'KUMITE': []})
        categoria = normalizar_texto(row['categoria'])
        modalidad = normalizar_texto(row['modalidad']).upper()
        if categoria and categoria not in bucket.setdefault(modalidad, []):
            bucket[modalidad].append(categoria)
    return resultado


def construir_inscripciones_modalidad(filas, modalidad, extras_por_competidor=None):
    """Expande competidores en inscripciones por modalidad considerando categorías extra aprobadas."""
    modalidad = normalizar_texto(modalidad).upper()
    flag_col = 'kata' if modalidad == 'KATA' else 'kumite'
    categoria_col = 'categoria_kata' if modalidad == 'KATA' else 'categoria_kumite'
    extras_por_competidor = extras_por_competidor or {}
    inscripciones = []

    for fila in filas:
        row = dict(fila) if not isinstance(fila, dict) else dict(fila)
        competidor_id = row.get('id')
        categorias = []
        categoria_base = normalizar_texto(row.get(categoria_col))
        if normalizar_si_no(row.get(flag_col)) == 'SI' and categoria_base:
            categorias.append(categoria_base)

        extras = extras_por_competidor.get(competidor_id, {}).get(modalidad, [])
        for categoria in extras:
            categoria = normalizar_texto(categoria)
            if categoria and categoria not in categorias:
                categorias.append(categoria)

        for categoria in categorias:
            inscripciones.append({
                'id': competidor_id,
                'nombre': normalizar_texto(row.get('nombre')),
                'dojo': normalizar_texto(row.get('dojo')),
                'sexo': normalizar_texto(row.get('sexo')),
                'categoria': categoria,
                'modalidad': modalidad,
            })

    return inscripciones



def _categoria_indica_mixto(categoria):
    """Indica si una categoría es explícitamente mixta."""
    categoria_txt = normalizar_texto(categoria).lower()
    return "mixto" in categoria_txt


def _categoria_indica_sexo(categoria):
    """Detecta si el nombre de la categoría ya deja explícito el sexo."""
    categoria_txt = f" {normalizar_texto(categoria).lower()} "
    return any(tag in categoria_txt for tag in [" masculino ", " femenino ", " masc ", " fem "])


def obtener_grupo_sexo_llave(categoria, sexo):
    """Determina el grupo de sexo usado para separar llaves.

    Regla:
    - Si la categoría es mixta, se conserva como Mixto.
    - Si el nombre de la categoría ya contiene masculino/femenino, se usa ese valor.
    - En otro caso, se usa el sexo normalizado del competidor.
    """
    categoria_txt = normalizar_texto(categoria).lower()
    if _categoria_indica_mixto(categoria_txt):
        return "Mixto"
    if any(tag in categoria_txt for tag in [" masculino ", " masc "]):
        return "Masculino"
    if any(tag in categoria_txt for tag in [" femenino ", " fem "]):
        return "Femenino"
    sexo_norm = limpiar_sexo(sexo)
    return sexo_norm or "Sin sexo"


def construir_nombre_llave(categoria, sexo_grupo):
    """Construye el nombre visible de la llave evitando mezclar sexos.

    Si la categoría ya explicita sexo o es mixta, se mantiene. Si no, se agrega el
    grupo de sexo para generar llaves separadas y archivos distinguibles.
    """
    categoria_txt = normalizar_texto(categoria)
    sexo_txt = normalizar_texto(sexo_grupo)
    if not categoria_txt:
        return categoria_txt
    if _categoria_indica_mixto(categoria_txt) or _categoria_indica_sexo(categoria_txt):
        return categoria_txt
    if not sexo_txt or sexo_txt == "Sin sexo":
        return categoria_txt
    return f"{categoria_txt} - {sexo_txt}"
def obtener_categorias_extra_competidor(db, competidor_id):
    """Obtiene las categorías extra aprobadas para un competidor."""
    return db.execute(
        """
        SELECT *
        FROM competidor_categorias_extra
        WHERE competidor_id = ? AND estado = 'aprobada'
        ORDER BY modalidad, categoria COLLATE NOCASE ASC
        """,
        (competidor_id,),
    ).fetchall()


def crear_solicitudes_categoria_extra(db, competidor_id, usuario_id, modalidad, categorias, observacion=""):
    """Crea solicitudes pendientes de categorías extra evitando duplicados y categorías ya aprobadas."""
    modalidad = normalizar_texto(modalidad).upper()
    if modalidad not in {"KATA", "KUMITE"}:
        raise ValueError("La modalidad debe ser KATA o KUMITE.")
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    creadas = 0
    for categoria in categorias:
        categoria = limpiar_genero_en_texto(normalizar_texto(categoria))
        if not categoria:
            continue
        aprobada = db.execute(
            "SELECT 1 FROM competidor_categorias_extra WHERE competidor_id = ? AND modalidad = ? AND categoria = ?",
            (competidor_id, modalidad, categoria),
        ).fetchone()
        if aprobada:
            continue
        pendiente = db.execute(
            "SELECT 1 FROM categoria_solicitudes WHERE competidor_id = ? AND modalidad = ? AND categoria_solicitada = ? AND estado = 'pendiente'",
            (competidor_id, modalidad, categoria),
        ).fetchone()
        if pendiente:
            continue
        db.execute(
            """
            INSERT INTO categoria_solicitudes
            (competidor_id, usuario_id, modalidad, categoria_solicitada, estado, observacion, creado_en, actualizado_en)
            VALUES (?, ?, ?, ?, 'pendiente', ?, ?, ?)
            """,
            (competidor_id, usuario_id, modalidad, categoria, normalizar_texto(observacion), now, now),
        )
        creadas += 1
    return creadas


def resolver_solicitud_categoria_extra(db, solicitud_id, accion, admin_id):
    """Aprueba o rechaza una solicitud de categoría extra."""
    solicitud = db.execute("SELECT * FROM categoria_solicitudes WHERE id = ?", (solicitud_id,)).fetchone()
    if not solicitud:
        raise ValueError("La solicitud no existe.")
    if solicitud["estado"] != "pendiente":
        raise ValueError("La solicitud ya fue resuelta.")
    accion = normalizar_texto(accion).lower()
    if accion not in {"aprobar", "rechazar"}:
        raise ValueError("Acción inválida.")
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    nuevo_estado = 'aprobada' if accion == 'aprobar' else 'rechazada'
    db.execute(
        "UPDATE categoria_solicitudes SET estado = ?, resuelto_por = ?, resuelto_en = ?, actualizado_en = ? WHERE id = ?",
        (nuevo_estado, admin_id, now, now, solicitud_id),
    )
    if accion == 'aprobar':
        db.execute(
            """
            INSERT OR IGNORE INTO competidor_categorias_extra (competidor_id, modalidad, categoria, estado, creado_en, actualizado_en)
            VALUES (?, ?, ?, 'aprobada', ?, ?)
            """,
            (solicitud['competidor_id'], solicitud['modalidad'], solicitud['categoria_solicitada'], now, now),
        )
    return solicitud


def parsear_nuevos_competidores(form, db=None):
    """Convierte las filas dinámicas del formulario de torneo en competidores válidos."""
    nombres = form.getlist("nuevo_nombre[]")
    edades = form.getlist("nuevo_edad[]")
    pesos = form.getlist("nuevo_peso[]")
    sexos = form.getlist("nuevo_sexo[]")
    categorias_kata = form.getlist("nuevo_categoria_kata[]")
    categorias_kumite = form.getlist("nuevo_categoria_kumite[]")
    katas = form.getlist("nuevo_kata[]")
    kumites = form.getlist("nuevo_kumite[]")
    dojos = form.getlist("nuevo_dojo[]")

    rows = []
    errors = []
    total = max(len(nombres), len(edades), len(pesos), len(sexos), len(categorias_kata), len(categorias_kumite), len(katas), len(kumites), len(dojos))
    for i in range(total):
        row = preparar_competidor_form_data({
            "nombre": nombres[i] if i < len(nombres) else "",
            "edad": edades[i] if i < len(edades) else None,
            "peso": pesos[i] if i < len(pesos) else None,
            "sexo": sexos[i] if i < len(sexos) else "",
            "categoria_kata": categorias_kata[i] if i < len(categorias_kata) else "",
            "categoria_kumite": categorias_kumite[i] if i < len(categorias_kumite) else "",
            "kata": katas[i] if i < len(katas) else "NO",
            "kumite": kumites[i] if i < len(kumites) else "NO",
            "dojo": dojos[i] if i < len(dojos) else "",
        })
        if row["nombre"]:
            if db is not None:
                ajuste = autocorregir_categorias_competidor(db, row)
                row = ajuste["data"]
                row_errors = validar_competidor_data(db, row)
                if row_errors:
                    prefix = f"Nuevo competidor #{len(rows) + 1} ({row['nombre']}): "
                    errors.extend([prefix + error for error in row_errors])
            rows.append(row)
    return rows, errors


def importar_competidores_a_torneo_desde_dataframe(db, torneo_id, df):
    """Importa competidores desde archivo y los asigna al torneo indicado."""
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    created = 0
    updated = 0
    new_assignments = 0
    errors = []

    for idx, row in df.iterrows():
        competitor = preparar_competidor_form_data(row.to_dict())
        if not competitor.get("nombre"):
            continue
        ajuste = autocorregir_categorias_competidor(db, competitor)
        competitor = ajuste["data"]
        row_errors = validar_competidor_data(db, competitor)
        if row_errors:
            errors.append(
                construir_error_importacion(
                    fila=idx + 2,
                    nombre=competitor.get("nombre", "Sin nombre"),
                    detalle=list(row_errors),
                    row_data=competitor,
                    sugerencias_map=ajuste.get("sugerencias_map"),
                    valores_originales=ajuste.get("valores_originales"),
                )
            )
            continue
        competitor_id, action = crear_o_actualizar_competidor_por_nombre(db, competitor)
        previous = db.execute(
            "SELECT 1 FROM torneo_competidores WHERE torneo_id = ? AND competidor_id = ?",
            (torneo_id, competitor_id),
        ).fetchone()
        asignar_competidor_a_torneo(db, torneo_id, competitor_id)
        if not previous:
            new_assignments += 1
        if action == "actualizado":
            updated += 1
        else:
            created += 1

    total_in_tournament = db.execute(
        "SELECT COUNT(*) AS total FROM torneo_competidores WHERE torneo_id = ?",
        (torneo_id,),
    ).fetchone()["total"]
    db.execute(
        "UPDATE torneos SET cantidad_participantes = ?, actualizado_en = ? WHERE id = ?",
        (total_in_tournament, now, torneo_id),
    )
    return {
        "creados": created,
        "actualizados": updated,
        "asignados_nuevos": new_assignments,
        "total_torneo": total_in_tournament,
        "errores": errors,
    }


def parsear_fecha(fecha_str):
    """Convierte una fecha ISO simple a objeto date o devuelve None."""
    fecha_str = normalizar_texto(fecha_str)
    if not fecha_str:
        return None
    try:
        return datetime.strptime(fecha_str[:10], "%Y-%m-%d").date()
    except ValueError:
        return None


def smtp_configurado():
    """Indica si existen los mínimos datos SMTP para habilitar envío de correos."""
    return all([os.getenv("SMTP_HOST"), os.getenv("SMTP_PORT"), os.getenv("SMTP_FROM")])


def enviar_correo(destinatario, asunto, cuerpo):
    """Envía un correo simple usando la configuración SMTP del archivo .env."""
    host = os.getenv("SMTP_HOST")
    port = int(os.getenv("SMTP_PORT", "0") or 0)
    user = os.getenv("SMTP_USER", "")
    password = os.getenv("SMTP_PASSWORD", "")
    sender = os.getenv("SMTP_FROM") or user
    use_tls = os.getenv("SMTP_USE_TLS", "1") != "0"

    if not host or not port or not sender:
        raise RuntimeError("Falta configurar SMTP_HOST, SMTP_PORT y SMTP_FROM para enviar correos.")

    message = EmailMessage()
    message["Subject"] = asunto
    message["From"] = sender
    message["To"] = destinatario
    message.set_content(cuerpo)

    with smtplib.SMTP(host, port, timeout=30) as server:
        server.ehlo()
        if use_tls:
            server.starttls()
            server.ehlo()
        if user and password:
            server.login(user, password)
        server.send_message(message)


def enviar_correo_prueba(destinatario, nombre_torneo=""):
    """Envía un mensaje corto para validar la configuración SMTP del sistema."""
    subject = "Correo de prueba - Sistema Karate"
    body = (
        "Este es un correo de prueba del sistema de torneos de karate.\n\n"
        + (f"Torneo asociado: {nombre_torneo}\n\n" if nombre_torneo else "")
        + "Si recibiste este mensaje, la configuración SMTP está funcionando correctamente."
    )
    enviar_correo(destinatario, subject, body)


def procesar_notificaciones_torneos(db, torneo_id=None):
    """Envía recordatorios a sensei responsables cuando un torneo está próximo."""
    today = date.today()
    query = "SELECT * FROM torneos WHERE notificaciones_activas = 1"
    params = []
    if torneo_id is not None:
        query += " AND id = ?"
        params.append(torneo_id)
    query += " ORDER BY COALESCE(fecha_torneo, '9999-12-31') ASC"
    tournaments = db.execute(query, params).fetchall()

    summary = {"enviados": 0, "omitidos": 0, "errores": []}
    for tournament in tournaments:
        fecha = parsear_fecha(tournament["fecha_torneo"])
        correo = normalizar_texto(tournament["correo_sensei_responsable"])
        dias_aviso = tournament["dias_aviso"] if tournament["dias_aviso"] is not None else 7
        if not fecha or not correo:
            summary["omitidos"] += 1
            continue

        dias_restantes = (fecha - today).days
        if dias_restantes < 0 or dias_restantes > dias_aviso:
            summary["omitidos"] += 1
            continue

        ultima = parsear_fecha(tournament["ultima_notificacion"])
        if ultima == today:
            summary["omitidos"] += 1
            continue

        try:
            subject = f"Recordatorio torneo: {tournament['nombre_torneo']}"
            body = (
                f"Hola {normalizar_texto(tournament['sensei_responsable']) or 'Sensei'},\n\n"
                f"Este es un recordatorio automático del sistema de registro de karate.\n\n"
                f"Torneo: {tournament['nombre_torneo']}\n"
                f"Fecha: {tournament['fecha_torneo'] or 'Sin fecha'}\n"
                f"Participantes asignados: {tournament['cantidad_participantes'] or 0}\n"
                f"Faltan {dias_restantes} día(s) para el torneo.\n\n"
                "Revisa los competidores y la información del torneo en la plataforma.\n"
            )
            enviar_correo(correo, subject, body)
            db.execute(
                "UPDATE torneos SET ultima_notificacion = ?, actualizado_en = ? WHERE id = ?",
                (today.strftime("%Y-%m-%d"), datetime.now().strftime("%Y-%m-%d %H:%M:%S"), tournament["id"]),
            )
            summary["enviados"] += 1
        except Exception as exc:
            summary["errores"].append(f"{tournament['nombre_torneo']}: {exc}")
    return summary


def guardar_torneo_y_asignaciones(db, torneo_id=None, creado_por_usuario_id=None):
    """Crea o actualiza un torneo y sincroniza sus competidores asignados."""
    nombre_torneo = normalizar_texto(request.form.get("nombre_torneo"))
    fecha_torneo = normalizar_texto(request.form.get("fecha_torneo"))
    sensei = normalizar_texto(request.form.get("sensei_responsable"))
    telefono = normalizar_texto(request.form.get("telefono_sensei_responsable"))
    correo_sensei = normalizar_texto(request.form.get("correo_sensei_responsable"))
    kata_activo = 1 if request.form.get("kata_activo") == "on" else 0
    kumite_activo = 1 if request.form.get("kumite_activo") == "on" else 0
    categorias_extra = 1 if request.form.get("categorias_extra") == "on" else 0

    if not kata_activo and not kumite_activo:
        raise ValueError("Debes seleccionar al menos una modalidad del torneo: Kata o Kumite.")

    if not nombre_torneo:
        raise ValueError("El nombre del torneo es obligatorio.")

    selected = [int(value) for value in request.form.getlist("competidor_ids") if str(value).isdigit()]
    nuevos, nuevos_errores = parsear_nuevos_competidores(request.form, db=db)
    if nuevos_errores:
        raise ValueError(" ".join(nuevos_errores))
    participant_count = len(set(selected)) + len(nuevos)
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    if torneo_id is None:
        cursor = db.execute(
            """
            INSERT INTO torneos
            (nombre_torneo, fecha_torneo, cantidad_participantes, sensei_responsable, telefono_sensei_responsable, correo_sensei_responsable, kata_activo, kumite_activo, categorias_extra, creado_por_usuario_id, creado_en, actualizado_en)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (nombre_torneo, fecha_torneo, participant_count, sensei, telefono, correo_sensei, kata_activo, kumite_activo, categorias_extra, creado_por_usuario_id, now, now),
        )
        torneo_id = cursor.lastrowid
    else:
        db.execute(
            """
            UPDATE torneos
            SET nombre_torneo=?, fecha_torneo=?, cantidad_participantes=?, sensei_responsable=?, telefono_sensei_responsable=?, correo_sensei_responsable=?, kata_activo=?, kumite_activo=?, categorias_extra=?, actualizado_en=?
            WHERE id=?
            """,
            (nombre_torneo, fecha_torneo, participant_count, sensei, telefono, correo_sensei, kata_activo, kumite_activo, categorias_extra, now, torneo_id),
        )
        db.execute("DELETE FROM torneo_competidores WHERE torneo_id = ?", (torneo_id,))

    for competitor_id in set(selected):
        asignar_competidor_a_torneo(db, torneo_id, competitor_id)

    updated = 0
    created = 0
    for row in nuevos:
        competitor_id, action = crear_o_actualizar_competidor_por_nombre(db, row)
        asignar_competidor_a_torneo(db, torneo_id, competitor_id)
        if action == "actualizado":
            updated += 1
        else:
            created += 1

    real_count = db.execute(
        "SELECT COUNT(*) AS total FROM torneo_competidores WHERE torneo_id = ?",
        (torneo_id,),
    ).fetchone()["total"]
    db.execute(
        "UPDATE torneos SET cantidad_participantes = ?, actualizado_en = ? WHERE id = ?",
        (real_count, now, torneo_id),
    )
    return torneo_id, {"asignados": real_count, "actualizados": updated, "creados": created}


def _import_results_dir() -> Path:
    """Retorna la carpeta temporal donde se almacenan los resultados de importación."""
    base = Path(tempfile.gettempdir()) / "karate_registro_import_results"
    base.mkdir(parents=True, exist_ok=True)
    return base


def _import_result_path(result_id: str) -> Path:
    """Construye la ruta absoluta del archivo JSON asociado a un resultado."""
    return _import_results_dir() / f"{result_id}.json"


def _save_import_result_payload(payload):
    """Persiste en disco el payload de importación y devuelve su identificador."""
    result_id = session.get("last_import_result_id") or uuid.uuid4().hex
    path = _import_result_path(result_id)
    path.write_text(json.dumps(payload, ensure_ascii=False, default=str), encoding="utf-8")
    session["last_import_result_id"] = result_id
    session["last_import_errors_filename"] = payload.get("nombre_archivo_errores", "errores_importacion.xlsx")
    return result_id


def _load_import_result_payload():
    """Recupera desde disco el payload de importación guardado para la sesión."""
    result_id = session.get("last_import_result_id")
    if not result_id:
        return {}
    path = _import_result_path(result_id)
    if not path.exists():
        return {}
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return {}


def guardar_errores_importacion_en_sesion(errores, nombre_base="errores_importacion"):
    """Guarda únicamente errores para descarga reutilizando el almacenamiento persistente."""
    payload = _load_import_result_payload() or {}
    payload["errores"] = errores
    payload["nombre_archivo_errores"] = f"{nombre_base}.xlsx"
    _save_import_result_payload(payload)


def dataframe_errores_importacion():
    """Convierte los errores persistidos del último resultado a un DataFrame exportable."""
    filas = []
    payload = _load_import_result_payload()
    for item in payload.get("errores", []):
        sugerencias_ui = item.get("sugerencias_ui") or []
        filas.append({
            "Fila": item.get("fila"),
            "Nombre": item.get("nombre"),
            "Error": " | ".join(item.get("detalle") or []),
            "Posible corrección": " | ".join(
                [f"{s.get('campo')}: {s.get('valor_malo')} -> {s.get('valor_bueno')}" for s in sugerencias_ui]
            ),
        })
    return pd.DataFrame(filas)


def generar_excel_en_memoria(dataframe, sheet_name):
    """Genera un archivo Excel en memoria listo para descarga HTTP."""
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        dataframe.to_excel(writer, index=False, sheet_name=sheet_name)
    output.seek(0)
    return output


# Alias de compatibilidad para versiones previas del proyecto.
obtener_niveles = obtener_categorias
opciones_nivel_kata = opciones_categoria_kata
opciones_nivel_kumite = opciones_categoria_kumite
guardar_nivel_catalogo = guardar_categoria_catalogo
preparar_dataframe_niveles = preparar_dataframe_categorias


COLOR_ROJO = "FF0000"
COLOR_AZUL = "0000FF"
RED_SIDE = Border(left=Side(style="medium", color=COLOR_ROJO), right=Side(style="medium", color=COLOR_ROJO), top=Side(style="medium", color=COLOR_ROJO), bottom=Side(style="medium", color=COLOR_ROJO))
BLUE_SIDE = Border(left=Side(style="medium", color=COLOR_AZUL), right=Side(style="medium", color=COLOR_AZUL), top=Side(style="medium", color=COLOR_AZUL), bottom=Side(style="medium", color=COLOR_AZUL))
BYE_FILL = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
NAME_FONT = Font(bold=True, size=10)
HEADER_FONT = Font(bold=True, size=14)


def clasificar_categoria_desde_texto(valor):
    """Clasifica una categoría textual en Novicio/Avanzado/Master/General para ordenar exportaciones."""
    texto = normalizar_texto(valor).upper()
    if "MASTER" in texto:
        return "Master"
    if "NOVIC" in texto:
        return "Novicio"
    if "AVANZ" in texto:
        return "Avanzado"
    return "General"


def limpiar_nombre_archivo(texto):
    """Convierte un texto arbitrario en un nombre de archivo seguro y legible."""
    limpio = normalizar_texto(texto)
    limpio = re.sub(r"[^A-Za-z0-9áéíóúÁÉÍÓÚñÑ _+()-]+", "", limpio)
    limpio = re.sub(r"\s+", " ", limpio).strip()
    return limpio or "Sin_categoria"


def realizar_sorteo_estrategico(df_cat):
    """Ordena una categoría priorizando la dispersión de dojos con mayor presencia.

    Mantiene todas las columnas originales del DataFrame para no perder metadatos
    como ``id`` del competidor al momento de sembrar la llave y luego generar
    combates automáticos.
    """
    if df_cat.empty:
        return pd.DataFrame(columns=list(df_cat.columns) if hasattr(df_cat, "columns") else ["nombre", "dojo"])

    frecuencia_dojo = df_cat["dojo"].fillna("").map(normalizar_texto).value_counts().to_dict()
    df_tmp = df_cat.copy()
    columnas_originales = list(df_tmp.columns)
    df_tmp["dojo"] = df_tmp["dojo"].fillna("").map(normalizar_texto)
    df_tmp["frecuencia_dojo"] = df_tmp["dojo"].map(lambda dojo: frecuencia_dojo.get(dojo, 0))
    df_tmp = df_tmp.sample(frac=1).reset_index(drop=True)
    df_tmp = df_tmp.sort_values(by=["frecuencia_dojo", "dojo", "nombre"], ascending=[False, True, True], kind="stable")
    return df_tmp[columnas_originales].reset_index(drop=True)


def _bracket_segment_start(index, segment_size):
    """Devuelve el inicio del segmento del bracket que contiene el slot indicado."""
    return (index // segment_size) * segment_size


def _penalizacion_slot(slots, index, participante):
    """Calcula el costo de poner un competidor en un slot específico.

    Penaliza con mucha fuerza cruces del mismo dojo en primera ronda y, con menor
    peso, la posibilidad de que se encuentren en segunda ronda. También intenta
    separar a dojos repetidos en segmentos más grandes para mejorar la distribución
    general del bracket.
    """
    dojo = normalizar_texto(participante.get("dojo")) or "Sin dojo"
    penalty = 0

    pair_start = _bracket_segment_start(index, 2)
    for pos in range(pair_start, min(pair_start + 2, len(slots))):
        rival = slots[pos]
        if rival and normalizar_texto(rival.get("dojo")) == dojo:
            penalty += 1000

    second_round_start = _bracket_segment_start(index, 4)
    for pos in range(second_round_start, min(second_round_start + 4, len(slots))):
        if pos == index:
            continue
        rival = slots[pos]
        if rival and normalizar_texto(rival.get("dojo")) == dojo:
            penalty += 120

    quarter_start = _bracket_segment_start(index, 8)
    for pos in range(quarter_start, min(quarter_start + 8, len(slots))):
        if pos == index:
            continue
        rival = slots[pos]
        if rival and normalizar_texto(rival.get("dojo")) == dojo:
            penalty += 18

    half_start = _bracket_segment_start(index, 16)
    for pos in range(half_start, min(half_start + 16, len(slots))):
        if pos == index:
            continue
        rival = slots[pos]
        if rival and normalizar_texto(rival.get("dojo")) == dojo:
            penalty += 4

    center = (len(slots) - 1) / 2
    penalty += abs(index - center) * 0.01
    return penalty


def sembrar_bracket_optimo(df_sorteado):
    """Siembra el bracket completo minimizando cruces tempranos del mismo dojo.

    En vez de emparejar secuencialmente, reparte a todos los competidores dentro del
    bracket final (con byes incluidos cuando corresponda). Así se reduce no solo el
    choque en primera ronda, sino también la probabilidad de toparse en segunda
    ronda cuando la cantidad de participantes lo permite.
    """
    participantes = df_sorteado.to_dict("records")
    total_competidores = len(participantes)
    if total_competidores == 0:
        return []

    total_slots = int(2 ** math.ceil(math.log2(total_competidores or 1)))
    slots = [None] * total_slots
    spread_order = list(range(total_slots))
    center = (total_slots - 1) / 2
    spread_order.sort(key=lambda idx: (abs(idx - center), idx % 2, idx))

    for participante in participantes:
        mejor_indice = None
        mejor_score = None
        for idx in spread_order:
            if slots[idx] is not None:
                continue
            score = _penalizacion_slot(slots, idx, participante)
            if mejor_score is None or score < mejor_score:
                mejor_score = score
                mejor_indice = idx
        slots[mejor_indice] = participante

    return slots


def dibujar_rondas_siguientes(ws, columna_actual, fila_inicio, num_encuentros_previos, espaciado):
    """Dibuja las columnas posteriores del bracket a partir de la primera ronda."""
    if num_encuentros_previos < 2:
        return

    num_encuentros_nueva_ronda = num_encuentros_previos // 2
    columna_nueva = columna_actual + 3
    col_letra_nueva = get_column_letter(columna_nueva)
    espaciado_nuevo = (espaciado * 2) + 2

    ws[f"{col_letra_nueva}3"] = "Final" if num_encuentros_previos == 2 else "Siguiente"

    current_row = fila_inicio
    for i in range(num_encuentros_nueva_ronda):
        fila_ganador = current_row + (espaciado // 2)
        ws.merge_cells(f"{col_letra_nueva}{fila_ganador}:{get_column_letter(columna_nueva + 1)}{fila_ganador}")
        ws[f"{col_letra_nueva}{fila_ganador}"].border = RED_SIDE if i % 2 == 0 else BLUE_SIDE
        current_row += espaciado_nuevo

    dibujar_rondas_siguientes(ws, columna_nueva, fila_inicio, num_encuentros_nueva_ronda, espaciado_nuevo)


def generar_bracket_excel_bytes(bracket_slots, titulo):
    """Construye en memoria un archivo Excel con la llave de una categoría.

    Recibe el bracket ya sembrado, incluyendo slots vacíos que se renderizan como
    BYE. Esto permite respetar la distribución optimizada por dojo.
    """
    total_slots = max(len(bracket_slots), 1)
    bracket_map = []
    for participante in bracket_slots:
        if participante is None:
            bracket_map.append("<< BYE >>")
        else:
            bracket_map.append(f"{participante['nombre']} / {participante['dojo']}")

    wb = Workbook()
    ws = wb.active
    ws.title = "Bracket"
    ws["A1"] = f"🥋 {titulo}"
    ws["A1"].font = HEADER_FONT

    row_offset = 4
    spacing = 1
    current_row = row_offset
    for i, info in enumerate(bracket_map):
        ws.merge_cells(f"A{current_row}:B{current_row}")
        cell = ws[f"A{current_row}"]
        cell.value = info
        cell.font = NAME_FONT
        if info == "<< BYE >>":
            cell.fill = BYE_FILL
        else:
            cell.border = RED_SIDE if i % 2 == 0 else BLUE_SIDE
        current_row += 1 + spacing

    dibujar_rondas_siguientes(ws, 1, row_offset, total_slots // 2, spacing)
    ws.column_dimensions["A"].width = 40
    ws.column_dimensions["B"].width = 5

    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output.getvalue()




def construir_rondas_preview(bracket_slots):
    """Convierte un bracket sembrado en una estructura amigable para vista previa web.

    La primera ronda muestra participantes reales o BYE. Las rondas siguientes se
    representan como plazas de ganador, suficientes para que el usuario visualice
    el árbol antes de exportarlo.
    """
    total_slots = max(len(bracket_slots), 1)
    rounds = []

    primera_ronda = []
    for idx in range(0, total_slots, 2):
        duelo = []
        for slot in bracket_slots[idx:idx + 2]:
            if slot is None:
                duelo.append({"label": "BYE", "dojo": "", "is_bye": True})
            else:
                duelo.append({
                    "label": normalizar_texto(slot.get("nombre")) or "Competidor",
                    "dojo": normalizar_texto(slot.get("dojo")),
                    "is_bye": False,
                })
        while len(duelo) < 2:
            duelo.append({"label": "BYE", "dojo": "", "is_bye": True})
        primera_ronda.append({"match": idx // 2 + 1, "slots": duelo})

    rounds.append({"title": "Primera ronda", "matches": primera_ronda})

    num_matches = len(primera_ronda)
    round_names = {
        1: "Final",
        2: "Semifinal",
        4: "Cuartos de final",
        8: "Octavos de final",
    }
    while num_matches > 1:
        num_matches //= 2
        title = round_names.get(num_matches, f"Ronda de {num_matches}")
        rounds.append({
            "title": title,
            "matches": [
                {
                    "match": i + 1,
                    "slots": [
                        {"label": "Ganador", "dojo": "", "is_placeholder": True},
                        {"label": "Ganador", "dojo": "", "is_placeholder": True},
                    ],
                }
                for i in range(num_matches)
            ],
        })

    return rounds


def obtener_vista_previa_llaves_torneo(db, torneo_id, modalidad_filtro=None, categoria_filtro=None):
    """Construye una vista previa web de las llaves de un torneo antes de exportarlas."""
    torneo = db.execute(
        """
        SELECT t.*, u.logo_dojo_path, u.dojo AS dojo_creador
        FROM torneos t
        LEFT JOIN usuarios u ON u.id = t.creado_por_usuario_id
        WHERE t.id = ?
        """,
        (torneo_id,),
    ).fetchone()

    if not torneo:
        raise ValueError("El torneo no existe.")

    preview = []
    opciones_categorias_por_modalidad = {"KATA": [], "KUMITE": []}

    # Primero recopilamos todas las opciones disponibles sin filtro para los combos.
    for modalidad in ["KATA", "KUMITE"]:
        categorias_modalidad = []
        for llave in _iter_torneo_brackets(db, torneo_id, modalidad_filtro=modalidad):
            categorias_modalidad.append(llave["categoria"])
        opciones_categorias_por_modalidad[modalidad] = sorted(dict.fromkeys(categorias_modalidad))

    # Luego construimos la vista filtrada.
    for llave in _iter_torneo_brackets(
        db,
        torneo_id,
        modalidad_filtro=modalidad_filtro,
        categoria_filtro=categoria_filtro,
    ):
        dojos = Counter(
            normalizar_texto(item["dojo"]) or "Sin dojo"
            for item in llave["participantes"]
        )
        preview.append({
            "modalidad": llave["modalidad"],
            "categoria": llave["categoria"],
            "clasificacion": clasificar_categoria_desde_texto(llave["categoria"]),
            "participantes": len(llave["participantes"]),
            "dojos": dict(dojos.most_common()),
            "rounds": construir_rondas_preview(llave["bracket_slots"]),
            "sexo_grupo": llave.get("sexo_grupo", ""),
        })

    modalidad_actual = (
        normalizar_texto(modalidad_filtro).upper()
        if normalizar_texto(modalidad_filtro).upper() in {"KATA", "KUMITE"}
        else ""
    )

    if modalidad_actual:
        categorias_disponibles = opciones_categorias_por_modalidad.get(modalidad_actual, [])
    else:
        categorias_disponibles = sorted({
            cat
            for cats in opciones_categorias_por_modalidad.values()
            for cat in cats
        })

    return {
        "torneo": dict(torneo),
        "categorias_preview": preview,
        "total_llaves": len(preview),
        "total_participaciones": sum(item["participantes"] for item in preview),
        "filtro_modalidad": modalidad_actual,
        "filtro_categoria": normalizar_texto(categoria_filtro),
        "modalidades_disponibles": ["KATA", "KUMITE"],
        "categorias_disponibles": categorias_disponibles,
    }

def generar_zip_llaves_torneo(db, torneo_id):
    """Genera un ZIP con todas las llaves KATA/KUMITE de un torneo agrupadas por categoría y sexo."""
    torneo = db.execute("SELECT * FROM torneos WHERE id = ?", (torneo_id,)).fetchone()
    if not torneo:
        raise ValueError("El torneo no existe.")

    output = BytesIO()
    archivos_generados = 0
    resumen_rows = []
    with zipfile.ZipFile(output, "w", compression=zipfile.ZIP_DEFLATED) as zip_file:
        for llave in _iter_torneo_brackets(db, torneo_id):
            contenido = generar_bracket_excel_bytes(
                llave['bracket_slots'],
                f"{torneo['nombre_torneo']} - {llave['modalidad']} - {llave['categoria']}"
            )
            clasificacion = clasificar_categoria_desde_texto(llave['categoria'])
            nombre_archivo = limpiar_nombre_archivo(llave['categoria']) + ".xlsx"
            ruta_zip = f"{llave['modalidad']}/{clasificacion}/{nombre_archivo}"
            zip_file.writestr(ruta_zip, contenido)
            archivos_generados += 1
            resumen_rows.append({
                'Modalidad': llave['modalidad'],
                'Categoría': llave['categoria'],
                'Sexo Grupo': llave.get('sexo_grupo', ''),
                'Clasificación': clasificar_categoria_desde_texto(llave['categoria']),
                'Participantes': len(llave['participantes']),
            })

        resumen = pd.DataFrame(resumen_rows)
        if not resumen.empty:
            zip_file.writestr("resumen_llaves.xlsx", generar_excel_en_memoria(resumen, "Resumen").getvalue())

    if archivos_generados == 0:
        raise ValueError("No se encontraron categorías válidas para generar llaves.")
    output.seek(0)
    return output, archivos_generados


def calcular_metricas_participantes(participantes, extras_por_competidor=None):
    """Calcula indicadores agregados para una lista de competidores.

    Los totales de personas (total, mujeres, hombres) siguen siendo por
    competidor único, mientras que las métricas de Kata/Kumite y top categorías
    consideran también las categorías extra aprobadas.
    """
    filas = [dict(p) for p in participantes]
    total = len(filas)
    mujeres = sum(1 for p in filas if normalizar_texto(p.get("sexo")).lower() == "femenino")
    hombres = sum(1 for p in filas if normalizar_texto(p.get("sexo")).lower() == "masculino")

    kata_entries = construir_inscripciones_modalidad(filas, 'KATA', extras_por_competidor)
    kumite_entries = construir_inscripciones_modalidad(filas, 'KUMITE', extras_por_competidor)

    dojos = Counter(normalizar_texto(p.get("dojo")) or "Sin dojo" for p in filas)
    categorias_kata = Counter(item['categoria'] for item in kata_entries if normalizar_texto(item.get('categoria')))
    categorias_kumite = Counter(item['categoria'] for item in kumite_entries if normalizar_texto(item.get('categoria')))

    kata_ids = {item['id'] for item in kata_entries if item.get('id') is not None}
    kumite_ids = {item['id'] for item in kumite_entries if item.get('id') is not None}

    return {
        "total": total,
        "mujeres": mujeres,
        "hombres": hombres,
        "sin_sexo": max(total - mujeres - hombres, 0),
        "kata": len(kata_entries),
        "kumite": len(kumite_entries),
        "inscripciones_totales": len(kata_entries) + len(kumite_entries),
        "competidores_unicos": total,
        "competidores_kata": len(kata_ids),
        "competidores_kumite": len(kumite_ids),
        "solo_kata": len(kata_ids - kumite_ids),
        "solo_kumite": len(kumite_ids - kata_ids),
        "ambos": len(kata_ids & kumite_ids),
        "sin_modalidad": len({p.get('id') for p in filas if p.get('id') is not None} - (kata_ids | kumite_ids)),
        "top_dojos": dojos.most_common(5),
        "top_categorias_kata": categorias_kata.most_common(5),
        "top_categorias_kumite": categorias_kumite.most_common(5),
    }


def obtener_dashboard_data(db, torneo_id=None):
    """Construye métricas globales y, opcionalmente, métricas detalladas de un torneo."""
    global_rows = db.execute("SELECT * FROM competidores ORDER BY nombre ASC").fetchall()
    torneos_rows = db.execute("SELECT id, nombre_torneo, fecha_torneo, cantidad_participantes FROM torneos ORDER BY COALESCE(fecha_torneo, '9999-12-31') ASC, nombre_torneo ASC").fetchall()
    proximos_torneos = db.execute("SELECT id, nombre_torneo, fecha_torneo, cantidad_participantes FROM torneos ORDER BY COALESCE(fecha_torneo, '9999-12-31') ASC, nombre_torneo ASC LIMIT 5").fetchall()
    extras_globales = obtener_categorias_extra_aprobadas(db, competidor_ids=[row["id"] for row in global_rows])
    global_metrics = calcular_metricas_participantes(global_rows, extras_globales)
    global_metrics["torneos"] = len(torneos_rows)

    torneo = None
    torneo_metrics = None
    if torneo_id:
        torneo = db.execute("SELECT * FROM torneos WHERE id = ?", (torneo_id,)).fetchone()
        if torneo:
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
            extras_torneo = obtener_categorias_extra_aprobadas(db, torneo_id=torneo_id)
            torneo_metrics = calcular_metricas_participantes(participantes, extras_torneo)
            torneo_metrics["modalidades"] = {
                "kata": {
                    "activa": bool(torneo["kata_activo"]) if "kata_activo" in torneo.keys() else True,
                    "inscripciones": torneo_metrics.get("kata", 0),
                    "categorias": len({
                        row["categoria_kata"]
                        for row in participantes
                        if row["kata"] == "SI" and row["categoria_kata"]
                    }),
                },
                "kumite": {
                    "activa": bool(torneo["kumite_activo"]) if "kumite_activo" in torneo.keys() else True,
                    "inscripciones": torneo_metrics.get("kumite", 0),
                    "categorias": len({
                        row["categoria_kumite"]
                        for row in participantes
                        if row["kumite"] == "SI" and row["categoria_kumite"]
                    }),
                },
                "categorias_extra": {
                    "activa": bool(torneo["categorias_extra"]) if "categorias_extra" in torneo.keys() else False,
                    "inscripciones": len(extras_torneo or []),
                    "categorias": len({row["categoria"] for row in (extras_torneo or []) if row["categoria"]}),
                },
            }
    return {
        "torneos": torneos_rows,
        "proximos_torneos": proximos_torneos,
        "global_metrics": global_metrics,
        "torneo": torneo,
        "torneo_metrics": torneo_metrics,
    }


def construir_error_importacion(fila, nombre, detalle, row_data=None, sugerencias_map=None, valores_originales=None):
    """Construye una estructura estándar de error para la pantalla de importación.

    La salida incluye mensajes en rojo (errores) y posibles reemplazos en azul para
    permitir aplicar cambios individuales o masivos desde la interfaz.
    """
    sugerencias_map = sugerencias_map or {}
    valores_originales = valores_originales or {}
    sugerencias_ui = []
    if sugerencias_map.get("categoria_kata"):
        sugerencias_ui.append({
            "campo": "Categoria Kata",
            "valor_malo": valores_originales.get("categoria_kata") or row_data.get("categoria_kata") if row_data else "",
            "valor_bueno": sugerencias_map["categoria_kata"],
        })
    if sugerencias_map.get("categoria_kumite"):
        sugerencias_ui.append({
            "campo": "Categoria Kumite",
            "valor_malo": valores_originales.get("categoria_kumite") or row_data.get("categoria_kumite") if row_data else "",
            "valor_bueno": sugerencias_map["categoria_kumite"],
        })
    return {
        "fila": fila,
        "nombre": nombre or "Sin nombre",
        "detalle": detalle,
        "row_data": row_data or {},
        "sugerencias_map": sugerencias_map,
        "sugerencias_ui": sugerencias_ui,
        "can_apply": bool(sugerencias_map),
    }


def guardar_resultado_importacion_en_sesion(payload):
    """Guarda el resultado completo de una importación fuera de la cookie de sesión."""
    _save_import_result_payload(payload)


def obtener_resultado_importacion_sesion():
    """Recupera el último resultado de importación persistido para la sesión activa."""
    return _load_import_result_payload() or {}


def actualizar_resultado_importacion_sesion(payload):
    """Sobrescribe el resultado persistido manteniendo sincronizado el archivo descargable."""
    _save_import_result_payload(payload)


def aplicar_sugerencias_a_fila_error(error_entry):
    """Devuelve una copia de la fila con las sugerencias propuestas ya aplicadas."""
    row_data = dict(error_entry.get("row_data") or {})
    for campo, valor in (error_entry.get("sugerencias_map") or {}).items():
        row_data[campo] = valor
    return preparar_competidor_form_data(row_data)


# ============================== COMBATES, RANKING Y DIPLOMAS ==============================

def _iter_torneo_brackets(db, torneo_id, modalidad_filtro=None, categoria_filtro=None):
    """Itera por cada llave del torneo devolviendo inscripciones y bracket sembrado.

    Además de la modalidad y categoría, separa por sexo cuando corresponda para
    evitar mezclar hombres y mujeres en una misma llave. Solo se conserva la mezcla
    cuando la categoría es explícitamente mixta.
    """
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
    filas = [dict(row) for row in participantes]
    extras_por_competidor = obtener_categorias_extra_aprobadas(db, torneo_id=torneo_id)

    for modalidad in ["KATA", "KUMITE"]:
        if modalidad_filtro and modalidad != normalizar_texto(modalidad_filtro).upper():
            continue

        inscripciones = construir_inscripciones_modalidad(filas, modalidad, extras_por_competidor)
        if not inscripciones:
            continue

        buckets = {}
        for item in inscripciones:
            categoria = normalizar_texto(item.get('categoria'))
            if not categoria:
                continue
            sexo_grupo = obtener_grupo_sexo_llave(categoria, item.get('sexo'))
            llave_categoria = construir_nombre_llave(categoria, sexo_grupo)
            key = (categoria, sexo_grupo)
            bucket = buckets.setdefault(key, {
                'modalidad': modalidad,
                'categoria_base': categoria,
                'categoria': llave_categoria,
                'sexo_grupo': sexo_grupo,
                'participantes': [],
            })
            bucket['participantes'].append(item)

        for (_categoria_base, _sexo), bucket in sorted(buckets.items(), key=lambda x: (x[0][0], x[0][1])):
            if categoria_filtro and normalizar_texto(bucket['categoria']) != normalizar_texto(categoria_filtro):
                continue
            registros_categoria = bucket['participantes']
            if not registros_categoria:
                continue
            df_cat = pd.DataFrame(registros_categoria)
            if df_cat.empty:
                continue
            df_sorteado = realizar_sorteo_estrategico(df_cat)
            bracket_slots = sembrar_bracket_optimo(df_sorteado)
            yield {
                'modalidad': modalidad,
                'categoria': bucket['categoria'],
                'categoria_base': bucket['categoria_base'],
                'sexo_grupo': bucket['sexo_grupo'],
                'participantes': registros_categoria,
                'bracket_slots': bracket_slots,
            }


def generar_combates_torneo(db, torneo_id):
    """Regenera todos los combates del torneo a partir de las llaves actuales.

    Crea la ronda 1 y también los placeholders de rondas posteriores para permitir
    el avance automático de ganadores. Las llaves con BYE avanzan automáticamente.
    """
    torneo = db.execute("SELECT * FROM torneos WHERE id = ?", (torneo_id,)).fetchone()
    if not torneo:
        raise ValueError("El torneo no existe.")

    db.execute("DELETE FROM combates WHERE torneo_id = ?", (torneo_id,))
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    total_generados = 0

    for llave in _iter_torneo_brackets(db, torneo_id):
        slots = list(llave["bracket_slots"])
        total_slots = max(len(slots), 1)
        num_matches = total_slots // 2
        rondas = int(math.log2(total_slots)) if total_slots > 1 else 1

        combate_ids = {}
        for ronda in range(1, rondas + 1):
            cantidad = max(total_slots // (2 ** ronda), 1)
            for posicion in range(cantidad):
                competidor1_id = None
                competidor2_id = None
                estado = "pendiente"
                if ronda == 1:
                    i = posicion * 2
                    c1 = slots[i] if i < len(slots) else None
                    c2 = slots[i + 1] if i + 1 < len(slots) else None
                    competidor1_id = c1.get("id") if c1 else None
                    competidor2_id = c2.get("id") if c2 else None
                    if competidor1_id is None and competidor2_id is None:
                        estado = "bye"
                cur = db.execute(
                    """
                    INSERT INTO combates (
                        torneo_id, modalidad, categoria, ronda, posicion,
                        competidor1_id, competidor2_id, estado, creado_en, actualizado_en
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        torneo_id,
                        llave["modalidad"],
                        llave["categoria"],
                        ronda,
                        posicion,
                        competidor1_id,
                        competidor2_id,
                        estado,
                        now,
                        now,
                    ),
                )
                combate_ids[(ronda, posicion)] = cur.lastrowid
                total_generados += 1

        # Avance automático de BYEs en primera ronda.
        for posicion in range(num_matches):
            combate = db.execute("SELECT * FROM combates WHERE id = ?", (combate_ids[(1, posicion)],)).fetchone()
            c1 = combate["competidor1_id"]
            c2 = combate["competidor2_id"]
            if c1 and not c2:
                registrar_resultado_combate(db, combate["id"], c1, auto=True)
            elif c2 and not c1:
                registrar_resultado_combate(db, combate["id"], c2, auto=True)
            elif not c1 and not c2:
                db.execute("UPDATE combates SET estado = 'bye', actualizado_en = ? WHERE id = ?", (now, combate["id"]))

    return total_generados


def registrar_resultado_combate(db, combate_id, ganador_id, auto=False):
    """Guarda el ganador de un combate y lo avanza automáticamente a la ronda siguiente."""
    combate = db.execute("SELECT * FROM combates WHERE id = ?", (combate_id,)).fetchone()
    if not combate:
        raise ValueError("El combate no existe.")
    if ganador_id not in {combate["competidor1_id"], combate["competidor2_id"]}:
        raise ValueError("El ganador debe ser uno de los competidores del combate.")

    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    nuevo_estado = "auto" if auto else "finalizado"
    db.execute(
        "UPDATE combates SET ganador_id = ?, estado = ?, actualizado_en = ? WHERE id = ?",
        (ganador_id, nuevo_estado, now, combate_id),
    )

    siguiente = db.execute(
        """
        SELECT * FROM combates
        WHERE torneo_id = ? AND modalidad = ? AND categoria = ? AND ronda = ? AND posicion = ?
        """,
        (
            combate["torneo_id"],
            combate["modalidad"],
            combate["categoria"],
            combate["ronda"] + 1,
            combate["posicion"] // 2,
        ),
    ).fetchone()

    if siguiente:
        campo = "competidor1_id" if combate["posicion"] % 2 == 0 else "competidor2_id"
        db.execute(
            f"UPDATE combates SET {campo} = ?, actualizado_en = ? WHERE id = ?",
            (ganador_id, now, siguiente["id"]),
        )
        siguiente = db.execute("SELECT * FROM combates WHERE id = ?", (siguiente["id"],)).fetchone()
        # Auto-avanzar si el rival es BYE o si solo quedó un lado disponible.
        if siguiente["competidor1_id"] and not siguiente["competidor2_id"]:
            total_de_esta_ronda = db.execute(
                "SELECT COUNT(*) AS total FROM combates WHERE torneo_id = ? AND modalidad = ? AND categoria = ? AND ronda = ?",
                (siguiente["torneo_id"], siguiente["modalidad"], siguiente["categoria"], siguiente["ronda"]),
            ).fetchone()["total"]
            if total_de_esta_ronda == 1 or combate["ronda"] == 1 or auto:
                registrar_resultado_combate(db, siguiente["id"], siguiente["competidor1_id"], auto=True)
        elif siguiente["competidor2_id"] and not siguiente["competidor1_id"]:
            total_de_esta_ronda = db.execute(
                "SELECT COUNT(*) AS total FROM combates WHERE torneo_id = ? AND modalidad = ? AND categoria = ? AND ronda = ?",
                (siguiente["torneo_id"], siguiente["modalidad"], siguiente["categoria"], siguiente["ronda"]),
            ).fetchone()["total"]
            if total_de_esta_ronda == 1 or combate["ronda"] == 1 or auto:
                registrar_resultado_combate(db, siguiente["id"], siguiente["competidor2_id"], auto=True)


def obtener_combates_torneo(db, torneo_id):
    """Obtiene todos los combates de un torneo con nombres y dojos listos para pantalla."""
    rows = db.execute(
        """
        SELECT cb.*, 
               c1.nombre AS competidor1_nombre, c1.dojo AS competidor1_dojo,
               c2.nombre AS competidor2_nombre, c2.dojo AS competidor2_dojo,
               g.nombre AS ganador_nombre
        FROM combates cb
        LEFT JOIN competidores c1 ON c1.id = cb.competidor1_id
        LEFT JOIN competidores c2 ON c2.id = cb.competidor2_id
        LEFT JOIN competidores g ON g.id = cb.ganador_id
        WHERE cb.torneo_id = ?
        ORDER BY cb.modalidad ASC, cb.categoria COLLATE NOCASE ASC, cb.ronda ASC, cb.posicion ASC
        """,
        (torneo_id,),
    ).fetchall()

    grouped = []
    current_key = None
    current = None
    for row in rows:
        key = (row["modalidad"], row["categoria"])
        if key != current_key:
            current = {"modalidad": row["modalidad"], "categoria": row["categoria"], "rondas": {}}
            grouped.append(current)
            current_key = key
        current["rondas"].setdefault(row["ronda"], []).append(dict(row))
    return grouped


def obtener_ranking_dojos(db, torneo_id=None, limit=10):
    """Calcula un ranking simple de dojos según resultados cerrados de combates.

    Puntos: Oro 5, Plata 3, Bronce 1. Si aún no hay finales cerradas, devuelve lista vacía.
    """
    where = ""
    params = []
    if torneo_id:
        where = " WHERE cb.torneo_id = ?"
        params.append(torneo_id)

    finales = db.execute(
        f"""
        SELECT cb.*, g.dojo AS dojo_ganador,
               CASE WHEN cb.ganador_id = cb.competidor1_id THEN c2.dojo ELSE c1.dojo END AS dojo_finalista
        FROM combates cb
        LEFT JOIN competidores g ON g.id = cb.ganador_id
        LEFT JOIN competidores c1 ON c1.id = cb.competidor1_id
        LEFT JOIN competidores c2 ON c2.id = cb.competidor2_id
        {where}
        AND cb.estado IN ('finalizado', 'auto')
        AND cb.ronda = (
            SELECT MAX(cb2.ronda) FROM combates cb2
            WHERE cb2.torneo_id = cb.torneo_id AND cb2.modalidad = cb.modalidad AND cb2.categoria = cb.categoria
        )
        """,
        tuple(params),
    ).fetchall() if where else db.execute(
        """
        SELECT cb.*, g.dojo AS dojo_ganador,
               CASE WHEN cb.ganador_id = cb.competidor1_id THEN c2.dojo ELSE c1.dojo END AS dojo_finalista
        FROM combates cb
        LEFT JOIN competidores g ON g.id = cb.ganador_id
        LEFT JOIN competidores c1 ON c1.id = cb.competidor1_id
        LEFT JOIN competidores c2 ON c2.id = cb.competidor2_id
        WHERE cb.estado IN ('finalizado', 'auto')
        AND cb.ronda = (
            SELECT MAX(cb2.ronda) FROM combates cb2
            WHERE cb2.torneo_id = cb.torneo_id AND cb2.modalidad = cb.modalidad AND cb2.categoria = cb.categoria
        )
        """
    ).fetchall()

    puntos = Counter()
    for row in finales:
        dojo_oro = normalizar_texto(row["dojo_ganador"]) or "Sin dojo"
        puntos[dojo_oro] += 5
        dojo_plata = normalizar_texto(row["dojo_finalista"]) or "Sin dojo"
        if dojo_plata and dojo_plata != "Sin dojo":
            puntos[dojo_plata] += 3

        semifinales = db.execute(
            """
            SELECT cb.*, c1.dojo AS dojo1, c2.dojo AS dojo2
            FROM combates cb
            LEFT JOIN competidores c1 ON c1.id = cb.competidor1_id
            LEFT JOIN competidores c2 ON c2.id = cb.competidor2_id
            WHERE cb.torneo_id = ? AND cb.modalidad = ? AND cb.categoria = ? AND cb.ronda = ? AND cb.estado IN ('finalizado', 'auto')
            """,
            (row["torneo_id"], row["modalidad"], row["categoria"], max(row["ronda"] - 1, 0)),
        ).fetchall()
        for semi in semifinales:
            perdedor_dojo = None
            if semi["ganador_id"] == semi["competidor1_id"]:
                perdedor_dojo = normalizar_texto(semi["dojo2"]) or "Sin dojo"
            elif semi["ganador_id"] == semi["competidor2_id"]:
                perdedor_dojo = normalizar_texto(semi["dojo1"]) or "Sin dojo"
            if perdedor_dojo and perdedor_dojo != "Sin dojo":
                puntos[perdedor_dojo] += 1

    return puntos.most_common(limit)


def _valor_row(row, key, default=""):
    """Obtiene valores de sqlite3.Row o dict sin romper si la columna no existe."""
    if row is None:
        return default
    if isinstance(row, dict):
        valor = row.get(key, default)
    else:
        try:
            valor = row[key]
        except Exception:
            valor = default
    return default if valor is None else valor


def _obtener_participantes_diploma(db, torneo_id, participante_ids=None):
    params = [torneo_id]
    filtro = ""
    if participante_ids:
        participante_ids = [int(x) for x in participante_ids if x]
        if participante_ids:
            placeholders = ",".join(["?"] * len(participante_ids))
            filtro = f" AND c.id IN ({placeholders})"
            params.extend(participante_ids)
    return db.execute(
        f"""
        SELECT c.id, c.nombre, c.dojo, c.club_id,
               COALESCE(cl.nombre, NULLIF(TRIM(c.dojo), ''), 'Sin club') AS club,
               c.categoria_kata, c.categoria_kumite, c.sexo, c.edad, c.peso
        FROM competidores c
        INNER JOIN torneo_competidores tc ON tc.competidor_id = c.id
        LEFT JOIN clubes cl ON cl.id = c.club_id
        WHERE tc.torneo_id = ? {filtro}
        ORDER BY c.nombre COLLATE NOCASE ASC
        """,
        tuple(params),
    ).fetchall()


def _dibujar_marco_diploma(pdf, width, height, plantilla, daruma_path='', logo_path=''):
    from reportlab.lib.units import cm
    if plantilla == "sumi":
        pdf.setStrokeColorRGB(0.15, 0.15, 0.16)
    elif plantilla == "sakura":
        pdf.setStrokeColorRGB(0.84, 0.22, 0.36)
    else:
        pdf.setStrokeColorRGB(0.75, 0.0, 0.05)
    pdf.setLineWidth(3)
    pdf.rect(1.2 * cm, 1.2 * cm, width - 2.4 * cm, height - 2.4 * cm)
    if plantilla == "sakura":
        pdf.setFont("Helvetica", 20)
        pdf.setFillColorRGB(0.92, 0.45, 0.58)
        for x, y in [(2.0, 3.0), (3.0, 16.5), (22.5, 4.2), (25.0, 15.5), (14.5, 18.0)]:
            pdf.drawString(x * cm, y * cm, "*")
        pdf.setFillColorRGB(0, 0, 0)
    if daruma_path and os.path.exists(daruma_path):
        try:
            pdf.drawImage(daruma_path, 2.0 * cm, height - 5.2 * cm, width=3.2 * cm, height=3.2 * cm, preserveAspectRatio=True, mask='auto')
        except Exception:
            pass
    if logo_path and os.path.exists(logo_path):
        try:
            pdf.drawImage(logo_path, width - 5.2 * cm, height - 5.2 * cm, width=3.2 * cm, height=3.2 * cm, preserveAspectRatio=True, mask='auto')
        except Exception:
            pass


def _dibujar_diploma_base(pdf, width, height, torneo, row, plantilla='clasica', titulo='Diploma de Participación', subtitulo='', texto_central='Por su valiosa participación en el torneo.', modalidad='', categoria='', posicion=''):
    from reportlab.lib.units import cm
    fecha = normalizar_texto(_valor_row(torneo, "fecha_torneo"))
    logo_path = normalizar_texto(_valor_row(torneo, "logo_dojo_path"))
    daruma_path = str((Path(__file__).resolve().parent.parent / "static" / "daruma.png"))
    _dibujar_marco_diploma(pdf, width, height, plantilla, daruma_path, logo_path)
    pdf.setFillColorRGB(0, 0, 0)
    pdf.setFont("Helvetica-Bold", 26)
    pdf.drawCentredString(width / 2, height - 4 * cm, titulo)
    pdf.setFont("Helvetica", 14)
    pdf.drawCentredString(width / 2, height - 5.5 * cm, normalizar_texto(_valor_row(torneo, "nombre_torneo")))
    if subtitulo:
        pdf.setFont("Helvetica-Bold", 12)
        pdf.drawCentredString(width / 2, height - 6.5 * cm, subtitulo)
    if posicion:
        pdf.setFont("Helvetica-Bold", 18)
        pdf.drawCentredString(width / 2, height / 2 + 2.3 * cm, posicion)
    pdf.setFont("Helvetica-Bold", 24)
    pdf.drawCentredString(width / 2, height / 2 + 0.9 * cm, normalizar_texto(_valor_row(row, "nombre")) or "Participante")
    pdf.setFont("Helvetica", 14)
    club = normalizar_texto(_valor_row(row, "club")) or normalizar_texto(_valor_row(row, "dojo")) or "Sin club"
    pdf.drawCentredString(width / 2, height / 2 - 0.4 * cm, f"Club/Dojo: {club}")
    if modalidad or categoria:
        detalle = " · ".join([x for x in [normalizar_texto(modalidad), normalizar_texto(categoria)] if x])
        pdf.drawCentredString(width / 2, height / 2 - 1.25 * cm, detalle)
    pdf.drawCentredString(width / 2, height / 2 - 2.2 * cm, texto_central)
    if fecha:
        pdf.drawCentredString(width / 2, 3.4 * cm, f"Fecha: {fecha}")
    organizador = normalizar_texto(_valor_row(torneo, "dojo_creador")) or "Organización de Torneos de Karate"
    pdf.drawCentredString(width / 2, 2.2 * cm, organizador)
    pdf.showPage()


def generar_diplomas_torneo_pdf(db, torneo_id, participante_ids=None, titulo_extra='', plantilla='clasica', tipo='participacion', modalidad='', categoria=''):
    """Genera diplomas de participación seguros, filtrables por categoría/modalidad."""
    try:
        from reportlab.lib.pagesizes import A4, landscape
        from reportlab.pdfgen import canvas
    except ModuleNotFoundError as exc:
        raise ModuleNotFoundError("Falta la librería 'reportlab'. Ejecuta: pip install -r requirements.txt") from exc
    torneo = db.execute("SELECT * FROM torneos WHERE id = ?", (torneo_id,)).fetchone()
    if not torneo:
        raise ValueError("El torneo no existe.")
    participantes = _obtener_participantes_diploma(db, torneo_id, participante_ids=participante_ids)
    if not participantes:
        raise ValueError("El torneo no tiene competidores/as asignados para estos diplomas.")
    output = BytesIO()
    pdf = canvas.Canvas(output, pagesize=landscape(A4))
    width, height = landscape(A4)
    subtitulo = normalizar_texto(titulo_extra) or " · ".join([x for x in [normalizar_texto(modalidad), normalizar_texto(categoria)] if x])
    for row in participantes:
        _dibujar_diploma_base(pdf, width, height, torneo, row, plantilla=plantilla, titulo="Diploma de Participación", subtitulo=subtitulo, texto_central="Por su valiosa participación y asistencia en el torneo.", modalidad=modalidad, categoria=categoria)
    pdf.save()
    output.seek(0)
    return output


def obtener_ganadores_diplomas(db, torneo_id):
    """Calcula diplomas de lugares desde combates finalizados: 1°, 2° y 3° por modalidad/categoría."""
    finales = db.execute(
        """
        SELECT cb.*, g.nombre AS ganador_nombre, g.dojo AS ganador_dojo,
               COALESCE(clg.nombre, NULLIF(TRIM(g.dojo), ''), 'Sin club') AS ganador_club,
               c1.nombre AS c1_nombre, c1.dojo AS c1_dojo, COALESCE(cl1.nombre, NULLIF(TRIM(c1.dojo), ''), 'Sin club') AS c1_club,
               c2.nombre AS c2_nombre, c2.dojo AS c2_dojo, COALESCE(cl2.nombre, NULLIF(TRIM(c2.dojo), ''), 'Sin club') AS c2_club
        FROM combates cb
        LEFT JOIN competidores g ON g.id = cb.ganador_id
        LEFT JOIN clubes clg ON clg.id = g.club_id
        LEFT JOIN competidores c1 ON c1.id = cb.competidor1_id
        LEFT JOIN clubes cl1 ON cl1.id = c1.club_id
        LEFT JOIN competidores c2 ON c2.id = cb.competidor2_id
        LEFT JOIN clubes cl2 ON cl2.id = c2.club_id
        WHERE cb.torneo_id = ? AND cb.estado IN ('finalizado','auto') AND cb.ganador_id IS NOT NULL
          AND cb.ronda = (SELECT MAX(cb2.ronda) FROM combates cb2 WHERE cb2.torneo_id=cb.torneo_id AND cb2.modalidad=cb.modalidad AND cb2.categoria=cb.categoria)
        ORDER BY cb.modalidad, cb.categoria
        """, (torneo_id,),
    ).fetchall()
    ganadores = []
    vistos = set()
    def add(pid, nombre, dojo, club, modalidad, categoria, lugar, texto):
        if not pid or not normalizar_texto(nombre):
            return
        key = (pid, modalidad, categoria, lugar)
        if key in vistos:
            return
        vistos.add(key)
        ganadores.append({"id": pid, "nombre": normalizar_texto(nombre), "dojo": normalizar_texto(dojo), "club": normalizar_texto(club) or normalizar_texto(dojo) or "Sin club", "modalidad": normalizar_texto(modalidad), "categoria": normalizar_texto(categoria), "lugar": lugar, "texto_lugar": texto})
    for final in finales:
        modalidad = normalizar_texto(_valor_row(final, "modalidad")); categoria = normalizar_texto(_valor_row(final, "categoria")); ganador_id = _valor_row(final, "ganador_id", None)
        add(ganador_id, _valor_row(final, "ganador_nombre"), _valor_row(final, "ganador_dojo"), _valor_row(final, "ganador_club"), modalidad, categoria, 1, "Primer Lugar")
        c1_id = _valor_row(final, "competidor1_id", None); c2_id = _valor_row(final, "competidor2_id", None)
        if ganador_id == c1_id:
            add(c2_id, _valor_row(final, "c2_nombre"), _valor_row(final, "c2_dojo"), _valor_row(final, "c2_club"), modalidad, categoria, 2, "Segundo Lugar")
        elif ganador_id == c2_id:
            add(c1_id, _valor_row(final, "c1_nombre"), _valor_row(final, "c1_dojo"), _valor_row(final, "c1_club"), modalidad, categoria, 2, "Segundo Lugar")
        semis = db.execute(
            """
            SELECT cb.*, c1.nombre AS c1_nombre, c1.dojo AS c1_dojo, COALESCE(cl1.nombre, NULLIF(TRIM(c1.dojo), ''), 'Sin club') AS c1_club,
                   c2.nombre AS c2_nombre, c2.dojo AS c2_dojo, COALESCE(cl2.nombre, NULLIF(TRIM(c2.dojo), ''), 'Sin club') AS c2_club
            FROM combates cb
            LEFT JOIN competidores c1 ON c1.id = cb.competidor1_id
            LEFT JOIN clubes cl1 ON cl1.id = c1.club_id
            LEFT JOIN competidores c2 ON c2.id = cb.competidor2_id
            LEFT JOIN clubes cl2 ON cl2.id = c2.club_id
            WHERE cb.torneo_id=? AND cb.modalidad=? AND cb.categoria=? AND cb.ronda=? AND cb.estado IN ('finalizado','auto') AND cb.ganador_id IS NOT NULL
            """, (torneo_id, modalidad, categoria, max(int(_valor_row(final, "ronda", 1))-1, 1)),
        ).fetchall()
        for semi in semis:
            sg = _valor_row(semi, "ganador_id", None)
            if sg == _valor_row(semi, "competidor1_id", None):
                add(_valor_row(semi, "competidor2_id", None), _valor_row(semi, "c2_nombre"), _valor_row(semi, "c2_dojo"), _valor_row(semi, "c2_club"), modalidad, categoria, 3, "Tercer Lugar")
            elif sg == _valor_row(semi, "competidor2_id", None):
                add(_valor_row(semi, "competidor1_id", None), _valor_row(semi, "c1_nombre"), _valor_row(semi, "c1_dojo"), _valor_row(semi, "c1_club"), modalidad, categoria, 3, "Tercer Lugar")
    return ganadores


def generar_diplomas_lugares_torneo_pdf(db, torneo_id, plantilla='clasica', modalidad_filtro=None, categoria_filtro=None):
    """Genera diplomas de 1°, 2° y 3° lugar por modalidad/categoría."""
    try:
        from reportlab.lib.pagesizes import A4, landscape
        from reportlab.pdfgen import canvas
    except ModuleNotFoundError as exc:
        raise ModuleNotFoundError("Falta la librería 'reportlab'. Ejecuta: pip install -r requirements.txt") from exc
    torneo = db.execute("SELECT * FROM torneos WHERE id = ?", (torneo_id,)).fetchone()
    if not torneo:
        raise ValueError("El torneo no existe.")
    ganadores = obtener_ganadores_diplomas(db, torneo_id)
    if modalidad_filtro:
        ganadores = [g for g in ganadores if g["modalidad"].upper() == normalizar_texto(modalidad_filtro).upper()]
    if categoria_filtro:
        ganadores = [g for g in ganadores if g["categoria"] == normalizar_texto(categoria_filtro)]
    if not ganadores:
        raise ValueError("No hay resultados finalizados para generar diplomas de lugares.")
    output = BytesIO(); pdf = canvas.Canvas(output, pagesize=landscape(A4)); width, height = landscape(A4)
    for row in ganadores:
        _dibujar_diploma_base(pdf, width, height, torneo, row, plantilla=plantilla, titulo="Diploma de Premiación", subtitulo=f"{row['modalidad']} · {row['categoria']}", texto_central="Por su destacado resultado en la competencia.", modalidad=row["modalidad"], categoria=row["categoria"], posicion=row["texto_lugar"])
    pdf.save(); output.seek(0); return output


def generar_diplomas_torneo_zip_por_categoria(db, torneo_id, plantilla='clasica', incluir_lugares=False):
    """Genera un ZIP con diplomas separados por categoría/modalidad. Participación y opcionalmente lugares."""
    output = BytesIO(); archivos = 0
    with zipfile.ZipFile(output, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for llave in _iter_torneo_brackets(db, torneo_id):
            ids = []
            for p in llave.get("participantes", []):
                pid = p.get("id") if isinstance(p, dict) else _valor_row(p, "id", None)
                if pid:
                    ids.append(pid)
            if not ids:
                continue
            modalidad = normalizar_texto(llave.get('modalidad')); categoria = normalizar_texto(llave.get('categoria'))
            pdf = generar_diplomas_torneo_pdf(db, torneo_id, participante_ids=ids, titulo_extra=f"{modalidad} · {categoria}", plantilla=plantilla, modalidad=modalidad, categoria=categoria)
            carpeta = limpiar_nombre_archivo(modalidad) or "Modalidad"
            zf.writestr(f"Participacion/{carpeta}/{limpiar_nombre_archivo(categoria)}.pdf", pdf.getvalue()); archivos += 1
            if incluir_lugares:
                try:
                    pdf_lugares = generar_diplomas_lugares_torneo_pdf(db, torneo_id, plantilla=plantilla, modalidad_filtro=modalidad, categoria_filtro=categoria)
                    zf.writestr(f"Lugares/{carpeta}/{limpiar_nombre_archivo(categoria)}.pdf", pdf_lugares.getvalue()); archivos += 1
                except ValueError:
                    pass
    if archivos == 0:
        raise ValueError("No hay categorías con participantes para generar diplomas.")
    output.seek(0); return output, archivos
# ============================== CLUBES, MEDALLERO Y REPORTES PRO ==============================

def obtener_o_crear_club_id(db, nombre_club):
    """Sincroniza el texto Dojo con una tabla real de clubes."""
    nombre = normalizar_texto(nombre_club)
    if not nombre:
        return None
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    row = db.execute("SELECT id FROM clubes WHERE nombre = ?", (nombre,)).fetchone()
    if row:
        return row["id"]
    cur = db.execute("INSERT INTO clubes (nombre, creado_en, actualizado_en) VALUES (?, ?, ?)", (nombre, now, now))
    return cur.lastrowid


def obtener_clubes(db):
    """Lista clubes/dojos con cantidad de competidores y usuarios relacionados."""
    return db.execute(
        """
        SELECT cl.*,
               COUNT(DISTINCT c.id) AS competidores,
               COUNT(DISTINCT u.id) AS usuarios
        FROM clubes cl
        LEFT JOIN competidores c ON c.club_id = cl.id OR (c.club_id IS NULL AND TRIM(c.dojo) = cl.nombre)
        LEFT JOIN usuarios u ON u.club_id = cl.id OR (u.club_id IS NULL AND TRIM(u.dojo) = cl.nombre)
        GROUP BY cl.id
        ORDER BY cl.nombre COLLATE NOCASE ASC
        """
    ).fetchall()


def guardar_club(db, nombre, ciudad='', comuna='', contacto='', correo='', club_id=None):
    nombre = normalizar_texto(nombre)
    if not nombre:
        raise ValueError("El nombre del club/dojo es obligatorio.")
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    if club_id:
        db.execute("UPDATE clubes SET nombre=?, ciudad=?, comuna=?, contacto=?, correo=?, actualizado_en=? WHERE id=?", (nombre, normalizar_texto(ciudad), normalizar_texto(comuna), normalizar_texto(contacto), normalizar_texto(correo), now, club_id))
    else:
        db.execute("INSERT OR IGNORE INTO clubes (nombre, ciudad, comuna, contacto, correo, creado_en, actualizado_en) VALUES (?, ?, ?, ?, ?, ?, ?)", (nombre, normalizar_texto(ciudad), normalizar_texto(comuna), normalizar_texto(contacto), normalizar_texto(correo), now, now))
    db.execute("UPDATE competidores SET club_id=(SELECT id FROM clubes WHERE nombre=TRIM(competidores.dojo)) WHERE TRIM(dojo)=?", (nombre,))
    db.execute("UPDATE usuarios SET club_id=(SELECT id FROM clubes WHERE nombre=TRIM(usuarios.dojo)) WHERE TRIM(dojo)=?", (nombre,))


def obtener_medallero(db, torneo_id=None):
    """Calcula medallero por club: oro/plata/bronce usando finales y semifinales."""
    params = []
    where = ""
    if torneo_id:
        where = " AND cb.torneo_id = ?"
        params.append(torneo_id)
    finales = db.execute(f"""
        SELECT cb.*, g.dojo AS dojo_oro,
               CASE WHEN cb.ganador_id = cb.competidor1_id THEN c2.dojo ELSE c1.dojo END AS dojo_plata
        FROM combates cb
        LEFT JOIN competidores g ON g.id = cb.ganador_id
        LEFT JOIN competidores c1 ON c1.id = cb.competidor1_id
        LEFT JOIN competidores c2 ON c2.id = cb.competidor2_id
        WHERE cb.estado IN ('finalizado','auto') {where}
        AND cb.ronda = (
            SELECT MAX(cb2.ronda) FROM combates cb2
            WHERE cb2.torneo_id=cb.torneo_id AND cb2.modalidad=cb.modalidad AND cb2.categoria=cb.categoria
        )
        """, tuple(params)).fetchall()
    medallas = {}
    def add(dojo, key):
        dojo = normalizar_texto(dojo) or "Sin club"
        medallas.setdefault(dojo, {"club": dojo, "oro": 0, "plata": 0, "bronce": 0, "total": 0, "puntos": 0})
        medallas[dojo][key] += 1
        medallas[dojo]["total"] += 1
        medallas[dojo]["puntos"] += {"oro": 5, "plata": 3, "bronce": 1}[key]
    for final in finales:
        add(final["dojo_oro"], "oro")
        if final["dojo_plata"]:
            add(final["dojo_plata"], "plata")
        semis = db.execute("""
            SELECT cb.*, c1.dojo AS dojo1, c2.dojo AS dojo2
            FROM combates cb
            LEFT JOIN competidores c1 ON c1.id = cb.competidor1_id
            LEFT JOIN competidores c2 ON c2.id = cb.competidor2_id
            WHERE cb.torneo_id=? AND cb.modalidad=? AND cb.categoria=? AND cb.ronda=? AND cb.estado IN ('finalizado','auto')
            """, (final["torneo_id"], final["modalidad"], final["categoria"], max(final["ronda"]-1, 1))).fetchall()
        for semi in semis:
            if semi["ganador_id"] == semi["competidor1_id"] and semi["dojo2"]:
                add(semi["dojo2"], "bronce")
            elif semi["ganador_id"] == semi["competidor2_id"] and semi["dojo1"]:
                add(semi["dojo1"], "bronce")
    return sorted(medallas.values(), key=lambda x: (-x["oro"], -x["plata"], -x["bronce"], x["club"]))


def detectar_categorias_pocas_y_fusiones(db, torneo_id, minimo=3):
    """Detecta llaves débiles y propone fusiones cercanas dentro de la misma modalidad/sexo."""
    llaves = []
    for llave in _iter_torneo_brackets(db, torneo_id):
        llaves.append({"modalidad": llave["modalidad"], "categoria": llave["categoria"], "sexo_grupo": llave.get("sexo_grupo", ""), "participantes": len(llave["participantes"]), "categoria_base": llave.get("categoria_base", llave["categoria"])})
    pocas = [x for x in llaves if x["participantes"] < minimo]
    sugerencias = []
    for item in pocas:
        candidatas = [x for x in llaves if x is not item and x["modalidad"] == item["modalidad"] and x.get("sexo_grupo") == item.get("sexo_grupo")]
        candidatas.sort(key=lambda x: (abs(x["participantes"] - item["participantes"]), x["categoria"]))
        if candidatas:
            mejor = candidatas[0]
            sugerencias.append({"modalidad": item["modalidad"], "categoria_origen": item["categoria"], "participantes_origen": item["participantes"], "categoria_sugerida": mejor["categoria"], "participantes_sugerida": mejor["participantes"], "total_estimado": item["participantes"] + mejor["participantes"], "motivo": "Misma modalidad y grupo de sexo; revisar edad/grado/peso antes de aprobar."})
    return {"pocas": pocas, "sugerencias": sugerencias, "minimo": minimo}


def obtener_historial_combates(db, torneo_id, limit=20):
    return db.execute("""
        SELECT cb.*, c1.nombre AS competidor1_nombre, c2.nombre AS competidor2_nombre, g.nombre AS ganador_nombre
        FROM combates cb
        LEFT JOIN competidores c1 ON c1.id = cb.competidor1_id
        LEFT JOIN competidores c2 ON c2.id = cb.competidor2_id
        LEFT JOIN competidores g ON g.id = cb.ganador_id
        WHERE cb.torneo_id=? AND cb.estado IN ('finalizado','auto')
        ORDER BY cb.actualizado_en DESC, cb.id DESC
        LIMIT ?
        """, (torneo_id, limit)).fetchall()


def obtener_resumen_live(db, torneo_id):
    grupos = obtener_combates_torneo(db, torneo_id)
    pendientes = []
    for grupo in grupos:
        for ronda, combates in grupo.get("rondas", {}).items():
            for combate in combates:
                if combate.get("estado") == "pendiente" and (combate.get("competidor1_id") or combate.get("competidor2_id")):
                    pendientes.append(combate)
    return {"grupos": grupos, "historial": obtener_historial_combates(db, torneo_id), "proximo": pendientes[0] if pendientes else None}


