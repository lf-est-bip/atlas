#!/usr/bin/env python3
"""Validador y estandarizador de Excels de layout para Atlas.

Transforma archivos Excel ("Information Request" y variantes de distintos bancos)
al formato canonico esperado por los generadores de Atlas (`atlas_origen_mapper.py`
y `atlas_generar_transformacion.py`), preservando:
  1. Bloque Destino completo (datos esperados por destino).
  2. Bloque Origen completo (contrato de Atlas.md).
  3. Bloque de Reglas de Transformacion / Homologacion.
  4. Cero perdida de informacion: cualquier columna adicional u hoja extra del
     Excel original se conserva intacta.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import unicodedata
from dataclasses import dataclass, field
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
import yaml

HOJA_DATOS_CANONICA = "Information Request"
HOJA_CATALOGOS_CANONICA = "Source Value Lists"

COLUMNAS_DESTINO_CANONICAS = [
    "ID",
    "Entidad / Tabla destino",
    "Nombre del campo destino",
    "Descripción campo destino",
    "Tipo de dato destino",
    "Longitud destino",
    "Formato destino",
    "Mandatory",
    "Lista de valores destino",
    "Nombre lista de valores destino",
]

COLUMNAS_ORIGEN_CANONICAS = [
    "Sistema origen",
    "Tabla origen física",
    "Nombre del campo",
    "Tipo de campo",
    "Tipo de campos en la extracción",
    "Longitud del campo",
    "Descripción del formato",
    "Obligatorio",
    "Lista de valores",
    "Nombre lista de valores",
    "Descripción de diferencias del campo",
    "Comentario",
]

COLUMNAS_TRANSFORMACION_CANONICAS = [
    "Regla de transformación",
    "Regla de homologación",
    "Llave de unión",
    "Regla de calidad / validación",
]

COLUMNAS_CANONICAS = (
    COLUMNAS_DESTINO_CANONICAS
    + COLUMNAS_ORIGEN_CANONICAS
    + COLUMNAS_TRANSFORMACION_CANONICAS
)

COLUMNAS_CRITICAS_ORIGEN = {
    "Nombre del campo",
    "Tipo de campos en la extracción",
    "Longitud del campo",
    "Obligatorio",
}

COLUMNAS_BOOLEANAS = {
    "Mandatory",
    "Lista de valores destino",
    "Obligatorio",
    "Lista de valores",
}

COLUMNAS_CATALOGO_CANONICAS = [
    "Nombre lista de valores",
    "Valor",
    "Descripción",
]

# Pares de columnas ambiguas que pueden aparecer tanto en Bloque Destino como en Bloque Origen.
# Clave = par (canonica_destino, canonica_origen)
PARES_AMBIGUOS_DEST_ORIG: list[tuple[str, str]] = [
    ("Nombre del campo destino", "Nombre del campo"),
    ("Tipo de dato destino", "Tipo de campos en la extracción"),
    ("Longitud destino", "Longitud del campo"),
    ("Formato destino", "Descripción del formato"),
    ("Mandatory", "Obligatorio"),
    ("Lista de valores destino", "Lista de valores"),
    ("Nombre lista de valores destino", "Nombre lista de valores"),
]

DEST_A_ORIG = dict(PARES_AMBIGUOS_DEST_ORIG)
ORIG_A_DEST = {orig: dest for dest, orig in PARES_AMBIGUOS_DEST_ORIG}

# Columnas que marcan de forma inequivoca el inicio del Bloque Origen
ANCLAS_BLOQUE_ORIGEN = {
    "Sistema origen",
    "Tabla origen física",
    "Tipo de campo",
    "Tipo de campos en la extracción",
    "Descripción de diferencias del campo",
}

# Sinonimos normalizados (sin tildes, minusculas, espacios colapsados)
SINONIMOS_COLUMNAS: dict[str, list[str]] = {
    # --- Bloque Destino ---
    "ID": [
        "id",
        "guid",
        "id destino",
        "field id",
        "target id",
        "id campo destino",
    ],
    "Entidad / Tabla destino": [
        "entidad / tabla destino",
        "entidad destino",
        "tabla destino",
        "target table",
        "target entity",
        "entity",
        "entidad",
        "objeto destino",
        "table name",
    ],
    "Nombre del campo destino": [
        "nombre del campo destino",
        "nombre campo destino",
        "campo destino",
        "target field",
        "target field name",
        "field name",
        "target column",
        "destination field",
        "attribute",
        "attribute name",
        "atributo",
    ],
    "Descripción campo destino": [
        "descripcion campo destino",
        "descripcion del campo destino",
        "descripcion destino",
        "description",
        "field description",
        "target description",
        "descripcion",
        "definicion",
        "business description",
    ],
    "Tipo de dato destino": [
        "tipo de dato destino",
        "tipo dato destino",
        "tipo destino",
        "target data type",
        "target type",
        "data type",
        "tipo de dato",
        "tipo dato",
    ],
    "Longitud destino": [
        "longitud destino",
        "longitud campo destino",
        "target length",
        "length",
        "size",
        "tamano destino",
        "precision destino",
    ],
    "Formato destino": [
        "formato destino",
        "formato campo destino",
        "target format",
        "format",
        "formato esperado",
    ],
    "Mandatory": [
        "mandatory",
        "required",
        "obligatorio destino",
        "requerido destino",
        "target mandatory",
        "nullable destino",
    ],
    "Lista de valores destino": [
        "lista de valores destino",
        "aplica lista destino",
        "target value list",
        "value list",
        "domain",
        "has target value list",
    ],
    "Nombre lista de valores destino": [
        "nombre lista de valores destino",
        "nombre lista destino",
        "nombre catalogo destino",
        "target value list name",
        "target catalog",
        "target catalog name",
        "domain name",
    ],
    # --- Bloque Origen ---
    "Sistema origen": [
        "sistema origen",
        "source system",
        "sistema fuente",
        "aplicativo origen",
        "core origen",
        "sistema",
        "origen sistema",
    ],
    "Tabla origen física": [
        "tabla origen fisica",
        "tabla origen",
        "tabla fisica origen",
        "tabla fisica",
        "source table",
        "source entity",
        "archivo origen",
        "fuente fisica",
    ],
    "Nombre del campo": [
        "nombre del campo",
        "nombre del campo origen",
        "nombre campo origen",
        "nombre campo",
        "campo origen",
        "source field",
        "source field name",
        "source column",
        "columna origen",
        "nombre tecnico",
        "nombre fisico",
    ],
    "Tipo de campo": [
        "tipo de campo",
        "tipo campo",
        "tipo bd origen",
        "tipo dato bd",
        "tipo fisico",
        "source data type",
        "db type",
        "database type",
        "tipo de campo bd",
        "tipo origen",
    ],
    "Tipo de campos en la extracción": [
        "tipo de campos en la extraccion",
        "tipo de campo en la extraccion",
        "tipo extraccion",
        "tipo de extraccion",
        "tipo dato extraccion",
        "extraction type",
        "extraction data type",
    ],
    "Longitud del campo": [
        "longitud del campo",
        "longitud campo",
        "longitud origen",
        "longitud",
        "field length",
        "max length",
        "tamano",
        "tamano del campo",
        "precision",
    ],
    "Descripción del formato": [
        "descripcion del formato",
        "descripcion formato",
        "formato origen",
        "formato",
        "format description",
        "mascara",
        "patron",
        "formato del campo",
    ],
    "Obligatorio": [
        "obligatorio",
        "obligatorio origen",
        "source mandatory",
        "requerido",
        "requerido origen",
        "es obligatorio",
        "not null",
    ],
    "Lista de valores": [
        "lista de valores",
        "aplica lista de valores",
        "aplica lista",
        "tiene lista de valores",
        "has value list",
        "has catalog",
        "lista de equivalencia",
        "aplica catalogo",
        "catalogo",
    ],
    "Nombre lista de valores": [
        "nombre lista de valores",
        "nombre de lista de valores",
        "nombre de la lista de valores",
        "nombre catalogo",
        "nombre del catalogo",
        "catalog name",
        "value list name",
        "source value list",
        "tabla catalogo",
        "lista de valores nombre",
    ],
    "Descripción de diferencias del campo": [
        "descripcion de diferencias del campo",
        "descripcion diferencias",
        "diferencias del campo",
        "diferencias",
        "field differences",
        "gap description",
        "observaciones diferencias",
    ],
    "Comentario": [
        "comentario",
        "comentarios",
        "comentario origen",
        "comment",
        "comments",
        "observacion",
        "observaciones",
        "notes",
        "notas",
        "notas origen",
    ],
    # --- Bloque Transformacion y Homologacion ---
    "Regla de transformación": [
        "regla de transformacion",
        "regla transformacion",
        "reglas de transformacion",
        "transformacion",
        "transformation",
        "transformation rule",
        "transformation rules",
        "transformation logic",
        "logica de transformacion",
        "mapping rule",
        "regla de mapeo",
        "regla de negocio",
        "business rule",
        "formula",
        "expresion",
        "conversion",
    ],
    "Regla de homologación": [
        "regla de homologacion",
        "regla homologacion",
        "homologacion",
        "homologation",
        "equivalencia",
        "tabla de homologacion",
        "tabla homologacion",
        "mapping values",
        "valor por defecto",
        "default value",
    ],
    "Llave de unión": [
        "llave de union",
        "llave union",
        "clave de union",
        "join key",
        "join condition",
        "llave foranea",
        "foreign key",
        "relacion",
        "pk / fk",
    ],
    "Regla de calidad / validación": [
        "regla de calidad / validacion",
        "regla de calidad",
        "regla de validacion",
        "reglas de calidad",
        "reglas de validacion",
        "validation rule",
        "quality rule",
        "validacion",
    ],
}

SINONIMOS_CATALOGO: dict[str, list[str]] = {
    "Nombre lista de valores": [
        "nombre lista de valores",
        "nombre de lista de valores",
        "nombre catalogo",
        "catalogo",
        "catalog",
        "catalog name",
        "list name",
        "value list",
        "value list name",
        "source value list",
        "lista",
        "dominio",
    ],
    "Valor": [
        "valor",
        "valor origen",
        "codigo",
        "codigo origen",
        "code",
        "value",
        "source value",
        "clave",
        "key",
        "id valor",
    ],
    "Descripción": [
        "descripcion",
        "description",
        "nombre",
        "label",
        "etiqueta",
        "detalle",
        "meaning",
        "significado",
    ],
}

HOJA_DATOS_PATRONES = [
    "information request o",
    "information request",
    "info request",
    "layout",
    "mapeo",
    "diccionario",
    "campos",
]

HOJA_CATALOGOS_PATRONES = [
    "source value lists",
    "source value list",
    "value lists",
    "listas de valores",
    "lista de valores",
    "catalogos origen",
    "catalogos",
    "dominios",
    "equivalencias",
]

VALORES_SI = {"si", "s", "yes", "y", "true", "1", "x", "obligatorio", "mandatory"}
VALORES_NO = {"no", "n", "false", "0", "opcional", "optional"}


@dataclass
class Hallazgo:
    severidad: str  # ERROR | ADVERTENCIA | INFO
    codigo: str
    mensaje: str


@dataclass
class ResultadoEstandarizacion:
    archivo_entrada: str
    archivo_salida: str | None
    reporte_salida: str | None
    hoja_datos_detectada: str | None
    fila_encabezado_detectada: int | None
    hoja_catalogos_detectada: str | None
    formato_catalogos_detectado: str | None
    hojas_extra_preservadas: list[str] = field(default_factory=list)
    mapeo_columnas: dict[str, str] = field(default_factory=dict)  # canonica -> original (col)
    columnas_extra_preservadas: list[str] = field(default_factory=list)
    columnas_faltantes: list[str] = field(default_factory=list)
    total_filas_datos: int = 0
    total_filas_nombre_faltante: int = 0
    total_catalogos: int = 0
    total_valores_catalogo: int = 0
    catalogos_faltantes: list[str] = field(default_factory=list)
    hallazgos: list[Hallazgo] = field(default_factory=list)

    @property
    def estado(self) -> str:
        if any(h.severidad == "ERROR" for h in self.hallazgos):
            return "REQUIERE_REVISION"
        if any(h.severidad == "ADVERTENCIA" for h in self.hallazgos):
            return "APTO_CON_ADVERTENCIAS"
        return "APTO"


def normalizar_texto(valor: Any) -> str:
    """Quita tildes, espacios extra, NBSP y pasa a minusculas."""
    if valor is None:
        return ""
    s = str(valor).replace("\u00a0", " ").replace("\n", " ").replace("\r", " ")
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    s = re.sub(r"[^a-zA-Z0-9\s/_-]", " ", s)
    s = re.sub(r"\s+", " ", s).strip().lower()
    return s


def limpiar_celda(valor: Any) -> str | None:
    """Limpia espacios y devuelve None si queda vacio."""
    if valor is None:
        return None
    if isinstance(valor, bool):
        return "Sí" if valor else "No"
    if isinstance(valor, (int, float)):
        if isinstance(valor, float) and valor.is_integer():
            return str(int(valor))
        return str(valor)
    s = str(valor).replace("\u00a0", " ").strip()
    s = re.sub(r"[ \t]+", " ", s)
    return s if s else None


def normalizar_booleano(valor: Any) -> str | None:
    limpio = limpiar_celda(valor)
    if limpio is None:
        return None
    norm = normalizar_texto(limpio)
    if norm in VALORES_SI:
        return "Sí"
    if norm in VALORES_NO:
        return "No"
    return limpio


def descombinar_hoja(ws: openpyxl.worksheet.worksheet.Worksheet) -> int:
    """Descombina celdas y propaga el valor superior izquierdo en encabezados o rangos verticales."""
    rangos = list(ws.merged_cells.ranges)
    for rango in rangos:
        min_col, min_row, max_col, max_row = rango.bounds
        valor_top = ws.cell(row=min_row, column=min_col).value
        ws.unmerge_cells(str(rango))
        if min_row <= 20 or min_col == max_col:
            for r in range(min_row, max_row + 1):
                for c in range(min_col, max_col + 1):
                    ws.cell(row=r, column=c).value = valor_top
    return len(rangos)


def _construir_indice_sinonimos(
    tabla_sinonimos: dict[str, list[str]],
    mapeo_manual: dict[str, str] | None = None,
) -> dict[str, str]:
    indice: dict[str, str] = {}
    for canonica, lista in tabla_sinonimos.items():
        indice[normalizar_texto(canonica)] = canonica
        for alias in lista:
            indice[normalizar_texto(alias)] = canonica
    if mapeo_manual:
        for orig, canonica in mapeo_manual.items():
            if canonica in tabla_sinonimos:
                indice[normalizar_texto(orig)] = canonica
    return indice


def _es_bloque_origen(texto_grupo: str) -> bool:
    t = normalizar_texto(texto_grupo)
    return any(k in t for k in ("origen", "source", "extraccion", "banco"))


def _es_bloque_destino(texto_grupo: str) -> bool:
    t = normalizar_texto(texto_grupo)
    return any(k in t for k in ("destino", "target", "destination", "staging"))


def _es_bloque_transformacion(texto_grupo: str) -> bool:
    t = normalizar_texto(texto_grupo)
    return any(k in t for k in ("transform", "homolog", "mapeo", "regla", "mapping"))


def detectar_fila_encabezado(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    indice_sinonimos: dict[str, str],
    max_filas_busqueda: int = 25,
) -> tuple[int | None, dict[str, tuple[int, str]], list[tuple[int, str]]]:
    """Escanea las primeras filas buscando la mejor coincidencia de encabezados.

    Retorna:
      - fila_encabezado (1-based)
      - mapeo_canonico: {nombre_canonico: (col_idx, texto_original)}
      - extras: lista de (col_idx, nombre_columna_preservada) que no cayeron en canonicas
    """
    mejor_fila: int | None = None
    mejor_puntaje = 0
    mejor_mapeo: dict[str, tuple[int, str]] = {}
    mejor_extras: list[tuple[int, str]] = []

    limite_filas = min(ws.max_row, max_filas_busqueda)
    for row_idx in range(1, limite_filas + 1):
        valores_fila = [ws.cell(row=row_idx, column=c).value for c in range(1, ws.max_column + 1)]
        if not any(limpiar_celda(v) for v in valores_fila):
            continue

        fila_superior = (
            [ws.cell(row=row_idx - 1, column=c).value for c in range(1, ws.max_column + 1)]
            if row_idx > 1
            else [None] * ws.max_column
        )

        mapeo_actual: dict[str, tuple[int, str]] = {}
        extras: list[tuple[int, str]] = []
        puntaje = 0
        en_bloque_origen = False

        for col_idx, raw_val in enumerate(valores_fila, start=1):
            texto_orig = limpiar_celda(raw_val)
            if not texto_orig:
                continue
            norm = normalizar_texto(texto_orig)
            grupo = limpiar_celda(fila_superior[col_idx - 1]) or ""

            if _es_bloque_origen(grupo):
                en_bloque_origen = True
            elif _es_bloque_destino(grupo):
                en_bloque_origen = False

            canonica = indice_sinonimos.get(norm)

            # Desambiguacion inteligente entre Bloque Destino y Bloque Origen
            if canonica in DEST_A_ORIG or canonica in ORIG_A_DEST:
                dest_col = canonica if canonica in DEST_A_ORIG else ORIG_A_DEST[canonica]
                orig_col = DEST_A_ORIG[dest_col]

                if _es_bloque_origen(grupo):
                    canonica = orig_col
                elif _es_bloque_destino(grupo):
                    canonica = dest_col
                elif en_bloque_origen:
                    # Ya cruzamos hacia el bloque origen (despues de Sistema origen / Tabla origen / etc.)
                    canonica = orig_col
                elif canonica == dest_col and dest_col in mapeo_actual and orig_col not in mapeo_actual:
                    # Segunda aparicion -> corresponde al bloque origen
                    canonica = orig_col
                    en_bloque_origen = True
                elif canonica == orig_col and orig_col in mapeo_actual and dest_col not in mapeo_actual:
                    # Aparecio primero sin contexto y luego vuelve a aparecer -> la 1ra era destino, la 2da origen
                    prev_col, prev_txt = mapeo_actual.pop(orig_col)
                    mapeo_actual[dest_col] = (prev_col, prev_txt)
                    canonica = orig_col
                    en_bloque_origen = True

            if canonica in ANCLAS_BLOQUE_ORIGEN:
                en_bloque_origen = True

            if canonica and canonica not in mapeo_actual:
                mapeo_actual[canonica] = (col_idx, texto_orig)
                puntaje += 3 if canonica in COLUMNAS_CRITICAS_ORIGEN else 1
            else:
                # Preservar la columna extra con su nombre original (y prefijo de grupo si aporta contexto)
                nombre_extra = texto_orig
                if grupo and _es_bloque_transformacion(grupo) and normalizar_texto(grupo) not in norm:
                    nombre_extra = f"{grupo} - {texto_orig}"
                extras.append((col_idx, nombre_extra))

        if puntaje > mejor_puntaje:
            mejor_puntaje = puntaje
            mejor_fila = row_idx
            mejor_mapeo = mapeo_actual
            mejor_extras = extras

    if mejor_puntaje < 3:
        return None, {}, []
    return mejor_fila, mejor_mapeo, mejor_extras


def detectar_hoja_datos(
    wb: openpyxl.Workbook,
    indice_sinonimos: dict[str, str],
) -> tuple[str | None, int | None, dict[str, tuple[int, str]], list[tuple[int, str]]]:
    """Selecciona la hoja de datos con mejor puntaje (priorizando nombres conocidos)."""
    mejor_nombre: str | None = None
    mejor_score = -1
    mejor_tupla: tuple[int | None, dict[str, tuple[int, str]], list[tuple[int, str]]] = (None, {}, [])

    for nombre in wb.sheetnames:
        ws = wb[nombre]
        fila, mapeo, extras = detectar_fila_encabezado(ws, indice_sinonimos)
        if fila is None:
            continue
        nombre_norm = normalizar_texto(nombre)
        bonus_nombre = 0
        for idx, pat in enumerate(HOJA_DATOS_PATRONES):
            if pat in nombre_norm:
                bonus_nombre = 20 - idx
                break
        criticas_encontradas = sum(1 for c in COLUMNAS_CRITICAS_ORIGEN if c in mapeo)
        score = criticas_encontradas * 10 + len(mapeo) * 2 + bonus_nombre
        if score > mejor_score:
            mejor_score = score
            mejor_nombre = nombre
            mejor_tupla = (fila, mapeo, extras)

    return mejor_nombre, mejor_tupla[0], mejor_tupla[1], mejor_tupla[2]


def detectar_hoja_catalogos(
    wb: openpyxl.Workbook,
    hoja_datos: str | None,
) -> str | None:
    """Detecta la hoja de catalogos de origen por nombre o por estructura."""
    indice_cat = _construir_indice_sinonimos(SINONIMOS_CATALOGO)
    candidatos: list[tuple[int, str]] = []

    for nombre in wb.sheetnames:
        if nombre == hoja_datos:
            continue
        norm = normalizar_texto(nombre)
        # Evitar confundir "Target Value Lists" con "Source Value Lists" si existe una de origen
        if "target" in norm or "destino" in norm:
            continue
        score = 0
        for idx, pat in enumerate(HOJA_CATALOGOS_PATRONES):
            if pat in norm:
                score += 50 - idx
                break

        ws = wb[nombre]
        for r in range(1, min(ws.max_row, 15) + 1):
            hits = set()
            for c in range(1, min(ws.max_column, 20) + 1):
                txt = normalizar_texto(ws.cell(row=r, column=c).value)
                if txt in indice_cat:
                    hits.add(indice_cat[txt])
            if len(hits) >= 2:
                score += 20
                break
        if score > 0:
            candidatos.append((score, nombre))

    if not candidatos:
        return None
    candidatos.sort(key=lambda x: x[0], reverse=True)
    return candidatos[0][1]


def extraer_catalogos(
    ws: openpyxl.worksheet.worksheet.Worksheet,
) -> tuple[list[tuple[str, str, str | None]], str]:
    """Extrae catalogos en formato vertical (tabla) o bloques horizontales."""
    indice_cat = _construir_indice_sinonimos(SINONIMOS_CATALOGO)

    # 1. Formato A: tabla vertical normalizada
    for r in range(1, min(ws.max_row, 15) + 1):
        mapa: dict[str, int] = {}
        for c in range(1, ws.max_column + 1):
            txt = normalizar_texto(ws.cell(row=r, column=c).value)
            canon = indice_cat.get(txt)
            if canon and canon not in mapa:
                mapa[canon] = c
        if "Nombre lista de valores" in mapa and "Valor" in mapa:
            registros: list[tuple[str, str, str | None]] = []
            ultimo_catalogo: str | None = None
            for row_idx in range(r + 1, ws.max_row + 1):
                cat = limpiar_celda(ws.cell(row=row_idx, column=mapa["Nombre lista de valores"]).value)
                val = limpiar_celda(ws.cell(row=row_idx, column=mapa["Valor"]).value)
                desc = (
                    limpiar_celda(ws.cell(row=row_idx, column=mapa["Descripción"]).value)
                    if "Descripción" in mapa
                    else None
                )
                if cat:
                    ultimo_catalogo = cat
                if val is not None and ultimo_catalogo:
                    registros.append((ultimo_catalogo, val, desc))
            return registros, "tabla_vertical"

    # 2. Formato B: bloques horizontales
    registros_b: list[tuple[str, str, str | None]] = []
    for r in range(1, min(ws.max_row, 6) + 1):
        cols_valor = [
            c
            for c in range(1, ws.max_column + 1)
            if indice_cat.get(normalizar_texto(ws.cell(row=r, column=c).value)) == "Valor"
        ]
        if not cols_valor:
            continue
        for c_val in cols_valor:
            cat_name = limpiar_celda(ws.cell(row=r - 1, column=c_val).value) if r > 1 else None
            if not cat_name:
                continue
            c_desc = None
            if c_val + 1 <= ws.max_column:
                nxt = indice_cat.get(normalizar_texto(ws.cell(row=r, column=c_val + 1).value))
                if nxt == "Descripción":
                    c_desc = c_val + 1
            for row_idx in range(r + 1, ws.max_row + 1):
                val = limpiar_celda(ws.cell(row=row_idx, column=c_val).value)
                desc = limpiar_celda(ws.cell(row=row_idx, column=c_desc).value) if c_desc else None
                if val is None and desc is None:
                    continue
                if val is not None:
                    registros_b.append((cat_name, val, desc))
        if registros_b:
            return registros_b, "bloques_horizontales"

    return [], "no_reconocido"


def _deduplicar_nombres_columnas(nombres: list[str], existentes: set[str]) -> list[str]:
    resultado: list[str] = []
    usados = set(existentes)
    for nombre in nombres:
        candidato = nombre
        sufijo = 2
        while candidato in usados:
            candidato = f"{nombre}_{sufijo}"
            sufijo += 1
        usados.add(candidato)
        resultado.append(candidato)
    return resultado


def escribir_excel_estandarizado(
    ruta_salida: Path,
    columnas_salida: list[str],
    filas_datos: list[dict[str, str | None]],
    filas_catalogos: list[tuple[str, str, str | None]],
    hojas_extra: list[tuple[str, list[list[Any]]]] | None = None,
) -> None:
    """Genera el Excel canonico con Information Request, Source Value Lists y hojas extra."""
    wb_out = openpyxl.Workbook()
    ws_datos = wb_out.active
    ws_datos.title = HOJA_DATOS_CANONICA

    fill_dest = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    fill_orig = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    fill_tran = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
    fill_extra = PatternFill(start_color="EDEDED", end_color="EDEDED", fill_type="solid")
    fill_cat = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    font_header = Font(bold=True, size=10)
    align_header = Alignment(horizontal="center", vertical="center", wrap_text=True)

    set_dest = set(COLUMNAS_DESTINO_CANONICAS)
    set_orig = set(COLUMNAS_ORIGEN_CANONICAS)
    set_tran = set(COLUMNAS_TRANSFORMACION_CANONICAS)

    for col_idx, col_name in enumerate(columnas_salida, start=1):
        cell = ws_datos.cell(row=1, column=col_idx, value=col_name)
        cell.font = font_header
        cell.alignment = align_header
        if col_name in set_dest:
            cell.fill = fill_dest
        elif col_name in set_orig:
            cell.fill = fill_orig
        elif col_name in set_tran:
            cell.fill = fill_tran
        else:
            cell.fill = fill_extra

    for r_idx, fila in enumerate(filas_datos, start=2):
        for c_idx, col_name in enumerate(columnas_salida, start=1):
            ws_datos.cell(row=r_idx, column=c_idx, value=fila.get(col_name))

    ws_datos.freeze_panes = "A2"
    _ajustar_anchos(ws_datos)

    # Hoja Source Value Lists
    ws_cat = wb_out.create_sheet(title=HOJA_CATALOGOS_CANONICA)
    for col_idx, col_name in enumerate(COLUMNAS_CATALOGO_CANONICAS, start=1):
        cell = ws_cat.cell(row=1, column=col_idx, value=col_name)
        cell.font = font_header
        cell.alignment = align_header
        cell.fill = fill_cat

    for r_idx, (cat, val, desc) in enumerate(filas_catalogos, start=2):
        ws_cat.cell(row=r_idx, column=1, value=cat)
        ws_cat.cell(row=r_idx, column=2, value=val)
        ws_cat.cell(row=r_idx, column=3, value=desc)

    ws_cat.freeze_panes = "A2"
    _ajustar_anchos(ws_cat)

    # Preservar hojas adicionales (ej. Target Value Lists, Homologaciones, Notas)
    if hojas_extra:
        for nombre_hoja, matriz in hojas_extra:
            titulo = nombre_hoja[:31]
            if titulo in wb_out.sheetnames:
                titulo = f"{titulo[:27]}_ext"
            ws_ext = wb_out.create_sheet(title=titulo)
            for r_idx, row_vals in enumerate(matriz, start=1):
                for c_idx, val in enumerate(row_vals, start=1):
                    ws_ext.cell(row=r_idx, column=c_idx, value=val)
            _ajustar_anchos(ws_ext)

    ruta_salida.parent.mkdir(parents=True, exist_ok=True)
    wb_out.save(ruta_salida)


def _ajustar_anchos(ws: openpyxl.worksheet.worksheet.Worksheet) -> None:
    for col_idx in range(1, ws.max_column + 1):
        max_len = 12
        for r_idx in range(1, min(ws.max_row, 200) + 1):
            val = ws.cell(row=r_idx, column=col_idx).value
            if val is not None:
                max_len = max(max_len, min(len(str(val)) + 3, 45))
        ws.column_dimensions[get_column_letter(col_idx)].width = max_len


def escribir_reporte_markdown(
    ruta_reporte: Path,
    res: ResultadoEstandarizacion,
    banco_origen: str | None = None,
    banco_destino: str | None = None,
    producto: str | None = None,
) -> None:
    lineas: list[str] = [
        "# Reporte de Estandarización Excel — Atlas",
        "",
        f"- **Estado:** `{res.estado}`",
        f"- **Fecha (UTC):** {datetime.now(timezone.utc).strftime('%Y-%m-%dT%H:%M:%SZ')}",
        f"- **Archivo entrada:** `{res.archivo_entrada}`",
        f"- **Archivo estandarizado:** `{res.archivo_salida or 'N/A (modo solo-validar)'}`",
    ]
    if banco_origen or banco_destino or producto:
        lineas.append(
            f"- **Contexto multi-banco:** origen=`{banco_origen or '-'}`, destino=`{banco_destino or '-'}`, producto=`{producto or '-'}`"
        )

    lineas.extend([
        "",
        "## Resumen de detección",
        f"- **Hoja de datos detectada:** `{res.hoja_datos_detectada}` (encabezado en fila `{res.fila_encabezado_detectada}`)",
        f"- **Hoja de catálogos de origen detectada:** `{res.hoja_catalogos_detectada}` (formato: `{res.formato_catalogos_detectado}`)",
        f"- **Hojas adicionales preservadas intactas:** {', '.join(f'`{h}`' for h in res.hojas_extra_preservadas) if res.hojas_extra_preservadas else 'Ninguna'}",
        f"- **Total filas de datos conservadas:** `{res.total_filas_datos}`",
        f"- **Filas con `nombre_faltante` (preservadas según Atlas.md):** `{res.total_filas_nombre_faltante}`",
        f"- **Catálogos de origen normalizados:** `{res.total_catalogos}` (`{res.total_valores_catalogo}` valores)",
        "",
        "## Mapeo de columnas canónicas aplicado",
        "| Bloque | Columna canónica | Columna original detectada |",
        "|---|---|---|",
    ])

    bloques = [
        ("Destino", COLUMNAS_DESTINO_CANONICAS),
        ("Origen", COLUMNAS_ORIGEN_CANONICAS),
        ("Transformación", COLUMNAS_TRANSFORMACION_CANONICAS),
    ]
    for nombre_bloque, cols in bloques:
        for col in cols:
            orig = res.mapeo_columnas.get(col, "*(no presente en el Excel)*")
            lineas.append(f"| {nombre_bloque} | `{col}` | {orig} |")

    if res.columnas_extra_preservadas:
        lineas.extend([
            "",
            "## Columnas adicionales preservadas (sin pérdida de información)",
            ", ".join(f"`{c}`" for c in res.columnas_extra_preservadas),
        ])

    if res.catalogos_faltantes:
        lineas.extend([
            "",
            "## Catálogos referenciados sin definición en Source Value Lists",
            ", ".join(f"`{c}`" for c in res.catalogos_faltantes),
        ])

    lineas.extend(["", "## Hallazgos"])
    if not res.hallazgos:
        lineas.append("- Sin hallazgos: el Excel cumple el formato canónico de Atlas.")
    else:
        lineas.append("| Severidad | Código | Detalle |")
        lineas.append("|---|---|---|")
        for h in res.hallazgos:
            lineas.append(f"| `{h.severidad}` | `{h.codigo}` | {h.mensaje} |")

    ruta_reporte.parent.mkdir(parents=True, exist_ok=True)
    ruta_reporte.write_text("\n".join(lineas) + "\n", encoding="utf-8")


def cargar_mapeo_manual(ruta: Path | None) -> dict[str, str]:
    if ruta is None:
        return {}
    contenido = ruta.read_text(encoding="utf-8")
    if ruta.suffix.lower() == ".json":
        data = json.loads(contenido)
    else:
        data = yaml.safe_load(contenido) or {}
    if not isinstance(data, dict):
        raise ValueError("El archivo de mapeo manual debe ser un diccionario {columna_original: columna_canonica}.")
    return {str(k): str(v) for k, v in data.items()}


def estandarizar_excel(
    ruta_excel: Path,
    outdir: Path | None = None,
    mapeo_manual: dict[str, str] | None = None,
    solo_validar: bool = False,
    preservar_extras: bool = True,
    banco_origen: str | None = None,
    banco_destino: str | None = None,
    producto: str | None = None,
) -> ResultadoEstandarizacion:
    """Valida y estandariza un Excel de layout al contrato canonico de Atlas sin perder columnas ni hojas."""
    if not ruta_excel.exists():
        raise FileNotFoundError(f"No existe el archivo Excel: {ruta_excel}")

    wb = openpyxl.load_workbook(ruta_excel, data_only=True)
    indice_sinonimos = _construir_indice_sinonimos(SINONIMOS_COLUMNAS, mapeo_manual)

    merges_totales = 0
    for nombre in wb.sheetnames:
        merges_totales += descombinar_hoja(wb[nombre])

    hoja_datos, fila_hdr, mapeo_raw, extras_raw = detectar_hoja_datos(wb, indice_sinonimos)
    hoja_cat = detectar_hoja_catalogos(wb, hoja_datos)

    res = ResultadoEstandarizacion(
        archivo_entrada=str(ruta_excel),
        archivo_salida=None,
        reporte_salida=None,
        hoja_datos_detectada=hoja_datos,
        fila_encabezado_detectada=fila_hdr,
        hoja_catalogos_detectada=hoja_cat,
        formato_catalogos_detectado=None,
    )

    if merges_totales > 0:
        res.hallazgos.append(
            Hallazgo("INFO", "celdas_descombinadas", f"Se descombinaron {merges_totales} rangos de celdas.")
        )

    if hoja_datos is None or fila_hdr is None:
        res.hallazgos.append(
            Hallazgo(
                "ERROR",
                "hoja_datos_no_encontrada",
                "No se pudo identificar una hoja de datos con encabezados compatibles con Information Request.",
            )
        )
        if outdir is not None:
            ruta_rep = outdir / f"{ruta_excel.stem}.reporte_estandarizacion.md"
            res.reporte_salida = str(ruta_rep)
            escribir_reporte_markdown(ruta_rep, res, banco_origen, banco_destino, producto)
        return res

    for canonica, (col_idx, txt_orig) in mapeo_raw.items():
        res.mapeo_columnas[canonica] = f"{get_column_letter(col_idx)} (`{txt_orig}`)"

    res.columnas_faltantes = [c for c in COLUMNAS_CANONICAS if c not in mapeo_raw]
    criticas_faltantes = [c for c in COLUMNAS_CRITICAS_ORIGEN if c not in mapeo_raw]
    if criticas_faltantes:
        res.hallazgos.append(
            Hallazgo(
                "ERROR",
                "columnas_criticas_faltantes",
                f"Faltan columnas críticas del bloque origen: {', '.join(criticas_faltantes)}.",
            )
        )

    # Construir lista final de columnas (canonicas + extras preservadas)
    columnas_extra_nombres: list[str] = []
    extras_mapeadas: list[tuple[int, str]] = []
    if preservar_extras and extras_raw:
        nombres_unicos = _deduplicar_nombres_columnas(
            [nombre for _, nombre in extras_raw],
            set(COLUMNAS_CANONICAS),
        )
        for (col_idx, _), nombre_unico in zip(extras_raw, nombres_unicos):
            extras_mapeadas.append((col_idx, nombre_unico))
            columnas_extra_nombres.append(nombre_unico)
            res.columnas_extra_preservadas.append(f"{get_column_letter(col_idx)}:{nombre_unico}")

    columnas_salida = COLUMNAS_CANONICAS + columnas_extra_nombres

    # Extraer filas de datos
    ws_datos = wb[hoja_datos]
    filas_datos: list[dict[str, str | None]] = []
    catalogos_referenciados: set[str] = set()

    for r_idx in range(fila_hdr + 1, ws_datos.max_row + 1):
        fila_out: dict[str, str | None] = {}
        tiene_algun_dato = False
        tiene_dato_origen = False

        for canonica in COLUMNAS_CANONICAS:
            if canonica not in mapeo_raw:
                fila_out[canonica] = None
                continue
            col_idx = mapeo_raw[canonica][0]
            raw = ws_datos.cell(row=r_idx, column=col_idx).value
            val = normalizar_booleano(raw) if canonica in COLUMNAS_BOOLEANAS else limpiar_celda(raw)
            fila_out[canonica] = val
            if val is not None:
                tiene_algun_dato = True
                if canonica in COLUMNAS_ORIGEN_CANONICAS:
                    tiene_dato_origen = True

        for col_idx, nombre_extra in extras_mapeadas:
            val_ext = limpiar_celda(ws_datos.cell(row=r_idx, column=col_idx).value)
            fila_out[nombre_extra] = val_ext
            if val_ext is not None:
                tiene_algun_dato = True

        if not tiene_algun_dato:
            continue

        if fila_out.get("Nombre del campo") is None and tiene_dato_origen:
            res.total_filas_nombre_faltante += 1

        nom_cat = fila_out.get("Nombre lista de valores")
        if nom_cat:
            catalogos_referenciados.add(nom_cat)
            if fila_out.get("Lista de valores") is None:
                fila_out["Lista de valores"] = "Sí"

        filas_datos.append(fila_out)

    res.total_filas_datos = len(filas_datos)
    if res.total_filas_datos == 0:
        res.hallazgos.append(
            Hallazgo("ERROR", "sin_filas_datos", "La hoja de datos no contiene registros debajo del encabezado.")
        )

    if res.total_filas_nombre_faltante > 0:
        res.hallazgos.append(
            Hallazgo(
                "ADVERTENCIA",
                "filas_nombre_faltante",
                f"{res.total_filas_nombre_faltante} fila(s) tienen datos de origen sin 'Nombre del campo' (preservadas como nombre_faltante).",
            )
        )

    # Extraer catalogos de origen
    filas_catalogos: list[tuple[str, str, str | None]] = []
    if hoja_cat is not None:
        filas_catalogos, formato_cat = extraer_catalogos(wb[hoja_cat])
        res.formato_catalogos_detectado = formato_cat
        if formato_cat == "no_reconocido":
            res.hallazgos.append(
                Hallazgo(
                    "ADVERTENCIA",
                    "formato_catalogo_no_reconocido",
                    f"Se detectó la hoja '{hoja_cat}' pero no se pudo parsear su estructura de catálogos.",
                )
            )
    elif catalogos_referenciados:
        res.hallazgos.append(
            Hallazgo(
                "ADVERTENCIA",
                "hoja_catalogos_faltante",
                "Hay campos que referencian listas de valores pero no se encontró hoja 'Source Value Lists'.",
            )
        )

    catalogos_definidos_norm = {normalizar_texto(c) for c, _, _ in filas_catalogos}
    res.total_catalogos = len({c for c, _, _ in filas_catalogos})
    res.total_valores_catalogo = len(filas_catalogos)

    faltantes_cat = sorted(
        c for c in catalogos_referenciados if normalizar_texto(c) not in catalogos_definidos_norm
    )
    res.catalogos_faltantes = faltantes_cat
    if faltantes_cat:
        res.hallazgos.append(
            Hallazgo(
                "ADVERTENCIA",
                "catalogo_origen_no_definido",
                f"Catálogos referenciados pero ausentes en Source Value Lists: {', '.join(faltantes_cat)}.",
            )
        )

    # Preservar hojas adicionales (ej. Target Value Lists, Homologaciones, etc.)
    hojas_extra_datos: list[tuple[str, list[list[Any]]]] = []
    if preservar_extras:
        for nombre in wb.sheetnames:
            if nombre in (hoja_datos, hoja_cat):
                continue
            ws_ext = wb[nombre]
            matriz = [
                [ws_ext.cell(row=r, column=c).value for c in range(1, ws_ext.max_column + 1)]
                for r in range(1, ws_ext.max_row + 1)
            ]
            # Solo copiar si tiene contenido
            if any(any(v is not None for v in fila) for fila in matriz):
                hojas_extra_datos.append((nombre, matriz))
                res.hojas_extra_preservadas.append(nombre)

    # Escribir salidas
    if outdir is not None:
        outdir.mkdir(parents=True, exist_ok=True)
        if not solo_validar:
            ruta_xlsx = outdir / f"{ruta_excel.stem}.estandarizado.xlsx"
            escribir_excel_estandarizado(
                ruta_xlsx,
                columnas_salida,
                filas_datos,
                filas_catalogos,
                hojas_extra=hojas_extra_datos,
            )
            res.archivo_salida = str(ruta_xlsx)
        ruta_rep = outdir / f"{ruta_excel.stem}.reporte_estandarizacion.md"
        res.reporte_salida = str(ruta_rep)
        escribir_reporte_markdown(ruta_rep, res, banco_origen, banco_destino, producto)

    return res


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Valida y estandariza layouts Excel al formato canónico de Atlas sin pérdida de columnas."
    )
    parser.add_argument("excel", type=Path, help="Ruta al archivo .xlsx de layout.")
    parser.add_argument(
        "--outdir",
        type=Path,
        default=Path("output_estandarizado"),
        help="Carpeta de salida para el Excel estandarizado y el reporte Markdown.",
    )
    parser.add_argument(
        "--mapeo-columnas",
        type=Path,
        default=None,
        help="Archivo YAML o JSON opcional con overrides {columna_original: columna_canonica}.",
    )
    parser.add_argument(
        "--solo-validar",
        action="store_true",
        help="Solo valida y genera el reporte Markdown sin escribir el .xlsx estandarizado.",
    )
    parser.add_argument(
        "--descartar-extras",
        action="store_true",
        help="Si se activa, omite columnas y hojas fuera del esquema canónico (por defecto se preservan todas).",
    )
    parser.add_argument("--banco-origen", default=None, help="Identificador del banco origen.")
    parser.add_argument("--banco-destino", default=None, help="Identificador del banco destino.")
    parser.add_argument("--producto", default=None, help="Nombre del producto.")

    args = parser.parse_args(argv)
    mapeo_manual = cargar_mapeo_manual(args.mapeo_columnas)
    res = estandarizar_excel(
        ruta_excel=args.excel,
        outdir=args.outdir,
        mapeo_manual=mapeo_manual,
        solo_validar=args.solo_validar,
        preservar_extras=not args.descartar_extras,
        banco_origen=args.banco_origen,
        banco_destino=args.banco_destino,
        producto=args.producto,
    )

    print(f"Estado: {res.estado}")
    print(f"Hoja datos: {res.hoja_datos_detectada} (fila encabezado: {res.fila_encabezado_detectada})")
    print(
        f"Filas conservadas: {res.total_filas_datos} | "
        f"Columnas extra preservadas: {len(res.columnas_extra_preservadas)} | "
        f"Hojas extra preservadas: {len(res.hojas_extra_preservadas)} | "
        f"Catálogos origen: {res.total_catalogos} ({res.total_valores_catalogo} valores)"
    )
    if res.archivo_salida:
        print(f"Excel estandarizado: {res.archivo_salida}")
    if res.reporte_salida:
        print(f"Reporte: {res.reporte_salida}")

    return 1 if res.estado == "REQUIERE_REVISION" else 0


if __name__ == "__main__":
    sys.exit(main())
