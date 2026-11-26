#!/usr/bin/env python3
"""Componente 1 de Atlas: Mapeo de origen (Excel -> YAML + catalogos CSV + hallazgos).

Lee un Excel de layout ("Information Request" / "Information Request O" o ya
estandarizado por Fase 0), separa bloque origen vs destino, deduplica por campo
fisico de origen (`nombre_campo_origen`), deriva `reglas_calidad` de vocabulario
fijo, exporta `catalogos_origen/<slug>.csv`, fusiona `reglas_manuales/` y genera:
  - <layout>.instrucciones_origen.yaml
  - <layout>.hallazgos_origen.md
  - catalogos_origen/<slug>.csv
"""

from __future__ import annotations

import argparse
import csv
import re
import sys
import unicodedata
from dataclasses import dataclass, field
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.utils import get_column_letter
import yaml

# Patrones de deteccion de encabezados bilingues
SINONIMOS_MAPPER: dict[str, list[str]] = {
    # Destino (trazabilidad)
    "ID": ["id", "guid", "id destino", "field id", "target id"],
    "Nombre del campo destino": [
        "nombre del campo destino",
        "nombre campo destino",
        "campo destino",
        "target field",
        "target field name",
        "field name",
        "target column",
    ],
    "Mandatory": ["mandatory", "required", "obligatorio destino", "requerido destino"],
    # Origen
    "Sistema origen": ["sistema origen", "source system", "sistema fuente", "core origen"],
    "Tabla origen física": [
        "tabla origen fisica",
        "tabla origen",
        "tabla fisica origen",
        "source table",
        "source entity",
    ],
    "Nombre del campo": [
        "nombre del campo",
        "nombre del campo origen",
        "nombre campo origen",
        "campo origen",
        "source field",
        "source field name",
        "source column",
    ],
    "Tipo de campo": [
        "tipo de campo",
        "tipo bd origen",
        "source data type",
        "db type",
        "tipo fisico",
    ],
    "Tipo de campos en la extracción": [
        "tipo de campos en la extraccion",
        "tipo de campo en la extraccion",
        "tipo extraccion",
        "extraction type",
        "extraction data type",
    ],
    "Longitud del campo": [
        "longitud del campo",
        "longitud origen",
        "longitud",
        "field length",
        "max length",
        "tamano",
    ],
    "Descripción del formato": [
        "descripcion del formato",
        "descripcion formato",
        "formato origen",
        "formato",
        "format description",
    ],
    "Obligatorio": [
        "obligatorio",
        "obligatorio origen",
        "source mandatory",
        "requerido",
        "not null",
    ],
    "Lista de valores": [
        "lista de valores",
        "aplica lista de valores",
        "has value list",
        "has catalog",
        "lista de equivalencia",
    ],
    "Nombre lista de valores": [
        "nombre lista de valores",
        "nombre de lista de valores",
        "nombre catalogo",
        "catalog name",
        "value list name",
        "source value list",
    ],
    "Descripción de diferencias del campo": [
        "descripcion de diferencias del campo",
        "descripcion diferencias",
        "diferencias del campo",
        "field differences",
    ],
    "Comentario": [
        "comentario",
        "comentarios",
        "comentario origen",
        "comment",
        "comments",
        "observaciones",
    ],
}

COLUMNAS_ORIGEN_CLAVE = {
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
}

ANCLAS_ORIGEN = {
    "Sistema origen",
    "Tabla origen física",
    "Tipo de campo",
    "Tipo de campos en la extracción",
    "Descripción de diferencias del campo",
}

VALORES_SI = {"si", "s", "yes", "y", "true", "1", "x", "obligatorio", "mandatory"}
VALORES_NO = {"no", "n", "false", "0", "opcional", "optional"}

RE_DECIMAL_PRECISION = re.compile(r"^\s*(\d+)\s*\(\s*(\d+)\s*,\s*(\d+)\s*\)\s*$")
RE_ENTERO_SIMPLE = re.compile(r"^\s*(\d+)\s*$")

HEURISTICAS_FK: list[tuple[re.Pattern[str], str]] = [
    (re.compile(r"(prod|producto|product)", re.I), "catalogo/tabla maestra de productos"),
    (re.compile(r"(branch|sucursal|oficina|agencia|dane)", re.I), "catalogo/tabla maestra de sucursales"),
    (re.compile(r"(cust|client|cliente|titular)", re.I), "tabla maestra de clientes"),
    (re.compile(r"(doc_type|tipo_doc|tipo_ident|id_type)", re.I), "catalogo de tipos de documento"),
    (re.compile(r"(currency|moneda|ccy|divisa)", re.I), "catalogo de monedas"),
    (re.compile(r"(status|estado|aclass|clase|tipo_)", re.I), "catalogo de estados/clasificaciones"),
    (re.compile(r"(_id|_cod|_code|cod_|id_)$", re.I), "tabla maestra o catalogo referenciado"),
]


@dataclass
class HallazgoOrigen:
    severidad: str  # ALTA | MEDIA | BAJA
    codigo: str
    campo: str | None
    ubicacion: str
    detalle: str


def normalizar_texto(valor: Any) -> str:
    if valor is None:
        return ""
    s = str(valor).replace("\u00a0", " ").replace("\n", " ").replace("\r", " ")
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    s = re.sub(r"[^a-zA-Z0-9\s/_-]", " ", s)
    s = re.sub(r"\s+", " ", s).strip().lower()
    return s


def limpiar_celda(valor: Any) -> str | None:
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


def parsear_bool(valor: Any) -> bool | None:
    limpio = limpiar_celda(valor)
    if limpio is None:
        return None
    norm = normalizar_texto(limpio)
    if norm in VALORES_SI:
        return True
    if norm in VALORES_NO:
        return False
    return None


def slugificar(texto: str) -> str:
    norm = normalizar_texto(texto)
    slug = re.sub(r"[^a-z0-9]+", "_", norm).strip("_")
    return slug or "catalogo"


def derivar_clave_producto(ruta_excel: Path) -> str:
    stem = ruta_excel.stem
    if stem.endswith(".estandarizado"):
        stem = stem[: -len(".estandarizado")]
    # Quitar sufijos numericos tipo -000000 como en EJEMPLO-CUENTA-GENERICA-4-2-P-000000
    stem = re.sub(r"-\d{6,}$", "", stem)
    return stem


def _construir_indice_sinonimos() -> dict[str, str]:
    idx: dict[str, str] = {}
    for canon, aliases in SINONIMOS_MAPPER.items():
        idx[normalizar_texto(canon)] = canon
        for a in aliases:
            idx[normalizar_texto(a)] = canon
    return idx


def _detectar_hoja_y_encabezados(
    wb: openpyxl.Workbook,
) -> tuple[str, int, dict[str, int]]:
    indice = _construir_indice_sinonimos()
    mejor: tuple[int, str, int, dict[str, int]] | None = None

    for nombre in wb.sheetnames:
        ws = wb[nombre]
        norm_hoja = normalizar_texto(nombre)
        bonus_hoja = 25 if "information request" in norm_hoja else 0

        for r_idx in range(1, min(ws.max_row, 25) + 1):
            fila_vals = [ws.cell(row=r_idx, column=c).value for c in range(1, ws.max_column + 1)]
            if not any(limpiar_celda(v) for v in fila_vals):
                continue
            fila_sup = (
                [ws.cell(row=r_idx - 1, column=c).value for c in range(1, ws.max_column + 1)]
                if r_idx > 1
                else [None] * ws.max_column
            )

            mapeo: dict[str, int] = {}
            en_origen = False
            score = bonus_hoja

            for col_idx, raw in enumerate(fila_vals, start=1):
                txt = limpiar_celda(raw)
                if not txt:
                    continue
                norm = normalizar_texto(txt)
                grp = normalizar_texto(fila_sup[col_idx - 1])
                if any(k in grp for k in ("origen", "source")):
                    en_origen = True
                elif any(k in grp for k in ("destino", "target")):
                    en_origen = False

                canon = indice.get(norm)
                if canon in ("Mandatory", "Obligatorio"):
                    if any(k in grp for k in ("origen", "source")) or en_origen:
                        canon = "Obligatorio"
                    elif any(k in grp for k in ("destino", "target")):
                        canon = "Mandatory"
                    elif canon == "Obligatorio" and "Obligatorio" in mapeo and "Mandatory" not in mapeo:
                        mapeo["Mandatory"] = mapeo.pop("Obligatorio")
                        canon = "Obligatorio"
                        en_origen = True
                if canon in ("Nombre del campo destino", "Nombre del campo"):
                    if any(k in grp for k in ("origen", "source")) or en_origen:
                        canon = "Nombre del campo"
                    elif any(k in grp for k in ("destino", "target")):
                        canon = "Nombre del campo destino"
                    elif canon == "Nombre del campo" and "Nombre del campo" in mapeo and "Nombre del campo destino" not in mapeo:
                        mapeo["Nombre del campo destino"] = mapeo.pop("Nombre del campo")
                        canon = "Nombre del campo"
                        en_origen = True

                if canon in ANCLAS_ORIGEN:
                    en_origen = True

                if canon and canon not in mapeo:
                    mapeo[canon] = col_idx
                    score += 4 if canon in ("Nombre del campo", "Tipo de campos en la extracción", "Longitud del campo", "Obligatorio") else 1

            if "Nombre del campo" in mapeo and (mejor is None or score > mejor[0]):
                mejor = (score, nombre, r_idx, mapeo)

    if mejor is None:
        raise ValueError("No se encontró una hoja de datos válida con columnas de origen en el Excel.")
    return mejor[1], mejor[2], mejor[3]


def _detectar_y_extraer_catalogos(
    wb: openpyxl.Workbook,
    hoja_datos: str,
) -> tuple[str | None, dict[str, list[tuple[str, str | None]]]]:
    """Detecta la hoja de catalogos de origen y devuelve {nombre_norm: [(valor, descripcion), ...]}."""
    hoja_cat: str | None = None
    for nombre in wb.sheetnames:
        if nombre == hoja_datos:
            continue
        norm = normalizar_texto(nombre)
        if "target" in norm or "destino" in norm:
            continue
        if any(p in norm for p in ("source value list", "value list", "lista de valor", "listas de valor", "catalogo", "dominio")):
            hoja_cat = nombre
            break

    if hoja_cat is None:
        return None, {}

    ws = wb[hoja_cat]
    catalogos: dict[str, list[tuple[str, str | None]]] = {}

    # Formato A: tabla vertical (Nombre lista de valores | Valor | Descripcion)
    for r in range(1, min(ws.max_row, 15) + 1):
        col_cat = col_val = col_desc = None
        for c in range(1, ws.max_column + 1):
            t = normalizar_texto(ws.cell(row=r, column=c).value)
            if t in ("nombre lista de valores", "nombre catalogo", "catalogo", "list name", "source value list", "value list name"):
                col_cat = c
            elif t in ("valor", "codigo", "code", "value", "valor origen", "source value"):
                col_val = c
            elif t in ("descripcion", "description", "label", "nombre", "etiqueta"):
                col_desc = c
        if col_cat and col_val:
            ultimo_cat: str | None = None
            for row_idx in range(r + 1, ws.max_row + 1):
                cat = limpiar_celda(ws.cell(row=row_idx, column=col_cat).value)
                val = limpiar_celda(ws.cell(row=row_idx, column=col_val).value)
                desc = limpiar_celda(ws.cell(row=row_idx, column=col_desc).value) if col_desc else None
                if cat:
                    ultimo_cat = cat
                if val is not None and ultimo_cat:
                    catalogos.setdefault(ultimo_cat, []).append((val, desc))
            return hoja_cat, catalogos

    return hoja_cat, catalogos


def normalizar_tipo_extraccion(tipo_raw: str) -> str:
    """Normaliza tipo_extraccion_origen al enum fijo de Atlas.md."""
    t = normalizar_texto(tipo_raw)
    if any(k in t for k in ("fecha", "date", "timestamp", "datetime")):
        return "fecha"
    if any(k in t for k in ("alfanumer", "alphanum", "varchar", "char", "texto", "string", "caracter")):
        return "alfanumerico"
    if any(k in t for k in ("alfabet", "alpha", "letra")):
        return "alfabetico"
    if any(k in t for k in ("numer", "number", "int", "decimal", "float", "double", "moneda", "entero", "importe", "saldo")):
        return "numerico"
    return "otro"


def inferir_patron_fecha(formato_origen: str | None) -> str:
    if not formato_origen:
        return "YYYY-MM-DD"
    f = formato_origen.strip().upper()
    for conocido in ("DD-MM-YYYY", "DD/MM/YYYY", "YYYY-MM-DD", "YYYY/MM/DD", "MM-DD-YYYY", "MM/DD/YYYY", "YYYYMMDD"):
        if conocido in f:
            return conocido
    return formato_origen.strip()


def inferir_integridad_referencial(
    nombre_origen: str | None,
    nombres_destino: list[str | None],
    nombre_catalogo: str | None,
) -> dict[str, Any]:
    notas: list[str] = []
    tabla_sugerida: str | None = None
    es_fk = False

    if nombre_catalogo:
        es_fk = True
        tabla_sugerida = f"catalogo de origen '{nombre_catalogo}'"
        notas.append(f"El campo declara lista de equivalencia '{nombre_catalogo}'.")

    candidatos = [n for n in [nombre_origen, *nombres_destino] if n]
    for cand in candidatos:
        for pat, desc in HEURISTICAS_FK:
            if pat.search(cand):
                es_fk = True
                if tabla_sugerida is None:
                    tabla_sugerida = desc
                notas.append(f"El nombre '{cand}' sugiere referencia a {desc}.")
                break

    # Deduplicar notas preservando orden
    notas_unicas = list(dict.fromkeys(notas))
    return {
        "es_llave_foranea_probable": es_fk,
        "tabla_o_catalogo_referenciado": tabla_sugerida,
        "catalogo_origen": nombre_catalogo,
        "heuristica": True,
        "notas": notas_unicas if notas_unicas else None,
    }


def derivar_reglas_calidad(
    obligatorio_origen: bool | None,
    tipo_extraccion_origen: str | None,
    longitud_origen: str | int | None,
    formato_origen: str | None,
    tabla_catalogo: str | None,
    nombre_catalogo_origen: str | None,
    hallazgos: list[HallazgoOrigen],
    comentarios_script: list[str],
    nombre_campo_origen: str | None,
    ubicacion_str: str,
) -> list[dict[str, Any]]:
    reglas: list[dict[str, Any]] = []

    if obligatorio_origen is True:
        reglas.append({"regla": "not_null", "parametros": {}})

    if longitud_origen is not None:
        lon_str = str(longitud_origen).strip()
        m_dec = RE_DECIMAL_PRECISION.match(lon_str)
        m_int = RE_ENTERO_SIMPLE.match(lon_str)
        if m_dec:
            reglas.append({
                "regla": "decimal_precision",
                "parametros": {
                    "total": int(m_dec.group(1)),
                    "enteros": int(m_dec.group(2)),
                    "decimales": int(m_dec.group(3)),
                },
            })
        elif m_int:
            reglas.append({
                "regla": "max_length",
                "parametros": {"valor": int(m_int.group(1))},
            })

    tipo_norm: str | None = None
    if tipo_extraccion_origen:
        tipo_norm = normalizar_tipo_extraccion(tipo_extraccion_origen)
        params_dt: dict[str, Any] = {
            "tipo": tipo_norm,
            "tipo_declarado_origen": tipo_extraccion_origen,
        }
        if tipo_norm == "fecha":
            params_dt["patron_fecha"] = inferir_patron_fecha(formato_origen)
        reglas.append({"regla": "data_type", "parametros": params_dt})

        if tipo_norm == "otro":
            msg = f"Tipo de extracción '{tipo_extraccion_origen}' no normalizable al vocabulario fijo."
            hallazgos.append(HallazgoOrigen("MEDIA", "tipo_dato_no_normalizable", nombre_campo_origen, ubicacion_str, msg))
            comentarios_script.append(f"[DUDA] {msg}")

    if formato_origen and tipo_norm != "fecha":
        reglas.append({"regla": "format", "parametros": {"valor": formato_origen}})

    if tabla_catalogo and nombre_catalogo_origen:
        reglas.append({
            "regla": "in_catalog",
            "parametros": {
                "catalogo": slugificar(nombre_catalogo_origen),
                "archivo": tabla_catalogo,
            },
        })

    return reglas


def cargar_reglas_manuales(
    carpeta_reglas: Path | None,
    clave_producto: str,
    banco_origen: str | None = None,
) -> tuple[Path | None, dict[str, Any]]:
    if carpeta_reglas is None:
        return None, {}
    candidatos: list[Path] = []
    if banco_origen:
        candidatos.append(carpeta_reglas / banco_origen / f"{clave_producto}.yaml")
        candidatos.append(carpeta_reglas / banco_origen / f"{clave_producto}.yml")
    candidatos.append(carpeta_reglas / f"{clave_producto}.yaml")
    candidatos.append(carpeta_reglas / f"{clave_producto}.yml")

    for ruta in candidatos:
        if ruta.exists():
            data = yaml.safe_load(ruta.read_text(encoding="utf-8")) or {}
            if not isinstance(data, dict):
                raise ValueError(f"El archivo de reglas manuales debe ser un diccionario: {ruta}")
            return ruta, data
    return None, {}


def aplicar_reglas_manuales(
    reglas_auto: list[dict[str, Any]],
    override_campo: dict[str, Any] | None,
) -> list[dict[str, Any]]:
    if not override_campo:
        return reglas_auto
    quitar = set(override_campo.get("quitar") or [])
    resultado = [r for r in reglas_auto if r.get("regla") not in quitar]
    for nueva in override_campo.get("agregar") or []:
        resultado.append(nueva)
    return resultado


def exportar_catalogos_csv(
    outdir: Path,
    catalogos_excel: dict[str, list[tuple[str, str | None]]],
) -> dict[str, tuple[str, int]]:
    """Exporta catalogos_origen/<slug>.csv y devuelve {nombre_norm: (ruta_relativa, total_valores)}."""
    carpeta_cat = outdir / "catalogos_origen"
    carpeta_cat.mkdir(parents=True, exist_ok=True)
    resueltos: dict[str, tuple[str, int]] = {}

    for nombre_orig, filas in catalogos_excel.items():
        slug = slugificar(nombre_orig)
        ruta_csv = carpeta_cat / f"{slug}.csv"
        # Deduplicar valores manteniendo orden
        vistos: set[str] = set()
        filas_limpias: list[tuple[str, str]] = []
        for val, desc in filas:
            if val not in vistos:
                vistos.add(val)
                filas_limpias.append((val, desc or ""))

        with ruta_csv.open("w", encoding="utf-8", newline="") as f:
            writer = csv.writer(f)
            writer.writerow(["valor", "descripcion"])
            writer.writerows(filas_limpias)

        resueltos[normalizar_texto(nombre_orig)] = (f"catalogos_origen/{slug}.csv", len(filas_limpias))
    return resueltos


def escribir_hallazgos_md(
    ruta_md: Path,
    archivo_excel: str,
    total_campos: int,
    hallazgos: list[HallazgoOrigen],
    archivo_reglas_manuales: Path | None,
) -> None:
    lineas = [
        f"# Hallazgos de Mapeo de Origen — {archivo_excel}",
        "",
        f"- **Generado (UTC):** {datetime.now(timezone.utc).strftime('%Y-%m-%dT%H:%M:%SZ')}",
        f"- **Total campos de origen (deduplicados):** `{total_campos}`",
        f"- **Reglas manuales aplicadas:** `{archivo_reglas_manuales or 'Ninguna'}`",
        f"- **Total hallazgos:** `{len(hallazgos)}`",
        "",
    ]
    if not hallazgos:
        lineas.append("Sin hallazgos: todos los campos quedaron limpios y consistentes.")
    else:
        lineas.extend([
            "| Severidad | Código | Campo origen | Ubicación | Detalle |",
            "|---|---|---|---|---|",
        ])
        for h in hallazgos:
            lineas.append(
                f"| `{h.severidad}` | `{h.codigo}` | `{h.campo or 'null'}` | {h.ubicacion} | {h.detalle} |"
            )
    ruta_md.parent.mkdir(parents=True, exist_ok=True)
    ruta_md.write_text("\n".join(lineas) + "\n", encoding="utf-8")


def mapear_origen(
    ruta_excel: Path,
    outdir: Path,
    carpeta_reglas_manuales: Path | None = None,
    clave_producto: str | None = None,
    banco_origen: str | None = None,
    producto: str | None = None,
) -> dict[str, Any]:
    """Ejecuta el Componente 1 completo y escribe YAML, hallazgos MD y catalogos CSV."""
    if not ruta_excel.exists():
        raise FileNotFoundError(f"No existe el archivo Excel: {ruta_excel}")

    wb = openpyxl.load_workbook(ruta_excel, data_only=True)
    hoja_datos, fila_hdr, mapeo_cols = _detectar_hoja_y_encabezados(wb)
    hoja_cat, catalogos_excel = _detectar_y_extraer_catalogos(wb, hoja_datos)

    outdir.mkdir(parents=True, exist_ok=True)
    catalogos_resueltos = exportar_catalogos_csv(outdir, catalogos_excel)

    clave = clave_producto or derivar_clave_producto(ruta_excel)
    ruta_reglas_man, reglas_manuales = cargar_reglas_manuales(carpeta_reglas_manuales, clave, banco_origen)

    ws = wb[hoja_datos]
    hallazgos: list[HallazgoOrigen] = []

    # Agrupar filas por nombre_campo_origen (o clave unica para nombre_faltante)
    grupos: dict[str, list[dict[str, Any]]] = {}
    orden_claves: list[str] = []

    for r_idx in range(fila_hdr + 1, ws.max_row + 1):
        def get_col(nombre_col: str) -> Any:
            c = mapeo_cols.get(nombre_col)
            return ws.cell(row=r_idx, column=c).value if c else None

        nombre_origen = limpiar_celda(get_col("Nombre del campo"))
        sistema_origen = limpiar_celda(get_col("Sistema origen"))
        tabla_origen_fisica = limpiar_celda(get_col("Tabla origen física"))
        tipo_bd = limpiar_celda(get_col("Tipo de campo"))
        tipo_ext = limpiar_celda(get_col("Tipo de campos en la extracción"))
        longitud_raw = limpiar_celda(get_col("Longitud del campo"))
        formato_orig = limpiar_celda(get_col("Descripción del formato"))
        obligatorio_orig = parsear_bool(get_col("Obligatorio"))
        flag_lista = parsear_bool(get_col("Lista de valores"))
        nombre_cat = limpiar_celda(get_col("Nombre lista de valores"))
        desc_dif = limpiar_celda(get_col("Descripción de diferencias del campo"))
        comentario_orig = limpiar_celda(get_col("Comentario"))

        # Bloque destino (trazabilidad)
        id_dest = limpiar_celda(get_col("ID"))
        nombre_dest = limpiar_celda(get_col("Nombre del campo destino"))
        obligatorio_dest = parsear_bool(get_col("Mandatory"))

        tiene_dato_origen = any(
            v is not None
            for v in (
                nombre_origen,
                sistema_origen,
                tabla_origen_fisica,
                tipo_bd,
                tipo_ext,
                longitud_raw,
                formato_orig,
                obligatorio_orig,
                flag_lista,
                nombre_cat,
                desc_dif,
                comentario_orig,
            )
        )
        if not tiene_dato_origen:
            continue

        # Conservar longitud como int si es entero simple, o str si es decimal tipo 5(3,2)
        longitud_val: str | int | None = None
        if longitud_raw is not None:
            longitud_val = int(longitud_raw) if RE_ENTERO_SIMPLE.match(longitud_raw) else longitud_raw

        clave_grupo = nombre_origen if nombre_origen is not None else f"__NOMBRE_FALTANTE_FILA_{r_idx}__"
        if clave_grupo not in grupos:
            grupos[clave_grupo] = []
            orden_claves.append(clave_grupo)

        grupos[clave_grupo].append({
            "hoja": hoja_datos,
            "fila_excel": r_idx,
            "nombre_campo_origen": nombre_origen,
            "sistema_origen": sistema_origen,
            "tabla_origen_fisica": tabla_origen_fisica,
            "tipo_bd_origen": tipo_bd,
            "tipo_extraccion_origen": tipo_ext,
            "longitud_origen": longitud_val,
            "formato_origen": formato_orig,
            "obligatorio_origen": obligatorio_orig,
            "flag_lista": flag_lista,
            "nombre_catalogo_origen": nombre_cat,
            "id_destino": id_dest,
            "nombre_campo_destino": nombre_dest,
            "obligatorio_destino": obligatorio_dest,
            "descripcion_diferencias": desc_dif,
            "comentario_origen": comentario_orig,
        })

    campos_yaml: list[dict[str, Any]] = []

    for clave_grupo in orden_claves:
        filas = grupos[clave_grupo]
        primera = filas[0]
        nombre_origen = primera["nombre_campo_origen"]
        diligenciamiento = "completo" if nombre_origen is not None else "nombre_faltante"
        comentarios_script: list[str] = []

        ubicaciones = [{"hoja": f["hoja"], "fila_excel": f["fila_excel"]} for f in filas]
        ubicacion_str = ", ".join(f"{u['hoja']}!F{u['fila_excel']}" for u in ubicaciones)

        if diligenciamiento == "nombre_faltante":
            msg = "Campo con datos de origen diligenciados pero sin nombre técnico en 'Nombre del campo'."
            hallazgos.append(HallazgoOrigen("ALTA", "nombre_campo_origen_faltante", None, ubicacion_str, msg))
            comentarios_script.append(f"[RETO] {msg}")

        # Detectar inconsistencias entre referencias deduplicadas
        campos_comparar = (
            "tipo_bd_origen",
            "tipo_extraccion_origen",
            "longitud_origen",
            "formato_origen",
            "obligatorio_origen",
            "nombre_catalogo_origen",
        )
        inconsistente = False
        diffs_detectadas: list[str] = []
        for attr in campos_comparar:
            valores_no_nulos = {f[attr] for f in filas if f[attr] is not None}
            if len(valores_no_nulos) > 1:
                inconsistente = True
                diffs_detectadas.append(f"{attr}={sorted(str(v) for v in valores_no_nulos)}")

        if inconsistente:
            msg = f"Declaraciones distintas entre referencias destino para '{nombre_origen}': {'; '.join(diffs_detectadas)}."
            hallazgos.append(HallazgoOrigen("ALTA", "inconsistente_entre_referencias", nombre_origen, ubicacion_str, msg))
            comentarios_script.append(f"[RETO] {msg}")

        def primer_no_nulo(attr: str) -> Any:
            for f in filas:
                if f[attr] is not None:
                    return f[attr]
            return None

        sistema_origen = primer_no_nulo("sistema_origen")
        tabla_origen_fisica = primer_no_nulo("tabla_origen_fisica")
        tipo_bd = primer_no_nulo("tipo_bd_origen")
        tipo_ext = primer_no_nulo("tipo_extraccion_origen")
        longitud_val = primer_no_nulo("longitud_origen")
        formato_orig = primer_no_nulo("formato_origen")
        obligatorio_orig = primer_no_nulo("obligatorio_origen")
        nombre_cat = primer_no_nulo("nombre_catalogo_origen")
        aplica_lista = any(f["flag_lista"] is True for f in filas) or (nombre_cat is not None)

        tabla_cat: str | None = None
        total_vals_cat = 0
        if aplica_lista and nombre_cat:
            info_cat = catalogos_resueltos.get(normalizar_texto(nombre_cat))
            if info_cat:
                tabla_cat, total_vals_cat = info_cat
            else:
                msg = f"Catálogo '{nombre_cat}' referenciado pero no encontrado en la hoja de catálogos de origen."
                hallazgos.append(HallazgoOrigen("MEDIA", "catalogo_origen_no_definido", nombre_origen, ubicacion_str, msg))
                comentarios_script.append(f"[DUDA] {msg}")
        elif aplica_lista and not nombre_cat:
            msg = "Se marcó 'Lista de valores: Sí' pero no se indicó 'Nombre lista de valores'."
            hallazgos.append(HallazgoOrigen("MEDIA", "nombre_catalogo_faltante", nombre_origen, ubicacion_str, msg))
            comentarios_script.append(f"[DUDA] {msg}")

        referenciado_por = [
            {
                "hoja": f["hoja"],
                "fila_excel": f["fila_excel"],
                "id_destino": f["id_destino"],
                "nombre_campo_destino": f["nombre_campo_destino"],
                "obligatorio_destino": f["obligatorio_destino"],
                "descripcion_diferencias": f["descripcion_diferencias"],
                "comentario_origen": f["comentario_origen"],
            }
            for f in filas
        ]

        reglas_auto = derivar_reglas_calidad(
            obligatorio_origen=obligatorio_orig,
            tipo_extraccion_origen=tipo_ext,
            longitud_origen=longitud_val,
            formato_origen=formato_orig,
            tabla_catalogo=tabla_cat,
            nombre_catalogo_origen=nombre_cat,
            hallazgos=hallazgos,
            comentarios_script=comentarios_script,
            nombre_campo_origen=nombre_origen,
            ubicacion_str=ubicacion_str,
        )
        reglas_finales = aplicar_reglas_manuales(
            reglas_auto,
            reglas_manuales.get(nombre_origen) if nombre_origen else None,
        )

        integridad = inferir_integridad_referencial(
            nombre_origen=nombre_origen,
            nombres_destino=[f["nombre_campo_destino"] for f in filas],
            nombre_catalogo=nombre_cat if aplica_lista else None,
        )

        registro: dict[str, Any] = {
            "nombre_campo_origen": nombre_origen,
            "diligenciamiento": diligenciamiento,
            "ubicaciones": ubicaciones,
            "sistema_origen": sistema_origen,
            "tabla_origen_fisica": tabla_origen_fisica,
            "tipo_campo": {
                "tipo_bd_origen": tipo_bd,
                "tipo_extraccion_origen": tipo_ext,
                "longitud_origen": longitud_val,
                "formato_origen": formato_orig,
                "inconsistente_entre_referencias": inconsistente,
            },
            "obligatorio_origen": obligatorio_orig,
            "lista_equivalencia": {
                "aplica": aplica_lista,
                "nombre_catalogo_origen": nombre_cat,
                "tabla_catalogo": tabla_cat,
                "total_valores": total_vals_cat,
            },
            "integridad_referencial": integridad,
            "referenciado_por": referenciado_por,
            "reglas_calidad": reglas_finales,
            "comentarios_script": comentarios_script,
        }
        campos_yaml.append(registro)

    columnas_origen_excel = {
        col: get_column_letter(idx)
        for col, idx in mapeo_cols.items()
        if col in COLUMNAS_ORIGEN_CLAVE
    }

    metadata: dict[str, Any] = {
        "archivo": ruta_excel.name,
        "hoja_datos": hoja_datos,
        "hoja_catalogo_origen": hoja_cat,
        "generado": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "total_campos_origen": len(campos_yaml),
        "carpeta_catalogos": "catalogos_origen",
        "columnas_origen_excel": columnas_origen_excel,
    }
    if banco_origen:
        metadata["banco_origen"] = banco_origen
    if producto:
        metadata["producto"] = producto

    documento = {"metadata": metadata, "campos": campos_yaml}

    stem_salida = ruta_excel.stem
    if stem_salida.endswith(".estandarizado"):
        stem_salida = stem_salida[: -len(".estandarizado")]

    ruta_yaml = outdir / f"{stem_salida}.instrucciones_origen.yaml"
    ruta_md = outdir / f"{stem_salida}.hallazgos_origen.md"

    ruta_yaml.write_text(
        yaml.safe_dump(documento, sort_keys=False, allow_unicode=True, width=120),
        encoding="utf-8",
    )
    escribir_hallazgos_md(ruta_md, ruta_excel.name, len(campos_yaml), hallazgos, ruta_reglas_man)

    return {
        "documento": documento,
        "ruta_yaml": str(ruta_yaml),
        "ruta_hallazgos": str(ruta_md),
        "total_hallazgos": len(hallazgos),
        "reglas_manuales_usadas": str(ruta_reglas_man) if ruta_reglas_man else None,
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Componente 1 de Atlas: mapea un Excel de layout a *.instrucciones_origen.yaml + catálogos CSV."
    )
    parser.add_argument("excel", type=Path, help="Ruta al archivo .xlsx de layout (idealmente estandarizado por Fase 0).")
    parser.add_argument("--outdir", type=Path, default=Path("output_origen"), help="Carpeta de salida.")
    parser.add_argument(
        "--reglas-manuales",
        type=Path,
        default=Path("reglas_manuales"),
        help="Carpeta con archivos de overrides manuales (<clave_producto>.yaml).",
    )
    parser.add_argument("--clave-producto", default=None, help="Clave explícita para buscar el YAML de reglas manuales.")
    parser.add_argument("--banco-origen", default=None, help="Identificador del banco origen (modelo 4×2).")
    parser.add_argument("--producto", default=None, help="Nombre del producto (ej. cuenta_ahorros).")

    args = parser.parse_args(argv)
    res = mapear_origen(
        ruta_excel=args.excel,
        outdir=args.outdir,
        carpeta_reglas_manuales=args.reglas_manuales,
        clave_producto=args.clave_producto,
        banco_origen=args.banco_origen,
        producto=args.producto,
    )
    print(f"YAML generado: {res['ruta_yaml']}")
    print(f"Hallazgos MD:  {res['ruta_hallazgos']} ({res['total_hallazgos']} hallazgos)")
    if res["reglas_manuales_usadas"]:
        print(f"Reglas manuales fusionadas: {res['reglas_manuales_usadas']}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
