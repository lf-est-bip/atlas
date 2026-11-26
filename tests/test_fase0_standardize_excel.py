"""Pruebas unitarias de Fase 0: Skill de validacion y estandarizacion de Excels."""

from __future__ import annotations

import importlib.util
import sys
from pathlib import Path

import openpyxl
import yaml

SCRIPT_PATH = (
    Path(__file__).resolve().parents[1]
    / ".agents"
    / "skills"
    / "atlas-excel-standardizer"
    / "scripts"
    / "standardize_excel.py"
)

spec = importlib.util.spec_from_file_location("standardize_excel", SCRIPT_PATH)
assert spec is not None and spec.loader is not None
std = importlib.util.module_from_spec(spec)
sys.modules["standardize_excel"] = std
spec.loader.exec_module(std)


def test_excel_canonico_completo_destino_origen_transformacion(tmp_path: Path) -> None:
    """Preserva bloque destino, origen, reglas de transformacion, columnas extra y hojas extra."""
    ruta_in = tmp_path / "CUENTA_AHORROS.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Information Request O"

    # Fila 1: grupos combinados Destino / Origen / Transformacion
    ws["A1"] = "Target / Destino"
    ws.merge_cells("A1:G1")
    ws["H1"] = "Source / Origen"
    ws.merge_cells("H1:P1")
    ws["Q1"] = "Transformación"
    ws.merge_cells("Q1:S1")

    # Fila 2: encabezados con nombres repetidos entre Destino y Origen + columnas extra
    ws.append([
        # Destino (A..G)
        "ID", "Target Table", "Target Field Name", "Data Type", "Length", "Mandatory", "Target Value List Name",
        # Origen (H..P)
        "Sistema origen", "Source Table", "Nombre del campo", "Tipo de campo",
        "Tipo de campos en la extracción", "Longitud del campo", "Descripción del formato",
        "Obligatorio", "Nombre lista de valores",
        # Transformacion + extra (Q..S)
        "Regla de transformación", "Regla de homologación", "Responsable Negocio",
    ])
    ws.append([
        "GUID-001", "STG_AHORROS", "NUM_CUENTA", "VARCHAR", "20", "Yes", None,
        "FLEXCUBE", "CUENTAS", "ACCT_NUMBER", "VARCHAR(20)", "Numérico", "10", "Number", "Sí", None,
        "Conservar como texto con LPAD ceros", None, "Equipo Pasivos",
    ])
    ws.append([
        "GUID-002", "STG_AHORROS", "SALDO", "DECIMAL(15,2)", "15(13,2)", "No", None,
        "FLEXCUBE", "CUENTAS", "CURRENT_BALANCE", "NUMBER(15,2)", "Numérico", "15(13,2)", "Decimal", "No", None,
        "CAST a DECIMAL(15,2)", None, "Equipo Pasivos",
    ])
    ws.append([
        "GUID-003", "STG_AHORROS", "TIPO_DOCUMENTO", "VARCHAR", "2", "Yes", "target_doc_types",
        "FLEXCUBE", "CLIENTE", "DOC_TYPE", "VARCHAR(5)", "Alfanumérico", "5", "Code", "Sí", "doc_type_list",
        "Homologar via tabla doc_type_list", "CC->01, CE->02", "Equipo Clientes",
    ])

    # Hoja de catalogos de origen
    ws_cat = wb.create_sheet("Source Value Lists")
    ws_cat.append(["Nombre lista de valores", "Valor", "Descripción"])
    ws_cat.append(["doc_type_list", "CC", "Cedula"])
    ws_cat.append(["doc_type_list", "CE", "Extranjeria"])

    # Hoja adicional de catalogos destino -> debe preservarse intacta
    ws_tcat = wb.create_sheet("Target Value Lists")
    ws_tcat.append(["List", "Code", "Label"])
    ws_tcat.append(["target_doc_types", "01", "Cedula destino"])
    wb.save(ruta_in)

    outdir = tmp_path / "out"
    res = std.estandarizar_excel(
        ruta_in,
        outdir=outdir,
        banco_origen="banco_popular",
        banco_destino="banco_destino_1",
        producto="cuenta_ahorros",
    )

    assert res.estado == "APTO"
    assert res.total_filas_datos == 3
    assert res.total_catalogos == 1
    assert res.total_valores_catalogo == 2
    assert "Target Value Lists" in res.hojas_extra_preservadas
    assert len(res.columnas_extra_preservadas) == 1
    assert "Responsable Negocio" in res.columnas_extra_preservadas[0]

    wb_out = openpyxl.load_workbook(res.archivo_salida)
    assert "Information Request" in wb_out.sheetnames
    assert "Source Value Lists" in wb_out.sheetnames
    assert "Target Value Lists" in wb_out.sheetnames

    ws_out = wb_out["Information Request"]
    headers = [ws_out.cell(row=1, column=c).value for c in range(1, ws_out.max_column + 1)]
    col_idx = {h: i + 1 for i, h in enumerate(headers)}

    # Verificar que Destino, Origen, Transformacion y Extra coexistieron sin sobrescribirse
    assert ws_out.cell(row=2, column=col_idx["Entidad / Tabla destino"]).value == "STG_AHORROS"
    assert ws_out.cell(row=2, column=col_idx["Tipo de dato destino"]).value == "VARCHAR"
    assert ws_out.cell(row=2, column=col_idx["Longitud destino"]).value == "20"
    assert ws_out.cell(row=2, column=col_idx["Tabla origen física"]).value == "CUENTAS"
    assert ws_out.cell(row=2, column=col_idx["Longitud del campo"]).value == "10"
    assert ws_out.cell(row=3, column=col_idx["Longitud del campo"]).value == "15(13,2)"
    assert ws_out.cell(row=2, column=col_idx["Regla de transformación"]).value == "Conservar como texto con LPAD ceros"
    assert ws_out.cell(row=4, column=col_idx["Regla de homologación"]).value == "CC->01, CE->02"
    assert ws_out.cell(row=4, column=col_idx["Nombre lista de valores destino"]).value == "target_doc_types"
    assert ws_out.cell(row=4, column=col_idx["Nombre lista de valores"]).value == "doc_type_list"
    # Columna extra preservada al final
    extra_col = [h for h in headers if "Responsable Negocio" in h][0]
    assert ws_out.cell(row=2, column=col_idx[extra_col]).value == "Equipo Pasivos"


def test_excel_con_variaciones_bilingue_desplazado_y_bloques_horizontales(tmp_path: Path) -> None:
    """Soporta encabezados desplazados, celdas combinadas, ingles, sinonimos y catalogos horizontales."""
    ruta_in = tmp_path / "BANCO_2_LAYOUT.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Mapeo Pasivos v3"

    ws["A1"] = "CONFIDENCIAL - LAYOUT BANCO 2"
    ws.merge_cells("A1:K1")
    ws["A3"] = "Bloque Destino"
    ws.merge_cells("A3:C3")
    ws["D3"] = "Bloque Origen"
    ws.merge_cells("D3:K3")

    encabezados = [
        "Field ID", "Target Field Name", "Obligatorio",
        "Source System", "Source Field Name", "DB Type", "Extraction Type",
        "Max Length", "Format", "Obligatorio", "Catalog Name",
    ]
    for idx, h in enumerate(encabezados, start=1):
        ws.cell(row=4, column=idx, value=h)

    ws.append([
        "T-1", "COD_SUCURSAL", "Yes",
        "CORE_B2", "  BRANCH_CODE\u00a0", "CHAR(5)", "Alfanumerico",
        5, "Texto", "Y", "branch_cat",
    ])
    ws.append([
        "T-2", "NOMBRE_TITULAR", "No",
        "CORE_B2", None, None, "Alfabetico",
        80, None, "No", None,
    ])
    ws.append([None] * 11)

    ws_cat = wb.create_sheet("Dominios")
    ws_cat["A1"] = "branch_cat"
    ws_cat["A2"] = "Code"
    ws_cat["B2"] = "Description"
    ws_cat["A3"] = "001"
    ws_cat["B3"] = "Bogota"
    ws_cat["A4"] = "002"
    ws_cat["B4"] = "Medellin"
    wb.save(ruta_in)

    res = std.estandarizar_excel(ruta_in, outdir=tmp_path / "out")

    assert res.hoja_datos_detectada == "Mapeo Pasivos v3"
    assert res.fila_encabezado_detectada == 4
    assert res.hoja_catalogos_detectada == "Dominios"
    assert res.formato_catalogos_detectado == "bloques_horizontales"
    assert res.total_filas_datos == 2
    assert res.total_filas_nombre_faltante == 1
    assert res.estado == "APTO_CON_ADVERTENCIAS"

    wb_out = openpyxl.load_workbook(res.archivo_salida)
    ws_out = wb_out["Information Request"]
    headers = [ws_out.cell(row=1, column=c).value for c in range(1, ws_out.max_column + 1)]
    col_idx = {h: i + 1 for i, h in enumerate(headers)}

    assert ws_out.cell(row=2, column=col_idx["Nombre del campo"]).value == "BRANCH_CODE"
    assert ws_out.cell(row=2, column=col_idx["Mandatory"]).value == "Sí"
    assert ws_out.cell(row=2, column=col_idx["Obligatorio"]).value == "Sí"
    assert ws_out.cell(row=2, column=col_idx["Lista de valores"]).value == "Sí"
    assert ws_out.cell(row=3, column=col_idx["Nombre del campo"]).value is None


def test_catalogo_faltante_y_mapeo_manual_y_solo_validar(tmp_path: Path) -> None:
    """Detecta catalogos faltantes, soporta --mapeo-columnas y modo --solo-validar."""
    ruta_in = tmp_path / "BANCO_ATIPICO.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Hoja1"
    ws.append(["Columna Fisica X", "Tipo Ext X", "Len X", "Req X", "Nombre catalogo"])
    ws.append(["ESTADO_CTA", "Alfanumérico", "2", "1", "estado_cat_inexistente"])
    wb.save(ruta_in)

    res_fail = std.estandarizar_excel(ruta_in, outdir=tmp_path / "out1", solo_validar=True)
    assert res_fail.estado == "REQUIERE_REVISION"
    assert res_fail.archivo_salida is None

    ruta_map = tmp_path / "mapeo.yaml"
    ruta_map.write_text(
        yaml.safe_dump({
            "Columna Fisica X": "Nombre del campo",
            "Tipo Ext X": "Tipo de campos en la extracción",
            "Len X": "Longitud del campo",
            "Req X": "Obligatorio",
        }),
        encoding="utf-8",
    )
    outdir2 = tmp_path / "out2"
    exit_code = std.main([
        str(ruta_in),
        "--outdir", str(outdir2),
        "--mapeo-columnas", str(ruta_map),
        "--solo-validar",
    ])
    assert exit_code == 0
    assert not (outdir2 / "BANCO_ATIPICO.estandarizado.xlsx").exists()
    rep = (outdir2 / "BANCO_ATIPICO.reporte_estandarizacion.md").read_text(encoding="utf-8")
    assert "catalogo_origen_no_definido" in rep
    assert "estado_cat_inexistente" in rep
