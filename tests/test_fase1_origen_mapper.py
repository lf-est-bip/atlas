"""Pruebas unitarias e integracion de Fase 1: atlas_origen_mapper.py."""

from __future__ import annotations

import csv
import importlib.util
import sys
from pathlib import Path

import openpyxl
import yaml

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

import atlas_origen_mapper as mapper

STD_SCRIPT = ROOT / ".agents" / "skills" / "atlas-excel-standardizer" / "scripts" / "standardize_excel.py"
spec = importlib.util.spec_from_file_location("standardize_excel", STD_SCRIPT)
assert spec is not None and spec.loader is not None
std = importlib.util.module_from_spec(spec)
sys.modules["standardize_excel"] = std
spec.loader.exec_module(std)


def _crear_excel_ejemplo(ruta: Path) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Information Request"
    ws.append([
        "ID", "Nombre del campo destino", "Mandatory",
        "Sistema origen", "Tabla origen física", "Nombre del campo", "Tipo de campo",
        "Tipo de campos en la extracción", "Longitud del campo", "Descripción del formato",
        "Obligatorio", "Lista de valores", "Nombre lista de valores",
        "Descripción de diferencias del campo", "Comentario",
    ])
    # 1. Campo deduplicado referenciado por 2 campos destino (con inconsistencia en longitud)
    ws.append([
        "G-01", "NUM_CUENTA_1", "Sí",
        "FLEXCUBE", "CUENTAS", "ACCT_NUMBER", "VARCHAR(20)", "Numérico", "10", "Number",
        "Sí", "No", None, None, "Cuenta principal",
    ])
    ws.append([
        "G-02", "NUM_CUENTA_ALT", "No",
        "FLEXCUBE", "CUENTAS", "ACCT_NUMBER", "VARCHAR(20)", "Numérico", "12", "Number",
        "Sí", "No", None, "Usado tambien como alterno", None,
    ])
    # 2. Campo decimal_precision
    ws.append([
        "G-03", "SALDO_ACTUAL", "No",
        "FLEXCUBE", "CUENTAS", "CURRENT_BALANCE", "NUMBER(15,2)", "Numérico", "15(13,2)", "Decimal",
        "No", "No", None, None, None,
    ])
    # 3. Campo fecha con patron_fecha (no debe emitir regla format)
    ws.append([
        "G-04", "FECHA_APERTURA", "No",
        "FLEXCUBE", "CUENTAS", "OPEN_DATE", "DATE", "Fecha", None, "DD-MM-YYYY",
        "No", "No", None, None, None,
    ])
    # 4. Campo con catalogo resuelto
    ws.append([
        "G-05", "TIPO_DOCUMENTO", "Sí",
        "FLEXCUBE", "CLIENTE", "DOC_TYPE", "VARCHAR(5)", "Alfanumérico", "5", "Alphanumeric",
        "Sí", "Sí", "doc_type_list", None, None,
    ])
    # 5. Campo con catalogo NO definido en Source Value Lists
    ws.append([
        "G-06", "ESTADO_CTA", "Sí",
        "FLEXCUBE", "CUENTAS", "ACCT_STATUS", "VARCHAR(2)", "Alfanumérico", "2", None,
        "Sí", "Sí", "status_missing_list", None, None,
    ])
    # 6. Campo con tipo no normalizable ("otro")
    ws.append([
        "G-07", "CAMPO_BINARIO", "No",
        "FLEXCUBE", "CUENTAS", "RAW_BLOB", "BLOB", "Binario extraño", None, None,
        "No", "No", None, None, None,
    ])
    # 7. Campo nombre_faltante (preservado segun Atlas.md)
    ws.append([
        "G-08", "NOMBRE_TITULAR", "No",
        "FLEXCUBE", "CLIENTE", None, None, "Alfabético", "80", None,
        "No", "No", None, None, "Pendiente definir columna en origen",
    ])

    ws_cat = wb.create_sheet("Source Value Lists")
    ws_cat.append(["Nombre lista de valores", "Valor", "Descripción"])
    ws_cat.append(["doc_type_list", "CC", "Cedula de ciudadania"])
    ws_cat.append(["doc_type_list", "CE", "Cedula de extranjeria"])
    ws_cat.append(["doc_type_list", "CC", "Duplicado que debe deduplicarse"])
    wb.save(ruta)


def test_mapeo_origen_completo_deduplicacion_reglas_y_manuales(tmp_path: Path) -> None:
    excel_path = tmp_path / "EJEMPLO-CUENTA-GENERICA-4-2-P-000000.xlsx"
    _crear_excel_ejemplo(excel_path)

    # Crear reglas manuales por subcarpeta banco_origen (modelo 4x2)
    dir_reglas = tmp_path / "reglas_manuales"
    (dir_reglas / "banco_popular").mkdir(parents=True)
    (dir_reglas / "banco_popular" / "EJEMPLO-CUENTA-GENERICA-4-2-P.yaml").write_text(
        yaml.safe_dump({
            "ACCT_NUMBER": {
                "quitar": ["data_type"],
                "agregar": [
                    {
                        "regla": "regex",
                        "parametros": {
                            "patron": "^[0-9]{6,10}$",
                            "descripcion": "Numero de cuenta: 6 a 10 digitos",
                            "severidad": "ALTA",
                        },
                    }
                ],
            }
        }),
        encoding="utf-8",
    )

    outdir = tmp_path / "output_origen"
    res = mapper.mapear_origen(
        ruta_excel=excel_path,
        outdir=outdir,
        carpeta_reglas_manuales=dir_reglas,
        banco_origen="banco_popular",
        producto="cuenta_ahorros",
    )

    doc = yaml.safe_load(Path(res["ruta_yaml"]).read_text(encoding="utf-8"))
    meta = doc["metadata"]
    assert meta["hoja_datos"] == "Information Request"
    assert meta["hoja_catalogo_origen"] == "Source Value Lists"
    assert meta["carpeta_catalogos"] == "catalogos_origen"
    assert meta["banco_origen"] == "banco_popular"
    assert meta["producto"] == "cuenta_ahorros"
    # 8 filas -> 7 campos deduplicados (ACCT_NUMBER aparece 2 veces)
    assert meta["total_campos_origen"] == 7

    campos_por_nombre = {c["nombre_campo_origen"]: c for c in doc["campos"]}

    # 1. Deduplicacion + inconsistencia + override manual (quito data_type, agrego regex)
    acct = campos_por_nombre["ACCT_NUMBER"]
    assert acct["diligenciamiento"] == "completo"
    assert len(acct["referenciado_por"]) == 2
    assert acct["tipo_campo"]["inconsistente_entre_referencias"] is True
    reglas_acct = [r["regla"] for r in acct["reglas_calidad"]]
    assert "data_type" not in reglas_acct
    assert "regex" in reglas_acct
    assert "not_null" in reglas_acct
    assert "max_length" in reglas_acct

    # 2. decimal_precision
    bal = campos_por_nombre["CURRENT_BALANCE"]
    regla_dec = next(r for r in bal["reglas_calidad"] if r["regla"] == "decimal_precision")
    assert regla_dec["parametros"] == {"total": 15, "enteros": 13, "decimales": 2}

    # 3. Fecha: tiene patron_fecha y NO emite regla format
    op = campos_por_nombre["OPEN_DATE"]
    reglas_op = {r["regla"]: r["parametros"] for r in op["reglas_calidad"]}
    assert reglas_op["data_type"]["tipo"] == "fecha"
    assert reglas_op["data_type"]["patron_fecha"] == "DD-MM-YYYY"
    assert "format" not in reglas_op

    # 4. Catalogo resuelto y CSV exportado sin duplicados
    doc_type = campos_por_nombre["DOC_TYPE"]
    assert doc_type["lista_equivalencia"]["aplica"] is True
    assert doc_type["lista_equivalencia"]["tabla_catalogo"] == "catalogos_origen/doc_type_list.csv"
    assert doc_type["lista_equivalencia"]["total_valores"] == 2
    assert doc_type["integridad_referencial"]["es_llave_foranea_probable"] is True
    assert doc_type["integridad_referencial"]["heuristica"] is True
    csv_cat = outdir / "catalogos_origen" / "doc_type_list.csv"
    assert csv_cat.exists()
    with csv_cat.open(encoding="utf-8") as f:
        filas_csv = list(csv.DictReader(f))
    assert [r["valor"] for r in filas_csv] == ["CC", "CE"]

    # 5. Catalogo no definido -> tabla_catalogo None + hallazgo
    status = campos_por_nombre["ACCT_STATUS"]
    assert status["lista_equivalencia"]["aplica"] is True
    assert status["lista_equivalencia"]["tabla_catalogo"] is None
    assert status["lista_equivalencia"]["total_valores"] == 0

    # 6. Tipo no normalizable -> "otro"
    blob = campos_por_nombre["RAW_BLOB"]
    regla_dt_blob = next(r for r in blob["reglas_calidad"] if r["regla"] == "data_type")
    assert regla_dt_blob["parametros"]["tipo"] == "otro"

    # 7. nombre_faltante preservado
    faltante = campos_por_nombre[None]
    assert faltante["diligenciamiento"] == "nombre_faltante"
    assert len(faltante["comentarios_script"]) >= 1

    # Hallazgos Markdown generado con los 4 hallazgos esperados
    hallazgos_md = Path(res["ruta_hallazgos"]).read_text(encoding="utf-8")
    assert "inconsistente_entre_referencias" in hallazgos_md
    assert "catalogo_origen_no_definido" in hallazgos_md
    assert "tipo_dato_no_normalizable" in hallazgos_md
    assert "nombre_campo_origen_faltante" in hallazgos_md


def test_integracion_fase0_hacia_fase1(tmp_path: Path) -> None:
    """Un Excel con variaciones estandarizado por Fase 0 alimenta limpiamente a Fase 1."""
    raw_excel = tmp_path / "BANCO_RAW.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Layout Banco 3"
    ws["A1"] = "Bloque Destino"
    ws.merge_cells("A1:B1")
    ws["C1"] = "Bloque Origen"
    ws.merge_cells("C1:G1")
    ws.append(["Target Field Name", "Mandatory", "Source Field Name", "Extraction Type", "Max Length", "Obligatorio", "Catalog Name"])
    ws.append(["COD_PROD", "Yes", "PROD_CODE", "Alfanumerico", "10", "Sí", "prod_cat"])

    ws_cat = wb.create_sheet("Dominios")
    ws_cat["A1"] = "prod_cat"
    ws_cat["A2"] = "Code"
    ws_cat["B2"] = "Description"
    ws_cat["A3"] = "AH01"
    ws_cat["B3"] = "Ahorro tradicional"
    wb.save(raw_excel)

    res_std = std.estandarizar_excel(raw_excel, outdir=tmp_path / "std")
    assert res_std.archivo_salida is not None

    outdir_m = tmp_path / "origen"
    exit_code = mapper.main([
        res_std.archivo_salida,
        "--outdir", str(outdir_m),
        "--banco-origen", "banco_3",
        "--producto", "cuenta_ahorros",
    ])
    assert exit_code == 0
    yaml_path = outdir_m / "BANCO_RAW.instrucciones_origen.yaml"
    assert yaml_path.exists()
    doc = yaml.safe_load(yaml_path.read_text(encoding="utf-8"))
    assert doc["metadata"]["total_campos_origen"] == 1
    assert doc["campos"][0]["nombre_campo_origen"] == "PROD_CODE"
    assert doc["campos"][0]["lista_equivalencia"]["tabla_catalogo"] == "catalogos_origen/prod_cat.csv"
