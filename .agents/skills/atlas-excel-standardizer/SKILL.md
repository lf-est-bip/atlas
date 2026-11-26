---
name: atlas-excel-standardizer
description: Valida y estandariza archivos Excel de layout bancario ("Information Request" y variantes de distintos bancos origen/destino) al formato canónico requerido por los generadores de Atlas (`atlas_origen_mapper.py` y `atlas_generar_transformacion.py`), preservando todas las columnas de destino, origen, reglas de transformación, columnas extra y hojas adicionales sin pérdida de información.
---

# Atlas Excel Standardizer

Skill portable (compatible con Gemini / Antigravity y Claude Code) para diagnosticar, validar y convertir cualquier Excel de layout bancario al contrato canónico de Atlas sin perder ninguna columna de destino, origen ni regla de transformación.

## Cuándo usar este skill

- Antes de ejecutar `atlas_origen_mapper.py` o `atlas_generar_transformacion.py` sobre un layout nuevo o modificado.
- Cuando un Excel de banco tiene:
  - Hojas con nombres distintos a `Information Request` / `Source Value Lists`, o pestañas adicionales (`Target Value Lists`, `Homologaciones`, etc.).
  - Filas de título/logo, encabezados agrupados (doble fila Destino/Origen/Transformación) y celdas combinadas.
  - Encabezados repetidos entre Destino y Origen (ej. `Data Type`, `Length`, `Format`, `Mandatory`, `Value List` en ambos bloques).
  - Catálogos de origen en bloques horizontales en lugar de tabla vertical.

## Contrato canónico (cero pérdida de información)

Consulta el detalle completo de columnas y sinónimos en `references/esquema_canonico_excel.md`.

El archivo `.estandarizado.xlsx` organiza `Information Request` en 4 bloques:
1. **Bloque Destino:** `ID`, `Entidad / Tabla destino`, `Nombre del campo destino`, `Descripción campo destino`, `Tipo de dato destino`, `Longitud destino`, `Formato destino`, `Mandatory`, `Lista de valores destino`, `Nombre lista de valores destino`.
2. **Bloque Origen:** `Sistema origen`, `Tabla origen física`, `Nombre del campo`, `Tipo de campo`, `Tipo de campos en la extracción`, `Longitud del campo`, `Descripción del formato`, `Obligatorio`, `Lista de valores`, `Nombre lista de valores`, `Descripción de diferencias del campo`, `Comentario`.
3. **Bloque Transformación:** `Regla de transformación`, `Regla de homologación`, `Llave de unión`, `Regla de calidad / validación`.
4. **Columnas adicionales preservadas:** cualquier columna extra del Excel original se conserva intacta al final (nunca se borra salvo que se pase explícitamente `--descartar-extras`).

Además, normaliza `Source Value Lists` en formato vertical (`Nombre lista de valores`, `Valor`, `Descripción`) y **copia intactas las demás hojas** con datos (ej. `Target Value Lists`, `Homologaciones`).

## Procedimiento paso a paso

### 1. Inspección inicial (modo solo validación)
```bash
python .agents/skills/atlas-excel-standardizer/scripts/standardize_excel.py \
  "<ruta_al_excel>" \
  --outdir output_estandarizado \
  --solo-validar \
  --banco-origen "<banco_origen>" \
  --banco-destino "<banco_destino>" \
  --producto "<producto>"
```

### 2. Revisar el reporte de diagnóstico
Abre `<outdir>/<archivo>.reporte_estandarizacion.md` y verifica:
- **Estado:** `APTO`, `APTO_CON_ADVERTENCIAS` o `REQUIERE_REVISION`.
- **Mapeo por bloque (Destino / Origen / Transformación):** comprueba que las columnas de destino, origen y reglas de transformación hayan quedado en su columna canónica correspondiente.
- **Columnas adicionales preservadas:** si alguna columna del banco quedó aquí pero en realidad corresponde a una columna canónica (ej. `Regla de transformación` o `Tipo de dato destino`), agrégala en un archivo YAML `--mapeo-columnas`.

### 3. Generar el Excel estandarizado
```bash
python .agents/skills/atlas-excel-standardizer/scripts/standardize_excel.py \
  "<ruta_al_excel>" \
  --outdir output_estandarizado \
  --banco-origen "<banco_origen>" \
  --banco-destino "<banco_destino>" \
  --producto "<producto>"
```

## Reglas no negociables
- **Cero pérdida de datos:** nunca descartar columnas de destino, reglas de transformación ni hojas adicionales (`Target Value Lists`, `Homologaciones`).
- **Nunca borrar filas `nombre_faltante`:** conservarlas tal como exige `Atlas.md`.
- **Nunca alterar precisiones decimales** (`5(3,2)`, `15(13,2)`).
- **Nunca sobrescribir el Excel original del banco.**
