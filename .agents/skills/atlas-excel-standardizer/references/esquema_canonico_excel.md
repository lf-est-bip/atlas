# Esquema Canónico de Excel para Atlas (`Information Request`)

Este documento define el contrato exacto que debe cumplir todo archivo `.xlsx` estandarizado para que **tanto `atlas_origen_mapper.py` (Fase 1) como `atlas_generar_transformacion.py` (Fase 3)** cuenten con toda la información de **Destino**, **Origen** y **Reglas de Transformación**, garantizando **cero pérdida de columnas ni hojas**.

## 1. Hojas del Excel estandarizado

| Hoja | Obligatoria | Propósito |
|---|---|---|
| `Information Request` | Sí | Definición campo a campo en 3 bloques canónicos (Destino + Origen + Transformación) + cualquier columna adicional preservada al final. Encabezados en fila 1, datos desde fila 2. |
| `Source Value Lists` | Opcional | Catálogos de valores válidos en origen en formato vertical normalizado (`Nombre lista de valores`, `Valor`, `Descripción`). |
| *Hojas adicionales (ej. `Target Value Lists`, `Homologaciones`, `Notas`)* | Preservadas | Cualquier otra hoja con datos del Excel original se copia intacta para no perder catálogos destino ni tablas de equivalencia. |

## 2. Bloques y columnas canónicas de `Information Request`

### Bloque 1 — Destino (datos esperados por el banco destino)
| Columna canónica | Sinónimos frecuentes aceptados |
|---|---|
| `ID` | `id`, `guid`, `id destino`, `field id`, `target id` |
| `Entidad / Tabla destino` | `entidad destino`, `tabla destino`, `target table`, `entity`, `entidad` |
| `Nombre del campo destino` | `target field`, `target field name`, `field name`, `campo destino`, `attribute` |
| `Descripción campo destino` | `description`, `field description`, `target description`, `descripcion`, `definicion` |
| `Tipo de dato destino` | `target data type`, `tipo destino`, `data type`, `tipo de dato` |
| `Longitud destino` | `target length`, `length`, `size`, `longitud destino` |
| `Formato destino` | `target format`, `format`, `formato esperado` |
| `Mandatory` | `mandatory`, `required`, `obligatorio destino`, `requerido destino` |
| `Lista de valores destino` | `target value list`, `value list`, `domain`, `lista de valores destino` |
| `Nombre lista de valores destino` | `target value list name`, `target catalog`, `nombre lista destino`, `domain name` |

### Bloque 2 — Origen (alimenta `*.instrucciones_origen.yaml`)
| Columna canónica | Crítica | Sinónimos frecuentes aceptados |
|---|---|---|
| `Sistema origen` | Recomendada | `sistema origen`, `source system`, `sistema fuente`, `core origen` |
| `Tabla origen física` | Recomendada | `tabla origen`, `source table`, `tabla fisica`, `source entity` |
| `Nombre del campo` | **Sí** | `nombre del campo`, `nombre del campo origen`, `source field`, `source column`, `columna origen` |
| `Tipo de campo` | Recomendada | `tipo de campo`, `tipo bd origen`, `source data type`, `db type` |
| `Tipo de campos en la extracción` | **Sí** | `tipo de campos en la extraccion`, `tipo extraccion`, `extraction type` |
| `Longitud del campo` | **Sí** | `longitud del campo`, `longitud origen`, `field length`, `max length`, `precision` |
| `Descripción del formato` | Recomendada | `descripcion del formato`, `formato origen`, `format description`, `mascara`, `patron` |
| `Obligatorio` | **Sí** | `obligatorio`, `obligatorio origen`, `source mandatory`, `requerido`, `not null` |
| `Lista de valores` | Recomendada | `lista de valores`, `aplica lista`, `has value list`, `has catalog`, `lista de equivalencia` |
| `Nombre lista de valores` | Recomendada | `nombre lista de valores`, `nombre catalogo`, `catalog name`, `source value list` |
| `Descripción de diferencias del campo` | Opcional | `descripcion de diferencias del campo`, `diferencias`, `field differences`, `gap description` |
| `Comentario` | Opcional | `comentario`, `comentarios`, `comment`, `observaciones`, `notes` |

### Bloque 3 — Reglas de Transformación y Homologación (alimenta `*.transformacion_staging.yaml`)
| Columna canónica | Sinónimos frecuentes aceptados |
|---|---|
| `Regla de transformación` | `regla de transformacion`, `transformacion`, `transformation rule`, `mapping rule`, `logica de transformacion`, `formula`, `expresion`, `business rule` |
| `Regla de homologación` | `regla de homologacion`, `homologacion`, `equivalencia`, `tabla homologacion`, `default value` |
| `Llave de unión` | `llave de union`, `join key`, `foreign key`, `llave foranea`, `relacion` |
| `Regla de calidad / validación` | `regla de calidad`, `regla de validacion`, `validation rule`, `quality rule` |

### Bloque 4 — Columnas adicionales preservadas (cero pérdida)
Por defecto (`preservar_extras=True`), **ninguna columna del Excel original se elimina**: cualquier columna cuyo encabezado no coincida con los 3 bloques anteriores se conserva intacta al final de `Information Request` con su encabezado original exacto.
