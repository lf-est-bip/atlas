# Atlas V2 — Migración de Datos Bancarios a Microsoft Fabric Lakehouse

Atlas traduce los layouts Excel (`Information Request` y variantes de bancos) en especificaciones YAML ejecutables, validaciones no bloqueantes, respuestas automáticas de corrección para los bancos y cargas PySpark en **Microsoft Fabric Lakehouse** (con trazabilidad por fila, cifras de control, backups automáticos en Parquet y doble salida **Producción `stg` / Pruebas anonimizada `stg_test`**).

Soporta el modelo multi-banco: **4 bancos origen** (`BAVV`, `BdB`, `BdO`, `BP`) × **2 bancos destino**, para productos de `pasivos` y `otrospasivos`.

---

## Estructura del repositorio

```text
00-AtlasV2/
├─ .agents/skills/atlas-excel-standardizer/   # Fase 0: Skill portable (Gemini/Claude) + standardize_excel.py
├─ atlas_origen_mapper.py                     # Fase 1: Excel -> *.instrucciones_origen.yaml + catálogos CSV + hallazgos
├─ notebooks/
│  ├─ 00_fase0_estandarizar_excel.ipynb       # Corrida manual Fase 0
│  └─ 01_fase1_mapeo_origen.ipynb             # Corrida manual Fase 1
├─ tests/
│  ├─ test_fase0_standardize_excel.py         # Pruebas unitarias Fase 0
│  └─ test_fase1_origen_mapper.py             # Pruebas unitarias e integración Fase 1
├─ data/                                      # (Ignorado en Git) CSVs reales por banco/producto
├─ layouts/                                   # (Ignorado en Git) Excels reales de los bancos
├─ requirements.txt
├─ .env.example
└─ .gitignore
```

---

## Estado por fases

| Fase | Componente | Estado |
|---|---|---|
| **Fase 0** | Skill de validación y estandarización de Excels (`atlas-excel-standardizer`) + Notebook | ✅ Completada |
| **Fase 1** | Mapeo de origen (`atlas_origen_mapper.py`) + Notebook | ✅ Completada |
| **Fase 2** | Validación de carga + archivo automático de respuesta a bancos + Notebook | ⏳ Pendiente |
| **Fase 3** | Generador de transformación (`atlas_generar_transformacion.py`) + Notebook | ⏳ Pendiente |
| **Fase 4** | Notebook PySpark Landing + Homologaciones + Backups Parquet + Movimiento CSV | ⏳ Pendiente |
| **Fase 5** | Script de anonimización (`atlas_anonimizador.py`) + Notebook Staging PROD/TEST + Cifras de Control | ⏳ Pendiente |

---

## Instalación rápida

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

Ejecutar la suite de pruebas:

```powershell
python -m pytest -v
```

---

## Uso rápido (CLI y Notebooks)

### Fase 0 — Estandarizar un Excel de layout
```powershell
python .agents/skills/atlas-excel-standardizer/scripts/standardize_excel.py `
  "layouts\BP\pasivos\TU_LAYOUT.xlsx" `
  --outdir output_layouts\BP\pasivos `
  --banco-origen BP `
  --banco-destino destino_1 `
  --producto cuenta_corriente
```
O abrir [notebooks/00_fase0_estandarizar_excel.ipynb](notebooks/00_fase0_estandarizar_excel.ipynb).

### Fase 1 — Generar YAML de origen y catálogos CSV
```powershell
python atlas_origen_mapper.py `
  "output_layouts\BP\pasivos\TU_LAYOUT.estandarizado.xlsx" `
  --outdir output_origen\BP\pasivos `
  --reglas-manuales reglas_manuales `
  --banco-origen BP `
  --producto cuenta_corriente
```
O abrir [notebooks/01_fase1_mapeo_origen.ipynb](notebooks/01_fase1_mapeo_origen.ipynb).

---

## Seguridad y buenas prácticas Git

- **Nunca subir datos reales ni credenciales:** las carpetas `data/`, `layouts/*.xlsx`, `output_*`, `backups/`, `respuestas_bancos/` y `.env` están protegidas en `.gitignore`.
- **Ramas recomendadas:** trabajar nuevas fases en ramas `feature/fase-2-validacion`, `feature/fase-3-transformacion`, etc., y fusionar a `main` mediante Pull Request con `python -m pytest -v` en verde.
