# Suite Automatizada OPMI / Invierte.pe (`opmi-cartera-suite`)

[![CI](https://github.com/F3rnandoJulian/opmi-cartera-suite/actions/workflows/ci.yml/badge.svg)](https://github.com/F3rnandoJulian/opmi-cartera-suite/actions/workflows/ci.yml)
![Python](https://img.shields.io/badge/Python-3.12%2B-3776AB?logo=python&logoColor=white)
![DuckDB](https://img.shields.io/badge/DuckDB-In--Memory_SQL-FFF000?logo=duckdb&logoColor=black)
![License: MIT](https://img.shields.io/badge/License-MIT-22C55E.svg)

Pipeline reproducible en **Python + DuckDB** para ingestar, normalizar y auditar carteras de inversiones públicas del **MEF / SIAF / SSI** (`.xlsx`, `.xlsb` y `.csv`) y generar automáticamente entregables ejecutivos listos para dirección:

- **Libro Excel ejecutivo** (`Reporte_Ejecutivo_OPMI.xlsx`) con fórmulas dinámicas (`SUM`, `SUMIF`, `SUMIFS`, `COUNTIF`, `IFERROR`), semáforo condicional y 4 hojas estructuradas.
- **Dashboard interactivo HTML5 offline** (`Dashboard_Cartera_OPMI.html`) sin dependencias CDN externas, con búsqueda en vivo, filtros, foco FONCOR, tema institucional/oscuro, tabla ordenable y exportación CSV.
- **Informe técnico en Word** (`Informe_Seguimiento_OPMI.docx`) con portada institucional, tablas formateadas, 4 figuras en 300 DPI e interpretación cuantitativa.
- **4 gráficos en alta resolución (300 DPI)** en `output/figuras/`.

## Arquitectura del Pipeline

```text
  [.xlsx / .xlsb / .csv]
            │
            ▼
    opmi_schema.py          Auto-detección de encabezados (primeras 10 filas),
            │               normalización CUI/SNIP, saldos y alertas Invierte.pe
            ▼
    DuckDB (:memory:)       Agregaciones SQL por sector, provincia, UEI y fuente
            │
     ┌──────┼──────┬────────────┐
     ▼      ▼      ▼            ▼
  4 PNGs  Excel  HTML5       Word (.docx)
  300 DPI (dyn.) (offline)   (institucional)
```

## Métricas de la Cartera Demo (`seed = 2026`, 180 inversiones — La Libertad)

| Indicador | Valor |
|---|---|
| Inversiones evaluadas | `180` (12 provincias · 6 sectores) |
| PIA Total | `S/ 377,333,709.29` |
| PIM Total | `S/ 422,062,552.18` |
| Certificación (% del PIM) | `S/ 304,110,642.81` (`72.05%`) |
| Compromiso Anual (% del PIM) | `S/ 250,858,438.52` (`59.44%`) |
| Devengado (% del PIM) | `S/ 207,963,893.95` (`49.27%`) |
| Costo Actualizado | `S/ 1,012,634,675.47` |
| Sub-cartera FONCOR | `68` inversiones · PIM `S/ 139.08 M` · Avance `49.76%` |
| Semáforo financiero | 🟢 Óptimo: `52` · 🟡 En Riesgo: `57` · 🔴 Crítico: `71` |
| Alertas prioritarias | Normal: `98` · Riesgo FONCOR: `32` · ET estancado: `15` · Paralizada: `13` · Sin devengado: `12` · Brecha Cert.-Dev.: `10` |

## Estructura del Proyecto

```text
opmi-cartera-suite/
├── .github/workflows/ci.yml    # CI en ubuntu-latest (Python 3.12)
├── opmi_schema.py              # Normalizador flexible (.xlsx/.xlsb/.csv) y reglas Invierte.pe
├── generate_sample_cartera.py  # Generador determinista (seed 2026) de 180 inversiones GORELL
├── opmi_pipeline.py            # Pipeline CLI con DuckDB, matplotlib/seaborn, openpyxl y python-docx
├── data/
│   └── cartera_gorell_demo.xlsx
├── output/
│   ├── figuras/
│   │   ├── 01_embudo_presupuestal.png
│   │   ├── 02_avance_por_sector.png
│   │   ├── 03_semaforo_provincial.png
│   │   └── 04_alertas_y_foncor.png
│   ├── Reporte_Ejecutivo_OPMI.xlsx
│   ├── Dashboard_Cartera_OPMI.html
│   └── Informe_Seguimiento_OPMI.docx
├── LICENSE
└── README.md
```

## Instalación y Uso (CLI)

```bash
pip install pandas numpy openpyxl duckdb pyxlsb python-docx matplotlib seaborn
```

### 1. Generar cartera de demostración (180 inversiones · 12 provincias)

```bash
python generate_sample_cartera.py
```

### 2. Ejecutar el pipeline sobre la cartera demo

```bash
python opmi_pipeline.py \
  --input data/cartera_gorell_demo.xlsx \
  --outdir output \
  --entidad "Gobierno Regional La Libertad - OPMI"
```

### 3. Ejecutar sobre carteras reales MEF / SIAF / SSI (`.xlsx`, `.xlsb` o `.csv`)

```powershell
# Archivo binario Excel (.xlsb, ej. CARTERA_FINAL.xlsb)
python opmi_pipeline.py --input "C:\ruta\CARTERA_FINAL.xlsb" --outdir output_real --entidad "Gobierno Regional La Libertad - OPMI"

# Archivo CSV exportado de Consulta Amigable (detecta UTF-8/UTF-8-SIG/Latin-1 y ';' o ',')
python opmi_pipeline.py --input "C:\ruta\consulta_amigable.csv" --outdir output_csv --entidad "Municipalidad Provincial - OPMI"

# Fijar una hoja específica en un libro Excel multi-hoja
python opmi_pipeline.py --input "C:\ruta\cartera.xlsx" --sheet "CARTERA_2026" --outdir output_2026
```

## Reglas de Negocio Invierte.pe Implementadas

- **Normalización de CUI:** extracción automática de código numérico de 7 dígitos como texto (`string`), preservando `SNIP`.
- **División segura (`PIM == 0`):** `% Certificación`, `% Compromiso` y `% Avance PIM` devuelven `0.0%` sin errores `#DIV/0!`.
- **Saldos calculados:**
  - `Saldo_Por_Certificar = PIM - Certificacion`
  - `Saldo_Por_Devengar = PIM - Devengado`
  - `Saldo_Inversion_Total = max(0, Costo_Actualizado - Devengado_Acum_Ant - Devengado)`
- **Semáforo Financiero (`% Devengado / PIM`):**
  - 🟢 **Óptimo (`>=75%`)** (`#D4EDDA` / `#155724`)
  - 🟡 **En Riesgo (`40%–74.9%`)** (`#FFF3CD` / `#856404`)
  - 🔴 **Crítico (`<40%`)** (`#F8D7DA` / `#721C24`)
- **Alertas de Cuello de Botella (en orden de prioridad):**
  1. `Inversión Paralizada`
  2. `Crítico: PIM > 0 sin Devengado`
  3. `Riesgo FONCOR (<50% avance)`
  4. `Estancado en Expediente Técnico (ET)`
  5. `Brecha Certificación-Devengado > 30%`
  6. `Ejecución Normal`

## Auto-detección de Columnas

El módulo `opmi_schema.py` escanea hasta las primeras 10 filas de cada hoja Excel para encontrar la fila real de encabezados y reconoce variantes en español (con o sin tildes, mayúsculas o símbolos): `CUI`/`Código Único`, `SNIP`, `Nombre de la Inversión`, `Función`/`Sector`, `Fuente de Financiamiento`/`Rubro`, `Provincia`, `Distrito`, `UEI`/`Unidad Ejecutora`, `Tipo de Inversión`, `Fase`/`Estado`, `PIA`, `PIM`, `Certificación`/`CCP`, `Compromiso Anual`, `Devengado`, `Costo Actualizado` y `Devengado Acum. Anterior`.

## Licencia

Distribuido bajo licencia [MIT](LICENSE) — © 2026 Claudio Fernando Julián Rodríguez.
