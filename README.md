# Industrial ETL, Digital Twin & Automated Reporting Pipeline

[![Python 3.12](https://img.shields.io/badge/Python-3.12-3776AB?style=flat-square&logo=python&logoColor=white)](https://www.python.org/)
[![Power Query M](https://img.shields.io/badge/Power%20Query-M%20(Bronze%2FSilver)-217346?style=flat-square&logo=microsoftexcel&logoColor=white)](./etl_power_query/)
[![VBA In-Memory](https://img.shields.io/badge/VBA-In--Memory%20Engine%20%26%203D%20Twin-1E3A5F?style=flat-square)](./core_vba/)
[![WeasyPrint](https://img.shields.io/badge/Reporting-Jinja2%20%2B%20SVG%20%2B%20WeasyPrint-0D9488?style=flat-square)](./reporting_python/)
[![CI](https://github.com/MMontoyaDev/industrial-etl-digital-twin-reporting/actions/workflows/ci.yml/badge.svg)](./.github/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-F59E0B?style=flat-square)](./LICENSE)

> Pipeline industrial *end-to-end* de ingeniería de datos, reconstrucción topológica 3D y reporting ejecutivo automatizado para manufactura continua de espuma técnica de poliuretano. Diseñado con arquitectura **Medallion (Bronze → Silver → Gold → Serving)**, observabilidad de **Caja Blanca (`DEBUG_ENGINE`)** y suite de tests reproducibles con datos 100 % sintéticos.

---

## 1. Resumen Ejecutivo y Contexto del Problema

En entornos industriales de fabricación continua con sistemas **ERP legacy sin API ni base de datos analítica centralizada**, la información operativa se encuentra fragmentada en silos heterogéneos: hojas de planificación de reactor, exportaciones planas diarias de líneas de corte y laminado, registros de laboratorio físico-mecánico y hojas de telemetría dimensional capturadas en planta.

Este proyecto resuelve esa brecha de ingeniería construyendo un **pipeline batch automatizado *end-to-end*** capaz de:

1. **Ingestar y normalizar diariamente** 6 fuentes heterogéneas (archivos locales, carpetas de exportaciones ERP y telemetría CSV) mediante **Power Query M** (Capas *Bronze → Silver*), aplicando reglas de MDM (*Master Data Management*), saneamiento dimensional y auditoría bidireccional.
2. **Reconstruir en memoria RAM** la física y topología 3D de cada bloque continuo producido (Capa *Gold*, tabla maestra de **125 columnas**), integrando volumen bruto real por **Regla de Simpson 1/3**, imputando métricas faltantes mediante **k-NN por familia (densidad × ancho)**, reconciliando cronologías intercaladas con una **Máquina de Estados Finita (FSM)** y proyectando la cinemática de corte **FIFO vs. LIFO**.
3. **Garantizar trazabilidad total (Caja Blanca)** mediante un motor de auditoría que materializa cada KPI agregado hasta el registro unitario de bloque (`DNI = NºFAB | BLOQUE`) en una sábana de **36 columnas (`DEBUG_ENGINE`)**.
4. **Compilar semanalmente un informe PDF ejecutivo** multipágina en **Python (`openpyxl` + `Jinja2` + gráficos SVG vectoriales generados por código + `WeasyPrint`)**, eliminando horas de consolidación manual y errores de transcripción.

> **Nota de confidencialidad:** Todo el repositorio ha sido rigurosamente anonimizado. Los nombres de planta, líneas de corte (`LINEA_CORTE_A`, `LINEA_CORTE_B`, `LINEA_LAMINADO_C`), reactor (`REACTOR`), clientes (`CLIENTE_VIP_001`–`020`), fórmulas (`STD_*`, `HR_35`, `VISCO_*`) y el dataset del PDF demostrativo son **100 % sintéticos**.

---

## 2. Arquitectura del Pipeline (Medallion)

```mermaid
flowchart LR
    subgraph SRC["Fuentes Heterogéneas (Planta)"]
        S1["Planificación Reactor\n(AGENDA.xlsx)"]
        S2["ERP Corte Diario\n(LINEA_CORTE_A / B)"]
        S3["ERP Laminado Diario\n(LINEA_LAMINADO_C)"]
        S4["Laboratorio Físico\n(ENSAYOS.xlsx)"]
        S5["Sensores Altura H0\n(Excel_Ho.xlsx)"]
        S6["Telemetría Dimensional\n(Local + CSV 9x3)"]
    end

    subgraph PQ["Capa Bronze -> Silver (Power Query M)"]
        B1["01-08 Staging\nNormalización m / es-ES / en-US"]
        B2["09 Matriz Silver 9x3\nFusión multi-día e interpolación H"]
        B3["10-11 Audit Map-Reduce\nContraste Corte vs. Producción"]
    end

    subgraph GOLD["Capa Gold (Core In-Memory & Gemelo 3D)"]
        G1["Tabla Maestra PROD\n(125 columnas · Granularidad DNI)"]
        G2["Motor Geométrico & k-NN\nSimpson 1/3 + Auto-sanación"]
        G3["FSM Derrames & Gemelo 3D\nFIFO vs. LIFO + Escudos Químicos"]
        G4["Motor BI 4 Capas\nHoja ANALISIS + DEBUG_ENGINE (36 cols)"]
    end

    subgraph SERV["Capa Serving (Python + WeasyPrint)"]
        P1["parser_excel.py\nIngesta robusta formato es-ES"]
        P2["analytics.py + svg_charts.py\nEnriquecimiento + Renders 3D SVG"]
        P3["build_pdf.py (Jinja2 + WeasyPrint)\nInforme PDF Ejecutivo A4 Landscape"]
    end

    S1 & S2 & S3 & S4 & S5 & S6 --> B1
    B1 --> B2
    B1 --> B3
    B2 & B3 --> G1
    G1 --> G2 --> G3 --> G4
    G4 --> P1 --> P2 --> P3
```

Documentación técnica detallada en:
- **[docs/arquitectura.md](docs/arquitectura.md)**: Diseño profundo de las 4 capas del motor BI, FSM de derrames, Gemelo 3D y reglas de curado.
- **[docs/diccionario_datos.md](docs/diccionario_datos.md)**: Esquema completo de las 125 columnas de `PROD` y los 4 bloques (36 columnas) de `DEBUG_ENGINE`.

---

## 3. Retos de Ingeniería de Datos Resueltos

### 3.1 Integración Numérica y Modelado Geométrico 3D
Un bloque continuo de espuma presenta abombamiento lateral y variaciones de altura a lo largo de sus ~42–60 metros. En lugar de aproximarlo como un prisma rectangular, se discretiza en una **matriz espacial de 9 anchos × 3 alturas** (`INI/MIT/FIN` × `ARR/CEN/ABA`, `H1/H2/H3`). El área transversal de cada estación $A_k$ se integra verticalmente y el volumen bruto real $V_b$ se calcula mediante la **Regla de Simpson 1/3** (con *fallback* automático a **Regla del Trapecio** cuando solo existen 2 estaciones válidas):

$$A_k = \frac{H_k}{4}\left(W_{\text{arr},k} + 2\,W_{\text{cen},k} + W_{\text{aba},k}\right), \qquad V_b = \frac{L_{\text{real}}}{6}\left(A_1 + 4A_2 + A_3\right)$$

### 3.2 Imputación Estadística k-NN por Familia (`Densidad × Ancho`) con Linaje
Cuando faltan ensayos de laboratorio (densidad real `AC`, dureza `AD`), alturas iniciales de reactor (`H0`) o mediciones parciales de sección transversal, el motor entrena en RAM un modelo de **vecinos más cercanos por familia (`Fórmula | Ancho Objetivo`)** excluyendo *outliers* geométricos (p. ej., erratas de altura $< 45\%$ de $H_{\max}$). Cada celda imputada conserva trazabilidad visual y de metadatos para distinguir en todo momento **dato medido vs. dato inferido**.

### 3.3 Máquina de Estados Finita (FSM) e *Index Mapping* Cronológico
Los bloques espumados no siempre se ordenan secuencialmente por número de lote debido a inserciones en "sándwich" o paradas forzadas de reactor. Se implementa un vector de **Index Mapping** (`ObtenerMapaPunteros`) que desacopla el orden físico de las filas en Excel del orden cronológico real de fabricación (`Orden`), alimentando una **FSM de 4 cámaras** (`reservaActual`, `debitoPendiente`, `creditoHuerfano`, `excedenteHeredado`) para reconciliar los metros teóricos de derrame por lote frente a la longitud real medida en corte.

### 3.4 Reconstrucción Topológica 3D (FIFO vs. LIFO) y Escudos de Transición
Las dos líneas de corte operan con cinemáticas opuestas:
- **`LINEA_CORTE_A` (FIFO)**: procesa el bloque desde la cabeza hacia la cola.
- **`LINEA_CORTE_B` (LIFO)**: invierte el sentido de ataque, exigiendo una inversión cinemática de coordenadas (`AplicarDiccionarioLIFO`) para mapear sub-bloques, defectos de calidad y zonas de transición química (cambios de color o salto de vacío $\Delta V$).

El Gemelo 3D proyecta sobre cada sub-bloque las penalizaciones de arranque/parada (5 m convencional / 3 m viscoelástica), los escudos de transición química, el saneado previo en `LINEA_CORTE_A` (*Cirugía Topológica*) y la clasificación comercial en **Whitelist VIP ($O(1)$ hash) + 3 Tiers**, generando un balance volumétrico y másico cerrado.

### 3.5 Observabilidad y Auditoría de Caja Blanca (`DEBUG_ENGINE`)
Para eliminar el efecto "caja negra" típico de los informes agregados, el motor BI construye en paralelo la hoja **`DEBUG_ENGINE` (36 columnas)** con sumatorios de control automáticos (`=SUM(...)`) que cuadran al decimal con la hoja `ANALISIS`. Cada KPI macro puede auditarse fila por fila hasta el `DNI` concreto, indicando qué regla de imputación de longitud, ancho o densidad se aplicó.

### 3.6 Gobernanza y Calidad del Dato (MDM)
- **Normalización de unidades robusta**: detección automática de errores de captura (mm / cm / dm / m) en `04_staging_erp_corte.pq` y `05_staging_erp_laminado.pq`.
- **Diccionario de sinónimos MDM**: estandarización de variantes de fórmula (`NormalizarDensidad`) y excepciones contextuales de color (`NormalizarColorContextual`) entre reactor y ERP.
- **Auditoría bidireccional Map-Reduce**: reconciliación entre incidencias reportadas en producción (`11_audit_incidencias_prod.pq`) y confirmadas en corte en uno o varios días (`10_audit_incidencias_corte.pq` + `frmIncidencias.frm`).

---

## 4. Vista Previa del Informe Automatizado

El PDF demostrativo completo generado a partir de datos sintéticos está disponible en:
**[reporting_python/output/Informe_Demo_Sintetico.pdf](reporting_python/output/Informe_Demo_Sintetico.pdf)**

| Página 1 · Resumen Ejecutivo y Balance de Mermas |
| :---: |
| ![Página 1 - Resumen Ejecutivo](docs/images/informe_demo_pag_1.png) |

| Página 2 · Incidencias, Arranques/Finalizaciones y Cambios |
| :---: |
| ![Página 2 - Incidencias y Planificación](docs/images/informe_demo_pag_2.png) |

| Página 3 · Auditoría Físico-Financiera de Laboratorio |
| :---: |
| ![Página 3 - Laboratorio](docs/images/informe_demo_pag_3.png) |

---

## 5. Guía de Ejecución Rápida (Reproducible en Local)

### Requisitos previos
- **Python 3.10+** (probado en Python 3.12).
- **Dependencia nativa de WeasyPrint (GTK3 / Pango / Cairo):**
  - **Windows:** Instalar [GTK3 Runtime for Windows (Win64)](https://github.com/tschoonj/GTK-for-Windows-Runtime-Environment-Installer) y asegurarse de que `C:\Program Files\GTK3-Runtime Win64\bin` esté en el `PATH` del sistema.
  - **Linux (Debian/Ubuntu):** `sudo apt-get install -y libpango-1.0-0 libpangoft2-1.0-0 libharfbuzz0b libgdk-pixbuf2.0-0 libcairo2`
  - **macOS:** `brew install pango cairo gdk-pixbuf libffi`

### Pasos de ejecución

```bash
# 1. Crear y activar entorno virtual
python -m venv .venv
# Windows PowerShell:
.\.venv\Scripts\Activate.ps1
# Linux / macOS:
# source .venv/bin/activate

# 2. Instalar dependencias
pip install -r requirements.txt

# 3. Regenerar el libro Excel sintético reproducible (hojas ANALISIS y PROD)
python reporting_python/scripts/generate_mock_excel.py

# 4. Compilar el informe PDF demostrativo vía CLI
python reporting_python/src/build_pdf.py \
  --input reporting_python/input/demo_produccion_sintetica.xlsx \
  --output reporting_python/output/Informe_Demo_Sintetico.pdf

# 5. Ejecutar la suite de tests unitarios e integración
pytest -v
```

---

## 6. Estructura del Repositorio

```text
industrial-etl-digital-twin-reporting/
├── .github/workflows/ci.yml             # Integración Continua (pytest + compilación PDF)
├── requirements.txt                     # Dependencias Python del proyecto
├── docs/
│   ├── arquitectura.md                  # Diseño técnico Medallion, FSM, Simpson 1/3, Gemelo 3D
│   ├── diccionario_datos.md             # Esquema de 125 cols (PROD) y 36 cols (DEBUG_ENGINE)
│   └── images/                          # Capturas PNG del informe sintético (Págs. 1–3)
├── etl_power_query/                     # Capa Bronze -> Silver (12 scripts Power Query M)
├── core_vba/                            # Capa Silver -> Gold (Gemelo 3D, Motor BI y UserForms)
├── reporting_python/                    # Capa Serving (Python + Jinja2 + SVG + WeasyPrint)
│   ├── src/                             # parser_excel.py, analytics.py, svg_charts.py, build_pdf.py
│   ├── templates/                       # informe.html, styles.css
│   ├── scripts/generate_mock_excel.py   # Generador determinista de datos sintéticos
│   ├── input/demo_produccion_sintetica.xlsx
│   └── output/Informe_Demo_Sintetico.pdf
└── tests/
    └── test_pipeline.py                 # 36 tests unitarios y de integración (pytest)
```

---

## 7. Roadmap de Evolución a Arquitectura Cloud / MLOps

Este sistema opera hoy en un entorno industrial con restricciones de infraestructura (*on-premise* sin API en el ERP). La arquitectura modular desacoplada permite migrar progresivamente cada capa a un stack moderno de Data Engineering & MLOps sin reescribir la lógica de dominio:

| Capa Actual | Función de Dominio | Evolución Cloud / MLOps Propuesta |
| :--- | :--- | :--- |
| **Bronze → Silver** (`etl_power_query/*.pq`) | Ingesta batch multi-fuente, normalización dimensional, auditoría Map-Reduce | **Python + Polars / DuckDB** orquestado con **Prefect** o **Apache Airflow**, con validación de esquemas vía **Pandera / Great Expectations** |
| **Gold Storage** (Hoja `PROD`, 125 cols) | Tabla maestra a nivel `DNI` + dimensiones MDM | **PostgreSQL / DuckDB / Delta Lake** con transformaciones versionadas en **dbt** y particionado temporal |
| **Imputación k-NN & Alertas** (`core_vba/`) | Auto-sanación de densidad, dureza, $H_0$, área y detección de estrechamiento | Modelos **scikit-learn / LightGBM** entrenados en pipelines reproducibles y versionados en **MLflow** (predicción temprana de mermas y desviaciones de dureza) |
| **Observabilidad** (`DEBUG_ENGINE`, 36 cols) | Trazabilidad de linaje unitario y cuadre contable | Tablas de auditoría en dbt + linaje automático (**OpenLineage**) y alertas de *data drift* |
| **Capa Serving** (`reporting_python/`) | Renderizado SVG + compilación PDF semanal | Servicio **Dockerizado** (imagen Linux + Pango/Cairo) disparado por evento/cron en **CI/CD**, con entrega automática por correo/S3 y dashboard interactivo en **Streamlit / Superset** |

---

## 8. Licencia y Autoría

Distribuido bajo la **[Licencia MIT](LICENSE)**.  
**Autor:** Miguel Ángel Montoya García · Ingeniería de Datos y Procesos
