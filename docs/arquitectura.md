# Arquitectura Técnica del Pipeline Industrial y Gemelo Digital 3D

Este documento detalla el diseño interno del sistema de ingeniería de datos, modelado físico-geométrico y *Business Intelligence* de caja blanca implementado en `etl_power_query/`, `core_vba/` y `reporting_python/`.

---

## 1. Visión General: Arquitectura Medallion Adaptada a Entorno Industrial

Ante la ausencia de APIs en el ERP productivo, el pipeline adopta una **arquitectura Medallion de 4 capas** ejecutada en modalidad *batch* diaria (ingesta + cálculo) y semanal (reporting ejecutivo):

1. **Capa Bronze (Ingesta Cruda Parametrizada):**
   - Centralizada en [00_parametros.pq](../etl_power_query/00_parametros.pq) mediante `pRutaBase` y `pFuenteTelemetria`.
   - Fuentes: planificación de reactor (`AGENDA.xlsx`), exportaciones diarias de corte (`ERP/`), exportaciones diarias de laminado (`ERP_LAMINADO/`), ensayos de laboratorio (`ENSAYOS.xlsx`), sensores de altura de salida (`Excel_Ho.xlsx`) y telemetría dimensional local + CSV (`Incidencias.xlsx`, `telemetria_dimensiones.csv`).
2. **Capa Silver (Staging, Normalización MDM y Fusión Dimensional):**
   - Scripts [01_staging_fabricaciones.pq](../etl_power_query/01_staging_fabricaciones.pq) a [11_audit_incidencias_prod.pq](../etl_power_query/11_audit_incidencias_prod.pq).
   - Estandarización de unidades a metros (corrección automática de capturas en mm/cm/dm), desdoblamiento de lotes a granularidad `DNI = NºFAB | BLOQUE`, agregación *Map-Reduce* de incidencias multi-día y consolidación de la matriz espacial 9×3 ([09_silver_matriz_dimensiones.pq](../etl_power_query/09_silver_matriz_dimensiones.pq)).
3. **Capa Gold (Procesamiento In-Memory, Gemelo 3D y Motor BI):**
   - Orquestada por [Mod01_Orquestador_Gemelo3D.bas](../core_vba/Mod01_Orquestador_Gemelo3D.bas) sobre la tabla maestra `PROD` (**125 columnas**, `A:DU`) con lectura/escritura vectorial en memoria RAM (`Variant` arrays) para minimizar I/O sobre la hoja.
   - Motor analítico [frmAnalisis_MotorBI.frm](../core_vba/frmAnalisis_MotorBI.frm) que materializa simultáneamente los cuadros ejecutivos (`ANALISIS`) y la auditoría unitaria de caja blanca (`DEBUG_ENGINE`, **36 columnas**).
4. **Capa Serving (Reporting Automatizado en Python):**
   - Pipeline desacoplado en `reporting_python/src/` que parsea `ANALISIS` + `PROD`, enriquece diagnósticos, genera renders 3D isométricos y gráficos XY en SVG puro y compila el PDF A4 horizontal mediante `Jinja2` + `WeasyPrint`.

---

## 2. Integración Numérica e Imputación Estadística (k-NN)

### 2.1 Volumen Bruto Real mediante Regla de Simpson 1/3 y Trapecio
La subrutina `CalcularVolumenBruto` en `Mod01_Orquestador_Gemelo3D.bas` calcula el volumen real de cada bloque a partir de la matriz dimensional de 9 anchos (3 estaciones longitudinales × 3 cotas verticales) y 3 alturas ($H_1, H_2, H_3$):

- **Área transversal de la estación $k \in \{1, 2, 3\}$** (`CalcularAreaSeccion`):

$$A_k = \frac{H_k}{4}\left(W_{\text{arr},k} + 2\,W_{\text{cen},k} + W_{\text{aba},k}\right)$$

- **Integración longitudinal (3 estaciones válidas — Regla de Simpson 1/3):**

$$V_b = \frac{L_{\text{real}}}{6}\left(A_1 + 4A_2 + A_3\right)$$

- **Integración longitudinal (2 estaciones válidas — Regla del Trapecio):**

$$V_b = L_{\text{real}} \cdot \frac{A_i + A_j}{2}$$

### 2.2 Auto-Sanación k-NN por Familia (`Densidad × Ancho`)
Se ejecuta un entrenamiento *in-memory* sobre el histórico limpio agrupando por clave compuesta `kFam = UCase(Densidad) & "|" & AnchoObjetivo`:

1. **Área transversal media (`CalcularVolumenBruto`, Fase 1):** Solo admite en el conjunto de entrenamiento bloques completos ($L \ge 42\text{ m}$) con las 3 estaciones completas y coherencia vertical (descarta erratas de captura donde alguna altura sea $< 45\%$ de $H_{\max}$). Si un bloque carece de telemetría suficiente, su volumen se estima en `AV` (`Vb_estimado`) como $\bar{A}_{\text{kFam}} \cdot L_{\text{real}}$.
2. **Densidad real y Dureza (`AnalizarDesviacionDensidad` y `AnalizarDesviacionDureza`):** Imputa valores ausentes en `AC` y `AD` mediante el promedio de su familia vecinal, marcando con tipografía azul cursiva los valores inferidos y reservando las alarmas rojas/azules en negrita exclusivamente para ensayos reales de laboratorio.
3. **Altura inicial de reactor $H_0$ (`IntegrarAlturaInicial`):** Imputación vecinal idéntica para la columna `AT` sobre la ventana de *Hot Data*.

---

## 3. Máquina de Estados Finita (FSM) de Derrames e *Index Mapping*

### 3.1 *Index Mapping* Cronológico (`ObtenerMapaPunteros`)
La ordenación natural por `(NºFAB, BLOQUE)` no siempre refleja el orden físico en el que los bloques salieron del reactor (por ejemplo, intercalaciones en "sándwich" durante cambios de tirada). `ObtenerMapaPunteros` construye un vector `mapa(1..N)` que recorre las filas en el orden cronológico real definido por la columna `BT` (`Orden`) sin alterar físicamente las referencias de la hoja.

### 3.2 Las 4 Cámaras de la FSM (`TestMaquinaEstadosDerrame`)
Al iterar siguiendo `mapa(k)`, la FSM reconcilia la longitud teórica planificada (`NºBLOQUES`) frente a la longitud real medida en corte (`AY`) gestionando 4 variables de estado:

| Cámara / Estado | Función en la reconciliación |
| :--- | :--- |
| **`reservaActual`** | Metros restantes del lote actual pendientes de asignar a bloques físicos. |
| **`debitoPendiente`** | Déficit arrastrado cuando un bloque anterior consumió más metros de su cuota nominal. |
| **`creditoHuerfano`** | Excedente residual al cierre de un lote que puede absorberse en el siguiente bloque si existe continuidad física sin parada forzada. |
| **`excedenteHeredado`** | Remanente transferido explícitamente en transiciones continuas antes de detectar el cierre absoluto del `DNI` (`dictUltimoK`). |

```mermaid
stateDiagram-v2
    [*] --> InitLote: Nuevo NºFAB en mapa(k)
    InitLote --> RegimenContinuo: Bloque intermedio
    RegimenContinuo --> RegimenContinuo: Consumo cuota + ajuste reservaActual
    RegimenContinuo --> ParadaForzada: Evento PARADA / FIN (5m)
    RegimenContinuo --> CierreDNI: k == dictUltimoK(NºFAB)
    ParadaForzada --> CierreDNI: Liquida reserva y corta herencia
    CierreDNI --> TransicionLote: Calcula creditoHuerfano / debitoPendiente
    TransicionLote --> InitLote: Siguiente NºFAB
```

---

## 4. Gemelo Digital 3D (`EjecutarGemeloDigital`)

El Gemelo Digital 3D se estructura en 4 fases secuenciales ejecutadas completamente en RAM:

### Fase 1: Ingesta ERP (`Fase1_MotorIngestaERP`)
Indexa en un diccionario hash por `DNI` todos los sub-bloques cortados en la hoja `ERP` (máquina, fecha, índice de sub-bloque, dimensiones, volumen facturado $V_f$, cliente y observaciones).

### Fase 2 y 3: Piloto `LINEA_LAMINADO_C` y Envolvente Física (`Fase2y3_MotorTriangulacion`)
- **Pre-pasada vectorial "Piloto Laminado":** Determina qué bloques pertenecen al flujo de laminado (`arrEsLaminado`), incluyendo la excepción puntual de formato estrecho (`LAM_160`, que marca el bloque como laminado sin enclavar el estado piloto para el bloque siguiente).
- **Cálculo de escudos de transición química (`CalcularCastigosQuimicos`):** Asigna zonas de amortiguación en metros al inicio/final del bloque ante saltos de color o de vacío ($\Delta V \in [0,50], (50,100], (100,200], >200$) y gestiona el espejo de protección en transiciones `CORTE <-> LAMINADO`.

### Fase 4: Auditoría Dual, Cinemática FIFO/LIFO y Clasificación Comercial (`Fase4_AuditoriaDual`)
1. **Inversión cinemática FIFO vs. LIFO:**
   - `LINEA_CORTE_A` corta en orden **FIFO** (sub-bloque 1 = cabeza del bloque continuo).
   - `LINEA_CORTE_B` corta en orden **LIFO** (sub-bloque 1 = cola del bloque continuo).
   - `AplicarDiccionarioLIFO` y `CirugiaTopologicaTrimLineaA` invierten y alinean las coordenadas físicas para que defectos, escudos de transición y saneados previos coincidan en el espacio 3D real, incluso en **bloques mixtos** cortados parcialmente en ambas máquinas.
2. **Rutas de auditoría:**
   - **Ruta 1 (Auditoría completa 3D — `Auditoria_Via1_JuezSupremo`):** Evalúa por sub-bloque el descuento de altura (`Desc_H`), degradación comercial (`Clientes`), ancho crítico (`W_Sub_Crítico`) y confluencias de riesgo.
   - **Ruta 2 (Corte parcial):** Registra métricas sin contaminar la muestra pura 3D (`Sub_Total = 0`).
   - **Ruta 3 (Carril exclusivo `LINEA_LAMINADO_C`):** Aplica balance volumétrico específico de rollos/láminas y bypass de alertas VIP de bloques.
3. **Filtro comercial jerárquico (`ClasificarCliente` + `ObtenerDiccionarioVIP`):**
   - **Whitelist VIP ($O(1)$):** `CLIENTE_VIP_001` a `CLIENTE_VIP_020` (cualquier sub-bloque en zona de transición enviado a estos clientes dispara alerta en `DT:DU`).
   - **Tier 1 (Incidencias estrictas):** Códigos de grieta/colapso (`ALGRIE`, `COLAPSO`, etc.).
   - **Tier 2 (Anomalías / Cambios):** Códigos de transición/color (con guardia anti-falso positivo).
   - **Tier 3 (Reaprovechamiento interno):** Códigos genéricos (`ALMACEN_INT`, `MAQ_INTERNA_01`, `MAQ_INTERNA_02`, `REPROCESO_A`, `SEGUNDA_CAL`, `LINEA_LAMINADO_C`).

---

## 5. Las 4 Capas del Motor BI (`frmAnalisis_MotorBI.frm`)

Para evitar acoplamiento de estado y respetar el límite de 64 KB por procedimiento de VBA, el motor de reporting analítico se divide en **4 capas modulares** con variables compartidas a nivel de módulo:

| Capa | Procedimiento | Responsabilidad |
| :--- | :--- | :--- |
| **Capa 1** | `btnGenerar_Click` | Ingesta vectorizada de `PROD`, `ERP`, `ERP_LAMINADO`, `STATIC` y `ENSAYOS`; cálculo de mermas en caliente vs. transformación en el periodo `[fIni, fFin]`; detección de excepciones de laboratorio, curado, estrechamiento y VIP; acumulación del linaje unitario en `colDebugRows`. |
| **Capa 2** | `ConstruirMatricesInforme` | Compila en arrays RAM las matrices de salida de los Bloques **A, B, C, C.4.1, C.4.2, D, D3, E, F, G y H** (incluyendo separación de muestras puras vs. mixtas para severidad 3D). |
| **Capa 3** | `RenderizarHojaAnalisis` | Vuelca por lotes (*batch array assignment*) todas las tablas y estilos en la hoja `ANALISIS`, manteniendo el contrato posicional exacto que consume `reporting_python/src/parser_excel.py`. |
| **Capa 4** | `RenderizarDebugEngine` | Genera la hoja `DEBUG_ENGINE` (36 columnas) con 4 bloques temáticos y una fila de sumatorios `=SUM(...)` para auditoría de caja blanca 100 % reconciliable con `ANALISIS`. |

---

## 6. Reglas de Auditoría de Tiempo de Curado (`AuditarTiempoCurado`)

Antes de pasar a corte o laminado, la espuma requiere estabilización térmica y química para evitar deformación permanente y desviaciones de dureza:

- **Espumas convencionales (`STD_*`):** Curado mínimo obligatorio de **48 horas ($\ge 2$ días calendario)** desde la fecha de fabricación (`PROD!A`) hasta la fecha mínima de corte en `ERP` o `ERP_LAMINADO`. Si $\Delta t < 2\text{ días}$ → `NO OK (< 48H)`.
- **Espumas viscoelásticas y HR (`VISCO_35`, `VISCO_44`, `VISCO_80`, `HR_35`):** Curado mínimo obligatorio de **72 horas ($\ge 3$ días calendario)**. Si $\Delta t < 3\text{ días}$ → `NO OK (< 72H)`.
- **Clasificación de alcance (`DS / Sub_Bloques_T`):** Evalúa únicamente el primer día de corte prematuro. Si los metros cortados ese día alcanzan $\ge 42\text{ m}$, $\ge 85\%$ del largo teórico `AE`, o igualan `AY` en colas de parada sin cortes en días posteriores, se etiqueta como **`COMPLETO`**; en caso contrario se listan los sub-bloques afectados (que la capa Python compacta automáticamente en rangos como `Bloques 2–5`).
- **Cruce multiriesgo en la capa Serving:** `reporting_python/src/analytics.py` cruza los lotes de `curado`, `laboratorio_detalle`, `estrechamientos` y `clientes_vip` por clave `NºFAB` / `DNI` para destacar visualmente incidencias compuestas (etiqueta `LAB` en curado y registro `riesgos_multiples_vip`).
