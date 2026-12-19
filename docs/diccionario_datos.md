# Diccionario de Datos — Capa Gold (`PROD`) y Observabilidad (`DEBUG_ENGINE`)

Este documento describe el esquema completo y anonimizado de las dos tablas centrales de la capa Gold:

1. **Hoja `PROD` (125 columnas, `A:DU`):** Tabla de hechos principal a granularidad **`DNI = NºFAB | BLOQUE`**.
2. **Hoja `DEBUG_ENGINE` (36 columnas, `A:AJ`):** Sábana de auditoría de **Caja Blanca** generada por `frmAnalisis_MotorBI.frm` para reconciliar cada KPI agregado con el registro unitario de bloque.

---

## 1. Esquema de la Tabla Maestra `PROD` (125 Columnas · `A:DU`)

### 1.1 Identificación de Producción y Receta (`A:H` · 8 cols)

| # | Col | Campo | Tipo / Unidad | Descripción y Origen |
| :-: | :-: | :--- | :--- | :--- |
| 1 | `A` | `FECHA` | Fecha | Fecha de espumación en `REACTOR` (`01_staging_fabricaciones.pq`). |
| 2 | `B` | `NºFAB.` | Entero | Número de lote de fabricación (parte 1 del `DNI`). |
| 3 | `C` | `NºBLOQUES` | Decimal | Número teórico total de bloques planificados para el lote. |
| 4 | `D` | `BLOQUE` | Entero | Índice ordinal del bloque dentro del lote (parte 2 del `DNI`). |
| 5 | `E` | `DENSIDAD` | Texto | Código de fórmula del catálogo (`STD_15`, `STD_28`, `HR_35`, `VISCO_44`, etc.). |
| 6 | `F` | `COLOR` | Texto | Color de formulación (normalizado vía `NormalizarColorContextual`). |
| 7 | `G` | `ANCHO` | Decimal (m) | Ancho objetivo planificado (normalizado a metros). |
| 8 | `H` | `VACIO` | Entero | Nivel de vacío operativo del reactor. |

### 1.2 Deltas de Transición Química y Dimensional (`I:L` · 4 cols)

| # | Col | Campo | Tipo / Unidad | Descripción y Origen |
| :-: | :-: | :--- | :--- | :--- |
| 9 | `I` | `Delta Densidad` | Texto / Num | Variación de fórmula respecto al bloque cronológicamente anterior (`CalcularDeltasOptimizado`). |
| 10 | `J` | `Delta Vacío` | Numérico | Salto absoluto de vacío $\Delta V$ respecto al bloque anterior (dispara escudos de transición). |
| 11 | `K` | `Delta Color` | Texto | Indicador de cambio de pigmentación entre bloques consecutivos. |
| 12 | `L` | `Delta Ancho` | Decimal (m) | Cambio de ancho nominal respecto al bloque precedente. |

### 1.3 Registro de Incidencias de Calidad (`M:P` · 4 cols)

| # | Col | Campo | Tipo / Unidad | Descripción y Origen |
| :-: | :-: | :--- | :--- | :--- |
| 13 | `M` | `GRIETAS` | Texto (`SI`/`NO`) | Bandera de presencia de defectos (registrada vía `frmIncidencias.frm`). |
| 14 | `N` | `TIPO` | Texto (`1..8`) | Código(s) de causa raíz empaquetados por `" / "` (`1. Chimeneas` a `8. Weak Foam`). |
| 15 | `O` | `LADO` | Texto | Localización lateral (`IZQUIERDA`, `DERECHA`, `AMBOS`, `NO LOC.`). |
| 16 | `P` | `LONG.` | Texto (m) | Longitud(es) afectada(s) reportadas en metros, empaquetadas por `" / "`. |

### 1.4 KPIs Acumulados de Producción, Desperdicios y Cambios (`Q:AB` · 12 cols)

| # | Col | Campo | Tipo / Unidad | Descripción y Origen |
| :-: | :-: | :--- | :--- | :--- |
| 17 | `Q` | `DENS.` | Decimal (m) | Metros acumulados por familia de densidad (`CalcularMetricasAcumuladas`). |
| 18 | `R` | `% DENS.` | Porcentaje | Peso porcentual de la familia sobre la producción acumulada. |
| 19 | `S` | `PROD. DIARIA` | Decimal (m) | Metros totales producidos en la jornada (`CalcularTotalesPorDia`). |
| 20 | `T` | `% DIARIO` | Porcentaje | Participación diaria respecto a la ventana operativa. |
| 21 | `U` | `DESPERDICIO` | Decimal (m) | Metros teóricos de merma por evento operativo (`CalcularEcosistemaDesperdicios`). |
| 22 | `V` | `TIPOS` | Texto | Etiqueta de evento operativo (`ARRANQUE`, `FINALIZACION`, `PARADA`, `CAMBIO`, etc.). |
| 23 | `W` | `SIMULT.` | Texto | Indicador de simultaneidad de cambios químicos/color en la misma frontera. |
| 24 | `X` | `PARADAS` | Decimal (m) | Penalización por parada forzada de reactor (`5 m`, gestionada en `frmParadas.frm`). |
| 25 | `Y` | `DESP. DIARIO` | Decimal (m) | Acumulado diario de desperdicio teórico por arranque/parada. |
| 26 | `Z` | `% DESP. DIARIO` | Porcentaje | Porcentaje de desperdicio teórico sobre producción diaria. |
| 27 | `AA` | `CAMB. DIARIO` | Decimal (m) | Metros diarios penalizados por transiciones químicas. |
| 28 | `AB` | `% CAMB. DIARIO` | Porcentaje | Porcentaje diario de merma por transiciones. |

### 1.5 Promedios de Laboratorio, FSM y Auditoría Bidireccional (`AC:AG` · 5 cols)

| # | Col | Campo | Tipo / Unidad | Descripción y Origen |
| :-: | :-: | :--- | :--- | :--- |
| 29 | `AC` | `DENSIDAD PROM.` | Decimal (kg/m³) | Densidad media real de ensayo (o imputada por k-NN en azul cursiva). |
| 30 | `AD` | `HARDNESS PROM.` | Decimal (kPa) | Dureza media real de ensayo (o imputada por k-NN en azul cursiva). |
| 31 | `AE` | `Teórico` | Texto / Decimal (m) | Longitud teórica reconciliada por la FSM de 4 cámaras (`TestMaquinaEstadosDerrame`). |
| 32 | `AF` | `AUDIT_CORTE` | Texto | Incidencia empaquetada procedente de corte (`10_audit_incidencias_corte.pq`). |
| 33 | `AG` | `AUDIT_PROD` | Texto | Incidencia empaquetada procedente de reactor (`11_audit_incidencias_prod.pq`). |

### 1.6 Matriz Espacial 9×3 y Geometría Integrada de Bloque (`AH:BC` · 22 cols)

| # | Col | Campo | Tipo / Unidad | Descripción y Origen |
| :-: | :-: | :--- | :--- | :--- |
| 34–36 | `AH:AJ` | `INI_ARR`, `MIT_ARR`, `FIN_ARR` | Decimal (m) | Ancho medido en cota superior (Inicio, Mitad, Fin) — `09_silver_matriz_dimensiones.pq`. |
| 37–39 | `AK:AM` | `INI_CEN`, `MIT_CEN`, `FIN_CEN` | Decimal (m) | Ancho medido en cota central (Inicio, Mitad, Fin). |
| 40–42 | `AN:AP` | `INI_ABA`, `MIT_ABA`, `FIN_ABA` | Decimal (m) | Ancho medido en cota inferior (Inicio, Mitad, Fin). |
| 43–45 | `AQ:AS` | `H1`, `H2`, `H3` | Decimal (m) | Alturas medidas en las 3 estaciones longitudinales (Inicio, Mitad, Fin). |
| 46 | `AT` | `Ho` | Decimal (m) | Altura inicial medida a la salida del reactor (`06_staging_alturas_reactor.pq` + k-NN). |
| 47 | `AU` | `Vb_Bloque` | Decimal (m³) | Volumen bruto exacto integrado mediante Simpson 1/3 o Trapecio (`CalcularVolumenBruto`). |
| 48 | `AV` | `Vb_estimado` | Decimal (m³) | Volumen bruto inferido por área transversal k-NN cuando faltan estaciones. |
| 49 | `AW` | `Ancho_Bloque` | Decimal (m) | Ancho facturado consolidado del bloque en `ERP`. |
| 50 | `AX` | `H_Bloque` | Decimal (m) | Altura media facturada en `ERP`. |
| 51 | `AY` | `Largo_Bloque` | Decimal (m) | Longitud total cortada del bloque en `ERP` (`IntegrarDatosERP`). |
| 52 | `AZ` | `Vf_Bloque` | Decimal (m³) | Volumen neto facturado total en `ERP`. |
| 53 | `BA` | `Posicion_Descuento` | Texto | Posición longitudinal de estrechamiento detectado (`AuditarMatrizAnchos`). |
| 54 | `BB` | `Ancho_Descuento` | Decimal (m) | Descuento de ancho efectivo respecto al objetivo nominal. |
| 55 | `BC` | `Margen_Ancho` | Decimal (m) | Holgura lateral mínima disponible para recorte limpio. |

### 1.7 Flujo de Laminado (`LINEA_LAMINADO_C`) (`BD:BL` · 9 cols)

| # | Col | Campo | Tipo / Unidad | Descripción y Origen |
| :-: | :-: | :--- | :--- | :--- |
| 56 | `BD` | `Ancho_Laminado` | Decimal (m) | Ancho del bloque procesado en `ERP_LAMINADO` (`IntegrarDatosERPLaminado`). |
| 57 | `BE` | `L_Laminado` | Decimal (m) | Longitud de bloque consumida en `LINEA_LAMINADO_C`. |
| 58 | `BF` | `H_Bruto` | Decimal (m) | Altura bruta del bloque antes de laminar. |
| 59 | `BG` | `H_ERP` | Decimal (m) | Altura neta declarada en `ERP_LAMINADO`. |
| 60 | `BH` | `Vb_Laminado` | Decimal (m³) | Volumen bruto integrado correspondiente a la sección de laminado. |
| 61 | `BI` | `Vf_Laminado` | Decimal (m³) | Volumen de entrada pre-laminado reportado por ERP. |
| 62 | `BJ` | `Vlam_Laminado` | Decimal (m³) | Volumen neto facturado en rollos/láminas (`Vf_lámina`). |
| 63 | `BK` | `H_laminas` | Decimal (m) | Suma de espesores efectivos de láminas obtenidas. |
| 64 | `BL` | `Waste_al_laminar` | Decimal (m³) | Merma específica de proceso en laminado. |

### 1.8 Trazabilidad Operativa, WIP y Ensayos Zonales (`BM:CD` · 18 cols)

| # | Col | Campo | Tipo / Unidad | Descripción y Origen |
| :-: | :-: | :--- | :--- | :--- |
| 65 | `BM` | `Sección` | Texto | Línea(s) de procesado (`LINEA_CORTE_A`, `LINEA_CORTE_B`, `LINEA_LAMINADO_C`). |
| 66 | `BN` | `Fecha_Corte/Laminado` | Texto / Fecha | Traza cronológica de fechas de corte o laminado. |
| 67–70 | `BO:BR` | `Densidad_mixta`, `Color_mixto`, `Long_mixto`, `Sub_mixtos` | Texto / Dec | Registro de sub-bloques reclasificados con distinta receta/color en corte. |
| 71 | `BS` | `M_pendientes` | Decimal (m) | Metros en curso (*Work In Progress*) aún pendientes de corte (`CalcularMetrosPendientes`). |
| 72 | `BT` | `Orden` | Numérico | Secuencia cronológica real de salida de reactor (clave de `ObtenerMapaPunteros`). |
| 73–75 | `BU:BW` | `D_Top`, `D_Mid`, `D_Bot` | Decimal (kg/m³) | Densidad medida por estrato en laboratorio (`IntegrarAnalisisLaboratorio`). |
| 76–78 | `BX:BZ` | `H_Top`, `H_Mid`, `H_Bot` | Decimal (kPa) | Dureza medida por estrato (Superior, Núcleo, Inferior). |
| 79–80 | `CA:CB` | `Resiliencia`, `Porosidad` | Decimal | Resiliencia y permeabilidad/porosidad del lote. |
| 81–82 | `CC:CD` | `Posición`, `Gravedad` | Texto | Coordenada espacial traducida (LIFO → física) y gravedad del defecto (`InyectarMetadatosCalidad`). |

### 1.9 Salida del Gemelo Digital 3D (`CE:DF` · 28 cols)

| # | Col | Campo | Tipo / Unidad | Descripción y Origen |
| :-: | :-: | :--- | :--- | :--- |
| 83 | `CE` | `W_REACTOR` | Decimal (m) | Ancho real de salida de reactor (`ANCHO_MAQ`). |
| 84–85 | `CF:CG` | `Sub_Bloques`, `L_Sub` | Texto / Dec (m) | Sub-bloques con incidencia confirmada 3D y longitud real afectada en corte. |
| 86–87 | `CH:CI` | `Desc_H`, `VH` | Texto / Dec (m³) | Sub-bloques y volumen perdidos por descuento de altura (`Auditoria_Via1_JuezSupremo`). |
| 88–89 | `CJ:CK` | `Clientes`, `VClientes` | Texto / Dec (m³) | Sub-bloques y volumen degradados hacia máquinas internas (*Downgrade*). |
| 90–91 | `CL:CM` | `W_Sub_Crítico`, `VW_Crítico` | Texto / Dec (m³) | Sub-bloques y volumen con ancho crítico por debajo de tolerancia. |
| 92 | `CN` | `Confluencia` | Texto | Etiqueta de superposición de múltiples modos de fallo sobre el mismo sub-bloque. |
| 93–95 | `CO:CQ` | `Cambio_Sub`, `L_Cambios`, `VCambios` | Texto / m / m³ | Sub-bloques, metros y volumen imputados a escudos de transición química. |
| 96–98 | `CR:CT` | `Maq._Sub`, `L_Maq.`, `VMaq.` | Texto / m / m³ | Sub-bloques, metros y volumen desviados a máquinas internas (Tier 3). |
| 99–102 | `CU:CX` | `L_H`, `L_Clientes`, `L_WSano`, `L_WNoSano` | Decimal (m) | Desglose lineal en metros de altura, degradación y ancho (sano / no sano). |
| 103 | `CY` | `Sub_Total` | Entero | Total de sub-bloques auditables del `DNI` (`0` indica Ruta 2 parcial no auditable 3D). |
| 104–106 | `CZ:DB` | `Sub_O`, `L_O`, `V_O` | Texto / m / m³ | Peaje real 3D de **Arranque** (sub-bloques, metros y volumen bruto). |
| 107–109 | `DC:DE` | `Sub_Final`, `L_Final`, `V_Final` | Texto / m / m³ | Peaje real 3D de **Finalización / Cola** (sub-bloques, metros y volumen bruto). |

### 1.10 Balance Másico, Curado y Alertas VIP (`DF:DU` · 16 cols)

| # | Col | Campo | Tipo / Unidad | Descripción y Origen |
| :-: | :-: | :--- | :--- | :--- |
| 110–112 | `DF:DH` | `KGb_ERP`, `KGb.est_ERP`, `KGf_ERP` | Decimal (kg) | Masa bruta real, estimada y facturada en Corte (`CalcularMasasKG`). |
| 113–114 | `DI:DJ` | `KGb_Laminado`, `KGf_Laminado` | Decimal (kg) | Masa bruta y facturada en `LINEA_LAMINADO_C`. |
| 115–117 | `DK:DM` | `KG_H`, `KG_CL`, `KG_Crít.` | Decimal (kg) | Masa perdida por altura, degradación comercial y ancho crítico. |
| 118–120 | `DN:DP` | `KG_Cambios`, `KG_0`, `KG_Final` | Decimal (kg) | Masa penalizada por transiciones, arranques y finalizaciones. |
| 121–123 | `DQ:DS` | `T_Días`, `Estado_T`, `Sub_Bloques_T` | Int / Texto | Días de curado, estado (`OK`, `NO OK (< 48H/72H)`, `EN STOCK`) y alcance (`COMPLETO` o sub-bloques) — `AuditarTiempoCurado`. |
| 124–125 | `DT:DU` | `Sub_VIP`, `Clientes_Cambios` | Texto | Sub-bloques en zona de transición enviados a clientes VIP y lista de clientes afectados. |

---

## 2. Esquema de la Hoja de Caja Blanca `DEBUG_ENGINE` (36 Columnas · `A:AJ`)

Cada fila de `DEBUG_ENGINE` corresponde a un `DNI` activo en la ventana analizada `[fIni, fFin]`. La fila inferior añade fórmulas nativas `=SUM(...)` sobre las 21 columnas cuantitativas para verificación inmediata contra `ANALISIS`.

### Bloque 1: Identificación y Elección de Metros Lineales (`A:J` · 10 cols)

| # | Col | Cabecera Exacta | Descripción / Linaje |
| :-: | :-: | :--- | :--- |
| 1 | `A` | `DNI [PROD!B\|D]` | Clave primaria del bloque auditado. |
| 2 | `B` | `Fecha Fab. [PROD!A]` | Fecha de espumación en formato texto seguro (`@`). |
| 3 | `C` | `Fórmula [PROD!E+F]` | Combinación `DENSIDAD + COLOR`. |
| 4 | `D` | `¿Es Prod?` | Bandera (`SI`/`NO`) de pertenencia al periodo por fecha de producción. |
| 5 | `E` | `¿Es Corte?` | Bandera (`SI`/`NO`) de pertenencia al periodo por fecha de corte/laminado. |
| 6 | `F` | `L_Teórico [PROD!AE] (m)` | Longitud reconciliada por la FSM de derrames. |
| 7 | `G` | `L_Corte [PROD!AY] (m)` | Longitud real total cortada en `ERP`. |
| 8 | `H` | `L_Laminado [PROD!BE] (m)` | Longitud real total procesada en `ERP_LAMINADO`. |
| 9 | `I` | `blockL Imputado Prod (m)` | Longitud seleccionada definitivamente para el cálculo en caliente. |
| 10 | `J` | `Regla Elección blockL` | Traza explícita de la regla aplicada (ej. *Bloque Laminado (>=85% AE)* vs. *Parcial (<85% AE)*). |

### Bloque 2: Volumen y Masa en Caliente — Producción (`K:Q` · 7 cols)

| # | Col | Cabecera Exacta | Descripción / Linaje |
| :-: | :-: | :--- | :--- |
| 11 | `K` | `Ancho Reactor [PROD!CE ó G] (m)` | Ancho aplicado en salida de reactor. |
| 12 | `L` | `Columna Ancho Usada` | Origen exacto del ancho (`CE` medido vs. `G` teórico). |
| 13 | `M` | `Alto H0 [PROD!AT] (m)` | Altura inicial de reactor (real o imputada por k-NN). |
| 14 | `N` | `V. Bruto Caliente (=I*K*M) (m³)` | Volumen bruto inyectado en reactor. |
| 15 | `O` | `Densidad Aplicada (kg/m³)` | Densidad usada para conversión volumétrica → másica. |
| 16 | `P` | `Regla / Origen Densidad` | Linaje de la densidad (`AC` laboratorio, k-NN vecinal o nominal de fórmula). |
| 17 | `Q` | `Kg Inyectados (=N*O) (kg)` | Masa total inyectada en caliente. |

### Bloque 3: Transformación Real en Periodo (`R:AB` · 11 cols)

| # | Col | Cabecera Exacta | Descripción / Linaje |
| :-: | :-: | :--- | :--- |
| 18 | `R` | `Origen Transformación` | Canal procesado (`CORTE [ERP]`, `LAMINADO [ERP_LAMINADO]` o `MIXTO`). |
| 19 | `S` | `V. Bruto Base DNI [AU/AV ó BI/BH] (m³)` | Volumen bruto total del bloque completo. |
| 20 | `T` | `pLen Base DNI [AY->BE->AE] (m)` | Longitud base del bloque completo para prorrateo temporal. |
| 21 | `U` | `Mts Cortados Periodo [ERP!G + LINEA_LAMINADO_C!M] (m)` | Metros efectivamente transformados dentro de `[fIni, fFin]`. |
| 22 | `V` | `Ratio Escalado (=U/T ó FacLaminado)` | Factor proporcional de imputación al periodo (soporta cortes en varios días). |
| 23 | `W` | `V. Bruto Transf. (=S*V) (m³)` | Volumen bruto asignado al periodo. |
| 24 | `X` | `V. Facturado Transf. [ERP!L + LINEA_LAMINADO_C!L] (m³)` | Volumen facturado real del periodo. |
| 25 | `Y` | `Merma Vol. (=W-X) (m³)` | Pérdida volumétrica neta en transformación. |
| 26 | `Z` | `Kg Brutos Transf. (=W*O) (kg)` | Masa bruta transformada en el periodo. |
| 27 | `AA` | `Kg Facturados Transf. (=X*O) (kg)` | Masa neta facturada en el periodo. |
| 28 | `AB` | `Merma Kg (=Z-AA) (kg)` | Merma másica neta (cuadra con Bloque B de `ANALISIS`). |

### Bloque 4: Peajes Operativos, Transiciones y Calidad 3D (`AC:AJ` · 8 cols)

| # | Col | Cabecera Exacta | Descripción / Linaje |
| :-: | :-: | :--- | :--- |
| 29 | `AC` | `Evento [PROD!V]` | Clasificación operativa de tirada (`ARRANQUE`, `FINALIZACION`, `CAMBIO`, etc.). |
| 30 | `AD` | `Mts S/S Teóricos (5m Conv / 3m Visco)` | Penalización teórica de arranque/parada según familia. |
| 31 | `AE` | `Mts S/S 3D [PROD!DA+DD] (m)` | Metros reales Start/Stop auditados por el Gemelo 3D. |
| 32 | `AF` | `Vol S/S 3D [PROD!DB+DE] (m³)` | Volumen real Start/Stop auditado 3D. |
| 33 | `AG` | `Kg S/S 3D [PROD!DO+DP] (kg)` | Masa real Start/Stop auditada 3D. |
| 34 | `AH` | `Vol Transición 3D [PROD!CQ] (m³)` | Volumen de zona de transición química auditado 3D. |
| 35 | `AI` | `Mts Incid. Reportados [PROD!P] (m)` | Longitud de incidencias declarada en registro de calidad. |
| 36 | `AJ` | `Vol Incid. 3D [PROD!CI+CK+CM] (m³)` | Volumen agregado de merma por altura, degradación y ancho crítico. |
