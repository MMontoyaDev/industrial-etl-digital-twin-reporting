"""Generador reproducible de datos sintéticos (100 % ficticios) para el pipeline de reporting.

Construye `reporting_python/input/demo_produccion_sintetica.xlsx` con las hojas
`ANALISIS` y `PROD` respetando las coordenadas y cabeceras exactas que consume
`reporting_python/src/parser_excel.py`.
"""
from __future__ import annotations

import argparse
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

DEFAULT_OUTPUT = (
    Path(__file__).resolve().parent.parent / "input" / "demo_produccion_sintetica.xlsx"
)


def _style_header_range(ws, min_row: int, min_col: int, max_col: int) -> None:
    fill = PatternFill(start_color="1E3A5F", end_color="1E3A5F", fill_type="solid")
    font = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")
    for c in range(min_col, max_col + 1):
        cell = ws.cell(min_row, c)
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(horizontal="center", vertical="center")


def _write_table(
    ws, start_row: int, start_col: int, headers: list[str], rows: list[list]
) -> int:
    for idx, h in enumerate(headers):
        ws.cell(start_row, start_col + idx, h)
    _style_header_range(ws, start_row, start_col, start_col + len(headers) - 1)

    thin = Side(border_style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    r = start_row + 1
    for row_vals in rows:
        for idx, val in enumerate(row_vals):
            cell = ws.cell(r, start_col + idx, val)
            cell.border = border
        r += 1
    return r - 1


def build_mock_excel(output_path: Path = DEFAULT_OUTPUT) -> Path:
    wb = openpyxl.Workbook()

    # =========================================================================
    # HOJA 1: ANALISIS (Coordenadas exactas del motor frmAnalisis_MotorBI)
    # =========================================================================
    ws = wb.active
    ws.title = "ANALISIS"

    title_font = Font(name="Segoe UI", size=12, bold=True, color="1E3A5F")
    sec_font = Font(name="Segoe UI", size=10, bold=True, color="0F172A")

    # --- BLOQUE A: EXECUTIVE SUMMARY (B3:F11) ---
    ws["B3"] = "BLOQUE A: EXECUTIVE SUMMARY (CROSS-FLOW PERIODO: 06/04/2026 - 10/04/2026)"
    ws["B3"].font = title_font
    _write_table(
        ws,
        4,
        2,
        [
            "INDICADOR CLAVE (KPI)",
            "PRODUCCIÓN (ESPUMACIÓN)",
            "UNIDAD",
            "BASE",
            "CORTE / LAMINADO (REAL)",
        ],
        [
            ["Metros Lineales Procesados", "1.960,0 m", "m", "Periodo", "1.842,5 m"],
            ["Volumen Bruto Integrado (3D)", "4.380,2 m³", "m³", "Simpson 1/3", "4.128,4 m³"],
            ["Volumen Facturado Neto (ERP)", "-", "m³", "ERP", "3.694,9 m³"],
            ["Metros con Incidencias Reportadas", "134,0 m", "m", "Calidad", "118,5 m"],
            ["Rendimiento Volumétrico (Yield)", "-", "%", "Vf / Vb", "89,50%"],
            ["Tasa Metros Sin Incidencias", "93,16%", "%", "Calidad", "93,57%"],
            ["Masa Inyectada / Transformada", "124.850,0 kg", "kg", "Densidad Real", "118.420,0 kg"],
        ],
    )

    # --- BLOQUE B: BALANCE DE MERMAS (I3:Q7) ---
    ws["I3"] = "BLOQUE B: BALANCE DE MERMAS (TRANSFORMACIÓN)"
    ws["I3"].font = title_font
    _write_table(
        ws,
        4,
        9,
        [
            "SECCIÓN",
            "VOL. BRUTO (m³)",
            "VOL. FACTURADO (m³)",
            "MERMA VOL (m³)",
            "% MERMA VOL",
            "KG BRUTOS",
            "KG FACTURADOS",
            "MERMA KG",
            "% MERMA KG",
        ],
        [
            [
                "Corte (ERP)",
                "3.140,8",
                "2.826,7",
                "314,1",
                "10,00%",
                "91.840,0",
                "82.288,6",
                "9.551,4",
                "10,40%",
            ],
            [
                "Laminado (LINEA_LAMINADO_C)",
                "987,6",
                "868,2",
                "119,4",
                "12,09%",
                "26.580,0",
                "23.363,8",
                "3.216,2",
                "12,10%",
            ],
            [
                "TOTAL TRANSFORMACIÓN",
                "4.128,4",
                "3.694,9",
                "433,5",
                "10,50%",
                "118.420,0",
                "105.652,4",
                "12.767,6",
                "10,78%",
            ],
        ],
    )

    # --- BLOQUE B2: CONSOLIDADO GLOBAL DE MERMAS (L9:Q13) ---
    ws["L9"] = "CONSOLIDADO GLOBAL DE MERMAS Y DEGRADACIÓN (IMPACTO PLANTA)"
    ws["L9"].font = title_font
    _write_table(
        ws,
        10,
        12,
        [
            "DIMENSIÓN",
            "SANEADO / CORTE",
            "START / STOP",
            "TRANSICIONES",
            "TOTAL MERMA PROCESO",
            "DOWNGRADE CLIENTES",
        ],
        [
            ["Volumen (m³)", "433,5", "41,2", "68,4", "543,1", "96,8"],
            ["Masa (kg)", "12.767,6", "1.198,4", "2.046,8", "16.012,8", "2.894,5"],
            ["% Impacto Kg", "10,78%", "1,01%", "1,73%", "13,52%", "2,44%"],
        ],
    )

    # --- BLOQUE C: CALIDAD E INCIDENCIAS (B13...) ---
    ws["B13"] = "BLOQUE C: INFORME DE CALIDAD Y PROCESO"
    ws["B13"].font = title_font

    ws["B15"] = "ESTADO GLOBAL (PRODUCCIÓN VS CORTE/LAMINADO)"
    ws["B15"].font = sec_font
    _write_table(
        ws,
        16,
        2,
        ["MÉTRICA", "PRODUCCIÓN", "% PROD", "CORTE / LAMINADO", "% CORTE"],
        [
            ["Total Bloques Auditados (DNIs)", 48, "100,00%", 45, "100,00%"],
            ["Bloques con Incidencias (NO OK)", 13, "27,08%", 11, "24,44%"],
            ["Total Metros Lineales", "1.960,0 m", "100,00%", "1.842,5 m", "100,00%"],
            ["Metros con Incidencias (NO OK)", "134,0 m", "6,84%", "118,5 m", "6,43%"],
        ],
    )

    ws["B37"] = "2. DETALLE DE CAUSAS RAÍZ Y MERMA ESPACIAL (CORTE / LAMINADO - AUDITADO)"
    ws["B37"].font = sec_font
    _write_table(
        ws,
        38,
        2,
        [
            "CAUSA RAÍZ (TIPO)",
            "FREQ",
            "% FREQ",
            "MTS REPORTADOS",
            "MTS REALES (ERP)",
            "VOL. REAL (m³)",
            "KG REALES",
            "% IMPACTO VOL",
        ],
        [
            ["1. Chimeneas", 2, "14,29%", "14,5 m", "-", "-", "-", "-"],
            ["2. Cold Flow", 1, "7,14%", "8,0 m", "-", "-", "-", "-"],
            ["3. Color", 2, "14,29%", "16,0 m", "-", "-", "-", "-"],
            ["4. Explosión", 4, "28,57%", "42,5 m", "-", "-", "-", "-"],
            ["5. Crecimiento", 1, "7,14%", "7,5 m", "-", "-", "-", "-"],
            ["6. Bolsillo", 0, "0,00%", "0,0 m", "-", "-", "-", "-"],
            ["7. RS", 3, "21,43%", "24,0 m", "-", "-", "-", "-"],
            ["8. Weak Foam", 1, "7,14%", "6,0 m", "-", "-", "-", "-"],
            ["Merma Descuento Altura", "-", "-", "-", "22,4 m", "38,2 m³", "1.112,0 kg", "0,93%"],
            ["Degradación Clientes", "-", "-", "-", "44,0 m", "96,8 m³", "2.894,5 kg", "2,34%"],
            ["Ancho Crítico (Global)", "-", "-", "-", "12,8 m", "19,6 m³", "574,2 kg", "0,47%"],
            ["TOTALES", 14, "100,00%", "118,5 m", "79,2 m", "154,6 m³", "4.580,7 kg", "3,74%"],
        ],
    )

    ws["B52"] = "LOCALIZACIÓN DEL DEFECTO (PRODUCCIÓN VS CORTE/LAMINADO)"
    ws["B52"].font = sec_font
    _write_table(
        ws,
        53,
        2,
        [
            "ZONA (LADO)",
            "FREQ PROD",
            "% FREQ PROD",
            "MTS PROD",
            "% IMPACTO PROD",
            "FREQ CORTE",
            "% FREQ CORTE",
            "MTS CORTE",
            "% IMPACTO CORTE",
        ],
        [
            ["Izquierda", 7, "43,75%", "58,0 m", "2,96%", 6, "42,86%", "52,5 m", "2,85%"],
            ["Derecha", 5, "31,25%", "42,0 m", "2,14%", 4, "28,57%", "34,0 m", "1,85%"],
            ["Ambos Lados", 3, "18,75%", "26,0 m", "1,33%", 3, "21,43%", "24,5 m", "1,33%"],
            ["No Localizada", 1, "6,25%", "8,0 m", "0,41%", 1, "7,14%", "7,5 m", "0,41%"],
            ["TOTALES", 16, "100,00%", "134,0 m", "6,84%", 14, "100,00%", "118,5 m", "6,43%"],
        ],
    )

    # --- BLOQUE D: PLANIFICACIÓN Y PEAJES OPERATIVOS ---
    ws["B61"] = "BLOQUE D: PLANIFICACIÓN Y PEAJES OPERATIVOS"
    ws["B61"].font = title_font

    ws["B63"] = "RESUMEN DE EVENTOS (PRODUCCIÓN VS CORTE/LAMINADO)"
    ws["B63"].font = sec_font
    _write_table(
        ws,
        64,
        2,
        ["EVENTO / ESTADO DE TIRADA", "PRODUCCIÓN", "% PROD", "CORTE / LAMINADO", "% CORTE"],
        [
            ["Total Eventos / Bloques (DNIs)", 48, "100,00%", 45, "100,00%"],
            ["Bloques en Régimen (Sin Peaje)", 27, "56,25%", 25, "55,56%"],
            ["Eventos Start / Stop", 9, "18,75%", 8, "17,78%"],
            ["Eventos Transiciones (Cambios)", 15, "31,25%", 14, "31,11%"],
        ],
    )

    ws["B78"] = "2. DETALLE DE PEAJES OPERATIVOS - START / STOP (CORTE / LAMINADO - AUDITADO)"
    ws["B78"].font = sec_font
    _write_table(
        ws,
        79,
        2,
        [
            "TIPO DE EVENTO",
            "FREQ",
            "% FREQ",
            "MTS TEÓRICOS",
            "MTS REALES (ERP/3D)",
            "VOLUMEN BRUTO (m³)",
            "KG (DO/DP)",
            "% IMPACTO KG",
            "Ø KG / EVENTO",
        ],
        [
            ["Arranque Convencional", 3, "6,67%", "15,0 m", "13,8 m", "14,2 m³", "368,5 kg", "0,31%", "122,8 kg"],
            ["Arranque Viscoelástica", 1, "2,22%", "3,0 m", "2,9 m", "3,1 m³", "134,2 kg", "0,11%", "134,2 kg"],
            ["Finalización Convencional", 3, "6,67%", "15,0 m", "16,4 m", "17,5 m³", "454,1 kg", "0,38%", "151,4 kg"],
            ["Finalización Viscoelástica", 1, "2,22%", "5,0 m", "5,4 m", "6,4 m³", "241,6 kg", "0,20%", "241,6 kg"],
            ["TOTAL OPERATIVO", 8, "17,78%", "38,0 m", "38,5 m", "41,2 m³", "1.198,4 kg", "1,01%", "149,8 kg"],
        ],
    )

    ws["B96"] = "2. DETALLE DE PENALIZACIONES DE PLANIFICACIÓN - TRANSICIONES (CORTE / LAMINADO - AUDITADO)"
    ws["B96"].font = sec_font
    _write_table(
        ws,
        97,
        2,
        [
            "TIPO DE TRANSICIÓN",
            "FREQ",
            "% FREQ",
            "MTS TEÓRICOS",
            "MTS REALES 3D (CP)",
            "VOL. BRUTO 3D (CQ)",
            "KG 3D (DN)",
            "% IMPACTO KG",
        ],
        [
            ["Color", 4, "8,89%", "12,0 m", "-", "-", "-", "-"],
            ["Vacío [0, 50]", 6, "13,33%", "18,0 m", "-", "-", "-", "-"],
            ["Vacío [50, 100]", 3, "6,67%", "15,0 m", "-", "-", "-", "-"],
            ["Vacío [100, 200]", 1, "2,22%", "7,0 m", "-", "-", "-", "-"],
            ["Vacío > 200", 0, "0,00%", "0,0 m", "-", "-", "-", "-"],
            ["Impacto Real (Gemelo 3D)", "-", "-", "-", "56,2 m", "68,4 m³", "2.046,8 kg", "1,73%"],
            ["TOTALES", 14, "31,11%", "52,0 m", "56,2 m", "68,4 m³", "2.046,8 kg", "1,73%"],
        ],
    )

    # --- BLOQUE D3: CONTROL PREDICTIVO DE PRIMEROS BLOQUES ---
    ws["B106"] = "CONTROL PREDICTIVO DE PRIMEROS BLOQUES (ARRANQUE DÍA - POSIBLE ESTRECHAMIENTO)"
    ws["B106"].font = sec_font
    _write_table(
        ws,
        107,
        2,
        [
            "FECHA FAB.",
            "DNI (FAB | BLQ)",
            "FÓRMULA",
            "ANCHO OBJ.",
            "SECCIÓN",
            "ALERTA PREDICTIVA",
            "AUDITORÍA DE ANCHO EN CORTE",
        ],
        [
            ["06/04/2026", "900101 | 1", "STD_28", "2,05 m", "LINEA_CORTE_A", "ARRANQUE DÍA", "Descuento Ancho (-4,2 cm)"],
            ["07/04/2026", "900107 | 1", "HR_35", "2,10 m", "LINEA_CORTE_B / LINEA_CORTE_B", "ARRANQUE DÍA", "Corte OK"],
            ["08/04/2026", "900113 | 1", "VISCO_44", "2,00 m", "LINEA_CORTE_A / LINEA_CORTE_B", "ARRANQUE DÍA", "Corte OK"],
            ["10/04/2026", "900122 | 1", "STD_23", "2,20 m", "LINEA_CORTE_A", "ARRANQUE DÍA", "Pendiente de corte"],
        ],
    )

    # --- BLOQUE C.4.1: SEVERIDAD POR CAUSA ---
    ws["B114"] = "C.4.1. SEVERIDAD REAL POR CAUSA RAÍZ (MUESTRA PURA - CORTE AUDITADO 3D)"
    ws["B114"].font = sec_font
    last_c41 = _write_table(
        ws,
        115,
        2,
        [
            "CAUSA RAÍZ (MUESTRA PURA)",
            "DNIs PUROS (n)",
            "Ø MTS REP. (P)",
            "Ø MTS CORTE (CG)",
            "% SIN DAÑO (CF VACÍO)",
        ],
        [
            ["1. Chimeneas", 2, "7,3 m", "4,8 m", "0,00%"],
            ["3. Color", 2, "8,0 m", "3,2 m", "50,00%"],
            ["4. Explosión", 3, "10,6 m", "8,9 m", "0,00%"],
            ["7. RS", 2, "8,0 m", "5,4 m", "0,00%"],
        ],
    )
    ws.cell(
        last_c41 + 1,
        2,
        "Muestra excluida -> Mixtos (>1 causa): 2 DNIs | LINEA_LAMINADO_C / Corte parcial no auditable 3D: 1 DNIs",
    )

    # --- BLOQUE C.4.2: SEVERIDAD POR LADO ---
    r_c42 = last_c41 + 4
    ws.cell(
        r_c42,
        2,
        "C.4.2. SEVERIDAD REAL POR LOCALIZACIÓN (MUESTRA PURA - CORTE AUDITADO 3D)",
    ).font = sec_font
    last_c42 = _write_table(
        ws,
        r_c42 + 1,
        2,
        [
            "LOCALIZACIÓN (MUESTRA PURA)",
            "DNIs PUROS (n)",
            "Ø MTS REP. (P)",
            "Ø MTS CORTE (CG)",
            "% SIN DAÑO (CF VACÍO)",
        ],
        [
            ["Izquierda", 5, "8,8 m", "7,4 m", "0,00%"],
            ["Derecha", 3, "8,5 m", "4,2 m", "33,33%"],
            ["Ambos Lados", 2, "8,2 m", "6,1 m", "0,00%"],
        ],
    )
    ws.cell(
        last_c42 + 1,
        2,
        "Muestra excluida -> Mixtos (>1 lado): 1 DNIs | LINEA_LAMINADO_C / Parcial: 1 DNIs",
    )

    # --- BLOQUE E: LABORATORIO (Columna N = 14) ---
    ws["N22"] = "BLOQUE E: AUDITORÍA FÍSICO-FINANCIERA (LABORATORIO)"
    ws["N22"].font = title_font

    ws["N24"] = "RESUMEN DE CUMPLIMIENTO FÍSICO Y FINANCIERO (POR LOTE)"
    ws["N24"].font = sec_font
    _write_table(
        ws,
        25,
        14,
        ["CONCEPTO (ENSAYOS REALES DE LOTE)", "LOTES (Nº FAB)", "% SOBRE AUDITADOS"],
        [
            ["Total Lotes Ensayados en Laboratorio", 25, "100,00%"],
            ["Lotes Conformes (100% en Rango Financiero)", 20, "80,00%"],
            ["Lotes con Sobrecoste de Densidad (Media o >= 2 Zonas)", 3, "12,00%"],
            ["Lotes con Desviación de Dureza (Media fuera de tolerancia)", 3, "12,00%"],
        ],
    )

    ws["N31"] = "DETALLE DE LOTES FUERA DE ESPECIFICACIÓN (DENSIDAD / DUREZA)"
    ws["N31"].font = sec_font
    last_e2 = _write_table(
        ws,
        32,
        14,
        [
            "Nº FAB (LOTE)",
            "FÓRMULA (COL E)",
            "DENS. MEDIA (AC)",
            "DUREZA MEDIA (AD)",
            "OBJ. DUREZA / TOL.",
            "RESIL. / PORO (CA/CB)",
            "DIAGNÓSTICO ZONAL (BU:BZ)",
        ],
        [
            ["900104", "STD_28", "28,45", "3,92", "4,10 / ±0,35 kPa", "42,5 / 118,0", "Dens. Alta: Top(28,50)/Mid(28,42)"],
            ["900109", "HR_35", "35,20", "4,95", "4,20 / ±0,40 kPa", "54,0 / 95,5", "Dens. Alta: Mid(35,30)/Bot(35,25) | Dureza Alta"],
            ["900114", "VISCO_44", "43,40", "1,48", "2,10 / ±0,35 kPa", "14,2 / 64,0", "Dureza Baja: Top(1,42)/Mid(1,50)"],
            ["900119", "STD_20", "20,18", "3,45", "3,30 / ±0,35 kPa", "39,0 / 132,0", "Dens. Alta: Top(20,25)/Bot(20,15)"],
            ["900123", "VISCO_35", "34,35", "2,72", "2,15 / ±0,30 kPa", "16,8 / 72,5", "Dureza Alta: Mid(2,78)/Bot(2,70)"],
        ],
    )

    # --- BLOQUE G: TIEMPOS DE CURADO (Columna N = 14) ---
    r_g = last_e2 + 3
    ws.cell(r_g, 14, "BLOQUE G: AUDITORÍA DE TIEMPOS DE CURADO (CORTE PREMATURO)").font = title_font
    ws.cell(r_g + 2, 14, "BLOQUES CON INCUMPLIMIENTO DE CURADO (6 DNIs)").font = sec_font
    _write_table(
        ws,
        r_g + 3,
        14,
        [
            "FECHA FAB.",
            "DNI (FAB | BLQ)",
            "FÓRMULA",
            "ANCHO OBJ.",
            "CURADO (DÍAS)",
            "ALCANCE PRIMER CORTE",
        ],
        [
            ["06/04/2026", "900103 | 2", "STD_28", "2,05 m", 1, "COMPLETO"],
            ["07/04/2026", "900109 | 1", "HR_35", "2,10 m", 2, "5/4/3/2"],
            ["08/04/2026", "900114 | 1", "VISCO_44", "2,00 m", 2, "COMPLETO"],
            ["08/04/2026", "900116 | 2", "STD_23", "2,20 m", 1, "1/2/3"],
            ["09/04/2026", "900120 | 1", "VISCO_35", "2,00 m", 2, "COMPLETO"],
            ["09/04/2026", "900124 | 1", "STD_28", "2,05 m", 1, "7/8"],
        ],
    )

    # --- BLOQUE H: CLIENTES VIP EN TRANSICIÓN (Columna V = 22) ---
    ws["V22"] = "BLOQUE H: MONITORIZACIÓN COMERCIAL (CLIENTES VIP EN TRANSICIÓN)"
    ws["V22"].font = title_font
    ws["V24"] = "SUB-BLOQUES EN ZONA DE CAMBIO ENVIADOS A CLIENTES VIP (7 DNIs)"
    ws["V24"].font = sec_font
    _write_table(
        ws,
        25,
        22,
        [
            "FECHA FAB.",
            "DNI (FAB | BLQ)",
            "FÓRMULA",
            "EVENTO / CAMBIO",
            "SUBS VIP EN CAMBIO (DT)",
            "CLIENTES VIP IMPLICADOS (DU)",
        ],
        [
            ["06/04/2026", "900102 | 1", "STD_28", "CAMBIO VACÍO [0, 50]", "1/2", "CLIENTE_VIP_001"],
            ["06/04/2026", "900105 | 2", "STD_23", "CAMBIO COLOR", "10/9/8", "CLIENTE_VIP_002 / CLIENTE_VIP_003"],
            ["07/04/2026", "900109 | 1", "HR_35", "CAMBIO VACÍO [50, 100]", "1/2/3", "CLIENTE_VIP_004"],
            ["08/04/2026", "900112 | 2", "VISCO_44", "CAMBIO VACÍO [0, 50]", "1", "CLIENTE_VIP_001"],
            ["08/04/2026", "900117 | 1", "STD_28", "CAMBIO COLOR", "6/5", "CLIENTE_VIP_005"],
            ["09/04/2026", "900121 | 2", "VISCO_35", "CAMBIO VACÍO [100, 200]", "1/2", "CLIENTE_VIP_006"],
            ["10/04/2026", "900125 | 1", "STD_20", "CAMBIO VACÍO [0, 50]", "4/3/2", "CLIENTE_VIP_002"],
        ],
    )

    # =========================================================================
    # HOJA 2: PROD (Subconjunto estructurado para lookup de Ancho Objetivo)
    # =========================================================================
    ws_prod = wb.create_sheet("PROD")
    prod_headers = [
        "FECHA", "NºFAB.", "NºBLOQUES", "BLOQUE", "DENSIDAD", "COLOR", "ANCHO", "VACIO"
    ]
    for col_i, h in enumerate(prod_headers, 1):
        ws_prod.cell(4, col_i, h)
    _style_header_range(ws_prod, 4, 1, len(prod_headers))

    # Lotes sintéticos 900101 a 900125 (100 % ficticios)
    catalogo_prod = [
        ("06/04/2026", 900101, 2, 1, "STD_28", "BLANCO", 2.05, 120),
        ("06/04/2026", 900102, 2, 1, "STD_28", "BLANCO", 2.05, 140),
        ("06/04/2026", 900103, 2, 2, "STD_28", "BLANCO", 2.05, 140),
        ("06/04/2026", 900104, 2, 1, "STD_28", "AZUL", 2.10, 150),
        ("06/04/2026", 900105, 2, 2, "STD_23", "BLANCO", 2.15, 180),
        ("07/04/2026", 900106, 2, 1, "STD_23", "VERDE", 2.15, 180),
        ("07/04/2026", 900107, 2, 1, "HR_35", "BLANCO", 2.10, 90),
        ("07/04/2026", 900108, 2, 1, "HR_35", "BLANCO", 2.10, 90),
        ("07/04/2026", 900109, 2, 1, "HR_35", "GRIS", 2.10, 145),
        ("07/04/2026", 900110, 2, 1, "STD_20", "BLANCO", 2.20, 210),
        ("08/04/2026", 900111, 2, 1, "STD_20", "BLANCO", 2.20, 210),
        ("08/04/2026", 900112, 2, 2, "VISCO_44", "BLANCO", 2.00, 60),
        ("08/04/2026", 900113, 2, 1, "VISCO_44", "BLANCO", 2.00, 60),
        ("08/04/2026", 900114, 2, 1, "VISCO_44", "AZUL", 2.00, 75),
        ("08/04/2026", 900115, 2, 1, "STD_15", "BLANCO", 2.20, 260),
        ("08/04/2026", 900116, 2, 2, "STD_23", "BLANCO", 2.20, 190),
        ("08/04/2026", 900117, 2, 1, "STD_28", "AMARILLO", 2.05, 130),
        ("09/04/2026", 900118, 2, 1, "STD_28", "BLANCO", 2.05, 130),
        ("09/04/2026", 900119, 2, 1, "STD_20", "VERDE", 2.20, 215),
        ("09/04/2026", 900120, 2, 1, "VISCO_35", "BLANCO", 2.00, 80),
        ("09/04/2026", 900121, 2, 2, "VISCO_35", "AZUL", 2.00, 195),
        ("10/04/2026", 900122, 2, 1, "STD_23", "BLANCO", 2.20, 175),
        ("10/04/2026", 900123, 2, 1, "VISCO_35", "BLANCO", 2.00, 85),
        ("10/04/2026", 900124, 2, 1, "STD_28", "BLANCO", 2.05, 125),
        ("10/04/2026", 900125, 2, 1, "STD_20", "BLANCO", 2.15, 200),
    ]

    for row_idx, rec in enumerate(catalogo_prod, start=5):
        for col_idx, val in enumerate(rec, start=1):
            ws_prod.cell(row_idx, col_idx, val)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    return output_path


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Genera un libro Excel sintético reproducible para el pipeline de reporting."
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=DEFAULT_OUTPUT,
        help=f"Ruta de salida del .xlsx (por defecto: {DEFAULT_OUTPUT})",
    )
    args = parser.parse_args()
    out = build_mock_excel(args.output)
    print(f"Excel sintético generado correctamente en: {out}")


if __name__ == "__main__":
    main()
