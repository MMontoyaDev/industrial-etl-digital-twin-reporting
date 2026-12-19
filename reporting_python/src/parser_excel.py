from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any

import openpyxl


# ---------------------------------------------------------------------------
# Utilidades de limpieza y parseo numérico (formato español / mixto)
# ---------------------------------------------------------------------------
def clean_str(val: Any) -> str:
    if val is None:
        return ""
    return str(val).strip()


def parse_float(val: Any) -> float | None:
    """Convierte textos como '1.290,8 kg', '14,29%', '203,7 m' o números a float."""
    if val is None:
        return None
    if isinstance(val, (int, float)):
        return float(val)

    s = str(val).strip()
    if not s or s == "-":
        return None

    m = re.search(r"-?\d[\d.,]*", s)
    if not m:
        return None

    num_str = m.group(0)
    if "," in num_str and "." in num_str:
        # El último separador indica el decimal
        if num_str.rfind(",") > num_str.rfind("."):
            num_str = num_str.replace(".", "").replace(",", ".")
        else:
            num_str = num_str.replace(",", "")
    elif "," in num_str:
        num_str = num_str.replace(",", ".")
    elif num_str.count(".") > 1:
        num_str = num_str.replace(".", "")

    try:
        return float(num_str)
    except ValueError:
        return None


def parse_int(val: Any) -> int:
    f = parse_float(val)
    return int(round(f)) if f is not None else 0


def parse_pct(val: Any) -> float | None:
    """Devuelve porcentaje en escala 0-100 (ej. '14,29%' -> 14.29; 0.1429 -> 14.29)."""
    if val is None:
        return None
    if isinstance(val, (int, float)):
        return round(float(val) * 100.0, 4) if abs(val) <= 1.5 else float(val)
    return parse_float(val)


def find_row_by_text(ws, col: int, prefix: str, start_row: int = 1) -> int | None:
    """Busca la primera fila en `col` cuyo texto comienza por `prefix` (case-insensitive)."""
    target = prefix.upper()
    for r in range(start_row, ws.max_row + 1):
        txt = clean_str(ws.cell(r, col).value).upper()
        if txt.startswith(target):
            return r
    return None


def read_dynamic_rows(
    ws,
    header_row: int,
    start_col: int,
    num_cols: int,
    stop_prefixes: tuple[str, ...] = ("MUESTRA EXCLUIDA", "TOTAL"),
) -> tuple[list[list[Any]], str]:
    """
    Lee filas de una tabla dinámica debajo de `header_row` hasta encontrar fila vacía
    o una fila pie que empiece por `stop_prefixes`.
    """
    rows: list[list[Any]] = []
    footer = ""
    r = header_row + 1
    while r <= ws.max_row:
        vals = [ws.cell(r, start_col + c).value for c in range(num_cols)]
        if all(clean_str(v) == "" for v in vals):
            break
        first_txt = clean_str(vals[0]).upper()
        if any(first_txt.startswith(p) for p in stop_prefixes):
            footer = clean_str(vals[0])
            break
        rows.append(vals)
        r += 1
    return rows, footer


def is_empty_placeholder(row_vals: list[Any]) -> bool:
    """Detecta las filas vacías tipo ['-', '-', ..., 'Sin anomalías...'] de frmAnalisis."""
    return clean_str(row_vals[0]) == "-" and clean_str(row_vals[1]) == "-"


# ---------------------------------------------------------------------------
# Parser principal de la hoja 'ANALISIS'
# ---------------------------------------------------------------------------
def parse_analisis_sheet(
    excel_path: str | Path, sheet_name: str = "ANALISIS"
) -> dict[str, Any]:
    wb = openpyxl.load_workbook(excel_path, data_only=True, read_only=False)
    real_sheet = next(
        (s for s in wb.sheetnames if s.strip().upper() == sheet_name.strip().upper()),
        None,
    )
    if real_sheet is None:
        raise ValueError(
            f"No existe la hoja '{sheet_name}' en {excel_path}. Hojas: {wb.sheetnames}"
        )
    ws = wb[real_sheet]

    data: dict[str, Any] = {}

    # 1. METADATOS Y BLOQUE A (CORTE / LAMINADO)
    titulo_a = clean_str(ws["B3"].value)
    fechas = re.findall(r"\d{2}/\d{2}/\d{4}", titulo_a)
    data["meta"] = {
        "archivo": Path(excel_path).name,
        "fecha_inicio": fechas[0] if len(fechas) >= 1 else "",
        "fecha_fin": fechas[1] if len(fechas) >= 2 else "",
        "titulo_origen": titulo_a,
    }

    data["resumen_corte"] = {
        "metros_totales": parse_float(ws["F5"].value) or 0.0,
        "vol_bruto": parse_float(ws["F6"].value) or 0.0,
        "vol_facturado": parse_float(ws["F7"].value) or 0.0,
        "merma_incidencias_m": parse_float(ws["F8"].value) or 0.0,
        "yield_vol_pct": parse_pct(ws["F9"].value) or 0.0,
        "tasa_incidencias_pct": parse_pct(ws["F10"].value) or 0.0,
    }

    # 2. BLOQUE B: BALANCE DE MERMAS (I4:Q7) Y CONSOLIDADO GLOBAL (L10:Q13)
    balance_rows = []
    for r in range(5, 8):
        balance_rows.append(
            {
                "seccion": clean_str(ws.cell(r, 9).value),
                "vol_bruto": parse_float(ws.cell(r, 10).value) or 0.0,
                "vol_facturado": parse_float(ws.cell(r, 11).value) or 0.0,
                "merma_vol": parse_float(ws.cell(r, 12).value) or 0.0,
                "merma_vol_pct": parse_pct(ws.cell(r, 13).value) or 0.0,
                "kg_brutos": parse_float(ws.cell(r, 14).value) or 0.0,
                "kg_facturados": parse_float(ws.cell(r, 15).value) or 0.0,
                "merma_kg": parse_float(ws.cell(r, 16).value) or 0.0,
                "merma_kg_pct": parse_pct(ws.cell(r, 17).value) or 0.0,
            }
        )
    data["balance_transformacion"] = balance_rows

    def _col_consolidado(col_idx: int) -> dict[str, float]:
        return {
            "vol_m3": parse_float(ws.cell(11, col_idx).value) or 0.0,
            "masa_kg": parse_float(ws.cell(12, col_idx).value) or 0.0,
            "impacto_kg_pct": parse_pct(ws.cell(13, col_idx).value) or 0.0,
        }

    data["consolidado_global"] = {
        "merma_corte_lam": _col_consolidado(13),  # Col M
        "merma_start_stop": _col_consolidado(14),  # Col N
        "merma_transiciones": _col_consolidado(15),  # Col O
        "total_merma_proceso": _col_consolidado(16),  # Col P
        "downgrade_clientes": _col_consolidado(17),  # Col Q
    }

    # 3. BLOQUE C: CALIDAD E INCIDENCIAS (SOLO CORTE / LAMINADO)
    r_c_glob = find_row_by_text(ws, 2, "ESTADO GLOBAL (PRODUCCIÓN")
    if r_c_glob:
        data["calidad_resumen"] = {
            "total_bloques": parse_int(ws.cell(r_c_glob + 2, 5).value),
            "bloques_no_ok": parse_int(ws.cell(r_c_glob + 3, 5).value),
            "bloques_no_ok_pct": parse_pct(ws.cell(r_c_glob + 3, 6).value) or 0.0,
            "metros_totales": parse_float(ws.cell(r_c_glob + 4, 5).value) or 0.0,
            "metros_no_ok": parse_float(ws.cell(r_c_glob + 5, 5).value) or 0.0,
            "metros_no_ok_pct": parse_pct(ws.cell(r_c_glob + 5, 6).value) or 0.0,
        }

    r_t2c = find_row_by_text(ws, 2, "2. DETALLE DE CAUSAS RAÍZ")
    causas_corte = []
    if r_t2c:
        for offset in range(2, 10):  # 8 causas
            rr = r_t2c + offset
            causas_corte.append(
                {
                    "causa": clean_str(ws.cell(rr, 2).value),
                    "freq": parse_int(ws.cell(rr, 3).value),
                    "freq_pct": parse_pct(ws.cell(rr, 4).value) or 0.0,
                    "mts_rep": parse_float(ws.cell(rr, 5).value) or 0.0,
                }
            )
    data["calidad_causas"] = causas_corte

    r_t3 = find_row_by_text(ws, 2, "LOCALIZACIÓN DEL DEFECTO")
    lados_corte = []
    if r_t3:
        for offset in range(2, 6):  # Izquierda, Derecha, Ambos Lados, No Localizada
            rr = r_t3 + offset
            lados_corte.append(
                {
                    "lado": clean_str(ws.cell(rr, 2).value),
                    "freq": parse_int(ws.cell(rr, 7).value),  # Col G
                    "freq_pct": parse_pct(ws.cell(rr, 8).value) or 0.0,  # Col H
                    "mts_rep": parse_float(ws.cell(rr, 9).value) or 0.0,  # Col I
                    "impacto_pct": parse_pct(ws.cell(rr, 10).value) or 0.0,  # Col J
                }
            )
    data["calidad_lados"] = lados_corte

    # C.4.1 y C.4.2 (Tablas dinámicas de severidad bajo fD3)
    r_c41 = find_row_by_text(ws, 2, "C.4.1.")
    sev_causas, sev_causas_footer = [], ""
    if r_c41:
        raw_c41, sev_causas_footer = read_dynamic_rows(
            ws, r_c41 + 1, 2, 5, stop_prefixes=("MUESTRA EXCLUIDA",)
        )
        for vals in raw_c41:
            if parse_int(vals[1]) > 0:
                sev_causas.append(
                    {
                        "causa": clean_str(vals[0]),
                        "n": parse_int(vals[1]),
                        "avg_mts_p": parse_float(vals[2]) or 0.0,
                        "avg_mts_cg": parse_float(vals[3]) or 0.0,
                        "sin_dano_pct": parse_pct(vals[4]) or 0.0,
                    }
                )
    data["severidad_causas"] = {"filas": sev_causas, "pie": sev_causas_footer}

    r_c42 = find_row_by_text(ws, 2, "C.4.2.")
    sev_lados, sev_lados_footer = [], ""
    if r_c42:
        raw_c42, sev_lados_footer = read_dynamic_rows(
            ws, r_c42 + 1, 2, 5, stop_prefixes=("MUESTRA EXCLUIDA",)
        )
        for vals in raw_c42:
            if parse_int(vals[1]) > 0:
                sev_lados.append(
                    {
                        "lado": clean_str(vals[0]),
                        "n": parse_int(vals[1]),
                        "avg_mts_p": parse_float(vals[2]) or 0.0,
                        "avg_mts_cg": parse_float(vals[3]) or 0.0,
                        "sin_dano_pct": parse_pct(vals[4]) or 0.0,
                    }
                )
    data["severidad_lados"] = {"filas": sev_lados, "pie": sev_lados_footer}

    # 4. BLOQUE D: PLANIFICACIÓN, PEAJES START/STOP Y TRANSICIONES (CORTE)
    r_d_res = find_row_by_text(ws, 2, "RESUMEN DE EVENTOS (PRODUCCIÓN")
    if r_d_res:
        data["planificacion_resumen"] = {
            "total_bloques": parse_int(ws.cell(r_d_res + 2, 5).value),
            "regimen_n": parse_int(ws.cell(r_d_res + 3, 5).value),
            "regimen_pct": parse_pct(ws.cell(r_d_res + 3, 6).value) or 0.0,
            "start_stop_n": parse_int(ws.cell(r_d_res + 4, 5).value),
            "start_stop_pct": parse_pct(ws.cell(r_d_res + 4, 6).value) or 0.0,
            "transiciones_n": parse_int(ws.cell(r_d_res + 5, 5).value),
            "transiciones_pct": parse_pct(ws.cell(r_d_res + 5, 6).value) or 0.0,
        }

    r_d1c = find_row_by_text(ws, 2, "2. DETALLE DE PEAJES OPERATIVOS")
    start_stop_rows = []
    if r_d1c:
        for offset in range(2, 7):  # 4 eventos + TOTAL OPERATIVO
            rr = r_d1c + offset
            freq = parse_int(ws.cell(rr, 3).value)
            kg = parse_float(ws.cell(rr, 8).value) or 0.0
            kg_ev = parse_float(ws.cell(rr, 10).value)
            if kg_ev is None and freq > 0:
                kg_ev = round(kg / freq, 1)
            start_stop_rows.append(
                {
                    "evento": clean_str(ws.cell(rr, 2).value),
                    "freq": freq,
                    "mts_reales": parse_float(ws.cell(rr, 6).value) or 0.0,
                    "vol_bruto": parse_float(ws.cell(rr, 7).value) or 0.0,
                    "masa_kg": kg,
                    "impacto_kg_pct": parse_pct(ws.cell(rr, 9).value) or 0.0,
                    "kg_por_evento": kg_ev,
                    "es_total": offset == 6,
                }
            )
    data["peajes_start_stop"] = start_stop_rows

    r_d2c = find_row_by_text(ws, 2, "2. DETALLE DE PENALIZACIONES DE PLANIFICACIÓN")
    trans_tipos = []
    trans_totales = {}
    if r_d2c:
        for offset in range(2, 7):  # 5 tipos de transición
            rr = r_d2c + offset
            trans_tipos.append(
                {
                    "tipo": clean_str(ws.cell(rr, 2).value),
                    "freq": parse_int(ws.cell(rr, 3).value),
                    "freq_sobre_bloques_pct": parse_pct(ws.cell(rr, 4).value) or 0.0,
                }
            )
        rr_tot = r_d2c + 8
        trans_totales = {
            "freq_total": parse_int(ws.cell(rr_tot, 3).value),
            "mts_reales": parse_float(ws.cell(rr_tot, 6).value) or 0.0,
            "vol_bruto": parse_float(ws.cell(rr_tot, 7).value) or 0.0,
            "masa_kg": parse_float(ws.cell(rr_tot, 8).value) or 0.0,
            "impacto_kg_pct": parse_pct(ws.cell(rr_tot, 9).value) or 0.0,
        }
    data["transiciones"] = {"tipos": trans_tipos, "totales": trans_totales}

    # 5. BLOQUE D3: CONTROL PREDICTIVO DE PRIMEROS BLOQUES (ESTRECHAMIENTOS)
    r_d3 = find_row_by_text(ws, 2, "CONTROL PREDICTIVO DE PRIMEROS BLOQUES")
    estrechamientos = []
    if r_d3:
        raw_d3, _ = read_dynamic_rows(ws, r_d3 + 1, 2, 7, stop_prefixes=("C.4.1.",))
        for vals in raw_d3:
            if not is_empty_placeholder(vals):
                estrechamientos.append(
                    {
                        "fecha_fab": clean_str(vals[0]),
                        "dni": clean_str(vals[1]),
                        "formula": clean_str(vals[2]),
                        "ancho_obj": clean_str(vals[3]),
                        "seccion": clean_str(vals[4]),
                        "alerta": clean_str(vals[5]),
                        "estado_corte": clean_str(vals[6]),
                    }
                )
    data["estrechamientos"] = estrechamientos

    # 6. BLOQUE E: LABORATORIO (COLUMNA N = 14)
    r_e_res = find_row_by_text(ws, 14, "RESUMEN DE CUMPLIMIENTO FÍSICO")
    if r_e_res:
        data["laboratorio_resumen"] = {
            "lotes_ensayados": parse_int(ws.cell(r_e_res + 2, 15).value),
            "lotes_conformes": parse_int(ws.cell(r_e_res + 3, 15).value),
            "lotes_conformes_pct": parse_pct(ws.cell(r_e_res + 3, 16).value) or 0.0,
            "lotes_fallo_dens": parse_int(ws.cell(r_e_res + 4, 15).value),
            "lotes_fallo_dens_pct": parse_pct(ws.cell(r_e_res + 4, 16).value) or 0.0,
            "lotes_fallo_dur": parse_int(ws.cell(r_e_res + 5, 15).value),
            "lotes_fallo_dur_pct": parse_pct(ws.cell(r_e_res + 5, 16).value) or 0.0,
        }

    r_e_det = find_row_by_text(ws, 14, "DETALLE DE LOTES FUERA DE ESPECIFICACIÓN")
    lab_detalle = []
    if r_e_det:
        raw_e, _ = read_dynamic_rows(
            ws, r_e_det + 1, 14, 7, stop_prefixes=("BLOQUE G",)
        )
        for vals in raw_e:
            if not is_empty_placeholder(vals):
                ref_str = clean_str(vals[4])
                obj_dur, tol_dur = None, None
                if "/" in ref_str:
                    parts_ref = ref_str.split("/")
                    obj_dur = parse_float(parts_ref[0])
                    tol_dur = parse_float(parts_ref[1])

                res_poro = clean_str(vals[5])
                resil, poro = None, None
                if "/" in res_poro:
                    parts_rp = res_poro.split("/")
                    resil = parse_float(parts_rp[0])
                    poro = parse_float(parts_rp[1])

                lab_detalle.append(
                    {
                        "n_fab": clean_str(vals[0]),
                        "formula": clean_str(vals[1]),
                        "dens_media": parse_float(vals[2]),
                        "dureza_media": parse_float(vals[3]),
                        "obj_dureza": obj_dur,
                        "tol_dureza": tol_dur,
                        "resiliencia": resil,
                        "poro": poro,
                        "diagnostico_raw": clean_str(vals[6]),
                    }
                )
    data["laboratorio_detalle"] = lab_detalle

    # 7. BLOQUE G: TIEMPOS DE CURADO (COLUMNA N = 14)
    r_g = find_row_by_text(ws, 14, "BLOQUES CON INCUMPLIMIENTO DE CURADO")
    curado = []
    if r_g:
        raw_g, _ = read_dynamic_rows(ws, r_g + 1, 14, 6, stop_prefixes=("BLOQUE ",))
        for vals in raw_g:
            if not is_empty_placeholder(vals):
                curado.append(
                    {
                        "fecha_fab": clean_str(vals[0]),
                        "dni": clean_str(vals[1]),
                        "formula": clean_str(vals[2]),
                        "ancho_obj": clean_str(vals[3]),
                        "dias_curado": parse_int(vals[4]),
                        "alcance_raw": clean_str(vals[5]),
                    }
                )
    data["curado"] = curado

    # Lookup auxiliar de Ancho Objetivo desde hoja PROD (Cols B, D, G) para Clientes VIP
    prod_sheet = next((s for s in wb.sheetnames if s.strip().upper() == "PROD"), None)
    ancho_by_dni: dict[str, str] = {}
    if prod_sheet is not None:
        ws_prod = wb[prod_sheet]
        for r_p in range(5, ws_prod.max_row + 1):
            nf = clean_str(ws_prod.cell(r_p, 2).value)
            blq = clean_str(ws_prod.cell(r_p, 4).value)
            if nf and blq:
                w_val = parse_float(ws_prod.cell(r_p, 7).value)
                if w_val and w_val > 0:
                    ancho_by_dni[f"{nf}|{blq}"] = (
                        f"{w_val:.2f}".replace(".", ",") + " m"
                    )

    # 8. BLOQUE H: CLIENTES VIP EN TRANSICIÓN (COLUMNA V = 22)
    r_h = find_row_by_text(
        ws, 22, "SUB-BLOQUES EN ZONA DE CAMBIO ENVIADOS A CLIENTES VIP"
    )
    vip = []
    if r_h:
        raw_h, _ = read_dynamic_rows(ws, r_h + 1, 22, 6, stop_prefixes=("BLOQUE ",))
        for vals in raw_h:
            if not is_empty_placeholder(vals):
                dni_str = clean_str(vals[1])
                dni_key = "|".join(p.strip() for p in dni_str.split("|"))
                vip.append(
                    {
                        "fecha_fab": clean_str(vals[0]),
                        "dni": dni_str,
                        "formula": clean_str(vals[2]),
                        "ancho_obj": ancho_by_dni.get(dni_key, "-"),
                        "evento_raw": clean_str(vals[3]),
                        "subs_raw": clean_str(vals[4]),
                        "clientes": clean_str(vals[5]),
                    }
                )
    data["clientes_vip"] = vip

    wb.close()
    return data


# ---------------------------------------------------------------------------
# Prueba rápida por terminal: python src/parser_excel.py
# ---------------------------------------------------------------------------
if __name__ == "__main__":
    root_dir = Path(__file__).resolve().parent.parent
    input_dir = root_dir / "input"
    archivos = sorted(
        p for p in input_dir.glob("*.xls*") if not p.name.startswith("~$")
    )
    if not archivos:
        raise SystemExit(
            "Genera o copia primero un archivo .xlsx/.xlsm en 'reporting_python/input/'."
        )

    resultado = parse_analisis_sheet(archivos[0])
    print(f"\nArchivo leído: {archivos[0].name}")
    print(
        f"Periodo: {resultado['meta']['fecha_inicio']} -> {resultado['meta']['fecha_fin']}"
    )
    print(
        "Consolidado Global (kg):",
        {k: v["masa_kg"] for k, v in resultado["consolidado_global"].items()},
    )
    print(
        "Causas activas:",
        [c["causa"] for c in resultado["calidad_causas"] if c["freq"] > 0],
    )
    print("Severidad C.4.1:", len(resultado["severidad_causas"]["filas"]), "filas")
    print("Severidad C.4.2:", len(resultado["severidad_lados"]["filas"]), "filas")
    print("Start/Stop filas:", len(resultado["peajes_start_stop"]))
    print("Transiciones kg:", resultado["transiciones"]["totales"].get("masa_kg"))
    print("Laboratorio excepciones:", len(resultado["laboratorio_detalle"]))
    print("Curado alertas:", len(resultado["curado"]))
    print("Estrechamientos:", len(resultado["estrechamientos"]))
    print("Clientes VIP:", len(resultado["clientes_vip"]))

    out_dir = root_dir / "output"
    out_dir.mkdir(parents=True, exist_ok=True)
    out_json = out_dir / "debug_parsed.json"
    out_json.write_text(
        json.dumps(resultado, indent=2, ensure_ascii=False), encoding="utf-8"
    )
    print(f"\nVolcado completo guardado en: {out_json}")
