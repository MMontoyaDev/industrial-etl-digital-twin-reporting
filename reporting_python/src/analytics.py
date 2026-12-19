from __future__ import annotations

import re
from typing import Any

from src.svg_charts import (
    svg_block_cambios,
    svg_block_defecto_caverna,
    svg_block_defecto_grieta,
    svg_block_saneado,
    svg_block_start_stop,
    svg_block_total_proceso,
    svg_bread_slice,
    svg_stacked_bar_100,
    svg_xy_bar_chart,
)


# ---------------------------------------------------------------------------
# Formateo numérico español (miles con punto, decimales con coma)
# ---------------------------------------------------------------------------
def fmt_es(val: float | int | None, decimals: int = 1, suffix: str = "") -> str:
    if val is None:
        return "-"
    if decimals == 0:
        s = f"{int(round(val)):,}".replace(",", ".")
    else:
        s = (
            f"{float(val):,.{decimals}f}".replace(",", "X")
            .replace(".", ",")
            .replace("X", ".")
        )
    return f"{s}{suffix}"


def compact_sub_blocks(
    raw: str,
    include_count: bool = False,
    unit_singular: str = "Sub",
    unit_plural: str = "Subs",
) -> str:
    """Convierte '5/4/3/2' -> 'Bloques 2–5' (o 'Subs 2–5') y mantiene 'COMPLETO'."""
    s = (raw or "").strip()
    if not s or s == "-":
        return "-"
    if s.upper() == "COMPLETO":
        return "COMPLETO"

    nums = sorted({int(x) for x in re.findall(r"\d+", s)})
    if not nums:
        return s

    ranges: list[str] = []
    start = prev = nums[0]
    for n in nums[1:]:
        if n == prev + 1:
            prev = n
        else:
            ranges.append(f"{start}" if start == prev else f"{start}–{prev}")
            start = prev = n
    ranges.append(f"{start}" if start == prev else f"{start}–{prev}")

    prefix = unit_singular if len(nums) == 1 else unit_plural
    base = f"{prefix} {', '.join(ranges)}"
    return f"{base} ({len(nums)})" if include_count else base


def dedup_seccion(raw: str) -> str:
    """Convierte 'LINEA_CORTE_B / LINEA_CORTE_B' -> 'LINEA_CORTE_B' manteniendo 'LINEA_CORTE_A / LINEA_CORTE_B'."""
    s = (raw or "").strip()
    if not s:
        return "-"
    parts = [p.strip() for p in s.split("/") if p.strip()]
    seen: list[str] = []
    for p in parts:
        if p not in seen:
            seen.append(p)
    return " / ".join(seen) if seen else s


# ---------------------------------------------------------------------------
# Enriquecimiento analítico completo
# ---------------------------------------------------------------------------
def build_report_context(raw: dict[str, Any]) -> dict[str, Any]:
    ctx: dict[str, Any] = {"meta": raw["meta"]}

    # =========================================================================
    # PÁGINA 1: RESUMEN EJECUTIVO, CONSOLIDADO GLOBAL Y BALANCE DE MERMAS
    # =========================================================================
    rc = raw["resumen_corte"]
    ctx["kpis_portada"] = {
        "metros_totales": fmt_es(rc["metros_totales"], 1, " m"),
        "vol_bruto": fmt_es(rc["vol_bruto"], 1, " m³"),
        "vol_facturado": fmt_es(rc["vol_facturado"], 1, " m³"),
        "yield_vol": fmt_es(rc["yield_vol_pct"], 2, "%"),
        "tasa_incidencias": fmt_es(rc["tasa_incidencias_pct"], 2, "%"),
    }

    cg = raw["consolidado_global"]
    ctx["merma_proceso_cards"] = [
        {
            "key": "corte_lam",
            "titulo": "SANEADO / INCIDENCIAS",
            "subtitulo": "Recorte 3 caras y saneado",
            "masa": fmt_es(cg["merma_corte_lam"]["masa_kg"], 1, " kg"),
            "pct": fmt_es(cg["merma_corte_lam"]["impacto_kg_pct"], 2, "%"),
            "svg": svg_block_saneado(),
            "destacado": False,
        },
        {
            "key": "start_stop",
            "titulo": "ARRANQUE / FINALIZACIÓN",
            "subtitulo": "Arranques y colas",
            "masa": fmt_es(cg["merma_start_stop"]["masa_kg"], 1, " kg"),
            "pct": fmt_es(cg["merma_start_stop"]["impacto_kg_pct"], 2, "%"),
            "svg": svg_block_start_stop(),
            "destacado": False,
        },
        {
            "key": "transiciones",
            "titulo": "CAMBIOS",
            "subtitulo": "Cambios de fórmula / vacío / color",
            "masa": fmt_es(cg["merma_transiciones"]["masa_kg"], 1, " kg"),
            "pct": fmt_es(cg["merma_transiciones"]["impacto_kg_pct"], 2, "%"),
            "svg": svg_block_cambios(),
            "destacado": False,
        },
        {
            "key": "total_proceso",
            "titulo": "MERMA TOTAL DEL PROCESO",
            "subtitulo": "Pérdida de espuma acumulada",
            "masa": fmt_es(cg["total_merma_proceso"]["masa_kg"], 1, " kg"),
            "pct": fmt_es(cg["total_merma_proceso"]["impacto_kg_pct"], 2, "%"),
            "svg": svg_block_total_proceso(),
            "destacado": True,
        },
    ]

    ctx["downgrade_card"] = {
        "titulo": "BLOQUES CON INCIDENCIAS REAPROVECHADOS",
        "subtitulo": "Bloques destinados a máquinas internas",
        "masa": fmt_es(cg["downgrade_clientes"]["masa_kg"], 1, " kg"),
        "pct": fmt_es(cg["downgrade_clientes"]["impacto_kg_pct"], 2, "%"),
        "svg_grieta": svg_block_defecto_grieta(),
        "svg_caverna": svg_block_defecto_caverna(),
    }

    bal_rows = []
    by_sec = {}
    for row in raw["balance_transformacion"]:
        sec_clean = (
            row["seccion"]
            .replace("Corte (ERP)", "BLOQUES")
            .replace("Laminado (LINEA_LAMINADO_C)", "ROLLOS")
            .replace("Laminado (ERP_LAMINADO)", "ROLLOS")
        )
        item = {
            "seccion": sec_clean,
            "es_total": "TOT" in row["seccion"].upper(),
            "vol_bruto": fmt_es(row["vol_bruto"], 1),
            "vol_facturado": fmt_es(row["vol_facturado"], 1),
            "merma_vol": fmt_es(row["merma_vol"], 1),
            "merma_vol_pct": fmt_es(row["merma_vol_pct"], 2, "%"),
            "kg_brutos": fmt_es(row["kg_brutos"], 1),
            "kg_facturados": fmt_es(row["kg_facturados"], 1),
            "merma_kg": fmt_es(row["merma_kg"], 1),
            "merma_kg_pct": fmt_es(row["merma_kg_pct"], 2, "%"),
            "_raw": row,
        }
        bal_rows.append(item)
        by_sec[row["seccion"].upper()] = row

    ctx["balance"] = bal_rows
    ctx["nota_balance"] = _generar_nota_balance(by_sec)

    # =========================================================================
    # PÁGINA 2 (BLOQUE C): CALIDAD E INCIDENCIAS + SEVERIDAD C.4.1 / C.4.2
    # =========================================================================
    q_res = raw["calidad_resumen"]
    ctx["calidad_intro"] = {
        "metros_totales": fmt_es(q_res["metros_totales"], 1, " m"),
        "yield_vol": fmt_es(rc["yield_vol_pct"], 2, "%"),
        "tasa_incidencias": fmt_es(rc["tasa_incidencias_pct"], 2, "%"),
        "total_bloques": fmt_es(q_res["total_bloques"], 0),
        "bloques_no_ok": fmt_es(q_res["bloques_no_ok"], 0),
        "bloques_no_ok_pct": fmt_es(q_res["bloques_no_ok_pct"], 2, "%"),
        "metros_no_ok": fmt_es(q_res["metros_no_ok"], 1, " m"),
        "metros_no_ok_pct": fmt_es(q_res["metros_no_ok_pct"], 2, "%"),
    }

    causas_activas = []
    tot_freq_causas = sum(c["freq"] for c in raw["calidad_causas"]) or 1
    for c in raw["calidad_causas"]:
        if c["freq"] > 0:
            pct_act = (c["freq"] / tot_freq_causas) * 100.0
            causas_activas.append(
                {
                    "label": c["causa"],
                    "value": c["freq"],
                    "pct": fmt_es(pct_act, 1, "%"),
                    "metros": fmt_es(c["mts_rep"], 0, " m"),
                }
            )
    ctx["causas_chart_data"] = causas_activas

    lados_palette = {
        "Izquierda": "#1E3A5F",
        "Derecha": "#0D9488",
        "Ambos Lados": "#D97706",
        "No Localizada": "#94A3B8",
    }
    lados_items = []
    for l_row in raw["calidad_lados"]:
        lados_items.append(
            {
                "lado": l_row["lado"],
                "freq": l_row["freq"],
                "pct": l_row["freq_pct"],
                "pct_str": fmt_es(l_row["freq_pct"], 1, "%"),
                "mts_str": fmt_es(l_row["mts_rep"], 1, " m"),
                "color": lados_palette.get(l_row["lado"], "#64748B"),
            }
        )
    ctx["lados_bar_data"] = lados_items
    ctx["diagnostico_calidad"] = _generar_diagnostico_calidad(
        raw["severidad_causas"], raw["severidad_lados"]
    )

    # =========================================================================
    # PÁGINA 2 (BLOQUE D): PLANIFICACIÓN Y PEAJES OPERATIVOS
    # =========================================================================
    p_res = raw["planificacion_resumen"]
    ctx["planif_intro"] = {
        "total_bloques": fmt_es(p_res["total_bloques"], 0),
        "regimen_n": fmt_es(p_res["regimen_n"], 0),
        "regimen_pct": fmt_es(p_res["regimen_pct"], 1, "%"),
        "start_stop_n": fmt_es(p_res["start_stop_n"], 0),
        "start_stop_pct": fmt_es(p_res["start_stop_pct"], 1, "%"),
        "transiciones_n": fmt_es(p_res["transiciones_n"], 0),
        "transiciones_pct": fmt_es(p_res["transiciones_pct"], 1, "%"),
    }

    ss_rows = []
    for s_row in raw["peajes_start_stop"]:
        nombre_clean = "Total Arranque / Fin" if s_row["es_total"] else s_row["evento"]
        ss_rows.append(
            {
                "evento": nombre_clean,
                "freq": s_row["freq"],
                "mts_reales": fmt_es(s_row["mts_reales"], 1, " m"),
                "masa_kg": fmt_es(s_row["masa_kg"], 1, " kg"),
                "kg_evento": fmt_es(s_row["kg_por_evento"], 1, " kg"),
                "impacto_pct": fmt_es(s_row["impacto_kg_pct"], 2, "%"),
                "es_total": s_row["es_total"],
                "_raw": s_row,
            }
        )
    ctx["start_stop_rows"] = ss_rows

    tr_tipos_raw = raw["transiciones"]["tipos"]
    tot_cambios = sum(t["freq"] for t in tr_tipos_raw) or 1
    trans_chart_data = []
    for t in tr_tipos_raw:
        if t["freq"] > 0:
            pct_cambios = (t["freq"] / tot_cambios) * 100.0
            trans_chart_data.append(
                {
                    "label": t["tipo"],
                    "value": t["freq"],
                    "pct": fmt_es(pct_cambios, 1, "%"),
                    "metros": "",
                }
            )
    tr_tot = raw["transiciones"]["totales"]
    ctx["transiciones_chart_data"] = trans_chart_data
    ctx["transiciones_resumen_3d"] = {
        "freq_total": fmt_es(tr_tot.get("freq_total", 0), 0),
        "mts_reales": fmt_es(tr_tot.get("mts_reales", 0.0), 1, " m"),
        "masa_kg": fmt_es(tr_tot.get("masa_kg", 0.0), 1, " kg"),
        "impacto_pct": fmt_es(tr_tot.get("impacto_kg_pct", 0.0), 2, "%"),
    }
    ctx["diagnostico_planificacion"] = _generar_diagnostico_planificacion(
        raw["peajes_start_stop"], tr_tipos_raw, tr_tot
    )

    # =========================================================================
    # PÁGINA 3: LABORATORIO (BLOQUE E)
    # =========================================================================
    l_res = raw["laboratorio_resumen"]
    ctx["lab_intro"] = {
        "ensayados": fmt_es(l_res["lotes_ensayados"], 0),
        "conformes": fmt_es(l_res["lotes_conformes"], 0),
        "conformes_pct": fmt_es(l_res["lotes_conformes_pct"], 1, "%"),
        "fallo_dens": fmt_es(l_res["lotes_fallo_dens"], 0),
        "fallo_dens_pct": fmt_es(l_res["lotes_fallo_dens_pct"], 1, "%"),
        "fallo_dur": fmt_es(l_res["lotes_fallo_dur"], 0),
        "fallo_dur_pct": fmt_es(l_res["lotes_fallo_dur_pct"], 1, "%"),
    }

    lab_lotes_alerta: set[str] = set()
    lab_rows = []
    for item in raw["laboratorio_detalle"]:
        diag_u = item["diagnostico_raw"].upper()
        has_dens_alta = "DENS." in diag_u

        obj_d = item["obj_dureza"]
        tol_d = item["tol_dureza"]
        dur_m = item["dureza_media"]

        has_dura = False
        has_blanda = False

        if obj_d is not None and tol_d is not None and tol_d != 0 and dur_m is not None:
            if dur_m > obj_d + tol_d + 1e-6:
                has_dura = True
            elif dur_m < obj_d - tol_d - 1e-6:
                has_blanda = True

        alertas: list[dict[str, str]] = []
        if has_dens_alta:
            alertas.append({"texto": "Densidad Alta", "cls": "badge-amber"})
        if has_dura:
            alertas.append({"texto": "Dureza Alta", "cls": "badge-amber"})
        if has_blanda:
            alertas.append({"texto": "Dureza Baja", "cls": "badge-red"})

        # Si la media de dureza está en rango y no hay sobrecoste de densidad, no entra en la tabla
        if not alertas:
            continue

        lab_lotes_alerta.add(item["n_fab"])

        # Texto simple de desviación (solo si la dureza media está fuera de rango)
        if (has_dura or has_blanda) and obj_d and obj_d != 0:
            desv_pct = ((dur_m - obj_d) / obj_d) * 100.0
            signo = "+" if desv_pct > 0 else "-"
            dur_info = {
                "has_desv": True,
                "obj_txt": f"Objetivo: {fmt_es(obj_d, 2)}",
                "desv_txt": f"Desviación: {signo}{fmt_es(abs(desv_pct), 1, '%')}",
                "cls": "hard" if has_dura else "soft",
            }
        else:
            dur_info = {
                "has_desv": False,
                "label": "En rango",
            }

        lab_rows.append(
            {
                "n_fab": item["n_fab"],
                "formula": item["formula"],
                "dens_media": fmt_es(item["dens_media"], 2),
                "dens_alerta": has_dens_alta,
                "dureza_media": fmt_es(dur_m, 2),
                "dureza_alerta": has_dura or has_blanda,
                "resiliencia": fmt_es(item["resiliencia"], 2),
                "poro": fmt_es(item["poro"], 2),
                "dur_info": dur_info,
                "alertas": alertas,
            }
        )
    ctx["lab_rows"] = lab_rows

    # =========================================================================
    # PÁGINAS 4–5: CURADO, ESTRECHAMIENTOS Y CLIENTES VIP
    # =========================================================================
    curado_dnis: set[str] = set()
    curado_rows = []
    n_curado_completo = 0
    n_curado_con_lab = 0

    for c_item in raw["curado"]:
        dni_clean = c_item["dni"]
        curado_dnis.add(dni_clean)
        n_fab_dni = dni_clean.split("|")[0].strip()
        tiene_lab = n_fab_dni in lab_lotes_alerta
        if tiene_lab:
            n_curado_con_lab += 1

        alcance_fmt = compact_sub_blocks(
            c_item["alcance_raw"],
            include_count=False,
            unit_singular="Bloque",
            unit_plural="Bloques",
        )
        es_completo = alcance_fmt == "COMPLETO"
        if es_completo:
            n_curado_completo += 1

        d = c_item["dias_curado"]
        dias_fmt = f"{d} {'día' if str(d).strip() == '1' else 'días'}"

        curado_rows.append(
            {
                "fecha_fab": c_item["fecha_fab"],
                "dni": dni_clean,
                "tiene_lab": tiene_lab,
                "formula": c_item["formula"],
                "ancho_obj": c_item["ancho_obj"],
                "dias_curado": dias_fmt,
                "alcance": alcance_fmt,
                "es_completo": es_completo,
            }
        )
    ctx["curado_rows"] = curado_rows
    ctx["diagnostico_curado"] = _generar_diagnostico_curado(
        curado_rows, n_curado_completo, n_curado_con_lab
    )

    estrech_dnis: set[str] = set()
    estrech_rows = []
    for e_item in raw["estrechamientos"]:
        dni_clean = e_item["dni"]
        estrech_dnis.add(dni_clean)
        raw_est = e_item["estado_corte"]
        if raw_est.startswith("Descuento Ancho"):
            estado_fmt = raw_est
            est_cls = "badge-red"
        elif raw_est.startswith("Pendiente"):
            estado_fmt = "Pendiente de corte"
            est_cls = "badge-muted"
        else:
            estado_fmt = "Corte OK (vigilar máquinas internas)"
            est_cls = "badge-amber"

        estrech_rows.append(
            {
                "fecha_fab": e_item["fecha_fab"],
                "dni": dni_clean,
                "formula": e_item["formula"],
                "ancho_obj": e_item["ancho_obj"],
                "seccion": dedup_seccion(e_item["seccion"]),
                "estado_corte": estado_fmt,
                "estado_cls": est_cls,
            }
        )
    ctx["estrechamiento_rows"] = estrech_rows

    vip_rows = []
    riesgos_multiples_vip = []
    for v_item in raw["clientes_vip"]:
        dni_clean = v_item["dni"]
        n_fab_dni = dni_clean.split("|")[0].strip()

        tags_riesgo = ["VIP"]
        if n_fab_dni in lab_lotes_alerta:
            tags_riesgo.append("Laboratorio")
        if dni_clean in curado_dnis:
            tags_riesgo.append("Corte Prematuro")
        if dni_clean in estrech_dnis:
            tags_riesgo.append("Estrechamiento")

        es_multiriesgo = len(tags_riesgo) > 1
        if es_multiriesgo:
            riesgos_multiples_vip.append(
                {
                    "dni": dni_clean,
                    "formula": v_item["formula"],
                    "clientes": v_item["clientes"],
                    "riesgos": " + ".join(tags_riesgo),
                }
            )

        vip_rows.append(
            {
                "fecha_fab": v_item["fecha_fab"],
                "dni": dni_clean,
                "formula": v_item["formula"],
                "ancho_obj": v_item.get("ancho_obj", "-"),
                "subs": compact_sub_blocks(
                    v_item["subs_raw"],
                    include_count=False,
                    unit_singular="Bloque",
                    unit_plural="Bloques",
                ),
                "clientes": v_item["clientes"],
                "es_multiriesgo": es_multiriesgo,
                "tags_extra": [t for t in tags_riesgo if t != "VIP"],
            }
        )

    ctx["vip_rows"] = vip_rows
    ctx["riesgos_multiples_vip"] = riesgos_multiples_vip

    return ctx


# ---------------------------------------------------------------------------
# Generadores de texto analítico
# ---------------------------------------------------------------------------
def _generar_nota_balance(by_sec: dict[str, Any]) -> str:
    tot = next((v for k, v in by_sec.items() if "TOT" in k), None)
    bloques = next((v for k, v in by_sec.items() if "CORTE" in k or "BLOQ" in k), None)
    rollos = next((v for k, v in by_sec.items() if "LAM" in k or "ROLL" in k), None)

    if not tot:
        return "Balance de transformación calculado sobre el periodo analizado."

    pct_kg = float(tot.get("merma_kg_pct", 0.0))
    pct_vol = float(tot.get("merma_vol_pct", 0.0))
    diff_global = pct_kg - pct_vol

    comparativa = f"({fmt_es(pct_kg, 2, '%')} en masa frente a {fmt_es(pct_vol, 2, '%')} en volumen)"

    def _desviacion_kg(sec: dict[str, Any] | None) -> float:
        if not sec:
            return 0.0
        kg_b = float(sec.get("kg_brutos", 0.0))
        d_pct = float(sec.get("merma_kg_pct", 0.0)) - float(
            sec.get("merma_vol_pct", 0.0)
        )
        return kg_b * (d_pct / 100.0)

    dev_b = _desviacion_kg(bloques)
    dev_r = _desviacion_kg(rollos)

    if abs(diff_global) <= 0.25:
        return (
            f"La espuma que se pierde al sanear y enrollar es homogénea {comparativa}. "
            "No hay un impacto en densidades más altas (lo que supondría mayor pérdida financiera)."
        )

    if diff_global > 0.25:
        if dev_b > 0 and dev_r > 0 and abs(dev_b - dev_r) / max(dev_b, dev_r) < 0.20:
            foco = "ambas secciones (BLOQUES y ROLLOS)"
        elif dev_b >= dev_r:
            foco = "la sección de BLOQUES"
        else:
            foco = "la sección de ROLLOS"

        return (
            f"La espuma que se pierde al sanear y enrollar NO es homogénea {comparativa}. "
            f"Las densidades más altas han producido mayores pérdidas en {foco}."
        )

    if (
        dev_b < 0
        and dev_r < 0
        and abs(dev_b - dev_r) / max(abs(dev_b), abs(dev_r)) < 0.20
    ):
        foco = "ambas secciones (BLOQUES y ROLLOS)"
    elif dev_b <= dev_r:
        foco = "la sección de BLOQUES"
    else:
        foco = "la sección de ROLLOS"

    return (
        f"La espuma que se pierde al sanear y enrollar NO es homogénea {comparativa}. "
        f"Aunque las pérdidas financieras se ven mitigadas porque el impacto recae en densidades bajas (principalmente en {foco})."
    )


def _generar_diagnostico_calidad(
    sev_causas: dict[str, Any], sev_lados: dict[str, Any]
) -> dict[str, Any]:
    f_c = sev_causas.get("filas", [])
    f_l = sev_lados.get("filas", [])

    if not f_c:
        linea_causa = (
            "Sin incidencias puras auditables en corte durante el periodo analizado."
        )
    else:
        top_rec = max(f_c, key=lambda x: x["n"])
        top_imp = max(f_c, key=lambda x: x["avg_mts_cg"])
        if top_rec["causa"] == top_imp["causa"]:
            linea_causa = (
                f"<strong>{top_rec['causa']}</strong> lidera tanto en recurrencia ({top_rec['n']} DNIs) "
                f"como en severidad media en corte (Ø {fmt_es(top_rec['avg_mts_cg'], 1, ' m')}), "
                f"con un {fmt_es(top_rec['sin_dano_pct'], 1, '%')} de bloques sin daño registrado."
            )
        else:
            linea_causa = (
                f"<strong>{top_rec['causa']}</strong> lidera en recurrencia ({top_rec['n']} DNIs, "
                f"Ø {fmt_es(top_rec['avg_mts_cg'], 1, ' m')} en corte, {fmt_es(top_rec['sin_dano_pct'], 1, '%')} sin daño), "
                f"mientras <strong>{top_imp['causa']}</strong> genera el mayor impacto medio "
                f"(Ø {fmt_es(top_imp['avg_mts_cg'], 1, ' m')}, {fmt_es(top_imp['sin_dano_pct'], 1, '%')} sin daño)."
            )

    if not f_l:
        linea_lado = "Sin localizaciones puras auditables en corte durante el periodo."
    else:
        top_lado = max(f_l, key=lambda x: x["n"])
        by_lado = {x["lado"]: x for x in f_l}
        izq = by_lado.get("Izquierda")
        der = by_lado.get("Derecha")

        base_lado = (
            f"Predominio en <strong>{top_lado['lado']}</strong> ({top_lado['n']} DNIs, "
            f"Ø {fmt_es(top_lado['avg_mts_cg'], 1, ' m')}, {fmt_es(top_lado['sin_dano_pct'], 1, '%')} sin daño)."
        )
        asym_txt = ""
        if izq and der and min(izq["avg_mts_cg"], der["avg_mts_cg"]) > 0:
            ratio = max(izq["avg_mts_cg"], der["avg_mts_cg"]) / min(
                izq["avg_mts_cg"], der["avg_mts_cg"]
            )
            if ratio >= 1.35:
                mayor = izq if izq["avg_mts_cg"] > der["avg_mts_cg"] else der
                menor = der if mayor is izq else izq
                asym_txt = (
                    f" Asimetría lateral marcada: <strong>{mayor['lado']}</strong> registra un impacto medio de "
                    f"Ø {fmt_es(mayor['avg_mts_cg'], 1, ' m')} frente a Ø {fmt_es(menor['avg_mts_cg'], 1, ' m')} en "
                    f"<strong>{menor['lado']}</strong> ({fmt_es(mayor['sin_dano_pct'], 1, '%')} sin degradación en corte)."
                )
        linea_lado = base_lado + asym_txt

    n_puros_c = sum(x["n"] for x in f_c)
    n_puros_l = sum(x["n"] for x in f_l)
    m_mix_c = re.search(r"Mixtos.*?:\s*(\d+)", sev_causas.get("pie", ""))
    m_mix_l = re.search(r"Mixtos.*?:\s*(\d+)", sev_lados.get("pie", ""))
    mix_c = m_mix_c.group(1) if m_mix_c else "0"
    mix_l = m_mix_l.group(1) if m_mix_l else "0"

    pie_limpio = (
        f"Base auditable (muestra pura): {n_puros_c} DNIs por causa ({mix_c} mixtos excl.) · "
        f"{n_puros_l} DNIs por lado ({mix_l} mixtos excl.)"
    )
    return {"causa": linea_causa, "lado": linea_lado, "pie": pie_limpio}


def _generar_diagnostico_planificacion(
    ss_rows: list[dict[str, Any]],
    tr_tipos: list[dict[str, Any]],
    tr_tot: dict[str, Any],
) -> dict[str, str]:
    eventos = [r for r in ss_rows if not r["es_total"] and r["freq"] > 0]
    tot_ss = next((r for r in ss_rows if r["es_total"]), None)

    if not eventos or not tot_ss or tot_ss["masa_kg"] <= 0:
        linea_ss = "Sin peajes operativos de arranque o finalización registrados en el periodo."
    else:
        kg_arr = sum(r["masa_kg"] for r in eventos if "Arranque" in r["evento"])
        kg_fin = sum(r["masa_kg"] for r in eventos if "Finalización" in r["evento"])
        caro = max(eventos, key=lambda r: r["kg_por_evento"] or 0.0)
        mts_ev = caro["mts_reales"] / caro["freq"] if caro["freq"] > 0 else 0.0

        if kg_fin >= kg_arr:
            pct_fin = (kg_fin / tot_ss["masa_kg"]) * 100.0
            linea_ss = (
                f"Las <strong>finalizaciones</strong> concentran el {fmt_es(pct_fin, 1, '%')} de la merma Start/Stop "
                f"({fmt_es(kg_fin, 1, ' kg')} vs. {fmt_es(kg_arr, 1, ' kg')} en arranques), siendo "
                f"<strong>{caro['evento']}</strong> el evento unitario más costoso "
                f"({fmt_es(caro['kg_por_evento'], 1, ' kg/ev')}, Ø {fmt_es(mts_ev, 1, ' m')})."
            )
        else:
            pct_arr = (kg_arr / tot_ss["masa_kg"]) * 100.0
            linea_ss = (
                f"Los <strong>arranques</strong> concentran el {fmt_es(pct_arr, 1, '%')} de la merma Start/Stop "
                f"({fmt_es(kg_arr, 1, ' kg')} vs. {fmt_es(kg_fin, 1, ' kg')} en finalizaciones), destacando "
                f"<strong>{caro['evento']}</strong> ({fmt_es(caro['kg_por_evento'], 1, ' kg/ev')}, Ø {fmt_es(mts_ev, 1, ' m')})."
            )

    kg_tr = tr_tot.get("masa_kg", 0.0)
    tot_cambios = sum(t["freq"] for t in tr_tipos)
    if tot_cambios == 0 or kg_tr <= 0:
        linea_tr = "Sin penalizaciones por transiciones químicas registradas en corte."
    else:
        ratio_txt = ""
        if tot_ss and tot_ss["masa_kg"] > 0:
            ratio = kg_tr / tot_ss["masa_kg"]
            ratio_txt = f"multiplican por <strong>{fmt_es(ratio, 1, 'x')}</strong> el coste de Start/Stop "
        suaves = next((t["freq"] for t in tr_tipos if "[0, 50]" in t["tipo"]), 0)
        extremos = next((t["freq"] for t in tr_tipos if "> 200" in t["tipo"]), 0)
        pct_suaves = (suaves / tot_cambios) * 100.0
        txt_ext = (
            "sin cambios extremos (> 200)"
            if extremos == 0
            else f"con {extremos} cambios extremos (> 200)"
        )
        linea_tr = (
            f"Las <strong>transiciones</strong> {ratio_txt}({fmt_es(kg_tr, 1, ' kg')}): "
            f"el {fmt_es(pct_suaves, 1, '%')} correspondieron a saltos suaves de Vacío [0, 50], {txt_ext}."
        )

    return {"start_stop": linea_ss, "transiciones": linea_tr}


def _generar_diagnostico_curado(
    curado_rows: list[dict[str, Any]], n_completo: int, n_lab: int
) -> dict[str, str]:
    tot = len(curado_rows)
    if tot == 0:
        return {
            "alcance": "100% de bloques cortados respetando el tiempo mínimo de curado.",
            "cruce": "",
        }

    pct_comp = (n_completo / tot) * 100.0
    n_parc = tot - n_completo
    linea_alc = (
        f"<strong>{tot} bloques</strong> cortados antes del tiempo mínimo de curado: "
        f"<strong>{n_completo} ({fmt_es(pct_comp, 1, '%')}) se cortaron completos</strong> y {n_parc} de forma parcial."
    )
    if n_lab > 0:
        lotes_coinc = sorted(
            {r["dni"].split("|")[0].strip() for r in curado_rows if r["tiene_lab"]}
        )
        linea_lab = (
            f"<strong>Cruce con Laboratorio:</strong> {n_lab} bloque(s) "
            f"({', '.join(lotes_coinc)}) acumulan desviación en ensayo de laboratorio y corte prematuro."
        )
    else:
        linea_lab = "<strong>Cruce con Laboratorio:</strong> Ningún bloque con corte prematuro presentó desviación en ensayo de laboratorio."

    return {"alcance": linea_alc, "cruce": linea_lab}
