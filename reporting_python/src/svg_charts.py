from __future__ import annotations

import html
import math
from typing import Any


# ---------------------------------------------------------------------------
# 1. Renders 3D isométricos de bloques de espuma (Página 1)
# ---------------------------------------------------------------------------
def svg_block_saneado() -> str:
    """Recorte 3 caras reales: superior + lateral izquierdo + lateral derecho (base intacta)."""
    return """<svg width="156" height="76" viewBox="0 0 156 76" xmlns="http://www.w3.org/2000/svg">
  <!-- Núcleo sano frontal (base limpia sin recorte) -->
  <rect x="34" y="31" width="44" height="33" fill="#F8FAFC"/>

  <!-- Capa de recorte en U invertida en la cara frontal (izq + superior + der) -->
  <polygon points="26,64 26,24 86,24 86,64 78,64 78,31 34,31 34,64"
           fill="#FCA5A5" fill-opacity="0.72"/>

  <!-- Corona superior completa (saneado superior) -->
  <polygon points="26,24 70,8 130,8 86,24"
           fill="#F87171" fill-opacity="0.45"/>

  <!-- Cara lateral derecha completa (saneado lateral) -->
  <polygon points="86,24 130,8 130,48 86,64"
           fill="#EF4444" fill-opacity="0.52"/>

  <!-- Líneas discontinuas de corte en las 3 caras -->
  <polyline points="34,64 34,31 78,31 78,64"
            fill="none" stroke="#DC2626" stroke-width="1.2" stroke-dasharray="2.5,2"/>
  <line x1="34" y1="24" x2="78" y2="8" stroke="#DC2626" stroke-width="1" stroke-dasharray="2.5,2"/>
  <line x1="78" y1="24" x2="122" y2="8" stroke="#DC2626" stroke-width="1" stroke-dasharray="2.5,2"/>
  <line x1="86" y1="31" x2="130" y2="15" stroke="#DC2626" stroke-width="1" stroke-dasharray="2.5,2"/>

  <!-- Aristas exteriores limpias del bloque -->
  <rect x="26" y="24" width="60" height="40" fill="none" stroke="#475569" stroke-width="1.15"/>
  <polyline points="26,24 70,8 130,8 130,48 86,64"
            fill="none" stroke="#475569" stroke-width="1.15" stroke-linejoin="round"/>
  <line x1="86" y1="24" x2="130" y2="8" stroke="#475569" stroke-width="1.15"/>
</svg>"""


def svg_block_start_stop() -> str:
    """Bloque estable con rampa curva de arranque/finalización y arista inferior única."""
    return """<svg width="156" height="76" viewBox="0 0 156 76" xmlns="http://www.w3.org/2000/svg">
  <!-- Cuerpo estable (derecha) -->
  <polygon points="56,15 98,5 136,22 94,32"
           fill="#F8FAFC" stroke="#475569" stroke-width="1.15" stroke-linejoin="round"/>
  <polygon points="94,32 136,22 136,43 94,53"
           fill="#CBD5E1" stroke="#475569" stroke-width="1.15" stroke-linejoin="round"/>

  <!-- Rampa curva superior (arranque/cola) -->
  <path d="M 56,15 C 34,19 20,31 14,46 L 52,63 C 58,48 72,36 94,32 Z"
        fill="#FDE68A" fill-opacity="0.88" stroke="#B45309" stroke-width="1.15" stroke-linejoin="round"/>

  <!-- Cara lateral frontal de la rampa -->
  <path d="M 52,63 C 58,48 72,36 94,32 L 94,53 Z"
        fill="#F59E0B" fill-opacity="0.52" stroke="#B45309" stroke-width="1.15" stroke-linejoin="round"/>

  <!-- Plano de corte discontinuo -->
  <polyline points="56,15 94,32 94,53"
            fill="none" stroke="#DC2626" stroke-width="1.35" stroke-dasharray="3,2"/>
</svg>"""


def svg_block_cambios() -> str:
    """Dos espumas diferenciadas en color con valle central y plano transversal amplio."""
    return """<svg width="156" height="76" viewBox="0 0 156 76" xmlns="http://www.w3.org/2000/svg">
  <!-- Espuma A (izquierda, blanco/gris) -->
  <path d="M 16,30 L 42,24 Q 52,22 58,24 L 94,40 Q 88,38 78,40 L 52,46 Z"
        fill="#F8FAFC" stroke="#475569" stroke-width="1.1" stroke-linejoin="round"/>
  <polygon points="16,30 52,46 52,66 16,50"
           fill="#E2E8F0" stroke="#475569" stroke-width="1.1" stroke-linejoin="round"/>
  <path d="M 52,46 L 78,40 Q 88,38 94,40 L 94,56 L 52,66 Z"
        fill="#CBD5E1" stroke="#475569" stroke-width="1.1" stroke-linejoin="round"/>

  <!-- Espuma B (derecha, verde espuma diferenciado) -->
  <path d="M 58,24 Q 64,22 74,16 L 100,10 L 136,26 L 110,32 Q 100,38 94,40 Z"
        fill="#DCFCE7" stroke="#15803D" stroke-width="1.1" stroke-linejoin="round"/>
  <path d="M 94,40 Q 100,38 110,32 L 136,26 L 136,46 L 94,56 Z"
        fill="#86EFAC" stroke="#15803D" stroke-width="1.1" stroke-linejoin="round"/>

  <!-- Plano transversal de transición -->
  <polygon points="44,6 110,36 110,72 44,42"
           fill="#EF4444" fill-opacity="0.11" stroke="#DC2626" stroke-width="1.35" stroke-dasharray="3.5,2.5"/>
  <polyline points="58,24 94,40 94,56"
            fill="none" stroke="#DC2626" stroke-width="1.2"/>
</svg>"""


def svg_block_total_proceso() -> str:
    """Sin bloque (el total destaca mediante tipografía ampliada)."""
    return ""


def svg_block_defecto_grieta() -> str:
    """Bloque con fisura visible en el lateral largo."""
    return """<svg width="148" height="68" viewBox="0 0 148 68" xmlns="http://www.w3.org/2000/svg">
  <polygon points="14,24 92,5 132,23 54,42" fill="#F8FAFC" stroke="#0F766E" stroke-width="1.1" stroke-linejoin="round"/>
  <polygon points="14,24 54,42 54,62 14,44" fill="#E2E8F0" stroke="#0F766E" stroke-width="1.1" stroke-linejoin="round"/>
  <polygon points="54,42 132,23 132,43 54,62" fill="#CCFBF1" stroke="#0F766E" stroke-width="1.1" stroke-linejoin="round"/>

  <!-- Fisura horizontal a lo largo del lateral -->
  <polygon points="62,50 74,45 84,46 96,40 108,41 122,34 123,37 109,44 97,43 85,49 75,48 63,53"
           fill="#7F1D1D" stroke="#DC2626" stroke-width="0.7" stroke-linejoin="round"/>
  <polyline points="68,46 78,42 89,41" fill="none" stroke="#991B1B" stroke-width="0.65" stroke-opacity="0.75"/>
</svg>"""


def svg_block_defecto_caverna() -> str:
    """Bloque con explosión visible en el lateral largo."""
    return """<svg width="148" height="68" viewBox="0 0 148 68" xmlns="http://www.w3.org/2000/svg">
  <polygon points="14,24 92,5 132,23 54,42" fill="#F8FAFC" stroke="#0F766E" stroke-width="1.1" stroke-linejoin="round"/>
  <polygon points="14,24 54,42 54,62 14,44" fill="#E2E8F0" stroke="#0F766E" stroke-width="1.1" stroke-linejoin="round"/>
  <polygon points="54,42 132,23 132,43 54,62" fill="#CCFBF1" stroke="#0F766E" stroke-width="1.1" stroke-linejoin="round"/>

  <!-- Explosión / hueco irregular en el centro del lateral largo -->
  <g transform="translate(93,42) rotate(-14)">
    <path d="M -13,-1 L -8,-6 L -2,-5 L 4,-8 L 11,-3 L 13,2 L 8,7 L 1,6 L -6,8 L -12,4 Z"
          fill="#FCA5A5" stroke="#DC2626" stroke-width="0.9" stroke-linejoin="round"/>
    <path d="M -9,-1 L -5,-4 L 0,-3 L 4,-5 L 8,-2 L 9,2 L 5,5 L 0,4 L -5,5 L -9,2 Z"
          fill="#7F1D1D"/>
    <ellipse cx="0" cy="0.5" rx="4.5" ry="2.6" fill="#450A0A"/>
  </g>
</svg>"""


def svg_iso_block(variant: str = "slate") -> str:
    mapping = {
        "slate": svg_block_saneado,
        "amber": svg_block_start_stop,
        "indigo": svg_block_cambios,
        "crimson": svg_block_total_proceso,
        "teal": svg_block_defecto_grieta,
    }
    return mapping.get(variant, svg_block_saneado)()


# ---------------------------------------------------------------------------
# 2. Bloque 3D frontal "Rebanada de Pan" TOP / MID / BOT (Página 3 - Lab)
# ---------------------------------------------------------------------------
def svg_bread_slice() -> str:
    loaf_path = "M 14,136 L 14,48 C 14,18 118,18 118,48 L 118,136 Z"
    return f"""<svg width="270" height="150" viewBox="0 0 270 150" xmlns="http://www.w3.org/2000/svg">
  <defs>
    <clipPath id="loafClip">
      <path d="{loaf_path}"/>
    </clipPath>
  </defs>

  <path d="{loaf_path}" fill="#F1F5F9"/>

  <g clip-path="url(#loafClip)">
    <rect x="10" y="34" width="112" height="17" fill="#FEE2E2"/>
    <line x1="10" y1="34" x2="122" y2="34" stroke="#DC2626" stroke-width="1" stroke-dasharray="2.5,2"/>
    <line x1="10" y1="51" x2="122" y2="51" stroke="#DC2626" stroke-width="1" stroke-dasharray="2.5,2"/>

    <rect x="10" y="74" width="112" height="18" fill="#FEE2E2"/>
    <line x1="10" y1="74" x2="122" y2="74" stroke="#DC2626" stroke-width="1" stroke-dasharray="2.5,2"/>
    <line x1="10" y1="92" x2="122" y2="92" stroke="#DC2626" stroke-width="1" stroke-dasharray="2.5,2"/>

    <rect x="10" y="114" width="112" height="17" fill="#FEE2E2"/>
    <line x1="10" y1="114" x2="122" y2="114" stroke="#DC2626" stroke-width="1" stroke-dasharray="2.5,2"/>
    <line x1="10" y1="131" x2="122" y2="131" stroke="#DC2626" stroke-width="1" stroke-dasharray="2.5,2"/>
  </g>

  <path d="{loaf_path}" fill="none" stroke="#334155" stroke-width="1.7" stroke-linejoin="round"/>
  <line x1="6" y1="136" x2="126" y2="136" stroke="#64748B" stroke-width="1.3"/>

  <text x="66" y="46" text-anchor="middle" font-family="Arial, sans-serif" font-size="9.5" font-weight="bold" fill="#991B1B">TOP</text>
  <text x="66" y="86.5" text-anchor="middle" font-family="Arial, sans-serif" font-size="9.5" font-weight="bold" fill="#991B1B">MID</text>
  <text x="66" y="126" text-anchor="middle" font-family="Arial, sans-serif" font-size="9.5" font-weight="bold" fill="#991B1B">BOT</text>

  <line x1="118" y1="42.5" x2="156" y2="42.5" stroke="#DC2626" stroke-width="1.2"/>
  <circle cx="118" cy="42.5" r="2.5" fill="#DC2626"/>
  <text x="162" y="40.5" font-family="Arial, sans-serif" font-size="11.5" font-weight="bold" fill="#0F172A">TOP</text>
  <text x="162" y="52.5" font-family="Arial, sans-serif" font-size="9.5" font-weight="600" fill="#334155">Zona superior</text>

  <line x1="118" y1="83" x2="156" y2="83" stroke="#DC2626" stroke-width="1.2"/>
  <circle cx="118" cy="83" r="2.5" fill="#DC2626"/>
  <text x="162" y="81" font-family="Arial, sans-serif" font-size="11.5" font-weight="bold" fill="#0F172A">MID</text>
  <text x="162" y="93" font-family="Arial, sans-serif" font-size="9.5" font-weight="600" fill="#334155">Núcleo central</text>

  <line x1="118" y1="122.5" x2="156" y2="122.5" stroke="#DC2626" stroke-width="1.2"/>
  <circle cx="118" cy="122.5" r="2.5" fill="#DC2626"/>
  <text x="162" y="120.5" font-family="Arial, sans-serif" font-size="11.5" font-weight="bold" fill="#0F172A">BOT</text>
  <text x="162" y="132.5" font-family="Arial, sans-serif" font-size="9.5" font-weight="600" fill="#334155">Zona inferior</text>
</svg>"""


# ---------------------------------------------------------------------------
# 3. Gráfico XY clásico de barras verticales (Causas Raíz y Transiciones)
# ---------------------------------------------------------------------------
def svg_xy_bar_chart(
    items: list[dict[str, Any]],
    bar_color: str = "#1E3A5F",
    width: int = 460,
    height: int = 180,
) -> str:
    if not items:
        return (
            f'<svg width="{width}" height="80" viewBox="0 0 {width} 80" xmlns="http://www.w3.org/2000/svg">'
            f'<text x="{width / 2}" y="45" text-anchor="middle" font-family="Arial, sans-serif" '
            f'font-size="11" fill="#64748B">Sin eventos registrados en el periodo</text></svg>'
        )

    FS_FREQ = 12.5
    FS_METROS = 10.5
    FS_PCT_DENTRO = 10.5
    FS_PCT_FUERA = 10.5
    FS_EJE_X = 9.5

    pad_l, pad_r, pad_t, pad_b = 56, 10, 36, 28
    plot_w = width - pad_l - pad_r
    plot_h = height - pad_t - pad_b

    max_val = max(float(it["value"]) for it in items)
    step = max(1, math.ceil((max_val * 1.18) / 4))
    y_max = step * 4

    parts: list[str] = [
        f'<svg width="{width}" height="{height}" viewBox="0 0 {width} {height}" xmlns="http://www.w3.org/2000/svg">'
    ]

    y_mid = pad_t + plot_h / 2.0
    for idx_lbl, palabra in enumerate(("Nº", "DE", "VECES")):
        y_line = y_mid - 9 + idx_lbl * 12
        parts.append(
            f'<text x="15" y="{y_line:.1f}" text-anchor="middle" '
            f'font-family="Arial, sans-serif" font-size="8.5" font-weight="bold" fill="#0F172A">{palabra}</text>'
        )

    for tick_i in range(5):
        y_val = tick_i * step
        y_pos = pad_t + plot_h - (y_val / y_max) * plot_h
        stroke_c = "#CBD5E1" if tick_i == 0 else "#E2E8F0"
        dash = "" if tick_i == 0 else ' stroke-dasharray="3,3"'
        parts.append(
            f'<line x1="{pad_l}" y1="{y_pos:.1f}" x2="{width - pad_r}" y2="{y_pos:.1f}" '
            f'stroke="{stroke_c}" stroke-width="1"{dash}/>'
        )
        parts.append(
            f'<text x="{pad_l - 6}" y="{y_pos + 3.5:.1f}" text-anchor="end" '
            f'font-family="Arial, sans-serif" font-size="9.5" fill="#334155">{y_val}</text>'
        )

    parts.append(
        f'<line x1="{pad_l}" y1="{pad_t}" x2="{pad_l}" y2="{pad_t + plot_h}" '
        f'stroke="#94A3B8" stroke-width="1.1"/>'
    )

    n = len(items)
    slot_w = plot_w / n
    bar_w = min(72.0, slot_w * 0.66)

    for idx, it in enumerate(items):
        val = float(it["value"])
        bar_h = (val / y_max) * plot_h
        cx = pad_l + (idx + 0.5) * slot_w
        bx = cx - bar_w / 2.0
        by = pad_t + plot_h - bar_h

        parts.append(
            f'<rect x="{bx:.1f}" y="{by:.1f}" width="{bar_w:.1f}" height="{bar_h:.1f}" '
            f'rx="3" ry="3" fill="{bar_color}"/>'
        )

        pct_txt = html.escape(str(it.get("pct", "")))
        mts_txt = html.escape(str(it.get("metros", "")))
        cabe_dentro = bool(pct_txt) and bar_h >= 19.0

        if cabe_dentro:
            parts.append(
                f'<text x="{cx:.1f}" y="{by + bar_h / 2.0 + 3.8:.1f}" text-anchor="middle" '
                f'font-family="Arial, sans-serif" font-size="{FS_PCT_DENTRO}" font-weight="bold" fill="#FFFFFF">{pct_txt}</text>'
            )
            if mts_txt:
                parts.append(
                    f'<text x="{cx:.1f}" y="{by - 19.5:.1f}" text-anchor="middle" '
                    f'font-family="Arial, sans-serif" font-size="{FS_FREQ}" font-weight="bold" fill="#0F172A">{int(val)}</text>'
                )
                parts.append(
                    f'<text x="{cx:.1f}" y="{by - 5.0:.1f}" text-anchor="middle" '
                    f'font-family="Arial, sans-serif" font-size="{FS_METROS}" font-weight="bold" fill="#1E293B">{mts_txt}</text>'
                )
            else:
                parts.append(
                    f'<text x="{cx:.1f}" y="{by - 6.0:.1f}" text-anchor="middle" '
                    f'font-family="Arial, sans-serif" font-size="{FS_FREQ}" font-weight="bold" fill="#0F172A">{int(val)}</text>'
                )
        else:
            if mts_txt and pct_txt:
                parts.append(
                    f'<text x="{cx:.1f}" y="{by - 31.5:.1f}" text-anchor="middle" '
                    f'font-family="Arial, sans-serif" font-size="{FS_FREQ}" font-weight="bold" fill="#0F172A">{int(val)}</text>'
                )
                parts.append(
                    f'<text x="{cx:.1f}" y="{by - 17.0:.1f}" text-anchor="middle" '
                    f'font-family="Arial, sans-serif" font-size="{FS_METROS}" font-weight="bold" fill="#1E293B">{mts_txt}</text>'
                )
                parts.append(
                    f'<text x="{cx:.1f}" y="{by - 4.0:.1f}" text-anchor="middle" '
                    f'font-family="Arial, sans-serif" font-size="{FS_PCT_FUERA}" font-weight="bold" fill="#1E293B">{pct_txt}</text>'
                )
            elif pct_txt:
                parts.append(
                    f'<text x="{cx:.1f}" y="{by - 18.0:.1f}" text-anchor="middle" '
                    f'font-family="Arial, sans-serif" font-size="{FS_FREQ}" font-weight="bold" fill="#0F172A">{int(val)}</text>'
                )
                parts.append(
                    f'<text x="{cx:.1f}" y="{by - 4.0:.1f}" text-anchor="middle" '
                    f'font-family="Arial, sans-serif" font-size="{FS_PCT_FUERA}" font-weight="bold" fill="#1E293B">{pct_txt}</text>'
                )
            else:
                parts.append(
                    f'<text x="{cx:.1f}" y="{by - 6.0:.1f}" text-anchor="middle" '
                    f'font-family="Arial, sans-serif" font-size="{FS_FREQ}" font-weight="bold" fill="#0F172A">{int(val)}</text>'
                )

        lbl = html.escape(str(it["label"]))
        parts.append(
            f'<text x="{cx:.1f}" y="{pad_t + plot_h + 16:.1f}" text-anchor="middle" '
            f'font-family="Arial, sans-serif" font-size="{FS_EJE_X}" font-weight="bold" fill="#0F172A">{lbl}</text>'
        )

    parts.append("</svg>")
    return "\n".join(parts)


# ---------------------------------------------------------------------------
# 4. Barra única horizontal al 100% de Localización (Página 2 - Calidad)
# ---------------------------------------------------------------------------
def svg_stacked_bar_100(
    lados: list[dict[str, Any]],
    width: int = 430,
) -> str:
    activos = [l for l in lados if l["pct"] > 0]
    bar_h = 36
    total_h = 158

    parts: list[str] = [
        f'<svg width="{width}" height="{total_h}" viewBox="0 0 {width} {total_h}" xmlns="http://www.w3.org/2000/svg">',
        f'<defs><clipPath id="bar100Clip"><rect x="0" y="4" width="{width}" height="{bar_h}" rx="6" ry="6"/></clipPath></defs>',
        f'<rect x="0" y="4" width="{width}" height="{bar_h}" rx="6" ry="6" fill="#E2E8F0"/>',
        '<g clip-path="url(#bar100Clip)">',
    ]

    cur_x = 0.0
    for seg in activos:
        seg_w = (seg["pct"] / 100.0) * width
        parts.append(
            f'<rect x="{cur_x:.1f}" y="4" width="{seg_w:.1f}" height="{bar_h}" fill="{seg["color"]}"/>'
        )
        if seg["pct"] >= 10.0:
            parts.append(
                f'<text x="{cur_x + seg_w / 2:.1f}" y="{4 + bar_h / 2 + 4:.1f}" text-anchor="middle" '
                f'font-family="Arial, sans-serif" font-size="11" font-weight="bold" fill="#FFFFFF">'
                f"{html.escape(seg['pct_str'])}</text>"
            )
        cur_x += seg_w

    parts.append("</g>")

    for idx, seg in enumerate(lados):
        lx = 6
        ly = bar_h + 28 + idx * 24
        lbl = html.escape(seg["lado"])
        veces_txt = "Vez" if seg["freq"] == 1 else "Veces"
        detail = f"{seg['freq']} {veces_txt} | {html.escape(seg['mts_str'])}"
        parts.append(
            f'<rect x="{lx}" y="{ly - 10}" width="13" height="13" rx="3" fill="{seg["color"]}"/>'
        )
        parts.append(
            f'<text x="{lx + 19}" y="{ly + 1}" font-family="Arial, sans-serif" '
            f'font-size="11" font-weight="bold" fill="#0F172A">'
            f"{lbl}: {detail}</text>"
        )

    parts.append("</svg>")
    return "\n".join(parts)
