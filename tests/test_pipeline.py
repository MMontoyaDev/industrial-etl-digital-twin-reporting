from __future__ import annotations

import sys
from pathlib import Path

import pytest
from jinja2 import Environment, FileSystemLoader, select_autoescape

# Asegurar que reporting_python está en sys.path para resolver `src.*` y `scripts.*`
REPO_ROOT = Path(__file__).resolve().parent.parent
REPORTING_ROOT = REPO_ROOT / "reporting_python"
if str(REPORTING_ROOT) not in sys.path:
    sys.path.insert(0, str(REPORTING_ROOT))

from scripts.generate_mock_excel import build_mock_excel
from src.analytics import (
    build_report_context,
    compact_sub_blocks,
    dedup_seccion,
    fmt_es,
)
from src.parser_excel import (
    clean_str,
    parse_analisis_sheet,
    parse_float,
    parse_int,
    parse_pct,
)
from src.svg_charts import (
    svg_bread_slice,
    svg_stacked_bar_100,
    svg_xy_bar_chart,
)


# ---------------------------------------------------------------------------
# 1. Tests de parseo numérico en formato español / mixto
# ---------------------------------------------------------------------------
class TestNumericParsing:
    @pytest.mark.parametrize(
        ("raw", "expected"),
        [
            ("1.290,8 kg", 1290.8),
            ("14,29%", 14.29),
            ("203,7 m", 203.7),
            ("118.420,0", 118420.0),
            ("1,234.56", 1234.56),
            ("-4,2 cm", -4.2),
            (42, 42.0),
            (3.14, 3.14),
            ("-", None),
            ("", None),
            (None, None),
            ("Sin datos", None),
        ],
    )
    def test_parse_float(self, raw, expected):
        result = parse_float(raw)
        if expected is None:
            assert result is None
        else:
            assert result == pytest.approx(expected, rel=1e-6)

    @pytest.mark.parametrize(
        ("raw", "expected"),
        [
            ("14,29%", 14.29),
            ("89,50%", 89.5),
            ("100,00%", 100.0),
            (0.1429, 14.29),
            (0.895, 89.5),
            (14.29, 14.29),
            (None, None),
            ("-", None),
        ],
    )
    def test_parse_pct(self, raw, expected):
        result = parse_pct(raw)
        if expected is None:
            assert result is None
        else:
            assert result == pytest.approx(expected, rel=1e-4)

    def test_parse_int_and_clean_str(self):
        assert parse_int("45") == 45
        assert parse_int("12,6") == 13
        assert parse_int(None) == 0
        assert clean_str("  STD_28  ") == "STD_28"
        assert clean_str(None) == ""


# ---------------------------------------------------------------------------
# 2. Tests de compactación de rangos, deduplicación y formateo español
# ---------------------------------------------------------------------------
class TestAnalyticsUtilities:
    @pytest.mark.parametrize(
        ("raw", "kwargs", "expected"),
        [
            ("5/4/3/2", {"unit_singular": "Bloque", "unit_plural": "Bloques"}, "Bloques 2–5"),
            ("1/2/3", {"include_count": True}, "Subs 1–3 (3)"),
            ("1/2/5/6/9", {}, "Subs 1–2, 5–6, 9"),
            ("7", {"unit_singular": "Bloque", "unit_plural": "Bloques"}, "Bloque 7"),
            ("COMPLETO", {}, "COMPLETO"),
            ("completo", {}, "COMPLETO"),
            ("-", {}, "-"),
            ("", {}, "-"),
        ],
    )
    def test_compact_sub_blocks(self, raw, kwargs, expected):
        assert compact_sub_blocks(raw, **kwargs) == expected

    @pytest.mark.parametrize(
        ("raw", "expected"),
        [
            ("LINEA_CORTE_B / LINEA_CORTE_B", "LINEA_CORTE_B"),
            ("LINEA_CORTE_A / LINEA_CORTE_B", "LINEA_CORTE_A / LINEA_CORTE_B"),
            ("LINEA_CORTE_A / LINEA_CORTE_B / LINEA_CORTE_A", "LINEA_CORTE_A / LINEA_CORTE_B"),
            ("  LINEA_LAMINADO_C  ", "LINEA_LAMINADO_C"),
            ("", "-"),
        ],
    )
    def test_dedup_seccion(self, raw, expected):
        assert dedup_seccion(raw) == expected

    def test_fmt_es(self):
        assert fmt_es(16012.8, 1, " kg") == "16.012,8 kg"
        assert fmt_es(89.5, 2, "%") == "89,50%"
        assert fmt_es(1250, 0) == "1.250"
        assert fmt_es(None, 1) == "-"


# ---------------------------------------------------------------------------
# 3. Tests de integración: Excel sintético -> Parser -> Analytics -> SVG + HTML
# ---------------------------------------------------------------------------
class TestEndToEndPipeline:
    def test_mock_excel_parse_and_analytics(self, tmp_path: Path):
        mock_xlsx = tmp_path / "test_sintetico.xlsx"
        generated = build_mock_excel(mock_xlsx)
        assert generated.exists()

        raw = parse_analisis_sheet(generated)

        # Metadatos y Bloque A
        assert raw["meta"]["fecha_inicio"] == "06/04/2026"
        assert raw["meta"]["fecha_fin"] == "10/04/2026"
        assert raw["resumen_corte"]["metros_totales"] == pytest.approx(1842.5)
        assert raw["resumen_corte"]["yield_vol_pct"] == pytest.approx(89.5)

        # Bloque B y Consolidado Global
        assert len(raw["balance_transformacion"]) == 3
        cg = raw["consolidado_global"]
        assert cg["total_merma_proceso"]["masa_kg"] == pytest.approx(16012.8)
        assert cg["downgrade_clientes"]["masa_kg"] == pytest.approx(2894.5)

        # Bloques C, D, D3, E, G, H
        assert len(raw["calidad_causas"]) == 8
        assert len(raw["calidad_lados"]) == 4
        assert len(raw["severidad_causas"]["filas"]) == 4
        assert len(raw["severidad_lados"]["filas"]) == 3
        assert len(raw["peajes_start_stop"]) == 5
        assert len(raw["transiciones"]["tipos"]) == 5
        assert len(raw["estrechamientos"]) == 4
        assert len(raw["laboratorio_detalle"]) == 5
        assert len(raw["curado"]) == 6
        assert len(raw["clientes_vip"]) == 7

        # Lookup de Ancho Objetivo desde hoja PROD para clientes VIP
        assert all(v["ancho_obj"] != "-" for v in raw["clientes_vip"])

        # Enriquecimiento analítico completo
        ctx = build_report_context(raw)
        assert len(ctx["merma_proceso_cards"]) == 4
        assert ctx["balance"][0]["seccion"] == "BLOQUES"
        assert ctx["balance"][1]["seccion"] == "ROLLOS"
        assert "NO es homogénea" in ctx["nota_balance"]

        # Validación de cruces multiriesgo (lote 900109 aparece en Lab, Curado y VIP)
        lotes_curado_lab = [r["dni"] for r in ctx["curado_rows"] if r["tiene_lab"]]
        assert "900109 | 1" in lotes_curado_lab
        assert any(r["dni"] == "900109 | 1" for r in ctx["riesgos_multiples_vip"])

        # Deduplicación de sección en estrechamientos
        secciones_est = [r["seccion"] for r in ctx["estrechamiento_rows"]]
        assert "LINEA_CORTE_B" in secciones_est
        assert "LINEA_CORTE_A / LINEA_CORTE_B" in secciones_est

        # Generación de SVGs y renderizado de plantilla Jinja2 sin errores
        ctx["svg_causas"] = svg_xy_bar_chart(ctx["causas_chart_data"])
        ctx["svg_lados"] = svg_stacked_bar_100(ctx["lados_bar_data"])
        ctx["svg_transiciones"] = svg_xy_bar_chart(ctx["transiciones_chart_data"])
        ctx["svg_bread"] = svg_bread_slice()

        assert "<svg" in ctx["svg_causas"]
        assert "<svg" in ctx["svg_lados"]
        assert "<svg" in ctx["svg_bread"]

        templates_dir = REPORTING_ROOT / "templates"
        env = Environment(
            loader=FileSystemLoader(str(templates_dir)),
            autoescape=select_autoescape(["html", "xml"]),
        )
        html_rendered = env.get_template("informe.html").render(**ctx)
        assert "INFORME SEMANAL DEL PROCESO" in html_rendered
        assert "CLIENTE_VIP_001" in html_rendered
        assert "16.012,8 kg" in html_rendered
        assert "PLANTA" in html_rendered
