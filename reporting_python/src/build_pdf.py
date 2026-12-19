from __future__ import annotations

import argparse
import sys
from pathlib import Path

# Permite ejecutar tanto `python src/build_pdf.py` como `python -m src.build_pdf`
ROOT_DIR = Path(__file__).resolve().parent.parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

from jinja2 import Environment, FileSystemLoader, select_autoescape
from weasyprint import CSS, HTML

from src.analytics import build_report_context
from src.parser_excel import parse_analisis_sheet
from src.svg_charts import (
    svg_bread_slice,
    svg_stacked_bar_100,
    svg_xy_bar_chart,
)


def generar_informe_pdf(excel_path: Path, output_target: Path) -> Path:
    raw = parse_analisis_sheet(excel_path)
    ctx = build_report_context(raw)

    ctx["svg_causas"] = svg_xy_bar_chart(
        ctx["causas_chart_data"], bar_color="#1E3A5F", width=525, height=162
    )
    ctx["svg_lados"] = svg_stacked_bar_100(ctx["lados_bar_data"], width=430)
    ctx["svg_transiciones"] = svg_xy_bar_chart(
        ctx["transiciones_chart_data"], bar_color="#2C5282", width=470, height=142
    )
    ctx["svg_bread"] = svg_bread_slice()

    # Renderizar plantilla HTML con Jinja2
    templates_dir = ROOT_DIR / "templates"
    env = Environment(
        loader=FileSystemLoader(str(templates_dir)),
        autoescape=select_autoescape(["html", "xml"]),
    )
    template = env.get_template("informe.html")
    html_str = template.render(**ctx)

    # Resolver ruta de salida: soporta ruta de archivo .pdf directa o directorio
    if output_target.suffix.lower() == ".pdf":
        output_target.parent.mkdir(parents=True, exist_ok=True)
        pdf_path = output_target
    else:
        f_ini = ctx["meta"]["fecha_inicio"].replace("/", "-") or "inicio"
        f_fin = ctx["meta"]["fecha_fin"].replace("/", "-") or "fin"
        output_target.mkdir(parents=True, exist_ok=True)
        pdf_path = output_target / f"Informe_Transformacion_{f_ini}_a_{f_fin}.pdf"

    # Compilar PDF con WeasyPrint
    css_path = templates_dir / "styles.css"
    HTML(string=html_str, base_url=str(templates_dir)).write_pdf(
        str(pdf_path),
        stylesheets=[CSS(filename=str(css_path))],
    )
    return pdf_path


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Compila el informe ejecutivo PDF a partir de la hoja ANALISIS de Excel."
    )
    parser.add_argument(
        "--input",
        type=Path,
        default=None,
        help="Ruta al archivo Excel (.xlsx/.xlsm). Si se omite, toma el primero en input/.",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=None,
        help="Ruta de salida (.pdf o directorio). Por defecto usa output/.",
    )
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> Path:
    args = parse_args(argv)
    input_dir = ROOT_DIR / "input"
    output_target = args.output if args.output is not None else (ROOT_DIR / "output")

    if args.input is not None:
        excel_objetivo = args.input
        if not excel_objetivo.exists():
            raise SystemExit(f"No existe el archivo de entrada: {excel_objetivo}")
    else:
        archivos = sorted(
            p for p in input_dir.glob("*.xls*") if not p.name.startswith("~$")
        )
        if not archivos:
            raise SystemExit(
                "No se encontró ningún archivo .xlsm/.xlsx en la carpeta 'input/'."
            )
        excel_objetivo = archivos[0]

    print(f"Procesando: {excel_objetivo.name} ...")
    pdf_generado = generar_informe_pdf(excel_objetivo, output_target)
    print(f"PDF generado con éxito en: {pdf_generado}")
    return pdf_generado


if __name__ == "__main__":
    main()
