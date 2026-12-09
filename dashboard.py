import csv
import io
import math
import os
from pathlib import Path
from textwrap import fill

from matplotlib.backends.backend_pdf import PdfPages
from matplotlib.figure import Figure
from fastapi.responses import Response
from nicegui import app, ui
from openpyxl import load_workbook


WORKBOOK_PATH = Path(__file__).resolve().parent / "Dados_Dashboard_ESG_Nuclea.xlsx"
PILLARS = {"E": "Ambiental", "S": "Social", "G": "Governança"}
INSTITUTIONS = ("Núclea", "B3", "CERC", "TAG IMF", "CRDC")
COLORS = {
    "background": "#EEF3F3",
    "surface": "#FFFFFF",
    "ink": "#172F38",
    "muted": "#5D7077",
    "green": "#087C83",
    "green_light": "#DFF1EF",
    "orange": "#AC5B33",
    "orange_light": "#F6E9E0",
    "line": "#D6E2E4",
    "lime": "#C9EF66",
}
PILLAR_STYLES = {
    "E": {"name": "Ambiental", "icon": "eco", "color": "#26764E", "tint": "#E6F1E8"},
    "S": {"name": "Social", "icon": "diversity_3", "color": "#167B9A", "tint": "#E5F1F5"},
    "G": {"name": "Governança", "icon": "account_balance", "color": "#A36B22", "tint": "#F5EDDF"},
}


def is_number(value):
    return isinstance(value, (int, float)) and not isinstance(value, bool) and math.isfinite(value)


def format_number(value, decimals=2):
    if not is_number(value):
        return ""
    if float(value).is_integer():
        rendered = f"{int(value):,}"
    else:
        rendered = f"{value:,.{decimals}f}".rstrip("0").rstrip(".")
    return rendered.replace(",", "X").replace(".", ",").replace("X", ".")


def format_value(value, unit=""):
    if value is None:
        return "Sem dado"
    if not is_number(value):
        return str(value)
    if unit == "%":
        return f"{format_number(value * 100, 2)}%"
    rendered = format_number(value, 3 if abs(value) < 1 else 2)
    return f"{rendered} {unit}".strip()


def numeric_plot_value(value, unit):
    if not is_number(value):
        return None
    return value * 100 if unit == "%" else value


def parse_ods(value):
    if value is None:
        return set()
    if is_number(value):
        return {int(value)}
    return {int(token.strip()) for token in str(value).split(",") if token.strip().isdigit()}


def read_sheet(workbook, name):
    rows = workbook[name].iter_rows(values_only=True)
    headers = next(rows, ())
    return [
        {header: value for header, value in zip(headers, row) if header is not None}
        for row in rows
        if any(value is not None for value in row)
    ]


def load_data():
    expected = {
        "Evolucao_Nuclea", "Indicadores_2025", "Comparativo",
        "Perfil_Instituicoes", "Objetivos", "ODS", "Alertas",
    }
    workbook = load_workbook(WORKBOOK_PATH, data_only=True, read_only=True)
    missing = expected.difference(workbook.sheetnames)
    if missing:
        workbook.close()
        raise ValueError("Abas ausentes na planilha: " + ", ".join(sorted(missing)))
    data = {name: read_sheet(workbook, name) for name in expected}
    workbook.close()
    return data


DATA = load_data()
EVOLUTION = DATA["Evolucao_Nuclea"]
INDICATORS = DATA["Indicadores_2025"]
COMPARISONS = DATA["Comparativo"]
PROFILES = DATA["Perfil_Instituicoes"]
OBJECTIVES = DATA["Objetivos"]
ODS = DATA["ODS"]
ALERTS = DATA["Alertas"]
ODS_NAMES = {int(row["ODS"]): row.get("Nome", "") for row in ODS if is_number(row.get("ODS"))}


def make_chart(figure, title, labels, values, unit, colors=None):
    axes = figure.add_subplot(111)
    axes.set_facecolor(COLORS["surface"])
    axes.grid(axis="y", color=COLORS["line"], linewidth=0.8)
    axes.set_axisbelow(True)
    numeric = [(label, value) for label, value in zip(labels, values) if value is not None]
    if numeric:
        plot_labels, plot_values = zip(*numeric)
        bar_colors = colors or [COLORS["green"]] * len(plot_values)
        bars = axes.bar(plot_labels, plot_values, color=bar_colors, width=0.58, zorder=3)
        axes.bar_label(bars, labels=[format_number(value, 2) for value in plot_values], padding=5, fontsize=9, color=COLORS["ink"])
        axes.set_ylabel("%" if unit == "%" else unit, color=COLORS["muted"])
    else:
        axes.text(0.5, 0.5, "Sem valores numéricos para este indicador", ha="center", va="center", color=COLORS["muted"], transform=axes.transAxes)
        axes.set_xticks([])
    axes.set_title(title, loc="left", color=COLORS["ink"], fontsize=13, fontweight="bold", pad=16)
    axes.spines[["top", "right", "left"]].set_visible(False)
    axes.spines["bottom"].set_color(COLORS["line"])
    axes.tick_params(axis="y", colors=COLORS["muted"], length=0)
    axes.tick_params(axis="x", colors=COLORS["ink"], length=0, pad=8)
    figure.tight_layout(pad=2)


def current_objectives():
    selected = ods_filter.value
    selected_ods = int(selected) if selected and selected != "Todos" else None
    return [row for row in OBJECTIVES if selected_ods is None or selected_ods in parse_ods(row.get("ODS sugerido"))]


def collect_validation_items():
    items = []
    for row in COMPARISONS:
        source = row.get("Fonte") or ""
        note = row.get("Confiabilidade / nota") or ""
        review_text = f"{source} {note}"
        review_targets = [name for name in INSTITUTIONS if name.casefold() in review_text.casefold()]
        needs_review = "conferir" in review_text.casefold()
        for institution in INSTITUTIONS:
            value = row.get(institution)
            statuses = []
            if value is None or isinstance(value, str) and not value.strip():
                statuses.append("Célula vazia")
            elif isinstance(value, str) and "não localizado" in value.casefold():
                statuses.append("Não localizado")
            if needs_review and (not review_targets or institution in review_targets):
                statuses.append("CONFERIR fonte")
            if statuses:
                items.append({
                    "area": "Comparação",
                    "indicator": row.get("Indicador (2025)", ""),
                    "institution": institution,
                    "status": " · ".join(statuses),
                    "value": "Sem dado" if value is None else str(value),
                    "source": source or "Fonte não informada",
                    "note": note,
                })

    for sheet_name, rows, indicator_key, source_key in (
        ("Indicadores_2025", INDICATORS, "Indicador", "Fonte"),
        ("Evolucao_Nuclea", EVOLUTION, "Indicador", "Fonte"),
    ):
        for row in rows:
            source = row.get(source_key) or ""
            if "ver alerta" in source.casefold():
                value = row.get("Valor 2025", row.get("2025"))
                items.append({
                    "area": sheet_name,
                    "indicator": row.get(indicator_key, ""),
                    "institution": "Núclea",
                    "status": "Ver alerta associado",
                    "value": "Sem dado" if value is None else format_value(value, row.get("Unidade", "")),
                    "source": source,
                    "note": "A própria fonte da planilha encaminha à aba Alertas.",
                })

    for row in PROFILES:
        observation = row.get("Observação") or ""
        if "não localizado" in observation.casefold() or "sem dados" in observation.casefold() and "localiz" in observation.casefold():
            items.append({
                "area": "Perfil das instituições",
                "indicator": "Dados ESG localizados na busca",
                "institution": row.get("Instituição", ""),
                "status": "Não localizado",
                "value": "Sem dado",
                "source": "Aba Perfil_Instituicoes · Observação",
                "note": observation,
            })

    for row in ALERTS:
        items.append({
            "area": "Alertas",
            "indicator": row.get("Ponto", ""),
            "institution": "Núclea",
            "status": "Ressalva registrada",
            "value": "",
            "source": "Aba Alertas",
            "note": row.get("O que conferir antes de apresentar", ""),
        })
    return items


def export_table_page(pdf, title, subtitle, headers, rows, font_size=8):
    figure = Figure(figsize=(11.69, 8.27), dpi=120, facecolor=COLORS["surface"])
    figure.text(0.055, 0.94, "NÚCLEA  /  ESG · RELATÓRIO 2025", color=COLORS["green"], fontsize=9, weight="bold")
    figure.text(0.055, 0.885, title, color=COLORS["ink"], fontsize=19, weight="bold")
    figure.text(0.055, 0.845, subtitle, color=COLORS["muted"], fontsize=9)
    axes = figure.add_axes([0.055, 0.09, 0.89, 0.70])
    axes.axis("off")
    if not rows:
        rows = [["Sem dado"] + [""] * (len(headers) - 1)]
    table = axes.table(cellText=rows, colLabels=headers, cellLoc="left", colLoc="left", loc="center", bbox=[0, 0, 1, 1])
    table.auto_set_font_size(False)
    table.set_fontsize(font_size)
    table.scale(1, 1.28)
    for (row_index, _column), cell in table.get_celld().items():
        cell.set_edgecolor(COLORS["line"])
        if row_index == 0:
            cell.set_facecolor(COLORS["ink"])
            cell.get_text().set_color("#FFFFFF")
            cell.get_text().set_weight("bold")
        else:
            cell.set_facecolor(COLORS["surface"] if row_index % 2 else COLORS["background"])
            cell.get_text().set_color(COLORS["ink"])
    figure.text(0.055, 0.035, "Fonte: Dados_Dashboard_ESG_Nuclea.xlsx · Ausências não são tratadas como zero.", color=COLORS["muted"], fontsize=7)
    pdf.savefig(figure, bbox_inches="tight")


def build_pdf():
    output = io.BytesIO()
    with PdfPages(output) as pdf:
        selected_pillar = pillar_filter.value
        indicators = [row for row in INDICATORS if selected_pillar == "Todos" or row.get("Pilar") == selected_pillar]
        export_table_page(
            pdf,
            "Visão geral",
            f"Indicadores de 2025 · Pilar: {selected_pillar}",
            ["Pilar", "Indicador", "Valor 2025", "Fonte"],
            [[row.get("Pilar", ""), row.get("Indicador", ""), format_value(row.get("Valor 2025"), row.get("Unidade", "")), row.get("Fonte", "")] for row in indicators],
        )

        evolution = next((row for row in EVOLUTION if row.get("Indicador") == evolution_select.value), None)
        if evolution:
            unit = evolution.get("Unidade", "")
            before, after = evolution.get("2024"), evolution.get("2025")
            figure = Figure(figsize=(11.69, 8.27), dpi=120, facecolor=COLORS["surface"])
            make_chart(figure, f"Evolução · {evolution.get('Indicador', '')}", ["2024", "2025"], [numeric_plot_value(before, unit), numeric_plot_value(after, unit)], unit, ["#8BAE9C", COLORS["green"]])
            variation = f"{(after - before) / before * 100:+.1f}%" if is_number(before) and is_number(after) and before != 0 else "sem dado comparável"
            figure.text(0.06, 0.035, f"Variação: {variation} · Fonte: {evolution.get('Fonte', 'Não informada')}", color=COLORS["muted"], fontsize=8)
            pdf.savefig(figure, bbox_inches="tight")

        comparison = next((row for row in COMPARISONS if row.get("Indicador (2025)") == comparison_select.value), None)
        if comparison:
            unit = comparison.get("Unidade", "")
            values = [numeric_plot_value(comparison.get(institution), unit) for institution in INSTITUTIONS]
            chart_colors = [COLORS["green"] if institution == "Núclea" else "#8BAE9C" for institution in INSTITUTIONS]
            figure = Figure(figsize=(11.69, 8.27), dpi=120, facecolor=COLORS["surface"])
            make_chart(figure, f"Comparação · {comparison.get('Indicador (2025)', '')}", list(INSTITUTIONS), values, unit, chart_colors)
            source = fill(f"Fonte: {comparison.get('Fonte') or 'Não informada'}", width=145)
            note = fill(f"Nota: {comparison.get('Confiabilidade / nota') or 'Sem nota'}", width=145)
            figure.text(0.06, 0.075, source, color=COLORS["muted"], fontsize=7)
            figure.text(0.06, 0.035, note, color=COLORS["orange"], fontsize=7)
            pdf.savefig(figure, bbox_inches="tight")
            export_table_page(
                pdf,
                "Valores comparativos",
                f"Indicador: {comparison.get('Indicador (2025)')} · Valores textuais permanecem apenas na tabela.",
                ["Instituição", "Valor", "Unidade"],
                [[institution, "Sem dado" if comparison.get(institution) is None else format_value(comparison.get(institution), unit), unit] for institution in INSTITUTIONS],
            )

        objectives = current_objectives()
        export_table_page(
            pdf,
            "Objetivos e ODS",
            f"Filtro ODS: {ods_filter.value} · Classificações ODS sugeridas são propostas.",
            ["Frente", "Objetivo", "Meta", "Prazo", "ODS sugerido", "Fonte"],
            [[row.get("Frente", ""), row.get("Objetivo", ""), row.get("Meta", ""), row.get("Prazo", ""), row.get("ODS sugerido", ""), row.get("Fonte", "")] for row in objectives],
            font_size=7,
        )
        export_table_page(
            pdf,
            "Perfil das instituições",
            "Contexto para leitura dos dados comparativos.",
            ["Instituição", "Atuação", "Observação"],
            [[row.get("Instituição", ""), row.get("Atuação", ""), row.get("Observação", "")] for row in PROFILES],
            font_size=8,
        )
        validation_items = collect_validation_items()
        export_table_page(
            pdf,
            "Pendências de validação",
            "Itens sinalizados explicitamente na planilha; sem pontuação de confiabilidade.",
            ["Área", "Indicador", "Instituição", "Situação", "Valor", "Fonte", "Nota"],
            [[item["area"], item["indicator"], item["institution"], item["status"], item["value"], item["source"], item["note"]] for item in validation_items],
            font_size=7,
        )
        export_table_page(
            pdf,
            "Alertas e ressalvas",
            "Pontos para conferir antes de apresentar os dados.",
            ["Ponto", "O que conferir antes de apresentar"],
            [[row.get("Ponto", ""), row.get("O que conferir antes de apresentar", "")] for row in ALERTS],
            font_size=8,
        )
    return output.getvalue()


def build_csv():
    output = io.StringIO(newline="")
    columns = ["Gráfico", "Pilar", "Indicador", "Ano", "Instituição", "Valor", "Unidade"]
    writer = csv.DictWriter(output, fieldnames=columns)
    writer.writeheader()
    selected_pillar = pillar_filter.value
    for row in INDICATORS:
        value = row.get("Valor 2025")
        if (selected_pillar != "Todos" and row.get("Pilar") != selected_pillar) or not is_number(value):
            continue
        writer.writerow({
            "Gráfico": "Visão geral", "Pilar": row.get("Pilar"), "Indicador": row.get("Indicador"),
            "Valor": value, "Unidade": "% (fração)" if row.get("Unidade") == "%" else row.get("Unidade"), "Ano": 2025,
        })

    evolution = next((row for row in EVOLUTION if row.get("Indicador") == evolution_select.value), None)
    if evolution:
        for year in (2024, 2025):
            value = evolution.get(str(year))
            if not is_number(value):
                continue
            writer.writerow({
                "Gráfico": "Evolução", "Pilar": evolution.get("Pilar"), "Indicador": evolution.get("Indicador"),
                "Valor": value, "Unidade": "% (fração)" if evolution.get("Unidade") == "%" else evolution.get("Unidade"), "Ano": year,
            })

    comparison = next((row for row in COMPARISONS if row.get("Indicador (2025)") == comparison_select.value), None)
    if comparison:
        for institution in INSTITUTIONS:
            value = comparison.get(institution)
            if not is_number(value):
                continue
            writer.writerow({
                "Gráfico": "Comparação", "Indicador": comparison.get("Indicador (2025)"),
                "Valor": value, "Unidade": "% (fração)" if comparison.get("Unidade") == "%" else comparison.get("Unidade"), "Instituição": institution,
            })
    return output.getvalue().encode("utf-8-sig")


@app.get("/exports/dashboard.pdf", include_in_schema=False)
def export_pdf_file():
    return Response(
        content=build_pdf(),
        media_type="application/pdf",
        headers={"Content-Disposition": 'attachment; filename="nuclea_dashboard_esg_2025.pdf"'},
    )


@app.get("/exports/dashboard.csv", include_in_schema=False)
def export_csv_file():
    return Response(
        content=build_csv(),
        media_type="text/csv; charset=utf-8",
        headers={"Content-Disposition": 'attachment; filename="nuclea_dashboard_esg_2025.csv"'},
    )


ui.colors(primary=COLORS["green"], secondary=COLORS["orange"], accent="#167B9A")
ui.query("body").style(f"background: {COLORS['background']}; color: {COLORS['ink']}; font-family: 'Segoe UI', sans-serif;")

with ui.column().classes("w-full max-w-screen-2xl mx-auto px-4 md:px-8 py-5 gap-4"):
    with ui.row().classes("w-full items-center justify-between gap-6").style(
        "background-color: #102A35; "
        "background-image: linear-gradient(112deg, rgba(16,42,53,.98), rgba(15,77,79,.94)), "
        "repeating-linear-gradient(0deg, rgba(90,229,218,.08) 0px, rgba(90,229,218,.08) 1px, transparent 1px, transparent 24px), "
        "repeating-linear-gradient(90deg, rgba(90,229,218,.08) 0px, rgba(90,229,218,.08) 1px, transparent 1px, transparent 24px); "
        "background-size: auto, 24px 24px, 24px 24px; "
        "padding: 25px 30px; border-radius: 6px; border-left: 5px solid #D0E27A;"
    ):
        with ui.column().classes("gap-1"):
            ui.label("NÚCLEA   /   ESG · RELATÓRIO 2025").style("color: #70E0D3; font-size: 0.78rem; font-weight: 750; letter-spacing: 0.06em;")
            ui.label("Indicadores de sustentabilidade").style("color: #FFFFFF; font-size: 1.7rem; font-weight: 700; line-height: 1.2;")
            ui.label("Dados do relatório e materiais de referência").style("color: #D7E5DC; font-size: 0.92rem;")
        with ui.row().classes("items-center gap-5 q-mr-sm"):
            with ui.column().classes("items-end gap-0"):
                ui.label(str(len(INDICATORS))).style(f"color: {COLORS['lime']}; font-size: 1.5rem; font-weight: 750;")
                ui.label("INDICADORES").style("color: #D7E5DC; font-size: 0.68rem; font-weight: 700;")
            ui.separator().props("vertical").style("height: 38px; background: rgba(255,255,255,.32);")
            with ui.column().classes("items-end gap-0"):
                ui.label(str(len(PILLARS))).style("color: #FFFFFF; font-size: 1.5rem; font-weight: 750;")
                ui.label("PILARES ESG").style("color: #D7E5DC; font-size: 0.68rem; font-weight: 700;")

    with ui.row().classes("w-full justify-end gap-2"):
        ui.button("Exportar PDF", icon="picture_as_pdf").props("outline href=/exports/dashboard.pdf").style(
            f"color: {COLORS['ink']}; border-color: {COLORS['line']}; background: {COLORS['surface']};"
        )
        ui.button("Baixar CSV", icon="download").props("unelevated href=/exports/dashboard.csv").style(
            f"background: {COLORS['green']}; color: #FFFFFF;"
        )

    with ui.tabs().classes("w-full").props("no-caps") as tabs:
        overview_tab = ui.tab("Visão geral")
        evolution_tab = ui.tab("Evolução")
        comparison_tab = ui.tab("Comparação")
        objectives_tab = ui.tab("Objetivos e ODS")
        validation_tab = ui.tab("Pendências")
        alerts_tab = ui.tab("Alertas")

    with ui.tab_panels(tabs, value=overview_tab).classes("w-full").style(f"background: {COLORS['background']};"):
        with ui.tab_panel(overview_tab).classes("gap-4"):
            with ui.row().classes("w-full items-center justify-between gap-3"):
                with ui.column().classes("gap-0"):
                    ui.label("Visão geral").style(f"color: {COLORS['ink']}; font-size: 1.2rem; font-weight: 700;")
                    ui.label("Indicadores publicados para 2025").style(f"color: {COLORS['muted']}; font-size: 0.88rem;")
                pillar_filter = ui.select(
                    {"Todos": "Todos", "E": "E · Ambiental", "S": "S · Social", "G": "G · Governança"},
                    value="Todos", label="Pilar",
                ).classes("w-full sm:w-56")
            kpi_container = ui.row().classes("w-full gap-3")

        with ui.tab_panel(evolution_tab).classes("gap-4"):
            with ui.row().classes("w-full items-end justify-between"):
                evolution_select = ui.select(
                    [row.get("Indicador", "") for row in EVOLUTION],
                    value=EVOLUTION[0].get("Indicador", "") if EVOLUTION else None,
                    label="Indicador",
                ).classes("w-full max-w-xl")
                variation_label = ui.label("").style(f"color: {COLORS['green']}; font-weight: 700;")
            evolution_chart = ui.column().classes("w-full")

        with ui.tab_panel(comparison_tab).classes("gap-4"):
            with ui.row().classes("w-full items-end justify-between"):
                comparison_select = ui.select(
                    [row.get("Indicador (2025)", "") for row in COMPARISONS],
                    value=COMPARISONS[0].get("Indicador (2025)", "") if COMPARISONS else None,
                    label="Indicador",
                ).classes("w-full max-w-xl")
                ui.label("O gráfico inclui somente valores numéricos.").style(f"color: {COLORS['muted']};")
            comparison_chart = ui.column().classes("w-full")
            with ui.row().classes("w-full items-stretch gap-4"):
                with ui.column().classes("w-full lg:w-7/12"):
                    ui.label("Valores, fontes e notas").style(f"color: {COLORS['ink']}; font-size: 1.05rem; font-weight: 650;")
                    comparison_table_container = ui.column().classes("w-full")
                with ui.column().classes("w-full lg:w-4/12"):
                    ui.label("Perfil das instituições").style(f"color: {COLORS['ink']}; font-size: 1.05rem; font-weight: 650;")
                    profile_table_container = ui.column().classes("w-full")

        with ui.tab_panel(objectives_tab).classes("gap-4"):
            with ui.row().classes("w-full items-center justify-between"):
                ui.label("Metas e prazos").style(f"color: {COLORS['ink']}; font-size: 1.15rem; font-weight: 650;")
                ods_filter = ui.select(
                    {"Todos": "Todos"} | {str(number): f"ODS {number} · {name}" for number, name in ODS_NAMES.items()},
                    value="Todos", label="ODS",
                ).classes("w-full max-w-sm")
            ui.label("Metas do piloto: proposta, não aprovada. ODS sugerido: classificação proposta.").style(
                f"background: {COLORS['orange_light']}; color: {COLORS['orange']}; padding: 9px 12px; border-radius: 4px; font-weight: 650;"
            )
            objectives_table_container = ui.column().classes("w-full")

        with ui.tab_panel(validation_tab).classes("gap-4"):
            validation_items = collect_validation_items()
            with ui.row().classes("w-full items-center justify-between gap-3"):
                with ui.column().classes("gap-0"):
                    ui.label("Pendências de validação").style(f"color: {COLORS['ink']}; font-size: 1.2rem; font-weight: 700;")
                    ui.label("Sinalizações encontradas na planilha, sem score ou inferência de confiabilidade.").style(f"color: {COLORS['muted']}; font-size: 0.88rem;")
                ui.badge(f"{len(validation_items)} registros").props("color=primary")
            validation_table = ui.table(
                columns=[
                    {"name": "area", "label": "Área", "field": "area", "align": "left"},
                    {"name": "indicator", "label": "Indicador / ponto", "field": "indicator", "align": "left"},
                    {"name": "institution", "label": "Instituição", "field": "institution", "align": "left"},
                    {"name": "status", "label": "Situação", "field": "status", "align": "left"},
                    {"name": "value", "label": "Valor", "field": "value", "align": "left"},
                    {"name": "source", "label": "Fonte", "field": "source", "align": "left"},
                    {"name": "note", "label": "Nota", "field": "note", "align": "left"},
                ],
                rows=[dict(item, id=str(index)) for index, item in enumerate(validation_items)],
                row_key="id",
            ).props("flat bordered")
            validation_table.classes("w-full")

        with ui.tab_panel(alerts_tab).classes("gap-4"):
            ui.label("Ressalvas para apresentação").style(f"color: {COLORS['ink']}; font-size: 1.15rem; font-weight: 650;")
            for alert in ALERTS:
                with ui.card().classes("w-full").style(f"border-left: 4px solid {COLORS['orange']}; box-shadow: none;"):
                    ui.label(alert.get("Ponto", "")).style(f"color: {COLORS['orange']}; font-weight: 700;")
                    ui.label(alert.get("O que conferir antes de apresentar", "")).style(f"color: {COLORS['ink']}; white-space: normal;")
            ui.label("CONFERIR antes de reutilizar valores marcados na planilha; 'Não localizado' significa ausência na busca, não inexistência.").style(
                f"color: {COLORS['orange']}; font-weight: 650; padding-top: 8px;"
            )


def refresh_kpis(_event=None):
    pillar = pillar_filter.value
    rows = [row for row in INDICATORS if pillar == "Todos" or row.get("Pilar") == pillar]
    kpi_container.clear()
    with kpi_container:
        for row in rows:
            code = row.get("Pilar", "")
            style = PILLAR_STYLES.get(code, {"name": PILLARS.get(code, "Pilar"), "icon": "analytics", "color": COLORS["green"], "tint": COLORS["green_light"]})
            with ui.card().classes("min-h-40").style(
                f"flex: 1 1 calc(33.333% - 12px); min-width: 260px; "
                f"border: 1px solid {COLORS['line']}; border-top: 3px solid {style['color']}; "
                f"box-shadow: 0 2px 8px rgba(22,57,47,.045); border-radius: 6px;"
            ):
                with ui.row().classes("w-full items-center justify-between"):
                    ui.label(f"{code} · {style['name']}").style(f"color: {style['color']}; font-size: 0.78rem; font-weight: 750;")
                    ui.icon(style["icon"]).style(f"color: {style['color']}; background: {style['tint']}; padding: 8px; border-radius: 50%; font-size: 1.15rem;")
                ui.label(row.get("Indicador", "")).style(f"color: {COLORS['muted']}; font-size: 0.88rem; white-space: normal; min-height: 2.4rem;")
                ui.label(format_value(row.get("Valor 2025"), row.get("Unidade", ""))).style(f"color: {COLORS['ink']}; font-size: 1.55rem; font-weight: 750; line-height: 1.15;")
                ui.label(row.get("Fonte") or "Fonte não informada").style(f"color: {COLORS['muted']}; font-size: 0.73rem; white-space: normal; padding-top: 4px;")


def refresh_evolution(_event=None):
    row = next((item for item in EVOLUTION if item.get("Indicador") == evolution_select.value), None)
    if row is None:
        return
    before, after = row.get("2024"), row.get("2025")
    if is_number(before) and is_number(after) and before != 0:
        change = (after - before) / before * 100
        variation_label.set_text(f"Variação 2024 → 2025: {change:+.1f}%")
    else:
        variation_label.set_text("Variação: sem dado comparável")
    unit = row.get("Unidade", "")
    values = [numeric_plot_value(before, unit), numeric_plot_value(after, unit)]
    evolution_chart.clear()
    with evolution_chart:
        with ui.pyplot(figsize=(8, 3.8)).classes("w-full") as chart:
            make_chart(chart.fig, row.get("Indicador", ""), ["2024", "2025"], values, unit, ["#8BAE9C", COLORS["green"]])
        for year, value in zip((2024, 2025), (before, after)):
            if value is None:
                ui.label(f"{year}: sem dado").style(f"color: {COLORS['muted']};")


def refresh_comparison(_event=None):
    row = next((item for item in COMPARISONS if item.get("Indicador (2025)") == comparison_select.value), None)
    if row is None:
        return
    unit = row.get("Unidade", "")
    values = [numeric_plot_value(row.get(institution), unit) for institution in INSTITUTIONS]
    colors = [COLORS["green"] if institution == "Núclea" else "#8BAE9C" for institution in INSTITUTIONS]
    comparison_chart.clear()
    with comparison_chart:
        with ui.pyplot(figsize=(8, 3.8)).classes("w-full") as chart:
            make_chart(chart.fig, row.get("Indicador (2025)", ""), list(INSTITUTIONS), values, unit, colors)

    source = row.get("Fonte") or ""
    note = row.get("Confiabilidade / nota") or ""
    needs_review = "conferir" in f"{source} {note}".casefold()
    rendered_rows = []
    for institution in INSTITUTIONS:
        value = row.get(institution)
        rendered_rows.append({
            "institution": institution,
            "value": "Sem dado" if value is None else format_value(value, unit),
            "unit": unit,
            "source": source,
            "note": note,
        })
    comparison_table_container.clear()
    with comparison_table_container:
        if needs_review:
            ui.label("CONFERIR · A fonte ou nota do indicador exige validação.").style(
                f"background: {COLORS['orange_light']}; color: {COLORS['orange']}; padding: 8px 10px; font-weight: 700;"
            )
        ui.table(
            columns=[
                {"name": "institution", "label": "Instituição", "field": "institution", "align": "left"},
                {"name": "value", "label": "Valor", "field": "value", "align": "left"},
                {"name": "unit", "label": "Unidade", "field": "unit", "align": "left"},
                {"name": "source", "label": "Fonte", "field": "source", "align": "left"},
                {"name": "note", "label": "Nota / confiabilidade", "field": "note", "align": "left"},
            ],
            rows=rendered_rows,
            row_key="institution",
        ).classes("w-full")


def refresh_profiles():
    profile_table_container.clear()
    with profile_table_container:
        ui.table(
            columns=[
                {"name": "institution", "label": "Instituição", "field": "institution", "align": "left"},
                {"name": "activity", "label": "Atuação", "field": "activity", "align": "left"},
                {"name": "note", "label": "Observação", "field": "note", "align": "left"},
            ],
            rows=[{
                "institution": row.get("Instituição", ""),
                "activity": row.get("Atuação", ""),
                "note": row.get("Observação", ""),
            } for row in PROFILES],
            row_key="institution",
        ).classes("w-full")


def refresh_objectives(_event=None):
    choice = ods_filter.value
    selected_ods = int(choice) if choice and choice != "Todos" else None
    rows = []
    for row in OBJECTIVES:
        ods_set = parse_ods(row.get("ODS sugerido"))
        if selected_ods is not None and selected_ods not in ods_set:
            continue
        ods_text = ", ".join(f"{number} · {ODS_NAMES.get(number, '')}".rstrip(" ·") for number in sorted(ods_set)) or "Sem dado"
        rows.append({
            "front": row.get("Frente", ""),
            "objective": row.get("Objetivo", ""),
            "target": row.get("Meta", ""),
            "deadline": row.get("Prazo", ""),
            "ods": ods_text,
            "source": row.get("Fonte", ""),
        })
    objectives_table_container.clear()
    with objectives_table_container:
        ui.table(
            columns=[
                {"name": "front", "label": "Frente", "field": "front", "align": "left"},
                {"name": "objective", "label": "Objetivo", "field": "objective", "align": "left"},
                {"name": "target", "label": "Meta", "field": "target", "align": "left"},
                {"name": "deadline", "label": "Prazo", "field": "deadline", "align": "left"},
                {"name": "ods", "label": "ODS sugerido", "field": "ods", "align": "left"},
                {"name": "source", "label": "Fonte", "field": "source", "align": "left"},
            ],
            rows=rows,
            row_key="objective",
        ).classes("w-full")


pillar_filter.on_value_change(refresh_kpis)
evolution_select.on_value_change(refresh_evolution)
comparison_select.on_value_change(refresh_comparison)
ods_filter.on_value_change(refresh_objectives)
refresh_kpis()
refresh_evolution()
refresh_comparison()
refresh_profiles()
refresh_objectives()


if __name__ in {"__main__", "__mp_main__"}:
    host = os.environ.get("DASHBOARD_HOST", "127.0.0.1")
    port = int(os.environ.get("PORT", "8080"))
    ui.run(host=host, port=port, title="Núclea | Dashboard ESG", reload=False, show=host == "127.0.0.1")