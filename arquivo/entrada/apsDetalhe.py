from __future__ import annotations

import calendar
import csv
import re
from collections import Counter
from datetime import date, datetime
from pathlib import Path

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pptx.enum.text import MSO_AUTO_SIZE, PP_ALIGN
from pptx.util import Inches, Pt


BASE_DIR = Path(__file__).resolve().parent
SAIDA_DIR = BASE_DIR / "saida_estatistica"

RELATORIO = SAIDA_DIR / "relatorio.md"
RESUMO_ALTERACAO = SAIDA_DIR / "resumo_por_alteracao.csv"
MUDANCAS_PESSOA = SAIDA_DIR / "mudancas_por_pessoa.csv"
ESTATISTICA_XLSX = BASE_DIR / "detalheEst" / "estatistica_servico.xlsx"
SALDO = BASE_DIR / "saldo_bimestre_2026_05_06.csv"
PESSOAS_AUSENCIAS = BASE_DIR / "pessoas.csv"
ESCALA_EXEMPLO = BASE_DIR / "escala_2026_07.csv"
CRITERIOS = BASE_DIR / "criterios_escala.md"

ARQUIVO_PPTX = BASE_DIR / "apresentacao_escala_servico_esquematizada.pptx"

AZUL_ESCURO = RGBColor(28, 62, 98)
AZUL = RGBColor(43, 104, 156)
AZUL_CLARO = RGBColor(225, 237, 247)
VERDE = RGBColor(74, 132, 92)
LARANJA = RGBColor(194, 111, 42)
VERMELHO = RGBColor(176, 70, 70)
CINZA_TEXTO = RGBColor(55, 65, 81)
CINZA_MUTED = RGBColor(112, 122, 135)
CINZA_CLARO = RGBColor(246, 248, 251)
CINZA_MEDIO = RGBColor(213, 221, 230)
BRANCO = RGBColor(255, 255, 255)


def read_text(path: Path) -> str:
    if not path.exists():
        return ""
    return path.read_text(encoding="utf-8-sig")


def read_csv_dicts(path: Path) -> list[dict[str, str]]:
    if not path.exists():
        return []
    with path.open(encoding="utf-8-sig", newline="") as csvfile:
        sample = csvfile.read(2048)
        csvfile.seek(0)
        delimiter = ";" if sample.count(";") > sample.count(",") else ","
        return list(csv.DictReader(csvfile, delimiter=delimiter))


def read_excel_dicts(path: Path, sheet_name: str) -> list[dict[str, object]]:
    if not path.exists():
        return []
    try:
        import openpyxl
    except ImportError:
        return []

    workbook = openpyxl.load_workbook(path, read_only=True, data_only=True)
    if sheet_name not in workbook.sheetnames:
        return []
    worksheet = workbook[sheet_name]
    rows = list(worksheet.iter_rows(values_only=True))
    if not rows:
        return []
    headers = [str(value).strip() if value is not None else "" for value in rows[0]]
    data: list[dict[str, object]] = []
    for row in rows[1:]:
        item = {headers[index]: value for index, value in enumerate(row) if index < len(headers) and headers[index]}
        if any(value not in (None, "") for value in item.values()):
            data.append(item)
    return data


def read_excel_rows(path: Path, sheet_name: str) -> list[tuple[object, ...]]:
    if not path.exists():
        return []
    try:
        import openpyxl
    except ImportError:
        return []

    workbook = openpyxl.load_workbook(path, read_only=True, data_only=True)
    if sheet_name not in workbook.sheetnames:
        return []
    worksheet = workbook[sheet_name]
    return list(worksheet.iter_rows(values_only=True))


def read_stats_rows(csv_path: Path, excel_sheet: str) -> list[dict[str, object]]:
    rows = read_csv_dicts(csv_path)
    if rows:
        return rows
    return read_excel_dicts(ESTATISTICA_XLSX, excel_sheet)


def parse_int(value: str | None) -> int:
    try:
        return int(value or 0)
    except (TypeError, ValueError):
        return 0


def parse_date_br(value: str | None) -> date | None:
    if not value:
        return None
    value = value.strip()
    if not value:
        return None
    try:
        return datetime.strptime(value, "%d/%m/%Y").date()
    except ValueError:
        return None


def extract_report_stats() -> dict[str, int]:
    text = read_text(RELATORIO)
    patterns = {
        "pdfs": r"Arquivos PDF lidos.*?:\s*(\d+)",
        "comparacoes": r"Comparações.*?:\s*(\d+)",
        "mudancas": r"Mudanças de serviço pareadas.*?:\s*(\d+)",
        "fds_semana": r"Fim de semana -> dia de semana:\s*(\d+)",
        "semana_fds": r"Dia de semana -> fim de semana:\s*(\d+)",
        "semana_semana": r"Dia de semana -> dia de semana:\s*(\d+)",
        "fds_fds": r"Fim de semana -> fim de semana:\s*(\d+)",
    }
    stats = {}
    for key, pattern in patterns.items():
        match = re.search(pattern, text)
        stats[key] = int(match.group(1)) if match else 0
    if any(stats.values()):
        return stats

    resumo = read_excel_rows(ESTATISTICA_XLSX, "Resumo")
    label_map = {
        "PDFs lidos": "pdfs",
        "Comparações entre versões": "comparacoes",
        "Mudanças pareadas": "mudancas",
        "Fim de semana -> dia de semana": "fds_semana",
        "Dia de semana -> fim de semana": "semana_fds",
        "Dia de semana -> dia de semana": "semana_semana",
        "Fim de semana -> fim de semana": "fds_fds",
    }
    stats = {key: 0 for key in patterns}
    for row in resumo:
        if len(row) < 2:
            continue
        label = str(row[0]).strip()
        key = label_map.get(label)
        if key:
            stats[key] = parse_int(row[1])
    return stats


def service_rows() -> list[dict[str, str]]:
    rows = read_csv_dicts(SALDO)
    return sorted(rows, key=lambda item: parse_int(item.get("total_servicos")), reverse=True)


def top_change_rows() -> list[dict[str, str]]:
    rows = read_stats_rows(MUDANCAS_PESSOA, "Mudancas por pessoa")
    return sorted(rows, key=lambda item: parse_int(item.get("mudancas_total")), reverse=True)


def changes_by_month() -> list[tuple[str, int]]:
    grouped: Counter[str] = Counter()
    for row in read_stats_rows(RESUMO_ALTERACAO, "Resumo por alteracao"):
        mes = str(row.get("mes", "")).strip().title()
        if mes:
            grouped[mes] += parse_int(row.get("mudancas_pareadas"))
    return grouped.most_common()


def availability_by_month() -> tuple[int, list[tuple[str, int, int]], list[tuple[str, int]]]:
    rows = read_csv_dicts(PESSOAS_AUSENCIAS)
    names = {row.get("nome", "").strip() for row in rows if row.get("nome", "").strip()}
    year = 2026
    month_data: list[tuple[str, int, int]] = []
    motives: Counter[str] = Counter()

    for month in range(1, 13):
        first = date(year, month, 1)
        last = date(year, month, calendar.monthrange(year, month)[1])
        unavailable: set[str] = set()
        for row in rows:
            name = row.get("nome", "").strip()
            start = parse_date_br(row.get("ausencia_inicio"))
            end = parse_date_br(row.get("ausencia_fim")) or date(9999, 12, 31)
            if name and start and start <= last and end >= first:
                unavailable.add(name)
                motive = (row.get("motivo") or "não informado").strip().lower()
                motives[motive] += 1
        month_data.append((calendar.month_abbr[month].upper(), len(names) - len(unavailable), len(unavailable)))

    return len(names), month_data, motives.most_common(6)


def set_background(slide, color: RGBColor = BRANCO) -> None:
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_title(slide, title: str, subtitle: str | None = None) -> None:
    box = slide.shapes.add_textbox(Inches(0.62), Inches(0.35), Inches(12.0), Inches(0.6))
    tf = box.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = title
    p.font.bold = True
    p.font.size = Pt(27)
    p.font.color.rgb = AZUL_ESCURO
    if subtitle:
        sub = slide.shapes.add_textbox(Inches(0.65), Inches(0.92), Inches(11.8), Inches(0.32))
        stf = sub.text_frame
        stf.clear()
        sp = stf.paragraphs[0]
        sp.text = subtitle
        sp.font.size = Pt(11)
        sp.font.color.rgb = CINZA_MUTED


def add_footer(slide, number: int) -> None:
    box = slide.shapes.add_textbox(Inches(0.6), Inches(7.06), Inches(12.1), Inches(0.22))
    tf = box.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = f"Escala de serviço | estatísticas, disponibilidade e critérios | {number:02d}"
    p.font.size = Pt(8)
    p.font.color.rgb = RGBColor(126, 137, 150)
    p.alignment = PP_ALIGN.RIGHT


def add_bullets(slide, bullets: list[str], x: float, y: float, w: float, h: float, size: int = 18) -> None:
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    for index, bullet in enumerate(bullets):
        p = tf.paragraphs[0] if index == 0 else tf.add_paragraph()
        p.text = bullet
        p.font.size = Pt(size)
        p.font.color.rgb = CINZA_TEXTO
        p.space_after = Pt(8)


def add_callout(slide, text: str, x: float, y: float, w: float, h: float, color: RGBColor = AZUL_CLARO) -> None:
    shape = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.color.rgb = CINZA_MEDIO
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(15)
    p.font.bold = True
    p.font.color.rgb = AZUL_ESCURO
    p.alignment = PP_ALIGN.CENTER


def add_metric(slide, title: str, value: str, x: float, y: float, w: float, accent: RGBColor) -> None:
    shape = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(1.22))
    shape.fill.solid()
    shape.fill.fore_color.rgb = BRANCO
    shape.line.color.rgb = CINZA_MEDIO
    tf = shape.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = value
    p.font.bold = True
    p.font.size = Pt(28)
    p.font.color.rgb = accent
    p.alignment = PP_ALIGN.CENTER
    p2 = tf.add_paragraph()
    p2.text = title
    p2.font.size = Pt(10)
    p2.font.color.rgb = CINZA_TEXTO
    p2.alignment = PP_ALIGN.CENTER


def add_column_chart(slide, categories: list[str], values: list[int], x: float, y: float, w: float, h: float, title: str = "Total") -> None:
    if not categories:
        add_callout(slide, "Sem dados disponíveis para gerar este gráfico.", x, y + 1.5, w, 0.8)
        return
    data = CategoryChartData()
    data.categories = categories
    data.add_series(title, values)
    chart = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(x), Inches(y), Inches(w), Inches(h), data).chart
    chart.has_legend = False
    chart.value_axis.has_major_gridlines = True
    chart.value_axis.tick_labels.font.size = Pt(8)
    chart.category_axis.tick_labels.font.size = Pt(8)
    series = chart.series[0]
    series.format.fill.solid()
    series.format.fill.fore_color.rgb = AZUL
    series.has_data_labels = True
    series.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
    series.data_labels.font.size = Pt(8)


def add_bar_chart(slide, categories: list[str], values: list[int], x: float, y: float, w: float, h: float, color: RGBColor = AZUL) -> None:
    if not categories:
        add_callout(slide, "Sem dados disponíveis para gerar este gráfico.", x, y + 1.5, w, 0.8)
        return
    data = CategoryChartData()
    data.categories = categories
    data.add_series("Total", values)
    chart = slide.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, Inches(x), Inches(y), Inches(w), Inches(h), data).chart
    chart.has_legend = False
    chart.value_axis.tick_labels.font.size = Pt(8)
    chart.category_axis.tick_labels.font.size = Pt(8)
    series = chart.series[0]
    series.format.fill.solid()
    series.format.fill.fore_color.rgb = color
    series.has_data_labels = True
    series.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
    series.data_labels.font.size = Pt(8)


def add_stacked_column_chart(slide, categories: list[str], series_values: list[tuple[str, list[int], RGBColor]], x: float, y: float, w: float, h: float) -> None:
    if not categories:
        add_callout(slide, "Sem dados disponíveis para gerar este gráfico.", x, y + 1.5, w, 0.8)
        return
    data = CategoryChartData()
    data.categories = categories
    for name, values, _color in series_values:
        data.add_series(name, values)
    chart = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, Inches(x), Inches(y), Inches(w), Inches(h), data).chart
    chart.has_legend = True
    chart.legend.position = 2
    chart.legend.include_in_layout = False
    chart.value_axis.tick_labels.font.size = Pt(8)
    chart.category_axis.tick_labels.font.size = Pt(8)
    for index, (_name, _values, color) in enumerate(series_values):
        chart.series[index].format.fill.solid()
        chart.series[index].format.fill.fore_color.rgb = color


def add_table(slide, headers: list[str], rows: list[list[str]], x: float, y: float, w: float, h: float, font_size: int = 8) -> None:
    table_shape = slide.shapes.add_table(len(rows) + 1, len(headers), Inches(x), Inches(y), Inches(w), Inches(h))
    table = table_shape.table
    for col, header in enumerate(headers):
        cell = table.cell(0, col)
        cell.text = header
        cell.fill.solid()
        cell.fill.fore_color.rgb = AZUL
        p = cell.text_frame.paragraphs[0]
        p.font.bold = True
        p.font.size = Pt(font_size)
        p.font.color.rgb = BRANCO
    for row_index, row in enumerate(rows, start=1):
        for col, value in enumerate(row):
            cell = table.cell(row_index, col)
            cell.text = value
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor(250, 252, 254) if row_index % 2 else BRANCO
            p = cell.text_frame.paragraphs[0]
            p.font.size = Pt(font_size)
            p.font.color.rgb = CINZA_TEXTO


def add_slide(prs: Presentation, title: str, subtitle: str | None = None) -> tuple[object, int]:
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide)
    add_title(slide, title, subtitle)
    return slide, len(prs.slides)


def add_footed(slide, number: int) -> None:
    add_footer(slide, number)


def add_flow_step(slide, number: str, title: str, text: str, x: float, y: float, w: float = 2.0) -> None:
    circle = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.OVAL, Inches(x), Inches(y), Inches(0.45), Inches(0.45))
    circle.fill.solid()
    circle.fill.fore_color.rgb = AZUL
    circle.line.color.rgb = AZUL
    ctf = circle.text_frame
    ctf.clear()
    cp = ctf.paragraphs[0]
    cp.text = number
    cp.font.bold = True
    cp.font.size = Pt(12)
    cp.font.color.rgb = BRANCO
    cp.alignment = PP_ALIGN.CENTER

    box = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, Inches(x + 0.52), Inches(y - 0.08), Inches(w), Inches(0.92))
    box.fill.solid()
    box.fill.fore_color.rgb = CINZA_CLARO
    box.line.color.rgb = CINZA_MEDIO
    tf = box.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = title
    p.font.bold = True
    p.font.size = Pt(11)
    p.font.color.rgb = AZUL_ESCURO
    p2 = tf.add_paragraph()
    p2.text = text
    p2.font.size = Pt(8)
    p2.font.color.rgb = CINZA_TEXTO


def build_presentation() -> None:
    stats = extract_report_stats()
    services = service_rows()
    changes_people = top_change_rows()
    availability_total, availability, motives = availability_by_month()
    month_changes = changes_by_month()
    escala = read_csv_dicts(ESCALA_EXEMPLO)

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    cover = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(cover, CINZA_CLARO)
    band = cover.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(1.25))
    band.fill.solid()
    band.fill.fore_color.rgb = AZUL_ESCURO
    band.line.fill.background()
    title = cover.shapes.add_textbox(Inches(0.75), Inches(2.0), Inches(11.6), Inches(1.0))
    tf = title.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = "Escala de Serviço"
    p.font.bold = True
    p.font.size = Pt(46)
    p.font.color.rgb = AZUL_ESCURO
    sub = cover.shapes.add_textbox(Inches(0.8), Inches(3.05), Inches(11.6), Inches(0.8))
    stf = sub.text_frame
    stf.clear()
    sp = stf.paragraphs[0]
    sp.text = "Estatísticas, disponibilidade do pessoal e proposta de melhoria"
    sp.font.size = Pt(22)
    sp.font.color.rgb = CINZA_TEXTO
    add_callout(cover, "Briefing para tomada de decisão", 0.82, 4.45, 4.0, 0.75, BRANCO)
    add_footed(cover, 1)

    slide, n = add_slide(prs, "Mensagem central")
    add_bullets(
        slide,
        [
            "A escala precisa ser entendida como processo de gestão: mede carga, disponibilidade, alterações e compensações.",
            "Os dados mostram que mudanças de serviço têm impacto real e precisam de critério rastreável.",
            "A proposta mantém a flexibilidade necessária, mas registra a decisão e reduz a percepção de subjetividade.",
        ],
        0.95,
        1.65,
        11.3,
        3.5,
        22,
    )
    add_footed(slide, n)

    slide, n = add_slide(prs, "Resumo dos dados analisados", "Números extraídos dos relatórios existentes")
    add_metric(slide, "PDFs/versões lidos", str(stats["pdfs"]), 0.75, 1.65, 2.7, AZUL)
    add_metric(slide, "Comparações entre versões", str(stats["comparacoes"]), 3.75, 1.65, 2.7, VERDE)
    add_metric(slide, "Mudanças pareadas", str(stats["mudancas"]), 6.75, 1.65, 2.7, LARANJA)
    add_metric(slide, "Militares na base atual", str(availability_total), 9.75, 1.65, 2.7, AZUL_ESCURO)
    add_callout(slide, "Inserir aqui, se desejar, um recorte do relatório consolidado: saida_estatistica/relatorio.md", 1.1, 4.15, 11.0, 0.9)
    add_footed(slide, n)

    slide, n = add_slide(prs, "Quantos serviços cada um deu", "Saldo consolidado disponível: total por militar")
    top_services = services[:14]
    add_bar_chart(
        slide,
        [row.get("nome", "")[:22] for row in reversed(top_services)],
        [parse_int(row.get("total_servicos")) for row in reversed(top_services)],
        0.82,
        1.35,
        11.85,
        5.35,
        AZUL,
    )
    add_footed(slide, n)

    slide, n = add_slide(prs, "Serviço comum x fim de semana/feriado", "Separação por categoria de dia")
    top_split = services[:12]
    add_stacked_column_chart(
        slide,
        [row.get("nome", "")[:12] for row in top_split],
        [
            ("Dia de semana", [parse_int(row.get("servico_dia_semana")) for row in top_split], AZUL),
            ("Fim semana/feriado", [parse_int(row.get("servico_fim_semana_feriado")) for row in top_split], LARANJA),
        ],
        0.75,
        1.35,
        11.95,
        4.95,
    )
    add_callout(slide, "Ponto de decisão: fim de semana/feriado deve ter compensação separada de dia útil.", 1.2, 6.25, 10.9, 0.52)
    add_footed(slide, n)

    slide, n = add_slide(prs, "Planilha recomendada: saldo individual", "Use este slide para exibir a memória de cálculo")
    rows = []
    for row in services[:10]:
        rows.append(
            [
                row.get("nome", ""),
                row.get("grupo", ""),
                row.get("total_servicos", "0"),
                row.get("analista_dia", "0"),
                row.get("operador_dia", "0"),
                row.get("analista_noite", "0"),
                row.get("credito_a_compensar", "0"),
                row.get("debito_teorico", "0"),
            ]
        )
    add_table(
        slide,
        ["Nome", "Grupo", "Total", "AD", "OD", "AN", "Crédito", "Débito"],
        rows,
        0.55,
        1.45,
        12.25,
        4.85,
        8,
    )
    add_callout(slide, "Planilha a inserir/anexar: saldo_bimestre_2026_05_06.csv", 2.3, 6.35, 8.7, 0.45, AZUL_CLARO)
    add_footed(slide, n)

    slide, n = add_slide(prs, "Mudanças de serviço ao longo do ano", "Volume por mês/alteração legível")
    if month_changes:
        add_column_chart(
            slide,
            [item[0][:10] for item in month_changes],
            [item[1] for item in month_changes],
            0.75,
            1.35,
            11.9,
            4.8,
            "Mudanças",
        )
    add_callout(slide, "Planilha de origem: saida_estatistica/resumo_por_alteracao.csv", 2.3, 6.28, 8.7, 0.5)
    add_footed(slide, n)

    slide, n = add_slide(prs, "Tipos de mudança", "Nem toda alteração tem o mesmo impacto")
    add_column_chart(
        slide,
        ["FDS -> semana", "Semana -> FDS", "Semana -> semana", "FDS -> FDS"],
        [stats["fds_semana"], stats["semana_fds"], stats["semana_semana"], stats["fds_fds"]],
        0.85,
        1.4,
        11.75,
        4.95,
        "Transições",
    )
    add_footed(slide, n)

    slide, n = add_slide(prs, "Militares mais impactados por mudanças", "Top registros por quantidade de alterações pareadas")
    top_changes = changes_people[:12]
    add_bar_chart(
        slide,
        [row.get("pessoa", "")[:22] for row in reversed(top_changes)],
        [parse_int(row.get("mudancas_total")) for row in reversed(top_changes)],
        0.85,
        1.35,
        11.75,
        5.25,
        LARANJA,
    )
    add_footed(slide, n)

    slide, n = add_slide(prs, "Disponibilidade reduzida do pessoal", "Efetivo nominal x efetivo indisponível por mês")
    categories = [item[0] for item in availability]
    available = [item[1] for item in availability]
    unavailable = [item[2] for item in availability]
    add_stacked_column_chart(
        slide,
        categories,
        [
            ("Disponíveis", available, VERDE),
            ("Indisponíveis", unavailable, VERMELHO),
        ],
        0.75,
        1.35,
        11.9,
        4.95,
    )
    add_callout(slide, "Planilha de origem: pessoas.csv", 3.2, 6.32, 6.9, 0.48)
    add_footed(slide, n)

    slide, n = add_slide(prs, "Motivos que reduzem disponibilidade", "Principais registros na base de ausências")
    if motives:
        add_bar_chart(
            slide,
            [motive.title()[:26] for motive, _count in reversed(motives)],
            [count for _motive, count in reversed(motives)],
            0.85,
            1.35,
            11.75,
            4.95,
            VERMELHO,
        )
    add_callout(slide, "Use este slide para explicar que a escala trabalha com efetivo disponível, não apenas com efetivo nominal.", 1.35, 6.28, 10.6, 0.52)
    add_footed(slide, n)

    slide, n = add_slide(prs, "Benefícios de melhorar a escala")
    add_bullets(
        slide,
        [
            "Mais previsibilidade para o pessoal e para a chefia.",
            "Redução de questionamentos, porque a decisão passa a ter memória objetiva.",
            "Distribuição mais equilibrada entre funções, dias úteis e fins de semana/feriados.",
            "Melhor aproveitamento do efetivo realmente disponível.",
            "Menos retrabalho administrativo após a publicação da escala.",
        ],
        0.95,
        1.45,
        11.4,
        4.7,
        20,
    )
    add_footed(slide, n)

    slide, n = add_slide(prs, "Benefício das mudanças na escala", "Alterações continuam possíveis, mas passam a ser controladas")
    add_callout(slide, "Antes: alteração pontual pode gerar reorganização em cadeia", 0.9, 1.6, 5.3, 1.15, RGBColor(252, 232, 225))
    add_callout(slide, "Depois: substituição pontual + registro do impacto no saldo", 7.05, 1.6, 5.3, 1.15, RGBColor(228, 242, 233))
    add_bullets(
        slide,
        [
            "A mudança necessária deixa de ser exceção informal e passa a ser evento registrável.",
            "O impacto é compensado na categoria correta: dia útil com dia útil; fim de semana/feriado com fim de semana/feriado.",
            "A escala publicada permanece estável sempre que for possível substituir apenas o dia afetado.",
        ],
        1.0,
        3.35,
        11.2,
        2.2,
        18,
    )
    add_footed(slide, n)

    slide, n = add_slide(prs, "Como será a escala", "Exemplo de visualização mensal gerada")
    escala_rows = []
    for row in escala[:10]:
        escala_rows.append(
            [
                row.get("data", ""),
                row.get("grupo", ""),
                row.get("tipo_dia", "").replace("_", " "),
                row.get("analista_dia", ""),
                row.get("operador_dia", ""),
                row.get("analista_noite", ""),
            ]
        )
    add_table(slide, ["Data", "Grupo", "Tipo", "Analista dia", "Operador dia", "Analista noite"], escala_rows, 0.35, 1.35, 12.65, 5.2, 7)
    add_callout(slide, "Planilha de exemplo: escala_2026_07.csv", 3.55, 6.55, 6.2, 0.42, AZUL_CLARO)
    add_footed(slide, n)

    slide, n = add_slide(prs, "Fluxo geral de decisão", "Passo a passo que transforma a base de dados em escala")
    steps = [
        ("1", "Base oficial", "pessoal, ausências e feriados"),
        ("2", "Tipo do dia", "dia útil ou FDS/feriado"),
        ("3", "Grupo A/B/C", "sequência fixa"),
        ("4", "Disponibilidade", "remove ausentes e restritos"),
        ("5", "Combinações", "AD, OD e AN"),
        ("6", "Saldo", "menor carga ajustada"),
        ("7", "Funções", "equilíbrio por posto"),
        ("8", "Registro", "escala e saldo"),
    ]
    positions = [(0.55, 1.55), (3.55, 1.55), (6.55, 1.55), (9.55, 1.55), (0.55, 3.75), (3.55, 3.75), (6.55, 3.75), (9.55, 3.75)]
    for (num, title_text, text), (x, y) in zip(steps, positions):
        add_flow_step(slide, num, title_text, text, x, y, 2.2)
    add_footed(slide, n)

    slide, n = add_slide(prs, "Passo 1: base oficial")
    add_bullets(
        slide,
        [
            "A relação de integrantes, grupos, ausências e restrições vem de pessoas.csv.",
            "Os feriados considerados vêm de feriados.csv.",
            "A decisão fica vinculada a dados conhecidos antes da geração da escala.",
        ],
        0.95,
        1.45,
        6.0,
        3.2,
        18,
    )
    add_callout(slide, "Inserir recorte da planilha pessoas.csv", 7.25, 1.55, 4.85, 1.0)
    add_callout(slide, "Destacar colunas: grupo, ausência, motivo e restrições", 7.25, 3.0, 4.85, 1.0)
    add_footed(slide, n)

    slide, n = add_slide(prs, "Passo 2: grupo do dia")
    add_callout(slide, "A", 1.4, 1.7, 1.0, 0.85, AZUL_CLARO)
    add_callout(slide, "B", 2.7, 1.7, 1.0, 0.85, RGBColor(230, 242, 233))
    add_callout(slide, "C", 4.0, 1.7, 1.0, 0.85, RGBColor(252, 239, 224))
    add_callout(slide, "A", 5.3, 1.7, 1.0, 0.85, AZUL_CLARO)
    add_callout(slide, "B", 6.6, 1.7, 1.0, 0.85, RGBColor(230, 242, 233))
    add_callout(slide, "C", 7.9, 1.7, 1.0, 0.85, RGBColor(252, 239, 224))
    add_bullets(
        slide,
        [
            "A sequência A, B, C é fixa.",
            "Ausência, férias, destaque ou dispensa não mudam o grupo responsável pelo dia.",
            "Quando houver escala anterior, o mês seguinte continua a sequência do último dia usado.",
        ],
        1.05,
        3.25,
        11.1,
        2.2,
        18,
    )
    add_footed(slide, n)

    slide, n = add_slide(prs, "Passo 3: disponibilidade e restrições")
    add_table(
        slide,
        ["Exemplo", "Resultado"],
        [
            ["Grupo responsável pelo dia", "Grupo B"],
            ["Integrantes do grupo", "Todos os cadastrados no grupo"],
            ["Ausentes no período", "Removidos da escolha"],
            ["Restrição de função/dia", "Aplicada antes da combinação"],
            ["Candidatos finais", "Somente os disponíveis e compatíveis"],
        ],
        1.1,
        1.55,
        11.1,
        3.4,
        12,
    )
    add_callout(slide, "Decisão: ninguém é escolhido antes de passar pelos filtros objetivos.", 1.8, 5.65, 9.7, 0.65)
    add_footed(slide, n)

    slide, n = add_slide(prs, "Passo 4: escolha dos escalados")
    add_table(
        slide,
        ["Combinação", "AD", "OD", "AN", "Maior saldo", "Soma saldos", "Decisão"],
        [
            ["1", "Militar A", "Militar B", "Militar C", "5", "12", ""],
            ["2", "Militar D", "Militar E", "Militar F", "4", "11", "Escolhida"],
            ["3", "Militar G", "Militar H", "Militar I", "5", "10", ""],
        ],
        0.75,
        1.55,
        11.85,
        2.2,
        10,
    )
    add_bullets(
        slide,
        [
            "Primeiro a combinação precisa ser válida.",
            "Depois é priorizada a redução do maior total ajustado.",
            "Persistindo empate, usa-se menor soma de saldos, menor total mensal e antiguidade da planilha.",
        ],
        1.0,
        4.35,
        11.1,
        1.7,
        17,
    )
    add_footed(slide, n)

    slide, n = add_slide(prs, "Passo 5: distribuição das funções")
    add_bullets(
        slide,
        [
            "A escolha não considera apenas quem vai servir, mas também em qual função.",
            "Prioridade de equilíbrio: Analista noite, Operador dia e Analista dia.",
            "Restrições de analista, operador, diurno e noturno são respeitadas antes da decisão final.",
        ],
        0.95,
        1.45,
        6.4,
        3.3,
        18,
    )
    add_callout(slide, "Inserir gráfico por função: AD x OD x AN por militar", 7.45, 1.55, 4.65, 1.0)
    add_callout(slide, "Origem: saldo_bimestre_2026_05_06.csv", 7.45, 3.0, 4.65, 0.75)
    add_footed(slide, n)

    slide, n = add_slide(prs, "Passo 6: saldo e compensação")
    add_callout(slide, "Dia útil compensa dia útil", 1.0, 1.55, 4.9, 1.0, RGBColor(230, 242, 233))
    add_callout(slide, "Fim de semana/feriado compensa fim de semana/feriado", 7.0, 1.55, 4.9, 1.0, RGBColor(252, 239, 224))
    add_bullets(
        slide,
        [
            "O crédito anterior reduz prioridade até compensar o excesso.",
            "O débito aproveitável pode aumentar prioridade quando não houver impedimento formal.",
            "Ausência formal não vira dívida automática.",
        ],
        1.0,
        3.25,
        11.2,
        2.2,
        18,
    )
    add_footed(slide, n)

    slide, n = add_slide(prs, "Ciclo bimestral proposto")
    add_flow_step(slide, "1", "Mês 1", "contabiliza serviços", 0.85, 2.0, 2.2)
    add_flow_step(slide, "2", "Mês 2", "contabiliza serviços", 3.85, 2.0, 2.2)
    add_flow_step(slide, "3", "Consolidação", "fecha saldo bimestral", 6.85, 2.0, 2.2)
    add_flow_step(slide, "4", "Mês 3", "aplica compensação", 9.85, 2.0, 2.2)
    add_callout(slide, "Exemplo prático: maio + junho consolidam saldo; julho usa o saldo consolidado.", 1.7, 4.65, 9.9, 0.7)
    add_footed(slide, n)

    slide, n = add_slide(prs, "Encaminhamento para decisão")
    add_bullets(
        slide,
        [
            "Aprovar os critérios antes da próxima geração de escala.",
            "Validar a base oficial de pessoal, ausências, feriados e restrições.",
            "Publicar a escala com a respectiva memória de saldo.",
            "Tratar ausência superveniente como substituição pontual, sem refazer toda a escala.",
            "Reavaliar os resultados após o primeiro ciclo bimestral.",
        ],
        0.95,
        1.45,
        11.2,
        4.2,
        20,
    )
    add_footed(slide, n)

    prs.save(ARQUIVO_PPTX)
    print(f"Apresentação gerada: {ARQUIVO_PPTX}")
    print(f"Total de slides: {len(prs.slides)}")


if __name__ == "__main__":
    build_presentation()
