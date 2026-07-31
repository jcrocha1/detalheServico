#!/usr/bin/env python3
from __future__ import annotations

import argparse
import calendar
import datetime as dt
import re
import statistics
import unicodedata
from collections import Counter, defaultdict
from dataclasses import dataclass
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape


BASE_DIR = Path("detalhe")
DEFAULT_XLSX = BASE_DIR / "detalheServico2025.xlsx"
DEFAULT_NUMBERS = BASE_DIR / "detalheServico2025.numbers"
OUT_DIR = Path("contServico")
OUT_XLSX = "contServico25.xlsx"
YEAR_DEFAULT = 2025

MONTHS = {
    "JANEIRO": 1,
    "FEVEREIRO": 2,
    "MARCO": 3,
    "MARÇO": 3,
    "ABRIL": 4,
    "MAIO": 5,
    "JUNHO": 6,
    "JULHO": 7,
    "AGOSTO": 8,
    "SETEMBRO": 9,
    "OUTUBRO": 10,
    "NOVEMBRO": 11,
    "DEZEMBRO": 12,
}

MONTH_NAMES = {
    1: "JANEIRO",
    2: "FEVEREIRO",
    3: "MARÇO",
    4: "ABRIL",
    5: "MAIO",
    6: "JUNHO",
    7: "JULHO",
    8: "AGOSTO",
    9: "SETEMBRO",
    10: "OUTUBRO",
    11: "NOVEMBRO",
    12: "DEZEMBRO",
}

SECTION_NAMES = {"SUPERVISOR", "AUXILIAR", "DIGITADOR"}
DEFAULT_AVAILABLE_STATUSES = {"", "X", "T"}
DEFAULT_SERVICE_STATUSES = {"X", "T"}
EMPTY_EQUIVALENT_STATUSES = {"FG", "T AUX"}
SERVICE_STATUSES = {"X", "T"}
ACCOMPANYING_STATUSES = {"A", "AC", "AC-P"}
OUT_OF_REST_STATUSES = {
    "F",
    "MD",
    "DN",
    "//",
    "DT",
    "BH",
    "L",
    "LP",
    "C",
    "CP",
}
EXIT_STATUSES = {"-", "BH"}
IGNORED_STATUS_FOR_STATS = {"//"}
UNAVAILABILITY_REASONS = {
    "A": "Acompanhando",
    "AC": "Acompanhando",
    "AC-P": "Acompanhando com pernoite",
    "F": "Ferias",
    "MD": "Motivo medico",
    "DN": "Destaque em navio",
    "DT": "Destaque",
    "//": "Fora da OM/escala",
    "-": "Em outra subescala",
    "BH": "Servico da Base de Hidrografia",
    "L": "Luto",
    "LP": "Licenca paternidade",
    "C": "Curso",
    "CP": "Curso de aperfeicoamento",
    "V": "Codigo V",
}
LEGACY_OUTPUTS = {
    "servicos_por_pessoa_mes.csv",
    "servicos_por_funcao_mes.csv",
    "disponibilidade_por_pessoa_mes.csv",
    "status_por_pessoa_ano.csv",
    "regime_medio.csv",
    "eventos_servico.csv",
    "relatorio.md",
}

NS = {
    "a": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}


@dataclass(frozen=True)
class Person:
    section: str
    row: int
    rank: str
    name: str


@dataclass(frozen=True)
class CellRecord:
    date: dt.date
    month: int
    section: str
    rank: str
    name: str
    status: str


@dataclass(frozen=True)
class SheetData:
    name: str
    rows: list[dict[str, object]]
    fields: list[str]


def strip_accents(text: str) -> str:
    return "".join(
        char
        for char in unicodedata.normalize("NFD", text)
        if unicodedata.category(char) != "Mn"
    )


def normalize_text(value: object) -> str:
    text = unicodedata.normalize("NFC", str(value or ""))
    return re.sub(r"\s+", " ", text).strip()


def normalize_status(value: object) -> str:
    status = normalize_text(value).upper()
    if status == "A":
        return "AC"
    if status in {"SVÇ BHMN", "SVC BHMN", "BHMN"}:
        return "BH"
    if status.startswith("T AUX"):
        return ""
    return "" if status in EMPTY_EQUIVALENT_STATUSES else status


def column_index(cell_ref: str) -> int:
    match = re.match(r"([A-Z]+)", cell_ref)
    if not match:
        raise ValueError(f"Referência de célula inválida: {cell_ref}")
    number = 0
    for char in match.group(1):
        number = number * 26 + ord(char) - ord("A") + 1
    return number


def shared_strings(zip_file: ZipFile) -> list[str]:
    try:
        root = ET.fromstring(zip_file.read("xl/sharedStrings.xml"))
    except KeyError:
        return []
    strings = []
    for item in root.findall("a:si", NS):
        strings.append("".join(node.text or "" for node in item.findall(".//a:t", NS)))
    return strings


def cell_value(cell: ET.Element, strings: list[str]) -> str:
    cell_type = cell.attrib.get("t")
    if cell_type == "inlineStr":
        return "".join(node.text or "" for node in cell.findall(".//a:t", NS))

    value_node = cell.find("a:v", NS)
    if value_node is None or value_node.text is None:
        return ""

    value = value_node.text
    if cell_type == "s":
        return strings[int(value)]
    return value


def read_sheet_rows(xlsx_path: Path, sheet_name: str | None = None) -> dict[int, dict[int, str]]:
    with ZipFile(xlsx_path) as zip_file:
        strings = shared_strings(zip_file)
        workbook = ET.fromstring(zip_file.read("xl/workbook.xml"))
        rels = ET.fromstring(zip_file.read("xl/_rels/workbook.xml.rels"))
        targets = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels}

        selected_target = None
        sheets_node = workbook.find("a:sheets", NS)
        sheets = list(sheets_node) if sheets_node is not None else []
        for sheet in sheets:
            name = sheet.attrib["name"]
            rel_id = sheet.attrib[f"{{{NS['r']}}}id"]
            if sheet_name is None and "Tabela 1" in name and not name.endswith("-1"):
                selected_target = targets[rel_id]
                break
            if sheet_name and name == sheet_name:
                selected_target = targets[rel_id]
                break

        if selected_target is None:
            if not sheets:
                raise ValueError("Não encontrei abas no arquivo Excel.")
            fallback_sheet = sheets[1] if len(sheets) > 1 else sheets[0]
            selected_target = targets[fallback_sheet.attrib[f"{{{NS['r']}}}id"]]

        sheet_path = "xl/" + selected_target.lstrip("/")
        root = ET.fromstring(zip_file.read(sheet_path))

    rows: dict[int, dict[int, str]] = {}
    for row in root.findall(".//a:sheetData/a:row", NS):
        row_number = int(row.attrib["r"])
        values: dict[int, str] = {}
        for cell in row.findall("a:c", NS):
            values[column_index(cell.attrib["r"])] = normalize_text(
                cell_value(cell, strings)
            )
        rows[row_number] = values
    return rows


def numeric_day(value: str) -> int | None:
    if not value:
        return None
    try:
        number = int(float(value))
    except ValueError:
        return None
    if 1 <= number <= 31:
        return number
    return None


def month_starts(rows: dict[int, dict[int, str]]) -> list[tuple[int, int]]:
    header = rows.get(1, {})
    days = rows.get(2, {})
    starts = []

    for col, value in sorted(days.items()):
        if numeric_day(value) != 1:
            continue
        month_name = normalize_status(header.get(col, ""))
        month = MONTHS.get(strip_accents(month_name))
        if month:
            starts.append((month, col))

    if not starts:
        raise ValueError("Não encontrei os inícios dos meses na linha 2 da tabela.")
    return starts


def build_date_columns(
    rows: dict[int, dict[int, str]], year: int
) -> dict[int, dt.date]:
    columns: dict[int, dt.date] = {}
    starts = month_starts(rows)

    for month, start_col in starts:
        _, days_in_month = calendar.monthrange(year, month)
        for offset in range(days_in_month):
            col = start_col + offset
            day = numeric_day(rows.get(2, {}).get(col, ""))
            if day != offset + 1:
                continue
            columns[col] = dt.date(year, month, day)

    return columns


def discover_people(rows: dict[int, dict[int, str]]) -> list[Person]:
    people = []
    section = ""

    for row_number in sorted(rows):
        rank = normalize_text(rows[row_number].get(1, ""))
        name = normalize_text(rows[row_number].get(2, ""))
        section_candidate = strip_accents(rank.upper()).strip()

        if section_candidate in SECTION_NAMES:
            section = section_candidate
            continue

        if section and rank and name:
            people.append(Person(section=section, row=row_number, rank=rank, name=name))

    if not people:
        raise ValueError("Não encontrei pessoas nas colunas A/B da tabela.")
    return people


def extract_records(rows: dict[int, dict[int, str]], year: int) -> list[CellRecord]:
    date_by_column = build_date_columns(rows, year)
    records = []

    for person in discover_people(rows):
        values = rows.get(person.row, {})
        for col, day in sorted(date_by_column.items()):
            records.append(
                CellRecord(
                    date=day,
                    month=day.month,
                    section=person.section,
                    rank=person.rank,
                    name=person.name,
                    status=normalize_status(values.get(col, "")),
                )
            )
    return records


def percent(part: int, total: int) -> str:
    return decimal_comma(part / total * 100, 1) + "%" if total else "0,0%"


def decimal_comma(value: float, digits: int = 2) -> str:
    return f"{value:.{digits}f}".replace(".", ",")


def person_key(record: CellRecord) -> str:
    return record.name


def rank_for_name(records: list[CellRecord], name: str) -> str:
    ranks = sorted({record.rank for record in records if record.name == name})
    return " / ".join(ranks)


def sections_for_name(records: list[CellRecord], name: str) -> str:
    sections = sorted({record.section for record in records if record.name == name})
    return " / ".join(sections)


def status_label(status: str) -> str:
    return status if status else "VAZIO"


def reason_for_status(status: str) -> str:
    return UNAVAILABILITY_REASONS.get(status, "Outro motivo")


def is_service(status: str, service_statuses: set[str]) -> bool:
    return status in service_statuses


def is_rest_status(status: str) -> bool:
    return status == ""


def is_rest_day(statuses: list[str], service_statuses: set[str]) -> bool:
    statuses = effective_statuses_for_day(statuses)
    if not statuses:
        return False
    if any(is_service(status, service_statuses) for status in statuses):
        return False
    if any(status in ACCOMPANYING_STATUSES for status in statuses):
        return False
    if any(status in OUT_OF_REST_STATUSES for status in statuses):
        return False
    return any(is_rest_status(status) for status in statuses)


def daily_statuses_by_name(records: list[CellRecord]) -> dict[str, dict[dt.date, list[str]]]:
    daily: dict[str, dict[dt.date, list[str]]] = defaultdict(lambda: defaultdict(list))
    for record in records:
        daily[record.name][record.date].append(record.status)
    return daily


def effective_statuses_for_day(statuses: list[str]) -> list[str]:
    relevant = [status for status in statuses if status not in IGNORED_STATUS_FOR_STATS]
    if not relevant:
        return []

    not_dash = [status for status in relevant if status != "-"]
    if not_dash:
        return not_dash
    return relevant


def first_service_dates(
    records: list[CellRecord], service_statuses: set[str]
) -> dict[str, dt.date]:
    dates: dict[str, dt.date] = {}
    for record in sorted(records, key=lambda item: item.date):
        if is_service(record.status, service_statuses) and record.name not in dates:
            dates[record.name] = record.date
    return dates


def records_after_first_service(
    records: list[CellRecord], service_statuses: set[str]
) -> list[CellRecord]:
    first_dates = first_service_dates(records, service_statuses)
    return [
        record
        for record in records
        if record.name in first_dates and record.date >= first_dates[record.name]
    ]


def regime_for_name(
    dates: list[dt.date],
    daily_statuses: dict[dt.date, list[str]],
    service_statuses: set[str],
) -> tuple[int, float, float, str]:
    unique_dates = sorted(set(dates))
    if len(unique_dates) < 2:
        return len(unique_dates), 0.0, 0.0, ""

    calendar_intervals = []
    rest_intervals = []
    for previous, current in zip(unique_dates, unique_dates[1:]):
        calendar_intervals.append((current - previous).days)
        rest_count = 0
        day = previous + dt.timedelta(days=1)
        while day < current:
            if is_rest_day(daily_statuses.get(day, []), service_statuses):
                rest_count += 1
            day += dt.timedelta(days=1)
        rest_intervals.append(rest_count)

    average_days = statistics.mean(calendar_intervals)
    average_rest = statistics.mean(rest_intervals)
    label = f"{decimal_comma(average_rest, 1)}x1"
    return len(unique_dates), average_days, average_rest, label


def excel_column_name(number: int) -> str:
    name = ""
    while number:
        number, remainder = divmod(number - 1, 26)
        name = chr(ord("A") + remainder) + name
    return name


def excel_cell_ref(row: int, col: int) -> str:
    return f"{excel_column_name(col)}{row}"


def sheet_title(value: str) -> str:
    cleaned = re.sub(r"[\[\]:*?/\\]", " ", value).strip()
    return cleaned[:31] or "Planilha"


def xml_text(value: object) -> str:
    return escape(str(value), {'"': "&quot;"})


def is_number(value: object) -> bool:
    if isinstance(value, bool):
        return False
    if isinstance(value, int | float):
        return True
    return False


def worksheet_xml(sheet: SheetData) -> str:
    rows_xml = []
    table = [dict(zip(sheet.fields, sheet.fields, strict=True)), *sheet.rows]

    for row_number, row in enumerate(table, start=1):
        cells = []
        for col_number, field in enumerate(sheet.fields, start=1):
            value = row.get(field, "")
            ref = excel_cell_ref(row_number, col_number)
            style = ' s="1"' if row_number == 1 else ""
            if is_number(value):
                cells.append(f'<c r="{ref}"{style}><v>{value}</v></c>')
            else:
                cells.append(
                    f'<c r="{ref}" t="inlineStr"{style}>'
                    f"<is><t>{xml_text(value)}</t></is></c>"
                )
        rows_xml.append(f'<row r="{row_number}">{"".join(cells)}</row>')

    last_col = excel_column_name(max(len(sheet.fields), 1))
    last_row = max(len(table), 1)
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<dimension ref="A1:{last_col}{last_row}"/>'
        '<sheetViews><sheetView workbookViewId="0"/></sheetViews>'
        '<sheetFormatPr defaultRowHeight="15"/>'
        f'<sheetData>{"".join(rows_xml)}</sheetData>'
        '</worksheet>'
    )


def workbook_xml(sheets: list[SheetData]) -> str:
    sheet_entries = []
    used_names: Counter[str] = Counter()
    for index, sheet in enumerate(sheets, start=1):
        name = sheet_title(sheet.name)
        used_names[name] += 1
        if used_names[name] > 1:
            suffix = f" {used_names[name]}"
            name = f"{name[:31 - len(suffix)]}{suffix}"
        sheet_entries.append(
            f'<sheet name="{xml_text(name)}" sheetId="{index}" r:id="rId{index}"/>'
        )

    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<bookViews><workbookView/></bookViews>'
        f'<sheets>{"".join(sheet_entries)}</sheets>'
        '</workbook>'
    )


def workbook_rels_xml(sheet_count: int) -> str:
    rels = [
        (
            f'<Relationship Id="rId{index}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
            f'Target="worksheets/sheet{index}.xml"/>'
        )
        for index in range(1, sheet_count + 1)
    ]
    rels.append(
        f'<Relationship Id="rId{sheet_count + 1}" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
        'Target="styles.xml"/>'
    )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f'{"".join(rels)}'
        '</Relationships>'
    )


def content_types_xml(sheet_count: int) -> str:
    sheets = "".join(
        '<Override '
        f'PartName="/xl/worksheets/sheet{index}.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        for index in range(1, sheet_count + 1)
    )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/styles.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        f"{sheets}"
        '</Types>'
    )


def root_rels_xml() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        'Target="xl/workbook.xml"/>'
        '</Relationships>'
    )


def styles_xml() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="2">'
        '<font><sz val="11"/><name val="Calibri"/></font>'
        '<font><b/><sz val="11"/><name val="Calibri"/></font>'
        '</fonts>'
        '<fills count="1"><fill><patternFill patternType="none"/></fill></fills>'
        '<borders count="1"><border/></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="2">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>'
        '</cellXfs>'
        '</styleSheet>'
    )


def write_xlsx(path: Path, sheets: list[SheetData]) -> None:
    with ZipFile(path, "w", ZIP_DEFLATED) as zip_file:
        zip_file.writestr("[Content_Types].xml", content_types_xml(len(sheets)))
        zip_file.writestr("_rels/.rels", root_rels_xml())
        zip_file.writestr("xl/workbook.xml", workbook_xml(sheets))
        zip_file.writestr("xl/_rels/workbook.xml.rels", workbook_rels_xml(len(sheets)))
        zip_file.writestr("xl/styles.xml", styles_xml())
        for index, sheet in enumerate(sheets, start=1):
            zip_file.writestr(f"xl/worksheets/sheet{index}.xml", worksheet_xml(sheet))


def cleanup_legacy_outputs(out_dir: Path) -> None:
    for filename in LEGACY_OUTPUTS:
        path = out_dir / filename
        if path.exists():
            path.unlink()


def service_rows(
    records: list[CellRecord], service_statuses: set[str]
) -> list[dict[str, object]]:
    by_person_month: Counter[tuple[str, int]] = Counter()
    by_person_year: Counter[str] = Counter()
    by_person_section_month: Counter[tuple[str, str, int]] = Counter()

    for record in records:
        if not is_service(record.status, service_statuses):
            continue
        by_person_month[(record.name, record.month)] += 1
        by_person_year[record.name] += 1
        by_person_section_month[(record.name, record.section, record.month)] += 1

    monthly = []
    people = sorted({record.name for record in records})
    for name in people:
        row: dict[str, object] = {
            "graduacao": rank_for_name(records, name),
            "nome": name,
            "funcoes": sections_for_name(records, name),
            "total_ano": by_person_year[name],
        }
        for month in range(1, 13):
            row[MONTH_NAMES[month]] = by_person_month[(name, month)]
        monthly.append(row)

    by_section = [
        {
            "graduacao": rank_for_name(records, name),
            "nome": name,
            "funcao": section,
            "mes": MONTH_NAMES[month],
            "servicos": count,
        }
        for (name, section, month), count in sorted(
            by_person_section_month.items(), key=lambda item: (item[0][0], item[0][2])
        )
    ]
    return monthly, by_section


def availability_rows(
    records: list[CellRecord], available_statuses: set[str], service_statuses: set[str]
) -> tuple[list[dict[str, object]], list[dict[str, object]]]:
    daily = daily_statuses_by_name(records)
    by_person_month: dict[tuple[str, int], Counter[str]] = defaultdict(Counter)
    by_person_year: dict[str, Counter[str]] = defaultdict(Counter)
    status_by_person_year: dict[str, Counter[str]] = defaultdict(Counter)
    all_statuses = sorted(
        {
            "VAZIO",
            "AC",
            "AC-P",
            "BH",
            "C",
            "CP",
            "DN",
            "DT",
            "F",
            "L",
            "LP",
            "MD",
            "T",
            "X",
            "-",
            *{status_label(record.status) for record in records},
        }
        - {"//"}
    )

    for name, by_date in daily.items():
        for day, statuses in by_date.items():
            statuses = effective_statuses_for_day(statuses)
            if not statuses:
                continue
            services = sum(1 for status in statuses if is_service(status, service_statuses))
            available = any(status in available_statuses for status in statuses)
            unavailable_statuses = [
                status for status in statuses if status not in available_statuses
            ]
            month_counter = by_person_month[(name, day.month)]
            year_counter = by_person_year[name]

            month_counter["dias_liquidos"] += 1
            year_counter["dias_liquidos"] += 1
            month_counter["servicos"] += services
            year_counter["servicos"] += services

            if available:
                month_counter["dias_disponiveis"] += 1
                year_counter["dias_disponiveis"] += 1
            else:
                month_counter["dias_indisponiveis"] += 1
                year_counter["dias_indisponiveis"] += 1

            for status in statuses:
                month_counter[status_label(status)] += 1
                year_counter[status_label(status)] += 1
                status_by_person_year[name][status_label(status)] += 1
            for status in unavailable_statuses:
                month_counter[f"motivo_{status_label(status)}"] += 1
                year_counter[f"motivo_{status_label(status)}"] += 1

    monthly = []
    yearly = []
    people = sorted({record.name for record in records})

    for name in people:
        for month in range(1, 13):
            counter = by_person_month[(name, month)]
            total = counter["dias_liquidos"]
            available = counter["dias_disponiveis"]
            services = counter["servicos"]
            monthly.append(
                {
                    "graduacao": rank_for_name(records, name),
                    "nome": name,
                    "mes": MONTH_NAMES[month],
                    "dias_liquidos": total,
                    "dias_disponiveis": available,
                    "percentual_disponivel": percent(available, total),
                    "servicos": services,
                    "percentual_servico_sobre_disponivel": percent(services, available),
                    "dias_indisponiveis": counter["dias_indisponiveis"],
                    "vazios": counter["VAZIO"],
                    "AC": counter["AC"],
                    "AC-P": counter["AC-P"],
                    "X": counter["X"],
                    "T": counter["T"],
                    "F": counter["F"],
                    "MD": counter["MD"],
                    "DN": counter["DN"],
                    "DT": counter["DT"],
                    "BH": counter["BH"],
                    "-": counter["-"],
                    "//": counter["//"],
                    "C": counter["C"],
                    "CP": counter["CP"],
                    "L": counter["L"],
                    "LP": counter["LP"],
                    "V": counter["V"],
                }
            )

        counter = by_person_year[name]
        status_counter = status_by_person_year[name]
        total = counter["dias_liquidos"]
        available = counter["dias_disponiveis"]
        services = counter["servicos"]
        row: dict[str, object] = {
            "graduacao": rank_for_name(records, name),
            "nome": name,
            "dias_liquidos": total,
            "dias_disponiveis": available,
            "percentual_disponivel": percent(available, total),
            "servicos": services,
            "percentual_servico_sobre_disponivel": percent(services, available),
            "dias_indisponiveis": counter["dias_indisponiveis"],
        }
        for status in all_statuses:
            row[status] = status_counter[status]
        yearly.append(row)

    return monthly, yearly


def regime_rows(
    records: list[CellRecord], service_statuses: set[str]
) -> tuple[list[dict[str, object]], dict[str, object]]:
    dates_by_person: dict[str, list[dt.date]] = defaultdict(list)
    daily_by_name = daily_statuses_by_name(records)
    all_rest_intervals = []
    all_calendar_intervals = []

    for record in records:
        if is_service(record.status, service_statuses):
            dates_by_person[record.name].append(record.date)

    rows = []
    for name, dates in sorted(dates_by_person.items()):
        count, average_days, average_rest, label = regime_for_name(
            dates, daily_by_name.get(name, {}), service_statuses
        )
        unique_dates = sorted(set(dates))
        for previous, current in zip(unique_dates, unique_dates[1:]):
            all_calendar_intervals.append((current - previous).days)
            rest_count = 0
            day = previous + dt.timedelta(days=1)
            while day < current:
                if is_rest_day(daily_by_name.get(name, {}).get(day, []), service_statuses):
                    rest_count += 1
                day += dt.timedelta(days=1)
            all_rest_intervals.append(rest_count)
        rows.append(
            {
                "graduacao": rank_for_name(records, name),
                "nome": name,
                "servicos_em_dias_distintos": count,
                "intervalo_medio_dias_corridos": decimal_comma(average_days, 2),
                "folgas_disponiveis_medias": decimal_comma(average_rest, 2),
                "regime_medio": label,
                "primeiro_servico": min(dates).isoformat() if dates else "",
                "ultimo_servico": max(dates).isoformat() if dates else "",
            }
        )

    if all_rest_intervals:
        average_days = statistics.mean(all_calendar_intervals)
        average_rest = statistics.mean(all_rest_intervals)
        label = f"{decimal_comma(average_rest, 1)}x1"
    else:
        average_days = 0.0
        average_rest = 0.0
        label = ""

    summary = {
        "pessoas_com_servico": len(dates_by_person),
        "intervalos_calculados": len(all_rest_intervals),
        "intervalo_medio_dias": decimal_comma(average_days, 2),
        "folgas_medias_entre_servicos": decimal_comma(average_rest, 2),
        "regime_medio": label,
    }
    return rows, summary


def event_rows(records: list[CellRecord], service_statuses: set[str]) -> list[dict[str, object]]:
    return [
        {
            "data": record.date.isoformat(),
            "mes": MONTH_NAMES[record.month],
            "funcao": record.section,
            "graduacao": record.rank,
            "nome": record.name,
            "codigo": record.status,
        }
        for record in records
        if record.status in service_statuses
    ]


def add_regime_to_service_rows(
    service_monthly: list[dict[str, object]], regime: list[dict[str, object]]
) -> None:
    regime_by_name = {row["nome"]: row for row in regime}
    for row in service_monthly:
        info = regime_by_name.get(row["nome"], {})
        row["folgas_disponiveis_medias"] = info.get("folgas_disponiveis_medias", "")
        row["regime_medio"] = info.get("regime_medio", "")


def service_summary_rows(
    service_monthly: list[dict[str, object]],
    availability_monthly: list[dict[str, object]],
) -> list[dict[str, object]]:
    people = len(service_monthly)
    total_year = sum(int(row["total_ano"]) for row in service_monthly)
    liquid_year = sum(int(row.get("dias_liquidos_ano", 0)) for row in service_monthly)
    available_year = sum(int(row.get("dias_disponiveis_ano", 0)) for row in service_monthly)
    available_by_month = {
        MONTH_NAMES[month]: sum(
            int(row["dias_disponiveis"])
            for row in availability_monthly
            if row["mes"] == MONTH_NAMES[month]
        )
        for month in range(1, 13)
    }
    rows = [
        {
            "periodo": "ANO",
            "total_servicos": total_year,
            "militares": people,
            "media_por_militar": decimal_comma(total_year / people, 2) if people else "0,00",
            "dias_liquidos": liquid_year,
            "dias_disponiveis": available_year,
            "percentual_servico_sobre_disponivel": percent(total_year, available_year),
        }
    ]
    for month in range(1, 13):
        month_name = MONTH_NAMES[month]
        total = sum(int(row[month_name]) for row in service_monthly)
        available = available_by_month[month_name]
        rows.append(
            {
                "periodo": month_name,
                "total_servicos": total,
                "militares": people,
                "media_por_militar": decimal_comma(total / people, 2)
                if people
                else "0,00",
                "dias_liquidos": "",
                "dias_disponiveis": available,
                "percentual_servico_sobre_disponivel": percent(total, available),
            }
        )
    return rows


def availability_by_name(
    records: list[CellRecord], available_statuses: set[str], service_statuses: set[str]
) -> dict[str, dict[str, int]]:
    result: dict[str, dict[str, int]] = defaultdict(
        lambda: {"dias_disponiveis": 0, "servicos": 0, "dias_liquidos": 0}
    )
    for name, by_date in daily_statuses_by_name(records).items():
        for statuses in by_date.values():
            statuses = effective_statuses_for_day(statuses)
            if not statuses:
                continue
            result[name]["dias_liquidos"] += 1
            if any(status in available_statuses for status in statuses):
                result[name]["dias_disponiveis"] += 1
            result[name]["servicos"] += sum(
                1 for status in statuses if is_service(status, service_statuses)
            )
    return result


def add_availability_to_service_rows(
    records: list[CellRecord],
    service_monthly: list[dict[str, object]],
    available_statuses: set[str],
    service_statuses: set[str],
) -> None:
    availability = availability_by_name(records, available_statuses, service_statuses)
    for row in service_monthly:
        info = availability.get(str(row["nome"]), {})
        available = int(info.get("dias_disponiveis", 0))
        services = int(info.get("servicos", 0))
        row["dias_liquidos_ano"] = int(info.get("dias_liquidos", 0))
        row["dias_disponiveis_ano"] = available
        row["percentual_servico_sobre_disponivel"] = percent(services, available)


def unavailability_rows(
    records: list[CellRecord], available_statuses: set[str]
) -> list[dict[str, object]]:
    counters: dict[tuple[str, str], Counter[int | str]] = defaultdict(Counter)
    totals_by_name: Counter[str] = Counter()

    for name, by_date in daily_statuses_by_name(records).items():
        for day, statuses in by_date.items():
            statuses = effective_statuses_for_day(statuses)
            if not statuses:
                continue
            if any(status in available_statuses for status in statuses):
                continue
            totals_by_name[name] += 1
            for status in sorted(set(statuses)):
                label = status_label(status)
                counters[(name, label)]["dias"] += 1
                counters[(name, label)][day.month] += 1

    rows = []
    for (name, code), counter in sorted(counters.items()):
        days = int(counter["dias"])
        total_unavailable = totals_by_name[name]
        row: dict[str, object] = {
            "graduacao": rank_for_name(records, name),
            "nome": name,
            "codigo": code,
            "motivo": reason_for_status("" if code == "VAZIO" else code),
            "dias": days,
            "percentual_das_indisponibilidades": percent(days, total_unavailable),
        }
        for month in range(1, 13):
            row[MONTH_NAMES[month]] = counter[month]
        rows.append(row)
    return rows


def unavailability_summary_rows(
    records: list[CellRecord], available_statuses: set[str]
) -> list[dict[str, object]]:
    counters: dict[str, Counter[int | str]] = defaultdict(Counter)
    people_by_code: dict[str, set[str]] = defaultdict(set)

    for name, by_date in daily_statuses_by_name(records).items():
        for day, statuses in by_date.items():
            statuses = effective_statuses_for_day(statuses)
            if not statuses:
                continue
            if any(status in available_statuses for status in statuses):
                continue
            for status in sorted(set(statuses)):
                code = status_label(status)
                counters[code]["dias"] += 1
                counters[code][day.month] += 1
                people_by_code[code].add(name)

    total_reason_days = sum(int(counter["dias"]) for counter in counters.values())
    rows = []
    for code, counter in sorted(
        counters.items(), key=lambda item: (-int(item[1]["dias"]), item[0])
    ):
        days = int(counter["dias"])
        affected = len(people_by_code[code])
        row: dict[str, object] = {
            "codigo": code,
            "motivo": reason_for_status("" if code == "VAZIO" else code),
            "dias": days,
            "percentual_das_indisponibilidades": percent(days, total_reason_days),
            "militares_afetados": affected,
            "media_dias_por_militar_afetado": decimal_comma(
                days / affected if affected else 0, 2
            ),
        }
        for month in range(1, 13):
            row[MONTH_NAMES[month]] = counter[month]
        rows.append(row)
    return rows


def top_unavailability_by_person_rows(
    records: list[CellRecord], available_statuses: set[str]
) -> list[dict[str, object]]:
    counters: dict[str, Counter[str]] = defaultdict(Counter)

    for name, by_date in daily_statuses_by_name(records).items():
        for statuses in by_date.values():
            statuses = effective_statuses_for_day(statuses)
            if not statuses:
                continue
            if any(status in available_statuses for status in statuses):
                continue
            for status in sorted(set(statuses)):
                counters[name][status_label(status)] += 1

    rows = []
    for name, counter in sorted(counters.items()):
        total = sum(counter.values())
        if not total:
            continue
        code, days = sorted(counter.items(), key=lambda item: (-item[1], item[0]))[0]
        rows.append(
            {
                "graduacao": rank_for_name(records, name),
                "nome": name,
                "total_dias_indisponivel": total,
                "principal_codigo": code,
                "principal_motivo": reason_for_status("" if code == "VAZIO" else code),
                "dias_ausentes_principal_motivo": days,
                "dias_principal_motivo": days,
                "percentual_principal_motivo": percent(days, total),
            }
        )
    return rows


def service_load_by_date(
    records: list[CellRecord], service_statuses: set[str]
) -> dict[dt.date, Counter[str]]:
    loads: dict[dt.date, Counter[str]] = defaultdict(Counter)
    for record in records:
        if is_service(record.status, service_statuses):
            loads[record.date][record.section] += 1
    return loads


def service_people_by_period(
    records: list[CellRecord],
    service_statuses: set[str],
    start: dt.date,
    end: dt.date,
) -> str:
    people = sorted(
        {
            record.name
            for record in records
            if start <= record.date <= end and is_service(record.status, service_statuses)
        }
    )
    return ", ".join(people)


def exit_period_rows(
    records: list[CellRecord], service_statuses: set[str]
) -> list[dict[str, object]]:
    rows = []
    loads = service_load_by_date(records, service_statuses)
    grouped: dict[tuple[str, str, str, str], list[dt.date]] = defaultdict(list)

    for record in records:
        if record.status in EXIT_STATUSES:
            grouped[(record.name, record.rank, record.section, record.status)].append(
                record.date
            )

    for (name, rank, section, status), dates in sorted(grouped.items()):
        ordered = sorted(set(dates))
        start = ordered[0]
        previous = ordered[0]
        periods: list[tuple[dt.date, dt.date]] = []

        for day in ordered[1:]:
            if day == previous + dt.timedelta(days=1):
                previous = day
                continue
            periods.append((start, previous))
            start = previous = day
        periods.append((start, previous))

        for start, end in periods:
            supervisor = sum(
                loads[start + dt.timedelta(days=offset)]["SUPERVISOR"]
                for offset in range((end - start).days + 1)
            )
            auxiliar = sum(
                loads[start + dt.timedelta(days=offset)]["AUXILIAR"]
                for offset in range((end - start).days + 1)
            )
            digitador = sum(
                loads[start + dt.timedelta(days=offset)]["DIGITADOR"]
                for offset in range((end - start).days + 1)
            )
            rows.append(
                {
                    "graduacao": rank,
                    "nome": name,
                    "funcao_afetada": section,
                    "codigo": status,
                    "inicio": start.isoformat(),
                    "fim": end.isoformat(),
                    "dias": (end - start).days + 1,
                    "servicos_supervisor_no_periodo": supervisor,
                    "servicos_auxiliar_no_periodo": auxiliar,
                    "servicos_digitador_no_periodo": digitador,
                    "total_servicos_no_periodo": supervisor + auxiliar + digitador,
                    "militares_em_servico_no_periodo": service_people_by_period(
                        records, service_statuses, start, end
                    ),
                }
            )
    return rows


def summary_rows(
    records: list[CellRecord],
    service_monthly: list[dict[str, object]],
    regime_summary: dict[str, object],
    available_statuses: set[str],
    service_statuses: set[str],
    source: Path,
) -> list[dict[str, object]]:
    total_services = sum(
        int(row["total_ano"]) for row in service_monthly if "total_ano" in row
    )
    total_liquid_days = sum(
        int(row.get("dias_liquidos_ano", 0)) for row in service_monthly
    )
    return [
        {"indicador": "Fonte lida", "valor": str(source)},
        {"indicador": "Celulas analisadas", "valor": len(records)},
        {
            "indicador": "Pessoas analisadas",
            "valor": len({record.name for record in records}),
        },
        {
            "indicador": "Marcadores de servico",
            "valor": ", ".join(sorted(service_statuses)),
        },
        {
            "indicador": "Marcadores de disponibilidade",
            "valor": ", ".join(
                "VAZIO" if status == "" else status
                for status in sorted(available_statuses)
            ),
        },
        {"indicador": "Total de servicos no ano", "valor": total_services},
        {
            "indicador": "Dias liquidos no ano sem //",
            "valor": total_liquid_days,
        },
        {
            "indicador": "Media anual de servicos por militar",
            "valor": decimal_comma(
                total_services / len(service_monthly) if service_monthly else 0, 2
            ),
        },
        {"indicador": "Regime medio geral", "valor": regime_summary["regime_medio"]},
        {
            "indicador": "Folgas medias entre servicos",
            "valor": regime_summary["folgas_medias_entre_servicos"],
        },
        {
            "indicador": "Intervalo medio em dias",
            "valor": regime_summary["intervalo_medio_dias"],
        },
    ]


def write_report(
    path: Path,
    records: list[CellRecord],
    yearly_availability: list[dict[str, object]],
    service_monthly: list[dict[str, object]],
    regime_summary: dict[str, object],
    available_statuses: set[str],
    service_statuses: set[str],
    source: Path,
) -> None:
    total_cells = len(records)
    people_count = len({(record.rank, record.name) for record in records})
    total_services = sum(
        int(row["total_ano"]) for row in service_monthly if "total_ano" in row
    )
    top_services = sorted(
        service_monthly, key=lambda row: int(row["total_ano"]), reverse=True
    )[:10]
    top_availability = sorted(
        yearly_availability,
        key=lambda row: float(str(row["percentual_disponivel"]).rstrip("%")),
        reverse=True,
    )[:10]

    lines = [
        "# Relatório de contagem de serviço",
        "",
        f"- Fonte lida: `{source}`",
        f"- Células analisadas: {total_cells}",
        f"- Pessoas analisadas: {people_count}",
        f"- Marcadores de serviço: {', '.join(sorted(service_statuses))}",
        f"- Marcadores de disponibilidade: {', '.join('VAZIO' if s == '' else s for s in sorted(available_statuses))}",
        f"- Total de serviços no ano: {total_services}",
        f"- Regime médio geral: {regime_summary['regime_medio']} ({regime_summary['folgas_medias_entre_servicos']} folgas médias entre serviços)",
        "",
        "## Mais serviços no ano",
        "",
        "| Graduação | Nome | Total |",
        "| --- | --- | ---: |",
    ]
    for row in top_services:
        lines.append(f"| {row['graduacao']} | {row['nome']} | {row['total_ano']} |")

    lines.extend(
        [
            "",
            "## Maior disponibilidade no ano",
            "",
            "| Graduação | Nome | Disponibilidade | Dias disponíveis |",
            "| --- | --- | ---: | ---: |",
        ]
    )
    for row in top_availability:
        lines.append(
            f"| {row['graduacao']} | {row['nome']} | {row['percentual_disponivel']} | {row['dias_disponiveis']} |"
        )

    lines.extend(
        [
            "",
            "## Arquivos gerados",
            "",
            "- `servicos_por_pessoa_mes.csv`: quantidade de serviços por pessoa em cada mês e no ano.",
            "- `servicos_por_funcao_mes.csv`: serviços separados por função da tabela.",
            "- `disponibilidade_por_pessoa_mes.csv`: disponibilidade por mês, com contagem dos códigos principais.",
            "- `status_por_pessoa_ano.csv`: todos os códigos encontrados por pessoa no ano.",
            "- `regime_medio.csv`: intervalo médio e folgas médias entre serviços de cada pessoa.",
            "- `eventos_servico.csv`: lista cronológica de cada serviço contado.",
        ]
    )
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def source_path_from_args(args: argparse.Namespace) -> Path:
    if args.arquivo:
        return Path(args.arquivo)
    if DEFAULT_XLSX.exists():
        return DEFAULT_XLSX
    exported = sorted(BASE_DIR.glob("detalheServico*.xlsx"))
    if exported:
        return exported[0]
    if DEFAULT_NUMBERS.exists():
        raise FileNotFoundError(
            f"Encontrei {DEFAULT_NUMBERS}, mas este script lê a exportação .xlsx. "
            "Exporte a tabela do Numbers para Excel e rode novamente."
        )
    numbers = sorted(BASE_DIR.glob("detalheServico*.numbers"))
    if numbers:
        raise FileNotFoundError(
            f"Encontrei {numbers[0]}, mas este script lê a exportação .xlsx. "
            "Exporte a tabela do Numbers para Excel e rode novamente."
        )
    raise FileNotFoundError(f"Não encontrei {DEFAULT_XLSX}.")


def parse_status_list(text: str) -> set[str]:
    return {normalize_status(item) for item in text.split(",")}


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Compila estatísticas da tabela detalheServico do Numbers/Excel."
    )
    parser.add_argument(
        "--arquivo",
        help="Caminho para a exportação .xlsx da tabela do Numbers.",
    )
    parser.add_argument("--ano", type=int, default=YEAR_DEFAULT)
    parser.add_argument("--saida", default=str(OUT_DIR))
    parser.add_argument(
        "--status-disponiveis",
        default=",".join(sorted(DEFAULT_AVAILABLE_STATUSES)),
        help="Códigos considerados disponíveis, separados por vírgula. Use vazio antes/entre vírgulas para célula vazia.",
    )
    parser.add_argument(
        "--marcadores-servico",
        default=",".join(sorted(DEFAULT_SERVICE_STATUSES)),
        help="Códigos considerados serviço, separados por vírgula.",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    source = source_path_from_args(args)
    out_dir = Path(args.saida)
    out_dir.mkdir(parents=True, exist_ok=True)

    rows = read_sheet_rows(source)
    all_records = extract_records(rows, args.ano)
    available_statuses = parse_status_list(args.status_disponiveis)
    service_statuses = parse_status_list(args.marcadores_servico)
    records = records_after_first_service(all_records, service_statuses)

    service_monthly, service_by_section = service_rows(records, service_statuses)
    availability_monthly, availability_yearly = availability_rows(
        records, available_statuses, service_statuses
    )
    regime, regime_summary = regime_rows(records, service_statuses)
    add_regime_to_service_rows(service_monthly, regime)
    add_availability_to_service_rows(
        records, service_monthly, available_statuses, service_statuses
    )
    service_summary = service_summary_rows(service_monthly, availability_monthly)
    events = event_rows(records, service_statuses)
    exits = exit_period_rows(records, service_statuses)
    unavailability = unavailability_rows(records, available_statuses)
    unavailability_summary = unavailability_summary_rows(records, available_statuses)
    top_unavailability = top_unavailability_by_person_rows(records, available_statuses)

    service_fields = ["graduacao", "nome", "funcoes", "total_ano"] + [
        MONTH_NAMES[month] for month in range(1, 13)
    ] + [
        "dias_liquidos_ano",
        "dias_disponiveis_ano",
        "percentual_servico_sobre_disponivel",
        "folgas_disponiveis_medias",
        "regime_medio",
    ]
    section_fields = ["graduacao", "nome", "funcao", "mes", "servicos"]
    summary_fields = [
        "periodo",
        "total_servicos",
        "militares",
        "media_por_militar",
        "dias_liquidos",
        "dias_disponiveis",
        "percentual_servico_sobre_disponivel",
    ]
    availability_monthly_fields = [
        "graduacao",
        "nome",
        "mes",
        "dias_liquidos",
        "dias_disponiveis",
        "percentual_disponivel",
        "servicos",
        "percentual_servico_sobre_disponivel",
        "dias_indisponiveis",
        "vazios",
        "AC",
        "AC-P",
        "X",
        "T",
        "F",
        "MD",
        "DN",
        "DT",
        "BH",
        "-",
        "//",
        "C",
        "CP",
        "L",
        "LP",
        "V",
    ]
    yearly_fields = list(availability_yearly[0].keys()) if availability_yearly else []
    unavailability_fields = [
        "graduacao",
        "nome",
        "codigo",
        "motivo",
        "dias",
        "percentual_das_indisponibilidades",
    ] + [MONTH_NAMES[month] for month in range(1, 13)]
    unavailability_summary_fields = [
        "codigo",
        "motivo",
        "dias",
        "percentual_das_indisponibilidades",
        "militares_afetados",
        "media_dias_por_militar_afetado",
    ] + [MONTH_NAMES[month] for month in range(1, 13)]
    top_unavailability_fields = [
        "graduacao",
        "nome",
        "total_dias_indisponivel",
        "principal_codigo",
        "principal_motivo",
        "dias_ausentes_principal_motivo",
        "dias_principal_motivo",
        "percentual_principal_motivo",
    ]
    regime_fields = [
        "graduacao",
        "nome",
        "servicos_em_dias_distintos",
        "intervalo_medio_dias_corridos",
        "folgas_disponiveis_medias",
        "regime_medio",
        "primeiro_servico",
        "ultimo_servico",
    ]
    event_fields = ["data", "mes", "funcao", "graduacao", "nome", "codigo"]
    exit_fields = [
        "graduacao",
        "nome",
        "funcao_afetada",
        "codigo",
        "inicio",
        "fim",
        "dias",
        "servicos_supervisor_no_periodo",
        "servicos_auxiliar_no_periodo",
        "servicos_digitador_no_periodo",
        "total_servicos_no_periodo",
        "militares_em_servico_no_periodo",
    ]

    sheets = [
        SheetData(
            "Resumo",
            summary_rows(
                records,
                service_monthly,
                regime_summary,
                available_statuses,
                service_statuses,
                source,
            ),
            ["indicador", "valor"],
        ),
        SheetData("Media Servicos", service_summary, summary_fields),
        SheetData("Servicos por Pessoa", service_monthly, service_fields),
        SheetData("Servicos por Funcao", service_by_section, section_fields),
        SheetData(
            "Disponibilidade Mes",
            availability_monthly,
            availability_monthly_fields,
        ),
        SheetData("Status Ano", availability_yearly, yearly_fields),
        SheetData(
            "Resumo Indisponibilidade",
            unavailability_summary,
            unavailability_summary_fields,
        ),
        SheetData(
            "Top Indisp Militar",
            top_unavailability,
            top_unavailability_fields,
        ),
        SheetData("Indisponibilidade", unavailability, unavailability_fields),
        SheetData("Regime Medio", regime, regime_fields),
        SheetData("Saidas Escala", exits, exit_fields),
        SheetData("Eventos Servico", events, event_fields),
    ]
    cleanup_legacy_outputs(out_dir)
    output_path = out_dir / OUT_XLSX
    write_xlsx(output_path, sheets)

    print(f"Relatório gerado em {output_path}")
    print(f"Serviços contados no ano: {len(events)}")
    print(
        "Regime médio geral: "
        f"{regime_summary['regime_medio']} "
        f"({regime_summary['folgas_medias_entre_servicos']} folgas médias)"
    )


if __name__ == "__main__":
    main()
