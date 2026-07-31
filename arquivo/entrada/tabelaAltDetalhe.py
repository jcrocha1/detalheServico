#!/usr/bin/env python3
from __future__ import annotations

import calendar
import datetime as dt
import re
import shutil
import unicodedata
from collections import defaultdict
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill, Side, Border
from openpyxl.utils import get_column_letter

from estServico25 import (
    BASE_DIR as TUDO_DIR,
    YEAR_DEFAULT,
    Assignment,
    alt_from_file,
    extract_assignments,
    month_from_file,
    month_name,
)


DETAIL_DIR = Path("detalhe")
OUT_XLSX = Path("detalhe") / "tabelao_detalhe_tudo.xlsx"

WEEKDAYS_PT = {
    0: "SEGUNDA",
    1: "TERCA",
    2: "QUARTA",
    3: "QUINTA",
    4: "SEXTA",
    5: "SABADO",
    6: "DOMINGO",
}

WIDE_COLUMNS = [
    ("PREVISOR 1", "PREVISOR", "PREVISOR 1"),
    ("PREVISOR 2", "PREVISOR", "PREVISOR 2"),
    ("RETEM", "PREVISOR", "RETEM"),
    ("SUPERVISOR", "EQUIPE", "SUPERVISOR"),
    ("AUXILIAR", "EQUIPE", "AUXILIAR"),
    ("DIGITADOR", "EQUIPE", "DIGITADOR"),
]


def strip_accents(text: str) -> str:
    return "".join(
        char
        for char in unicodedata.normalize("NFD", text)
        if unicodedata.category(char) != "Mn"
    )


def display_path(path: Path) -> str:
    try:
        return str(path.relative_to(DETAIL_DIR))
    except ValueError:
        return str(path)


def input_pdfs() -> list[Path]:
    return sorted(
        (
            path
            for path in DETAIL_DIR.rglob("*")
            if path.is_file() and path.suffix.lower() == ".pdf"
        ),
        key=lambda p: (
            month_from_file(p) or 99,
            alt_from_file(p),
            display_path(p),
        ),
    )


def sheet_title(path: Path) -> str:
    month = month_from_file(path)
    month_part = month_name(month)[:3] if month else "SEM"
    alt = alt_from_file(path)
    base = f"{month_part} ALT{alt:02d}" if alt else f"{month_part} ORIGINAL"
    return re.sub(r"[\[\]:*?/\\]", "-", strip_accents(base).upper())[:31]


def assignments_by_day(
    assignments: dict[tuple[dt.date, str, str], Assignment],
) -> dict[dt.date, dict[tuple[str, str], str]]:
    rows: dict[dt.date, dict[tuple[str, str], str]] = defaultdict(dict)
    for item in assignments.values():
        rows[item.date][(item.section, item.role)] = item.person
    return rows


def is_blank(value: object) -> bool:
    return value is None or str(value).strip() == ""


def parse_sheet_date(value: object) -> dt.date | None:
    if isinstance(value, dt.datetime):
        return value.date()
    if isinstance(value, dt.date):
        return value
    text = str(value or "").strip()
    match = re.match(r"^(\d{1,2})/(\d{1,2})/(\d{2,4})$", text)
    if not match:
        return None
    day = int(match.group(1))
    month = int(match.group(2))
    year = int(match.group(3))
    if year < 100:
        year += 2000
    try:
        return dt.date(year, month, day)
    except ValueError:
        return None


def extract_with_fallback(path: Path) -> tuple[dict[tuple[dt.date, str, str], Assignment], str]:
    assignments, method = extract_assignments(path)
    if assignments or not path.name.endswith("_ocr.pdf"):
        return assignments, method

    original_name = path.name.replace("_ocr.pdf", ".pdf")
    fallback_path = TUDO_DIR / "antigo" / original_name
    if not fallback_path.exists():
        return assignments, method

    fallback_assignments, fallback_method = extract_assignments(fallback_path)
    if not fallback_assignments:
        return assignments, method
    return fallback_assignments, f"{fallback_method} via antigo"


def style_sheet(sheet) -> None:
    header_fill = PatternFill("solid", fgColor="1F4E78")
    subheader_fill = PatternFill("solid", fgColor="D9EAF7")
    weekend_fill = PatternFill("solid", fgColor="FCE4D6")
    thin = Side(style="thin", color="D9E2F3")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for row in sheet.iter_rows():
        for cell in row:
            cell.border = border
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    for cell in sheet[1]:
        cell.font = Font(bold=True, size=13, color="FFFFFF")
        cell.fill = header_fill

    for row_number in (2, 3, 5):
        for cell in sheet[row_number]:
            cell.fill = subheader_fill
            cell.font = Font(bold=True)

    for row in sheet.iter_rows(min_row=6):
        weekday = row[1].value
        if weekday in {"SABADO", "DOMINGO"}:
            for cell in row:
                cell.fill = weekend_fill

    for column_cells in sheet.columns:
        column_letter = get_column_letter(column_cells[0].column)
        max_len = 0
        for cell in column_cells:
            value = cell.value
            if isinstance(value, dt.date):
                cell.number_format = "dd/mm/yyyy"
                value_len = 10
            else:
                value_len = len(str(value)) if value is not None else 0
            max_len = max(max_len, value_len)
        sheet.column_dimensions[column_letter].width = min(max(max_len + 2, 11), 32)

    sheet.freeze_panes = "A6"
    sheet.auto_filter.ref = f"A5:H{sheet.max_row}"


def add_file_sheet(
    workbook: Workbook,
    title: str,
    path: Path,
    method: str,
    assignments: dict[tuple[dt.date, str, str], Assignment],
) -> None:
    sheet = workbook.create_sheet(title)
    month = month_from_file(path)
    alt = alt_from_file(path)
    by_day = assignments_by_day(assignments)

    sheet.append(["Arquivo", display_path(path), "", "", "Metodo", method, "Servicos", len(assignments)])
    sheet.append(["Mes", month_name(month) if month else "", "", "", "Alteracao", alt, "", ""])
    sheet.append(["Origem", str(DETAIL_DIR), "", "", "", "", "", ""])
    sheet.append(["", "", "", "", "", "", "", ""])
    sheet.append(["DATA", "DIA", *[column[0] for column in WIDE_COLUMNS]])

    if month:
        for day in range(1, calendar.monthrange(YEAR_DEFAULT, month)[1] + 1):
            date = dt.date(YEAR_DEFAULT, month, day)
            people = by_day.get(date, {})
            sheet.append(
                [
                    date,
                    WEEKDAYS_PT[date.weekday()],
                    *[people.get((section, role), "") for _, section, role in WIDE_COLUMNS],
                ]
            )

    style_sheet(sheet)


def fill_file_sheet(
    sheet,
    path: Path,
    method: str,
    assignments: dict[tuple[dt.date, str, str], Assignment],
) -> int:
    month = month_from_file(path)
    alt = alt_from_file(path)
    by_day = assignments_by_day(assignments)
    old_count = sheet["H1"].value if sheet.max_row else 0
    try:
        old_count = int(old_count or 0)
    except (TypeError, ValueError):
        old_count = 0
    better_metadata = bool(assignments) and len(assignments) >= old_count

    sheet["A1"] = "Arquivo"
    if better_metadata or is_blank(sheet["B1"].value):
        sheet["B1"] = display_path(path)
    sheet["E1"] = "Metodo"
    if better_metadata or is_blank(sheet["F1"].value) or sheet["F1"].value == "sem_tabela":
        sheet["F1"] = method
    sheet["G1"] = "Servicos"
    if better_metadata or is_blank(sheet["H1"].value) or sheet["H1"].value == 0:
        sheet["H1"] = len(assignments)
    sheet["A2"] = "Mes"
    sheet["B2"] = month_name(month) if month else ""
    sheet["E2"] = "Alteracao"
    sheet["F2"] = alt
    sheet["A3"] = "Origem"
    sheet["B3"] = str(DETAIL_DIR)

    if sheet.max_row < 5 or sheet["A5"].value != "DATA":
        while sheet.max_row < 4:
            sheet.append(["", "", "", "", "", "", "", ""])
        sheet.append(["DATA", "DIA", *[column[0] for column in WIDE_COLUMNS]])

    rows_by_date: dict[dt.date, int] = {}
    for row_number in range(6, sheet.max_row + 1):
        date = parse_sheet_date(sheet.cell(row_number, 1).value)
        if date:
            rows_by_date[date] = row_number

    if month:
        for day in range(1, calendar.monthrange(YEAR_DEFAULT, month)[1] + 1):
            date = dt.date(YEAR_DEFAULT, month, day)
            if date not in rows_by_date:
                sheet.append([date, WEEKDAYS_PT[date.weekday()], "", "", "", "", "", ""])
                rows_by_date[date] = sheet.max_row

    filled = 0
    for date, people in by_day.items():
        row_number = rows_by_date.get(date)
        if not row_number:
            continue
        sheet.cell(row_number, 1).value = date
        sheet.cell(row_number, 2).value = WEEKDAYS_PT[date.weekday()]
        for index, (_, section, role) in enumerate(WIDE_COLUMNS, start=3):
            person = people.get((section, role))
            cell = sheet.cell(row_number, index)
            if person and is_blank(cell.value):
                cell.value = person
                filled += 1

    style_sheet(sheet)
    return filled


def add_index_sheet(workbook: Workbook, rows: list[dict[str, object]]) -> None:
    if "Indice" in workbook.sheetnames:
        workbook.remove(workbook["Indice"])
    sheet = workbook.create_sheet("Indice", 0)
    fields = [
        "aba",
        "mes",
        "alt",
        "arquivo",
        "metodo",
        "servicos_extraidos",
        "arquivo_lido_agora",
        "metodo_lido_agora",
        "celulas_preenchidas",
    ]
    sheet.append(fields)
    for row in rows:
        sheet.append([row.get(field, "") for field in fields])

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    for cell in sheet[1]:
        cell.fill = header_fill
        cell.font = header_font

    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    for column_cells in sheet.columns:
        column_letter = get_column_letter(column_cells[0].column)
        max_len = max(len(str(cell.value or "")) for cell in column_cells)
        sheet.column_dimensions[column_letter].width = min(max(max_len + 2, 10), 70)


def build_workbook(output_path: Path = OUT_XLSX) -> tuple[Path, int, int, int]:
    paths = input_pdfs()
    if output_path.exists():
        backup_path = output_path.with_suffix(
            f".backup-{dt.datetime.now():%Y%m%d-%H%M%S}.xlsx"
        )
        shutil.copy2(output_path, backup_path)
        workbook = load_workbook(output_path)
    else:
        workbook = Workbook()
        workbook.remove(workbook.active)

    index_rows: list[dict[str, object]] = []
    total_filled = 0

    for path in paths:
        month = month_from_file(path)
        if not month:
            continue

        assignments, method = extract_with_fallback(path)
        title = sheet_title(path)
        if title in workbook.sheetnames:
            sheet = workbook[title]
            filled = fill_file_sheet(sheet, path, method, assignments)
            arquivo = sheet["B1"].value
            metodo = sheet["F1"].value
            servicos = sheet["H1"].value
        else:
            add_file_sheet(workbook, title, path, method, assignments)
            sheet = workbook[title]
            filled = len(assignments)
            arquivo = display_path(path)
            metodo = method
            servicos = len(assignments)
        total_filled += filled
        index_rows.append(
            {
                "aba": title,
                "mes": month_name(month),
                "alt": alt_from_file(path),
                "arquivo": arquivo,
                "metodo": metodo,
                "servicos_extraidos": servicos,
                "arquivo_lido_agora": display_path(path),
                "metodo_lido_agora": method,
                "celulas_preenchidas": filled,
            }
        )

    add_index_sheet(workbook, index_rows)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)
    return output_path, len(index_rows), len(workbook.sheetnames), total_filled


def main() -> None:
    output_path, file_count, sheet_count, filled = build_workbook()
    print(f"Arquivo atualizado: {output_path}")
    print(f"Arquivos lidos: {file_count}")
    print(f"Abas no XLSX: {sheet_count}")
    print(f"Celulas preenchidas nesta execucao: {filled}")


if __name__ == "__main__":
    main()
