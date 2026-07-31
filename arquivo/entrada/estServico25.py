# este código gera estatísticas para saber quantas vezes cada pessoa saiu da escala
# para sabermos o efeito sanfona

from __future__ import annotations

import calendar
import csv
import datetime as dt
import re
import subprocess
import unicodedata
from collections import Counter, defaultdict
from dataclasses import dataclass
from pathlib import Path

import pdfplumber


BASE_DIR = Path("detalhe/Tudo")
OCR_SWIFT = Path("ocr_pdf.swift")
OUT_DIR = Path("detalheEst")
OCR_CACHE = OUT_DIR / "ocr_cache"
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

WEEKDAY_WORDS = {
    "SEGUNDA",
    "SEGUNDA-FEIRA",
    "TERCA",
    "TERCA-FEIRA",
    "TERÇA",
    "TERÇA-FEIRA",
    "QUARTA",
    "QUARTA-FEIRA",
    "QUINTA",
    "QUINTA-FEIRA",
    "SEXTA",
    "SEXTA-FEIRA",
    "SABADO",
    "SÁBADO",
    "DOMINGO",
}

SERVICE_ROLES = {
    "PREVISOR": [(1, "PREVISOR 1"), (3, "PREVISOR 2"), (5, "RETEM")],
    "EQUIPE": [(2, "SUPERVISOR"), (3, "AUXILIAR"), (4, "DIGITADOR")],
}


@dataclass(frozen=True)
class Assignment:
    date: dt.date
    section: str
    role: str
    person: str

    @property
    def slot(self) -> tuple[dt.date, str, str]:
        return (self.date, self.section, self.role)


def strip_accents(text: str) -> str:
    return "".join(
        char
        for char in unicodedata.normalize("NFD", text)
        if unicodedata.category(char) != "Mn"
    )


def month_from_file(path: Path) -> int | None:
    name = strip_accents(path.name).upper()
    for month_name, month_num in MONTHS.items():
        if strip_accents(month_name) in name:
            return month_num
    return None


def alt_from_file(path: Path) -> int:
    name = strip_accents(path.stem).upper()
    match = re.search(r"ALT\s*0*(\d+)", name)
    return int(match.group(1)) if match else 0


def month_name(month: int) -> str:
    names = {
        1: "JANEIRO",
        2: "FEVEREIRO",
        3: "MARCO",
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
    return names[month]


def parse_date(value: object, month: int) -> dt.date | None:
    text = str(value or "").replace("\n", " ")
    match = re.search(r"(\d{1,2})/(\d{1,2})(?:/(\d{2,4}))?", text)
    if not match:
        return None
    day = int(match.group(1))
    found_month = int(match.group(2))
    year_text = match.group(3)
    if found_month != month:
        return None
    year = YEAR_DEFAULT
    if year_text:
        year = int(year_text)
        if year < 100:
            year += 2000
    try:
        return dt.date(year, found_month, day)
    except ValueError:
        return None


def is_weekday_word(value: object) -> bool:
    text = strip_accents(str(value or "").upper().strip())
    return any(strip_accents(word) in text for word in WEEKDAY_WORDS)


def clean_person(value: object) -> str:
    text = unicodedata.normalize("NFC", str(value or "")).upper()
    text = text.replace("\n", " ")
    text = text.replace("°", "º")
    text = text.replace("_", " ")
    text = text.replace("С", "C")  # OCR sometimes returns Cyrillic C.
    text = re.sub(r"[*#|•]+", " ", text)
    text = re.sub(r"\((?:S|O|F|R|0)\)", " ", text)
    text = re.sub(r"\b(?:TROCA|OBRIGAT[ÓO]RIA|SOLICITADA)\b", " ", text)
    text = re.sub(r"\s+", " ", text).strip(" /-")

    text = re.sub(r"^(?:CT|1T|2T|3T)\s*(?:\([^)]*\))?\s+", "", text)
    text = re.sub(r"^(?:[123Z]ºSG|[123Z]°SG|[123Z]SG|CB)\s*-?\s*(?:ME|HN|SI)?\s*", "", text)
    text = re.sub(r"^(?:ME|HN|SI)\s+", "", text)
    text = re.sub(r"\s+", " ", text).strip(" /-")

    fixes = {
        "CESAR": "CÉSAR",
        "MACEDO": "MACÊDO",
        "JONE": "JONEI",
        "AGHATA": "ÁGHATA",
        "BARBARA": "BÁRBARA",
        "LETICIA": "LETÍCIA",
        "RAIANA MARQUES": "RAIANA MARQUES",
    }
    return fixes.get(text, text)


def parse_pdf_tables(path: Path, month: int) -> dict[tuple[dt.date, str, str], Assignment]:
    assignments: dict[tuple[dt.date, str, str], Assignment] = {}
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            for table in page.extract_tables() or []:
                if not table:
                    continue

                header = [(cell or "").replace("\n", " ").upper() for cell in table[0]]
                header_text = " ".join(header)
                start = 1
                section = None

                if "PREVISOR" in header_text:
                    section = "PREVISOR"
                elif "SUPERVISOR" in header_text or "DIGITADOR" in header_text:
                    section = "EQUIPE"
                elif parse_date(table[0][0] if table[0] else "", month):
                    section = "EQUIPE" if len(table[0]) > 1 and is_weekday_word(table[0][1]) else "PREVISOR"
                    start = 0

                if not section:
                    continue

                for row in table[start:]:
                    if not row:
                        continue
                    date = parse_date(row[0], month)
                    if not date:
                        continue
                    for idx, role in SERVICE_ROLES[section]:
                        if idx >= len(row):
                            continue
                        person = clean_person(row[idx])
                        if person and person not in {"DATA", "D. SEMANA"}:
                            item = Assignment(date, section, role, person)
                            assignments[item.slot] = item
    return assignments


def ocr_pdf_text(path: Path) -> str:
    cache_path = OCR_CACHE / f"{path.name}.txt"
    if cache_path.exists():
        cached = cache_path.read_text(encoding="utf-8")
        if re.search(r"^\d{1,2}/\d{1,2}", cached, flags=re.MULTILINE):
            return cached
    if not OCR_SWIFT.exists():
        return ""
    command = [
        "env",
        "CLANG_MODULE_CACHE_PATH=/private/tmp/clang",
        "swift",
        str(OCR_SWIFT),
        str(path),
    ]
    proc = subprocess.run(command, text=True, capture_output=True, check=False)
    return proc.stdout if proc.returncode == 0 else ""


def person_tokens_from_ocr(parts: list[str], needed: int) -> list[str]:
    people = []
    for part in parts:
        cleaned = clean_person(part)
        if not cleaned:
            continue
        if cleaned in {"DATA", "D. SEMANA", "OBSERVAÇÕES"}:
            continue
        if re.match(r"^\d{1,2}/\d{1,2}", cleaned):
            continue
        if is_weekday_word(cleaned):
            continue
        people.append(cleaned)
        if len(people) == needed:
            break
    return people


def parse_ocr(path: Path, month: int) -> dict[tuple[dt.date, str, str], Assignment]:
    assignments: dict[tuple[dt.date, str, str], Assignment] = {}
    for raw_line in ocr_pdf_text(path).splitlines():
        line = raw_line.strip()
        if not re.match(r"^\d{1,2}/\d{1,2}", line):
            continue
        parts = [part.strip() for part in line.split("|")]
        date = parse_date(parts[0], month)
        if not date:
            continue

        if len(parts) > 1 and is_weekday_word(parts[1]):
            section = "EQUIPE"
            people = person_tokens_from_ocr(parts[2:], 3)
        else:
            section = "PREVISOR"
            people = person_tokens_from_ocr(parts[1:], 3)

        roles = [role for _, role in SERVICE_ROLES[section]]
        for role, person in zip(roles, people):
            item = Assignment(date, section, role, person)
            assignments[item.slot] = item
    return assignments


def extract_assignments(path: Path) -> tuple[dict[tuple[dt.date, str, str], Assignment], str]:
    month = month_from_file(path)
    if not month:
        return {}, "sem_mes"

    extracted = parse_pdf_tables(path, month)
    expected_full = calendar.monthrange(YEAR_DEFAULT, month)[1] * 6
    method = "pdf"

    if len(extracted) < expected_full and OCR_SWIFT.exists():
        before_count = len(extracted)
        ocr = parse_ocr(path, month)
        for slot, item in ocr.items():
            extracted.setdefault(slot, item)
        if len(extracted) > before_count:
            method = "pdf+ocr" if before_count else "ocr"
        elif extracted:
            method = "pdf"
        else:
            method = "sem_tabela"

    return extracted, method


def period_kind(date: dt.date) -> str:
    return "fim_de_semana" if date.weekday() >= 5 else "dia_de_semana"


def transition_kind(old_date: dt.date, new_date: dt.date) -> str:
    old_kind = period_kind(old_date)
    new_kind = period_kind(new_date)
    if old_kind == "fim_de_semana" and new_kind == "dia_de_semana":
        return "fim_de_semana_para_dia_de_semana"
    if old_kind == "dia_de_semana" and new_kind == "fim_de_semana":
        return "dia_de_semana_para_fim_de_semana"
    return f"{old_kind}_para_{new_kind}"


def pair_person_changes(
    before: dict[tuple[dt.date, str, str], Assignment],
    after: dict[tuple[dt.date, str, str], Assignment],
) -> list[dict[str, object]]:
    removed_by_person: dict[str, list[Assignment]] = defaultdict(list)
    added_by_person: dict[str, list[Assignment]] = defaultdict(list)

    for slot in sorted(set(before) | set(after)):
        old = before.get(slot)
        new = after.get(slot)
        if old and new and old.person == new.person:
            continue
        if old:
            removed_by_person[old.person].append(old)
        if new:
            added_by_person[new.person].append(new)

    changes = []
    for person in sorted(set(removed_by_person) | set(added_by_person)):
        removed = removed_by_person.get(person, [])
        added = added_by_person.get(person, [])
        while removed and added:
            old = removed.pop(0)
            best_i = min(
                range(len(added)),
                key=lambda i: (
                    abs((added[i].date - old.date).days),
                    added[i].date,
                    added[i].section,
                    added[i].role,
                ),
            )
            new = added.pop(best_i)
            changes.append(
                {
                    "person": person,
                    "from_date": old.date,
                    "to_date": new.date,
                    "from_section": old.section,
                    "to_section": new.section,
                    "from_role": old.role,
                    "to_role": new.role,
                    "transition": transition_kind(old.date, new.date),
                }
            )
    return changes


def csv_value(value: object) -> object:
    if isinstance(value, dt.date):
        return value.isoformat()
    return value


def write_csv(path: Path, rows: list[dict[str, object]], fields: list[str]) -> None:
    with path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=fields)
        writer.writeheader()
        for row in rows:
            writer.writerow({field: csv_value(row.get(field, "")) for field in fields})


def main() -> None:
    OUT_DIR.mkdir(exist_ok=True)

    versions_by_month: dict[int, list[dict[str, object]]] = defaultdict(list)
    extraction_rows = []
    for path in sorted(BASE_DIR.glob("*.pdf"), key=lambda p: (month_from_file(p) or 99, alt_from_file(p), p.name)):
        month = month_from_file(path)
        if not month:
            continue
        assignments, method = extract_assignments(path)
        versions_by_month[month].append(
            {
                "path": path,
                "alt": alt_from_file(path),
                "assignments": assignments,
                "method": method,
            }
        )
        extraction_rows.append(
            {
                "mes": month_name(month),
                "alt": alt_from_file(path),
                "arquivo": path.name,
                "metodo": method,
                "servicos_extraidos": len(assignments),
            }
        )

    all_changes = []
    pair_summary = []
    for month, versions in sorted(versions_by_month.items()):
        versions = sorted(versions, key=lambda v: (v["alt"], str(v["path"])))
        readable = [v for v in versions if v["assignments"]]
        for before, after in zip(readable, readable[1:]):
            changes = pair_person_changes(before["assignments"], after["assignments"])
            transitions = Counter(change["transition"] for change in changes)
            pair_summary.append(
                {
                    "mes": month_name(month),
                    "de_alt": before["alt"],
                    "para_alt": after["alt"],
                    "de_arquivo": before["path"].name,
                    "para_arquivo": after["path"].name,
                    "mudancas_pareadas": len(changes),
                    "fds_para_semana": transitions["fim_de_semana_para_dia_de_semana"],
                    "semana_para_fds": transitions["dia_de_semana_para_fim_de_semana"],
                    "mesmo_tipo": transitions["fim_de_semana_para_fim_de_semana"]
                    + transitions["dia_de_semana_para_dia_de_semana"],
                }
            )
            for change in changes:
                all_changes.append(
                    {
                        "mes": month_name(month),
                        "de_alt": before["alt"],
                        "para_alt": after["alt"],
                        "pessoa": change["person"],
                        "data_original": change["from_date"],
                        "data_nova": change["to_date"],
                        "tipo_transicao": change["transition"],
                        "secao_original": change["from_section"],
                        "secao_nova": change["to_section"],
                        "funcao_original": change["from_role"],
                        "funcao_nova": change["to_role"],
                        "arquivo_original": before["path"].name,
                        "arquivo_novo": after["path"].name,
                    }
                )

    per_person = []
    grouped: dict[str, list[dict[str, object]]] = defaultdict(list)
    for change in all_changes:
        grouped[str(change["pessoa"])].append(change)
    for person, changes in sorted(grouped.items()):
        counter = Counter(str(change["tipo_transicao"]) for change in changes)
        per_person.append(
            {
                "pessoa": person,
                "mudancas_total": len(changes),
                "fds_para_semana": counter["fim_de_semana_para_dia_de_semana"],
                "semana_para_fds": counter["dia_de_semana_para_fim_de_semana"],
                "semana_para_semana": counter["dia_de_semana_para_dia_de_semana"],
                "fds_para_fds": counter["fim_de_semana_para_fim_de_semana"],
            }
        )

    per_person.sort(key=lambda row: (-int(row["mudancas_total"]), str(row["pessoa"])))

    write_csv(
        OUT_DIR / "extracao_por_arquivo.csv",
        extraction_rows,
        ["mes", "alt", "arquivo", "metodo", "servicos_extraidos"],
    )
    write_csv(
        OUT_DIR / "mudancas_detalhadas.csv",
        all_changes,
        [
            "mes",
            "de_alt",
            "para_alt",
            "pessoa",
            "data_original",
            "data_nova",
            "tipo_transicao",
            "secao_original",
            "secao_nova",
            "funcao_original",
            "funcao_nova",
            "arquivo_original",
            "arquivo_novo",
        ],
    )
    write_csv(
        OUT_DIR / "mudancas_por_pessoa.csv",
        per_person,
        [
            "pessoa",
            "mudancas_total",
            "fds_para_semana",
            "semana_para_fds",
            "semana_para_semana",
            "fds_para_fds",
        ],
    )
    write_csv(
        OUT_DIR / "resumo_por_alteracao.csv",
        pair_summary,
        [
            "mes",
            "de_alt",
            "para_alt",
            "de_arquivo",
            "para_arquivo",
            "mudancas_pareadas",
            "fds_para_semana",
            "semana_para_fds",
            "mesmo_tipo",
        ],
    )

    total = len(all_changes)
    trans = Counter(str(change["tipo_transicao"]) for change in all_changes)
    report = [
        "# Estatística de mudanças de serviço",
        "",
        f"Arquivos PDF lidos em `{BASE_DIR}`: {len(extraction_rows)}",
        f"Comparações entre versões legíveis do mesmo mês: {len(pair_summary)}",
        f"Mudanças de serviço pareadas por pessoa: {total}",
        "",
        "## Transições",
        "",
        f"- Fim de semana -> dia de semana: {trans['fim_de_semana_para_dia_de_semana']}",
        f"- Dia de semana -> fim de semana: {trans['dia_de_semana_para_fim_de_semana']}",
        f"- Dia de semana -> dia de semana: {trans['dia_de_semana_para_dia_de_semana']}",
        f"- Fim de semana -> fim de semana: {trans['fim_de_semana_para_fim_de_semana']}",
        "",
        "## Top pessoas",
        "",
    ]
    for row in per_person[:20]:
        report.append(
            "- {pessoa}: {mudancas_total} mudanças "
            "(fds->semana {fds_para_semana}, semana->fds {semana_para_fds})".format(**row)
        )
    report.extend(
        [
            "",
            "## Arquivos gerados",
            "",
            "- `mudancas_por_pessoa.csv`",
            "- `mudancas_detalhadas.csv`",
            "- `resumo_por_alteracao.csv`",
            "- `extracao_por_arquivo.csv`",
            "",
            "Observação: quando uma versão tem PDF em imagem, o script usa OCR nativo do macOS. "
            "Se o OCR não retornar linhas capturáveis, o arquivo aparece como `sem_tabela` em "
            "`extracao_por_arquivo.csv`. As mudanças são pareadas quando a mesma pessoa perde um serviço e ganha outro "
            "entre duas versões legíveis consecutivas do mesmo mês.",
        ]
    )
    (OUT_DIR / "relatorio.md").write_text("\n".join(report) + "\n", encoding="utf-8")

    print("\n".join(report[:35]))


if __name__ == "__main__":
    main()
