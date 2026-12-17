#!/usr/bin/env python3
"""
Converte detalhe_YYYY_MM.csv para um XLSX formatado.

Uso:
    python3 detalhe_xlsx.py
    python3 detalhe_xlsx.py detalhe_2026_06.csv
    python3 detalhe_xlsx.py detalhe_2026_06.csv --modelo modelo_detalhe.xlsx
    python3 detalhe_xlsx.py detalhe_2026_06.csv --saida detalhe_2026_06.xlsx
"""

from __future__ import annotations

import argparse
import calendar
import copy
import csv
import re
import unicodedata
from datetime import date, datetime
from pathlib import Path

from detalhe import normalizar_csv_ponto_virgula

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.cell_range import CellRange
    from openpyxl.worksheet.page import PageMargins
except ImportError as erro:
    raise SystemExit(
        "Para converter o detalhe para XLSX, instale openpyxl: "
        "python3 -m pip install openpyxl"
    ) from erro


BASE_DIR = Path(__file__).resolve().parent
ENTRADA_DIR = BASE_DIR / "entrada"

MESES = {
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

DIAS_SEMANA = {
    0: "SEGUNDA-FEIRA",
    1: "TERÇA-FEIRA",
    2: "QUARTA-FEIRA",
    3: "QUINTA-FEIRA",
    4: "SEXTA-FEIRA",
    5: "SÁBADO",
    6: "DOMINGO",
}

ASSINATURA_PADRAO = (
    "JULIO CESAR DE CASTRO ROCHA",
    "Capitão de Corveta",
    "Encarregado da Divisão de Previsões Meteorológicas",
)

CABECALHO_DETALHE = (
    "CENTRO DE HIDROGRAFIA DA MARINHA",
    "SUPERINTENDÊNCIA DE METEOROLOGIA E OCEANOGRAFIA",
    "DIVISÃO DE PREVISÕES METEOCEANOGRÁFICAS",
)

LEGENDA_DETALHE = (
    "Legenda:",
    "(T) Troca de Serviço",
    "(A) Acompanhando Serviço",
)

PADRAO_DETALHE = re.compile(r"^detalhes?_(\d{4})_(\d{2})(?:_ALT-?\d+)?$", re.I)


def limpar(valor: object | None) -> str:
    return str(valor or "").strip()


def limpar_valor(valor: object | None) -> str:
    if valor is None:
        return ""
    if isinstance(valor, date):
        return valor.strftime("%d/%m/%Y")
    return str(valor).strip()


def normalizar_nome(texto: object | None) -> str:
    valor = unicodedata.normalize("NFKD", limpar(texto))
    valor = "".join(caractere for caractere in valor if not unicodedata.combining(caractere))
    valor = valor.upper()
    valor = valor.replace("º", "").replace("°", "")
    valor = re.sub(r"[^A-Z0-9 ]+", " ", valor)
    valor = re.sub(r"\s+", " ", valor)
    return valor.strip()


def detectar_delimitador(caminho: Path) -> str:
    normalizar_csv_ponto_virgula(caminho)
    return ";"


def interpretar_data(texto: str, ano_padrao: int | None = None) -> date:
    try:
        partes = limpar(texto).split("/")
        if len(partes) == 2:
            if ano_padrao is None:
                raise ValueError
            dia, mes = partes
            ano = str(ano_padrao)
        elif len(partes) == 3:
            dia, mes, ano = partes
        else:
            raise ValueError
        ano_numero = int(ano)
        if ano_numero < 100:
            ano_numero += 2000
        return date(ano_numero, int(mes), int(dia))
    except ValueError as erro:
        raise ValueError(f"Data inválida no detalhe: {texto}") from erro


def carregar_feriados(caminho: Path | None) -> dict[date, str]:
    if caminho is None or not caminho.exists():
        return {}

    feriados: dict[date, str] = {}
    delimitador = detectar_delimitador(caminho)
    with caminho.open(newline="", encoding="utf-8-sig") as arquivo:
        leitor = csv.DictReader(arquivo, delimiter=delimitador)
        for linha in leitor:
            data_texto = valor_linha(linha, "data")
            if data_texto:
                feriados[interpretar_data(data_texto)] = valor_linha(
                    linha, "descricao", "descrição", "feriado"
                )
    return feriados


def ler_tabela(caminho: Path) -> list[dict[str, str]]:
    delimitador = detectar_delimitador(caminho)
    with caminho.open(newline="", encoding="utf-8-sig") as arquivo:
        leitor = csv.DictReader(arquivo, delimiter=delimitador)
        return [
            {limpar(chave): limpar_valor(valor) for chave, valor in linha.items() if chave}
            for linha in leitor
            if any(limpar_valor(valor) for valor in linha.values())
        ]


def valor_linha(linha: dict[str, str], *nomes: str) -> str:
    for nome in nomes:
        if nome in linha:
            return limpar(linha.get(nome))

    alvos = {normalizar_nome(nome) for nome in nomes}
    for chave, valor in linha.items():
        if normalizar_nome(chave) in alvos:
            return limpar(valor)
    return ""


def detectar_ano_mes(caminho: Path, linhas: list[dict[str, str]]) -> tuple[int, int]:
    resultado = PADRAO_DETALHE.match(caminho.stem)
    if resultado:
        return int(resultado.group(1)), int(resultado.group(2))

    for linha in linhas:
        data_texto = valor_linha(linha, "data")
        if data_texto:
            dia = interpretar_data(data_texto)
            return dia.year, dia.month
    raise ValueError("Não consegui identificar ano/mês pelo nome do arquivo nem pela coluna data.")


def carregar_detalhe_csv(caminho: Path, feriados: dict[date, str]) -> tuple[list[dict[str, str]], int, int]:
    linhas_csv = ler_tabela(caminho)
    ano, mes = detectar_ano_mes(caminho, linhas_csv)
    linhas: list[dict[str, str]] = []

    for numero_linha, linha in enumerate(linhas_csv, start=2):
        data_texto = valor_linha(linha, "data")
        if not data_texto:
            continue
        dia = interpretar_data(data_texto, ano)
        if dia.year != ano or dia.month != mes:
            raise ValueError(
                f"Linha {numero_linha}: data fora do mês do detalhe: {data_texto}."
            )
        feriado = valor_linha(linha, "feriado", "observacao", "observação", "observacoes", "observações")
        if not feriado:
            feriado = feriados.get(dia, "")
        linhas.append(
            {
                "data": dia.strftime("%d/%m/%Y"),
                "dia_semana": valor_linha(linha, "dia_semana", "d_semana")
                or DIAS_SEMANA[dia.weekday()],
                "grupo": valor_linha(linha, "grupo"),
                "analista_noite": valor_linha(linha, "analista_noite", "auxiliar"),
                "analista_dia": valor_linha(linha, "analista_dia", "supervisor"),
                "operador_dia": valor_linha(linha, "operador_dia", "operador", "digitador"),
                "retem": valor_linha(linha, "retem", "retém"),
                "feriado": feriado,
                "tipo_dia": (
                    "fim_semana_feriado"
                    if dia.weekday() >= 5 or feriado
                    else "dia_semana"
                ),
            }
        )

    if not linhas:
        raise ValueError(f"Nenhuma linha de detalhe encontrada em {caminho}.")
    return linhas, ano, mes


def localizar_detalhe_padrao() -> Path:
    preferidos = [BASE_DIR / "detalhe.csv", BASE_DIR / "detalhes.csv"]
    for caminho in preferidos:
        if caminho.exists():
            return caminho

    candidatos = [
        caminho
        for caminho in BASE_DIR.glob("detalhe*.csv")
        if PADRAO_DETALHE.match(caminho.stem) and "_ALT" not in caminho.stem.upper()
    ]
    if not candidatos:
        raise FileNotFoundError(
            "Não encontrei detalhe.csv nem detalhe_YYYY_MM.csv na pasta do projeto."
        )
    return max(candidatos, key=lambda caminho: caminho.stat().st_mtime)


def resolver_caminho(caminho: Path | None) -> Path | None:
    if caminho is None or caminho.is_absolute() or caminho.parent != Path("."):
        return caminho
    return BASE_DIR / caminho.name


def saida_padrao(entrada: Path, saida: Path | None) -> Path:
    if saida is None:
        return entrada.with_suffix(".xlsx")
    saida = resolver_caminho(saida) or saida
    if saida.suffix.lower() != ".xlsx":
        saida = saida.with_suffix(".xlsx")
    return saida


def salvar_detalhe_xlsx(
    linhas: list[dict[str, str]],
    modelo: Path | None,
    saida: Path,
    ano: int,
    mes: int,
    aba: str | None = None,
) -> None:
    nome_aba = aba or f"{MESES[mes][:3]}{ano}"
    if modelo is None:
        wb = criar_workbook_detalhe_embutido(nome_aba)
        ws = wb[nome_aba]
    else:
        wb = load_workbook(modelo)
        if nome_aba in wb.sheetnames:
            ws = wb[nome_aba]
        else:
            ws_modelo = escolher_aba_modelo_detalhe(wb)
            ws = wb.copy_worksheet(ws_modelo)
            ws.title = nome_aba

    garantir_coluna_grupo_detalhe(ws)
    garantir_coluna_retem_detalhe(ws)
    estilos = capturar_estilos(ws, 1, ws.max_row, 1, ws.max_column)
    alturas = {indice: copy.copy(dim) for indice, dim in ws.row_dimensions.items()}
    larguras = {indice: copy.copy(dim) for indice, dim in ws.column_dimensions.items()}

    ws["B4"] = None
    ws["B5"] = f"DETALHE DE SERVIÇO MENSAL – {MESES[mes]}/{ano}"
    ws.cell(7, 5).value = "ANALISTA NOITE"
    ws.cell(7, 6).value = "ANALISTA DIA"
    ws.cell(7, 7).value = "OPERADOR"
    ws.cell(7, 8).value = "RETÉM"
    coluna_observacao = coluna_por_cabecalho(ws, "OBSERVAÇÕES")
    coluna_final_tabela = max(8, coluna_observacao or 8)

    for indice, linha_escala in enumerate(linhas, start=8):
        dia = interpretar_data(linha_escala["data"])
        ws.cell(indice, 2).value = datetime(dia.year, dia.month, dia.day)
        ws.cell(indice, 3).value = DIAS_SEMANA[dia.weekday()]
        ws.cell(indice, 4).value = linha_escala["grupo"]
        ws.cell(indice, 5).value = linha_escala["analista_noite"]
        ws.cell(indice, 6).value = linha_escala["analista_dia"]
        ws.cell(indice, 7).value = linha_escala["operador_dia"]
        ws.cell(indice, 8).value = linha_escala.get("retem", "")
        if coluna_observacao:
            ws.cell(indice, coluna_observacao).value = observacao_detalhe(linha_escala)

    ultimo_dia = calendar.monthrange(ano, mes)[1]

    linha_assinatura = localizar_linha_assinatura(ws) or 8 + ultimo_dia + 4
    if linha_assinatura + 2 <= ws.max_row:
        limpar_area_assinatura(ws, linha_assinatura)
        ws.cell(linha_assinatura, 6).value = ASSINATURA_PADRAO[0]
        ws.cell(linha_assinatura + 1, 6).value = ASSINATURA_PADRAO[1]
        ws.cell(linha_assinatura + 2, 6).value = ASSINATURA_PADRAO[2]
        if linha_assinatura + 3 <= ws.max_row:
            ws.cell(linha_assinatura + 3, 6).value = None

    aplicar_estilos(ws, estilos)
    for indice, dim in alturas.items():
        ws.row_dimensions[indice] = dim
    for indice, dim in larguras.items():
        ws.column_dimensions[indice] = dim
    limpar_linhas_excedentes_detalhe(ws, ultimo_dia, coluna_final_tabela)
    aplicar_fonte_calibri_detalhe(ws)
    aplicar_cabecalho_institucional_detalhe(ws, ano, mes)
    formatar_linha_cabecalho_detalhe(ws)
    aplicar_sombreamento_dias_especiais(ws, linhas)
    ajustar_altura_automatica_linhas_detalhe(ws, ano, mes)
    formatar_assinatura_detalhe(ws, linha_assinatura)
    formatar_legenda_detalhe(ws, linha_assinatura)
    configurar_impressao_detalhe_uma_pagina(ws)

    saida.parent.mkdir(parents=True, exist_ok=True)
    wb.save(saida)


def criar_workbook_detalhe_embutido(nome_aba: str) -> Workbook:
    wb = Workbook()
    ws = wb.active
    ws.title = nome_aba

    larguras = {
        "A": 1.7,
        "B": 10.7,
        "C": 16,
        "D": 8,
        "E": 21.7,
        "F": 21.7,
        "G": 21.7,
        "H": 21.7,
        "I": 11.5,
        "J": 11.5,
        "K": 11.5,
        "L": 11.5,
    }
    for coluna, largura in larguras.items():
        ws.column_dimensions[coluna].width = largura

    for linha in range(1, 57):
        ws.row_dimensions[linha].height = 18
    for linha in range(8, 39):
        ws.row_dimensions[linha].height = None

    for linha in range(2, 6):
        ws.merge_cells(start_row=linha, start_column=2, end_row=linha, end_column=8)
    for deslocamento, texto in enumerate(CABECALHO_DETALHE, start=2):
        ws.cell(deslocamento, 2).value = texto
        ws.cell(deslocamento, 2).font = Font(bold=True, size=11)
        ws.cell(deslocamento, 2).alignment = Alignment(horizontal="center", vertical="center")
    ws["B5"] = "DETALHE DE SERVIÇO MENSAL"
    ws["B5"].font = Font(bold=True, size=14)
    ws["B5"].alignment = Alignment(horizontal="center", vertical="center")

    cabecalhos = {
        "B7": "DATA",
        "C7": "D. SEMANA",
        "D7": "GRUPO",
        "E7": "ANALISTA NOITE",
        "F7": "ANALISTA DIA",
        "G7": "OPERADOR",
        "H7": "RETÉM",
    }
    preenchimento_cabecalho = PatternFill("solid", fgColor="D9D9D9")
    fonte_cabecalho = Font(color="000000", bold=True)
    borda_fina = Side(style="thin", color="000000")
    borda = Border(left=borda_fina, right=borda_fina, top=borda_fina, bottom=borda_fina)

    for celula, valor in cabecalhos.items():
        ws[celula] = valor
        ws[celula].fill = preenchimento_cabecalho
        ws[celula].font = fonte_cabecalho
        ws[celula].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws[celula].border = borda

    for linha in range(8, 39):
        for coluna in range(2, 9):
            celula = ws.cell(linha, coluna)
            celula.alignment = Alignment(horizontal="center", vertical="center", wrap_text=False)
            celula.border = borda
            if coluna == 2:
                celula.number_format = "DD/MM/YYYY"
            if coluna >= 5:
                celula.font = Font(name="Calibri", size=10)

    linha_assinatura = 42
    for linha in range(linha_assinatura, linha_assinatura + 3):
        ws.merge_cells(start_row=linha, start_column=6, end_row=linha, end_column=8)
        ws.cell(linha, 6).alignment = Alignment(
            horizontal="center", vertical="center", wrap_text=True
        )

    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "B8"
    configurar_impressao_detalhe_uma_pagina(ws)
    return wb


def configurar_impressao_detalhe_uma_pagina(ws) -> None:
    ultima_linha = ultima_linha_preenchida(ws, 2, 8)
    ws.print_area = f"B1:H{ultima_linha}"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.print_options.horizontalCentered = True
    ws.print_options.verticalCentered = False
    ws.page_margins = PageMargins(
        left=0.2,
        right=0.2,
        top=0.25,
        bottom=0.25,
        header=0.1,
        footer=0.1,
    )


def ultima_linha_preenchida(ws, coluna_inicio: int, coluna_fim: int) -> int:
    for linha in range(ws.max_row, 0, -1):
        for coluna in range(coluna_inicio, coluna_fim + 1):
            if limpar_valor(ws.cell(linha, coluna).value):
                return linha
    return 1


def coluna_por_cabecalho(ws, cabecalho: str) -> int | None:
    alvo = normalizar_nome(cabecalho)
    for coluna in range(1, ws.max_column + 1):
        if normalizar_nome(ws.cell(7, coluna).value) == alvo:
            return coluna
    return None


def localizar_linha_assinatura(ws) -> int | None:
    for linha in range(1, ws.max_row + 1):
        for coluna in range(1, ws.max_column + 1):
            if limpar_valor(ws.cell(linha, coluna).value) == ASSINATURA_PADRAO[0]:
                return linha
    return None


def limpar_area_assinatura(ws, linha_assinatura: int) -> None:
    for linha in range(linha_assinatura, min(ws.max_row, linha_assinatura + 4) + 1):
        for coluna in range(6, min(ws.max_column, 8) + 1):
            try:
                ws.cell(linha, coluna).value = None
            except AttributeError:
                pass


def aplicar_cabecalho_institucional_detalhe(ws, ano: int, mes: int) -> None:
    for linha in range(2, 6):
        ws.merge_cells(start_row=linha, start_column=2, end_row=linha, end_column=8)

    for deslocamento, texto in enumerate(CABECALHO_DETALHE, start=2):
        celula = ws.cell(deslocamento, 2)
        celula.value = texto
        celula.font = Font(name="Calibri", bold=True, size=12)
        celula.alignment = Alignment(horizontal="center", vertical="center")

    titulo = ws.cell(5, 2)
    titulo.value = f"DETALHE DE SERVIÇO MENSAL – {MESES[mes]}/{ano}"
    titulo.font = Font(name="Calibri", bold=True, size=12)
    titulo.alignment = Alignment(horizontal="center", vertical="center")


def formatar_linha_cabecalho_detalhe(ws) -> None:
    preenchimento = PatternFill("solid", fgColor="D9D9D9")
    fonte = Font(name="Calibri", color="000000", bold=True)
    for coluna in range(2, 9):
        celula = ws.cell(7, coluna)
        celula.fill = copy.copy(preenchimento)
        celula.font = copy.copy(fonte)
        celula.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def aplicar_fonte_calibri_detalhe(ws) -> None:
    for linha in ws.iter_rows():
        for celula in linha:
            fonte = celula.font
            celula.font = Font(
                name="Calibri",
                size=fonte.sz,
                bold=fonte.bold,
                italic=fonte.italic,
                vertAlign=fonte.vertAlign,
                underline=fonte.underline,
                strike=fonte.strike,
                color=fonte.color,
            )


def aplicar_sombreamento_dias_especiais(ws, linhas: list[dict[str, str]]) -> None:
    preenchimento_escuro = PatternFill("solid", fgColor="DDDDDD")
    preenchimento_claro = PatternFill(fill_type=None)
    for indice, linha_escala in enumerate(linhas, start=8):
        dia = interpretar_data(linha_escala["data"])
        eh_especial = (
            dia.weekday() >= 5
            or bool(linha_escala.get("feriado"))
            or linha_escala.get("tipo_dia") == "fim_semana_feriado"
        )
        for coluna in range(2, 9):
            ws.cell(indice, coluna).fill = copy.copy(
                preenchimento_escuro if eh_especial else preenchimento_claro
            )


def ajustar_altura_automatica_linhas_detalhe(ws, ano: int, mes: int) -> None:
    ultimo_dia = calendar.monthrange(ano, mes)[1]
    for linha in range(8, 8 + ultimo_dia):
        linhas_de_texto = 1
        for coluna in range(2, 9):
            celula = ws.cell(linha, coluna)
            partes = str(celula.value or "").splitlines()
            linhas_de_texto = max(linhas_de_texto, len(partes))
            celula.alignment = Alignment(
                horizontal=celula.alignment.horizontal or "center",
                vertical="center",
                wrap_text=len(partes) > 1,
            )
            if coluna >= 5:
                celula.font = Font(name="Calibri", size=10)
        ws.row_dimensions[linha].height = 17 * linhas_de_texto if linhas_de_texto > 1 else None


def limpar_linhas_excedentes_detalhe(ws, ultimo_dia: int, coluna_final: int) -> None:
    borda_vazia = Border()
    preenchimento_vazio = PatternFill(fill_type=None)
    for linha in range(8 + ultimo_dia, 8 + 31):
        for coluna in range(2, coluna_final + 1):
            celula = ws.cell(linha, coluna)
            try:
                celula.value = None
                celula.border = copy.copy(borda_vazia)
                celula.fill = copy.copy(preenchimento_vazio)
            except AttributeError:
                pass


def garantir_coluna_grupo_detalhe(ws) -> None:
    if limpar_valor(ws.cell(7, 4).value).upper() == "GRUPO":
        ws["B4"] = None
        return

    ranges_mesclados = [CellRange(str(intervalo)) for intervalo in ws.merged_cells.ranges]
    for intervalo in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(intervalo))

    ws.insert_cols(4)
    ws.column_dimensions["D"].width = 8
    ws.cell(7, 4).value = "GRUPO"

    for linha in range(7, ws.max_row + 1):
        origem = ws.cell(linha, 3)
        destino = ws.cell(linha, 4)
        destino._style = copy.copy(origem._style)
        destino.number_format = origem.number_format
        destino.alignment = copy.copy(origem.alignment)

    for intervalo in ranges_mesclados:
        if intervalo.min_col >= 4:
            intervalo.shift(col_shift=1)
        elif intervalo.max_col >= 4:
            intervalo.max_col += 1
        ws.merge_cells(str(intervalo))

    ws["B4"] = None


def garantir_coluna_retem_detalhe(ws) -> None:
    if coluna_por_cabecalho(ws, "RETÉM"):
        return

    coluna_operador = coluna_por_cabecalho(ws, "OPERADOR") or 7
    coluna_retem = coluna_operador + 1
    ranges_mesclados = [CellRange(str(intervalo)) for intervalo in ws.merged_cells.ranges]
    for intervalo in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(intervalo))

    ws.insert_cols(coluna_retem)
    letra_retem = get_column_letter(coluna_retem)
    ws.column_dimensions[letra_retem].width = 21.73
    ws.cell(7, coluna_retem).value = "RETÉM"

    for linha in range(7, ws.max_row + 1):
        origem = ws.cell(linha, coluna_operador)
        destino = ws.cell(linha, coluna_retem)
        destino._style = copy.copy(origem._style)
        destino.number_format = origem.number_format
        destino.alignment = copy.copy(origem.alignment)

    for intervalo in ranges_mesclados:
        if intervalo.min_col >= coluna_retem:
            intervalo.shift(col_shift=1)
        elif intervalo.max_col >= coluna_retem:
            intervalo.max_col += 1
        ws.merge_cells(str(intervalo))


def formatar_assinatura_detalhe(ws, linha_assinatura: int) -> None:
    for intervalo in list(ws.merged_cells.ranges):
        faixa = CellRange(str(intervalo))
        if (
            faixa.min_row >= linha_assinatura
            and faixa.max_row <= linha_assinatura + 3
            and faixa.min_col <= 8
            and faixa.max_col >= 6
        ):
            ws.unmerge_cells(str(intervalo))

    for deslocamento in range(3):
        linha = linha_assinatura + deslocamento
        ws.merge_cells(start_row=linha, start_column=6, end_row=linha, end_column=8)
        celula = ws.cell(linha, 6)
        celula.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        celula.font = copy.copy(celula.font)
        celula.font = Font(
            name="Calibri",
            size=10 if deslocamento == 2 else celula.font.sz,
            bold=(deslocamento == 0),
            italic=celula.font.italic,
            vertAlign=celula.font.vertAlign,
            underline=celula.font.underline,
            strike=celula.font.strike,
            color=celula.font.color,
        )

    for linha in range(linha_assinatura, linha_assinatura + 3):
        ws.row_dimensions[linha].height = max(ws.row_dimensions[linha].height or 15, 18)


def formatar_legenda_detalhe(ws, linha_assinatura: int) -> None:
    for deslocamento, texto in enumerate(LEGENDA_DETALHE):
        linha = linha_assinatura + deslocamento
        celula = ws.cell(linha, 2)
        celula.value = texto
        celula.alignment = Alignment(horizontal="left", vertical="center")
        celula.font = Font(name="Calibri", bold=(deslocamento == 0), size=9)
        ws.row_dimensions[linha].height = max(ws.row_dimensions[linha].height or 15, 16)


def escolher_aba_modelo_detalhe(wb) -> object:
    for nome in ("JUN2026", "MAI2026_ALT2", "MAI2026"):
        if nome in wb.sheetnames:
            return wb[nome]
    return wb[wb.sheetnames[-1]]


def capturar_estilos(
    ws, linha_inicio: int, linha_fim: int, coluna_inicio: int, coluna_fim: int
) -> dict[tuple[int, int], dict[str, object]]:
    estilos = {}
    for linha in range(linha_inicio, linha_fim + 1):
        for coluna in range(coluna_inicio, coluna_fim + 1):
            celula = ws.cell(linha, coluna)
            estilos[(linha, coluna)] = {
                "_style": copy.copy(celula._style),
                "number_format": celula.number_format,
            }
    return estilos


def aplicar_estilos(ws, estilos: dict[tuple[int, int], dict[str, object]]) -> None:
    for (linha, coluna), estilo in estilos.items():
        celula = ws.cell(linha, coluna)
        celula._style = copy.copy(estilo["_style"])
        celula.number_format = str(estilo["number_format"])


def observacao_detalhe(linha: dict[str, str]) -> str:
    partes = []
    if linha.get("feriado"):
        partes.append(linha["feriado"])
    return "\n".join(partes)


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Converte detalhe_YYYY_MM.csv para XLSX formatado."
    )
    parser.add_argument(
        "entrada",
        nargs="?",
        type=Path,
        help="CSV de detalhe. Se omitido, usa o detalhe_YYYY_MM.csv mais recente.",
    )
    parser.add_argument("--saida", type=Path, help="Arquivo XLSX de saída.")
    parser.add_argument("--modelo", type=Path, help="Planilha-modelo XLSX opcional.")
    parser.add_argument("--aba", help="Nome da aba de saída. Padrão: MMMYYYY.")
    parser.add_argument(
        "--feriados",
        type=Path,
        default=ENTRADA_DIR / "feriados.csv",
        help="CSV de feriados usado para sombrear linhas e preencher observações.",
    )
    args = parser.parse_args()

    entrada = resolver_caminho(args.entrada) if args.entrada else localizar_detalhe_padrao()
    if entrada is None or not entrada.exists():
        raise SystemExit(f"Arquivo de entrada não encontrado: {entrada}")

    modelo = resolver_caminho(args.modelo)
    if modelo is not None and not modelo.exists():
        raise SystemExit(f"Modelo não encontrado: {modelo}")

    feriados = carregar_feriados(resolver_caminho(args.feriados))
    linhas, ano, mes = carregar_detalhe_csv(entrada, feriados)
    saida = saida_padrao(entrada, args.saida)

    salvar_detalhe_xlsx(linhas, modelo, saida, ano, mes, args.aba)
    print(f"Detalhe XLSX gerado em: {saida}")


if __name__ == "__main__":
    main()
