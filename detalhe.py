#!/usr/bin/env python3
"""
Gera uma escala de serviço diária mantendo a sequência fixa A, B, C.

Uso:
    python3 detalhe.py --mes 5
    python3 detalhe.py --mes 5 --grupo entrada/grupo_fixo.csv --ausencias entrada/ausencias.csv
    python3 detalhe.py --mes 5 --saida escala_2026_05.csv --saida-saldo saldo_2026_05.csv
    python3 detalhe.py --mes 6 --saida-detalhe detalhe_2026_06.csv
    python3 detalhe.py --mes 6 --escala-anterior escala_2026_05.csv --saldo-anterior saldo_2026_05.csv
    python3 detalhe.py --mes 6 --saldo-por-escala escala_2026_05.csv --saida-saldo saldo_2026_05.csv
    python3 detalhe.py --mes 6 --feriados feriados.csv
    python3 detalhe.py --inicio 2026-06 --fim 2026-08
    python3 detalhe.py --20260601-20270110
    python3 detalhe.py 202606 202608
    python3 detalhe.py --saldo-acumulado
    python3 detalhe.py --saldo-acumulado-inicio 2026-05 --saldo-acumulado-fim 2027-01
    python3 detalhe_xlsx.py detalhe_2026_06.csv

Por padrão o script lê entradas em entrada/ e gera saídas em saídas/.
Se existir a pasta entradas/, ela também é aceita para os arquivos de entrada.
O script trabalha em modo CSV puro. Use detalhe_xlsx.py para gerar o XLSX
formatado a partir do detalhe CSV.
O PDF do detalhe pode ser gerado opcionalmente com --saida-detalhe-pdf.
"""

from __future__ import annotations

import argparse
import calendar
import contextlib
import csv
import io
import itertools
import os
import re
import shlex
import sys
import tempfile
import traceback
import unicodedata
from dataclasses import dataclass, replace
from datetime import date, timedelta
from fractions import Fraction
from pathlib import Path


FUNCOES = (
    ("AD", "Analista dia"),
    ("OD", "Operador dia"),
    ("AN", "Analista noite"),
)

FUNCAO_CATEGORIA_CAMPOS = (
    ("operador_dia_dia_semana", "OD", "dia_semana"),
    ("operador_dia_fim_semana_feriado", "OD", "fim_semana_feriado"),
    ("analista_dia_dia_semana", "AD", "dia_semana"),
    ("analista_dia_fim_semana_feriado", "AD", "fim_semana_feriado"),
    ("analista_noite_dia_semana", "AN", "dia_semana"),
    ("analista_noite_fim_semana_feriado", "AN", "fim_semana_feriado"),
)
CAMPO_FUNCAO_CATEGORIA = {
    (codigo, categoria): campo
    for campo, codigo, categoria in FUNCAO_CATEGORIA_CAMPOS
}
ORDEM_EQUILIBRIO_SENSIVEL = (
    "analista_noite_fim_semana_feriado",
    "analista_dia_fim_semana_feriado",
    "operador_dia_fim_semana_feriado",
    "analista_noite_dia_semana",
    "analista_dia_dia_semana",
    "operador_dia_dia_semana",
)

MARCADOR_TROCA = "(T)"
MARCADOR_ACOMPANHANDO = "(A)"
CAMPOS_TROCA_DETALHE = (
    "analista_noite",
    "auxiliar",
    "analista_dia",
    "supervisor",
    "operador_dia",
    "operador",
    "digitador",
    "retem",
)

ESCALA_CAMPOS = [
    "data",
    "grupo",
    "tipo_dia",
    "feriado",
    "analista_dia",
    "operador_dia",
    "analista_noite",
    "retem",
]

SALDO_CAMPOS = [
    "antiguidade",
    "graduacao",
    "nome",
    "grupo",
    "total_servicos",
    "quantidade_retem",
    "analista_dia",
    "operador_dia",
    "analista_noite",
    "servico_dia_semana",
    "servico_fim_semana_feriado",
    "operador_dia_dia_semana",
    "operador_dia_fim_semana_feriado",
    "analista_dia_dia_semana",
    "analista_dia_fim_semana_feriado",
    "analista_noite_dia_semana",
    "analista_noite_fim_semana_feriado",
    "dias_disponiveis",
    "servico_proporcional_disponivel",
    "credito_anterior",
    "debito_aproveitavel_anterior",
    "credito_anterior_dia_semana",
    "debito_anterior_dia_semana",
    "credito_anterior_fim_semana_feriado",
    "debito_anterior_fim_semana_feriado",
    "total_compensado_dia_semana",
    "total_compensado_fim_semana_feriado",
    "total_compensado",
    "referencia_dia_semana",
    "referencia_fim_semana_feriado",
    "referencia_compensacao",
    "referencia_proporcional",
    "saldo_proporcional",
    "credito_proporcional",
    "debito_proporcional",
    "credito_dia_semana",
    "debito_dia_semana",
    "credito_fim_semana_feriado",
    "debito_fim_semana_feriado",
    "credito_a_compensar",
    "debito_teorico",
    "ausencias_no_mes",
    "ausencia_compensavel",
    "observacao",
]

SALDO_ANUAL_CAMPOS = [
    "antiguidade",
    "graduacao",
    "nome",
    "grupo",
    "meses_considerados",
    "total_servicos_ano",
    "quantidade_retem",
    "analista_dia",
    "operador_dia",
    "analista_noite",
    "servico_dia_semana",
    "servico_fim_semana_feriado",
    "operador_dia_dia_semana",
    "operador_dia_fim_semana_feriado",
    "analista_dia_dia_semana",
    "analista_dia_fim_semana_feriado",
    "analista_noite_dia_semana",
    "analista_noite_fim_semana_feriado",
    "dias_disponiveis",
    "servico_proporcional_disponivel",
    "referencia_dia_semana",
    "referencia_fim_semana_feriado",
    "credito_compensavel_dia_semana",
    "credito_compensavel_fim_semana_feriado",
    "credito_compensavel_total",
    "debito_compensavel_dia_semana",
    "debito_compensavel_fim_semana_feriado",
    "debito_compensavel_total",
    "debito_nao_compensavel_dia_semana",
    "debito_nao_compensavel_fim_semana_feriado",
    "debito_nao_compensavel_total",
    "saldo_compensavel_total",
    "saldo_geral_informativo",
    "ausencias_impedimentos",
    "ausencia_compensavel",
    "arquivos_origem",
    "observacao",
]

SALDO_ACUMULADO_DETALHES_CAMPOS = [
    "antiguidade",
    "graduacao",
    "nome",
    "grupo",
    "meses_considerados",
    "total_servicos",
    "quantidade_retem",
    "analista_dia",
    "operador_dia",
    "analista_noite",
    "servico_dia_semana",
    "servico_fim_semana_feriado",
    "operador_dia_dia_semana",
    "operador_dia_fim_semana_feriado",
    "analista_dia_dia_semana",
    "analista_dia_fim_semana_feriado",
    "analista_noite_dia_semana",
    "analista_noite_fim_semana_feriado",
    "dias_disponiveis",
    "servico_proporcional_disponivel",
    "referencia_dia_semana",
    "referencia_fim_semana_feriado",
    "credito_compensavel_dia_semana",
    "credito_compensavel_fim_semana_feriado",
    "credito_compensavel_total",
    "debito_compensavel_dia_semana",
    "debito_compensavel_fim_semana_feriado",
    "debito_compensavel_total",
    "debito_nao_compensavel_dia_semana",
    "debito_nao_compensavel_fim_semana_feriado",
    "debito_nao_compensavel_total",
    "saldo_compensavel_total",
    "saldo_geral_informativo",
    "ausencias_justificadas",
    "ausencia_compensavel",
    "detalhes_considerados",
    "observacao",
]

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

APELIDOS_DETALHE = {
    "LETICIA": "LETICIA IZABEL",
    "LETCIA": "LETICIA IZABEL",
    "AGATHA": "ÁGATHA",
}

ORDEM_ESCOLHA_FUNCOES = ("AN", "AD", "OD")
FIM_INDEFINIDO = date.max
CAMPOS_RESTRICAO = (
    "so_diurno",
    "so_noturno",
    "so_dia_semana",
    "so_fim_semana_feriado",
    "so_analista",
    "so_operador",
)
BASE_DIR = Path(__file__).resolve().parent
ENTRADA_DIR = BASE_DIR / "entrada"
ENTRADAS_DIR = BASE_DIR / "entradas"
SAIDA_DIR = BASE_DIR / "saídas"


def caminho_entrada(nome: str) -> Path:
    caminho_atual = ENTRADA_DIR / nome
    if caminho_atual.exists():
        return caminho_atual
    caminho_legado = ENTRADAS_DIR / nome
    if caminho_legado.exists():
        return caminho_legado
    return caminho_atual


def caminho_grupo_fixo() -> Path:
    return caminho_entrada("grupo_fixo.csv")


def caminho_saida(nome: str) -> Path:
    return SAIDA_DIR / nome


def caminho_raiz(nome: str) -> Path:
    return BASE_DIR / nome


def detectar_delimitador_csv(caminho: Path) -> str:
    with caminho.open(newline="", encoding="utf-8-sig") as arquivo:
        amostra = arquivo.read(8192)
    if not amostra.strip():
        return ";"
    try:
        return csv.Sniffer().sniff(amostra, delimiters=";,").delimiter
    except csv.Error:
        primeira_linha = next(
            (linha for linha in amostra.splitlines() if linha.strip()),
            "",
        )
        return "," if primeira_linha.count(",") > primeira_linha.count(";") else ";"


def normalizar_csv_ponto_virgula(caminho: Path) -> None:
    if caminho.suffix.lower() != ".csv" or not caminho.exists() or caminho.is_dir():
        return
    if detectar_delimitador_csv(caminho) != ",":
        return

    with caminho.open(newline="", encoding="utf-8-sig") as arquivo:
        linhas = list(csv.reader(arquivo, delimiter=","))

    temporario: Path | None = None
    try:
        with tempfile.NamedTemporaryFile(
            "w",
            newline="",
            encoding="utf-8-sig",
            dir=caminho.parent,
            prefix=f".{caminho.name}.",
            suffix=".tmp",
            delete=False,
        ) as arquivo:
            temporario = Path(arquivo.name)
            escritor = csv.writer(arquivo, delimiter=";", lineterminator="\n")
            escritor.writerows(linhas)
        temporario.replace(caminho)
    except OSError as erro:
        if temporario is not None:
            temporario.unlink(missing_ok=True)
        raise ValueError(
            f"{caminho}: o CSV usa vírgula como separador, mas não foi possível "
            "reescrevê-lo automaticamente com ponto e vírgula."
        ) from erro


def nome_pessoas_mes(ano: int, mes: int) -> str:
    return f"grupo_{ano}_{mes:02d}.csv"


def caminho_pessoas_mes(ano: int, mes: int) -> Path:
    return ENTRADA_DIR / nome_pessoas_mes(ano, mes)


def localizar_pessoas_mes(ano: int, mes: int) -> Path | None:
    nome = nome_pessoas_mes(ano, mes)
    for diretorio in (ENTRADA_DIR, ENTRADAS_DIR):
        caminho = diretorio / nome
        if caminho.exists():
            return caminho
    return None


def resolver_pessoas_padrao(
    informado: Path | None,
    ano: int | None,
    mes: int | None,
) -> Path:
    if informado is not None:
        resolvido = resolver_entrada(informado)
        assert resolvido is not None
        return resolvido
    if ano is not None and mes is not None:
        mensal = localizar_pessoas_mes(ano, mes)
        if mensal is not None:
            return mensal
    return caminho_grupo_fixo()


def resolver_entrada(caminho: Path | None) -> Path | None:
    if caminho is None or caminho.is_absolute():
        return caminho
    if caminho.parent == Path("."):
        caminho_atual = ENTRADA_DIR / caminho.name
        if caminho_atual.exists():
            return caminho_atual
        caminho_legado = ENTRADAS_DIR / caminho.name
        if caminho_legado.exists():
            return caminho_legado
        return caminho_atual
    return caminho


def resolver_saida(caminho: Path | None, nome_padrao: str) -> Path:
    if caminho is None:
        return caminho_saida(nome_padrao)
    if caminho.is_absolute() or caminho.parent != Path("."):
        return caminho
    return caminho_saida(caminho.name)


def resolver_detalhe_saida(caminho: Path | None, nome_padrao: str) -> Path:
    if caminho is None:
        return caminho_raiz(nome_padrao)
    if caminho.is_absolute() or caminho.parent != Path("."):
        return caminho
    return caminho_raiz(caminho.name)


def parsear_ano_mes(texto: str) -> tuple[int, int]:
    resultado = re.fullmatch(r"(\d{4})-?(\d{1,2})", texto.strip())
    if not resultado:
        raise ValueError("Use o formato AAAA-MM ou AAAAMM.")
    ano = int(resultado.group(1))
    mes = int(resultado.group(2))
    if not 1 <= mes <= 12:
        raise ValueError("O mês precisa estar entre 1 e 12.")
    return ano, mes


def parsear_data_periodo(texto: str) -> date | None:
    texto = texto.strip()
    for padrao in (r"(\d{4})-(\d{1,2})-(\d{1,2})", r"(\d{4})(\d{2})(\d{2})"):
        resultado = re.fullmatch(padrao, texto)
        if not resultado:
            continue
        ano, mes, dia = (int(parte) for parte in resultado.groups())
        try:
            return date(ano, mes, dia)
        except ValueError as erro:
            raise ValueError(
                f"Data inválida: {texto}. Use AAAA-MM-DD ou AAAAMMDD."
            ) from erro
    return None


def parsear_limite_periodo(texto: str, fim: bool = False) -> tuple[date, bool]:
    data = parsear_data_periodo(texto)
    if data is not None:
        return data, True

    ano, mes = parsear_ano_mes(texto)
    dia = calendar.monthrange(ano, mes)[1] if fim else 1
    return date(ano, mes, dia), False


def formatar_ano_mes_compacto(ano: int, mes: int) -> str:
    return f"{ano}{mes:02d}"


def formatar_data_compacta(data: date) -> str:
    return data.strftime("%Y%m%d")


def formatar_nome_periodo(
    inicio: date, fim: date, inicio_com_dia: bool, fim_com_dia: bool
) -> str:
    if not inicio_com_dia and not fim_com_dia:
        return (
            f"{formatar_ano_mes_compacto(inicio.year, inicio.month)}_"
            f"{formatar_ano_mes_compacto(fim.year, fim.month)}"
        )
    return f"{formatar_data_compacta(inicio)}_{formatar_data_compacta(fim)}"


def chave_ano_mes(ano: int, mes: int) -> int:
    return ano * 12 + mes


def saida_csv(
    principal: Path | None,
    secundario: Path | None,
    nome_padrao: str,
    resolvedor,
) -> Path:
    base = resolvedor(principal or secundario, nome_padrao)
    return base if base.suffix.lower() == ".csv" else base.with_suffix(".csv")


def letras_grupos(quantidade_grupos: int) -> tuple[str, ...]:
    if not 1 <= quantidade_grupos <= 26:
        raise ValueError("A quantidade de grupos precisa estar entre 1 e 26.")
    return tuple(chr(ord("A") + indice) for indice in range(quantidade_grupos))


@dataclass(frozen=True)
class Pessoa:
    antiguidade: int
    graduacao: str
    nome: str
    grupo: str
    so_diurno: bool = False
    so_noturno: bool = False
    so_dia_semana: bool = False
    so_fim_semana_feriado: bool = False
    so_analista: bool = False
    so_operador: bool = False


@dataclass(frozen=True)
class Ausencia:
    nome: str
    inicio: date
    fim: date
    motivo: str
    compensavel: bool = False
    balancear_domingo_ferias: bool = False

    def contem(self, dia: date) -> bool:
        return self.inicio <= dia <= self.fim


@dataclass(frozen=True)
class RestricaoPeriodo:
    nome: str
    inicio: date
    fim: date
    motivo: str
    so_diurno: bool = False
    so_noturno: bool = False
    so_dia_semana: bool = False
    so_fim_semana_feriado: bool = False
    so_analista: bool = False
    so_operador: bool = False

    def contem(self, dia: date) -> bool:
        return self.inicio <= dia <= self.fim


@dataclass(frozen=True)
class TrocaServico:
    numero_linha: int
    nome_de: str
    dia_de: str
    nome_por: str
    dia_por: str = ""


@dataclass(frozen=True)
class AcompanhamentoServico:
    numero_linha: int
    nome: str
    dia: str
    servico: str


@dataclass
class PlanoMes:
    impedidos: set[tuple[str, date]]
    acompanhamentos: list[AcompanhamentoServico]


@dataclass(frozen=True)
class SaldoAnterior:
    total_servicos: int = 0
    analista_dia: int = 0
    operador_dia: int = 0
    analista_noite: int = 0
    operador_dia_dia_semana: int = 0
    operador_dia_fim_semana_feriado: int = 0
    analista_dia_dia_semana: int = 0
    analista_dia_fim_semana_feriado: int = 0
    analista_noite_dia_semana: int = 0
    analista_noite_fim_semana_feriado: int = 0
    credito: int = 0
    debito_aproveitavel: int = 0
    credito_dia_semana: int = 0
    debito_dia_semana: int = 0
    credito_fim_semana_feriado: int = 0
    debito_fim_semana_feriado: int = 0

    def ajuste(self, categoria: str) -> int:
        if categoria == "fim_semana_feriado":
            return self.credito_fim_semana_feriado - self.debito_fim_semana_feriado
        return self.credito_dia_semana - self.debito_dia_semana


def carregar_dados(
    caminho: Path,
    quantidade_grupos: int = 3,
    caminho_ausencias: Path | None = None,
    ano_padrao: int | None = None,
) -> tuple[list[Pessoa], list[Ausencia], list[RestricaoPeriodo]]:
    if caminho_ausencias is None and caminho.name == "pessoas_ausencias.csv":
        return carregar_dados_unificados(caminho, quantidade_grupos, ano_padrao)

    pessoas = carregar_pessoas(caminho, quantidade_grupos)
    ausencias, restricoes = carregar_ausencias(
        caminho_ausencias,
        pessoas,
        ano_padrao,
        caminho,
    )
    return pessoas, ausencias, restricoes


def carregar_dados_unificados(
    caminho: Path,
    quantidade_grupos: int = 3,
    ano_padrao: int | None = None,
) -> tuple[list[Pessoa], list[Ausencia], list[RestricaoPeriodo]]:
    validar_arquivo_csv(caminho, "arquivo legado unificado")
    pessoas_por_nome: dict[str, tuple[int, Pessoa]] = {}
    ausencias: list[Ausencia] = []
    grupos_validos = set(letras_grupos(quantidade_grupos))

    with caminho.open(newline="", encoding="utf-8-sig") as arquivo:
        leitor = csv.DictReader(arquivo, delimiter=";")
        validar_colunas(leitor.fieldnames or [], caminho)

        for numero_linha, linha in enumerate(leitor, start=2):
            antiguidade = inteiro_obrigatorio(
                linha.get("antiguidade"),
                "antiguidade",
                numero_linha,
            )
            graduacao = texto_obrigatorio(linha.get("graduacao"), "graduacao", numero_linha)
            nome = texto_obrigatorio(linha.get("nome"), "nome", numero_linha)
            grupo = texto_obrigatorio(linha.get("grupo"), "grupo", numero_linha).upper()
            validar_grupo(grupo, nome, numero_linha, grupos_validos)
            so_diurno = booleano_opcional(
                linha.get("so_diurno") or linha.get("apenas_diurno"),
                "so_diurno",
            )
            so_noturno = booleano_opcional(linha.get("so_noturno"), "so_noturno")
            so_dia_semana = booleano_opcional(
                linha.get("so_dia_semana"), "so_dia_semana"
            )
            so_fim_semana_feriado = booleano_opcional(
                linha.get("so_fim_semana_feriado"), "so_fim_semana_feriado"
            )
            so_analista = booleano_opcional(linha.get("so_analista"), "so_analista")
            so_operador = booleano_opcional(linha.get("so_operador"), "so_operador")

            if nome not in pessoas_por_nome:
                pessoa = Pessoa(
                    antiguidade=antiguidade,
                    graduacao=graduacao,
                    nome=nome,
                    grupo=grupo,
                    so_diurno=so_diurno,
                    so_noturno=so_noturno,
                    so_dia_semana=so_dia_semana,
                    so_fim_semana_feriado=so_fim_semana_feriado,
                    so_analista=so_analista,
                    so_operador=so_operador,
                )
                validar_restricoes(pessoa, numero_linha)
                pessoas_por_nome[nome] = (
                    antiguidade,
                    pessoa,
                )

            inicio = limpar(linha.get("ausencia_inicio"))
            fim = limpar(linha.get("ausencia_fim"))
            motivo = limpar(linha.get("motivo"))
            compensavel = booleano_opcional(linha.get("compensavel"), "compensavel")
            balancear_domingo_ferias = booleano_opcional(
                linha.get("balancear_domingo_ferias"),
                "balancear_domingo_ferias",
            )

            if inicio or fim or motivo:
                if not (inicio and motivo):
                    raise ValueError(
                        f"Linha {numero_linha}: preencha ausencia_inicio, "
                        "motivo e, se houver fim, ausencia_fim; ou deixe os campos em branco."
                    )
                inicio_data, fim_data = datas_afastamento(inicio, fim, ano_padrao)
                validar_periodo(inicio_data, fim_data, numero_linha, nome)
                ausencias.append(
                    Ausencia(
                        nome,
                        inicio_data,
                        fim_data,
                        motivo,
                        compensavel,
                        balancear_domingo_ferias,
                    )
                )

    pessoas = [
        pessoa
        for _antiguidade, pessoa in sorted(
            pessoas_por_nome.values(), key=lambda item: item[0]
        )
    ]
    return pessoas, ausencias, []


def carregar_pessoas(caminho: Path, quantidade_grupos: int = 3) -> list[Pessoa]:
    validar_arquivo_csv(caminho, "base de grupos")
    pessoas: list[Pessoa] = []
    nomes: set[str] = set()
    grupos_validos = set(letras_grupos(quantidade_grupos))

    with caminho.open(newline="", encoding="utf-8-sig") as arquivo:
        leitor = csv.DictReader(arquivo, delimiter=";")
        validar_colunas_pessoas(leitor.fieldnames or [], caminho)

        for numero_linha, linha in enumerate(leitor, start=2):
            antiguidade_texto = linha.get("antiguidade")
            antiguidade = (
                inteiro_obrigatorio(
                    antiguidade_texto,
                    "antiguidade",
                    numero_linha,
                )
                if antiguidade_texto is not None
                else numero_linha - 1
            )
            graduacao = limpar(linha.get("graduacao"))
            nome = texto_obrigatorio(linha.get("nome"), "nome", numero_linha)
            grupo = texto_obrigatorio(linha.get("grupo"), "grupo", numero_linha).upper()
            validar_grupo(grupo, nome, numero_linha, grupos_validos)
            if nome in nomes:
                raise ValueError(
                    f"{caminho}: linha {numero_linha}: nome duplicado na base "
                    f"de grupos: {nome}."
                )
            nomes.add(nome)
            pessoas.append(Pessoa(antiguidade, graduacao, nome, grupo))

    return sorted(pessoas, key=lambda pessoa: pessoa.antiguidade)


def carregar_ausencias(
    caminho: Path | None,
    pessoas: list[Pessoa],
    ano_padrao: int | None = None,
    caminho_grupos: Path | None = None,
) -> tuple[list[Ausencia], list[RestricaoPeriodo]]:
    if caminho is None or not caminho.exists():
        return [], []

    normalizar_csv_ponto_virgula(caminho)
    pessoas_por_nome = {pessoa.nome: pessoa for pessoa in pessoas}
    ausencias: list[Ausencia] = []
    restricoes: list[RestricaoPeriodo] = []

    with caminho.open(newline="", encoding="utf-8-sig") as arquivo:
        leitor = csv.DictReader(arquivo, delimiter=";")
        colunas = leitor.fieldnames or []
        validar_colunas_ausencias(colunas, caminho)
        tem_coluna_ausencia = "ausencia" in colunas or "ausência" in colunas

        for numero_linha, linha in enumerate(leitor, start=2):
            nome = texto_obrigatorio(linha.get("nome"), "nome", numero_linha)
            if nome not in pessoas_por_nome:
                origem_grupos = caminho_grupos or Path("base de grupos")
                raise ValueError(
                    f"{caminho}: linha {numero_linha}: {nome} está na base de "
                    f"ausências, mas não está na base de grupos {origem_grupos}."
                )

            inicio = limpar(linha.get("ausencia_inicio") or linha.get("inicio"))
            fim = limpar(linha.get("ausencia_fim") or linha.get("fim"))
            motivo = limpar(linha.get("motivo"))
            marcadas = {
                campo: booleano_opcional(linha.get(campo), campo)
                for campo in CAMPOS_RESTRICAO
            }
            tem_restricao = any(marcadas.values())
            ausencia_marcada = booleano_opcional(
                linha.get("ausencia") or linha.get("ausência"),
                "ausencia",
            )
            compensavel = booleano_opcional(linha.get("compensavel"), "compensavel")
            balancear_domingo_ferias = booleano_opcional(
                linha.get("balancear_domingo_ferias"),
                "balancear_domingo_ferias",
            )
            if not tem_coluna_ausencia:
                ausencia_marcada = bool(inicio or fim)

            if ausencia_marcada or tem_restricao:
                if not motivo:
                    raise ValueError(
                        f"Linha {numero_linha}: informe motivo para {nome}."
                    )
                if not inicio:
                    if tem_coluna_ausencia:
                        raise ValueError(
                            f"Linha {numero_linha}: informe ausencia_inicio para {nome}."
                        )
                    inicio_data = date.min
                    fim_data = interpretar_fim_periodo(fim, ano_padrao)
                else:
                    inicio_data, fim_data = datas_afastamento(inicio, fim, ano_padrao)
                validar_periodo(inicio_data, fim_data, numero_linha, nome)

            if ausencia_marcada:
                ausencias.append(
                    Ausencia(
                        nome,
                        inicio_data,
                        fim_data,
                        motivo,
                        compensavel,
                        balancear_domingo_ferias,
                    )
                )
            elif tem_restricao:
                validar_restricoes_periodo(nome, marcadas, numero_linha)
                restricoes.append(
                    RestricaoPeriodo(
                        nome=nome,
                        inicio=inicio_data,
                        fim=fim_data,
                        motivo=motivo,
                        **marcadas,
                    )
                )
            elif inicio or fim or motivo:
                if not motivo:
                    raise ValueError(
                        f"Linha {numero_linha}: informe motivo para {nome}."
                    )
                raise ValueError(
                    f"Linha {numero_linha}: marque ausencia=sim/x ou alguma "
                    f"restrição para {nome}."
                )

    return ausencias, restricoes


def aplicar_restricoes_pessoas(
    pessoas: list[Pessoa], restricoes: dict[str, dict[str, bool]]
) -> list[Pessoa]:
    resultado = []
    for pessoa in pessoas:
        item = restricoes.get(pessoa.nome, {})
        pessoa_com_restricao = Pessoa(
            antiguidade=pessoa.antiguidade,
            graduacao=pessoa.graduacao,
            nome=pessoa.nome,
            grupo=pessoa.grupo,
            so_diurno=item.get("so_diurno", pessoa.so_diurno),
            so_noturno=item.get("so_noturno", pessoa.so_noturno),
            so_dia_semana=item.get("so_dia_semana", pessoa.so_dia_semana),
            so_fim_semana_feriado=item.get(
                "so_fim_semana_feriado", pessoa.so_fim_semana_feriado
            ),
            so_analista=item.get("so_analista", pessoa.so_analista),
            so_operador=item.get("so_operador", pessoa.so_operador),
        )
        validar_restricoes(pessoa_com_restricao, pessoa.antiguidade + 1)
        resultado.append(pessoa_com_restricao)
    return resultado


def validar_grupo(
    grupo: str, nome: str, numero_linha: int, grupos_validos: set[str]
) -> None:
    if grupo not in grupos_validos:
        raise ValueError(
            f"Linha {numero_linha}: grupo inválido para {nome}: {grupo}. "
            f"Use {', '.join(sorted(grupos_validos))}."
        )


def validar_restricoes(pessoa: Pessoa, numero_linha: int) -> None:
    if pessoa.so_diurno and pessoa.so_noturno:
        raise ValueError(
            f"Linha {numero_linha}: {pessoa.nome} não pode ter so_diurno e "
            "so_noturno ao mesmo tempo."
        )
    if pessoa.so_dia_semana and pessoa.so_fim_semana_feriado:
        raise ValueError(
            f"Linha {numero_linha}: {pessoa.nome} não pode ter so_dia_semana e "
            "so_fim_semana_feriado ao mesmo tempo."
        )
    if pessoa.so_analista and pessoa.so_operador:
        raise ValueError(
            f"Linha {numero_linha}: {pessoa.nome} não pode ter so_analista e "
            "so_operador ao mesmo tempo."
        )
    if pessoa.so_noturno and pessoa.so_operador:
        raise ValueError(
            f"Linha {numero_linha}: {pessoa.nome} não pode ter so_noturno e "
            "so_operador ao mesmo tempo, pois não há posto de operador noturno."
        )


def validar_restricoes_periodo(
    nome: str, marcadas: dict[str, bool], numero_linha: int
) -> None:
    pessoa = Pessoa(
        antiguidade=numero_linha - 1,
        graduacao="",
        nome=nome,
        grupo="A",
        **marcadas,
    )
    validar_restricoes(pessoa, numero_linha)


def validar_periodo(inicio: date, fim: date, numero_linha: int, nome: str) -> None:
    if fim < inicio:
        raise ValueError(
            f"Linha {numero_linha}: data final anterior à data inicial para {nome}."
        )


def validar_arquivo_csv(caminho: Path, descricao: str) -> None:
    if not caminho.exists():
        candidato_raiz = BASE_DIR / caminho.name
        dica = ""
        if caminho.parent in {ENTRADA_DIR, ENTRADAS_DIR} and candidato_raiz.exists():
            dica = (
                f" Existe um arquivo com esse nome na pasta principal "
                f"({candidato_raiz}), mas {descricao} deve ficar em entrada/."
            )
        raise ValueError(
            f"Arquivo de {descricao} não encontrado: {caminho}.{dica}"
        )
    if caminho.is_dir():
        raise ValueError(
            f"Esperava um arquivo CSV de {descricao}, mas recebi uma pasta: {caminho}."
        )
    normalizar_csv_ponto_virgula(caminho)


def descrever_colunas(colunas: list[str]) -> str:
    return ", ".join(colunas) if colunas else "nenhuma coluna identificada"


def validar_colunas(colunas: list[str], caminho: Path) -> None:
    obrigatorias = {
        "graduacao",
        "nome",
        "grupo",
        "ausencia_inicio",
        "ausencia_fim",
        "motivo",
    }
    faltando = obrigatorias - set(colunas)
    if "antiguidade" not in colunas:
        faltando.add("antiguidade")
    if faltando:
        raise ValueError(
            f"{caminho}: colunas ausentes no arquivo legado unificado "
            f"pessoas_ausencias.csv: {', '.join(sorted(faltando))}. "
            f"Colunas encontradas: {descrever_colunas(colunas)}."
        )
    # Colunas opcionais aceitas: so_diurno, so_noturno, so_dia_semana,
    # so_fim_semana_feriado, so_analista, so_operador ou apenas_diurno.
    # Valores aceitos: sim, s, true, 1, x, não, nao, n, false, 0 ou vazio.


def validar_colunas_pessoas(colunas: list[str], caminho: Path) -> None:
    obrigatorias = {"nome", "grupo"}
    faltando = obrigatorias - set(colunas)
    if faltando:
        raise ValueError(
            f"{caminho}: colunas ausentes na base de grupos: "
            f"{', '.join(sorted(faltando))}. Este arquivo deve ser "
            "entrada/grupo_AAAA_MM.csv ou entrada/grupo_fixo.csv, com pelo "
            "menos as colunas nome;grupo. As colunas graduacao e antiguidade "
            "são opcionais; quando antiguidade estiver ausente, a ordem das "
            "linhas define a antiguidade. "
            f"Colunas encontradas: {descrever_colunas(colunas)}."
        )


def validar_colunas_ausencias(colunas: list[str], caminho: Path) -> None:
    obrigatorias = {"graduacao", "nome", "motivo"}
    faltando = obrigatorias - set(colunas)
    if "ausencia_inicio" not in colunas and "inicio" not in colunas:
        faltando.add("ausencia_inicio")
    if "ausencia_fim" not in colunas and "fim" not in colunas:
        faltando.add("ausencia_fim")
    if faltando:
        raise ValueError(
            f"{caminho}: colunas ausentes na base de ausências: "
            f"{', '.join(sorted(faltando))}. Colunas encontradas: "
            f"{descrever_colunas(colunas)}."
        )


def limpar(valor: str | None) -> str:
    return (valor or "").strip()


def texto_obrigatorio(valor: str | None, campo: str, numero_linha: int) -> str:
    texto = limpar(valor)
    if not texto:
        raise ValueError(f"Linha {numero_linha}: campo obrigatório vazio: {campo}.")
    return texto


def inteiro_obrigatorio(valor: str | None, campo: str, numero_linha: int) -> int:
    texto = texto_obrigatorio(valor, campo, numero_linha)
    try:
        return int(texto)
    except ValueError as erro:
        raise ValueError(
            f"Linha {numero_linha}: campo {campo} precisa ser um número inteiro."
        ) from erro


def interpretar_data(texto: str, ano_padrao: int | None = None) -> date:
    try:
        partes = texto.split("/")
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
        raise ValueError(
            f"Data inválida: {texto}. Use DD/MM/AAAA, DD/MM/AA"
            + (", ou DD/MM." if ano_padrao is not None else ".")
        ) from erro


def interpretar_fim_periodo(texto: str, ano_padrao: int | None = None) -> date:
    if not limpar(texto):
        return FIM_INDEFINIDO
    return interpretar_data(texto, ano_padrao)


def datas_afastamento(inicio: str, fim: str, ano_padrao: int | None) -> tuple[date, date]:
    # Um extremo com ano explícito ancora o outro, mesmo em escalas de outro ano.
    if inicio.count("/") == 1 and fim.count("/") == 2:
        termino = interpretar_data(fim)
        referencia = interpretar_data(inicio, 2000)
        anterior = (referencia.month, referencia.day) > (termino.month, termino.day)
        return interpretar_data(inicio, termino.year - int(anterior)), termino
    primeiro = interpretar_data(inicio, ano_padrao)
    if fim.count("/") == 1:
        referencia = interpretar_data(fim, 2000)
        seguinte = (referencia.month, referencia.day) < (primeiro.month, primeiro.day)
        return primeiro, interpretar_data(fim, primeiro.year + int(seguinte))
    return primeiro, interpretar_fim_periodo(fim, ano_padrao)


def formatar_data_fim(fim: date) -> str:
    if fim == FIM_INDEFINIDO:
        return "indefinido"
    return fim.strftime("%d/%m/%Y")


def montar_grupos(pessoas: list[Pessoa], quantidade_grupos: int = 3) -> dict[str, list[Pessoa]]:
    """Monta os grupos pela coluna grupo da base de grupos."""
    grupos: dict[str, list[Pessoa]] = {
        letra: [] for letra in letras_grupos(quantidade_grupos)
    }

    for pessoa in pessoas:
        grupos[pessoa.grupo].append(pessoa)

    return grupos


def motivo_ausencia(nome: str, dia: date, ausencias: list[Ausencia]) -> str | None:
    for ausencia in ausencias:
        if ausencia.nome == nome and ausencia.contem(dia):
            return ausencia.motivo
    return None


def carregar_saldo_anterior(caminho: Path | None) -> dict[str, SaldoAnterior]:
    if caminho is None:
        return {}

    saldos: dict[str, SaldoAnterior] = {}
    for numero_linha, linha in enumerate(ler_tabela(caminho), start=2):
        nome = limpar(linha.get("nome"))
        if not nome:
            continue

        total_servicos = inteiro_opcional(linha.get("total_servicos"), numero_linha)
        analista_dia = inteiro_opcional(linha.get("analista_dia"), numero_linha)
        operador_dia = inteiro_opcional(linha.get("operador_dia"), numero_linha)
        analista_noite = inteiro_opcional(linha.get("analista_noite"), numero_linha)
        funcao_categoria = {
            campo: inteiro_opcional(linha.get(campo), numero_linha)
            for campo, _codigo, _categoria in FUNCAO_CATEGORIA_CAMPOS
        }
        credito = inteiro_opcional(linha.get("credito_a_compensar"), numero_linha)
        debito = inteiro_opcional(linha.get("debito_teorico"), numero_linha)
        credito_dia_semana = inteiro_opcional(
            linha.get("credito_dia_semana"), numero_linha
        )
        debito_dia_semana = inteiro_opcional(
            linha.get("debito_dia_semana"), numero_linha
        )
        credito_fim_semana_feriado = inteiro_opcional(
            linha.get("credito_fim_semana_feriado"), numero_linha
        )
        debito_fim_semana_feriado = inteiro_opcional(
            linha.get("debito_fim_semana_feriado"), numero_linha
        )
        observacao = limpar(linha.get("observacao")).lower()
        ausencias = limpar(linha.get("ausencias_no_mes"))
        ausencia_compensavel = booleano_opcional(
            linha.get("ausencia_compensavel"),
            "ausencia_compensavel",
        )

        # Ausência só gera débito aproveitável quando marcada como compensável.
        if (
            (ausencias or "ausência" in observacao or "impedimento" in observacao)
            and not ausencia_compensavel
        ):
            debito = 0
            debito_dia_semana = 0
            debito_fim_semana_feriado = 0

        if not (credito_dia_semana or credito_fim_semana_feriado):
            credito_dia_semana = credito
        if not (debito_dia_semana or debito_fim_semana_feriado):
            debito_dia_semana = debito

        saldos[nome] = SaldoAnterior(
            total_servicos=total_servicos,
            analista_dia=analista_dia,
            operador_dia=operador_dia,
            analista_noite=analista_noite,
            **funcao_categoria,
            credito=credito,
            debito_aproveitavel=debito,
            credito_dia_semana=credito_dia_semana,
            debito_dia_semana=debito_dia_semana,
            credito_fim_semana_feriado=credito_fim_semana_feriado,
            debito_fim_semana_feriado=debito_fim_semana_feriado,
        )

    return saldos


def carregar_rotacoes(caminho: Path | None) -> list[dict[str, str]]:
    if caminho is None or not caminho.exists():
        return []

    rotacoes: list[dict[str, str]] = []
    for numero_linha, linha in enumerate(ler_tabela(caminho), start=2):
        nome = limpar(linha.get("nome"))
        if not nome:
            continue
        rotacoes.append(
            {
                "ano": limpar(linha.get("ano")),
                "mes": limpar(linha.get("mes")),
                "nome": nome,
                "grupo_de": limpar(linha.get("grupo_de")),
                "grupo_para": limpar(linha.get("grupo_para")),
            }
        )
    return rotacoes


PADRAO_ALTERACAO_GRUPO = re.compile(
    r"Movido de (?P<grupo_de>[A-Z]) para (?P<grupo_para>[A-Z]) "
    r"após saldo de (?P<mes>\d{1,2})/(?P<ano>\d{4})\."
)


def interpretar_alteracao_grupo(texto: str | None) -> dict[str, str] | None:
    resultado = PADRAO_ALTERACAO_GRUPO.fullmatch(limpar(texto))
    if not resultado:
        return None
    return resultado.groupdict()


def carregar_grupos_por_nome(caminho: Path | None) -> dict[str, str]:
    if caminho is None or not caminho.exists():
        return {}

    grupos: dict[str, str] = {}
    linhas = ler_tabela(caminho)
    if not linhas:
        raise ValueError(f"{caminho}: nenhuma linha encontrada na base de grupos.")
    validar_colunas_pessoas(list(linhas[0].keys()), caminho)
    for linha in linhas:
        nome = limpar(linha.get("nome"))
        grupo = limpar(linha.get("grupo")).upper()
        if nome and grupo:
            grupos[nome] = grupo
    return grupos


def rotacoes_ativas_na_base(
    caminho: Path | None,
    grupo_fixo: Path | None = None,
) -> list[dict[str, str]]:
    if caminho is None or not caminho.exists():
        return []

    grupos_fixos = carregar_grupos_por_nome(grupo_fixo)
    rotacoes: list[dict[str, str]] = []
    for linha in ler_tabela(caminho):
        nome = limpar(linha.get("nome"))
        grupo_atual = limpar(linha.get("grupo")).upper()
        alteracao = interpretar_alteracao_grupo(linha.get("alteracao_grupo"))
        grupo_de = grupos_fixos.get(nome)
        grupo_para = grupo_atual

        if not grupo_de and alteracao is not None:
            grupo_de = alteracao["grupo_de"]
        if not grupo_para and alteracao is not None:
            grupo_para = alteracao["grupo_para"]

        if not nome or not grupo_de or not grupo_para or grupo_de == grupo_para:
            continue
        rotacoes.append(
            {
                "ano": alteracao["ano"] if alteracao else "",
                "mes": alteracao["mes"] if alteracao else "",
                "nome": nome,
                "grupo_de": grupo_de,
                "grupo_para": grupo_para,
            }
        )
    return rotacoes


def restaurar_grupos_fixos_pessoas(
    pessoas: list[Pessoa],
    grupo_fixo: Path | None,
) -> list[Pessoa]:
    grupos_fixos = carregar_grupos_por_nome(grupo_fixo)
    if not grupos_fixos:
        return pessoas

    return [
        replace(pessoa, grupo=grupos_fixos[pessoa.nome])
        if pessoa.nome in grupos_fixos
        else pessoa
        for pessoa in pessoas
    ]


def aplicar_rotacoes_a_pessoas(
    pessoas: list[Pessoa], rotacoes: list[dict[str, str]]
) -> list[Pessoa]:
    ultima_rotacao: dict[str, dict[str, str]] = {}
    for rotacao in rotacoes:
        ultima_rotacao[rotacao["nome"]] = rotacao

    resultado: list[Pessoa] = []
    for pessoa in pessoas:
        rotacao = ultima_rotacao.get(pessoa.nome)
        if rotacao and rotacao["grupo_para"]:
            resultado.append(
                replace(pessoa, grupo=rotacao["grupo_para"])
            )
            continue
        resultado.append(pessoa)
    return resultado


def filtrar_rotacoes_anteriores(
    rotacoes: list[dict[str, str]], ano: int, mes: int
) -> list[dict[str, str]]:
    chave_referencia = chave_ano_mes(ano, mes)
    return [
        rotacao
        for rotacao in rotacoes
        if chave_rotacao(rotacao) < chave_referencia
    ]


def chave_rotacao(rotacao: dict[str, str]) -> int:
    try:
        return chave_ano_mes(int(rotacao["ano"]), int(rotacao["mes"]))
    except (KeyError, ValueError):
        return 0


def calcular_saldo_por_grupo(
    pessoas: list[Pessoa],
    contagem: dict[str, dict[str, int]],
    quantidade_grupos: int = 3,
    ausencias: list[Ausencia] | None = None,
    ano: int | None = None,
    mes: int | None = None,
) -> list[dict[str, object]]:
    grupos = {
        grupo: {
            "grupo": grupo,
            "integrantes": 0,
            "integrantes_aptos": 0,
            "total_servicos": 0,
            "analista_dia": 0,
            "operador_dia": 0,
            "analista_noite": 0,
            "servico_dia_semana": 0,
            "servico_fim_semana_feriado": 0,
            "media_servicos": "0.00",
        }
        for grupo in letras_grupos(quantidade_grupos)
    }
    inicio_mes = fim_mes = None
    metade_mes = None
    if ausencias is not None and ano is not None and mes is not None:
        inicio_mes = date(ano, mes, 1)
        fim_mes = date(ano, mes, calendar.monthrange(ano, mes)[1])
        metade_mes = calendar.monthrange(ano, mes)[1] / 2

    for pessoa in pessoas:
        item = contagem[pessoa.nome]
        grupo = grupos[pessoa.grupo]
        grupo["integrantes"] += 1
        if (
            inicio_mes is None
            or fim_mes is None
            or metade_mes is None
            or dias_ausencia_no_periodo(pessoa.nome, ausencias or [], inicio_mes, fim_mes)
            <= metade_mes
        ):
            grupo["integrantes_aptos"] += 1
        grupo["total_servicos"] += item["total"]
        grupo["analista_dia"] += item["AD"]
        grupo["operador_dia"] += item["OD"]
        grupo["analista_noite"] += item["AN"]
        grupo["servico_dia_semana"] += item["dia_semana"]
        grupo["servico_fim_semana_feriado"] += item["fim_semana_feriado"]

    for grupo in grupos.values():
        aptos = int(grupo["integrantes_aptos"])
        total = int(grupo["total_servicos"])
        media = total / aptos if aptos else 0
        grupo["media_servicos"] = f"{media:.2f}"

    return [grupos[grupo] for grupo in letras_grupos(quantidade_grupos)]


def escolher_pessoa_para_mover(
    pessoas: list[Pessoa],
    grupo_origem: str,
    nomes_ignorados: set[str],
) -> Pessoa | None:
    if sum(1 for pessoa in pessoas if pessoa.grupo == grupo_origem) <= 3:
        return None

    for pessoa in reversed(pessoas):
        if pessoa.grupo != grupo_origem:
            continue
        if pessoa.nome in nomes_ignorados:
            continue
        if tem_restricao_exclusiva(pessoa):
            continue
        return pessoa
    return None


def tem_restricao_exclusiva(pessoa: Pessoa) -> bool:
    return any(bool(getattr(pessoa, campo)) for campo in CAMPOS_RESTRICAO)


def calcular_diferenca_grupos(
    grupos: list[dict[str, object]]
) -> tuple[str, str, float] | None:
    if not grupos:
        return None
    ordenado = sorted(grupos, key=lambda item: float(item["media_servicos"]))
    menor = ordenado[0]
    maior = ordenado[-1]
    diferenca = float(maior["media_servicos"]) - float(menor["media_servicos"])
    if diferenca > 1:
        return str(menor["grupo"]), str(maior["grupo"]), diferenca
    return None


def salvar_grupos_saldo(
    linhas: list[dict[str, object]],
    caminho: Path,
) -> None:
    campos = [
        "ano",
        "mes",
        "grupo",
        "integrantes",
        "integrantes_aptos",
        "media_servicos",
        "total_servicos",
        "analista_dia",
        "operador_dia",
        "analista_noite",
        "servico_dia_semana",
        "servico_fim_semana_feriado",
    ]
    with caminho.open("w", newline="", encoding="utf-8-sig") as arquivo:
        escritor = csv.DictWriter(arquivo, fieldnames=campos, delimiter=";")
        escritor.writeheader()
        escritor.writerows(linhas)


def salvar_rotacao(
    rotacoes: list[dict[str, str]],
    caminho: Path,
    meses_substituir: set[tuple[int, int]] | None = None,
) -> None:
    campos = ["ano", "mes", "nome", "grupo_de", "grupo_para"]
    meses_chave = {
        (str(ano), str(mes))
        for ano, mes in (
            meses_substituir
            if meses_substituir is not None
            else {
                (int(rotacao["ano"]), int(rotacao["mes"]))
                for rotacao in rotacoes
            }
        )
    }
    linhas = [
        rotacao
        for rotacao in carregar_rotacoes(caminho)
        if (rotacao["ano"], rotacao["mes"]) not in meses_chave
    ]
    existentes = {
        (
            rotacao["ano"],
            rotacao["mes"],
            rotacao["nome"],
            rotacao["grupo_de"],
            rotacao["grupo_para"],
        )
        for rotacao in linhas
    }
    for rotacao in rotacoes:
        chave = (
            rotacao["ano"],
            rotacao["mes"],
            rotacao["nome"],
            rotacao["grupo_de"],
            rotacao["grupo_para"],
        )
        if chave in existentes:
            continue
        linhas.append(rotacao)
        existentes.add(chave)

    caminho.parent.mkdir(exist_ok=True)
    with caminho.open("w", newline="", encoding="utf-8-sig") as arquivo:
        escritor = csv.DictWriter(
            arquivo,
            fieldnames=campos,
            delimiter=";",
        )
        escritor.writeheader()
        escritor.writerows(linhas)


def salvar_pessoas_mes(
    pessoas: list[Pessoa],
    origem: Path | None,
    destino: Path,
    rotacoes: list[dict[str, str]],
    grupo_fixo: Path | None = None,
) -> None:
    grupo_por_nome = {pessoa.nome: pessoa.grupo for pessoa in pessoas}
    origem_base = grupo_fixo if grupo_fixo is not None and grupo_fixo.exists() else origem

    if origem_base is not None and origem_base.exists():
        linhas = ler_tabela(origem_base)
        if not linhas:
            raise ValueError(
                f"{origem_base}: nenhuma linha encontrada na base de grupos."
            )
        campos = list(linhas[0].keys())
        validar_colunas_pessoas(campos, origem_base)
        for linha in linhas:
            nome = limpar(linha.get("nome"))
            grupo = limpar(linha.get("grupo")).upper()
            if nome and grupo:
                grupo_por_nome[nome] = grupo
    else:
        linhas = [
            {
                "antiguidade": str(pessoa.antiguidade),
                "graduacao": pessoa.graduacao,
                "nome": pessoa.nome,
                "grupo": pessoa.grupo,
            }
            for pessoa in pessoas
        ]
        campos = ["antiguidade", "graduacao", "nome", "grupo"]

    for rotacao in rotacoes:
        grupo_por_nome[rotacao["nome"]] = rotacao["grupo_para"]

    if "alteracao_grupo" not in campos:
        campos.append("alteracao_grupo")

    rotacao_por_nome = {rotacao["nome"]: rotacao for rotacao in rotacoes}
    destino.parent.mkdir(exist_ok=True)
    with destino.open("w", newline="", encoding="utf-8-sig") as arquivo:
        escritor = csv.DictWriter(arquivo, fieldnames=campos, delimiter=";")
        escritor.writeheader()
        for linha in linhas:
            nome = limpar(linha.get("nome"))
            linha["grupo"] = grupo_por_nome.get(nome, limpar(linha.get("grupo")))
            rotacao = rotacao_por_nome.get(nome)
            if rotacao and rotacao.get("motivo") == "garantir_retem":
                linha["alteracao_grupo"] = (
                    f"Movido de {rotacao['grupo_de']} para "
                    f"{rotacao['grupo_para']} para garantir RETÉM em "
                    f"{rotacao['mes']}/{rotacao['ano']}."
                )
            else:
                linha["alteracao_grupo"] = (
                    f"Movido de {rotacao['grupo_de']} para "
                    f"{rotacao['grupo_para']} após saldo de "
                    f"{rotacao['mes']}/{rotacao['ano']}."
                    if rotacao
                    else ""
                )
            escritor.writerow({campo: linha.get(campo, "") for campo in campos})


def salvar_pessoas_proximo_mes(
    pessoas: list[Pessoa],
    pessoas_arquivo: Path | None,
    rotacoes: list[dict[str, str]],
    ano: int,
    mes: int,
    grupo_fixo: Path | None = None,
) -> Path:
    proximo_ano, proximo_mes = obter_mes_seguinte(ano, mes)
    destino = caminho_pessoas_mes(proximo_ano, proximo_mes)
    salvar_pessoas_mes(pessoas, pessoas_arquivo, destino, rotacoes, grupo_fixo)
    return destino


def salvar_pessoas_periodo(
    pessoas: list[Pessoa],
    pessoas_arquivo: Path | None,
    rotacoes: list[dict[str, str]],
    meses: list[tuple[int, int]],
    grupo_fixo: Path | None = None,
) -> list[Path]:
    rotacoes_por_mes: dict[tuple[int, int], list[dict[str, str]]] = {}
    for rotacao in rotacoes:
        chave = (int(rotacao["ano"]), int(rotacao["mes"]))
        rotacoes_por_mes.setdefault(chave, []).append(rotacao)

    destinos: list[Path] = []
    for ano, mes in meses:
        rotacoes_mes = rotacoes_por_mes.get((ano, mes), [])
        proximo_ano, proximo_mes = obter_mes_seguinte(ano, mes)
        destino = caminho_pessoas_mes(proximo_ano, proximo_mes)
        salvar_pessoas_mes(
            pessoas,
            pessoas_arquivo,
            destino,
            rotacoes_mes,
            grupo_fixo,
        )
        destinos.append(destino)
    return destinos


def ajustar_grupos_depois_do_mes(
    pessoas: list[Pessoa],
    contagem: dict[str, dict[str, int]],
    ausencias: list[Ausencia],
    nomes_movidos: set[str],
    ano: int,
    mes: int,
    quantidade_grupos: int = 3,
) -> tuple[list[Pessoa], list[dict[str, object]], list[dict[str, str]]]:
    grupos_saldo = calcular_saldo_por_grupo(
        pessoas,
        contagem,
        quantidade_grupos,
        ausencias,
        ano,
        mes,
    )
    diferenca = calcular_diferenca_grupos(grupos_saldo)
    rotacoes: list[dict[str, str]] = []

    if diferenca is not None:
        grupo_menor_media, grupo_maior_media, _ = diferenca
        pessoa = escolher_pessoa_para_mover(pessoas, grupo_menor_media, nomes_movidos)
        if pessoa:
            nomes_movidos.add(pessoa.nome)
            pessoas = [
                replace(p, grupo=grupo_maior_media)
                if p.nome == pessoa.nome
                else p
                for p in pessoas
            ]
            rotacoes.append(
                {
                    "ano": str(ano),
                    "mes": str(mes),
                    "nome": pessoa.nome,
                    "grupo_de": grupo_menor_media,
                    "grupo_para": grupo_maior_media,
                }
            )

    return pessoas, grupos_saldo, rotacoes


def grupo_possui_escala_com_retem(
    pessoas: list[Pessoa],
    dia: date,
    categoria: str,
    plano: PlanoMes,
    restricoes: list[RestricaoPeriodo],
) -> bool:
    restricoes_dia = restricoes_ativas_no_dia(restricoes, dia)
    disponiveis = [
        pessoa
        for pessoa in pessoas
        if (pessoa.nome, dia) not in plano.impedidos
        and permite_categoria(pessoa, categoria, restricoes_dia.get(pessoa.nome))
    ]
    if len(disponiveis) < 4:
        return False

    for titulares in itertools.permutations(disponiveis, len(ORDEM_ESCOLHA_FUNCOES)):
        if not all(
            permite_funcao(
                pessoa,
                codigo,
                restricoes_dia.get(pessoa.nome),
            )
            for codigo, pessoa in zip(ORDEM_ESCOLHA_FUNCOES, titulares)
        ):
            continue
        titulares_set = set(titulares)
        if any(
            pessoa not in titulares_set
            and any(
                permite_funcao(
                    pessoa,
                    codigo,
                    restricoes_dia.get(pessoa.nome),
                )
                for codigo in ORDEM_ESCOLHA_FUNCOES
            )
            for pessoa in disponiveis
        ):
            return True
    return False


def falhas_retem_mes(
    pessoas: list[Pessoa],
    ano: int,
    mes: int,
    grupo_inicial: str,
    ausencias: list[Ausencia],
    restricoes: list[RestricaoPeriodo],
    feriados: dict[date, str],
    quantidade_grupos: int,
    acompanhamentos: list[AcompanhamentoServico] | None = None,
    automaticos_desde: date = date.min,
) -> list[tuple[date, str]]:
    plano = planejar_mes(
        pessoas, ano, mes, grupo_inicial, quantidade_grupos, ausencias, restricoes,
        feriados, acompanhamentos, automaticos_desde,
    )
    grupos = montar_grupos(pessoas, quantidade_grupos)
    sequencia = letras_grupos(quantidade_grupos)
    deslocamento = sequencia.index(grupo_inicial)
    falhas: list[tuple[date, str]] = []

    for dia_numero in range(1, calendar.monthrange(ano, mes)[1] + 1):
        dia = date(ano, mes, dia_numero)
        grupo = sequencia[(deslocamento + dia_numero - 1) % len(sequencia)]
        if not grupo_possui_escala_com_retem(
            grupos[grupo],
            dia,
            categoria_dia(dia, feriados),
            plano,
            restricoes,
        ):
            falhas.append((dia, grupo))
    return falhas


def media_servicos_anteriores_grupo(
    pessoas: list[Pessoa],
    grupo: str,
    saldos_anteriores: dict[str, SaldoAnterior],
) -> float:
    integrantes = [pessoa for pessoa in pessoas if pessoa.grupo == grupo]
    if not integrantes:
        return float("inf")
    return sum(
        saldos_anteriores.get(pessoa.nome, SaldoAnterior()).total_servicos
        for pessoa in integrantes
    ) / len(integrantes)


def ajustar_grupos_para_garantir_retem(
    pessoas: list[Pessoa],
    ano: int,
    mes: int,
    grupo_inicial: str,
    ausencias: list[Ausencia],
    restricoes: list[RestricaoPeriodo],
    feriados: dict[date, str],
    saldos_anteriores: dict[str, SaldoAnterior],
    nomes_movidos: set[str],
    quantidade_grupos: int = 3,
    acompanhamentos: list[AcompanhamentoServico] | None = None,
    automaticos_desde: date = date.min,
) -> tuple[list[Pessoa], list[dict[str, str]], list[tuple[date, str]]]:
    ajustadas = pessoas
    rotacoes: list[dict[str, str]] = []
    falhas = falhas_retem_mes(
        ajustadas,
        ano,
        mes,
        grupo_inicial,
        ausencias,
        restricoes,
        feriados,
        quantidade_grupos,
        acompanhamentos,
        automaticos_desde,
    )

    while falhas:
        quantidade_anterior = len(falhas)
        grupos_deficitarios = {grupo for _dia, grupo in falhas}
        candidatos: list[
            tuple[int, float, int, str, Pessoa, list[Pessoa], list[tuple[date, str]]]
        ] = []

        for pessoa in ajustadas:
            if pessoa.grupo in grupos_deficitarios:
                continue
            if pessoa.nome in nomes_movidos or tem_restricao_exclusiva(pessoa):
                continue
            if sum(1 for item in ajustadas if item.grupo == pessoa.grupo) <= 4:
                continue

            for grupo_destino in sorted(grupos_deficitarios):
                simuladas = [
                    replace(item, grupo=grupo_destino)
                    if item.nome == pessoa.nome
                    else item
                    for item in ajustadas
                ]
                novas_falhas = falhas_retem_mes(
                    simuladas,
                    ano,
                    mes,
                    grupo_inicial,
                    ausencias,
                    restricoes,
                    feriados,
                    quantidade_grupos,
                    acompanhamentos,
                    automaticos_desde,
                )
                reducao = quantidade_anterior - len(novas_falhas)
                if reducao <= 0:
                    continue
                candidatos.append(
                    (
                        -reducao,
                        media_servicos_anteriores_grupo(
                            ajustadas,
                            pessoa.grupo,
                            saldos_anteriores,
                        ),
                        -pessoa.antiguidade,
                        grupo_destino,
                        pessoa,
                        simuladas,
                        novas_falhas,
                    )
                )

        if not candidatos:
            return ajustadas, rotacoes, falhas

        (
            _reducao,
            _media,
            _antiguidade,
            grupo_destino,
            pessoa,
            ajustadas,
            falhas,
        ) = min(candidatos, key=lambda item: item[:4])
        grupo_origem = pessoa.grupo
        nomes_movidos.add(pessoa.nome)
        rotacoes.append(
            {
                "ano": str(ano),
                "mes": str(mes),
                "nome": pessoa.nome,
                "grupo_de": grupo_origem,
                "grupo_para": grupo_destino,
                "motivo": "garantir_retem",
            }
        )

    return ajustadas, rotacoes, []


def descrever_falhas_retem(falhas: list[tuple[date, str]]) -> str:
    por_grupo: dict[str, list[str]] = {}
    for dia, grupo in falhas:
        por_grupo.setdefault(grupo, []).append(dia.strftime("%d/%m/%Y"))
    return "; ".join(
        f"grupo {grupo}: {', '.join(datas)}"
        for grupo, datas in sorted(por_grupo.items())
    )


def preparar_grupos_mes_para_retem(
    pessoas: list[Pessoa],
    pessoas_arquivo: Path | None,
    ano: int,
    mes: int,
    grupo_inicial: str,
    ausencias: list[Ausencia],
    restricoes: list[RestricaoPeriodo],
    feriados: dict[date, str],
    saldos_anteriores: dict[str, SaldoAnterior],
    nomes_movidos: set[str],
    quantidade_grupos: int,
    acompanhamentos: list[AcompanhamentoServico] | None = None,
    automaticos_desde: date = date.min,
) -> tuple[list[Pessoa], Path | None, list[dict[str, str]], PlanoMes]:
    ajustadas, rotacoes, falhas = ajustar_grupos_para_garantir_retem(
        pessoas,
        ano,
        mes,
        grupo_inicial,
        ausencias,
        restricoes,
        feriados,
        saldos_anteriores,
        nomes_movidos,
        quantidade_grupos,
        acompanhamentos,
        automaticos_desde,
    )
    if falhas:
        raise ValueError(
            "Não foi possível remanejar os grupos sem criar outra falta de "
            f"RETÉM. Dias ainda sem quatro pessoas aptas: "
            f"{descrever_falhas_retem(falhas)}."
        )
    plano = planejar_mes(
        ajustadas, ano, mes, grupo_inicial, quantidade_grupos, ausencias, restricoes,
        feriados, acompanhamentos, automaticos_desde,
    )
    if not rotacoes:
        return ajustadas, pessoas_arquivo, [], plano

    destino = caminho_pessoas_mes(ano, mes)
    salvar_pessoas_mes(
        pessoas,
        pessoas_arquivo,
        destino,
        rotacoes,
        grupo_fixo=None,
    )
    return ajustadas, destino, rotacoes, plano


def saldos_por_linhas(linhas: list[dict[str, str | int]]) -> dict[str, SaldoAnterior]:
    saldos: dict[str, SaldoAnterior] = {}
    for linha in linhas:
        nome = limpar(str(linha.get("nome", "")))
        if not nome:
            continue
        total_servicos = int(linha.get("total_servicos") or 0)
        analista_dia = int(linha.get("analista_dia") or 0)
        operador_dia = int(linha.get("operador_dia") or 0)
        analista_noite = int(linha.get("analista_noite") or 0)
        funcao_categoria = {
            campo: int(linha.get(campo) or 0)
            for campo, _codigo, _categoria in FUNCAO_CATEGORIA_CAMPOS
        }
        credito = int(linha.get("credito_a_compensar") or 0)
        debito = int(linha.get("debito_teorico") or 0)
        credito_dia_semana = int(linha.get("credito_dia_semana") or 0)
        debito_dia_semana = int(linha.get("debito_dia_semana") or 0)
        credito_fim_semana_feriado = int(
            linha.get("credito_fim_semana_feriado") or 0
        )
        debito_fim_semana_feriado = int(
            linha.get("debito_fim_semana_feriado") or 0
        )
        observacao = limpar(str(linha.get("observacao", ""))).lower()
        ausencias = limpar(str(linha.get("ausencias_no_mes", "")))
        ausencia_compensavel = booleano_opcional(
            str(linha.get("ausencia_compensavel", "")),
            "ausencia_compensavel",
        )
        if (
            (ausencias or "ausência" in observacao or "impedimento" in observacao)
            and not ausencia_compensavel
        ):
            debito = 0
            debito_dia_semana = 0
            debito_fim_semana_feriado = 0
        saldos[nome] = SaldoAnterior(
            total_servicos=total_servicos,
            analista_dia=analista_dia,
            operador_dia=operador_dia,
            analista_noite=analista_noite,
            **funcao_categoria,
            credito=credito,
            debito_aproveitavel=debito,
            credito_dia_semana=credito_dia_semana,
            debito_dia_semana=debito_dia_semana,
            credito_fim_semana_feriado=credito_fim_semana_feriado,
            debito_fim_semana_feriado=debito_fim_semana_feriado,
        )
    return saldos


def inteiro_opcional(valor: str | None, numero_linha: int) -> int:
    texto = limpar(valor)
    if not texto:
        return 0
    try:
        return int(texto)
    except ValueError as erro:
        raise ValueError(
            f"Linha {numero_linha}: valor numérico inválido no saldo: {texto}."
        ) from erro


# Retorna False se vazio ou valor negativo, True se valor positivo.
def booleano_opcional(valor: str | None, nome_coluna: str = "valor") -> bool:
    texto = limpar(valor).lower()
    if not texto:
        return False
    if texto in {"sim", "s", "true", "1", "x"}:
        return True
    if texto in {"não", "nao", "n", "false", "0"}:
        return False
    raise ValueError(
        f"Valor inválido na coluna {nome_coluna}. Use sim/não, s/n, "
        "true/false, 1/0, x ou deixe vazio."
    )


def proximo_grupo_por_arquivo_anterior(
    caminho: Path | None, quantidade_grupos: int = 3
) -> str:
    if caminho is None:
        return "A"

    ultima_linha: dict[str, str] | None = None
    for linha in ler_tabela(caminho):
        ultima_linha = linha

    if not ultima_linha:
        return "A"

    ultimo_grupo = limpar(ultima_linha.get("grupo")).upper()
    if not ultimo_grupo:
        return "A"

    sequencia = letras_grupos(quantidade_grupos)
    if ultimo_grupo not in sequencia:
        raise ValueError(
            f"Grupo inválido na última linha do arquivo anterior: {ultimo_grupo}."
        )

    return sequencia[(sequencia.index(ultimo_grupo) + 1) % len(sequencia)]


def proximo_grupo_por_escala_anterior(
    caminho: Path | None, quantidade_grupos: int = 3
) -> str:
    return proximo_grupo_por_arquivo_anterior(caminho, quantidade_grupos)


def detalhe_tem_grupos(caminho: Path | None) -> bool:
    if caminho is None or not caminho.exists():
        return False
    linhas = ler_tabela(caminho)
    if not linhas:
        return False
    return any(limpar(linha.get("grupo")) for linha in linhas)


def ultimos_servicos_por_detalhe(
    caminho: Path | None,
    pessoas: list[Pessoa],
    trocas: list[TrocaServico] | None = None,
) -> dict[str, date]:
    if caminho is None or not caminho.exists():
        return {}
    linhas = list(ler_tabela(caminho))
    ultimos: dict[str, date] = {}
    nomes_validos = {pessoa.nome for pessoa in pessoas}
    for linha in linhas:
        data_texto = limpar(valor_linha(linha, "data"))
        if not data_texto:
            continue
        dia = interpretar_data(data_texto)
        for valor in (
            valor_linha(linha, "analista_dia", "supervisor"),
            valor_linha(linha, "operador_dia", "operador", "digitador"),
            valor_linha(linha, "analista_noite", "auxiliar"),
        ):
            nome = primeiro_nome_detalhe(valor, pessoas)
            if not nome or nome not in nomes_validos:
                continue
            if nome not in ultimos or dia > ultimos[nome]:
                ultimos[nome] = dia
    return ultimos


def info_arquivo_detalhe(caminho: Path) -> tuple[int, int, int] | None:
    resultado = re.match(
        r"^detalhe_(\d{4})_(\d{2})(?:_ALT(\d*))?\.csv$",
        caminho.name,
        re.IGNORECASE,
    )
    if not resultado:
        return None

    ano = int(resultado.group(1))
    mes = int(resultado.group(2))
    if not 1 <= mes <= 12:
        return None

    sufixo_alt = resultado.group(3)
    versao = -1 if sufixo_alt is None else int(sufixo_alt or "0")
    return ano, mes, versao


def ano_mes_por_nome_arquivo_detalhe(caminho: Path) -> tuple[int, int] | None:
    info = info_arquivo_detalhe(caminho)
    if info is None:
        return None
    ano, mes, _versao = info
    return ano, mes


def versao_arquivo_detalhe(caminho: Path) -> int:
    info = info_arquivo_detalhe(caminho)
    return info[2] if info is not None else -1


def localizar_versoes_detalhe_mes(ano: int, mes: int) -> list[Path]:
    versoes: list[Path] = []
    for diretorio in (BASE_DIR, SAIDA_DIR):
        if not diretorio.exists():
            continue
        for caminho in diretorio.iterdir():
            info = info_arquivo_detalhe(caminho)
            if info is None:
                continue
            ano_arquivo, mes_arquivo, _versao = info
            if ano_arquivo == ano and mes_arquivo == mes:
                versoes.append(caminho)
    return versoes


def chave_preferencia_detalhe(caminho: Path) -> tuple[int, int]:
    prioridade_pasta = 1 if caminho.parent == BASE_DIR else 0
    return versao_arquivo_detalhe(caminho), prioridade_pasta


def ultima_versao_detalhe_mes(ano: int, mes: int) -> Path | None:
    versoes = localizar_versoes_detalhe_mes(ano, mes)
    if not versoes:
        return None
    return max(versoes, key=chave_preferencia_detalhe)


def resolver_arquivo_anterior(
    informado: Path | None, ano: int, mes: int, prefixo: str
) -> Path | None:
    if informado is not None:
        return resolver_entrada(informado)

    ano_anterior, mes_anterior = obter_mes_anterior(ano, mes)
    if prefixo == "detalhe":
        return ultima_versao_detalhe_mes(ano_anterior, mes_anterior)

    nomes = [f"{prefixo}_{ano_anterior}_{mes_anterior:02d}.csv"]
    if prefixo == "saldo":
        nomes.append(f"{prefixo}_{ano_anterior}_{mes_anterior:02d}_detalhe.csv")
    candidatos = []
    for nome in nomes:
        candidatos.extend(
            [caminho_raiz(nome)]
            if prefixo == "detalhe"
            else [ENTRADA_DIR / nome, SAIDA_DIR / nome, caminho_raiz(nome)]
        )
    for candidato in candidatos:
        if candidato.exists():
            return candidato
    return None


def obter_mes_anterior(ano: int, mes: int) -> tuple[int, int]:
    if mes == 1:
        return ano - 1, 12
    return ano, mes - 1


def obter_mes_seguinte(ano: int, mes: int) -> tuple[int, int]:
    if mes == 12:
        return ano + 1, 1
    return ano, mes + 1


def iterar_meses(
    inicio_ano: int,
    inicio_mes: int,
    fim_ano: int,
    fim_mes: int,
) -> list[tuple[int, int]]:
    inicio = chave_ano_mes(inicio_ano, inicio_mes)
    fim = chave_ano_mes(fim_ano, fim_mes)
    if inicio > fim:
        raise ValueError("O início do período precisa ser anterior ou igual ao fim.")

    meses = []
    ano = inicio_ano
    mes = inicio_mes
    while chave_ano_mes(ano, mes) <= fim:
        meses.append((ano, mes))
        mes += 1
        if mes == 13:
            mes = 1
            ano += 1
    return meses


def proximo_grupo_por_periodo(
    grupo_inicial: str,
    dias_no_mes: int,
    quantidade_grupos: int,
) -> str:
    sequencia = letras_grupos(quantidade_grupos)
    indice = sequencia.index(grupo_inicial)
    return sequencia[(indice + dias_no_mes) % len(sequencia)]


def carregar_feriados(caminho: Path | None) -> dict[date, str]:
    if caminho is None or not caminho.exists():
        return {}

    normalizar_csv_ponto_virgula(caminho)
    feriados: dict[date, str] = {}
    with caminho.open(newline="", encoding="utf-8-sig") as arquivo:
        leitor = csv.DictReader(arquivo, delimiter=";")
        for numero_linha, linha in enumerate(leitor, start=2):
            data_texto = limpar(linha.get("data"))
            if not data_texto:
                continue
            feriados[interpretar_data(data_texto)] = limpar(linha.get("descricao"))
    return feriados


def categoria_dia(dia: date, feriados: dict[date, str]) -> str:
    if dia.weekday() >= 5 or dia in feriados:
        return "fim_semana_feriado"
    return "dia_semana"


def dia_util(dia: date, feriados: dict[date, str]) -> bool:
    return dia.weekday() < 5 and dia not in feriados


def primeiro_dia_util_da_semana(dia: date, feriados: dict[date, str]) -> date | None:
    inicio_semana = dia.fromordinal(dia.toordinal() - dia.weekday())
    for deslocamento in range(7):
        candidato = inicio_semana.fromordinal(inicio_semana.toordinal() + deslocamento)
        if dia_util(candidato, feriados):
            return candidato
    return None


def ultimo_dia_util_da_semana(dia: date, feriados: dict[date, str]) -> date | None:
    inicio_semana = dia.fromordinal(dia.toordinal() - dia.weekday())
    for deslocamento in range(6, -1, -1):
        candidato = inicio_semana.fromordinal(inicio_semana.toordinal() + deslocamento)
        if dia_util(candidato, feriados):
            return candidato
    return None


def ultimo_dia_util_do_mes(dia: date, feriados: dict[date, str]) -> date | None:
    ultimo = date(dia.year, dia.month, calendar.monthrange(dia.year, dia.month)[1])
    for dia_numero in range(ultimo.day, 0, -1):
        candidato = date(dia.year, dia.month, dia_numero)
        if dia_util(candidato, feriados):
            return candidato
    return None


def motivo_eh_ferias(motivo: str) -> bool:
    texto = normalizar_nome(motivo)
    return "FERIAS" in texto or "FERIAS" in texto.replace("É", "E")


def dias_rotina_domingo_ferias(
    ausencia: Ausencia,
    feriados: dict[date, str],
) -> set[date]:
    if not motivo_eh_ferias(ausencia.motivo):
        return set()

    dias: set[date] = set()
    if ausencia.inicio > date.min and (
        ausencia.inicio.weekday() == 0
        or primeiro_dia_util_da_semana(ausencia.inicio, feriados) == ausencia.inicio
    ):
        dia = ausencia.inicio.fromordinal(ausencia.inicio.toordinal() - 1)
        while categoria_dia(dia, feriados) == "fim_semana_feriado":
            dias.add(dia)
            dia = dia.fromordinal(dia.toordinal() - 1)

    fim_definido = ausencia.fim != FIM_INDEFINIDO
    if fim_definido and (
        ausencia.fim.weekday() == 4
        or ultimo_dia_util_da_semana(ausencia.fim, feriados) == ausencia.fim
        or ultimo_dia_util_do_mes(ausencia.fim, feriados) == ausencia.fim
    ):
        dia = ausencia.fim.fromordinal(ausencia.fim.toordinal() + 1)
        while categoria_dia(dia, feriados) == "fim_semana_feriado":
            dias.add(dia)
            dia = dia.fromordinal(dia.toordinal() + 1)

    return dias


def impedido_por_ausencia(
    nome: str,
    dia: date,
    ausencias: list[Ausencia],
    feriados: dict[date, str],
    *,
    para_saldo: bool = False,
) -> bool:
    """A proteção de um dia em cada ponta independe do motivo e do calendário."""
    for ausencia in ausencias:
        if ausencia.nome != nome:
            continue
        if ausencia.contem(dia):
            return True
        vizinho = (ausencia.inicio - dia).days == 1 or (dia - ausencia.fim).days == 1
        if vizinho and not para_saldo:
            return True
        if dia in dias_rotina_domingo_ferias(ausencia, feriados):
            if not para_saldo or not ausencia.balancear_domingo_ferias:
                return True
        elif vizinho:
            return True
    return False


def exigencias_retorno(ausencias: list[Ausencia]) -> dict[str, list[tuple[date, int]]]:
    """Unifica períodos consecutivos ou sobrepostos sem somar o mesmo dia duas vezes."""
    periodos: dict[str, list[tuple[date, date]]] = {}
    for ausencia in sorted(ausencias, key=lambda item: item.inicio):
        intervalos = periodos.setdefault(ausencia.nome, [])
        if intervalos and (ausencia.inicio - intervalos[-1][1]).days <= 1:
            inicio, fim = intervalos[-1]
            intervalos[-1] = (inicio, max(fim, ausencia.fim))
        else:
            intervalos.append((ausencia.inicio, ausencia.fim))

    retornos: dict[str, list[tuple[date, int]]] = {}
    for nome, intervalos in periodos.items():
        for inicio, fim in intervalos:
            dias = (fim - inicio).days + 1
            if fim != FIM_INDEFINIDO and dias >= 90:
                retornos.setdefault(nome, []).append((fim, 2 if dias >= 180 else 1))
    return retornos


def planejar_mes(
    pessoas: list[Pessoa],
    ano: int,
    mes: int,
    grupo_inicial: str,
    quantidade_grupos: int,
    ausencias: list[Ausencia],
    restricoes: list[RestricaoPeriodo],
    feriados: dict[date, str],
    acompanhamentos: list[AcompanhamentoServico] | None = None,
    automaticos_desde: date = date.min,
) -> PlanoMes:
    """Planeja antes da verificação de cobertura, inclusive em cada remanejamento."""
    inicio = date(ano, mes, 1)
    fim = date(ano, mes, calendar.monthrange(ano, mes)[1])
    grupos = letras_grupos(quantidade_grupos)
    primeiro = grupos.index(grupo_inicial)
    plano = PlanoMes(set(), [])
    por_nome = {p.nome: p for p in pessoas}
    registros: dict[str, dict[date, str]] = {}
    for item in acompanhamentos or []:
        dia = interpretar_data(item.dia, ano)
        nome = item.nome if item.nome in por_nome else nome_detalhe_para_pessoa(item.nome, pessoas)
        if nome not in por_nome:
            continue
        pessoa = por_nome[nome]
        ativas = restricoes_ativas_no_dia(restricoes, dia).get(nome)
        if (
            impedido_por_ausencia(nome, dia, ausencias, feriados)
            or not permite_categoria(pessoa, categoria_dia(dia, feriados), ativas)
            or not permite_funcao(pessoa, item.servico, ativas)
        ):
            if inicio <= dia <= fim:
                raise ValueError(
                    f"Acompanhamento inválido para {nome} em {dia:%d/%m/%Y}. "
                    "Confira ausências, dias protegidos e restrições."
                )
            continue
        agendados = registros.setdefault(nome, {})
        if dia in agendados:
            if agendados[dia] != item.servico and inicio <= dia <= fim:
                raise ValueError(f"Dois acompanhamentos para {nome} em {dia:%d/%m/%Y}.")
            continue
        agendados[dia] = item.servico
        if inicio <= dia <= fim:
            plano.acompanhamentos.append(item)
            plano.impedidos.add((nome, dia))

    retornos = exigencias_retorno(ausencias)
    for numero in range(1, fim.day + 1):
        dia = date(ano, mes, numero)
        grupo = grupos[(primeiro + numero - 1) % quantidade_grupos]
        categoria = categoria_dia(dia, feriados)
        ativas_dia = restricoes_ativas_no_dia(restricoes, dia)
        for pessoa in pessoas:
            nome = pessoa.nome
            if impedido_por_ausencia(nome, dia, ausencias, feriados):
                plano.impedidos.add((nome, dia))
                continue
            periodos = retornos.get(nome, [])
            retorno = next((r for r in reversed(periodos) if r[0] < dia), None)
            if retorno is None:
                continue
            termino, exigidos = retorno
            agendados = registros.setdefault(nome, {})
            realizados = sum(termino < data < dia for data in agendados)
            if realizados >= exigidos:
                continue
            plano.impedidos.add((nome, dia))
            if dia < automaticos_desde or pessoa.grupo != grupo or dia in agendados:
                continue
            # Preserva as datas manuais e só completa as vagas ainda não marcadas.
            proximo = next((fim for fim, _ in periodos if fim > termino), date.max)
            if realizados + sum(dia < data < proximo for data in agendados) >= exigidos:
                continue
            ativas = ativas_dia.get(nome)
            if not permite_categoria(pessoa, categoria, ativas):
                continue
            funcoes = [
                codigo for codigo, _ in FUNCOES if permite_funcao(pessoa, codigo, ativas)
            ]
            if not funcoes:
                continue
            # Distribui retornos simultâneos entre os titulares compatíveis.
            ordem = funcoes[realizados:] + funcoes[:realizados]
            servico = min(
                ordem,
                key=lambda codigo: sum(
                    datas.get(dia) == codigo for datas in registros.values()
                ),
            )
            agendados[dia] = servico
            plano.acompanhamentos.append(
                AcompanhamentoServico(0, nome, dia.strftime("%d/%m/%Y"), servico)
            )
    return plano


def gerar_escala(
    ano: int,
    mes: int,
    pessoas: list[Pessoa],
    ausencias: list[Ausencia],
    restricoes: list[RestricaoPeriodo],
    saldos_anteriores: dict[str, SaldoAnterior],
    grupo_inicial: str,
    feriados: dict[date, str],
    quantidade_grupos: int = 3,
    ultimos_servicos: dict[str, date] | None = None,
    plano: PlanoMes | None = None,
) -> tuple[list[dict[str, str]], dict[str, dict[str, int]]]:
    plano = plano or planejar_mes(
        pessoas, ano, mes, grupo_inicial, quantidade_grupos, ausencias, restricoes, feriados
    )
    grupos = montar_grupos(pessoas, quantidade_grupos)
    indice_antiguidade = {pessoa.nome: indice for indice, pessoa in enumerate(pessoas)}
    contagem = criar_contagem(pessoas)
    historico_servicos_mes: dict[str, list[date]] = {
        pessoa.nome: [] for pessoa in pessoas
    }
    linhas = []
    ultimo_dia = calendar.monthrange(ano, mes)[1]
    inicio_mes = date(ano, mes, 1)
    fim_mes = date(ano, mes, ultimo_dia)
    disponibilidade_mes = {
        pessoa.nome: max(
            ultimo_dia
            - dias_indisponiveis_no_periodo(
                pessoa.nome,
                ausencias,
                inicio_mes,
                fim_mes,
                feriados,
            ),
            1,
        )
        for pessoa in pessoas
    }
    sequencia_grupos = letras_grupos(quantidade_grupos)
    deslocamento = sequencia_grupos.index(grupo_inicial)
    descanso_minimo_ativo = ultimos_servicos is not None
    if ultimos_servicos is None:
        ultimos_servicos = {}

    for dia_numero in range(1, ultimo_dia + 1):
        dia = date(ano, mes, dia_numero)
        categoria = categoria_dia(dia, feriados)
        grupo = sequencia_grupos[
            (deslocamento + dia_numero - 1) % len(sequencia_grupos)
        ]
        escalados = escolher_escalados_do_grupo(
            grupos[grupo],
            dia,
            categoria,
            plano,
            restricoes,
            contagem,
            saldos_anteriores,
            indice_antiguidade,
            disponibilidade_mes,
            ultimo_dia,
            ultimos_servicos,
            descanso_minimo_ativo,
            historico_servicos_mes,
        )
        retem = escolher_retem_do_grupo(
            grupos[grupo],
            dia,
            categoria,
            plano,
            restricoes,
            contagem,
            saldos_anteriores,
            indice_antiguidade,
            escalados,
        )

        for codigo, _descricao in FUNCOES:
            nome = escalados[codigo].nome
            registrar_servico(contagem, nome, codigo, categoria)
            historico_servicos_mes[nome].append(dia)
        if retem:
            registrar_retem(contagem, retem.nome)

        linhas.append(
            {
                "data": dia.strftime("%d/%m/%Y"),
                "grupo": grupo,
                "tipo_dia": categoria,
                "feriado": feriados.get(dia, ""),
                "analista_dia": formatar_pessoa(escalados["AD"]),
                "operador_dia": formatar_pessoa(escalados["OD"]),
                "analista_noite": formatar_pessoa(escalados["AN"]),
                "retem": formatar_pessoa(retem) if retem else "",
            }
        )

    return linhas, contagem


def gerar_detalhe_periodo(
    inicio_ano: int,
    inicio_mes: int,
    fim_ano: int,
    fim_mes: int,
    pessoas: list[Pessoa],
    ausencias: list[Ausencia],
    restricoes: list[RestricaoPeriodo],
    saldos_anteriores: dict[str, SaldoAnterior],
    grupo_inicial: str,
    feriados: dict[date, str],
    quantidade_grupos: int = 3,
    balancear_grupos: bool = True,
    nomes_movidos: set[str] | None = None,
    pessoas_base: list[Pessoa] | None = None,
    trocas: list[TrocaServico] | None = None,
    pessoas_arquivo: Path | None = None,
    ultimos_servicos: dict[str, date] | None = None,
    acompanhamentos: list[AcompanhamentoServico] | None = None,
    automaticos_desde: date = date.min,
) -> tuple[
    list[dict[str, str]],
    list[dict[str, str]],
    dict[tuple[int, int], list[dict[str, str | int]]],
    list[dict[str, object]],
    list[dict[str, str]],
    list[tuple[int, int, int, int, list[str]]],
]:
    linhas_periodo: list[dict[str, str]] = []
    linhas_periodo_alt: list[dict[str, str]] = []
    saldos_por_mes: dict[tuple[int, int], list[dict[str, str | int]]] = {}
    grupos_saldo_por_mes: list[dict[str, object]] = []
    rotacoes: list[dict[str, str]] = []
    grupo_mes = grupo_inicial
    saldo_atual = saldos_anteriores
    nomes_movidos = nomes_movidos or set()
    pessoas_base = pessoas_base or pessoas
    trocas = trocas or []
    registros = list(acompanhamentos or [])
    ultimos_servicos = dict(ultimos_servicos or {})
    resultados_trocas: list[tuple[int, int, int, int, list[str]]] = []

    for indice_mes, (ano, mes) in enumerate(
        iterar_meses(inicio_ano, inicio_mes, fim_ano, fim_mes)
    ):
        pessoas, _arquivo_mes, rotacoes_retem, plano = preparar_grupos_mes_para_retem(
            pessoas,
            pessoas_arquivo if indice_mes == 0 else None,
            ano,
            mes,
            grupo_mes,
            ausencias,
            restricoes,
            feriados,
            saldo_atual,
            nomes_movidos,
            quantidade_grupos,
            registros,
            automaticos_desde,
        )
        if rotacoes_retem:
            nomes_movidos.update(
                rotacao["nome"] for rotacao in rotacoes_retem
            )
        linhas_mes, contagem_mes = gerar_escala(
            ano,
            mes,
            pessoas,
            ausencias,
            restricoes,
            saldo_atual,
            grupo_mes,
            feriados,
            quantidade_grupos,
            ultimos_servicos,
            plano,
        )
        linhas_mes_alt = copiar_linhas_detalhe(linhas_mes)
        trocas_aplicaveis, trocas_aplicadas, mensagens_trocas = aplicar_trocas_mes(
            linhas_mes_alt,
            pessoas,
            trocas,
            ano,
            mes,
            plano,
        )
        aplicar_acompanhamentos_mes(
            linhas_mes_alt, pessoas, plano.acompanhamentos, ano, mes
        )
        registros.extend(a for a in plano.acompanhamentos if a.numero_linha == 0)
        if trocas_aplicaveis:
            resultados_trocas.append(
                (ano, mes, trocas_aplicaveis, trocas_aplicadas, mensagens_trocas)
            )
        linhas_mes_saldo = linhas_mes_alt
        contagem_mes_saldo = recalcular_contagem_detalhe_linhas(
            linhas_mes_saldo,
            pessoas,
            feriados,
        )
        saldo_mes = gerar_saldo(
            pessoas,
            ausencias,
            contagem_mes_saldo,
            saldo_atual,
            ano,
            mes,
            feriados,
        )

        grupos_saldo_mes = calcular_saldo_por_grupo(
            pessoas,
            contagem_mes_saldo,
            quantidade_grupos,
            ausencias,
            ano,
            mes,
        )
        novas_rotacoes: list[dict[str, str]] = []
        if balancear_grupos:
            _pessoas_ajustadas, grupos_saldo_mes, novas_rotacoes = (
                ajustar_grupos_depois_do_mes(
                    pessoas,
                    contagem_mes_saldo,
                    ausencias,
                    nomes_movidos,
                    ano,
                    mes,
                    quantidade_grupos,
                )
            )
            if novas_rotacoes:
                nomes_movidos.update(rotacao["nome"] for rotacao in novas_rotacoes)

        for item in grupos_saldo_mes:
            item["ano"] = ano
            item["mes"] = mes
        grupos_saldo_por_mes.extend(grupos_saldo_mes)

        linhas_periodo.extend(linhas_mes)
        linhas_periodo_alt.extend(linhas_mes_alt)
        saldos_por_mes[(ano, mes)] = saldo_mes
        saldo_atual = saldos_por_linhas(saldo_mes)
        grupo_mes = proximo_grupo_por_periodo(
            grupo_mes,
            calendar.monthrange(ano, mes)[1],
            quantidade_grupos,
        )
        pessoas = aplicar_rotacoes_a_pessoas(pessoas_base, novas_rotacoes)
        if novas_rotacoes:
            rotacoes.extend(novas_rotacoes)

    return (
        linhas_periodo,
        linhas_periodo_alt,
        saldos_por_mes,
        grupos_saldo_por_mes,
        rotacoes,
        resultados_trocas,
    )


def criar_contagem(pessoas: list[Pessoa]) -> dict[str, dict[str, int]]:
    return {
        pessoa.nome: {
            "total": 0,
            "retem": 0,
            "AD": 0,
            "OD": 0,
            "AN": 0,
            "dia_semana": 0,
            "fim_semana_feriado": 0,
            **{
                campo: 0
                for campo, _codigo, _categoria in FUNCAO_CATEGORIA_CAMPOS
            },
        }
        for pessoa in pessoas
    }


def registrar_servico(
    contagem: dict[str, dict[str, int]],
    nome: str,
    codigo_funcao: str,
    categoria: str,
) -> None:
    contagem[nome]["total"] += 1
    contagem[nome][codigo_funcao] += 1
    contagem[nome][categoria] += 1
    campo_funcao_categoria = CAMPO_FUNCAO_CATEGORIA.get((codigo_funcao, categoria))
    if campo_funcao_categoria:
        contagem[nome][campo_funcao_categoria] += 1


def registrar_retem(
    contagem: dict[str, dict[str, int]],
    nome: str,
) -> None:
    """Registra RETÉM separadamente, sem somar um serviço efetivo."""
    contagem[nome]["retem"] += 1


def tem_tres_folgas_entre_servicos(
    nome: str,
    dia: date,
    ultimos_servicos: dict[str, date],
) -> bool:
    ultimo = ultimos_servicos.get(nome)
    if ultimo is None:
        return True
    return (dia - ultimo).days - 1 >= 3


def grupo_tem_tres_disponiveis_com_descanso(
    pessoas: list[Pessoa],
    dia: date,
    categoria: str,
    plano: PlanoMes,
    restricoes: list[RestricaoPeriodo],
    ultimos_servicos: dict[str, date],
) -> bool:
    restricoes_dia = restricoes_ativas_no_dia(restricoes, dia)
    disponiveis = [
        pessoa
        for pessoa in pessoas
        if (pessoa.nome, dia) not in plano.impedidos
        and permite_categoria(pessoa, categoria, restricoes_dia.get(pessoa.nome))
        and tem_tres_folgas_entre_servicos(pessoa.nome, dia, ultimos_servicos)
    ]
    return len(disponiveis) >= 3


def grupo_inicial_por_descanso_transicao(
    pessoas: list[Pessoa],
    ano: int,
    mes: int,
    ausencias: list[Ausencia],
    restricoes: list[RestricaoPeriodo],
    saldos_anteriores: dict[str, SaldoAnterior],
    feriados: dict[date, str],
    quantidade_grupos: int,
    ultimos_servicos: dict[str, date],
    acompanhamentos: list[AcompanhamentoServico] | None = None,
    automaticos_desde: date = date.min,
) -> str | None:
    grupos = montar_grupos(pessoas, quantidade_grupos)
    primeiro_dia = date(ano, mes, 1)
    categoria = categoria_dia(primeiro_dia, feriados)
    primeiro_viavel: str | None = None
    for grupo in letras_grupos(quantidade_grupos):
        plano = planejar_mes(
            pessoas, ano, mes, grupo, quantidade_grupos, ausencias, restricoes,
            feriados, acompanhamentos, automaticos_desde,
        )
        try:
            gerar_escala(
                ano,
                mes,
                pessoas,
                ausencias,
                restricoes,
                saldos_anteriores,
                grupo,
                feriados,
                quantidade_grupos,
                dict(ultimos_servicos),
                plano,
            )
            return grupo
        except ValueError:
            pass
        if grupo_tem_tres_disponiveis_com_descanso(
            grupos[grupo],
            primeiro_dia,
            categoria,
            plano,
            restricoes,
            ultimos_servicos,
        ):
            primeiro_viavel = primeiro_viavel or grupo
    return primeiro_viavel


def escolher_escalados_do_grupo(
    pessoas: list[Pessoa],
    dia: date,
    categoria: str,
    plano: PlanoMes,
    restricoes: list[RestricaoPeriodo],
    contagem: dict[str, dict[str, int]],
    saldos_anteriores: dict[str, SaldoAnterior],
    indice_antiguidade: dict[str, int],
    disponibilidade_mes: dict[str, int],
    dias_no_mes: int,
    ultimos_servicos: dict[str, date],
    descanso_minimo_ativo: bool,
    historico_servicos_mes: dict[str, list[date]],
) -> dict[str, Pessoa]:
    restricoes_dia = restricoes_ativas_no_dia(restricoes, dia)
    disponiveis = [
        pessoa
        for pessoa in pessoas
        if (pessoa.nome, dia) not in plano.impedidos
        and permite_categoria(pessoa, categoria, restricoes_dia.get(pessoa.nome))
        and (
            not descanso_minimo_ativo
            or tem_tres_folgas_entre_servicos(pessoa.nome, dia, ultimos_servicos)
        )
    ]

    if len(disponiveis) < 3:
        raise ValueError(
            f"Não há 3 pessoas disponíveis em {dia.strftime('%d/%m/%Y')} "
            "respeitando ausências, restrições e três folgas entre serviços."
        )

    combinacoes: list[tuple[tuple[object, ...], dict[str, Pessoa]]] = []
    for pessoas_funcoes in itertools.permutations(
        disponiveis,
        len(ORDEM_ESCOLHA_FUNCOES),
    ):
        escalados = dict(zip(ORDEM_ESCOLHA_FUNCOES, pessoas_funcoes))
        if not all(
            permite_funcao(
                pessoa,
                codigo,
                restricoes_dia.get(pessoa.nome),
            )
            for codigo, pessoa in escalados.items()
        ):
            continue
        combinacoes.append(
            (
                pontuar_combinacao_funcoes(
                    escalados,
                    disponiveis,
                    categoria,
                    contagem,
                    saldos_anteriores,
                    indice_antiguidade,
                    disponibilidade_mes,
                    dias_no_mes,
                    dia,
                    historico_servicos_mes,
                ),
                escalados,
            )
        )

    if not combinacoes:
        raise ValueError(
            f"O grupo do dia {dia.strftime('%d/%m/%Y')} não possui combinação "
            "válida para AN, AD e OD considerando as restrições."
        )
    return min(combinacoes, key=lambda item: item[0])[1]


def pontuar_combinacao_funcoes(
    escalados: dict[str, Pessoa],
    disponiveis: list[Pessoa],
    categoria: str,
    contagem: dict[str, dict[str, int]],
    saldos_anteriores: dict[str, SaldoAnterior],
    indice_antiguidade: dict[str, int],
    disponibilidade_mes: dict[str, int],
    dias_no_mes: int,
    dia: date,
    historico_servicos_mes: dict[str, list[date]],
) -> tuple[object, ...]:
    nomes_escalados = {pessoa.nome for pessoa in escalados.values()}
    sequencias_2x1 = []
    for pessoa in escalados.values():
        datas_anteriores = historico_servicos_mes[pessoa.nome]
        if not datas_anteriores or (dia - datas_anteriores[-1]).days != 3:
            continue

        tamanho_sequencia = 1
        for anterior, posterior in zip(
            reversed(datas_anteriores[:-1]),
            reversed(datas_anteriores[1:]),
        ):
            if (posterior - anterior).days != 3:
                break
            tamanho_sequencia += 1
        sequencias_2x1.append(tamanho_sequencia)

    penalidade_2x1 = (
        max(sequencias_2x1, default=0),
        sum(sequencias_2x1),
        len(sequencias_2x1),
    )
    cargas_proporcionais = tuple(
        sorted(
            (
                carga_proporcional_para_escolha(
                    pessoa.nome,
                    1 if pessoa.nome in nomes_escalados else 0,
                    contagem,
                    saldos_anteriores,
                    disponibilidade_mes,
                    dias_no_mes,
                )
                for pessoa in disponiveis
            ),
            reverse=True,
        )
    )
    excesso_equilibrio = (
        max(cargas_proporcionais[0] - cargas_proporcionais[-1] - 1, 0)
        if cargas_proporcionais
        else 0
    )
    campo_atribuido_por_nome = {
        pessoa.nome: CAMPO_FUNCAO_CATEGORIA.get((codigo, categoria))
        for codigo, pessoa in escalados.items()
    }
    cargas_sensiveis = tuple(
        tuple(
            sorted(
                (
                    carga_compilada_funcao_categoria_para_escolha(
                        pessoa.nome,
                        campo,
                        contagem,
                        saldos_anteriores,
                    )
                    + (1 if campo_atribuido_por_nome.get(pessoa.nome) == campo else 0)
                    for pessoa in disponiveis
                ),
                reverse=True,
            )
        )
        for campo in ORDEM_EQUILIBRIO_SENSIVEL
    )
    desequilibrio_funcoes = 0
    cargas_funcoes: list[int] = []
    for codigo, pessoa in escalados.items():
        cargas = [
            carga_compilada_funcao_para_escolha(
                pessoa.nome,
                funcao,
                contagem,
                saldos_anteriores,
            )
            + (1 if funcao == codigo else 0)
            for funcao in ORDEM_ESCOLHA_FUNCOES
        ]
        desequilibrio_funcoes += max(cargas) - min(cargas)
        cargas_funcoes.append(cargas[ORDEM_ESCOLHA_FUNCOES.index(codigo)])

    antiguidade = tuple(
        -indice_antiguidade[escalados[codigo].nome]
        for codigo in ORDEM_ESCOLHA_FUNCOES
    )
    nomes = tuple(escalados[codigo].nome for codigo in ORDEM_ESCOLHA_FUNCOES)
    return (
        penalidade_2x1,
        excesso_equilibrio,
        cargas_proporcionais,
        cargas_sensiveis,
        tuple(sorted(cargas_funcoes, reverse=True)),
        desequilibrio_funcoes,
        antiguidade,
        nomes,
    )


def escolher_pessoa_para_funcao(
    codigo_funcao: str,
    funcoes_restantes: tuple[str, ...],
    disponiveis: list[Pessoa],
    escalados_parciais: dict[str, Pessoa],
    dia: date,
    categoria: str,
    contagem: dict[str, dict[str, int]],
    saldos_anteriores: dict[str, SaldoAnterior],
    indice_antiguidade: dict[str, int],
    restricoes_dia: dict[str, dict[str, bool]],
) -> Pessoa:
    candidatos: list[Pessoa] = []

    for pessoa in disponiveis:
        if pessoa in escalados_parciais.values():
            continue
        if not permite_funcao(
            pessoa, codigo_funcao, restricoes_dia.get(pessoa.nome)
        ):
            continue

        tentativa = {**escalados_parciais, codigo_funcao: pessoa}
        if not permite_completar_funcoes(
            tentativa,
            funcoes_restantes,
            disponiveis,
            restricoes_dia,
        ):
            continue

        candidatos.append(pessoa)

    if not candidatos:
        raise ValueError(
            f"O grupo do dia {dia.strftime('%d/%m/%Y')} não possui pessoa válida "
            f"para {codigo_funcao} considerando as escolhas anteriores."
        )

    return escolher_por_menores_e_antiguidade(
        candidatos,
        (
            lambda pessoa: carga_compilada_para_escolha(
                pessoa.nome, contagem, saldos_anteriores
            ),
            lambda pessoa: carga_compilada_funcao_para_escolha(
                pessoa.nome, codigo_funcao, contagem, saldos_anteriores
            ),
            lambda pessoa: -indice_antiguidade[pessoa.nome],
        ),
    )


def escolher_por_menores_e_antiguidade(
    candidatos: list[Pessoa],
    criterios: tuple,
) -> Pessoa:
    restantes = candidatos
    for criterio in criterios:
        menor = min(criterio(pessoa) for pessoa in restantes)
        restantes = [pessoa for pessoa in restantes if criterio(pessoa) == menor]
        if len(restantes) == 1:
            return restantes[0]
    return restantes[0]


def permite_completar_funcoes(
    escalados_parciais: dict[str, Pessoa],
    funcoes_restantes: tuple[str, ...],
    disponiveis: list[Pessoa],
    restricoes_dia: dict[str, dict[str, bool]],
) -> bool:
    if not funcoes_restantes:
        return True

    codigo_funcao = funcoes_restantes[0]
    for pessoa in disponiveis:
        if pessoa in escalados_parciais.values():
            continue
        if not permite_funcao(
            pessoa, codigo_funcao, restricoes_dia.get(pessoa.nome)
        ):
            continue
        tentativa = {**escalados_parciais, codigo_funcao: pessoa}
        if permite_completar_funcoes(
            tentativa,
            funcoes_restantes[1:],
            disponiveis,
            restricoes_dia,
        ):
            return True

    return False


def pontuar_pessoa_funcao(
    pessoa: Pessoa,
    codigo_funcao: str,
    categoria: str,
    contagem: dict[str, dict[str, int]],
    saldos_anteriores: dict[str, SaldoAnterior],
    indice_antiguidade: dict[str, int],
) -> tuple[int, ...]:
    return (
        carga_compilada_para_escolha(
            pessoa.nome, contagem, saldos_anteriores
        ) + 1,
        carga_compilada_funcao_para_escolha(
            pessoa.nome, codigo_funcao, contagem, saldos_anteriores
        ) + 1,
        -indice_antiguidade[pessoa.nome],
    )


def escolher_retem_do_grupo(
    pessoas: list[Pessoa],
    dia: date,
    categoria: str,
    plano: PlanoMes,
    restricoes: list[RestricaoPeriodo],
    contagem: dict[str, dict[str, int]],
    saldos_anteriores: dict[str, SaldoAnterior],
    indice_antiguidade: dict[str, int],
    escalados: dict[str, Pessoa],
) -> Pessoa | None:
    titulares = set(escalados.values())
    restricoes_dia = restricoes_ativas_no_dia(restricoes, dia)
    folgados = [
        pessoa
        for pessoa in pessoas
        if pessoa not in titulares
        and (pessoa.nome, dia) not in plano.impedidos
        and permite_categoria(pessoa, categoria, restricoes_dia.get(pessoa.nome))
    ]
    if not folgados:
        return None

    universais = [
        pessoa
        for pessoa in folgados
        if all(
            permite_funcao(pessoa, codigo, restricoes_dia.get(pessoa.nome))
            for codigo in ("AN", "AD", "OD")
        )
    ]
    candidatos_base = universais or [
        pessoa
        for pessoa in folgados
        if any(
            permite_funcao(pessoa, codigo, restricoes_dia.get(pessoa.nome))
            for codigo in ("AN", "AD", "OD")
        )
    ]
    if not candidatos_base:
        return None

    return escolher_por_menores_e_antiguidade(
        candidatos_base,
        (
            lambda pessoa: 0 if pessoa in universais else 1,
            lambda pessoa: carga_compilada_para_escolha(
                pessoa.nome, contagem, saldos_anteriores
            ),
            lambda pessoa: -indice_antiguidade[pessoa.nome],
        ),
    )


def restricoes_ativas_no_dia(
    restricoes: list[RestricaoPeriodo], dia: date
) -> dict[str, dict[str, bool]]:
    ativas: dict[str, dict[str, bool]] = {}
    for restricao in restricoes:
        if not restricao.contem(dia):
            continue
        acumulada = ativas.setdefault(
            restricao.nome, {campo: False for campo in CAMPOS_RESTRICAO}
        )
        for campo in CAMPOS_RESTRICAO:
            acumulada[campo] = acumulada[campo] or bool(getattr(restricao, campo))
    return ativas


def restricao_marcada(
    pessoa: Pessoa, restricao: dict[str, bool] | None, campo: str
) -> bool:
    return bool(getattr(pessoa, campo) or (restricao or {}).get(campo))


def permite_categoria(
    pessoa: Pessoa, categoria: str, restricao: dict[str, bool] | None = None
) -> bool:
    if restricao_marcada(pessoa, restricao, "so_dia_semana") and categoria != "dia_semana":
        return False
    if (
        restricao_marcada(pessoa, restricao, "so_fim_semana_feriado")
        and categoria != "fim_semana_feriado"
    ):
        return False
    return True


def permite_funcao(
    pessoa: Pessoa, codigo_funcao: str, restricao: dict[str, bool] | None = None
) -> bool:
    if restricao_marcada(pessoa, restricao, "so_diurno") and codigo_funcao == "AN":
        return False
    if restricao_marcada(pessoa, restricao, "so_noturno") and codigo_funcao != "AN":
        return False
    if restricao_marcada(pessoa, restricao, "so_analista") and codigo_funcao == "OD":
        return False
    if restricao_marcada(pessoa, restricao, "so_operador") and codigo_funcao != "OD":
        return False
    return True


def total_ajustado(
    nome: str,
    categoria: str,
    contagem: dict[str, dict[str, int]],
    saldos_anteriores: dict[str, SaldoAnterior],
) -> int:
    saldo = saldos_anteriores.get(nome, SaldoAnterior())
    return contagem[nome][categoria] + saldo.ajuste(categoria)


def total_ajustado_geral(
    nome: str,
    contagem: dict[str, dict[str, int]],
    saldos_anteriores: dict[str, SaldoAnterior],
) -> int:
    saldo = saldos_anteriores.get(nome, SaldoAnterior())
    return (
        contagem[nome]["total"]
        + saldo.ajuste("dia_semana")
        + saldo.ajuste("fim_semana_feriado")
    )


def carga_proporcional_para_escolha(
    nome: str,
    incremento: int,
    contagem: dict[str, dict[str, int]],
    saldos_anteriores: dict[str, SaldoAnterior],
    disponibilidade_mes: dict[str, int],
    dias_no_mes: int,
) -> Fraction:
    saldo = saldos_anteriores.get(nome, SaldoAnterior())
    disponiveis = max(disponibilidade_mes.get(nome, dias_no_mes), 1)
    carga_mes = Fraction(
        (contagem[nome]["total"] + incremento) * dias_no_mes,
        disponiveis,
    )
    return Fraction(saldo.total_servicos, 1) + carga_mes


def carga_compilada_para_escolha(
    nome: str,
    contagem: dict[str, dict[str, int]],
    saldos_anteriores: dict[str, SaldoAnterior],
) -> int:
    saldo = saldos_anteriores.get(nome, SaldoAnterior())
    return saldo.total_servicos + contagem[nome]["total"]


def carga_compilada_funcao_para_escolha(
    nome: str,
    codigo_funcao: str,
    contagem: dict[str, dict[str, int]],
    saldos_anteriores: dict[str, SaldoAnterior],
) -> int:
    saldo = saldos_anteriores.get(nome, SaldoAnterior())
    anterior = {
        "AD": saldo.analista_dia,
        "OD": saldo.operador_dia,
        "AN": saldo.analista_noite,
    }[codigo_funcao]
    return anterior + contagem[nome][codigo_funcao]


def carga_compilada_funcao_categoria_para_escolha(
    nome: str,
    campo: str,
    contagem: dict[str, dict[str, int]],
    saldos_anteriores: dict[str, SaldoAnterior],
) -> int:
    saldo = saldos_anteriores.get(nome, SaldoAnterior())
    return int(getattr(saldo, campo, 0)) + contagem[nome][campo]


def formatar_pessoa(pessoa: Pessoa) -> str:
    return f"{pessoa.graduacao} {pessoa.nome}"


def salvar_escala(linhas: list[dict[str, str]], caminho: Path) -> None:
    campos = ESCALA_CAMPOS
    if caminho.suffix.lower() == ".xlsx":
        raise ValueError("XLSX não é gerado por escala_servico.py. Use saída .csv.")

    with caminho.open("w", newline="", encoding="utf-8-sig") as arquivo:
        escritor = csv.DictWriter(arquivo, fieldnames=campos, delimiter=";")
        escritor.writeheader()
        for linha in linhas:
            escritor.writerow({campo: limpar_texto_csv(linha.get(campo, "")) for campo in campos})


def ler_tabela(caminho: Path) -> list[dict[str, str]]:
    if caminho.suffix.lower() == ".xlsx":
        raise ValueError("XLSX não é lido por escala_servico.py. Use arquivo .csv.")

    normalizar_csv_ponto_virgula(caminho)
    with caminho.open(newline="", encoding="utf-8-sig") as arquivo:
        leitor = csv.DictReader(arquivo, delimiter=";")
        return [
            {chave: limpar_valor(valor) for chave, valor in linha.items() if chave}
            for linha in leitor
        ]


def limpar_valor(valor: object) -> str:
    if valor is None:
        return ""
    if isinstance(valor, date):
        return valor.strftime("%d/%m/%Y")
    return str(valor).strip()


def limpar_texto_csv(valor: str | None) -> str:
    if valor is None:
        return ""
    return str(valor).replace("\r\n", "\n").replace("\r", "\n").strip()


def ler_linhas_csv_auto(caminho: Path) -> list[list[str]]:
    normalizar_csv_ponto_virgula(caminho)
    with caminho.open(newline="", encoding="utf-8-sig") as arquivo:
        return list(csv.reader(arquivo, delimiter=";"))


def importar_escala_legada(
    caminho: Path,
    pessoas: list[Pessoa],
    ano: int,
    mes: int,
    feriados: dict[date, str],
) -> dict[str, dict[str, int]]:
    nomes_validos = {pessoa.nome for pessoa in pessoas}
    contagem = criar_contagem(pessoas)
    mes_nome = MESES[mes]
    ignorados: set[str] = set()

    linhas = ler_linhas_csv_auto(caminho)

    for indice, linha in enumerate(linhas):
        if not linha or linha[0].strip().upper() not in {"SUPERVISOR", "AUXILIAR"}:
            continue
        if indice == 0 or indice + 1 >= len(linhas):
            continue

        meses = preencher_meses(linhas[indice - 1])
        dias = linha
        colunas_mes = [
            coluna
            for coluna in range(2, len(dias))
            if coluna < len(meses)
            and meses[coluna] == mes_nome
            and limpar(dias[coluna]).isdigit()
        ]

        for pessoa_linha in linhas[indice + 2 :]:
            if linha_vazia(pessoa_linha):
                break

            graduacao = limpar(campo(pessoa_linha, 0))
            nome = limpar(campo(pessoa_linha, 1))
            if not graduacao or not nome:
                continue
            if nome not in nomes_validos:
                ignorados.add(nome)
                continue

            for coluna in colunas_mes:
                marca = limpar(campo(pessoa_linha, coluna)).upper()
                if marca == "T":
                    marca = "D"
                if marca not in {"D", "N"}:
                    continue

                dia = date(ano, mes, int(dias[coluna]))
                categoria = categoria_dia(dia, feriados)
                if marca == "N":
                    registrar_servico(contagem, nome, "AN", categoria)
                else:
                    registrar_servico(contagem, nome, "AD", categoria)

    if ignorados:
        print("Nomes ignorados na escala legada:", ", ".join(sorted(ignorados)))

    return contagem


def importar_escala_gerada(
    caminho: Path,
    pessoas: list[Pessoa],
    feriados: dict[date, str],
) -> dict[str, dict[str, int]]:
    contagem = criar_contagem(pessoas)
    nomes_validos = {pessoa.nome for pessoa in pessoas}
    ignorados: set[str] = set()

    for numero_linha, linha in enumerate(ler_tabela(caminho), start=2):
        data_texto = limpar(valor_linha(linha, "data"))
        if not data_texto:
            continue
        dia = interpretar_data(data_texto)
        categoria = categoria_dia(dia, feriados)

        campos_funcoes = {
            "AD": ("analista_dia", "supervisor"),
            "OD": ("operador_dia", "operador", "digitador"),
            "AN": ("analista_noite", "auxiliar"),
        }
        for codigo, campos_funcao in campos_funcoes.items():
            valor = valor_linha(linha, *campos_funcao)
            nome = primeiro_nome_detalhe(valor, pessoas) or nome_em_texto(valor, pessoas)
            if not nome:
                continue
            if nome not in nomes_validos:
                ignorados.add(nome)
                continue
            registrar_servico(contagem, nome, codigo, categoria)

        valor_retem = valor_linha(linha, "retem")
        nome_retem = primeiro_nome_detalhe(valor_retem, pessoas) or nome_em_texto(
            valor_retem, pessoas
        )
        if nome_retem:
            if nome_retem not in nomes_validos:
                ignorados.add(nome_retem)
            else:
                registrar_retem(contagem, nome_retem)

    if ignorados:
        print("Nomes ignorados na escala:", ", ".join(sorted(ignorados)))

    return contagem


def valor_linha(linha: dict[str, str], *nomes: str) -> str:
    for nome in nomes:
        if nome in linha:
            return limpar(linha.get(nome))

    alvos = {normalizar_nome(nome) for nome in nomes}
    for chave, valor in linha.items():
        if chave is not None and normalizar_nome(chave) in alvos:
            return limpar(valor)
    return ""


def carregar_trocas_servico(caminho: Path | None) -> list[TrocaServico]:
    if caminho is None or not caminho.exists():
        return []

    trocas: list[TrocaServico] = []
    for numero_linha, linha in enumerate(ler_tabela(caminho), start=2):
        nome_de = valor_linha(linha, "de")
        dia_de = valor_linha(linha, "dia", "dia 1", "dia_1", "dia1")
        nome_por = valor_linha(linha, "por")
        dia_por = valor_linha(linha, "destroca", "dia 2", "dia_2", "dia2")

        if not any((nome_de, dia_de, nome_por, dia_por)):
            continue

        faltando = [
            nome
            for nome, valor in (
                ("de", nome_de),
                ("dia 1", dia_de),
                ("por", nome_por),
            )
            if not valor
        ]
        if faltando:
            raise ValueError(
                f"Linha {numero_linha} de {caminho.name}: campos obrigatórios "
                f"vazios: {', '.join(faltando)}."
            )

        trocas.append(
            TrocaServico(
                numero_linha=numero_linha,
                nome_de=nome_de,
                dia_de=dia_de,
                nome_por=nome_por,
                dia_por=dia_por,
            )
        )
    return trocas


def carregar_acompanhamentos_servico(
    caminho: Path | None,
) -> list[AcompanhamentoServico]:
    if caminho is None or not caminho.exists():
        return []

    acompanhamentos: list[AcompanhamentoServico] = []
    for numero_linha, linha in enumerate(ler_tabela(caminho), start=2):
        nome = valor_linha(linha, "nome", "graduacao", "pessoa")
        dia = valor_linha(linha, "dia", "data")
        servico = valor_linha(linha, "serviço", "servico", "posto", "função", "funcao")

        if not any((nome, dia, servico)):
            continue

        faltando = [
            campo
            for campo, valor in (("nome", nome), ("dia", dia), ("serviço", servico))
            if not valor
        ]
        if faltando:
            raise ValueError(
                f"Linha {numero_linha} de {caminho.name}: campos obrigatórios "
                f"vazios: {', '.join(faltando)}."
            )

        servico = normalizar_servico_acompanhamento(servico, numero_linha)
        acompanhamentos.append(
            AcompanhamentoServico(
                numero_linha=numero_linha,
                nome=nome,
                dia=dia,
                servico=servico,
            )
        )
    return acompanhamentos


def historico_acompanhamentos(
    pessoas: list[Pessoa],
    ausencias: list[Ausencia],
    inicio: date,
    detalhe_anterior: Path | None = None,
) -> list[AcompanhamentoServico]:
    """Recupera (A) anteriores, sem presumir que passagens não geradas ocorreram."""
    retornos = exigencias_retorno(ausencias)
    if not any(fim < inicio for periodos in retornos.values() for fim, _ in periodos):
        return []

    arquivos = {
        caminho for caminho in localizar_detalhes_padrao()
        if (mes_arquivo := ano_mes_por_nome_arquivo_detalhe(caminho)) is not None
        and date(*mes_arquivo, 1) < inicio
    }
    # Detalhes corridos têm nome próprio e também podem atravessar a virada de mês.
    periodos_alt: dict[str, tuple[int, Path]] = {}
    for pasta in (BASE_DIR, SAIDA_DIR):
        for caminho in pasta.glob("detalhe_*_ALT*.csv"):
            partes = re.fullmatch(r"(detalhe_\d{6,8}_\d{6,8})_ALT(\d*)", caminho.stem)
            if partes:
                base, versao = partes[1], int(partes[2] or 0)
                if base not in periodos_alt or versao > periodos_alt[base][0]:
                    periodos_alt[base] = (versao, caminho)
    arquivos.update(caminho for _, caminho in periodos_alt.values())
    if detalhe_anterior is not None:
        arquivos.add(detalhe_anterior)

    registros = []
    for caminho in sorted(arquivos):
        for linha in ler_tabela(caminho):
            if not linha.get("data"):
                continue
            dia = interpretar_data(linha["data"])
            if dia >= inicio:
                continue
            for codigo, _ in FUNCOES:
                campo = campo_servico_detalhe(codigo)
                valor = linha.get(campo) or (linha.get("operador") if codigo == "OD" else "")
                for parte in (valor or "").splitlines()[1:]:
                    if not parte.strip().endswith(MARCADOR_ACOMPANHANDO):
                        continue
                    nome = nome_detalhe_para_pessoa(
                        parte.strip().removesuffix(MARCADOR_ACOMPANHANDO), pessoas
                    )
                    if nome in retornos:
                        registros.append(AcompanhamentoServico(0, nome, linha["data"], codigo))
    return registros


def normalizar_servico_acompanhamento(servico: str, numero_linha: int) -> str:
    valor = normalizar_nome(servico)
    aliases = {
        "AN": "AN",
        "ANALISTA NOITE": "AN",
        "AUXILIAR": "AN",
        "AD": "AD",
        "ANALISTA DIA": "AD",
        "SUPERVISOR": "AD",
        "OD": "OD",
        "OPERADOR DIA": "OD",
        "OPERADOR": "OD",
        "DIGITADOR": "OD",
    }
    if valor not in aliases:
        raise ValueError(
            f"Linha {numero_linha}: serviço inválido para acompanhamento: "
            f"{servico}. Use AN, AD ou OD."
        )
    return aliases[valor]


def datas_troca_no_mes(
    troca: TrocaServico,
    ano: int,
    mes: int,
) -> list[tuple[date, str, str]]:
    comandos: list[tuple[date, str, str]] = []
    data_de = interpretar_data(troca.dia_de, ano)

    if data_de.year == ano and data_de.month == mes:
        comandos.append((data_de, troca.nome_de, troca.nome_por))
    if troca.dia_por:
        data_por = interpretar_data(troca.dia_por, ano)
        if data_por.year == ano and data_por.month == mes:
            comandos.append((data_por, troca.nome_por, troca.nome_de))
    return comandos


def campo_servico_detalhe(codigo_servico: str) -> str:
    return {
        "AN": "analista_noite",
        "AD": "analista_dia",
        "OD": "operador_dia",
    }[codigo_servico]


def aplicar_acompanhamentos_mes(
    linhas: list[dict[str, str]],
    pessoas: list[Pessoa],
    acompanhamentos: list[AcompanhamentoServico],
    ano: int,
    mes: int,
) -> tuple[int, int, list[str]]:
    if not acompanhamentos:
        return 0, 0, []

    pessoas_por_nome = {pessoa.nome: pessoa for pessoa in pessoas}
    linhas_por_data = {
        interpretar_data(linha["data"], ano): linha
        for linha in linhas
        if limpar(linha.get("data"))
    }
    aplicaveis = 0
    aplicados = 0
    mensagens: list[str] = []

    for acompanhamento in acompanhamentos:
        data_acompanhamento = interpretar_data(acompanhamento.dia, ano)
        if data_acompanhamento.year != ano or data_acompanhamento.month != mes:
            continue

        aplicaveis += 1
        data_formatada = data_acompanhamento.strftime("%d/%m/%Y")
        linha = linhas_por_data.get(data_acompanhamento)
        if linha is None:
            mensagens.append(
                f"- linha {acompanhamento.numero_linha}, {data_formatada}: data "
                "não existe na tabela gerada."
            )
            continue

        nome = acompanhamento.nome
        if nome not in pessoas_por_nome:
            nome = nome_detalhe_para_pessoa(nome, pessoas)
        if nome not in pessoas_por_nome:
            mensagens.append(
                f"- linha {acompanhamento.numero_linha}, {data_formatada}: "
                f"{acompanhamento.nome} não está na base de grupos."
            )
            continue

        campo = campo_servico_detalhe(acompanhamento.servico)
        pessoa = pessoas_por_nome[nome]
        valor_atual = limpar(linha.get(campo))
        acompanhamento_formatado = f"{formatar_pessoa(pessoa)} {MARCADOR_ACOMPANHANDO}"
        partes = valor_atual.splitlines() if valor_atual else []
        if acompanhamento_formatado in partes:
            continue
        partes.append(acompanhamento_formatado)
        linha[campo] = "\n".join(partes)
        aplicados += 1
        mensagens.append(
            f"- linha {acompanhamento.numero_linha}, {data_formatada}: "
            f"{nome} acompanhando em {campo}."
        )

    return aplicaveis, aplicados, mensagens


def localizar_ocorrencias_troca(
    linha: dict[str, str],
    nome: str,
    pessoas: list[Pessoa],
) -> list[tuple[str, int, str]]:
    ocorrencias: list[tuple[str, int, str]] = []
    for campo in CAMPOS_TROCA_DETALHE:
        valor = limpar(linha.get(campo))
        if not valor:
            continue
        partes = valor.splitlines() or [valor]
        for indice, parte in enumerate(partes):
            if nome_detalhe_para_pessoa(parte, pessoas) == nome:
                ocorrencias.append((campo, indice, parte.strip()))
    return ocorrencias


def substituir_ocorrencia_troca(
    linha: dict[str, str],
    campo: str,
    indice_linha_celula: int,
    destino: Pessoa,
    marcar_troca: bool = True,
) -> None:
    valor = limpar(linha.get(campo))
    partes = valor.splitlines() or [valor]
    novo_valor = formatar_pessoa(destino)
    if marcar_troca:
        novo_valor = f"{novo_valor} {MARCADOR_TROCA}"
    if indice_linha_celula < len(partes):
        partes[indice_linha_celula] = novo_valor
    else:
        partes = [novo_valor]
    linha[campo] = "\n".join(partes)


def ocorrencia_marcada_com_troca(texto: str) -> bool:
    return MARCADOR_TROCA in texto.upper()


def neutralizar_trocas_para_saldo(
    linhas: list[dict[str, str]],
    pessoas: list[Pessoa],
    trocas: list[TrocaServico],
    ano: int,
    mes: int,
) -> list[dict[str, str]]:
    resultado = copiar_linhas_detalhe(linhas)
    if not trocas:
        return resultado

    pessoas_por_nome = {pessoa.nome: pessoa for pessoa in pessoas}
    linhas_por_data = {
        interpretar_data(valor_linha(linha, "data"), ano): linha
        for linha in resultado
        if limpar(valor_linha(linha, "data"))
    }

    for troca in trocas:
        for data_troca, fonte_texto, destino_texto in datas_troca_no_mes(
            troca, ano, mes
        ):
            linha = linhas_por_data.get(data_troca)
            if linha is None:
                continue

            fonte = nome_detalhe_para_pessoa(fonte_texto, pessoas)
            destino = nome_detalhe_para_pessoa(destino_texto, pessoas)
            if not fonte or not destino or fonte not in pessoas_por_nome:
                continue

            ocorrencias = localizar_ocorrencias_troca(linha, destino, pessoas)
            marcadas = [
                (campo, indice, texto)
                for campo, indice, texto in ocorrencias
                if ocorrencia_marcada_com_troca(texto)
            ]
            if len(marcadas) != 1:
                continue

            campo, indice_linha_celula, _texto = marcadas[0]
            substituir_ocorrencia_troca(
                linha,
                campo,
                indice_linha_celula,
                pessoas_por_nome[fonte],
                marcar_troca=False,
            )

    return resultado


def aplicar_trocas_mes(
    linhas: list[dict[str, str]],
    pessoas: list[Pessoa],
    trocas: list[TrocaServico],
    ano: int,
    mes: int,
    plano: PlanoMes,
) -> tuple[int, int, list[str]]:
    if not trocas:
        return 0, 0, []

    pessoas_por_nome = {pessoa.nome: pessoa for pessoa in pessoas}
    linhas_por_data = {
        interpretar_data(linha["data"], ano): linha
        for linha in linhas
        if limpar(linha.get("data"))
    }
    aplicaveis = 0
    aplicadas = 0
    mensagens: list[str] = []

    for troca in trocas:
        for data_troca, fonte_texto, destino_texto in datas_troca_no_mes(
            troca, ano, mes
        ):
            aplicaveis += 1
            data_formatada = data_troca.strftime("%d/%m/%Y")
            linha = linhas_por_data.get(data_troca)
            if linha is None:
                mensagens.append(
                    f"- linha {troca.numero_linha}, {data_formatada}: data não "
                    "existe na tabela gerada."
                )
                continue

            fonte = nome_detalhe_para_pessoa(fonte_texto, pessoas)
            destino = nome_detalhe_para_pessoa(destino_texto, pessoas)
            if not fonte:
                mensagens.append(
                    f"- linha {troca.numero_linha}, {data_formatada}: "
                    f"{fonte_texto} não está na base de grupos."
                )
                continue
            if not destino:
                mensagens.append(
                    f"- linha {troca.numero_linha}, {data_formatada}: "
                    f"{destino_texto} não está na base de grupos."
                )
                continue

            ocorrencias = localizar_ocorrencias_troca(linha, fonte, pessoas)
            if not ocorrencias:
                mensagens.append(
                    f"- linha {troca.numero_linha}, {data_formatada}: "
                    f"{fonte} não está escalado nessa data."
                )
                continue
            if len(ocorrencias) > 1:
                mensagens.append(
                    f"- linha {troca.numero_linha}, {data_formatada}: "
                    f"{fonte} aparece {len(ocorrencias)} vezes; troca não aplicada."
                )
                continue

            validar_destino_troca(plano, destino, data_troca)
            ocorrencias_destino = localizar_ocorrencias_troca(
                linha, destino, pessoas
            )
            if fonte != destino and ocorrencias_destino:
                mensagens.append(
                    f"- linha {troca.numero_linha}, {data_formatada}: "
                    f"{destino} já está escalado nessa data; troca não aplicada."
                )
                continue

            campo, indice_linha_celula, _texto = ocorrencias[0]
            substituir_ocorrencia_troca(
                linha,
                campo,
                indice_linha_celula,
                pessoas_por_nome[destino],
            )
            aplicadas += 1
            mensagens.append(
                f"- linha {troca.numero_linha}, {data_formatada}: "
                f"{fonte} -> {destino} aplicado em {campo}."
            )

    return aplicaveis, aplicadas, mensagens


def validar_destino_troca(plano: PlanoMes, destino: str, dia: date) -> None:
    if (destino, dia) in plano.impedidos:
        raise ValueError(
            f"Troca inválida em {dia:%d/%m/%Y}. {destino} está impedido "
            "por ausência, dia protegido ou acompanhamento."
        )


def recalcular_contagem_detalhe_linhas(
    linhas: list[dict[str, str]],
    pessoas: list[Pessoa],
    feriados: dict[date, str],
) -> dict[str, dict[str, int]]:
    contagem = criar_contagem(pessoas)
    nomes_validos = {pessoa.nome for pessoa in pessoas}

    for linha in linhas:
        data_texto = limpar(linha.get("data"))
        if not data_texto:
            continue
        dia = interpretar_data(data_texto)
        categoria = categoria_dia(dia, feriados)
        for codigo, campos in (
            ("AD", ("analista_dia", "supervisor")),
            ("OD", ("operador_dia", "operador", "digitador")),
            ("AN", ("analista_noite", "auxiliar")),
        ):
            nome = primeiro_nome_detalhe(valor_linha(linha, *campos), pessoas)
            if not nome:
                continue
            if nome not in nomes_validos:
                raise ValueError(
                    f"{data_texto}: militar não encontrado na base após troca: "
                    f"{nome}."
                )
            registrar_servico(contagem, nome, codigo, categoria)

        nome_retem = primeiro_nome_detalhe(valor_linha(linha, "retem"), pessoas)
        if nome_retem:
            if nome_retem not in nomes_validos:
                raise ValueError(
                    f"{data_texto}: militar não encontrado na base após troca: "
                    f"{nome_retem}."
                )
            registrar_retem(contagem, nome_retem)

    return contagem


def imprimir_resultado_trocas(
    caminho: Path | None,
    ano: int,
    mes: int,
    aplicaveis: int,
    aplicadas: int,
    mensagens: list[str],
) -> None:
    if caminho is None or not caminho.exists():
        return

    print(f"\nTrocas consideradas em {caminho} para {mes:02d}/{ano}:")
    if aplicaveis == 0:
        print("- nenhuma troca para este mês.")
        return

    print(f"- {aplicadas} de {aplicaveis} ocorrência(s) aplicada(s).")
    for mensagem in mensagens:
        print(mensagem)


def preparar_detalhe_alt(
    linhas: list[dict[str, str]],
    pessoas: list[Pessoa],
    trocas: list[TrocaServico],
    plano: PlanoMes,
    ano: int,
    mes: int,
) -> tuple[list[dict[str, str]], int, int, list[str], int, int, list[str]]:
    linhas_alt = copiar_linhas_detalhe(linhas)
    aplicaveis, aplicadas, mensagens = aplicar_trocas_mes(
        linhas_alt,
        pessoas,
        trocas,
        ano,
        mes,
        plano,
    )
    acompanhamentos_aplicaveis, acompanhamentos_aplicados, mensagens_acompanhamento = (
        aplicar_acompanhamentos_mes(
            linhas_alt,
            pessoas,
            plano.acompanhamentos,
            ano,
            mes,
        )
    )
    return (
        linhas_alt,
        aplicaveis,
        aplicadas,
        mensagens,
        acompanhamentos_aplicaveis,
        acompanhamentos_aplicados,
        mensagens_acompanhamento,
    )


def nome_em_texto(texto: str | None, pessoas: list[Pessoa]) -> str:
    valor = limpar(texto)
    if not valor:
        return ""
    for pessoa in sorted(pessoas, key=lambda item: len(item.nome), reverse=True):
        if valor == pessoa.nome or valor == formatar_pessoa(pessoa):
            return pessoa.nome
        if valor.endswith(f" {pessoa.nome}"):
            return pessoa.nome
    return valor


def importar_detalhe(
    caminho: Path,
    pessoas: list[Pessoa],
    feriados: dict[date, str],
    trocas: list[TrocaServico] | None = None,
) -> dict[str, dict[str, int]]:
    if caminho.suffix.lower() == ".csv":
        return importar_detalhe_csv(caminho, pessoas, feriados, trocas or [])
    raise ValueError(
        f"Formato de detalhe anterior não suportado: {caminho.suffix}"
    )


def importar_detalhe_csv(
    caminho: Path,
    pessoas: list[Pessoa],
    feriados: dict[date, str],
    trocas: list[TrocaServico] | None = None,
) -> dict[str, dict[str, int]]:
    contagem = criar_contagem(pessoas)
    nomes_validos = {pessoa.nome for pessoa in pessoas}
    linhas = list(ler_tabela(caminho))
    for numero_linha, linha in enumerate(linhas, start=2):
        data_texto = limpar(valor_linha(linha, "data"))
        if not data_texto:
            continue
        dia = interpretar_data(data_texto)
        categoria = categoria_dia(dia, feriados)

        nome_analista_dia = primeiro_nome_detalhe(
            valor_linha(linha, "analista_dia", "supervisor"), pessoas
        )
        nome_operador_dia = primeiro_nome_detalhe(
            valor_linha(linha, "operador", "operador_dia", "digitador"), pessoas
        )
        nome_analista_noite = primeiro_nome_detalhe(
            valor_linha(linha, "analista_noite", "auxiliar"), pessoas
        )
        nome_retem = primeiro_nome_detalhe(valor_linha(linha, "retem"), pessoas)

        for codigo, nome in ("AD", nome_analista_dia), ("OD", nome_operador_dia), ("AN", nome_analista_noite):
            if not nome:
                continue
            if nome not in nomes_validos:
                raise ValueError(
                    f"Linha {numero_linha}: militar não encontrado na base: {nome}."
                )
            registrar_servico(contagem, nome, codigo, categoria)

        if nome_retem:
            if nome_retem not in nomes_validos:
                raise ValueError(
                    f"Linha {numero_linha}: militar não encontrado na base: "
                    f"{nome_retem}."
                )
            registrar_retem(contagem, nome_retem)

    return contagem


def primeiro_nome_detalhe(valor: object, pessoas: list[Pessoa]) -> str:
    texto = limpar_valor(valor)
    if not texto:
        return ""
    for parte in texto.splitlines():
        parte = limpar(parte)
        if parte:
            return nome_detalhe_para_pessoa(parte, pessoas) or ""
    return ""


def nome_detalhe_para_pessoa(texto: str, pessoas: list[Pessoa]) -> str:
    normalizado = normalizar_nome(texto)
    normalizado = re.sub(r"\bD\b|\bN\b|\bO\b|\bF\b|\bR\b", " ", normalizado)
    normalizado = normalizado.replace("*", " ")
    normalizado = re.sub(r"\s+", " ", normalizado).strip()

    for pessoa in sorted(pessoas, key=lambda item: len(item.nome), reverse=True):
        nome = normalizar_nome(pessoa.nome)
        if normalizado.endswith(nome) or f" {nome} " in f" {normalizado} ":
            return pessoa.nome

    for apelido, nome in APELIDOS_DETALHE.items():
        if normalizado.endswith(apelido):
            return nome

    return ""


def normalizar_nome(texto: str) -> str:
    texto = unicodedata.normalize("NFKD", texto)
    texto = "".join(caractere for caractere in texto if not unicodedata.combining(caractere))
    texto = texto.upper()
    texto = texto.replace("º", "").replace("°", "")
    texto = re.sub(r"[^A-Z0-9 ]+", " ", texto)
    texto = re.sub(r"\s+", " ", texto)
    return texto.strip()


def converter_escala_legada(
    caminho: Path,
    pessoas: list[Pessoa],
    ano: int,
    mes: int,
    feriados: dict[date, str],
) -> list[dict[str, str]]:
    nomes_validos = {pessoa.nome for pessoa in pessoas}
    pessoas_por_nome = {pessoa.nome: pessoa for pessoa in pessoas}
    mes_nome = MESES[mes]
    servicos_por_dia: dict[date, dict[str, list[Pessoa]]] = {}

    linhas = ler_linhas_csv_auto(caminho)

    for indice, linha in enumerate(linhas):
        if not linha or linha[0].strip().upper() not in {"SUPERVISOR", "AUXILIAR"}:
            continue
        if indice == 0 or indice + 1 >= len(linhas):
            continue

        meses = preencher_meses(linhas[indice - 1])
        dias = linha
        colunas_mes = [
            coluna
            for coluna in range(2, len(dias))
            if coluna < len(meses)
            and meses[coluna] == mes_nome
            and limpar(dias[coluna]).isdigit()
        ]

        for pessoa_linha in linhas[indice + 2 :]:
            if linha_vazia(pessoa_linha):
                break

            nome = limpar(campo(pessoa_linha, 1))
            if nome not in nomes_validos:
                continue

            for coluna in colunas_mes:
                marca = limpar(campo(pessoa_linha, coluna)).upper()
                if marca == "T":
                    marca = "D"
                if marca not in {"D", "N"}:
                    continue

                dia = date(ano, mes, int(dias[coluna]))
                servicos_por_dia.setdefault(dia, {"D": [], "N": []})
                servicos_por_dia[dia][marca].append(pessoas_por_nome[nome])

    linhas_saida = []
    for dia_numero in range(1, calendar.monthrange(ano, mes)[1] + 1):
        dia = date(ano, mes, dia_numero)
        servicos = servicos_por_dia.get(dia, {"D": [], "N": []})
        diurnos = servicos["D"]
        noturnos = servicos["N"]

        linhas_saida.append(
            {
                "data": dia.strftime("%d/%m/%Y"),
                "grupo": "",
                "tipo_dia": categoria_dia(dia, feriados),
                "feriado": feriados.get(dia, ""),
                "analista_dia": formatar_pessoa(diurnos[0]) if len(diurnos) >= 1 else "",
                "operador_dia": formatar_pessoa(diurnos[1]) if len(diurnos) >= 2 else "",
                "analista_noite": formatar_pessoa(noturnos[0]) if noturnos else "",
            }
        )

    return linhas_saida


def preencher_meses(linha: list[str]) -> list[str]:
    meses = []
    atual = ""
    nomes_meses = set(MESES.values())
    for valor in linha:
        texto = limpar(valor).upper()
        if texto in nomes_meses:
            atual = texto
        meses.append(atual)
    return meses


def linha_vazia(linha: list[str]) -> bool:
    return not any(limpar(valor) for valor in linha)


def campo(linha: list[str], indice: int) -> str:
    if indice >= len(linha):
        return ""
    return linha[indice]


def gerar_saldo(
    pessoas: list[Pessoa],
    ausencias: list[Ausencia],
    contagem: dict[str, dict[str, int]],
    saldos_anteriores: dict[str, SaldoAnterior],
    ano: int,
    mes: int,
    feriados: dict[date, str] | None = None,
) -> list[dict[str, str | int]]:
    feriados = feriados or {}
    inicio_mes = date(ano, mes, 1)
    fim_mes = date(ano, mes, calendar.monthrange(ano, mes)[1])
    dias_no_mes = fim_mes.day
    dias_disponiveis_por_nome = {
        pessoa.nome: max(
            dias_no_mes
            - dias_indisponiveis_no_periodo(
                pessoa.nome,
                ausencias,
                inicio_mes,
                fim_mes,
                feriados,
            ),
            0,
        )
        for pessoa in pessoas
    }
    pessoas_sem_ausencia = [
        pessoa
        for pessoa in pessoas
        if not teve_ausencia_no_periodo(pessoa.nome, ausencias, inicio_mes, fim_mes)
    ]

    base = pessoas_sem_ausencia or [pessoa for pessoa in pessoas if contagem[pessoa.nome]["total"] > 0]
    referencia_dia_semana = calcular_referencia_categoria(
        base, contagem, saldos_anteriores, "dia_semana"
    )
    referencia_fim_semana_feriado = calcular_referencia_categoria(
        base, contagem, saldos_anteriores, "fim_semana_feriado"
    )
    base_proporcional = [
        pessoa
        for pessoa in pessoas
        if dias_disponiveis_por_nome[pessoa.nome] > 0
        and contagem[pessoa.nome]["total"] > 0
    ]
    if not base_proporcional:
        base_proporcional = [
            pessoa for pessoa in pessoas if dias_disponiveis_por_nome[pessoa.nome] > 0
        ]
    referencia_proporcional = min(
        (
            servico_proporcional(
                contagem[pessoa.nome]["total"],
                dias_disponiveis_por_nome[pessoa.nome],
            )
            for pessoa in base_proporcional
        ),
        default=Fraction(0, 1),
    )
    linhas = []

    for pessoa in pessoas:
        item = contagem[pessoa.nome]
        saldo_anterior = saldos_anteriores.get(pessoa.nome, SaldoAnterior())
        dias_disponiveis = dias_disponiveis_por_nome[pessoa.nome]
        proporcional = servico_proporcional(item["total"], dias_disponiveis)
        total_dia_semana = item["dia_semana"] + saldo_anterior.ajuste("dia_semana")
        total_fim_semana_feriado = item["fim_semana_feriado"] + saldo_anterior.ajuste(
            "fim_semana_feriado"
        )
        total_compensado = total_dia_semana + total_fim_semana_feriado
        motivos = motivos_no_periodo(pessoa.nome, ausencias, inicio_mes, fim_mes)
        ausencia_compensavel = ausencia_compensavel_no_periodo(
            pessoa.nome, ausencias, inicio_mes, fim_mes
        )
        saldo_dia_semana = total_dia_semana - referencia_dia_semana
        saldo_fim_semana_feriado = (
            total_fim_semana_feriado - referencia_fim_semana_feriado
        )
        saldo_proporcional = proporcional - referencia_proporcional
        credito_dia_semana = max(saldo_dia_semana, 0)
        debito_dia_semana = max(-saldo_dia_semana, 0)
        credito_fim_semana_feriado = max(saldo_fim_semana_feriado, 0)
        debito_fim_semana_feriado = max(-saldo_fim_semana_feriado, 0)
        credito_proporcional = max(saldo_proporcional, Fraction(0, 1))
        debito_proporcional = max(-saldo_proporcional, Fraction(0, 1))
        if motivos and not ausencia_compensavel:
            debito_proporcional = Fraction(0, 1)
        credito = credito_dia_semana + credito_fim_semana_feriado
        debito = debito_dia_semana + debito_fim_semana_feriado
        observacao = ""

        if motivos and debito and ausencia_compensavel:
            observacao = "ausência/impedimento compensável"
        elif motivos and debito:
            observacao = "diferença por ausência/impedimento não compensável"
        elif motivos:
            observacao = "teve ausência/impedimento registrado"

        linhas.append(
            {
                "antiguidade": pessoa.antiguidade,
                "graduacao": pessoa.graduacao,
                "nome": pessoa.nome,
                "grupo": pessoa.grupo,
                "total_servicos": item["total"],
                "quantidade_retem": item["retem"],
                "analista_dia": item["AD"],
                "operador_dia": item["OD"],
                "analista_noite": item["AN"],
                "servico_dia_semana": item["dia_semana"],
                "servico_fim_semana_feriado": item["fim_semana_feriado"],
                **{
                    campo: item[campo]
                    for campo, _codigo, _categoria in FUNCAO_CATEGORIA_CAMPOS
                },
                "dias_disponiveis": dias_disponiveis,
                "servico_proporcional_disponivel": formatar_decimal(proporcional),
                "credito_anterior": saldo_anterior.credito,
                "debito_aproveitavel_anterior": saldo_anterior.debito_aproveitavel,
                "credito_anterior_dia_semana": saldo_anterior.credito_dia_semana,
                "debito_anterior_dia_semana": saldo_anterior.debito_dia_semana,
                "credito_anterior_fim_semana_feriado": (
                    saldo_anterior.credito_fim_semana_feriado
                ),
                "debito_anterior_fim_semana_feriado": (
                    saldo_anterior.debito_fim_semana_feriado
                ),
                "total_compensado_dia_semana": total_dia_semana,
                "total_compensado_fim_semana_feriado": total_fim_semana_feriado,
                "total_compensado": total_compensado,
                "referencia_dia_semana": referencia_dia_semana,
                "referencia_fim_semana_feriado": referencia_fim_semana_feriado,
                "referencia_compensacao": referencia_dia_semana
                + referencia_fim_semana_feriado,
                "referencia_proporcional": formatar_decimal(referencia_proporcional),
                "saldo_proporcional": formatar_decimal(saldo_proporcional),
                "credito_proporcional": formatar_decimal(credito_proporcional),
                "debito_proporcional": formatar_decimal(debito_proporcional),
                "credito_dia_semana": credito_dia_semana,
                "debito_dia_semana": debito_dia_semana,
                "credito_fim_semana_feriado": credito_fim_semana_feriado,
                "debito_fim_semana_feriado": debito_fim_semana_feriado,
                "credito_a_compensar": credito,
                "debito_teorico": debito,
                "ausencias_no_mes": " | ".join(motivos),
                "ausencia_compensavel": texto_sim_nao(ausencia_compensavel),
                "observacao": observacao,
            }
        )

    return linhas


def consolidar_saldos_bimestre(
    caminhos: list[Path], pessoas: list[Pessoa]
) -> list[dict[str, str | int]]:
    acumulado = criar_contagem(pessoas)
    ausencias_por_nome: dict[str, set[str]] = {pessoa.nome: set() for pessoa in pessoas}
    dias_disponiveis_por_nome: dict[str, int] = {pessoa.nome: 0 for pessoa in pessoas}
    ausencia_compensavel_por_nome: dict[str, bool] = {
        pessoa.nome: False for pessoa in pessoas
    }

    for caminho in caminhos:
        for numero_linha, linha in enumerate(ler_tabela(caminho), start=2):
            nome = limpar(linha.get("nome"))
            if nome not in acumulado:
                continue
            acumulado[nome]["total"] += inteiro_opcional(
                linha.get("total_servicos"), numero_linha
            )
            acumulado[nome]["retem"] += inteiro_opcional(
                linha.get("quantidade_retem"), numero_linha
            )
            acumulado[nome]["AD"] += inteiro_opcional(
                linha.get("analista_dia"), numero_linha
            )
            acumulado[nome]["OD"] += inteiro_opcional(
                linha.get("operador_dia"), numero_linha
            )
            acumulado[nome]["AN"] += inteiro_opcional(
                linha.get("analista_noite"), numero_linha
            )
            acumulado[nome]["dia_semana"] += inteiro_opcional(
                linha.get("servico_dia_semana"), numero_linha
            )
            acumulado[nome]["fim_semana_feriado"] += inteiro_opcional(
                linha.get("servico_fim_semana_feriado"), numero_linha
            )
            for campo, _codigo, _categoria in FUNCAO_CATEGORIA_CAMPOS:
                acumulado[nome][campo] += inteiro_opcional(
                    linha.get(campo), numero_linha
                )
            dias_disponiveis_por_nome[nome] += inteiro_opcional(
                linha.get("dias_disponiveis"), numero_linha
            )
            ausencia_compensavel_por_nome[nome] = (
                ausencia_compensavel_por_nome[nome]
                or booleano_opcional(
                    linha.get("ausencia_compensavel"), "ausencia_compensavel"
                )
            )

            ausencias = limpar(linha.get("ausencias_no_mes"))
            if ausencias:
                for item in ausencias.split(" | "):
                    if limpar(item):
                        ausencias_por_nome[nome].add(limpar(item))

    base = [pessoa for pessoa in pessoas if not ausencias_por_nome[pessoa.nome]]
    if not base:
        base = [pessoa for pessoa in pessoas if acumulado[pessoa.nome]["total"] > 0]

    referencia_dia_semana = min(
        (acumulado[pessoa.nome]["dia_semana"] for pessoa in base), default=0
    )
    referencia_fim_semana_feriado = min(
        (acumulado[pessoa.nome]["fim_semana_feriado"] for pessoa in base), default=0
    )
    base_proporcional = [
        pessoa for pessoa in pessoas if dias_disponiveis_por_nome[pessoa.nome] > 0
    ]
    referencia_proporcional = min(
        (
            servico_proporcional(
                acumulado[pessoa.nome]["total"],
                dias_disponiveis_por_nome[pessoa.nome],
            )
            for pessoa in base_proporcional
        ),
        default=Fraction(0, 1),
    )
    linhas = []

    for pessoa in pessoas:
        item = acumulado[pessoa.nome]
        dias_disponiveis = dias_disponiveis_por_nome[pessoa.nome]
        proporcional = servico_proporcional(item["total"], dias_disponiveis)
        saldo_dia_semana = item["dia_semana"] - referencia_dia_semana
        saldo_fim_semana_feriado = (
            item["fim_semana_feriado"] - referencia_fim_semana_feriado
        )
        saldo_proporcional = proporcional - referencia_proporcional
        credito_dia_semana = max(saldo_dia_semana, 0)
        debito_dia_semana = max(-saldo_dia_semana, 0)
        credito_fim_semana_feriado = max(saldo_fim_semana_feriado, 0)
        debito_fim_semana_feriado = max(-saldo_fim_semana_feriado, 0)
        credito_proporcional = max(saldo_proporcional, Fraction(0, 1))
        debito_proporcional = max(-saldo_proporcional, Fraction(0, 1))
        credito = credito_dia_semana + credito_fim_semana_feriado
        debito = debito_dia_semana + debito_fim_semana_feriado
        ausencias = " | ".join(sorted(ausencias_por_nome[pessoa.nome]))
        ausencia_compensavel = ausencia_compensavel_por_nome[pessoa.nome]
        if ausencias and not ausencia_compensavel:
            debito_proporcional = Fraction(0, 1)
        observacao = ""
        if ausencias and debito and ausencia_compensavel:
            observacao = "ausência/impedimento compensável"
        elif ausencias and debito:
            observacao = "diferença por ausência/impedimento não compensável"
        elif ausencias:
            observacao = "teve ausência/impedimento registrado"

        linhas.append(
            {
                "antiguidade": pessoa.antiguidade,
                "graduacao": pessoa.graduacao,
                "nome": pessoa.nome,
                "grupo": pessoa.grupo,
                "total_servicos": item["total"],
                "quantidade_retem": item["retem"],
                "analista_dia": item["AD"],
                "operador_dia": item["OD"],
                "analista_noite": item["AN"],
                "servico_dia_semana": item["dia_semana"],
                "servico_fim_semana_feriado": item["fim_semana_feriado"],
                **{
                    campo: item[campo]
                    for campo, _codigo, _categoria in FUNCAO_CATEGORIA_CAMPOS
                },
                "dias_disponiveis": dias_disponiveis,
                "servico_proporcional_disponivel": formatar_decimal(proporcional),
                "credito_anterior": 0,
                "debito_aproveitavel_anterior": 0,
                "credito_anterior_dia_semana": 0,
                "debito_anterior_dia_semana": 0,
                "credito_anterior_fim_semana_feriado": 0,
                "debito_anterior_fim_semana_feriado": 0,
                "total_compensado_dia_semana": item["dia_semana"],
                "total_compensado_fim_semana_feriado": item["fim_semana_feriado"],
                "total_compensado": item["total"],
                "referencia_dia_semana": referencia_dia_semana,
                "referencia_fim_semana_feriado": referencia_fim_semana_feriado,
                "referencia_compensacao": referencia_dia_semana
                + referencia_fim_semana_feriado,
                "referencia_proporcional": formatar_decimal(referencia_proporcional),
                "saldo_proporcional": formatar_decimal(saldo_proporcional),
                "credito_proporcional": formatar_decimal(credito_proporcional),
                "debito_proporcional": formatar_decimal(debito_proporcional),
                "credito_dia_semana": credito_dia_semana,
                "debito_dia_semana": debito_dia_semana,
                "credito_fim_semana_feriado": credito_fim_semana_feriado,
                "debito_fim_semana_feriado": debito_fim_semana_feriado,
                "credito_a_compensar": credito,
                "debito_teorico": debito,
                "ausencias_no_mes": ausencias,
                "ausencia_compensavel": texto_sim_nao(ausencia_compensavel),
                "observacao": observacao,
            }
        )

    return linhas


def ano_mes_por_nome_arquivo_saldo(caminho: Path) -> tuple[int, int] | None:
    resultado = re.match(
        r"^saldo_(\d{4})_(\d{2})(?:_detalhe)?\.csv$",
        caminho.name,
        re.IGNORECASE,
    )
    if not resultado:
        return None
    ano = int(resultado.group(1))
    mes = int(resultado.group(2))
    if not 1 <= mes <= 12:
        return None
    return ano, mes


def prioridade_arquivo_saldo(caminho: Path) -> int:
    if re.match(r"^saldo_\d{4}_\d{2}\.csv$", caminho.name, re.IGNORECASE):
        return 0
    return 1


def localizar_saldos_periodo(
    inicio_ano: int,
    inicio_mes: int,
    fim_ano: int,
    fim_mes: int,
) -> list[Path]:
    inicio = chave_ano_mes(inicio_ano, inicio_mes)
    fim = chave_ano_mes(fim_ano, fim_mes)
    if inicio > fim:
        raise ValueError("O início do período precisa ser anterior ou igual ao fim.")

    saldos_por_mes: dict[tuple[int, int], Path] = {}
    for caminho in SAIDA_DIR.iterdir():
        ano_mes = ano_mes_por_nome_arquivo_saldo(caminho)
        if ano_mes is None:
            continue
        ano, mes = ano_mes
        if not inicio <= chave_ano_mes(ano, mes) <= fim:
            continue
        if ano_mes not in saldos_por_mes or prioridade_arquivo_saldo(
            caminho
        ) < prioridade_arquivo_saldo(saldos_por_mes[ano_mes]):
            saldos_por_mes[ano_mes] = caminho
    return [saldos_por_mes[ano_mes] for ano_mes in sorted(saldos_por_mes)]


def localizar_saldos_ano(ano: int) -> list[Path]:
    return localizar_saldos_periodo(ano, 1, ano, 12)


def consolidar_saldo_anual(
    caminhos: list[Path], pessoas: list[Pessoa]
) -> list[dict[str, str | int]]:
    fontes = [
        (mes_por_nome_arquivo_saldo(caminho), caminho.name, ler_tabela(caminho))
        for caminho in caminhos
    ]
    return consolidar_saldo_acumulado(fontes, pessoas)


def consolidar_saldo_periodo_gerado(
    saldos_por_mes: dict[tuple[int, int], list[dict[str, str | int]]],
    pessoas: list[Pessoa],
) -> list[dict[str, str | int]]:
    fontes = [
        (
            f"{mes:02d}",
            f"saldo_{formatar_ano_mes_compacto(ano, mes)}_gerado",
            saldos_por_mes[(ano, mes)],
        )
        for ano, mes in sorted(saldos_por_mes)
    ]
    return consolidar_saldo_acumulado(fontes, pessoas)


def filtrar_linhas_periodo(
    linhas: list[dict[str, str]], inicio: date, fim: date
) -> list[dict[str, str]]:
    return [
        linha
        for linha in linhas
        if inicio <= interpretar_data(linha["data"]) <= fim
    ]


def consolidar_saldo_detalhe_periodo(
    linhas: list[dict[str, str]],
    pessoas: list[Pessoa],
    ausencias: list[Ausencia],
    inicio: date,
    fim: date,
    feriados: dict[date, str],
) -> list[dict[str, str | int]]:
    contagens_por_mes: dict[tuple[int, int], dict[str, dict[str, int]]] = {}
    nomes_validos = {pessoa.nome for pessoa in pessoas}

    for numero_linha, linha in enumerate(linhas, start=2):
        dia = interpretar_data(linha["data"])
        chave_mes = (dia.year, dia.month)
        contagem = contagens_por_mes.setdefault(chave_mes, criar_contagem(pessoas))
        categoria = limpar(linha.get("tipo_dia")) or categoria_dia(dia, feriados)

        nomes_funcoes = (
            ("AD", valor_linha(linha, "analista_dia", "supervisor")),
            ("OD", valor_linha(linha, "operador_dia", "operador", "digitador")),
            ("AN", valor_linha(linha, "analista_noite", "auxiliar")),
        )
        for codigo, valor in nomes_funcoes:
            nome = primeiro_nome_detalhe(valor, pessoas)
            if not nome:
                continue
            if nome not in nomes_validos:
                raise ValueError(
                    f"Linha {numero_linha}: militar não encontrado na base: {nome}."
                )
            registrar_servico(contagem, nome, codigo, categoria)

        nome_retem = primeiro_nome_detalhe(valor_linha(linha, "retem"), pessoas)
        if nome_retem:
            if nome_retem not in nomes_validos:
                raise ValueError(
                    f"Linha {numero_linha}: militar não encontrado na base: "
                    f"{nome_retem}."
                )
            registrar_retem(contagem, nome_retem)

    fontes: list[tuple[str, str, list[dict[str, object]]]] = []
    for ano, mes in sorted(contagens_por_mes):
        contagem = contagens_por_mes[(ano, mes)]
        inicio_mes = max(inicio, date(ano, mes, 1))
        fim_mes = min(fim, date(ano, mes, calendar.monthrange(ano, mes)[1]))
        linhas_saldo: list[dict[str, object]] = []
        for pessoa in pessoas:
            item = contagem[pessoa.nome]
            dias_no_periodo = (fim_mes - inicio_mes).days + 1
            dias_disponiveis = max(
                dias_no_periodo
                - dias_indisponiveis_no_periodo(
                    pessoa.nome,
                    ausencias,
                    inicio_mes,
                    fim_mes,
                    feriados,
                ),
                0,
            )
            linhas_saldo.append(
                {
                    "nome": pessoa.nome,
                    "total_servicos": item["total"],
                    "quantidade_retem": item["retem"],
                    "analista_dia": item["AD"],
                    "operador_dia": item["OD"],
                    "analista_noite": item["AN"],
                    "servico_dia_semana": item["dia_semana"],
                    "servico_fim_semana_feriado": item["fim_semana_feriado"],
                    **{
                        campo: item[campo]
                        for campo, _codigo, _categoria in FUNCAO_CATEGORIA_CAMPOS
                    },
                    "dias_disponiveis": dias_disponiveis,
                    "ausencias_no_mes": " | ".join(
                        motivos_no_periodo(pessoa.nome, ausencias, inicio_mes, fim_mes)
                    ),
                    "ausencia_compensavel": texto_sim_nao(
                        ausencia_compensavel_no_periodo(
                            pessoa.nome, ausencias, inicio_mes, fim_mes
                        )
                    ),
                }
            )
        fontes.append(
            (
                f"{mes:02d}",
                f"detalhe_{formatar_ano_mes_compacto(ano, mes)}_gerado",
                linhas_saldo,
            )
        )

    return consolidar_saldo_acumulado(fontes, pessoas)


def localizar_detalhes_padrao() -> list[Path]:
    detalhes_por_mes: dict[tuple[int, int], Path] = {}
    for diretorio in (BASE_DIR, SAIDA_DIR):
        if not diretorio.exists():
            continue
        for caminho in diretorio.iterdir():
            ano_mes = ano_mes_por_nome_arquivo_detalhe(caminho)
            if ano_mes is None:
                continue
            if ano_mes not in detalhes_por_mes or chave_preferencia_detalhe(
                caminho
            ) > chave_preferencia_detalhe(detalhes_por_mes[ano_mes]):
                detalhes_por_mes[ano_mes] = caminho
    return [detalhes_por_mes[ano_mes] for ano_mes in sorted(detalhes_por_mes)]


def consolidar_saldo_detalhes_arquivos(
    caminhos: list[Path],
    pessoas: list[Pessoa],
    ausencias: list[Ausencia],
    feriados: dict[date, str],
    trocas: list[TrocaServico] | None = None,
) -> tuple[list[dict[str, str | int]], list[str]]:
    fontes: list[tuple[str, str, list[dict[str, object]]]] = []
    nomes_validos = {pessoa.nome for pessoa in pessoas}
    servicos_ignorados: list[str] = []

    for caminho in caminhos:
        ano_mes = ano_mes_por_nome_arquivo_detalhe(caminho)
        if ano_mes is None:
            continue
        ano, mes = ano_mes
        contagem = criar_contagem(pessoas)
        inicio_mes = date(ano, mes, 1)
        fim_mes = date(ano, mes, calendar.monthrange(ano, mes)[1])

        linhas = list(ler_tabela(caminho))
        for numero_linha, linha in enumerate(linhas, start=2):
            data_texto = limpar(valor_linha(linha, "data"))
            if not data_texto:
                continue
            dia = interpretar_data(data_texto)
            if dia.year != ano or dia.month != mes:
                raise ValueError(
                    f"{caminho.name}, linha {numero_linha}: data {data_texto} "
                    "fora do mês indicado no nome do arquivo."
                )
            categoria = limpar(valor_linha(linha, "tipo_dia"))
            if categoria not in {"dia_semana", "fim_semana_feriado"}:
                categoria = categoria_dia(dia, feriados)

            nomes_funcoes = (
                ("AD", valor_linha(linha, "analista_dia", "supervisor")),
                ("OD", valor_linha(linha, "operador_dia", "operador", "digitador")),
                ("AN", valor_linha(linha, "analista_noite", "auxiliar")),
            )
            for codigo, valor in nomes_funcoes:
                nome = primeiro_nome_detalhe(valor, pessoas)
                if not nome:
                    if limpar_valor(valor):
                        servicos_ignorados.append(
                            f"{caminho.name}, linha {numero_linha}, {codigo}: "
                            f"{limpar_valor(valor)}"
                        )
                    continue
                if nome not in nomes_validos:
                    raise ValueError(
                        f"{caminho.name}, linha {numero_linha}: militar não "
                        f"encontrado na base: {nome}."
                    )
                registrar_servico(contagem, nome, codigo, categoria)

            nome_retem = primeiro_nome_detalhe(valor_linha(linha, "retem"), pessoas)
            if nome_retem:
                if nome_retem not in nomes_validos:
                    raise ValueError(
                        f"{caminho.name}, linha {numero_linha}: militar não "
                        f"encontrado na base: {nome_retem}."
                    )
                registrar_retem(contagem, nome_retem)

        linhas_saldo: list[dict[str, object]] = []
        for pessoa in pessoas:
            item = contagem[pessoa.nome]
            dias_no_mes = fim_mes.day
            dias_disponiveis = max(
                dias_no_mes
                - dias_indisponiveis_no_periodo(
                    pessoa.nome,
                    ausencias,
                    inicio_mes,
                    fim_mes,
                    feriados,
                ),
                0,
            )
            linhas_saldo.append(
                {
                    "nome": pessoa.nome,
                    "total_servicos": item["total"],
                    "quantidade_retem": item["retem"],
                    "analista_dia": item["AD"],
                    "operador_dia": item["OD"],
                    "analista_noite": item["AN"],
                    "servico_dia_semana": item["dia_semana"],
                    "servico_fim_semana_feriado": item["fim_semana_feriado"],
                    **{
                        campo: item[campo]
                        for campo, _codigo, _categoria in FUNCAO_CATEGORIA_CAMPOS
                    },
                    "dias_disponiveis": dias_disponiveis,
                    "ausencias_no_mes": " | ".join(
                        motivos_no_periodo(pessoa.nome, ausencias, inicio_mes, fim_mes)
                    ),
                    "ausencia_compensavel": texto_sim_nao(
                        ausencia_compensavel_no_periodo(
                            pessoa.nome, ausencias, inicio_mes, fim_mes
                        )
                    ),
                }
            )
        fontes.append((f"{mes:02d}", caminho.name, linhas_saldo))

    return consolidar_saldo_acumulado(fontes, pessoas), servicos_ignorados


def consolidar_saldo_acumulado(
    fontes: list[tuple[str, str, list[dict[str, object]]]],
    pessoas: list[Pessoa],
) -> list[dict[str, str | int]]:
    acumulado = criar_contagem(pessoas)
    meses_por_nome: dict[str, set[str]] = {pessoa.nome: set() for pessoa in pessoas}
    ausencias_por_nome: dict[str, set[str]] = {pessoa.nome: set() for pessoa in pessoas}
    dias_disponiveis_por_nome: dict[str, int] = {pessoa.nome: 0 for pessoa in pessoas}
    ausencia_compensavel_por_nome: dict[str, bool] = {
        pessoa.nome: False for pessoa in pessoas
    }
    arquivos_origem = ", ".join(arquivo for _mes, arquivo, _linhas in fontes)

    for mes_origem, _arquivo_origem, linhas_fonte in fontes:
        for linha in linhas_fonte:
            nome = limpar_valor(linha.get("nome"))
            if nome not in acumulado:
                continue
            acumulado[nome]["total"] += inteiro_linha(linha, "total_servicos")
            acumulado[nome]["retem"] += inteiro_linha(linha, "quantidade_retem")
            acumulado[nome]["AD"] += inteiro_linha(linha, "analista_dia")
            acumulado[nome]["OD"] += inteiro_linha(linha, "operador_dia")
            acumulado[nome]["AN"] += inteiro_linha(linha, "analista_noite")
            acumulado[nome]["dia_semana"] += inteiro_linha(
                linha, "servico_dia_semana"
            )
            acumulado[nome]["fim_semana_feriado"] += inteiro_linha(
                linha, "servico_fim_semana_feriado"
            )
            for campo, _codigo, _categoria in FUNCAO_CATEGORIA_CAMPOS:
                acumulado[nome][campo] += inteiro_linha(linha, campo)
            dias_disponiveis_por_nome[nome] += inteiro_linha(
                linha, "dias_disponiveis"
            )
            ausencia_compensavel_por_nome[nome] = (
                ausencia_compensavel_por_nome[nome]
                or booleano_opcional(
                    limpar_valor(linha.get("ausencia_compensavel")),
                    "ausencia_compensavel",
                )
            )
            if mes_origem:
                meses_por_nome[nome].add(mes_origem)

            ausencias = limpar_valor(linha.get("ausencias_no_mes"))
            if ausencias:
                for item in ausencias.split(" | "):
                    if limpar(item):
                        ausencias_por_nome[nome].add(limpar(item))

    base = [pessoa for pessoa in pessoas if not ausencias_por_nome[pessoa.nome]]
    if not base:
        base = [pessoa for pessoa in pessoas if acumulado[pessoa.nome]["total"] > 0]

    referencia_dia_semana = min(
        (acumulado[pessoa.nome]["dia_semana"] for pessoa in base), default=0
    )
    referencia_fim_semana_feriado = min(
        (acumulado[pessoa.nome]["fim_semana_feriado"] for pessoa in base), default=0
    )
    base_proporcional = [
        pessoa for pessoa in pessoas if dias_disponiveis_por_nome[pessoa.nome] > 0
    ]
    referencia_proporcional = min(
        (
            servico_proporcional(
                acumulado[pessoa.nome]["total"],
                dias_disponiveis_por_nome[pessoa.nome],
            )
            for pessoa in base_proporcional
        ),
        default=Fraction(0, 1),
    )

    linhas = []
    for pessoa in pessoas:
        item = acumulado[pessoa.nome]
        dias_disponiveis = dias_disponiveis_por_nome[pessoa.nome]
        proporcional = servico_proporcional(item["total"], dias_disponiveis)
        saldo_dia_semana = item["dia_semana"] - referencia_dia_semana
        saldo_fim_semana_feriado = (
            item["fim_semana_feriado"] - referencia_fim_semana_feriado
        )
        saldo_proporcional = proporcional - referencia_proporcional
        credito_dia_semana = max(saldo_dia_semana, 0)
        credito_fim_semana_feriado = max(saldo_fim_semana_feriado, 0)
        debito_dia_semana = max(-saldo_dia_semana, 0)
        debito_fim_semana_feriado = max(-saldo_fim_semana_feriado, 0)
        tem_ausencia = bool(ausencias_por_nome[pessoa.nome])
        ausencia_compensavel = ausencia_compensavel_por_nome[pessoa.nome]

        debito_compensavel_dia_semana = (
            debito_dia_semana if ausencia_compensavel or not tem_ausencia else 0
        )
        debito_compensavel_fim_semana_feriado = (
            debito_fim_semana_feriado
            if ausencia_compensavel or not tem_ausencia
            else 0
        )
        debito_nao_compensavel_dia_semana = (
            debito_dia_semana if tem_ausencia and not ausencia_compensavel else 0
        )
        debito_nao_compensavel_fim_semana_feriado = (
            debito_fim_semana_feriado
            if tem_ausencia and not ausencia_compensavel
            else 0
        )

        credito_total = credito_dia_semana + credito_fim_semana_feriado
        debito_compensavel_total = (
            debito_compensavel_dia_semana + debito_compensavel_fim_semana_feriado
        )
        debito_nao_compensavel_total = (
            debito_nao_compensavel_dia_semana
            + debito_nao_compensavel_fim_semana_feriado
        )
        saldo_compensavel = credito_total - debito_compensavel_total
        saldo_geral = credito_total - debito_compensavel_total - debito_nao_compensavel_total
        ausencias = " | ".join(sorted(ausencias_por_nome[pessoa.nome]))
        observacao = (
            "débitos separados como não compensáveis por ausência/impedimento"
            if tem_ausencia and not ausencia_compensavel and debito_nao_compensavel_total
            else ""
        )

        linhas.append(
            {
                "antiguidade": pessoa.antiguidade,
                "graduacao": pessoa.graduacao,
                "nome": pessoa.nome,
                "grupo": pessoa.grupo,
                "meses_considerados": ", ".join(sorted(meses_por_nome[pessoa.nome])),
                "total_servicos_ano": item["total"],
                "quantidade_retem": item["retem"],
                "analista_dia": item["AD"],
                "operador_dia": item["OD"],
                "analista_noite": item["AN"],
                "servico_dia_semana": item["dia_semana"],
                "servico_fim_semana_feriado": item["fim_semana_feriado"],
                **{
                    campo: item[campo]
                    for campo, _codigo, _categoria in FUNCAO_CATEGORIA_CAMPOS
                },
                "dias_disponiveis": dias_disponiveis,
                "servico_proporcional_disponivel": formatar_decimal(proporcional),
                "referencia_dia_semana": referencia_dia_semana,
                "referencia_fim_semana_feriado": referencia_fim_semana_feriado,
                "credito_compensavel_dia_semana": credito_dia_semana,
                "credito_compensavel_fim_semana_feriado": credito_fim_semana_feriado,
                "credito_compensavel_total": credito_total,
                "debito_compensavel_dia_semana": debito_compensavel_dia_semana,
                "debito_compensavel_fim_semana_feriado": (
                    debito_compensavel_fim_semana_feriado
                ),
                "debito_compensavel_total": debito_compensavel_total,
                "debito_nao_compensavel_dia_semana": (
                    debito_nao_compensavel_dia_semana
                ),
                "debito_nao_compensavel_fim_semana_feriado": (
                    debito_nao_compensavel_fim_semana_feriado
                ),
                "debito_nao_compensavel_total": debito_nao_compensavel_total,
                "saldo_compensavel_total": saldo_compensavel,
                "saldo_geral_informativo": saldo_geral,
                "ausencias_impedimentos": ausencias,
                "ausencia_compensavel": texto_sim_nao(ausencia_compensavel),
                "arquivos_origem": arquivos_origem,
                "observacao": observacao,
            }
        )

    return linhas


def preparar_saldo_acumulado_detalhes(
    linhas: list[dict[str, str | int]],
) -> list[dict[str, str | int]]:
    linhas_saida = []
    for linha in linhas:
        linhas_saida.append(
            {
                "antiguidade": linha.get("antiguidade", ""),
                "graduacao": linha.get("graduacao", ""),
                "nome": linha.get("nome", ""),
                "grupo": linha.get("grupo", ""),
                "meses_considerados": linha.get("meses_considerados", ""),
                "total_servicos": linha.get("total_servicos_ano", ""),
                "quantidade_retem": linha.get("quantidade_retem", ""),
                "analista_dia": linha.get("analista_dia", ""),
                "operador_dia": linha.get("operador_dia", ""),
                "analista_noite": linha.get("analista_noite", ""),
                "servico_dia_semana": linha.get("servico_dia_semana", ""),
                "servico_fim_semana_feriado": linha.get(
                    "servico_fim_semana_feriado", ""
                ),
                **{
                    campo: linha.get(campo, "")
                    for campo, _codigo, _categoria in FUNCAO_CATEGORIA_CAMPOS
                },
                "dias_disponiveis": linha.get("dias_disponiveis", ""),
                "servico_proporcional_disponivel": linha.get(
                    "servico_proporcional_disponivel", ""
                ),
                "referencia_dia_semana": linha.get("referencia_dia_semana", ""),
                "referencia_fim_semana_feriado": linha.get(
                    "referencia_fim_semana_feriado", ""
                ),
                "credito_compensavel_dia_semana": linha.get(
                    "credito_compensavel_dia_semana", ""
                ),
                "credito_compensavel_fim_semana_feriado": linha.get(
                    "credito_compensavel_fim_semana_feriado", ""
                ),
                "credito_compensavel_total": linha.get(
                    "credito_compensavel_total", ""
                ),
                "debito_compensavel_dia_semana": linha.get(
                    "debito_compensavel_dia_semana", ""
                ),
                "debito_compensavel_fim_semana_feriado": linha.get(
                    "debito_compensavel_fim_semana_feriado", ""
                ),
                "debito_compensavel_total": linha.get(
                    "debito_compensavel_total", ""
                ),
                "debito_nao_compensavel_dia_semana": linha.get(
                    "debito_nao_compensavel_dia_semana", ""
                ),
                "debito_nao_compensavel_fim_semana_feriado": linha.get(
                    "debito_nao_compensavel_fim_semana_feriado", ""
                ),
                "debito_nao_compensavel_total": linha.get(
                    "debito_nao_compensavel_total", ""
                ),
                "saldo_compensavel_total": linha.get("saldo_compensavel_total", ""),
                "saldo_geral_informativo": linha.get("saldo_geral_informativo", ""),
                "ausencias_justificadas": linha.get("ausencias_impedimentos", ""),
                "ausencia_compensavel": linha.get("ausencia_compensavel", ""),
                "detalhes_considerados": linha.get("arquivos_origem", ""),
                "observacao": linha.get("observacao", ""),
            }
        )
    return linhas_saida


def mes_por_nome_arquivo_saldo(caminho: Path) -> str:
    resultado = re.match(r"^saldo_\d{4}_(\d{2})(?:_detalhe)?\.", caminho.name)
    if not resultado:
        return ""
    return resultado.group(1)


def inteiro_linha(linha: dict[str, object], campo: str) -> int:
    valor = limpar_valor(linha.get(campo))
    return int(valor) if valor else 0


def salvar_saldo_anual(linhas: list[dict[str, str | int]], caminho: Path) -> None:
    if caminho.suffix.lower() == ".xlsx":
        raise ValueError("XLSX não é gerado por escala_servico.py. Use saída .csv.")

    with caminho.open("w", newline="", encoding="utf-8-sig") as arquivo:
        escritor = csv.DictWriter(
            arquivo, fieldnames=SALDO_ANUAL_CAMPOS, delimiter=";"
        )
        escritor.writeheader()
        escritor.writerows(linhas)


def salvar_saldo_acumulado_detalhes(
    linhas: list[dict[str, str | int]], caminho: Path
) -> None:
    if caminho.suffix.lower() == ".xlsx":
        raise ValueError("XLSX não é gerado por escala_servico.py. Use saída .csv.")

    with caminho.open("w", newline="", encoding="utf-8-sig") as arquivo:
        escritor = csv.DictWriter(
            arquivo, fieldnames=SALDO_ACUMULADO_DETALHES_CAMPOS, delimiter=";"
        )
        escritor.writeheader()
        escritor.writerows(linhas)


def calcular_referencia_categoria(
    base: list[Pessoa],
    contagem: dict[str, dict[str, int]],
    saldos_anteriores: dict[str, SaldoAnterior],
    categoria: str,
) -> int:
    return min(
        (
            contagem[pessoa.nome][categoria]
            + saldos_anteriores.get(pessoa.nome, SaldoAnterior()).ajuste(categoria)
            for pessoa in base
        ),
        default=0,
    )


def teve_ausencia_no_periodo(
    nome: str, ausencias: list[Ausencia], inicio: date, fim: date
) -> bool:
    return bool(motivos_no_periodo(nome, ausencias, inicio, fim))


def motivos_no_periodo(
    nome: str, ausencias: list[Ausencia], inicio: date, fim: date
) -> list[str]:
    motivos = []
    for ausencia in ausencias:
        if ausencia.nome == nome and ausencia.inicio <= fim and ausencia.fim >= inicio:
            motivos.append(
                f"{ausencia.motivo} ({ausencia.inicio.strftime('%d/%m/%Y')} a "
                f"{formatar_data_fim(ausencia.fim)})"
            )
    return motivos


def dias_ausencia_no_periodo(
    nome: str, ausencias: list[Ausencia], inicio: date, fim: date
) -> int:
    dias = 0
    for ausencia in ausencias:
        if ausencia.nome != nome:
            continue
        inicio_contagem = max(ausencia.inicio, inicio)
        fim_contagem = min(ausencia.fim, fim)
        if inicio_contagem <= fim_contagem:
            dias += (fim_contagem - inicio_contagem).days + 1
    return dias


def dias_indisponiveis_no_periodo(
    nome: str,
    ausencias: list[Ausencia],
    inicio: date,
    fim: date,
    feriados: dict[date, str],
) -> int:
    return sum(
        impedido_por_ausencia(
            nome, inicio + timedelta(days=deslocamento), ausencias, feriados,
            para_saldo=True,
        )
        for deslocamento in range((fim - inicio).days + 1)
    )


def ausencia_compensavel_no_periodo(
    nome: str, ausencias: list[Ausencia], inicio: date, fim: date
) -> bool:
    return any(
        ausencia.nome == nome
        and ausencia.compensavel
        and ausencia.inicio <= fim
        and ausencia.fim >= inicio
        for ausencia in ausencias
    )


def texto_sim_nao(valor: bool) -> str:
    return "sim" if valor else "não"


def formatar_decimal(valor: Fraction) -> str:
    return f"{float(valor):.2f}".replace(".", ",")


def servico_proporcional(
    total_servicos: int,
    dias_disponiveis: int,
) -> Fraction:
    if dias_disponiveis <= 0:
        return Fraction(0, 1)
    return Fraction(total_servicos, dias_disponiveis)


def salvar_saldo(linhas: list[dict[str, str | int]], caminho: Path) -> None:
    campos = SALDO_CAMPOS
    if caminho.suffix.lower() == ".xlsx":
        raise ValueError("XLSX não é gerado por escala_servico.py. Use saída .csv.")

    with caminho.open("w", newline="", encoding="utf-8-sig") as arquivo:
        escritor = csv.DictWriter(arquivo, fieldnames=campos, delimiter=";")
        escritor.writeheader()
        escritor.writerows(linhas)


def salvar_detalhe_csv(linhas: list[dict[str, str]], caminho: Path) -> None:
    campos = [
        "data",
        "dia_semana",
        "grupo",
        "analista_noite",
        "analista_dia",
        "operador",
        "retem",
    ]
    with caminho.open("w", newline="", encoding="utf-8-sig") as arquivo:
        escritor = csv.DictWriter(arquivo, fieldnames=campos, delimiter=";")
        escritor.writeheader()
        for linha_escala in linhas:
            dia = interpretar_data(linha_escala["data"])
            escritor.writerow(
                {
                    "data": limpar_texto_csv(linha_escala["data"]),
                    "dia_semana": limpar_texto_csv(DIAS_SEMANA[dia.weekday()]),
                    "grupo": limpar_texto_csv(linha_escala["grupo"]),
                    "analista_noite": limpar_texto_csv(linha_escala["analista_noite"]),
                    "analista_dia": limpar_texto_csv(linha_escala["analista_dia"]),
                    "operador": limpar_texto_csv(linha_escala["operador_dia"]),
                    "retem": limpar_texto_csv(linha_escala.get("retem", "")),
                }
            )


def caminho_alt(caminho: Path) -> Path:
    return proximo_caminho_alt(caminho)


def indice_alt_generico(caminho: Path, base: Path) -> int | None:
    resultado = re.fullmatch(
        rf"{re.escape(base.stem)}_ALT(\d*){re.escape(base.suffix)}",
        caminho.name,
        re.IGNORECASE,
    )
    if not resultado:
        return None
    return int(resultado.group(1) or "0")


def proximo_caminho_alt(caminho: Path) -> Path:
    maior_indice = -1
    if caminho.parent.exists():
        for candidato in caminho.parent.iterdir():
            indice = indice_alt_generico(candidato, caminho)
            if indice is not None:
                maior_indice = max(maior_indice, indice)

    proximo_indice = maior_indice + 1
    sufixo = "_ALT" if proximo_indice == 0 else f"_ALT{proximo_indice}"
    return caminho.with_name(f"{caminho.stem}{sufixo}{caminho.suffix}")


def copiar_linhas_detalhe(linhas: list[dict[str, str]]) -> list[dict[str, str]]:
    return [linha.copy() for linha in linhas]


def salvar_detalhe_pdf(
    linhas: list[dict[str, str]],
    saida_pdf: Path,
    ano: int,
    mes: int,
    sufixo_titulo: str = "",
) -> None:
    try:
        from reportlab.lib import colors
        from reportlab.lib.pagesizes import A4, landscape
        from reportlab.pdfgen import canvas
    except ImportError as erro:
        raise RuntimeError(
            "Não foi possível gerar PDF: instale a dependência com "
            "`python3 -m pip install reportlab`."
        ) from erro

    saida_pdf.parent.mkdir(parents=True, exist_ok=True)
    largura_pagina, altura_pagina = landscape(A4)
    margem = 18
    topo = altura_pagina - margem
    largura_tabela = largura_pagina - margem * 2
    alturas = {
        "titulo": 24,
        "cabecalho": 16,
        "linha": 13.2,
    }
    larguras = [58, 92, 36, 148, 148, 118, 168]
    escala_largura = largura_tabela / sum(larguras)
    larguras = [largura * escala_largura for largura in larguras]
    cabecalhos = [
        "DATA",
        "D. SEMANA",
        "GRUPO",
        "ANALISTA NOITE",
        "ANALISTA DIA",
        "OPERADOR",
        "RETÉM",
    ]

    pdf = canvas.Canvas(str(saida_pdf), pagesize=landscape(A4))
    pdf.setTitle(f"Detalhe de Serviço Mensal{sufixo_titulo} - {MESES[mes]}/{ano}")
    pdf.setFont("Helvetica-Bold", 12)
    pdf.drawCentredString(
        largura_pagina / 2,
        topo - 12,
        f"DETALHE DE SERVIÇO MENSAL{sufixo_titulo} - {MESES[mes]}/{ano}",
    )

    y = topo - alturas["titulo"]
    desenhar_linha_pdf(
        pdf,
        margem,
        y,
        larguras,
        alturas["cabecalho"],
        cabecalhos,
        colors.HexColor("#1F4E78"),
        colors.white,
        "Helvetica-Bold",
        7.2,
    )
    y -= alturas["cabecalho"]

    for linha_escala in linhas:
        dia = interpretar_data(linha_escala["data"])
        eh_especial = (
            dia.weekday() >= 5
            or bool(linha_escala.get("feriado"))
            or linha_escala.get("tipo_dia") == "fim_semana_feriado"
        )
        valores = [
            linha_escala["data"],
            DIAS_SEMANA[dia.weekday()],
            linha_escala["grupo"],
            linha_escala["analista_noite"],
            linha_escala["analista_dia"],
            linha_escala["operador_dia"],
            linha_escala.get("retem", ""),
        ]
        desenhar_linha_pdf(
            pdf,
            margem,
            y,
            larguras,
            alturas["linha"],
            valores,
            colors.HexColor("#DDDDDD") if eh_especial else colors.white,
            colors.black,
            "Helvetica",
            6.7,
        )
        y -= alturas["linha"]

    y -= 24
    pdf.setFont("Helvetica-Bold", 8.5)
    pdf.drawCentredString(largura_pagina / 2, y, ASSINATURA_PADRAO[0])
    pdf.setFont("Helvetica", 8)
    pdf.drawCentredString(largura_pagina / 2, y - 12, ASSINATURA_PADRAO[1])
    pdf.drawCentredString(largura_pagina / 2, y - 24, ASSINATURA_PADRAO[2])
    pdf.showPage()
    pdf.save()


def desenhar_linha_pdf(
    pdf,
    x: float,
    y: float,
    larguras: list[float],
    altura: float,
    valores: list[str],
    cor_fundo,
    cor_texto,
    fonte: str,
    tamanho_fonte: float,
) -> None:
    from reportlab.lib import colors

    cursor = x
    pdf.setStrokeColor(colors.black)
    for largura, valor in zip(larguras, valores):
        pdf.setFillColor(cor_fundo)
        pdf.rect(cursor, y - altura, largura, altura, stroke=1, fill=1)
        pdf.setFillColor(cor_texto)
        desenhar_texto_ajustado_pdf(
            pdf,
            limpar_valor(valor),
            cursor + largura / 2,
            y - altura + 4,
            largura - 4,
            fonte,
            tamanho_fonte,
        )
        cursor += largura


def desenhar_texto_ajustado_pdf(
    pdf,
    texto: str,
    centro_x: float,
    y: float,
    largura_maxima: float,
    fonte: str,
    tamanho_fonte: float,
) -> None:
    tamanho = tamanho_fonte
    while tamanho > 5 and pdf.stringWidth(texto, fonte, tamanho) > largura_maxima:
        tamanho -= 0.2
    if pdf.stringWidth(texto, fonte, tamanho) > largura_maxima:
        texto = truncar_texto_pdf(pdf, texto, fonte, tamanho, largura_maxima)
    pdf.setFont(fonte, tamanho)
    pdf.drawCentredString(centro_x, y, texto)


def truncar_texto_pdf(
    pdf,
    texto: str,
    fonte: str,
    tamanho: float,
    largura_maxima: float,
) -> str:
    sufixo = "..."
    while texto and pdf.stringWidth(texto + sufixo, fonte, tamanho) > largura_maxima:
        texto = texto[:-1]
    return texto + sufixo if texto else sufixo


def imprimir_resumo(pessoas: list[Pessoa], contagem: dict[str, dict[str, int]]) -> None:
    print("\nResumo por pessoa")
    print("Nome;Total;Analista dia;Operador dia;Analista noite")
    for pessoa in pessoas:
        item = contagem[pessoa.nome]
        print(
            f"{pessoa.nome};{item['total']};{item['AD']};{item['OD']};{item['AN']}"
        )


def imprimir_saldo_grupos(
    grupos_saldo: list[dict[str, object]],
    rotacoes: list[dict[str, str]],
) -> None:
    print("\nMédia de serviços por grupo")
    print("Ano;Mês;Grupo;Integrantes;Aptos;Total;Média")
    for item in grupos_saldo:
        media = str(item.get("media_servicos", "0.00")).replace(".", ",")
        print(
            f"{item.get('ano', '')};"
            f"{item.get('mes', '')};"
            f"{item.get('grupo', '')};"
            f"{item.get('integrantes', '')};"
            f"{item.get('integrantes_aptos', '')};"
            f"{item.get('total_servicos', '')};"
            f"{media}"
        )

    if not rotacoes:
        print("Sugestão de rotação: nenhuma.")
        return

    print("Sugestão de rotação:")
    for rotacao in rotacoes:
        print(
            f"- {rotacao['mes']}/{rotacao['ano']}: {rotacao['nome']} "
            f"de {rotacao['grupo_de']} para {rotacao['grupo_para']} "
            "no próximo ciclo."
        )


def imprimir_retornos_rotacao(rotacoes: list[dict[str, str]]) -> None:
    if not rotacoes:
        return

    print("Retorno de rotação:")
    for rotacao in rotacoes:
        print(
            f"- {rotacao['nome']} volta de {rotacao['grupo_para']} "
            f"para {rotacao['grupo_de']}."
        )


def expandir_atalhos_periodo(argumentos: list[str]) -> list[str]:
    expandidos: list[str] = []
    for argumento in argumentos:
        resultado = re.fullmatch(r"--(\d{6}|\d{8})-(\d{6}|\d{8})", argumento)
        if resultado:
            expandidos.extend(["--inicio", resultado.group(1), "--fim", resultado.group(2)])
        else:
            expandidos.append(argumento)
    return expandidos


def main() -> None:
    parser = argparse.ArgumentParser(description="Gerador de escala de serviço.")
    parser.add_argument("--ano", "-a", type=int, default=date.today().year,
        help="Ano da escala (padrão: ano atual).",
    )
    parser.add_argument("--mes", "-m", type=int,
        help="Mês da escala.",
    )
    parser.add_argument(
        "--grupo",
        "--pessoas",
        dest="pessoas",
        type=Path,
        metavar="GRUPO",
        help=(
            "Base de grupos. Se omitido, usa entrada/grupo_AAAA_MM.csv "
            "do mês e, se não existir, entrada/grupo_fixo.csv."
        ),
    )
    parser.add_argument("--ausencias", type=Path, default=caminho_entrada("ausencias.csv"))
    parser.add_argument(
        "--trocas",
        type=Path,
        default=caminho_entrada("trocas.csv"),
        help="Arquivo de trocas manuais aplicado ao mês gerado.",
    )
    parser.add_argument(
        "--acompanhando",
        type=Path,
        default=caminho_entrada("acompanhando.csv"),
        help="Arquivo de militares acompanhando serviço.",
    )
    parser.add_argument(
        "--dados",
        type=Path,
        help="Arquivo legado unificado pessoas_ausencias.csv.",
    )
    parser.add_argument("--feriados", type=Path, default=caminho_entrada("feriados.csv"))
    parser.add_argument("--importar-legado", type=Path)
    parser.add_argument("--converter-legado", type=Path)
    parser.add_argument("--saldo-por-escala", type=Path)
    parser.add_argument("--detalhe-anterior", type=Path)
    parser.add_argument("--saida-detalhe", type=Path)
    parser.add_argument("--saida-detalhe-csv", type=Path)
    parser.add_argument("--saida-detalhe-pdf", type=Path)
    parser.add_argument("--saldo-bimestre", type=Path, nargs=2)
    parser.add_argument(
        "--saldo-anual",
        action="store_true",
        help="Gera saldo acumulado anual com os saldos disponíveis em saídas/.",
    )
    parser.add_argument(
        "--saldo-acumulado",
        action="store_true",
        help=(
            "Gera saldo_acumulado.csv somando todos os arquivos "
            "detalhe_AAAA_MM*.csv encontrados na pasta."
        ),
    )
    parser.add_argument(
        "--saldo-acumulado-inicio",
        help="Início do saldo acumulado no formato AAAA-MM.",
    )
    parser.add_argument(
        "--saldo-acumulado-fim",
        help="Fim do saldo acumulado no formato AAAA-MM.",
    )
    parser.add_argument(
        "--saida-saldo-acumulado",
        type=Path,
        help="Arquivo de saída do saldo acumulado por período.",
    )
    parser.add_argument(
        "--detalhe-inicio",
        "--inicio",
        dest="detalhe_inicio",
        help="Início do detalhe corrido no formato AAAA-MM, AAAAMM, AAAA-MM-DD ou AAAAMMDD.",
    )
    parser.add_argument(
        "--detalhe-fim",
        "--fim",
        dest="detalhe_fim",
        help="Fim do detalhe corrido no formato AAAA-MM, AAAAMM, AAAA-MM-DD ou AAAAMMDD.",
    )
    parser.add_argument(
        "--saida-detalhe-periodo",
        type=Path,
        help="Arquivo de saída do detalhe corrido.",
    )
    parser.add_argument("--sem-compensacao", action="store_true")
    parser.add_argument("--sem-escala-anterior", action="store_true")
    parser.add_argument("--escala-anterior", type=Path)
    parser.add_argument("--saldo-anterior", type=Path)
    parser.add_argument("--grupo-inicial", choices=list(letras_grupos(26)))
    parser.add_argument(
        "--balancear-grupos",
        action="store_true",
        help=(
            "Mantido por compatibilidade. O saldo por grupo e a base "
            "grupo_AAAA_MM.csv do próximo mês agora é gerado sempre."
        ),
    )
    parser.add_argument(
        "--rotacao-csv",
        type=Path,
        help=(
            "Arquivo CSV para registrar movimentos de pessoas entre grupos. "
            "O padrão é saídas/rotacao.csv."
        ),
    )
    parser.add_argument("--quantidade-grupos", type=int, default=3)
    parser.add_argument("--saida", type=Path)
    parser.add_argument("--saida-saldo", type=Path)
    parser.add_argument("periodo", nargs="*", help=argparse.SUPPRESS)
    args = parser.parse_args(expandir_atalhos_periodo(sys.argv[1:]))
    balancear_grupos = True

    if args.periodo:
        if len(args.periodo) != 2:
            raise SystemExit(
                "Informe início e fim no formato AAAA-MM/AAAAMM, "
                "ou use --inicio e --fim."
            )
        if args.detalhe_inicio or args.detalhe_fim:
            raise SystemExit("Use período posicional ou --inicio/--fim, não ambos.")
        args.detalhe_inicio, args.detalhe_fim = args.periodo

    saldo_acumulado_periodo = bool(
        args.saldo_acumulado_inicio or args.saldo_acumulado_fim
    )
    detalhe_periodo = bool(args.detalhe_inicio or args.detalhe_fim)
    if args.mes is None and not (
        args.saldo_anual
        or args.saldo_acumulado
        or saldo_acumulado_periodo
        or detalhe_periodo
    ):
        raise SystemExit(
            "Informe --mes, ou use --saldo-acumulado/--saldo-anual/"
            "--saldo-acumulado-inicio/--detalhe-inicio."
        )
    if args.mes is not None and not 1 <= args.mes <= 12:
        raise SystemExit("O mês precisa estar entre 1 e 12.")

    ENTRADA_DIR.mkdir(exist_ok=True)
    SAIDA_DIR.mkdir(exist_ok=True)

    inicio_pessoas = date(args.ano, args.mes, 1) if args.mes else None
    if detalhe_periodo and args.detalhe_inicio:
        try:
            inicio_pessoas, _inicio_com_dia = parsear_limite_periodo(
                args.detalhe_inicio
            )
        except ValueError as erro:
            raise SystemExit(str(erro)) from erro

    pessoas_arquivo = resolver_pessoas_padrao(
        args.pessoas,
        inicio_pessoas.year if inicio_pessoas else None,
        inicio_pessoas.month if inicio_pessoas else None,
    )
    grupo_fixo_arquivo = caminho_grupo_fixo()
    if not grupo_fixo_arquivo.exists():
        grupo_fixo_arquivo = pessoas_arquivo
    ausencias_arquivo = resolver_entrada(args.ausencias)
    trocas_arquivo = resolver_entrada(args.trocas)
    acompanhando_arquivo = resolver_entrada(args.acompanhando)
    dados = resolver_entrada(args.dados)
    feriados_arquivo = resolver_entrada(args.feriados)
    importar_legado = resolver_entrada(args.importar_legado)
    converter_legado = resolver_entrada(args.converter_legado)
    saldo_por_escala = resolver_entrada(args.saldo_por_escala)
    detalhe_anterior = (
        args.detalhe_anterior
        if args.detalhe_anterior is None
        or args.detalhe_anterior.is_absolute()
        or args.detalhe_anterior.parent != Path(".")
        else caminho_raiz(args.detalhe_anterior.name)
    )
    saldo_bimestre = (
        [resolver_entrada(caminho) for caminho in args.saldo_bimestre]
        if args.saldo_bimestre
        else None
    )

    ano_base = inicio_pessoas.year if inicio_pessoas else args.ano
    if dados:
        pessoas, ausencias, restricoes = carregar_dados(
            dados,
            args.quantidade_grupos,
            ano_padrao=ano_base,
        )
        pessoas_origem_saida: Path | None = None
    else:
        pessoas, ausencias, restricoes = carregar_dados(
            pessoas_arquivo,
            args.quantidade_grupos,
            ausencias_arquivo,
            ano_padrao=ano_base,
        )
        pessoas_origem_saida = pessoas_arquivo
    feriados = carregar_feriados(feriados_arquivo)
    trocas_servico = carregar_trocas_servico(trocas_arquivo)
    acompanhamentos_servico = carregar_acompanhamentos_servico(acompanhando_arquivo)
    if inicio_pessoas:
        acompanhamentos_servico.extend(
            historico_acompanhamentos(
                pessoas, ausencias, inicio_pessoas, detalhe_anterior
            )
        )
    if args.mes is not None or detalhe_periodo:
        origem_pessoas_texto = dados if dados else pessoas_arquivo
        print(f"Base de grupos considerada: {origem_pessoas_texto}")

    if args.saldo_acumulado:
        caminhos = localizar_detalhes_padrao()
        if not caminhos:
            raise SystemExit(
                "Nenhum detalhe no padrão detalhe_AAAA_MM*.csv encontrado em "
                f"{BASE_DIR} ou {SAIDA_DIR}."
            )
        saldo_acumulado, servicos_ignorados = consolidar_saldo_detalhes_arquivos(
            caminhos,
            pessoas,
            ausencias,
            feriados,
            trocas_servico,
        )
        saida_acumulado_csv = saida_csv(
            args.saida_saldo_acumulado,
            None,
            "saldo_acumulado.csv",
            resolver_saida,
        )
        salvar_saldo_acumulado_detalhes(
            preparar_saldo_acumulado_detalhes(saldo_acumulado),
            saida_acumulado_csv,
        )
        print(
            "Detalhes considerados:",
            ", ".join(caminho.name for caminho in caminhos),
        )
        if servicos_ignorados:
            print("Serviços ignorados por não constarem na base de pessoal:")
            for servico in servicos_ignorados:
                print(f"- {servico}")
        print(f"Saldo acumulado gerado em: {saida_acumulado_csv}")
        return

    if detalhe_periodo:
        if not args.detalhe_inicio or not args.detalhe_fim:
            raise SystemExit("Informe --detalhe-inicio e --detalhe-fim.")
        try:
            inicio_data, inicio_com_dia = parsear_limite_periodo(
                args.detalhe_inicio
            )
            fim_data, fim_com_dia = parsear_limite_periodo(
                args.detalhe_fim,
                fim=True,
            )
            if inicio_data > fim_data:
                raise ValueError(
                    "O início do período precisa ser anterior ou igual ao fim."
                )
            inicio_ano, inicio_mes = inicio_data.year, inicio_data.month
            fim_ano, fim_mes = fim_data.year, fim_data.month
            meses_periodo = iterar_meses(inicio_ano, inicio_mes, fim_ano, fim_mes)
        except ValueError as erro:
            raise SystemExit(str(erro)) from erro

        detalhe_anterior_periodo: Path | None = None
        saldo_anterior_periodo: Path | None = None
        saldo_base_detalhe_anterior: Path | None = None
        saldos_iniciais: dict[str, SaldoAnterior] = {}

        if not args.sem_compensacao:
            if args.detalhe_anterior:
                detalhe_anterior_periodo = detalhe_anterior
            elif args.saldo_anterior:
                saldo_anterior_periodo = resolver_entrada(args.saldo_anterior)
                saldos_iniciais = carregar_saldo_anterior(saldo_anterior_periodo)
            else:
                detalhe_anterior_periodo = resolver_arquivo_anterior(
                    None,
                    inicio_ano,
                    inicio_mes,
                    "detalhe",
                )

            if detalhe_anterior_periodo:
                ano_anterior, mes_anterior = obter_mes_anterior(
                    inicio_ano, inicio_mes
                )
                saldo_base_detalhe_anterior = resolver_arquivo_anterior(
                    args.saldo_anterior if args.detalhe_anterior else None,
                    ano_anterior,
                    mes_anterior,
                    "saldo",
                )
                saldos_base_detalhe = carregar_saldo_anterior(
                    saldo_base_detalhe_anterior
                )
                contagem_anterior = importar_detalhe(
                    detalhe_anterior_periodo,
                    pessoas,
                    feriados,
                    trocas_servico,
                )
                saldo_anterior_linhas = gerar_saldo(
                    pessoas,
                    ausencias,
                    contagem_anterior,
                    saldos_base_detalhe,
                    ano_anterior,
                    mes_anterior,
                    feriados,
                )
                saldos_iniciais = saldos_por_linhas(saldo_anterior_linhas)
            elif saldo_anterior_periodo is None:
                saldo_anterior_periodo = resolver_arquivo_anterior(
                    None,
                    inicio_ano,
                    inicio_mes,
                    "saldo",
                )
                saldos_iniciais = carregar_saldo_anterior(saldo_anterior_periodo)

        ultimos_servicos_transicao = (
            ultimos_servicos_por_detalhe(
                detalhe_anterior_periodo,
                pessoas,
                trocas_servico,
            )
            if detalhe_anterior_periodo
            and not detalhe_tem_grupos(detalhe_anterior_periodo)
            else {}
        )
        grupo_inicial_transicao = (
            grupo_inicial_por_descanso_transicao(
                pessoas,
                inicio_ano,
                inicio_mes,
                ausencias,
                restricoes,
                saldos_iniciais,
                feriados,
                args.quantidade_grupos,
                ultimos_servicos_transicao,
                acompanhamentos_servico,
                inicio_data,
            )
            if ultimos_servicos_transicao
            else None
        )
        grupo_inicial = args.grupo_inicial or grupo_inicial_transicao or (
            proximo_grupo_por_arquivo_anterior(
                detalhe_anterior_periodo, args.quantidade_grupos
            )
            if detalhe_anterior_periodo
            else "A"
        )
        rotacao_csv = args.rotacao_csv or caminho_saida("rotacao.csv")
        nomes_movidos: set[str] = set()
        pessoas_base_periodo = restaurar_grupos_fixos_pessoas(
            pessoas,
            grupo_fixo_arquivo,
        )
        retornos_rotacao = rotacoes_ativas_na_base(
            pessoas_origem_saida,
            grupo_fixo_arquivo,
        )
        if balancear_grupos:
            rotacoes_anteriores = carregar_rotacoes(rotacao_csv)
            nomes_movidos = {
                rotacao["nome"]
                for rotacao in filtrar_rotacoes_anteriores(
                    rotacoes_anteriores,
                    inicio_ano,
                    inicio_mes,
                )
            }

        (
            linhas_periodo_completo,
            linhas_periodo_alt_completo,
            _saldos_por_mes,
            grupos_saldo_por_mes,
            rotacoes_por_mes,
            resultados_trocas_periodo,
        ) = gerar_detalhe_periodo(
            inicio_ano,
            inicio_mes,
            fim_ano,
            fim_mes,
            pessoas,
            ausencias,
            restricoes,
            saldos_iniciais,
            grupo_inicial,
            feriados,
            args.quantidade_grupos,
            balancear_grupos,
            nomes_movidos,
            pessoas_base_periodo,
            trocas_servico,
            pessoas_origem_saida,
            ultimos_servicos_transicao,
            acompanhamentos_servico,
            inicio_data,
        )
        linhas_periodo = filtrar_linhas_periodo(
            linhas_periodo_completo,
            inicio_data,
            fim_data,
        )
        linhas_periodo_alt = filtrar_linhas_periodo(
            linhas_periodo_alt_completo,
            inicio_data,
            fim_data,
        )
        detalhe_periodo_alt_aplicado = linhas_periodo_alt != linhas_periodo
        periodo_nome = formatar_nome_periodo(
            inicio_data,
            fim_data,
            inicio_com_dia,
            fim_com_dia,
        )
        nome_padrao = f"detalhe_{periodo_nome}.csv"
        saida_periodo_csv = saida_csv(
            args.saida_detalhe_periodo or args.saida_detalhe_csv or args.saida_detalhe,
            None,
            nome_padrao,
            resolver_detalhe_saida,
        )
        nome_saldo_acumulado = f"saldo_acumulado_{periodo_nome}.csv"
        saida_acumulado_csv = saida_csv(
            args.saida_saldo_acumulado,
            None,
            nome_saldo_acumulado,
            resolver_saida,
        )

        if balancear_grupos:
            nome_grupo_saldo = f"grupos_saldo_{periodo_nome}.csv"
            saida_grupo_saldo_csv = caminho_saida(nome_grupo_saldo)
            salvar_grupos_saldo(grupos_saldo_por_mes, saida_grupo_saldo_csv)
            print(f"Saldo por grupo gerado em: {saida_grupo_saldo_csv}")
            imprimir_saldo_grupos(grupos_saldo_por_mes, rotacoes_por_mes)
            salvar_rotacao(rotacoes_por_mes, rotacao_csv, set(meses_periodo))
            if rotacoes_por_mes:
                print(f"Rotações registradas em: {rotacao_csv}")
            imprimir_retornos_rotacao(retornos_rotacao)
            saidas_pessoas_mes = salvar_pessoas_periodo(
                pessoas_base_periodo,
                pessoas_origem_saida,
                rotacoes_por_mes,
                meses_periodo,
                grupo_fixo_arquivo,
            )
            print(
                "Bases de grupos dos próximos meses geradas em:",
                ", ".join(str(caminho) for caminho in saidas_pessoas_mes),
            )

        if trocas_arquivo and trocas_arquivo.exists():
            if resultados_trocas_periodo:
                for (
                    ano_troca,
                    mes_troca,
                    aplicaveis,
                    aplicadas,
                    mensagens,
                ) in resultados_trocas_periodo:
                    imprimir_resultado_trocas(
                        trocas_arquivo,
                        ano_troca,
                        mes_troca,
                        aplicaveis,
                        aplicadas,
                        mensagens,
                    )
            else:
                print(
                    f"\nTrocas consideradas em {trocas_arquivo}: "
                    "nenhuma troca para este período."
                )

        linhas_periodo_saldo = linhas_periodo_alt if detalhe_periodo_alt_aplicado else linhas_periodo

        saldo_acumulado = consolidar_saldo_detalhe_periodo(
            linhas_periodo_saldo,
            pessoas,
            ausencias,
            inicio_data,
            fim_data,
            feriados,
        )
        saida_periodo_csv_gerada = saida_periodo_csv
        salvar_detalhe_csv(linhas_periodo, saida_periodo_csv_gerada)
        print(f"Detalhe corrido gerado em: {saida_periodo_csv_gerada}")
        if detalhe_periodo_alt_aplicado:
            saida_periodo_alt_csv = proximo_caminho_alt(saida_periodo_csv)
            salvar_detalhe_csv(linhas_periodo_alt, saida_periodo_alt_csv)
            print(f"Detalhe corrido ALT gerado em: {saida_periodo_alt_csv}")
        salvar_saldo_anual(saldo_acumulado, saida_acumulado_csv)
        print(
            "Período considerado:",
            f"{inicio_data.strftime('%d/%m/%Y')} a {fim_data.strftime('%d/%m/%Y')}",
        )
        print(
            "Meses considerados:",
            ", ".join(f"{ano}-{mes:02d}" for ano, mes in meses_periodo),
        )
        print(f"Grupo inicial do período: {grupo_inicial}")
        if detalhe_anterior_periodo and not args.sem_compensacao:
            print(f"Detalhe anterior considerado: {detalhe_anterior_periodo}")
        if saldo_base_detalhe_anterior and not args.sem_compensacao:
            print(
                "Saldo usado na contagem do detalhe anterior: "
                f"{saldo_base_detalhe_anterior}"
            )
        elif saldo_anterior_periodo and not args.sem_compensacao:
            print(f"Saldo anterior considerado: {saldo_anterior_periodo}")
        print(f"Detalhe corrido gerado em: {saida_periodo_csv}")
        print(f"Saldo acumulado gerado em: {saida_acumulado_csv}")
        return

    if saldo_acumulado_periodo:
        if not args.saldo_acumulado_inicio or not args.saldo_acumulado_fim:
            raise SystemExit(
                "Informe --saldo-acumulado-inicio e --saldo-acumulado-fim."
            )
        try:
            inicio_ano, inicio_mes = parsear_ano_mes(args.saldo_acumulado_inicio)
            fim_ano, fim_mes = parsear_ano_mes(args.saldo_acumulado_fim)
            caminhos = localizar_saldos_periodo(
                inicio_ano,
                inicio_mes,
                fim_ano,
                fim_mes,
            )
        except ValueError as erro:
            raise SystemExit(str(erro)) from erro
        if not caminhos:
            raise SystemExit(
                "Nenhum saldo encontrado em "
                f"{SAIDA_DIR} entre {args.saldo_acumulado_inicio} "
                f"e {args.saldo_acumulado_fim}."
            )
        saldo_acumulado = consolidar_saldo_anual(caminhos, pessoas)
        nome_padrao = (
            "saldo_acumulado_"
            f"{formatar_ano_mes_compacto(inicio_ano, inicio_mes)}_"
            f"{formatar_ano_mes_compacto(fim_ano, fim_mes)}.csv"
        )
        saida_acumulado_csv = saida_csv(
            args.saida_saldo_acumulado,
            None,
            nome_padrao,
            resolver_saida,
        )
        salvar_saldo_anual(saldo_acumulado, saida_acumulado_csv)
        print("Saldos considerados:", ", ".join(caminho.name for caminho in caminhos))
        print(f"Saldo acumulado gerado em: {saida_acumulado_csv}")
        return

    if args.saldo_anual:
        caminhos = localizar_saldos_ano(args.ano)
        if not caminhos:
            raise SystemExit(f"Nenhum saldo de {args.ano} encontrado em {SAIDA_DIR}.")
        saldo_anual = consolidar_saldo_anual(caminhos, pessoas)
        saida_anual_csv = caminho_saida(f"saldo_acumulado_{args.ano}.csv")
        salvar_saldo_anual(saldo_anual, saida_anual_csv)
        print("Saldos considerados:", ", ".join(caminho.name for caminho in caminhos))
        print(f"Saldo acumulado anual gerado em: {saida_anual_csv}")
        return

    mes = args.mes
    assert mes is not None
    saida = resolver_saida(args.saida, f"detalhe_{args.ano}_{mes:02d}.csv")
    saida_saldo_csv = saida_csv(
        args.saida_saldo,
        None,
        f"saldo_{args.ano}_{mes:02d}.csv",
        resolver_saida,
    )
    saida_detalhe_csv = saida_csv(
        args.saida_detalhe,
        args.saida_detalhe_csv,
        f"detalhe_{args.ano}_{mes:02d}.csv",
        resolver_detalhe_saida,
    )
    saida_detalhe_pdf = (
        resolver_saida(args.saida_detalhe_pdf, args.saida_detalhe_pdf.name)
        if args.saida_detalhe_pdf
        else None
    )

    if saldo_bimestre:
        saldo = consolidar_saldos_bimestre(saldo_bimestre, pessoas)
        salvar_saldo(saldo, saida_saldo_csv)
        print(f"Saldo bimestral gerado em: {saida_saldo_csv}")
        return

    if saldo_por_escala:
        contagem = importar_escala_gerada(
            saldo_por_escala,
            pessoas,
            feriados,
        )
        saldo = gerar_saldo(
            pessoas, ausencias, contagem, {}, args.ano, args.mes, feriados
        )
        salvar_saldo(saldo, saida_saldo_csv)
        print(f"Escala usada para saldo: {saldo_por_escala}")
        print(f"Saldo gerado em: {saida_saldo_csv}")
        imprimir_resumo(pessoas, contagem)
        return

    if detalhe_anterior is None:
        usar_detalhe_anterior_auto = not (
            importar_legado
            or converter_legado
            or args.sem_compensacao
            or args.sem_escala_anterior
        )
        if usar_detalhe_anterior_auto:
            detalhe_anterior = resolver_arquivo_anterior(
                None, args.ano, args.mes, "detalhe"
            )

    if detalhe_anterior:
        ano_anterior, mes_anterior = obter_mes_anterior(args.ano, args.mes)
        contagem_anterior = importar_detalhe(
            detalhe_anterior,
            pessoas,
            feriados,
            trocas_servico,
        )
        saldo_anterior_linhas = gerar_saldo(
            pessoas,
            ausencias,
            contagem_anterior,
            {},
            ano_anterior,
            mes_anterior,
            feriados,
        )
        saldos_anteriores = saldos_por_linhas(saldo_anterior_linhas)
        rotacao_csv = args.rotacao_csv or caminho_saida("rotacao.csv")
        nomes_movidos: set[str] = set()
        if balancear_grupos:
            rotacoes_anteriores = carregar_rotacoes(rotacao_csv)
            nomes_movidos = {
                rotacao["nome"]
                for rotacao in filtrar_rotacoes_anteriores(
                    rotacoes_anteriores,
                    args.ano,
                    args.mes,
                )
            }
        ultimos_servicos_transicao = (
            ultimos_servicos_por_detalhe(
                detalhe_anterior,
                pessoas,
                trocas_servico,
            )
            if not detalhe_tem_grupos(detalhe_anterior)
            else {}
        )
        grupo_inicial_transicao = (
            grupo_inicial_por_descanso_transicao(
                pessoas,
                args.ano,
                args.mes,
                ausencias,
                restricoes,
                saldos_anteriores,
                feriados,
                args.quantidade_grupos,
                ultimos_servicos_transicao,
                acompanhamentos_servico,
            )
            if ultimos_servicos_transicao
            else None
        )
        grupo_inicial = (
            args.grupo_inicial
            or grupo_inicial_transicao
            or proximo_grupo_por_arquivo_anterior(
                detalhe_anterior, args.quantidade_grupos
            )
        )
        pessoas, pessoas_origem_saida, rotacoes_retem, plano = (
            preparar_grupos_mes_para_retem(
                pessoas,
                pessoas_origem_saida,
                args.ano,
                args.mes,
                grupo_inicial,
                ausencias,
                restricoes,
                feriados,
                saldos_anteriores,
                nomes_movidos,
                args.quantidade_grupos,
                acompanhamentos_servico,
            )
        )
        if rotacoes_retem:
            print(
                "Base de grupos do mês ajustada para garantir RETÉM em: "
                f"{pessoas_origem_saida}"
            )
        linhas, contagem = gerar_escala(
            args.ano,
            args.mes,
            pessoas,
            ausencias,
            restricoes,
            saldos_anteriores,
            grupo_inicial,
            feriados,
            args.quantidade_grupos,
            ultimos_servicos_transicao,
            plano,
        )
        (
            linhas_alt,
            trocas_aplicaveis,
            trocas_aplicadas,
            mensagens_trocas,
            acompanhamentos_aplicaveis,
            acompanhamentos_aplicados,
            _mensagens_acompanhamento,
        ) = preparar_detalhe_alt(
            linhas,
            pessoas,
            trocas_servico,
            plano,
            args.ano,
            args.mes,
        )
        linhas_saldo = linhas_alt
        contagem_saldo = recalcular_contagem_detalhe_linhas(
            linhas_saldo,
            pessoas,
            feriados,
        )
        saldo = gerar_saldo(
            pessoas,
            ausencias,
            contagem_saldo,
            saldos_anteriores,
            args.ano,
            args.mes,
            feriados,
        )
        rotacoes_mes: list[dict[str, str]] = []
        grupos_saldo_mes: list[dict[str, object]] = []
        if balancear_grupos:
            _, grupos_saldo_mes, rotacoes_mes = ajustar_grupos_depois_do_mes(
                pessoas,
                contagem_saldo,
                ausencias,
                nomes_movidos,
                args.ano,
                args.mes,
                args.quantidade_grupos,
            )
        saida_saldo_detalhe = caminho_saida(
            f"saldo_{ano_anterior}_{mes_anterior:02d}_detalhe.csv"
        )
        salvar_saldo(saldo_anterior_linhas, saida_saldo_detalhe)
        salvar_saldo(saldo, saida_saldo_csv)
        if args.saida:
            salvar_escala(linhas, saida)
        saida_detalhe_gerada_csv = saida_detalhe_csv
        salvar_detalhe_csv(linhas, saida_detalhe_gerada_csv)
        print(f"Detalhe CSV gerado em: {saida_detalhe_gerada_csv}")
        if trocas_aplicadas or acompanhamentos_aplicados:
            saida_detalhe_alt_csv = proximo_caminho_alt(saida_detalhe_csv)
            salvar_detalhe_csv(linhas_alt, saida_detalhe_alt_csv)
            print(f"Detalhe CSV ALT gerado em: {saida_detalhe_alt_csv}")
        if saida_detalhe_pdf:
            saida_detalhe_gerada_pdf = saida_detalhe_pdf
            salvar_detalhe_pdf(
                linhas,
                saida_detalhe_gerada_pdf,
                args.ano,
                args.mes,
            )
            print(f"PDF do detalhe gerado em: {saida_detalhe_gerada_pdf}")
            if trocas_aplicadas or acompanhamentos_aplicados:
                saida_detalhe_alt_pdf = proximo_caminho_alt(saida_detalhe_pdf)
                salvar_detalhe_pdf(
                    linhas_alt,
                    saida_detalhe_alt_pdf,
                    args.ano,
                    args.mes,
                    "_ALT",
                )
                print(f"PDF do detalhe ALT gerado em: {saida_detalhe_alt_pdf}")
        print(f"Detalhe anterior considerado: {detalhe_anterior}")
        print("Contagem do detalhe anterior: somente o primeiro nome de cada célula.")
        print(f"Grupo inicial do mês: {grupo_inicial}")
        imprimir_resultado_trocas(
            trocas_arquivo,
            args.ano,
            args.mes,
            trocas_aplicaveis,
            trocas_aplicadas,
            mensagens_trocas,
        )
        if args.saida:
            print(f"Escala intermediária gerada em: {saida}")
        if balancear_grupos:
            for item in grupos_saldo_mes:
                item["ano"] = args.ano
                item["mes"] = args.mes
            nome_grupo_saldo = f"grupos_saldo_{args.ano}_{args.mes:02d}.csv"
            saida_grupo_saldo_csv = caminho_saida(nome_grupo_saldo)
            salvar_grupos_saldo(grupos_saldo_mes, saida_grupo_saldo_csv)
            print(f"Saldo por grupo gerado em: {saida_grupo_saldo_csv}")
            imprimir_saldo_grupos(grupos_saldo_mes, rotacoes_mes)
            salvar_rotacao(rotacoes_mes, rotacao_csv, {(args.ano, args.mes)})
            if rotacoes_mes:
                print(f"Rotações registradas em: {rotacao_csv}")
            imprimir_retornos_rotacao(
                rotacoes_ativas_na_base(
                    pessoas_origem_saida,
                    grupo_fixo_arquivo,
                )
            )
            saida_pessoas_mes = salvar_pessoas_proximo_mes(
                pessoas,
                pessoas_origem_saida,
                rotacoes_mes,
                args.ano,
                args.mes,
                grupo_fixo_arquivo,
            )
            print(f"Base de grupos do próximo mês gerada em: {saida_pessoas_mes}")
        print(f"Saldo anterior gerado em: {saida_saldo_detalhe}")
        print(f"Saldo gerado em: {saida_saldo_csv}")
        imprimir_resumo(pessoas, contagem_saldo)
        return

    if importar_legado:
        contagem = importar_escala_legada(
            importar_legado, pessoas, args.ano, args.mes, feriados
        )
        saldo = gerar_saldo(
            pessoas, ausencias, contagem, {}, args.ano, args.mes, feriados
        )
        salvar_saldo(saldo, saida_saldo_csv)
        print(f"Escala legada importada: {importar_legado}")
        print(f"Saldo gerado em: {saida_saldo_csv}")
        imprimir_resumo(pessoas, contagem)
        return

    if converter_legado:
        linhas = converter_escala_legada(
            converter_legado, pessoas, args.ano, args.mes, feriados
        )
        if args.saida:
            salvar_escala(linhas, saida)
        print(f"Escala legada convertida: {converter_legado}")
        if args.saida:
            print(f"Escala intermediária gerada em: {saida}")
        return

    escala_anterior = resolver_entrada(args.escala_anterior) if args.escala_anterior else None
    if args.sem_escala_anterior:
        escala_anterior = None

    saldo_anterior = None
    if not args.sem_compensacao:
        saldo_anterior = resolver_arquivo_anterior(
            args.saldo_anterior, args.ano, args.mes, "saldo"
        )
    saldos_anteriores = carregar_saldo_anterior(saldo_anterior)
    rotacao_csv = args.rotacao_csv or caminho_saida("rotacao.csv")
    nomes_movidos: set[str] = set()
    if balancear_grupos:
        rotacoes_anteriores = carregar_rotacoes(rotacao_csv)
        nomes_movidos = {
            rotacao["nome"]
            for rotacao in filtrar_rotacoes_anteriores(
                rotacoes_anteriores,
                args.ano,
                args.mes,
            )
        }

    ultimos_servicos_transicao = (
        ultimos_servicos_por_detalhe(
            escala_anterior,
            pessoas,
            trocas_servico,
        )
        if escala_anterior and not detalhe_tem_grupos(escala_anterior)
        else {}
    )
    grupo_inicial_transicao = (
        grupo_inicial_por_descanso_transicao(
            pessoas,
            args.ano,
            args.mes,
            ausencias,
            restricoes,
            saldos_anteriores,
            feriados,
            args.quantidade_grupos,
            ultimos_servicos_transicao,
            acompanhamentos_servico,
        )
        if ultimos_servicos_transicao
        else None
    )
    grupo_inicial = args.grupo_inicial or grupo_inicial_transicao or (
        proximo_grupo_por_escala_anterior(escala_anterior, args.quantidade_grupos)
        if escala_anterior
        else "A"
    )
    pessoas, pessoas_origem_saida, rotacoes_retem, plano = preparar_grupos_mes_para_retem(
        pessoas,
        pessoas_origem_saida,
        args.ano,
        args.mes,
        grupo_inicial,
        ausencias,
        restricoes,
        feriados,
        saldos_anteriores,
        nomes_movidos,
        args.quantidade_grupos,
        acompanhamentos_servico,
    )
    if rotacoes_retem:
        print(
            "Base de grupos do mês ajustada para garantir RETÉM em: "
            f"{pessoas_origem_saida}"
        )
    linhas, contagem = gerar_escala(
        args.ano,
        args.mes,
        pessoas,
        ausencias,
        restricoes,
        saldos_anteriores,
        grupo_inicial,
        feriados,
        args.quantidade_grupos,
        ultimos_servicos_transicao,
        plano,
    )
    (
        linhas_alt,
        trocas_aplicaveis,
        trocas_aplicadas,
        mensagens_trocas,
        acompanhamentos_aplicaveis,
        acompanhamentos_aplicados,
        _mensagens_acompanhamento,
    ) = preparar_detalhe_alt(
        linhas,
        pessoas,
        trocas_servico,
        plano,
        args.ano,
        args.mes,
    )
    linhas_saldo = linhas_alt
    contagem_saldo = recalcular_contagem_detalhe_linhas(
        linhas_saldo,
        pessoas,
        feriados,
    )
    saldo = gerar_saldo(
        pessoas,
        ausencias,
        contagem_saldo,
        saldos_anteriores,
        args.ano,
        args.mes,
        feriados,
    )
    rotacoes_mes: list[dict[str, str]] = []
    grupos_saldo_mes: list[dict[str, object]] = []
    if balancear_grupos:
        _, grupos_saldo_mes, rotacoes_mes = ajustar_grupos_depois_do_mes(
            pessoas,
            contagem_saldo,
            ausencias,
            nomes_movidos,
            args.ano,
            args.mes,
            args.quantidade_grupos,
        )

    if args.saida:
        salvar_escala(linhas, saida)
    salvar_saldo(saldo, saida_saldo_csv)

    if balancear_grupos:
        for item in grupos_saldo_mes:
            item["ano"] = args.ano
            item["mes"] = args.mes
        nome_grupo_saldo = f"grupos_saldo_{args.ano}_{args.mes:02d}.csv"
        saida_grupo_saldo_csv = caminho_saida(nome_grupo_saldo)
        salvar_grupos_saldo(grupos_saldo_mes, saida_grupo_saldo_csv)
        print(f"Saldo por grupo gerado em: {saida_grupo_saldo_csv}")
        imprimir_saldo_grupos(grupos_saldo_mes, rotacoes_mes)
        salvar_rotacao(rotacoes_mes, rotacao_csv, {(args.ano, args.mes)})
        if rotacoes_mes:
            print(f"Rotações registradas em: {rotacao_csv}")
        imprimir_retornos_rotacao(
            rotacoes_ativas_na_base(
                pessoas_origem_saida,
                grupo_fixo_arquivo,
            )
        )
        saida_pessoas_mes = salvar_pessoas_proximo_mes(
            pessoas,
            pessoas_origem_saida,
            rotacoes_mes,
            args.ano,
            args.mes,
            grupo_fixo_arquivo,
        )
        print(f"Base de grupos do próximo mês gerada em: {saida_pessoas_mes}")

    saida_detalhe_gerada_csv = saida_detalhe_csv
    salvar_detalhe_csv(linhas, saida_detalhe_gerada_csv)
    print(f"Detalhe CSV gerado em: {saida_detalhe_gerada_csv}")
    if trocas_aplicadas or acompanhamentos_aplicados:
        saida_detalhe_alt_csv = proximo_caminho_alt(saida_detalhe_csv)
        salvar_detalhe_csv(linhas_alt, saida_detalhe_alt_csv)
        print(f"Detalhe CSV ALT gerado em: {saida_detalhe_alt_csv}")
    if saida_detalhe_pdf:
        saida_detalhe_gerada_pdf = saida_detalhe_pdf
        salvar_detalhe_pdf(
            linhas,
            saida_detalhe_gerada_pdf,
            args.ano,
            args.mes,
        )
        print(f"PDF do detalhe gerado em: {saida_detalhe_gerada_pdf}")
        if trocas_aplicadas or acompanhamentos_aplicados:
            saida_detalhe_alt_pdf = proximo_caminho_alt(saida_detalhe_pdf)
            salvar_detalhe_pdf(
                linhas_alt,
                saida_detalhe_alt_pdf,
                args.ano,
                args.mes,
                "_ALT",
            )
            print(f"PDF do detalhe ALT gerado em: {saida_detalhe_alt_pdf}")

    if escala_anterior:
        print(f"Escala anterior considerada: {escala_anterior}")
    else:
        print("Escala anterior considerada: nenhuma")
    if saldo_anterior:
        print(f"Saldo anterior considerado: {saldo_anterior}")
    else:
        print("Saldo anterior considerado: nenhum")
    if args.saida:
        print(f"Escala intermediária gerada em: {saida}")
    imprimir_resultado_trocas(
        trocas_arquivo,
        args.ano,
        args.mes,
        trocas_aplicaveis,
        trocas_aplicadas,
        mensagens_trocas,
    )
    print(f"Saldo gerado em: {saida_saldo_csv}")
    imprimir_resumo(pessoas, contagem_saldo)


def comando_rodado() -> str:
    partes = [Path(sys.argv[0]).name, *sys.argv[1:]]
    return "python3 " + " ".join(shlex.quote(parte) for parte in partes)


def main_terminal_enxuto() -> None:
    print(f"Rodando: {comando_rodado()}", flush=True)
    try:
        with contextlib.redirect_stdout(io.StringIO()):
            main()
    except SystemExit as erro:
        codigo = erro.code if isinstance(erro.code, int) else 1
        if codigo:
            mensagem = erro.code if isinstance(erro.code, str) else f"código {codigo}"
            print(f"ERRO: {mensagem}", file=sys.stderr)
        raise SystemExit(codigo) from None
    except Exception as erro:
        print(f"ERRO: {erro}", file=sys.stderr)
        if os.environ.get("DETALHE_DEBUG"):
            traceback.print_exc(file=sys.stderr)
        raise SystemExit(1) from None
    print("Pronto.")


if __name__ == "__main__":
    main_terminal_enxuto()
