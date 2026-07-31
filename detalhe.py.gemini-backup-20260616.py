#!/usr/bin/env python3
"""
Gera uma escala de serviço diária mantendo a sequência fixa A, B, C.

Uso:
    python3 detalhe.py --mes 5
    python3 detalhe.py --mes 5 --pessoas entrada/pessoas.csv --ausencias entrada/ausencias.csv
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
import csv
import difflib
import re
import sys
import unicodedata
from dataclasses import dataclass, replace
from datetime import date
from fractions import Fraction
from pathlib import Path


FUNCOES = (
    ("AD", "Analista dia"),
    ("OD", "Operador dia"),
    ("AN", "Analista noite"),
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
    "analista_dia",
    "operador_dia",
    "analista_noite",
    "servico_dia_semana",
    "servico_fim_semana_feriado",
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
    "credito_dia_semana",
    "debito_dia_semana",
    "credito_fim_semana_feriado",
    "debito_fim_semana_feriado",
    "credito_a_compensar",
    "debito_teorico",
    "ausencias_no_mes",
    "observacao",
]

SALDO_ANUAL_CAMPOS = [
    "antiguidade",
    "graduacao",
    "nome",
    "grupo",
    "meses_considerados",
    "total_servicos_ano",
    "analista_dia",
    "operador_dia",
    "analista_noite",
    "servico_dia_semana",
    "servico_fim_semana_feriado",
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
    "analista_dia",
    "operador_dia",
    "analista_noite",
    "servico_dia_semana",
    "servico_fim_semana_feriado",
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
    caminho_plural = ENTRADAS_DIR / nome
    if caminho_plural.exists():
        return caminho_plural
    return ENTRADA_DIR / nome


def caminho_saida(nome: str) -> Path:
    return SAIDA_DIR / nome


def caminho_raiz(nome: str) -> Path:
    return BASE_DIR / nome


def nome_pessoas_alt(mes: int) -> str:
    return f"pessoas-ALT-{mes:02d}.csv"


def mes_pessoas_alt(caminho: Path) -> int | None:
    resultado = re.match(r"^pessoas-ALT-(\d{2})\.csv$", caminho.name, re.I)
    if not resultado:
        return None
    mes = int(resultado.group(1))
    return mes if 1 <= mes <= 12 else None


def listar_pessoas_alt() -> list[Path]:
    return sorted(
        caminho
        for diretorio in (ENTRADAS_DIR, ENTRADA_DIR)
        for caminho in diretorio.glob("pessoas-ALT-*.csv")
        if mes_pessoas_alt(caminho) is not None
    )


def localizar_pessoas_alt_mes(mes: int) -> Path | None:
    for diretorio in (ENTRADAS_DIR, ENTRADA_DIR):
        candidato = diretorio / nome_pessoas_alt(mes)
        if candidato.exists():
            return candidato
    return None


def localizar_pessoas_padrao(ano: int | None = None, mes: int | None = None) -> Path:
    if mes is not None:
        candidato = localizar_pessoas_alt_mes(mes)
        if candidato:
            return candidato

    candidatos = listar_pessoas_alt()
    if candidatos:
        return max(candidatos, key=lambda caminho: caminho.stat().st_mtime)
    return caminho_entrada("pessoas.csv")


def resolver_entrada(caminho: Path | None) -> Path | None:
    if caminho is None or caminho.is_absolute():
        return caminho
    if caminho.parent == Path("."):
        caminho_plural = ENTRADAS_DIR / caminho.name
        if caminho_plural.exists():
            return caminho_plural
        return ENTRADA_DIR / caminho.name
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
class SaldoAnterior:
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
    pessoas = carregar_pessoas(caminho, quantidade_grupos)
    ausencias, restricoes = carregar_ausencias(caminho_ausencias, pessoas, ano_padrao)
    return pessoas, ausencias, restricoes




def carregar_pessoas(caminho: Path, quantidade_grupos: int = 3) -> list[Pessoa]:
    pessoas: list[Pessoa] = []
    nomes: set[str] = set()
    grupos_validos = set(letras_grupos(quantidade_grupos))

    with caminho.open(newline="", encoding="utf-8-sig") as arquivo:
        leitor = csv.DictReader(arquivo, delimiter=";")
        validar_colunas_pessoas(leitor.fieldnames or [])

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
            if nome in nomes:
                raise ValueError(f"Linha {numero_linha}: nome duplicado em pessoas.csv: {nome}.")
            nomes.add(nome)
            pessoas.append(Pessoa(antiguidade, graduacao, nome, grupo))

    return sorted(pessoas, key=lambda pessoa: pessoa.antiguidade)


def carregar_ausencias(
    caminho: Path | None,
    pessoas: list[Pessoa],
    ano_padrao: int | None = None,
) -> tuple[list[Ausencia], list[RestricaoPeriodo]]:
    if caminho is None or not caminho.exists():
        return [], []

    ausencias: list[Ausencia] = []
    restricoes: list[RestricaoPeriodo] = []

    with caminho.open(newline="", encoding="utf-8-sig") as arquivo:
        leitor = csv.DictReader(arquivo, delimiter=";")
        colunas = leitor.fieldnames or []
        validar_colunas_ausencias(colunas)
        tem_coluna_ausencia = "ausencia" in colunas or "ausência" in colunas

        for numero_linha, linha in enumerate(leitor, start=2):
            nome_informado = texto_obrigatorio(linha.get("nome"), "nome", numero_linha)
            nome = resolver_nome_pessoa(nome_informado, pessoas)
            if not nome:
                sugestoes = sugestoes_nomes(nome_informado, pessoas)
                complemento = f" Você quis dizer: {', '.join(sugestoes)}?" if sugestoes else ""
                raise ValueError(
                    f"Linha {numero_linha}: {nome_informado} está em ausencias.csv, "
                    f"mas não está em pessoas.csv.{complemento}"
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
                else:
                    inicio_data = interpretar_data(inicio, ano_padrao)
                fim_data = interpretar_fim_periodo(fim, ano_padrao)
                validar_periodo(inicio_data, fim_data, numero_linha, nome)

            if ausencia_marcada:
                ausencias.append(Ausencia(nome, inicio_data, fim_data, motivo))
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




def validar_colunas_pessoas(colunas: list[str]) -> None:
    validar_separador_csv(colunas, "pessoas.csv")
    obrigatorias = {"antiguidade", "graduacao", "nome", "grupo"}
    faltando = obrigatorias - set(colunas)
    if faltando:
        raise ValueError(
            f"Colunas ausentes no CSV de pessoas: {', '.join(sorted(faltando))}"
        )


def validar_colunas_ausencias(colunas: list[str]) -> None:
    validar_separador_csv(colunas, "ausencias.csv")
    obrigatorias = {"graduacao", "nome", "motivo"}
    faltando = obrigatorias - set(colunas)
    if "ausencia_inicio" not in colunas and "inicio" not in colunas:
        faltando.add("ausencia_inicio")
    if "ausencia_fim" not in colunas and "fim" not in colunas:
        faltando.add("ausencia_fim")
    if faltando:
        raise ValueError(
            f"Colunas ausentes no CSV de ausências: {', '.join(sorted(faltando))}"
        )


def validar_separador_csv(colunas: list[str], nome_arquivo: str) -> None:
    if len(colunas) == 1 and "," in colunas[0] and ";" not in colunas[0]:
        raise ValueError(
            f"{nome_arquivo}: o arquivo parece estar separado por vírgula (,). "
            "Use ponto e vírgula (;) como separador."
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


def formatar_data_fim(fim: date) -> str:
    if fim == FIM_INDEFINIDO:
        return "indefinido"
    return fim.strftime("%d/%m/%Y")


def montar_grupos(pessoas: list[Pessoa], quantidade_grupos: int = 3) -> dict[str, list[Pessoa]]:
    """Monta os grupos pela coluna grupo da planilha de pessoas."""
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

        # Debito decorrente de ausência formal não vira prioridade automática.
        if ausencias or "ausência" in observacao or "impedimento" in observacao:
            debito = 0
            debito_dia_semana = 0
            debito_fim_semana_feriado = 0

        if not (credito_dia_semana or credito_fim_semana_feriado):
            credito_dia_semana = credito
        if not (debito_dia_semana or debito_fim_semana_feriado):
            debito_dia_semana = debito

        saldos[nome] = SaldoAnterior(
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


def calcular_saldo_por_grupo(
    pessoas: list[Pessoa],
    contagem: dict[str, dict[str, int]],
    quantidade_grupos: int = 3,
) -> list[dict[str, int | str]]:
    grupos = {
        grupo: {
            "grupo": grupo,
            "quantidade_pessoas": 0,
            "total_servicos": 0,
            "analista_dia": 0,
            "operador_dia": 0,
            "analista_noite": 0,
            "servico_dia_semana": 0,
            "servico_fim_semana_feriado": 0,
            "servicos_por_pessoa": "0.00",
        }
        for grupo in letras_grupos(quantidade_grupos)
    }

    for pessoa in pessoas:
        item = contagem[pessoa.nome]
        grupo = grupos[pessoa.grupo]
        grupo["quantidade_pessoas"] += 1
        grupo["total_servicos"] += item["total"]
        grupo["analista_dia"] += item["AD"]
        grupo["operador_dia"] += item["OD"]
        grupo["analista_noite"] += item["AN"]
        grupo["servico_dia_semana"] += item["dia_semana"]
        grupo["servico_fim_semana_feriado"] += item["fim_semana_feriado"]

    for grupo in grupos.values():
        quantidade = int(grupo["quantidade_pessoas"])
        total = int(grupo["total_servicos"])
        media = total / quantidade if quantidade else 0
        grupo["servicos_por_pessoa"] = f"{media:.2f}"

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
        return pessoa
    return None


def media_servicos_por_pessoa(grupo: dict[str, int | str]) -> Fraction:
    quantidade = int(grupo["quantidade_pessoas"])
    if quantidade <= 0:
        return Fraction(0, 1)
    return Fraction(int(grupo["total_servicos"]), quantidade)


def calcular_diferenca_grupos(
    grupos: list[dict[str, int | str]]
) -> tuple[str, str, Fraction] | None:
    if not grupos:
        return None

    ordenado = sorted(grupos, key=media_servicos_por_pessoa)
    menor = ordenado[0]
    maior = ordenado[-1]
    diferenca = media_servicos_por_pessoa(maior) - media_servicos_por_pessoa(menor)
    if diferenca > 1:
        return menor["grupo"], maior["grupo"], diferenca
    return None


def calcular_saldo_por_grupo_linhas(
    linhas_saldo: list[dict[str, str]],
    quantidade_grupos: int = 3,
) -> list[dict[str, int | str]]:
    grupos = {
        grupo: {
            "grupo": grupo,
            "quantidade_pessoas": 0,
            "total_servicos": 0,
            "servicos_por_pessoa": "0.00",
        }
        for grupo in letras_grupos(quantidade_grupos)
    }

    for numero_linha, linha in enumerate(linhas_saldo, start=2):
        grupo_nome = limpar(linha.get("grupo")).upper()
        if grupo_nome not in grupos:
            continue
        grupos[grupo_nome]["quantidade_pessoas"] += 1
        grupos[grupo_nome]["total_servicos"] += inteiro_opcional(
            linha.get("total_servicos"), numero_linha
        )

    for grupo in grupos.values():
        quantidade = int(grupo["quantidade_pessoas"])
        total = int(grupo["total_servicos"])
        media = total / quantidade if quantidade else 0
        grupo["servicos_por_pessoa"] = f"{media:.2f}"

    return [grupos[grupo] for grupo in letras_grupos(quantidade_grupos)]


def historico_movimentos_pessoas_alt() -> dict[str, int]:
    historico: dict[str, int] = {}
    for caminho in listar_pessoas_alt():
        for linha in ler_tabela(caminho):
            alteracao = limpar(linha.get("alteracao_grupo"))
            if not alteracao.startswith("Movido de "):
                continue
            nome = limpar(linha.get("nome"))
            if nome:
                historico[nome] = historico.get(nome, 0) + 1
    return historico


def grupos_atuais_por_pessoas_alt(caminho: Path | None) -> dict[str, str]:
    if caminho is None or not caminho.exists():
        return {}
    return {
        limpar(linha.get("nome")): limpar(linha.get("grupo")).upper()
        for linha in ler_tabela(caminho)
        if limpar(linha.get("nome"))
    }


def nomes_mais_antigos_por_grupo(
    pessoas: list[Pessoa], quantidade_grupos: int
) -> set[str]:
    protegidos: set[str] = set()
    grupos = montar_grupos(pessoas, quantidade_grupos)
    for integrantes in grupos.values():
        if integrantes:
            protegidos.add(min(integrantes, key=lambda pessoa: pessoa.antiguidade).nome)
    return protegidos


def escolher_pessoa_para_alt(
    pessoas: list[Pessoa],
    grupo_origem: str,
    historico_movimentos: dict[str, int],
    quantidade_grupos: int,
) -> Pessoa | None:
    integrantes = [pessoa for pessoa in pessoas if pessoa.grupo == grupo_origem]
    if len(integrantes) <= 3:
        return None

    protegidos = nomes_mais_antigos_por_grupo(pessoas, quantidade_grupos)
    candidatas = [pessoa for pessoa in integrantes if pessoa.nome not in protegidos]
    if not candidatas:
        return None

    menor_quantidade_movimentos = min(
        historico_movimentos.get(pessoa.nome, 0) for pessoa in candidatas
    )
    candidatas = [
        pessoa
        for pessoa in candidatas
        if historico_movimentos.get(pessoa.nome, 0) == menor_quantidade_movimentos
    ]
    return max(candidatas, key=lambda pessoa: pessoa.antiguidade)


def salvar_pessoas_alt(
    origem: Path,
    destino: Path,
    pessoa_movida: Pessoa | None,
    grupo_para: str | None,
    ano: int,
    mes: int,
    grupos_anteriores: dict[str, str] | None = None,
) -> None:
    linhas = ler_tabela(origem)
    if not linhas:
        raise ValueError(f"Nenhuma pessoa encontrada em {origem}.")

    campos = list(linhas[0].keys())
    for campo in ("grupo_original", "alteracao_grupo"):
        if campo not in campos:
            campos.append(campo)
    campo_alteracao = "alteracao_grupo"
    grupos_anteriores = grupos_anteriores or {}

    destino.parent.mkdir(exist_ok=True)
    with destino.open("w", newline="", encoding="utf-8-sig") as arquivo:
        escritor = csv.DictWriter(arquivo, fieldnames=campos, delimiter=";")
        escritor.writeheader()
        for linha in linhas:
            nome = limpar(linha.get("nome"))
            grupo_original = limpar(linha.get("grupo")).upper()
            linha["grupo_original"] = grupo_original
            linha["grupo"] = grupo_original
            linha[campo_alteracao] = ""

            grupo_anterior = grupos_anteriores.get(nome, grupo_original)
            if grupo_anterior and grupo_anterior != grupo_original:
                linha[campo_alteracao] = (
                    f"Retornou de {grupo_anterior} para o grupo original "
                    f"{grupo_original} antes do balanceamento de {mes:02d}/{ano}."
                )

            if pessoa_movida is not None and grupo_para and nome == pessoa_movida.nome:
                grupo_de = limpar(linha.get("grupo")).upper()
                linha["grupo"] = grupo_para
                linha[campo_alteracao] = (
                    f"Movido de {grupo_de} para {grupo_para} para balancear "
                    f"media de servicos a partir de {mes:02d}/{ano}."
                )
            escritor.writerow({campo: linha.get(campo, "") for campo in campos})


def preparar_pessoas_alt_por_saldo_anterior(
    pessoas_arquivo: Path,
    ano: int,
    mes: int,
    saldo_anterior: Path | None,
    quantidade_grupos: int,
) -> tuple[Path, dict[str, str] | None]:
    destino = pessoas_arquivo.parent / nome_pessoas_alt(mes)
    if pessoas_arquivo == destino or destino.exists():
        return destino, None

    pessoas_base = caminho_entrada("pessoas.csv")
    origem = pessoas_base if pessoas_base.exists() else pessoas_arquivo
    pessoas = carregar_pessoas(origem, quantidade_grupos)
    alts_anteriores = [
        caminho
        for caminho in listar_pessoas_alt()
        if mes_pessoas_alt(caminho) != mes
    ]
    alt_anterior = (
        max(alts_anteriores, key=lambda caminho: caminho.stat().st_mtime)
        if alts_anteriores
        else None
    )
    grupos_anteriores = grupos_atuais_por_pessoas_alt(alt_anterior)
    precisa_registrar_retorno = any(
        grupos_anteriores.get(pessoa.nome, pessoa.grupo) != pessoa.grupo
        for pessoa in pessoas
    )

    if saldo_anterior is None:
        if precisa_registrar_retorno:
            salvar_pessoas_alt(
                origem, destino, None, None, ano, mes, grupos_anteriores
            )
            return destino, {
                "nome": "",
                "grupo_de": "",
                "grupo_para": "",
                "diferenca_media": "0.00",
                "arquivo": str(destino),
                "tipo": "retorno",
            }
        return origem, None

    grupos_saldo = calcular_saldo_por_grupo_linhas(
        ler_tabela(saldo_anterior), quantidade_grupos
    )
    diferenca = calcular_diferenca_grupos(grupos_saldo)
    if diferenca is None:
        if precisa_registrar_retorno:
            salvar_pessoas_alt(
                origem, destino, None, None, ano, mes, grupos_anteriores
            )
            return destino, {
                "nome": "",
                "grupo_de": "",
                "grupo_para": "",
                "diferenca_media": "0.00",
                "arquivo": str(destino),
                "tipo": "retorno",
            }
        return origem, None

    grupo_menor_media, grupo_maior_media, diferenca_media = diferenca
    pessoa = escolher_pessoa_para_alt(
        pessoas,
        grupo_menor_media,
        historico_movimentos_pessoas_alt(),
        quantidade_grupos,
    )
    if pessoa is None:
        if precisa_registrar_retorno:
            salvar_pessoas_alt(
                origem, destino, None, None, ano, mes, grupos_anteriores
            )
            return destino, {
                "nome": "",
                "grupo_de": "",
                "grupo_para": "",
                "diferenca_media": f"{float(diferenca_media):.2f}",
                "arquivo": str(destino),
                "tipo": "retorno",
            }
        return origem, None

    salvar_pessoas_alt(
        origem,
        destino,
        pessoa,
        grupo_maior_media,
        ano,
        mes,
        grupos_anteriores,
    )
    return destino, {
        "nome": pessoa.nome,
        "grupo_de": grupo_menor_media,
        "grupo_para": grupo_maior_media,
        "diferenca_media": f"{float(diferenca_media):.2f}",
        "arquivo": str(destino),
        "tipo": "movimento",
    }


def salvar_grupos_saldo(
    linhas: list[dict[str, int | str]],
    caminho: Path,
) -> None:
    campos = [
        "ano",
        "mes",
        "grupo",
        "quantidade_pessoas",
        "total_servicos",
        "servicos_por_pessoa",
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
) -> None:
    existe = caminho.exists()
    with caminho.open("a", newline="", encoding="utf-8-sig") as arquivo:
        escritor = csv.DictWriter(
            arquivo,
            fieldnames=["ano", "mes", "nome", "grupo_de", "grupo_para"],
            delimiter=";",
        )
        if not existe:
            escritor.writeheader()
        for rotacao in rotacoes:
            escritor.writerow(rotacao)


def ajustar_grupos_depois_do_mes(
    pessoas: list[Pessoa],
    contagem: dict[str, dict[str, int]],
    nomes_movidos: set[str],
    ano: int,
    mes: int,
    quantidade_grupos: int = 3,
) -> tuple[list[Pessoa], list[dict[str, int | str]], list[dict[str, str]]]:
    grupos_saldo = calcular_saldo_por_grupo(pessoas, contagem, quantidade_grupos)
    diferenca = calcular_diferenca_grupos(grupos_saldo)
    rotacoes: list[dict[str, str]] = []

    if diferenca is not None:
        grupo_menor_media, grupo_maior_media, _ = diferenca
        pessoa = escolher_pessoa_para_mover(
            pessoas, grupo_menor_media, nomes_movidos
        )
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


def saldos_por_linhas(linhas: list[dict[str, str | int]]) -> dict[str, SaldoAnterior]:
    saldos: dict[str, SaldoAnterior] = {}
    for linha in linhas:
        nome = limpar(str(linha.get("nome", "")))
        if not nome:
            continue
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
        if ausencias or "ausência" in observacao or "impedimento" in observacao:
            debito = 0
            debito_dia_semana = 0
            debito_fim_semana_feriado = 0
        saldos[nome] = SaldoAnterior(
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


def resolver_arquivo_anterior(
    informado: Path | None, ano: int, mes: int, prefixo: str
) -> Path | None:
    if informado is not None:
        return resolver_entrada(informado)

    ano_anterior, mes_anterior = obter_mes_anterior(ano, mes)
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
) -> tuple[list[dict[str, str]], dict[str, dict[str, int]]]:
    grupos = montar_grupos(pessoas, quantidade_grupos)
    indice_antiguidade = {pessoa.nome: indice for indice, pessoa in enumerate(pessoas)}
    contagem = criar_contagem(pessoas)
    linhas = []
    ultimo_dia = calendar.monthrange(ano, mes)[1]
    sequencia_grupos = letras_grupos(quantidade_grupos)
    deslocamento = sequencia_grupos.index(grupo_inicial)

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
            ausencias,
            restricoes,
            contagem,
            saldos_anteriores,
            indice_antiguidade,
        )
        retem = escolher_retem_do_grupo(
            grupos[grupo],
            dia,
            categoria,
            ausencias,
            restricoes,
            contagem,
            saldos_anteriores,
            indice_antiguidade,
            escalados,
        )

        for codigo, _descricao in FUNCOES:
            nome = escalados[codigo].nome
            contagem[nome]["total"] += 1
            contagem[nome][codigo] += 1
            contagem[nome][categoria] += 1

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
    balancear_grupos: bool = False,
    nomes_movidos: set[str] | None = None,
) -> tuple[
    list[dict[str, str]],
    dict[tuple[int, int], list[dict[str, str | int]]],
    list[dict[str, int | str]],
    list[dict[str, str]],
]:
    linhas_periodo: list[dict[str, str]] = []
    saldos_por_mes: dict[tuple[int, int], list[dict[str, str | int]]] = {}
    grupos_saldo_por_mes: list[dict[str, int | str]] = []
    rotacoes: list[dict[str, str]] = []
    grupo_mes = grupo_inicial
    saldo_atual = saldos_anteriores
    nomes_movidos = nomes_movidos or set()

    for ano, mes in iterar_meses(inicio_ano, inicio_mes, fim_ano, fim_mes):
        while True:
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
            )
            saldo_mes = gerar_saldo(
                pessoas,
                ausencias,
                contagem_mes,
                saldo_atual,
                ano,
                mes,
            )

            grupos_saldo_mes = calcular_saldo_por_grupo(
                pessoas,
                contagem_mes,
                quantidade_grupos,
            )
            if not balancear_grupos:
                break

            pessoas_ajustadas, _, novas_rotacoes = ajustar_grupos_depois_do_mes(
                pessoas,
                contagem_mes,
                nomes_movidos,
                ano,
                mes,
                quantidade_grupos,
            )
            if not novas_rotacoes:
                break

            pessoas = pessoas_ajustadas
            rotacoes.extend(novas_rotacoes)
            # Regenera o mês com a nova composição de grupos.

        for item in grupos_saldo_mes:
            item["ano"] = ano
            item["mes"] = mes
        grupos_saldo_por_mes.extend(grupos_saldo_mes)

        linhas_periodo.extend(linhas_mes)
        saldos_por_mes[(ano, mes)] = saldo_mes
        saldo_atual = saldos_por_linhas(saldo_mes)
        grupo_mes = proximo_grupo_por_periodo(
            grupo_mes,
            calendar.monthrange(ano, mes)[1],
            quantidade_grupos,
        )

    return linhas_periodo, saldos_por_mes, grupos_saldo_por_mes, rotacoes


def criar_contagem(pessoas: list[Pessoa]) -> dict[str, dict[str, int]]:
    return {
        pessoa.nome: {
            "total": 0,
            "AD": 0,
            "OD": 0,
            "AN": 0,
            "dia_semana": 0,
            "fim_semana_feriado": 0,
        }
        for pessoa in pessoas
    }


def escolher_escalados_do_grupo(
    pessoas: list[Pessoa],
    dia: date,
    categoria: str,
    ausencias: list[Ausencia],
    restricoes: list[RestricaoPeriodo],
    contagem: dict[str, dict[str, int]],
    saldos_anteriores: dict[str, SaldoAnterior],
    indice_antiguidade: dict[str, int],
) -> dict[str, Pessoa]:
    restricoes_dia = restricoes_ativas_no_dia(restricoes, dia)
    disponiveis = [
        pessoa
        for pessoa in pessoas
        if not motivo_ausencia(pessoa.nome, dia, ausencias)
        and permite_categoria(pessoa, categoria, restricoes_dia.get(pessoa.nome))
    ]

    if len(disponiveis) < 3:
        raise ValueError(
            f"Não há 3 pessoas disponíveis em {dia.strftime('%d/%m/%Y')}."
        )

    escalados: dict[str, Pessoa] = {}
    for indice, codigo_funcao in enumerate(ORDEM_ESCOLHA_FUNCOES):
        funcoes_restantes = ORDEM_ESCOLHA_FUNCOES[indice + 1 :]
        escalados[codigo_funcao] = escolher_pessoa_para_funcao(
            codigo_funcao,
            funcoes_restantes,
            disponiveis,
            escalados,
            dia,
            categoria,
            contagem,
            saldos_anteriores,
            indice_antiguidade,
            restricoes_dia,
        )

    return escalados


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
    candidatos: list[tuple[tuple[int, ...], Pessoa]] = []

    for pessoa in disponiveis:
        if pessoa in escalados_parciais.values():
            continue
        if not permite_funcao(
            pessoa, codigo_funcao, restricoes_dia.get(pessoa.nome)
        ):
            continue

        tentativa = {**escalados_parciais, codigo_funcao: pessoa}
        if not permite_fechamento(
            tentativa,
            funcoes_restantes,
            disponiveis,
            restricoes_dia,
        ):
            continue

        candidatos.append(
            (
                pontuar_pessoa_funcao(
                    pessoa,
                    codigo_funcao,
                    categoria,
                    contagem,
                    saldos_anteriores,
                    indice_antiguidade,
                ),
                pessoa,
            )
        )

    if not candidatos:
        raise ValueError(
            f"O grupo do dia {dia.strftime('%d/%m/%Y')} não possui pessoa válida "
            f"para {codigo_funcao} considerando as escolhas anteriores."
        )

    return min(candidatos, key=lambda item: item[0])[1]


def permite_fechamento(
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
        if permite_fechamento(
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
        contagem[pessoa.nome][codigo_funcao],
        total_ajustado(pessoa.nome, categoria, contagem, saldos_anteriores) + 1,
        total_ajustado_geral(pessoa.nome, contagem, saldos_anteriores) + 1,
        contagem[pessoa.nome]["total"] + 1,
        # Em empate, preserva os mais antigos: quem aparece depois na lista
        # recebe prioridade para ser escalado.
        -indice_antiguidade[pessoa.nome],
    )


def escolher_retem_do_grupo(
    pessoas: list[Pessoa],
    dia: date,
    categoria: str,
    ausencias: list[Ausencia],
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
        and not motivo_ausencia(pessoa.nome, dia, ausencias)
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

    candidatos: list[tuple[tuple[int, ...], Pessoa]] = []
    for pessoa in candidatos_base:
        candidatos.append(
            (
                (
                    0 if pessoa in universais else 1,
                    total_ajustado_geral(
                        pessoa.nome, contagem, saldos_anteriores
                    ) + 1,
                    total_ajustado(
                        pessoa.nome, categoria, contagem, saldos_anteriores
                    ) + 1,
                    contagem[pessoa.nome]["total"] + 1,
                    -indice_antiguidade[pessoa.nome],
                ),
                pessoa,
            )
        )

    return min(candidatos, key=lambda item: item[0])[1]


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

    with caminho.open(newline="", encoding="utf-8-sig") as arquivo:
        amostra = arquivo.read(4096)
        arquivo.seek(0)
        delimitador = ";" if amostra.count(";") > amostra.count(",") else ","
        leitor = csv.DictReader(arquivo, delimiter=delimitador)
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
    return str(valor).replace("\r", " ").replace("\n", " ").strip()


def ler_linhas_csv_auto(caminho: Path) -> list[list[str]]:
    with caminho.open(newline="", encoding="utf-8-sig") as arquivo:
        amostra = arquivo.read(4096)
        arquivo.seek(0)
        delimitador = ";" if amostra.count(";") > amostra.count(",") else ","
        return list(csv.reader(arquivo, delimiter=delimitador))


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
                contagem[nome]["total"] += 1
                contagem[nome][categoria] += 1
                if marca == "N":
                    contagem[nome]["AN"] += 1
                else:
                    contagem[nome]["AD"] += 1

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
            contagem[nome]["total"] += 1
            contagem[nome][codigo] += 1
            contagem[nome][categoria] += 1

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
) -> dict[str, dict[str, int]]:
    if caminho.suffix.lower() == ".csv":
        return importar_detalhe_csv(caminho, pessoas, feriados)
    raise ValueError(
        f"Formato de detalhe anterior não suportado: {caminho.suffix}"
    )


def importar_detalhe_csv(
    caminho: Path,
    pessoas: list[Pessoa],
    feriados: dict[date, str],
) -> dict[str, dict[str, int]]:
    contagem = criar_contagem(pessoas)
    nomes_validos = {pessoa.nome for pessoa in pessoas}

    for numero_linha, linha in enumerate(ler_tabela(caminho), start=2):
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

        for codigo, nome in ("AD", nome_analista_dia), ("OD", nome_operador_dia), ("AN", nome_analista_noite):
            if not nome:
                continue
            if nome not in nomes_validos:
                raise ValueError(
                    f"Linha {numero_linha}: militar não encontrado na base: {nome}."
                )
            contagem[nome]["total"] += 1
            contagem[nome][codigo] += 1
            contagem[nome][categoria] += 1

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
            return resolver_nome_pessoa(nome, pessoas) or ""

    return resolver_nome_por_texto_normalizado(normalizado, pessoas) or ""


def resolver_nome_pessoa(nome: str, pessoas: list[Pessoa]) -> str | None:
    nome_limpo = limpar(nome)
    if not nome_limpo:
        return None

    por_nome = {pessoa.nome: pessoa.nome for pessoa in pessoas}
    if nome_limpo in por_nome:
        return por_nome[nome_limpo]

    por_normalizado: dict[str, list[str]] = {}
    for pessoa in pessoas:
        por_normalizado.setdefault(normalizar_nome(pessoa.nome), []).append(pessoa.nome)

    normalizado = normalizar_nome(nome_limpo)
    nomes = por_normalizado.get(normalizado, [])
    if len(nomes) == 1:
        return nomes[0]

    sugestoes = difflib.get_close_matches(normalizado, por_normalizado.keys(), n=2, cutoff=0.82)
    if len(sugestoes) == 1 and len(por_normalizado[sugestoes[0]]) == 1:
        return por_normalizado[sugestoes[0]][0]

    proximos = [
        chave
        for chave in por_normalizado
        if nome_parece_erro_digitacao(normalizado, chave)
    ]
    if len(proximos) == 1 and len(por_normalizado[proximos[0]]) == 1:
        return por_normalizado[proximos[0]][0]
    return ""


def resolver_nome_por_texto_normalizado(
    normalizado: str, pessoas: list[Pessoa]
) -> str | None:
    pontuadas: list[tuple[float, str]] = []
    for pessoa in pessoas:
        nome = normalizar_nome(pessoa.nome)
        trecho_final = normalizado[-len(nome):] if len(normalizado) >= len(nome) else normalizado
        pontuacao = max(
            difflib.SequenceMatcher(None, normalizado, nome).ratio(),
            difflib.SequenceMatcher(None, trecho_final, nome).ratio(),
        )
        if pontuacao >= 0.82:
            pontuadas.append((pontuacao, pessoa.nome))

    if not pontuadas:
        proximas = [
            pessoa.nome
            for pessoa in pessoas
            if nome_parece_erro_digitacao(
                normalizado[-len(normalizar_nome(pessoa.nome)):],
                normalizar_nome(pessoa.nome),
            )
        ]
        return proximas[0] if len(proximas) == 1 else None
    pontuadas.sort(reverse=True)
    if len(pontuadas) == 1 or pontuadas[0][0] - pontuadas[1][0] >= 0.08:
        return pontuadas[0][1]
    return None


def nome_parece_erro_digitacao(informado: str, oficial: str) -> bool:
    if len(oficial) < 5:
        return distancia_edicao(informado, oficial) <= 1
    limite = max(1, len(oficial) // 3)
    return distancia_edicao(informado, oficial) <= limite


def distancia_edicao(a: str, b: str) -> int:
    anterior = list(range(len(b) + 1))
    for indice_a, caractere_a in enumerate(a, start=1):
        atual = [indice_a]
        for indice_b, caractere_b in enumerate(b, start=1):
            custo = 0 if caractere_a == caractere_b else 1
            atual.append(
                min(
                    atual[indice_b - 1] + 1,
                    anterior[indice_b] + 1,
                    anterior[indice_b - 1] + custo,
                )
            )
        anterior = atual
    return anterior[-1]


def sugestoes_nomes(nome: str, pessoas: list[Pessoa]) -> list[str]:
    por_normalizado = {normalizar_nome(pessoa.nome): pessoa.nome for pessoa in pessoas}
    sugestoes = difflib.get_close_matches(
        normalizar_nome(nome),
        por_normalizado.keys(),
        n=3,
        cutoff=0.65,
    )
    return [por_normalizado[sugestao] for sugestao in sugestoes]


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
) -> list[dict[str, str | int]]:
    inicio_mes = date(ano, mes, 1)
    fim_mes = date(ano, mes, calendar.monthrange(ano, mes)[1])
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
    linhas = []

    for pessoa in pessoas:
        item = contagem[pessoa.nome]
        saldo_anterior = saldos_anteriores.get(pessoa.nome, SaldoAnterior())
        total_dia_semana = item["dia_semana"] + saldo_anterior.ajuste("dia_semana")
        total_fim_semana_feriado = item["fim_semana_feriado"] + saldo_anterior.ajuste(
            "fim_semana_feriado"
        )
        total_compensado = total_dia_semana + total_fim_semana_feriado
        motivos = motivos_no_periodo(pessoa.nome, ausencias, inicio_mes, fim_mes)
        saldo_dia_semana = total_dia_semana - referencia_dia_semana
        saldo_fim_semana_feriado = (
            total_fim_semana_feriado - referencia_fim_semana_feriado
        )
        credito_dia_semana = max(saldo_dia_semana, 0)
        debito_dia_semana = max(-saldo_dia_semana, 0)
        credito_fim_semana_feriado = max(saldo_fim_semana_feriado, 0)
        debito_fim_semana_feriado = max(-saldo_fim_semana_feriado, 0)
        credito = credito_dia_semana + credito_fim_semana_feriado
        debito = debito_dia_semana + debito_fim_semana_feriado
        observacao = ""

        if motivos and debito:
            observacao = "diferença por ausência/impedimento registrado"
        elif motivos:
            observacao = "teve ausência/impedimento registrado"

        linhas.append(
            {
                "antiguidade": pessoa.antiguidade,
                "graduacao": pessoa.graduacao,
                "nome": pessoa.nome,
                "grupo": pessoa.grupo,
                "total_servicos": item["total"],
                "analista_dia": item["AD"],
                "operador_dia": item["OD"],
                "analista_noite": item["AN"],
                "servico_dia_semana": item["dia_semana"],
                "servico_fim_semana_feriado": item["fim_semana_feriado"],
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
                "credito_dia_semana": credito_dia_semana,
                "debito_dia_semana": debito_dia_semana,
                "credito_fim_semana_feriado": credito_fim_semana_feriado,
                "debito_fim_semana_feriado": debito_fim_semana_feriado,
                "credito_a_compensar": credito,
                "debito_teorico": debito,
                "ausencias_no_mes": " | ".join(motivos),
                "observacao": observacao,
            }
        )

    return linhas


def consolidar_saldos_bimestre(
    caminhos: list[Path], pessoas: list[Pessoa]
) -> list[dict[str, str | int]]:
    acumulado = criar_contagem(pessoas)
    ausencias_por_nome: dict[str, set[str]] = {pessoa.nome: set() for pessoa in pessoas}

    for caminho in caminhos:
        for numero_linha, linha in enumerate(ler_tabela(caminho), start=2):
            nome = limpar(linha.get("nome"))
            if nome not in acumulado:
                continue
            acumulado[nome]["total"] += inteiro_opcional(
                linha.get("total_servicos"), numero_linha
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
    linhas = []

    for pessoa in pessoas:
        item = acumulado[pessoa.nome]
        saldo_dia_semana = item["dia_semana"] - referencia_dia_semana
        saldo_fim_semana_feriado = (
            item["fim_semana_feriado"] - referencia_fim_semana_feriado
        )
        credito_dia_semana = max(saldo_dia_semana, 0)
        debito_dia_semana = max(-saldo_dia_semana, 0)
        credito_fim_semana_feriado = max(saldo_fim_semana_feriado, 0)
        debito_fim_semana_feriado = max(-saldo_fim_semana_feriado, 0)
        credito = credito_dia_semana + credito_fim_semana_feriado
        debito = debito_dia_semana + debito_fim_semana_feriado
        ausencias = " | ".join(sorted(ausencias_por_nome[pessoa.nome]))
        observacao = ""
        if ausencias and debito:
            observacao = "diferença por ausência/impedimento registrado"
        elif ausencias:
            observacao = "teve ausência/impedimento registrado"

        linhas.append(
            {
                "antiguidade": pessoa.antiguidade,
                "graduacao": pessoa.graduacao,
                "nome": pessoa.nome,
                "grupo": pessoa.grupo,
                "total_servicos": item["total"],
                "analista_dia": item["AD"],
                "operador_dia": item["OD"],
                "analista_noite": item["AN"],
                "servico_dia_semana": item["dia_semana"],
                "servico_fim_semana_feriado": item["fim_semana_feriado"],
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
                "credito_dia_semana": credito_dia_semana,
                "debito_dia_semana": debito_dia_semana,
                "credito_fim_semana_feriado": credito_fim_semana_feriado,
                "debito_fim_semana_feriado": debito_fim_semana_feriado,
                "credito_a_compensar": credito,
                "debito_teorico": debito,
                "ausencias_no_mes": ausencias,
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
            contagem[nome]["total"] += 1
            contagem[nome][codigo] += 1
            contagem[nome][categoria] += 1

    fontes: list[tuple[str, str, list[dict[str, object]]]] = []
    for ano, mes in sorted(contagens_por_mes):
        contagem = contagens_por_mes[(ano, mes)]
        inicio_mes = max(inicio, date(ano, mes, 1))
        fim_mes = min(fim, date(ano, mes, calendar.monthrange(ano, mes)[1]))
        linhas_saldo: list[dict[str, object]] = []
        for pessoa in pessoas:
            item = contagem[pessoa.nome]
            linhas_saldo.append(
                {
                    "nome": pessoa.nome,
                    "total_servicos": item["total"],
                    "analista_dia": item["AD"],
                    "operador_dia": item["OD"],
                    "analista_noite": item["AN"],
                    "servico_dia_semana": item["dia_semana"],
                    "servico_fim_semana_feriado": item["fim_semana_feriado"],
                    "ausencias_no_mes": " | ".join(
                        motivos_no_periodo(pessoa.nome, ausencias, inicio_mes, fim_mes)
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


def ano_mes_por_nome_arquivo_detalhe(caminho: Path) -> tuple[int, int] | None:
    resultado = re.match(
        r"^detalhe_(\d{4})_(\d{2})\.csv$",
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


def prioridade_arquivo_detalhe(caminho: Path) -> int:
    return 0 if caminho.parent == BASE_DIR else 1


def localizar_detalhes_padrao() -> list[Path]:
    detalhes_por_mes: dict[tuple[int, int], Path] = {}
    for diretorio in (BASE_DIR, SAIDA_DIR):
        if not diretorio.exists():
            continue
        for caminho in diretorio.iterdir():
            ano_mes = ano_mes_por_nome_arquivo_detalhe(caminho)
            if ano_mes is None:
                continue
            if ano_mes not in detalhes_por_mes or prioridade_arquivo_detalhe(
                caminho
            ) < prioridade_arquivo_detalhe(detalhes_por_mes[ano_mes]):
                detalhes_por_mes[ano_mes] = caminho
    return [detalhes_por_mes[ano_mes] for ano_mes in sorted(detalhes_por_mes)]


def consolidar_saldo_detalhes_arquivos(
    caminhos: list[Path],
    pessoas: list[Pessoa],
    ausencias: list[Ausencia],
    feriados: dict[date, str],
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

        for numero_linha, linha in enumerate(ler_tabela(caminho), start=2):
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
                contagem[nome]["total"] += 1
                contagem[nome][codigo] += 1
                contagem[nome][categoria] += 1

        linhas_saldo: list[dict[str, object]] = []
        for pessoa in pessoas:
            item = contagem[pessoa.nome]
            linhas_saldo.append(
                {
                    "nome": pessoa.nome,
                    "total_servicos": item["total"],
                    "analista_dia": item["AD"],
                    "operador_dia": item["OD"],
                    "analista_noite": item["AN"],
                    "servico_dia_semana": item["dia_semana"],
                    "servico_fim_semana_feriado": item["fim_semana_feriado"],
                    "ausencias_no_mes": " | ".join(
                        motivos_no_periodo(pessoa.nome, ausencias, inicio_mes, fim_mes)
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
    arquivos_origem = ", ".join(arquivo for _mes, arquivo, _linhas in fontes)

    for mes_origem, _arquivo_origem, linhas_fonte in fontes:
        for linha in linhas_fonte:
            nome = limpar_valor(linha.get("nome"))
            if nome not in acumulado:
                continue
            acumulado[nome]["total"] += inteiro_linha(linha, "total_servicos")
            acumulado[nome]["AD"] += inteiro_linha(linha, "analista_dia")
            acumulado[nome]["OD"] += inteiro_linha(linha, "operador_dia")
            acumulado[nome]["AN"] += inteiro_linha(linha, "analista_noite")
            acumulado[nome]["dia_semana"] += inteiro_linha(
                linha, "servico_dia_semana"
            )
            acumulado[nome]["fim_semana_feriado"] += inteiro_linha(
                linha, "servico_fim_semana_feriado"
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

    linhas = []
    for pessoa in pessoas:
        item = acumulado[pessoa.nome]
        saldo_dia_semana = item["dia_semana"] - referencia_dia_semana
        saldo_fim_semana_feriado = (
            item["fim_semana_feriado"] - referencia_fim_semana_feriado
        )
        credito_dia_semana = max(saldo_dia_semana, 0)
        credito_fim_semana_feriado = max(saldo_fim_semana_feriado, 0)
        debito_dia_semana = max(-saldo_dia_semana, 0)
        debito_fim_semana_feriado = max(-saldo_fim_semana_feriado, 0)
        tem_ausencia = bool(ausencias_por_nome[pessoa.nome])

        debito_compensavel_dia_semana = 0 if tem_ausencia else debito_dia_semana
        debito_compensavel_fim_semana_feriado = (
            0 if tem_ausencia else debito_fim_semana_feriado
        )
        debito_nao_compensavel_dia_semana = debito_dia_semana if tem_ausencia else 0
        debito_nao_compensavel_fim_semana_feriado = (
            debito_fim_semana_feriado if tem_ausencia else 0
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
            if tem_ausencia and debito_nao_compensavel_total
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
                "analista_dia": item["AD"],
                "operador_dia": item["OD"],
                "analista_noite": item["AN"],
                "servico_dia_semana": item["dia_semana"],
                "servico_fim_semana_feriado": item["fim_semana_feriado"],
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
                "analista_dia": linha.get("analista_dia", ""),
                "operador_dia": linha.get("operador_dia", ""),
                "analista_noite": linha.get("analista_noite", ""),
                "servico_dia_semana": linha.get("servico_dia_semana", ""),
                "servico_fim_semana_feriado": linha.get(
                    "servico_fim_semana_feriado", ""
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


def salvar_detalhe_pdf(
    linhas: list[dict[str, str]],
    saida_pdf: Path,
    ano: int,
    mes: int,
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
    pdf.setTitle(f"Detalhe de Serviço Mensal - {MESES[mes]}/{ano}")
    pdf.setFont("Helvetica-Bold", 12)
    pdf.drawCentredString(
        largura_pagina / 2,
        topo - 12,
        f"DETALHE DE SERVIÇO MENSAL - {MESES[mes]}/{ano}",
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
    parser.add_argument("--pessoas", type=Path)
    parser.add_argument("--ausencias", type=Path, default=caminho_entrada("ausencias.csv"))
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
            "detalhe_AAAA_MM.csv encontrados na pasta."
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
            "Opção mantida por compatibilidade. O balanceamento de pessoal "
            "agora é automático pelo saldo do mês anterior e gera "
            "pessoas-ALT-MM.csv."
        ),
    )
    parser.add_argument(
        "--rotacao-csv",
        type=Path,
        help=(
            "Opção antiga mantida por compatibilidade; rotações agora são "
            "registradas no pessoas-ALT-MM.csv."
        ),
    )
    parser.add_argument("--quantidade-grupos", type=int, default=3)
    parser.add_argument("--saida", type=Path)
    parser.add_argument("--saida-saldo", type=Path)
    parser.add_argument("periodo", nargs="*", help=argparse.SUPPRESS)
    args = parser.parse_args(expandir_atalhos_periodo(sys.argv[1:]))
    balancear_grupos_compat = args.balancear_grupos
    args.balancear_grupos = False
    if balancear_grupos_compat:
        print(
            "Aviso: --balancear-grupos foi mantido apenas por compatibilidade; "
            "o balanceamento agora é automático por pessoas-ALT-MM.csv."
        )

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

    pessoas_informado = args.pessoas is not None
    pessoas_arquivo = resolver_entrada(args.pessoas) if pessoas_informado else localizar_pessoas_padrao(args.ano, args.mes)
    ausencias_arquivo = resolver_entrada(args.ausencias)
    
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

    deve_balancear_pessoas_padrao = bool(
        args.mes is not None
        and not pessoas_informado
        
        and not detalhe_periodo
        and not args.saldo_anual
        and not args.saldo_acumulado
        and not saldo_acumulado_periodo
        and not saldo_bimestre
        and not saldo_por_escala
        and not importar_legado
        and not converter_legado
        and not args.sem_compensacao
    )
    if deve_balancear_pessoas_padrao:
        saldo_base_balanceamento = resolver_arquivo_anterior(
            args.saldo_anterior, args.ano, args.mes, "saldo"
        )
        pessoas_arquivo, ajuste_pessoas = preparar_pessoas_alt_por_saldo_anterior(
            pessoas_arquivo,
            args.ano,
            args.mes,
            saldo_base_balanceamento,
            args.quantidade_grupos,
        )
        if ajuste_pessoas:
            if ajuste_pessoas.get("tipo") == "movimento":
                print(
                    "Base de pessoal ajustada por saldo anterior: "
                    f"{ajuste_pessoas['nome']} "
                    f"{ajuste_pessoas['grupo_de']}->{ajuste_pessoas['grupo_para']} "
                    f"(diferença média {ajuste_pessoas['diferenca_media']})."
                )
            else:
                print(
                    "Base de pessoal mensal gerada com retorno aos grupos "
                    "originais antes do novo balanceamento."
                )
            print(f"Arquivo de pessoal gerado: {ajuste_pessoas['arquivo']}")

    pessoas, ausencias, restricoes = carregar_dados(
        pessoas_arquivo,
        args.quantidade_grupos,
        ausencias_arquivo,
        ano_padrao=args.ano,
    )
    feriados = carregar_feriados(feriados_arquivo)

    if args.saldo_acumulado:
        caminhos = localizar_detalhes_padrao()
        if not caminhos:
            raise SystemExit(
                "Nenhum detalhe no padrão detalhe_AAAA_MM.csv encontrado em "
                f"{BASE_DIR} ou {SAIDA_DIR}."
            )
        saldo_acumulado, servicos_ignorados = consolidar_saldo_detalhes_arquivos(
            caminhos,
            pessoas,
            ausencias,
            feriados,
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
                )
                saldo_anterior_linhas = gerar_saldo(
                    pessoas,
                    ausencias,
                    contagem_anterior,
                    saldos_base_detalhe,
                    ano_anterior,
                    mes_anterior,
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

        grupo_inicial = args.grupo_inicial or (
            proximo_grupo_por_arquivo_anterior(
                detalhe_anterior_periodo, args.quantidade_grupos
            )
            if detalhe_anterior_periodo
            else "A"
        )
        rotacao_csv = args.rotacao_csv or caminho_saida("rotacao.csv")
        rotacoes_anteriores: list[dict[str, str]] = []
        nomes_movidos: set[str] = set()
        if args.balancear_grupos:
            rotacoes_anteriores = carregar_rotacoes(rotacao_csv)
            nomes_movidos = {rotacao["nome"] for rotacao in rotacoes_anteriores}
            pessoas = aplicar_rotacoes_a_pessoas(pessoas, rotacoes_anteriores)

        (
            linhas_periodo_completo,
            _saldos_por_mes,
            grupos_saldo_por_mes,
            rotacoes_por_mes,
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
            args.balancear_grupos,
            nomes_movidos,
        )
        linhas_periodo = filtrar_linhas_periodo(
            linhas_periodo_completo,
            inicio_data,
            fim_data,
        )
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

        if args.balancear_grupos:
            nome_grupo_saldo = f"grupos_saldo_{periodo_nome}.csv"
            saida_grupo_saldo_csv = caminho_saida(nome_grupo_saldo)
            salvar_grupos_saldo(grupos_saldo_por_mes, saida_grupo_saldo_csv)
            print(f"Saldo por grupo gerado em: {saida_grupo_saldo_csv}")
            if rotacoes_por_mes:
                salvar_rotacao(rotacoes_por_mes, rotacao_csv)
                print(f"Rotações registradas em: {rotacao_csv}")

        saldo_acumulado = consolidar_saldo_detalhe_periodo(
            linhas_periodo,
            pessoas,
            ausencias,
            inicio_data,
            fim_data,
            feriados,
        )
        salvar_detalhe_csv(linhas_periodo, saida_periodo_csv)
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
        saldo = gerar_saldo(pessoas, ausencias, contagem, {}, args.ano, args.mes)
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
        )
        saldo_anterior_linhas = gerar_saldo(
            pessoas,
            ausencias,
            contagem_anterior,
            {},
            ano_anterior,
            mes_anterior,
        )
        saldos_anteriores = saldos_por_linhas(saldo_anterior_linhas)
        grupo_inicial = args.grupo_inicial or proximo_grupo_por_arquivo_anterior(
            detalhe_anterior, args.quantidade_grupos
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
        )
        saldo = gerar_saldo(
            pessoas, ausencias, contagem, saldos_anteriores, args.ano, args.mes
        )
        saida_saldo_detalhe = caminho_saida(
            f"saldo_{ano_anterior}_{mes_anterior:02d}_detalhe.csv"
        )
        salvar_saldo(saldo_anterior_linhas, saida_saldo_detalhe)
        salvar_saldo(saldo, saida_saldo_csv)
        if args.saida:
            salvar_escala(linhas, saida)
        salvar_detalhe_csv(linhas, saida_detalhe_csv)
        print(f"Detalhe CSV gerado em: {saida_detalhe_csv}")
        if saida_detalhe_pdf:
            salvar_detalhe_pdf(
                linhas,
                saida_detalhe_pdf,
                args.ano,
                args.mes,
            )
            print(f"PDF do detalhe gerado em: {saida_detalhe_pdf}")
        print(f"Detalhe anterior considerado: {detalhe_anterior}")
        print("Contagem do detalhe anterior: somente o primeiro nome de cada célula.")
        print(f"Grupo inicial do mês: {grupo_inicial}")
        if args.saida:
            print(f"Escala intermediária gerada em: {saida}")
        print(f"Saldo anterior gerado em: {saida_saldo_detalhe}")
        print(f"Saldo gerado em: {saida_saldo_csv}")
        imprimir_resumo(pessoas, contagem)
        return

    if importar_legado:
        contagem = importar_escala_legada(
            importar_legado, pessoas, args.ano, args.mes, feriados
        )
        saldo = gerar_saldo(pessoas, ausencias, contagem, {}, args.ano, args.mes)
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
    rotacoes_anteriores: list[dict[str, str]] = []
    nomes_movidos: set[str] = set()
    if args.balancear_grupos:
        rotacoes_anteriores = carregar_rotacoes(rotacao_csv)
        nomes_movidos = {rotacao["nome"] for rotacao in rotacoes_anteriores}
        pessoas = aplicar_rotacoes_a_pessoas(pessoas, rotacoes_anteriores)

    grupo_inicial = args.grupo_inicial or (
        proximo_grupo_por_escala_anterior(escala_anterior, args.quantidade_grupos)
        if escala_anterior
        else "A"
    )
    rotacoes_mes: list[dict[str, str]] = []
    while True:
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
        )
        saldo = gerar_saldo(
            pessoas, ausencias, contagem, saldos_anteriores, args.ano, args.mes
        )
        if not args.balancear_grupos:
            break
        pessoas_ajustadas, _, novas_rotacoes = ajustar_grupos_depois_do_mes(
            pessoas,
            contagem,
            nomes_movidos,
            args.ano,
            args.mes,
        args.quantidade_grupos,
        )
        if not novas_rotacoes:
            break
        pessoas = pessoas_ajustadas
        rotacoes_mes.extend(novas_rotacoes)
        # Regenera o mês com a nova composição de grupos.

    if args.saida:
        salvar_escala(linhas, saida)
    salvar_saldo(saldo, saida_saldo_csv)

    if args.balancear_grupos:
        grupos_saldo_mes = calcular_saldo_por_grupo(
            pessoas,
            contagem,
        args.quantidade_grupos,
        )
        for item in grupos_saldo_mes:
            item["ano"] = args.ano
            item["mes"] = args.mes
        nome_grupo_saldo = f"grupos_saldo_{args.ano}_{args.mes:02d}.csv"
        saida_grupo_saldo_csv = caminho_saida(nome_grupo_saldo)
        salvar_grupos_saldo(grupos_saldo_mes, saida_grupo_saldo_csv)
        print(f"Saldo por grupo gerado em: {saida_grupo_saldo_csv}")
        if rotacoes_mes:
            salvar_rotacao(rotacoes_mes, rotacao_csv)
            print(f"Rotações registradas em: {rotacao_csv}")

    salvar_detalhe_csv(linhas, saida_detalhe_csv)
    print(f"Detalhe CSV gerado em: {saida_detalhe_csv}")
    if saida_detalhe_pdf:
        salvar_detalhe_pdf(
            linhas,
            saida_detalhe_pdf,
            args.ano,
            args.mes,
        )
        print(f"PDF do detalhe gerado em: {saida_detalhe_pdf}")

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
    print(f"Saldo gerado em: {saida_saldo_csv}")
    imprimir_resumo(pessoas, contagem)


if __name__ == "__main__":
    try:
        main()
    except ValueError as erro:
        print(f"Erro nos dados: {erro}", file=sys.stderr)
        raise SystemExit(1) from None
