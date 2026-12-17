#!/usr/bin/env python3
"""
Aplica trocas manuais nos arquivos detalhe_YYYY_MM.csv.

Uso comum:
    python3 trocas.py

Por padrão, o script lê entrada/trocas.csv e procura arquivos
detalhe_YYYY_MM.csv ou detalhes_YYYY_MM.csv na pasta do projeto. Quando uma
troca altera o detalhe, gera uma nova versão detalhe_YYYY_MM_ALT-X.csv. Se o
resultado ficar igual à última ALT existente, não cria uma nova versão.
"""

from __future__ import annotations

import argparse
import csv
import io
import re
import sys
import unicodedata
from dataclasses import dataclass
from datetime import date
from pathlib import Path

import detalhe as escala


BASE_DIR = Path(__file__).resolve().parent
ENTRADA_DIR = BASE_DIR / "entrada"
TROCAS_PADRAO = ENTRADA_DIR / "trocas.csv"
GRUPO_PADRAO = ENTRADA_DIR / "grupo_fixo.csv"

PADRAO_DETALHE = re.compile(r"^detalhes?_(\d{4})_(\d{2})$", re.IGNORECASE)
PADRAO_ALT = re.compile(r"^(?P<base>.+)_ALT-?0*(?P<num>\d+)$", re.IGNORECASE)

CABECALHOS_DATA = {"data"}
CABECALHOS_IGNORADOS = {
    "data",
    "d_semana",
    "dia_semana",
    "grupo",
    "tipo_dia",
    "feriado",
    "observacoes",
    "observacao",
}
CABECALHOS_SERVICO = {
    "analista_dia",
    "analista_noite",
    "operador",
    "operador_dia",
    "retem",
    "supervisor",
    "auxiliar",
    "digitador",
}


@dataclass(frozen=True)
class Pessoa:
    graduacao: str
    nome: str
    grupo: str = ""


@dataclass(frozen=True)
class Troca:
    nome_de: str
    dia_de: str
    nome_por: str
    dia_por: str = ""


@dataclass(frozen=True)
class ArquivoDetalhe:
    caminho: Path
    ano: int
    mes: int


@dataclass(frozen=True)
class ResultadoArquivo:
    origem: Path
    destino: Path | None
    alteracoes: int
    mensagem: str


@dataclass(frozen=True)
class Ocorrencia:
    indice_coluna: int
    indice_linha_celula: int
    coluna: str
    texto: str


def normalizar(texto: object | None) -> str:
    valor = str(texto or "").strip()
    valor = unicodedata.normalize("NFD", valor)
    valor = "".join(caractere for caractere in valor if not unicodedata.combining(caractere))
    valor = valor.upper()
    return re.sub(r"\s+", " ", valor).strip()


def normalizar_cabecalho(texto: object | None) -> str:
    valor = normalizar(texto).lower()
    valor = re.sub(r"[^a-z0-9]+", "_", valor)
    return valor.strip("_")


def detectar_delimitador(caminho: Path) -> str:
    escala.normalizar_csv_ponto_virgula(caminho)
    return ";"


def ler_csv_linhas(caminho: Path) -> tuple[list[list[str]], str]:
    delimitador = detectar_delimitador(caminho)
    with caminho.open(newline="", encoding="utf-8-sig") as arquivo:
        return list(csv.reader(arquivo, delimiter=delimitador)), delimitador


def csv_para_texto(linhas: list[list[str]], delimitador: str) -> str:
    saida = io.StringIO(newline="")
    escritor = csv.writer(saida, delimiter=delimitador, lineterminator="\n")
    escritor.writerows(linhas)
    return saida.getvalue()


def salvar_csv(caminho: Path, linhas: list[list[str]], delimitador: str) -> None:
    caminho.parent.mkdir(parents=True, exist_ok=True)
    with caminho.open("w", newline="", encoding="utf-8-sig") as arquivo:
        escritor = csv.writer(arquivo, delimiter=delimitador, lineterminator="\n")
        escritor.writerows(linhas)


def ler_tabela_dict(caminho: Path) -> list[dict[str, str]]:
    if not caminho.exists():
        return []
    delimitador = detectar_delimitador(caminho)
    with caminho.open(newline="", encoding="utf-8-sig") as arquivo:
        leitor = csv.DictReader(arquivo, delimiter=delimitador)
        return [
            {normalizar_cabecalho(chave): (valor or "").strip() for chave, valor in linha.items() if chave}
            for linha in leitor
        ]


def ler_pessoas(caminho: Path) -> dict[str, Pessoa]:
    pessoas: dict[str, Pessoa] = {}
    for linha in ler_tabela_dict(caminho):
        nome = linha.get("nome", "")
        graduacao = linha.get("graduacao", "")
        if nome:
            pessoas[normalizar(nome)] = Pessoa(graduacao, nome, linha.get("grupo", ""))
    return pessoas


def ler_trocas(caminho: Path) -> list[Troca]:
    trocas: list[Troca] = []
    for numero_linha, linha in enumerate(ler_tabela_dict(caminho), start=2):
        nome_de = valor_campo(linha, "de")
        dia_de = valor_campo(linha, "dia", "dia_1", "dia1")
        nome_por = valor_campo(linha, "por")
        dia_por = valor_campo(linha, "destroca", "dia_2", "dia2")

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
                f"Linha {numero_linha} de {caminho.name}: campos obrigatórios vazios: "
                + ", ".join(faltando)
            )

        trocas.append(Troca(nome_de=nome_de, dia_de=dia_de, nome_por=nome_por, dia_por=dia_por))
    return trocas


def valor_campo(linha: dict[str, str], *nomes: str) -> str:
    for nome in nomes:
        valor = linha.get(normalizar_cabecalho(nome), "")
        if valor:
            return valor.strip()
    return ""


def formatar_pessoa(nome: str, pessoas: dict[str, Pessoa]) -> str:
    pessoa = pessoas.get(normalizar(nome))
    if pessoa and pessoa.graduacao:
        return f"{pessoa.graduacao} {pessoa.nome}"
    return nome.strip()


def parsear_data(texto: str, ano_padrao: int) -> date:
    partes = [parte.strip() for parte in texto.split("/")]
    if len(partes) == 2:
        dia, mes = partes
        ano = str(ano_padrao)
    elif len(partes) == 3:
        dia, mes, ano = partes
        if len(ano) == 2:
            ano = f"20{ano}"
    else:
        raise ValueError(f"Data inválida: {texto}. Use DD/MM ou DD/MM/AAAA.")
    return date(int(ano), int(mes), int(dia))


def descobrir_arquivos(pasta: Path) -> list[ArquivoDetalhe]:
    arquivos: list[ArquivoDetalhe] = []
    for caminho in sorted(pasta.glob("detalhe*.csv")):
        detalhe = detalhe_do_caminho(caminho)
        if detalhe:
            arquivos.append(detalhe)
    return arquivos


def detalhe_do_caminho(caminho: Path) -> ArquivoDetalhe | None:
    if caminho.suffix.lower() != ".csv":
        return None
    if PADRAO_ALT.match(caminho.stem):
        return None
    resultado = PADRAO_DETALHE.match(caminho.stem)
    if not resultado:
        return None
    ano = int(resultado.group(1))
    mes = int(resultado.group(2))
    return ArquivoDetalhe(caminho=caminho, ano=ano, mes=mes)


def indices_servico(cabecalhos: list[str]) -> list[int]:
    indices: list[int] = []
    for indice, cabecalho in enumerate(cabecalhos):
        nome = normalizar_cabecalho(cabecalho)
        if not nome or nome in CABECALHOS_IGNORADOS:
            continue
        if nome in CABECALHOS_SERVICO:
            indices.append(indice)
    return indices


def indice_data(cabecalhos: list[str]) -> int:
    for indice, cabecalho in enumerate(cabecalhos):
        if normalizar_cabecalho(cabecalho) in CABECALHOS_DATA:
            return indice
    raise ValueError("Não encontrei a coluna DATA no arquivo de detalhe.")


def pessoa_aparece_no_texto(texto: str, nome: str, pessoas: dict[str, Pessoa]) -> bool:
    alvo = normalizar(nome)
    variantes = {alvo}
    pessoa = pessoas.get(alvo)
    if pessoa:
        variantes.add(normalizar(f"{pessoa.graduacao} {pessoa.nome}"))

    texto_normalizado = normalizar(texto)
    for variante in variantes:
        if re.search(rf"(?<![A-Z0-9]){re.escape(variante)}(?![A-Z0-9])", texto_normalizado):
            return True
    return False


def montar_linha_trocada(linha_atual: str, nome_destino: str, pessoas: dict[str, Pessoa]) -> str:
    destino = formatar_pessoa(nome_destino, pessoas)
    marcador_turno = re.search(r"\(([DN])\)(\*+)?", linha_atual.upper())
    if marcador_turno:
        marcador = f"({marcador_turno.group(1)}){marcador_turno.group(2) or ''}"
        return f"{destino} {marcador} (T)"
    return f"{destino} (T)"


def valor_trocado(
    valor_atual: str,
    nome_destino: str,
    pessoas: dict[str, Pessoa],
    indice_linha_celula: int,
) -> str:
    linhas = valor_atual.splitlines()
    if len(linhas) <= 1:
        return montar_linha_trocada(valor_atual, nome_destino, pessoas)

    novas_linhas: list[str] = []
    for indice, linha in enumerate(linhas):
        if indice == indice_linha_celula:
            novas_linhas.append(montar_linha_trocada(linha, nome_destino, pessoas))
        else:
            novas_linhas.append(linha)
    return "\n".join(novas_linhas)


def localizar_ocorrencias(
    linha: list[str],
    cabecalhos: list[str],
    servico_idxs: list[int],
    nome: str,
    pessoas: dict[str, Pessoa],
) -> list[Ocorrencia]:
    ocorrencias: list[Ocorrencia] = []
    for indice in servico_idxs:
        if indice >= len(linha):
            continue
        valor = linha[indice]
        if not valor.strip():
            continue
        partes = valor.splitlines() or [valor]
        for indice_linha_celula, parte in enumerate(partes):
            if pessoa_aparece_no_texto(parte, nome, pessoas):
                ocorrencias.append(
                    Ocorrencia(
                        indice_coluna=indice,
                        indice_linha_celula=indice_linha_celula,
                        coluna=cabecalhos[indice] if indice < len(cabecalhos) else f"coluna {indice + 1}",
                        texto=parte.strip(),
                    )
                )
    return ocorrencias


def descrever_ocorrencias(ocorrencias: list[Ocorrencia]) -> str:
    partes = []
    for ocorrencia in ocorrencias:
        detalhe_linha = (
            f", linha {ocorrencia.indice_linha_celula + 1} da célula"
            if ocorrencia.indice_linha_celula
            else ""
        )
        partes.append(f"{ocorrencia.coluna}{detalhe_linha}: {ocorrencia.texto}")
    return "; ".join(partes)


def plano_para_trocas(
    detalhe: ArquivoDetalhe, pessoas: dict[str, Pessoa]
) -> escala.PlanoMes:
    # Na alteração de uma tabela pronta só valem acompanhamentos já registrados.
    cadastro = [
        escala.Pessoa(i, pessoa.graduacao, pessoa.nome, pessoa.grupo)
        for i, pessoa in enumerate(pessoas.values(), 1)
    ]
    ausencias, restricoes = escala.carregar_ausencias(
        ENTRADA_DIR / "ausencias.csv", cadastro, detalhe.ano
    )
    registros = escala.carregar_acompanhamentos_servico(ENTRADA_DIR / "acompanhando.csv")
    proximo = date(*escala.obter_mes_seguinte(detalhe.ano, detalhe.mes), 1)
    registros.extend(escala.historico_acompanhamentos(cadastro, ausencias, proximo))
    return escala.planejar_mes(
        cadastro, detalhe.ano, detalhe.mes, "A", 1, ausencias, restricoes,
        escala.carregar_feriados(ENTRADA_DIR / "feriados.csv"), registros,
        automaticos_desde=date.max,
    )


def manter_acompanhamentos(
    linhas: list[list[str]],
    detalhe: ArquivoDetalhe,
    plano: escala.PlanoMes,
    pessoas: dict[str, Pessoa],
) -> None:
    colunas = [normalizar_cabecalho(campo) for campo in linhas[0]]
    indice = indice_data(linhas[0])
    por_dia = {
        parsear_data(linha[indice], detalhe.ano): linha
        for linha in linhas[1:] if len(linha) > indice and linha[indice].strip()
    }
    for item in plano.acompanhamentos:
        dia = parsear_data(item.dia, detalhe.ano)
        campo = escala.campo_servico_detalhe(item.servico)
        if campo == "operador_dia" and campo not in colunas:
            campo = "operador"
        if dia not in por_dia or campo not in colunas:
            continue
        linha = por_dia[dia]
        coluna = colunas.index(campo)
        nome = formatar_pessoa(item.nome, pessoas)
        marcador = f"{nome} {escala.MARCADOR_ACOMPANHANDO}"
        if marcador not in linha[coluna].splitlines():
            linha[coluna] += "\n" + marcador


def aplicar_trocas_ao_detalhe(
    detalhe: ArquivoDetalhe,
    trocas: list[Troca],
    pessoas: dict[str, Pessoa],
) -> tuple[list[list[str]], str, int]:
    linhas, delimitador = ler_csv_linhas(detalhe.caminho)
    if not linhas:
        return linhas, delimitador, 0

    cabecalhos = linhas[0]
    data_idx = indice_data(cabecalhos)
    servico_idxs = indices_servico(cabecalhos)
    if not servico_idxs:
        raise ValueError(
            f"{detalhe.caminho.name}: não encontrei colunas de serviço "
            "(analista_dia, operador, retem, supervisor, auxiliar ou digitador)."
        )

    trocas_por_data: dict[date, list[tuple[str, str]]] = {}
    for troca in trocas:
        data_de = parsear_data(troca.dia_de, detalhe.ano)
        trocas_por_data.setdefault(data_de, []).append((troca.nome_de, troca.nome_por))
        if troca.dia_por:
            data_por = parsear_data(troca.dia_por, detalhe.ano)
            trocas_por_data.setdefault(data_por, []).append((troca.nome_por, troca.nome_de))

    alteracoes = 0
    plano = None
    for linha in linhas[1:]:
        if data_idx >= len(linha) or not linha[data_idx].strip():
            continue

        data_linha = parsear_data(linha[data_idx], detalhe.ano)
        trocas_do_dia = trocas_por_data.get(data_linha, [])
        if not trocas_do_dia:
            continue

        for fonte, destino in trocas_do_dia:
            ocorrencias = localizar_ocorrencias(
                linha,
                cabecalhos,
                servico_idxs,
                fonte,
                pessoas,
            )
            if len(ocorrencias) > 1:
                raise ValueError(
                    f"{detalhe.caminho.name}, data {linha[data_idx]}: "
                    f"não apliquei a troca porque {fonte} aparece "
                    f"{len(ocorrencias)} vezes no mesmo dia. "
                    f"Ocorrências: {descrever_ocorrencias(ocorrencias)}."
                )
            if not ocorrencias:
                continue

            if plano is None:
                plano = plano_para_trocas(detalhe, pessoas)
            substituto = pessoas.get(normalizar(destino))
            if substituto is None:
                raise ValueError(f"Não encontrei {destino} na base de grupos para validar a troca.")
            escala.validar_destino_troca(plano, substituto.nome, data_linha)
            ocorrencias_destino = localizar_ocorrencias(
                linha,
                cabecalhos,
                servico_idxs,
                destino,
                pessoas,
            )
            if normalizar(fonte) != normalizar(destino) and ocorrencias_destino:
                raise ValueError(
                    f"{detalhe.caminho.name}, data {linha[data_idx]}: "
                    f"não apliquei a troca {fonte} -> {destino} porque "
                    f"{destino} já aparece no mesmo dia. "
                    "A troca deixaria o mesmo nome repetido. "
                    f"Ocorrências atuais de {destino}: "
                    f"{descrever_ocorrencias(ocorrencias_destino)}."
                )

            ocorrencia = ocorrencias[0]
            valor = linha[ocorrencia.indice_coluna]
            novo_valor = valor_trocado(
                valor,
                destino,
                pessoas,
                ocorrencia.indice_linha_celula,
            )
            if novo_valor != valor:
                linha[ocorrencia.indice_coluna] = novo_valor
                alteracoes += 1

    if alteracoes and plano is not None:
        manter_acompanhamentos(linhas, detalhe, plano, pessoas)
    return linhas, delimitador, alteracoes


def ultima_alt(origem: Path) -> tuple[Path | None, int]:
    maior_numero = 0
    maior_caminho: Path | None = None
    for caminho in origem.parent.glob(f"{origem.stem}_ALT*.csv"):
        resultado = PADRAO_ALT.match(caminho.stem)
        if not resultado or resultado.group("base") != origem.stem:
            continue
        numero = int(resultado.group("num"))
        if numero > maior_numero:
            maior_numero = numero
            maior_caminho = caminho
    return maior_caminho, maior_numero


def caminho_alt(origem: Path, numero: int) -> Path:
    return origem.with_name(f"{origem.stem}_ALT-{numero}{origem.suffix}")


def conteudo_existente(caminho: Path) -> str:
    return caminho.read_text(encoding="utf-8-sig")


def processar_arquivo(
    detalhe: ArquivoDetalhe,
    trocas: list[Troca],
    pessoas: dict[str, Pessoa],
    *,
    sobrescrever_igual: bool,
    dry_run: bool,
) -> ResultadoArquivo:
    linhas, delimitador, alteracoes = aplicar_trocas_ao_detalhe(detalhe, trocas, pessoas)
    if alteracoes == 0:
        return ResultadoArquivo(
            origem=detalhe.caminho,
            destino=None,
            alteracoes=0,
            mensagem="sem trocas aplicáveis",
        )

    conteudo_novo = csv_para_texto(linhas, delimitador)
    alt_anterior, numero_anterior = ultima_alt(detalhe.caminho)
    if alt_anterior and conteudo_existente(alt_anterior) == conteudo_novo:
        if sobrescrever_igual and not dry_run:
            salvar_csv(alt_anterior, linhas, delimitador)
        acao = "seria sobrescrita" if dry_run and sobrescrever_igual else "mantida"
        return ResultadoArquivo(
            origem=detalhe.caminho,
            destino=alt_anterior,
            alteracoes=alteracoes,
            mensagem=f"ALT anterior igual; {acao}: {alt_anterior.name}",
        )

    destino = caminho_alt(detalhe.caminho, numero_anterior + 1)
    if not dry_run:
        salvar_csv(destino, linhas, delimitador)
    verbo = "geraria" if dry_run else "gerado"
    return ResultadoArquivo(
        origem=detalhe.caminho,
        destino=destino,
        alteracoes=alteracoes,
        mensagem=f"{verbo}: {destino.name}",
    )


def montar_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Aplica entrada/trocas.csv nos arquivos detalhe_YYYY_MM.csv."
    )
    parser.add_argument(
        "arquivos",
        nargs="*",
        type=Path,
        help="Arquivos detalhe_YYYY_MM.csv específicos. Sem informar, procura na pasta do projeto.",
    )
    parser.add_argument("--trocas", type=Path, default=TROCAS_PADRAO)
    parser.add_argument(
        "--grupo",
        "--pessoas",
        dest="pessoas",
        type=Path,
        metavar="GRUPO",
        default=GRUPO_PADRAO,
    )
    parser.add_argument(
        "--sobrescrever-igual",
        action="store_true",
        help="Se a nova ALT ficar igual à anterior, regrava o mesmo arquivo em vez de apenas manter.",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Mostra o que seria feito, sem gravar arquivos.",
    )
    return parser


def main() -> None:
    args = montar_parser().parse_args()
    trocas = ler_trocas(args.trocas)
    pessoas = ler_pessoas(args.pessoas)

    if args.arquivos:
        detalhes = []
        for arquivo in args.arquivos:
            caminho = arquivo if arquivo.is_absolute() else BASE_DIR / arquivo
            detalhe = detalhe_do_caminho(caminho)
            if not detalhe:
                raise ValueError(f"{arquivo}: nome esperado no formato detalhe_YYYY_MM.csv.")
            detalhes.append(detalhe)
    else:
        detalhes = descobrir_arquivos(BASE_DIR)

    if not detalhes:
        print("Nenhum arquivo detalhe_YYYY_MM.csv encontrado.")
        return
    if not trocas:
        print(f"Nenhuma troca encontrada em {args.trocas}.")
        return

    print(f"Trocas lidas: {len(trocas)}")
    if not args.dry_run:
        for detalhe in detalhes:
            processar_arquivo(
                detalhe,
                trocas,
                pessoas,
                sobrescrever_igual=args.sobrescrever_igual,
                dry_run=True,
            )

    for detalhe in detalhes:
        resultado = processar_arquivo(
            detalhe,
            trocas,
            pessoas,
            sobrescrever_igual=args.sobrescrever_igual,
            dry_run=args.dry_run,
        )
        print(
            f"{resultado.origem.name}: {resultado.alteracoes} alteração(ões); "
            f"{resultado.mensagem}"
        )


if __name__ == "__main__":
    try:
        main()
    except ValueError as erro:
        print(f"Erro: {erro}", file=sys.stderr)
        raise SystemExit(1) from None
