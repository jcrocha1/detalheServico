# Como rodar o detalhe

## Arquivos que precisam ir na pasta

- `detalhe.py`
- pasta `entrada/`
  - `grupo_fixo.csv`
  - `ausencias.csv`
  - `feriados.csv`
  - `trocas.csv`
  - `acompanhando.csv`
  - `grupo_AAAA_MM.csv`, se existir base especifica para o mes que sera rodado
- pasta `saídas/`
  - `saldo_AAAA_MM.csv` do mes anterior, se nao houver detalhe anterior
  - `rotacao.csv`, se existir
- `detalhe_AAAA_MM.csv` ou `detalhe_AAAA_MM_ALT*.csv` do mes anterior, se existir

## Base de grupos

No `grupo_fixo.csv` e no `grupo_AAAA_MM.csv`, use pelo menos:

```text
nome;grupo
MALTEZ;A
CUNHA;B
```

A ordem das linhas define a antiguidade. As colunas `graduacao` e
`antiguidade` ainda podem existir em arquivos antigos; se existirem, o codigo
usa esses valores.

Se algum CSV de entrada estiver separado por virgulas, o programa identifica
isso, le o arquivo e o regrava automaticamente com ponto e virgula antes de
continuar.

Antes de gerar a escala, o programa verifica todos os dias do mes. Se o grupo
do dia nao tiver quatro pessoas aptas para preencher AN, AD, OD e RETEM, ele
tenta remanejar uma pessoa de outro grupo. O movimento segue o saldo anterior,
na mesma linha do balanceamento mensal, e so e aceito quando nao cria falta de
RETEM no grupo de origem.

Quando esse ajuste for necessario, a base usada pela escala e salva antes da
geracao como:

```text
entrada/grupo_AAAA_MM.csv
```

Se nenhum remanejamento conseguir garantir quatro pessoas aptas, a execucao
para e informa os grupos e as datas que continuam sem RETEM.

As restricoes de funcao em `ausencias.csv`, como `so_operador=sim`, valem
somente entre as datas `inicio` e `fim`. Nesse periodo a pessoa concorre apenas
ao servico permitido. Fora dele, volta a concorrer normalmente a AN, AD e OD.
O equilibrio considera primeiro o total de servicos, portanto o programa nao
tenta compensar depois da restricao concentrando a pessoa em uma funcao que
ela ficou impedida de exercer.

AN, AD e OD sao escolhidos em conjunto. O programa compara as combinacoes
validas e equilibra primeiro o total de servicos e depois as funcoes. Assim,
uma pessoa que precisa recuperar quantidade nao cai sempre na funcao que seria
calculada primeiro.

## Rodar um mes

```bash
python3 detalhe.py --ano 2026 --mes 7
```

## Rodar um periodo

```bash
python3 detalhe.py --inicio 2026-07 --fim 2026-08
```

## Saida no terminal

Quando der certo:

```text
Rodando: python3 detalhe.py --ano 2026 --mes 7
Pronto.
```

Quando der erro:

```text
Rodando: python3 detalhe.py --ano 2026 --mes 13
ERRO: O mês precisa estar entre 1 e 12.
```

O arquivo base do detalhe sempre sai sem `_ALT`, por exemplo `detalhe_2026_07.csv`.
Ele nao inclui trocas nem acompanhamentos.

Quando houver troca ou acompanhamento, tambem e gerado um arquivo alternativo, por exemplo
`detalhe_2026_07_ALT.csv`, `detalhe_2026_07_ALT1.csv`, `detalhe_2026_07_ALT2.csv` etc.
Cada nova rodada cria uma nova versao ALT sem apagar as anteriores.

No `acompanhando.csv`, use as colunas:

```text
Grad;graduacao;Dia;serviço
1ºSG-HN;SARDI;3/6/2026;AN
2ºSG-ME;MARIANA;4/6/2026;AD
```

O acompanhado entra na mesma celula da funcao correspondente, em uma nova linha,
com `(A)` depois do nome.

O programa protege a véspera e o dia seguinte a toda ausência, além dos fins de
semana adjacentes às férias. Use datas com ano para períodos longos. Se apenas
uma data informar o ano, ela serve de referência para a outra na virada do ano.

Retornos de 90 a 179 dias exigem um acompanhamento. A partir de 180 dias,
exigem dois. Confira a versão `ALT` para ver as marcações `(A)`. O gerador
completa automaticamente as datas que faltam, sem regravar `acompanhando.csv`.
Mantenha os detalhes anteriores na pasta do projeto ou em `saídas/` para
recuperar acompanhamentos já marcados, inclusive na virada do mês. Para
informar um acompanhamento feito fora dessas tabelas, registre-o com data
completa em `entrada/acompanhando.csv`.

Os arquivos gerados ficam na pasta principal e em `saídas/`. A base do proximo mes fica em `entrada/grupo_AAAA_MM.csv`.
