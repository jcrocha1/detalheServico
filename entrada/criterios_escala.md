# Critérios Atuais da Escala de Serviço

Este documento descreve o comportamento efetivamente implementado em
`detalhe.py`.

## 1. Arquivos de entrada

- `grupo_AAAA_MM.csv`, quando existir, é a base preferencial do mês.
- Caso contrário, é usado `grupo_fixo.csv`.
- A base de grupos exige apenas `nome` e `grupo`.
- `graduacao` e `antiguidade` são opcionais.
- Sem a coluna `antiguidade`, a ordem das linhas define a antiguidade.
- Ausências e restrições por período vêm de `ausencias.csv`.
- Feriados vêm de `feriados.csv`.

CSV separado por vírgula ou ponto e vírgula é aceito. Quando o separador for
vírgula, o arquivo é regravado automaticamente com ponto e vírgula.

## 2. Grupo responsável pelo dia

Os grupos seguem continuamente:

```text
A, B, C, A, B, C...
```

Quando existe detalhe anterior, o mês começa no grupo seguinte ao último grupo
daquele detalhe. Sem referência anterior, começa no Grupo A.

Ausência ou restrição não altera a sequência dos grupos.

## 3. Garantia de RETÉM

Antes de gerar o detalhe, todos os dias do mês são simulados.

O grupo responsável precisa possuir uma combinação válida de quatro militares:

- Analista noite;
- Analista dia;
- Operador dia;
- RETÉM capaz de cobrir pelo menos uma função.

Se algum dia não tiver quatro aptos, o programa tenta remanejar uma pessoa de
outro grupo. O movimento só é aceito quando reduz as faltas de RETÉM e não cria
uma nova falta no grupo de origem.

Quando houver movimento para o mês corrente, é salvo:

```text
entrada/grupo_AAAA_MM.csv
```

Se nenhum movimento válido resolver todas as datas, a geração é interrompida
com a indicação dos grupos e dias afetados.

## 4. Elegibilidade diária

Somente integrantes do grupo responsável concorrem.

Ficam fora da escolha:

- militares ausentes, na véspera ou no dia seguinte à ausência;
- militares em dias protegidos de férias ou com acompanhamento pendente;
- militares incompatíveis com a categoria do dia;
- militares incompatíveis com a função analisada.

Restrições de `ausencias.csv` valem somente entre `inicio` e `fim`, inclusive:

- `so_diurno`: pode exercer AD ou OD;
- `so_noturno`: pode exercer somente AN;
- `so_analista`: pode exercer AN ou AD;
- `so_operador`: pode exercer somente OD;
- `so_dia_semana`: concorre somente em dias de semana;
- `so_fim_semana_feriado`: concorre somente em fim de semana ou feriado.

Fora do período, o militar volta a concorrer normalmente.

## 4.1. Transição de escala sem grupos para escala com grupos

Quando o detalhe anterior não possui coluna `grupo`, o programa usa a última
data de serviço de cada militar para iniciar a escala com grupos.

Nessa transição, ninguém pode ser escalado sem pelo menos três folgas completas
entre um serviço e outro. Na prática, quem serviu em 30/06 só pode voltar a
servir a partir de 04/07.

Se nenhum grupo inicial conseguir fechar a transição respeitando essa regra, a
geração é interrompida no primeiro dia impossível, indicando que faltam três
pessoas disponíveis com três folgas.

## 4.2. Saída e retorno de qualquer ausência

O bloqueio vale do dia anterior a `inicio` até o dia posterior a `fim`, inclusive,
em dias corridos. Vale para AN, AD, OD, RETÉM, trocas e acompanhamentos, mesmo
na virada do mês ou do ano. Uma restrição de função sem ausência não cria
esse bloqueio. Para uma ausência sem data final, o retorno só é programado
quando houver data de término.

O cálculo proporcional desconta os dias protegidos uma única vez, com a
exceção dos dias de férias adjacentes configurada abaixo. O prazo de 90 ou 180
dias considera somente a ausência registrada, sem os dias adicionais de proteção.

## 4.3. Fins de semana e feriados adjacentes às férias

Férias que começam na segunda protegem o sábado e o domingo anteriores.
Se `fim` for sexta-feira, ficam protegidos o sábado e o domingo seguintes.
Essas proteções se somam à regra geral, sem deslocar a véspera ou o dia
seguinte para outro dia útil.

Quando as férias começam no primeiro dia útil da semana, o militar não concorre
nos dias imediatamente anteriores classificados como `fim_semana_feriado`.

Quando as férias terminam no último dia útil da semana ou no último dia útil do
mês, o militar não concorre nos dias imediatamente seguintes classificados como
`fim_semana_feriado`.

A coluna `balancear_domingo_ferias` em `ausencias.csv` define se esses dias
bloqueados continuam contando como disponíveis para a proporcionalidade:

```text
sim = bloqueia a escala, mas conta como disponível no saldo proporcional
não/vazio = bloqueia a escala e desconta da disponibilidade proporcional
```

## 4.4. Acompanhamentos obrigatórios

Para cada militar, períodos sobrepostos ou emendados formam uma ausência
contínua. A contagem inclui o primeiro e o último dia, independentemente do motivo.

| Dias corridos de ausência | Acompanhamentos antes de voltar |
|---|---:|
| Até 89 | 0 |
| 90 a 179 | 1 |
| 180 ou mais | 2 |

O gerador aproveita os registros válidos de `acompanhando.csv` e as marcações
`(A)` de detalhes anteriores. Cada data conta uma vez. O que faltar é agendado
nas próximas passagens aptas do grupo, respeitando o tipo de dia e as funções
permitidas. A primeira opção é AD, depois OD e AN, distribuindo acompanhamentos
simultâneos entre os titulares. Até concluir o último acompanhamento, inclusive
no próprio dia, o militar fica fora das vagas de titular e RETÉM.

Os acompanhamentos aparecem no detalhe `ALT` com `(A)` na mesma célula do
titular. Não ocupam uma das quatro vagas nem somam serviço no saldo. Se faltar
uma passagem, o acompanhamento fica para o próximo mês.

## 5. Escolha de AN, AD e OD

As três funções são escolhidas em conjunto. O programa testa todas as
combinações válidas de três militares distintos para AN, AD e OD.

Cada combinação projeta como ficará a carga dos integrantes disponíveis. A
menor pontuação é escolhida nesta ordem:

1. menor repetição de escala 2x1 para a mesma pessoa;
2. menor quantidade de escalas 2x1, preferindo quem não serviu na passagem
   anterior do grupo;
3. menor desigualdade no total acumulado de serviços;
4. menor desigualdade nas combinações mais sensíveis, nesta ordem:
   AN em fim de semana/feriado, AD em fim de semana/feriado,
   OD em fim de semana/feriado, AN em dia de semana,
   AD em dia de semana e OD em dia de semana;
5. menor carga acumulada nas funções atribuídas;
6. menor desequilíbrio individual entre AN, AD e OD;
7. antiguidade;
8. nome, apenas para tornar o resultado determinístico.

O total acumulado usado na escolha é:

```text
total de serviços do saldo anterior + serviços já atribuídos no mês atual
```

Portanto, quem possui mais serviços tende a folgar. Crédito e débito do saldo
não entram diretamente na escolha diária; é usada a quantidade efetiva de
serviços e funções registrada no saldo anterior.

A preferência contra o 2x1 vem antes da compensação e do equilíbrio de carga.
O programa evita escalar quem serviu três dias antes. Se algum 2x1 for
necessário por tamanho do grupo, ausência ou restrição de função, ele é
distribuído entre os integrantes antes de se repetir para a mesma pessoa.
Depois de minimizar esses intervalos curtos, os demais critérios equilibram a
quantidade, a compensação e as funções entre as combinações restantes.

## 6. Antiguidade e folga

A antiguidade é critério de desempate, não o primeiro critério.

Entre militares com cargas equivalentes, o programa preserva o mais antigo,
escalando o mais moderno. Em consequência:

- o mais antigo tende a folgar no empate;
- o mais moderno tende a assumir o serviço no empate.

Isso não impede que um militar antigo seja escalado quando sua carga estiver
menor que a dos demais.

## 7. Escolha do RETÉM

O RETÉM é escolhido depois dos três titulares, entre os folgados disponíveis
do próprio grupo.

A ordem é:

1. preferência por quem possa cobrir AN, AD e OD;
2. se não houver, quem possa cobrir pelo menos uma função;
3. menor total acumulado de serviços;
4. antiguidade, preservando o mais antigo.

O RETÉM não soma serviço enquanto não for efetivamente acionado.

## 8. Atualização das contagens

Depois de cada dia:

- cada titular recebe um serviço no total;
- AN, AD e OD recebem também um serviço na função correspondente;
- cada titular recebe um serviço na categoria `dia_semana` ou
  `fim_semana_feriado`;
- o RETÉM não recebe serviço.

A contagem atualizada influencia imediatamente a escolha do próximo dia.

## 9. Balanceamento dos grupos

Ao final do mês é calculada a média de serviços por integrante apto de cada
grupo.

Se a diferença entre a maior e a menor média for superior a um serviço, o
programa pode mover um integrante do grupo com menor média para o grupo com
maior média, produzindo a base do mês seguinte.

Esse balanceamento posterior é diferente do remanejamento preventivo usado
antes da escala para garantir RETÉM no mês corrente.

## 10. Trocas e acompanhamentos

O detalhe base é gerado sem alterações manuais.

Trocas e acompanhamentos são aplicados em uma versão `ALT`. Para fins de saldo,
as trocas são neutralizadas para preservar a responsabilidade original da
escala.
