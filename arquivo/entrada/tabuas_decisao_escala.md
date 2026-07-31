# Tábuas de Decisão da Escala de Serviço

Este arquivo lista, em sequência de aplicação, os critérios usados para distribuir pessoal na escala. A leitura deve ser feita de cima para baixo: nenhum critério posterior deve ser usado antes de cumprir os critérios anteriores.

## Tábua I - Fontes Oficiais

1. A relação de militares, grupos, ausências e restrições individuais vem de `pessoas_ausencias.csv`.
2. A relação de feriados vem de `feriados.csv`.
3. A escala anterior, quando informada ou localizada, define apenas o próximo grupo da sequência.
4. O saldo anterior, quando informado ou localizado, define a compensação do mês seguinte.
5. Na ausência de escala anterior, a sequência começa pelo Grupo A.
6. Na ausência de saldo anterior, todos começam sem crédito ou débito.

## Tábua II - Dados Obrigatórios

1. Todo militar deve ter `antiguidade`, `graduacao`, `nome` e `grupo`.
2. O grupo deve ser `A`, `B` ou `C`.
3. Ausência só é válida quando `ausencia_inicio`, `ausencia_fim` e `motivo` estiverem preenchidos juntos.
4. Restrições individuais aceitam valores positivos como `sim`, `s`, `true`, `1` ou `x`.
5. Um militar não pode ter ao mesmo tempo `so_diurno` e `so_noturno`.
6. Um militar não pode ter ao mesmo tempo `so_dia_semana` e `so_fim_semana_feriado`.
7. Um militar não pode ter ao mesmo tempo `so_analista` e `so_operador`.
8. Um militar marcado como `so_noturno` não pode ser marcado como `so_operador`, pois não há operador noturno.

## Tábua III - Sequência dos Grupos

1. A sequência ordinária é fixa:

```text
A, B, C, A, B, C...
```

2. Se houver escala anterior, o primeiro dia do novo mês será o grupo seguinte ao último grupo da escala anterior.
3. Se não houver escala anterior, o primeiro dia do mês será Grupo A.
4. Ausências, férias, destaques ou restrições não mudam a sequência dos grupos.
5. O grupo responsável pelo dia é decidido antes da escolha das pessoas.

## Tábua IV - Classificação do Dia

1. Cada dia é classificado como `dia_semana` ou `fim_semana_feriado`.
2. Sábado e domingo são `fim_semana_feriado`.
3. Datas presentes em `feriados.csv` também são `fim_semana_feriado`.
4. Todos os demais dias são `dia_semana`.
5. Essa categoria influencia restrições individuais e compensação de saldo.

## Tábua V - Base Mensal de Equilíbrio

1. Para cada grupo, é formada uma base mensal de equilíbrio.
2. Entram nessa base apenas os militares do grupo que não têm ausência registrada em nenhum dia do mês.
3. Militares com ausência no mês continuam podendo servir nos dias em que estiverem disponíveis, mas não são usados como referência principal da trava de equilíbrio mensal.
4. A diferença de serviços entre os militares da base mensal do mesmo grupo deve ser mantida em até 1 serviço.
5. A diferença só poderá passar de 1 quando nenhum fechamento sequencial válido conseguir evitar isso.

## Tábua VI - Elegibilidade no Dia

1. Só concorrem ao serviço os militares do grupo responsável pelo dia.
2. O militar ausente naquela data é excluído da escolha do dia.
3. O militar com `so_dia_semana` só concorre em `dia_semana`.
4. O militar com `so_fim_semana_feriado` só concorre em `fim_semana_feriado`.
5. Deve haver pelo menos 3 militares disponíveis no grupo do dia.
6. Se houver menos de 3 disponíveis, a escala não é gerada e o dia é informado no erro.

## Tábua VII - Postos do Dia

1. Cada dia possui três postos titulares:

```text
AD - Analista dia
OD - Operador dia
AN - Analista noite
```

2. Os três postos devem ser ocupados por militares distintos.
3. Quem tem `so_diurno` não pode ser `AN`.
4. Quem tem `so_noturno` só pode ser `AN`.
5. Quem tem `so_analista` não pode ser `OD`.
6. Quem tem `so_operador` só pode ser `OD`.
7. A decisão dos titulares é sequencial, nesta ordem:

```text
AN -> AD -> OD
```

8. Cada escolha só é aceita se ainda permitir preencher os postos restantes.
9. Após os três titulares, o sistema indica um `RETÉM` entre os folgados do grupo.
10. O retém não é contado como serviço titular enquanto não for acionado.

## Tábua VIII - Trava de Equilíbrio Mensal

1. Para cada candidato a um posto, o sistema verifica se a escolha ainda permite fechar os postos restantes.
2. Para cada fechamento possível, o sistema projeta a contagem mensal após escalar os três titulares.
3. Essa projeção é feita dentro da base mensal de equilíbrio do grupo.
4. Calcula-se:

```text
diferenca_projetada = maior_total_projetado - menor_total_projetado
excesso_equilibrio = max(diferenca_projetada - 1, 0)
```

5. Candidatos que ainda permitem `excesso_equilibrio = 0` são preferidos.
6. Candidatos com `excesso_equilibrio > 0` só são usados se nenhum candidato conseguir manter a diferença em até 1.
7. Quando o fallback for inevitável, vence o candidato com menor `excesso_equilibrio`.

## Tábua IX - Compensação Mês a Mês

1. A compensação é aplicada mês a mês, por meio do saldo anterior informado.
2. O saldo anterior não altera a sequência dos grupos.
3. O saldo anterior altera a prioridade dentro das escolhas válidas do grupo.
4. Para cada categoria:

```text
ajuste_dia_semana = credito_dia_semana_anterior - debito_dia_semana_anterior
ajuste_fim_semana_feriado = credito_fim_semana_feriado_anterior - debito_fim_semana_feriado_anterior
```

5. O total ajustado geral usado na escolha é:

```text
total_ajustado_geral =
    total_servicos_mes_atual
    + ajuste_dia_semana
    + ajuste_fim_semana_feriado
```

6. O total ajustado da categoria do dia é:

```text
total_ajustado_categoria =
    servicos_da_categoria_no_mes_atual
    + ajuste_da_categoria
```

7. Quem veio com crédito anterior tende a perder prioridade.
8. Quem veio com débito aproveitável anterior tende a ganhar prioridade.
9. Débito decorrente de ausência, impedimento ou afastamento formal não vira prioridade automática no mês seguinte.

## Tábua X - Sequência de Escolha de Cada Posto

Depois de aplicar os filtros eliminatórios e a trava de equilíbrio mensal, cada posto é escolhido nesta sequência:

1. O posto só pode ser ocupado por militar disponível e compatível com a função.
2. A escolha deve permitir o fechamento dos postos restantes.
3. Menor `excesso_equilibrio` projetado para o fechamento do dia.
4. Menor quantidade prévia de serviços naquela função.
5. Menor `total_ajustado_categoria` para a categoria do dia.
6. Menor `total_ajustado_geral`.
7. Menor total de serviços do mês atual.
8. Persistindo empate, preserva-se o mais antigo, escolhendo-se o mais moderno entre os empatados.

## Tábua XI - Atualização da Contagem

1. Após escolher os titulares do dia, cada escalado recebe +1 em `total_servicos`.
2. O Analista dia recebe +1 em `analista_dia`.
3. O Operador dia recebe +1 em `operador_dia`.
4. O Analista noite recebe +1 em `analista_noite`.
5. Cada escalado recebe +1 na categoria do dia:

```text
dia_semana
ou
fim_semana_feriado
```

6. A contagem atualizada passa a valer para a decisão do dia seguinte.
7. O retém não recebe +1 na contagem ordinária enquanto não for efetivamente acionado.

## Tábua XII - Escolha do Retém

1. O retém é escolhido somente depois dos três titulares.
2. Só concorrem militares folgados do grupo responsável pelo dia.
3. O militar ausente ou incompatível com a categoria do dia não concorre.
4. A preferência inicial é por militar que possa cobrir qualquer posto titular:

```text
AN, AD ou OD
```

5. Se não houver folgado capaz de cobrir qualquer posto, concorrem os folgados que possam cobrir ao menos um posto.
6. O desempate do retém segue esta ordem:

```text
menor excesso de equilíbrio hipotético
menor total ajustado geral
menor total ajustado da categoria
menor total de serviços no mês
preservação da antiguidade, escolhendo o mais moderno
```

7. O retém é referência objetiva para substituição emergencial, mas só conta como serviço se for acionado e registrado.

## Tábua XIII - Geração do Saldo

1. Ao final do mês, é gerado um arquivo `saldo`.
2. O saldo registra serviços do mês, funções exercidas, serviços por categoria, créditos, débitos e ausências.
3. O total compensado por categoria é:

```text
total_compensado_dia_semana =
    servico_dia_semana
    + credito_anterior_dia_semana
    - debito_anterior_dia_semana

total_compensado_fim_semana_feriado =
    servico_fim_semana_feriado
    + credito_anterior_fim_semana_feriado
    - debito_anterior_fim_semana_feriado
```

4. A referência de cada categoria é o menor total compensado entre os militares sem ausência no mês.
5. Se todos tiverem ausência, a referência passa a considerar quem teve serviço no mês.
6. O crédito é calculado assim:

```text
credito_categoria = max(total_compensado_categoria - referencia_categoria, 0)
```

7. O débito é calculado assim:

```text
debito_categoria = max(referencia_categoria - total_compensado_categoria, 0)
```

8. O crédito total é:

```text
credito_a_compensar =
    credito_dia_semana
    + credito_fim_semana_feriado
```

9. O débito teórico é:

```text
debito_teorico =
    debito_dia_semana
    + debito_fim_semana_feriado
```

## Tábua XIV - Regra de Exceção

1. Ausência formal justifica diferença de carga no mês.
2. Restrição individual pode justificar diferença de função.
3. Falta de fechamento válido pode justificar diferença superior a 1 serviço.
4. Se o retém não puder cobrir a ausência emergencial, a substituição deverá seguir regra formal própria.
5. Toda exceção deve aparecer no saldo, na escala ou no erro de geração.
6. A exceção não altera retroativamente os dias já decididos.

## Tábua XV - Princípio Final

1. Primeiro decide-se o grupo.
2. Depois eliminam-se ausentes e incompatíveis.
3. Depois escolhe-se sequencialmente `AN`, `AD` e `OD`.
4. Cada escolha deve permitir fechar os postos restantes.
5. Depois protege-se a diferença máxima de 1 serviço no mês dentro do grupo.
6. Depois aplica-se compensação mês a mês.
7. Depois equilibram-se funções.
8. Por último, preserva-se a antiguidade, escolhendo-se o mais moderno entre empatados.
9. Após os titulares, indica-se o retém entre os folgados do grupo.

Em forma curta:

```text
grupo -> disponibilidade -> restrições -> AN -> AD -> OD -> equilíbrio mensal -> compensação -> função -> antiguidade -> retém
```
