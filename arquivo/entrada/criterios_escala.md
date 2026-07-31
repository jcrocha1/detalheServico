# Critérios da Escala de Serviço

## 1. Finalidade

Este documento estabelece os critérios objetivos para confecção da escala de serviço, com o objetivo de garantir previsibilidade, transparência e tratamento uniforme aos integrantes da divisão.

Os critérios aqui descritos devem ser aplicados antes da publicação da escala e não devem ser alterados em razão de situações pontuais, salvo por decisão formal válida apenas para ciclos futuros.

## 2. Composição da escala

A escala diária será composta por três postos titulares:

- Analista dia;
- Operador dia;
- Analista noite.

Além dos titulares, a planilha do detalhe exibirá a coluna `RETÉM`.

O retém não é posto titular da escala ordinária e não será contado como serviço para fins de saldo, salvo se vier a ser efetivamente acionado e a substituição for registrada pela autoridade responsável.

O retém representa o próximo militar folgado do grupo a ser chamado em caso de ausência emergencial de algum titular do dia.

Todos os integrantes cadastrados concorrem aos mesmos serviços, observadas apenas as ausências ou impedimentos registrados.

## 3. Fonte oficial dos dados

A relação de integrantes e as ausências consideradas para a confecção da escala serão obtidas da planilha `pessoas_ausencias.csv`.

Os feriados considerados para classificação dos dias serão obtidos da planilha `feriados.csv`.

Cada integrante deve constar na planilha com:

- antiguidade;
- graduação;
- nome;
- grupo;
- data inicial da ausência, quando houver;
- data final da ausência, quando houver;
- motivo da ausência, quando houver;
- restrição para somente serviço diurno, quando houver;
- restrição para somente serviço noturno, quando houver;
- restrição para somente dia de semana, quando houver;
- restrição para somente fim de semana ou feriado, quando houver.
- restrição para somente posto de analista, quando houver;
- restrição para somente posto de operador, quando houver.

Caso um integrante possua mais de um período de ausência, deverá haver uma linha adicional para o mesmo nome, com o novo período e respectivo motivo.

A coluna `grupo` deverá ser preenchida com `A`, `B` ou `C`. Alterar essa coluna na planilha altera o grupo do integrante na próxima geração da escala.

As restrições serão preenchidas com `sim` na coluna correspondente. Célula vazia significa ausência de restrição.

As colunas de restrição são:

- `so_diurno`;
- `so_noturno`;
- `so_dia_semana`;
- `so_fim_semana_feriado`;
- `so_analista`;
- `so_operador`.

Um mesmo integrante não poderá ter `so_diurno` e `so_noturno` simultaneamente.

Um mesmo integrante não poderá ter `so_dia_semana` e `so_fim_semana_feriado` simultaneamente.

Um mesmo integrante não poderá ter `so_analista` e `so_operador` simultaneamente.

Um integrante com `so_analista` poderá ser escalado apenas como Analista dia ou Analista noite.

Um integrante com `so_operador` poderá ser escalado apenas como Operador dia.

## 4. Antiguidade dos integrantes

A antiguidade dos integrantes será definida pela coluna `antiguidade` da planilha de dados.

Essa antiguidade servirá como base para:

- desempates objetivos na distribuição das funções.

## 5. Divisão em grupos

Os integrantes serão divididos em três grupos fixos:

- Grupo A;
- Grupo B;
- Grupo C.

A divisão será feita pela coluna `grupo` da planilha `pessoas_ausencias.csv`.

Cada integrante pertencerá ao grupo indicado em sua própria linha da planilha.

Os grupos não precisam ter a mesma quantidade de integrantes. Quando os grupos tiverem tamanhos diferentes, a equalização de serviços será feita pelo critério global de saldos, mantendo a sequência A, B, C como referência de responsabilidade do dia.

Ao final de cada mês, será calculada a média de serviços por integrante apto em cada grupo:

```text
media_do_grupo = total_de_servicos_originais_do_grupo / quantidade_de_integrantes_aptos_do_grupo
```

Para esse cálculo, serão considerados apenas os serviços da posição original da escala, sem trocas voluntárias realizadas após a publicação. Integrante com ausência ou impedimento formal superior a metade dos dias do mês não entrará na quantidade de integrantes aptos do grupo para fins de comparação de média.

A readequação da quantidade de pessoas nos grupos será obrigatória quando a diferença entre a maior média e a menor média for superior a 1 serviço no mês.

```text
diferenca_de_media = maior_media_de_grupo - menor_media_de_grupo
```

Quando `diferenca_de_media > 1`, será transferido 1 integrante do grupo com menor média para o grupo com maior média, para o ciclo seguinte. A escolha do integrante transferido seguirá esta ordem objetiva:

1. somente poderá ser transferido integrante sem restrição exclusiva que impeça a formação normal da escala no novo grupo;
2. entre os elegíveis, será escolhido o integrante mais moderno do grupo de origem;
3. se houver empate ou restrição operacional equivalente, será escolhido o integrante com menor crédito a compensar no saldo do mês;
4. se ainda persistir empate, será usada a antiguidade cadastrada.

Após uma transferência, as médias deverão ser recalculadas. Se a diferença continuar superior a 1 serviço, uma nova transferência poderá ser feita pelo mesmo critério, até que a diferença fique igual ou inferior a 1 ou até que não exista integrante elegível para transferência.

A alteração de grupo produzirá efeito apenas na próxima escala gerada. A escala já publicada não será refeita por causa da readequação.

## 6. Sequência diária dos grupos

A sequência diária dos grupos será fixa e imutável:

```text
A, B, C, A, B, C...
```

Quando não houver escala anterior informada ou localizada, o grupo do dia será definido pelo dia do mês:

- dia 1: Grupo A;
- dia 2: Grupo B;
- dia 3: Grupo C;
- dia 4: Grupo A;
- e assim sucessivamente.

Quando houver escala anterior, o primeiro dia do novo mês seguirá imediatamente o último grupo usado na escala anterior.

Exemplo: se o último dia da escala anterior foi Grupo A, o primeiro dia da nova escala será Grupo B.

A sequência dos grupos não será alterada em razão de ausência, férias, destaque, dispensa médica, embarque ou saída definitiva de integrante.

## 7. Escolha dos escalados

O grupo do dia continuará sendo definido pela sequência A, B, C.

Serão considerados os integrantes disponíveis do grupo responsável pelo dia.

Quando houver ausências ou restrições, o código buscará uma linha de decisão válida dentro do próprio grupo, na seguinte ordem:

1. Analista noite;
2. Analista dia;
3. Operador dia.

Cada posto será decidido uma vez, de forma sequencial. A pessoa escolhida para um posto deixa de concorrer aos postos seguintes do mesmo dia.

A escolha de cada posto só será aceita se ainda permitir completar os postos restantes com militares disponíveis e compatíveis.

O total ajustado será calculado de acordo com a categoria do dia.

Para dia de semana:

```text
total_ajustado_dia_semana = serviços_dia_semana_do_mês_atual + crédito_dia_semana_anterior - débito_dia_semana_aproveitável_anterior
```

Para fim de semana ou feriado:

```text
total_ajustado_fim_semana_feriado = serviços_fim_semana_feriado_do_mês_atual + crédito_fim_semana_feriado_anterior - débito_fim_semana_feriado_aproveitável_anterior
```

Serviço de fim de semana ou feriado será compensado apenas por outro serviço de fim de semana ou feriado.

Serviço de dia de semana será compensado apenas por outro serviço de dia de semana.

O critério aplicado será:

1. serão considerados os integrantes disponíveis do grupo do dia;
2. serão consideradas as restrições individuais de função e tipo de dia;
3. será escolhido primeiro o Analista noite;
4. em seguida será escolhido o Analista dia;
5. por fim será escolhido o Operador dia;
6. em cada posto, só concorrem militares que permitam fechar os postos restantes;
7. será priorizado o candidato que mantenha a diferença mensal do grupo em até 1 serviço;
8. se nenhum candidato permitir diferença igual ou inferior a 1, será usado o candidato com menor excesso de equilíbrio;
9. entre os candidatos equivalentes quanto ao equilíbrio mensal, será priorizado quem tiver menos serviços prévios naquela função;
10. em seguida, será priorizado quem tiver menor total ajustado na categoria do dia;
11. em seguida, será priorizado quem tiver menor total ajustado geral;
12. em seguida, será priorizado quem tiver menor total de serviços no mês atual;
13. persistindo empate, será preservado o militar mais antigo, escolhendo-se o mais moderno entre os empatados.

A compensação não altera a sequência A, B, C.

Se não houver fechamento sequencial possível que respeite ausências, restrições de qualificação e antiguidade, a escala não será gerada e o erro indicará o dia afetado.

## 8. Ausências e impedimentos

Serão consideradas ausências e impedimentos registrados na planilha de dados, tais como:

- férias;
- destaque;
- embarque;
- dispensa médica;
- curso;
- saída definitiva da escala;
- outro motivo formalmente registrado.

O integrante será considerado indisponível entre a data inicial e a data final da ausência, incluindo ambas as datas.

Exemplo: ausência de 07/05/2026 a 20/10/2026 significa que o integrante não poderá ser escalado em nenhum dia dentro desse intervalo.

## 9. Efeito da ausência na escala

O integrante ausente será simplesmente pulado enquanto durar o impedimento.

A ausência não altera:

- a sequência A, B, C;
- o grupo responsável pelo dia;
- a escala dos dias anteriores;
- a lógica dos dias seguintes.

A tabela não será refeita de forma retroativa em razão de ausência registrada.

## 10. Saída definitiva da escala

A saída definitiva será tratada como uma ausência com data inicial definida e data final aberta.

Na planilha, a data final poderá ser preenchida como:

```text
31/12/9999
```

O motivo deverá indicar `fora da escala` ou expressão equivalente.

## 11. Distribuição das funções

As funções serão distribuídas por critério objetivo de balanceamento já no momento da escolha sequencial dos postos.

A prioridade será equilibrar a função de Analista noite.

O critério aplicado será:

1. O primeiro posto decidido será Analista noite.
2. O segundo posto decidido será Analista dia.
3. O terceiro posto decidido será Operador dia.
4. Cada escolha deverá respeitar restrições de serviço diurno, noturno, dia de semana, fim de semana, feriado, analista e operador.
5. Cada escolha deverá deixar possibilidade válida de preenchimento dos postos ainda não decididos.
6. Para cada posto, será priorizado quem tiver menor quantidade prévia naquela função.
7. Persistindo empate, serão aplicados categoria do dia, total geral, total mensal e antiguidade, nessa ordem.

## 12. Retém

Após a escolha dos três titulares, será indicado um retém entre os militares folgados do próprio grupo.

O retém será escolhido nesta ordem:

1. militar disponível no dia e pertencente ao grupo responsável;
2. militar que não tenha sido escolhido como Analista noite, Analista dia ou Operador dia;
3. preferência para quem possa cobrir qualquer um dos três postos titulares;
4. se não houver folgado capaz de cobrir qualquer posto, será escolhido entre os folgados que possam cobrir ao menos um posto;
5. preferência para quem manteria menor excesso de equilíbrio mensal caso fosse acionado;
6. menor total ajustado geral;
7. menor total ajustado na categoria do dia;
8. menor total de serviços no mês atual;
9. preservação da antiguidade, escolhendo-se o mais moderno entre os empatados.

O retém não soma serviço automaticamente.

Se o retém for efetivamente acionado após a publicação da escala, a substituição deverá ser registrada manualmente na planilha final ou no controle formal correspondente.

## 13. Contagem de serviços

Para fins de controle e auditoria, serão contabilizados:

- total de serviços;
- quantidade como Analista dia;
- quantidade como Operador dia;
- quantidade como Analista noite.

O retém não será incluído na contagem ordinária de serviços enquanto não for acionado.

A contagem será reiniciada a cada geração mensal da escala, salvo decisão formal em contrário.

## 14. Saldo de compensação

Além da escala mensal, será gerada uma planilha de saldo com a contagem individual de serviços.

Os saldos serão separados em duas categorias:

- dia de semana;
- fim de semana ou feriado.

As duas categorias não se compensam entre si.

A planilha de saldo indicará:

- grupo;
- total de serviços;
- quantidade como Analista dia;
- quantidade como Operador dia;
- quantidade como Analista noite;
- serviços em dia de semana;
- serviços em fim de semana ou feriado;
- crédito anterior;
- débito aproveitável anterior;
- crédito anterior de dia de semana;
- débito anterior de dia de semana;
- crédito anterior de fim de semana ou feriado;
- débito anterior de fim de semana ou feriado;
- total compensado de dia de semana;
- total compensado de fim de semana ou feriado;
- total compensado;
- referência de compensação de dia de semana;
- referência de compensação de fim de semana ou feriado;
- crédito de dia de semana;
- débito de dia de semana;
- crédito de fim de semana ou feriado;
- débito de fim de semana ou feriado;
- crédito a compensar;
- débito teórico;
- ausências registradas no mês;
- observação.

Quando houver saldo anterior, ele será usado para ajustar a prioridade da escala seguinte.

O crédito anterior representa serviços prestados acima da referência no período anterior. Quem possui crédito anterior terá menor prioridade dentro do próprio grupo, até que o excesso seja compensado.

O débito aproveitável anterior representa diferença negativa sem ausência ou impedimento formal registrado. Esse débito poderá aumentar a prioridade do integrante dentro do próprio grupo.

Débito decorrente de ausência formal não será tratado como dívida automática.

O total compensado de dia de semana será calculado assim:

```text
total_compensado_dia_semana = serviços_dia_semana + crédito_dia_semana_anterior - débito_dia_semana_aproveitável_anterior
```

O total compensado de fim de semana ou feriado será calculado assim:

```text
total_compensado_fim_semana_feriado = serviços_fim_semana_feriado + crédito_fim_semana_feriado_anterior - débito_fim_semana_feriado_aproveitável_anterior
```

A referência de compensação será calculada separadamente para cada categoria.

Para dia de semana, a referência será a menor quantidade de total compensado de dia de semana entre os integrantes que não tiveram ausência ou impedimento registrado no mês.

Para fim de semana ou feriado, a referência será a menor quantidade de total compensado de fim de semana ou feriado entre os integrantes que não tiveram ausência ou impedimento registrado no mês.

O crédito a compensar será calculado assim:

```text
credito_dia_semana = total_compensado_dia_semana - referencia_dia_semana
credito_fim_semana_feriado = total_compensado_fim_semana_feriado - referencia_fim_semana_feriado
```

Quando o resultado for negativo, o crédito será considerado zero.

O débito teórico será calculado quando o integrante tiver servido menos que a referência de compensação.

```text
debito_dia_semana = referencia_dia_semana - total_compensado_dia_semana
debito_fim_semana_feriado = referencia_fim_semana_feriado - total_compensado_fim_semana_feriado
```

O débito teórico não representa dívida automática quando houver ausência, férias, destaque, dispensa, embarque ou outro impedimento formalmente registrado. Nesses casos, a planilha indicará a observação correspondente.

## 15. Ciclo bimestral

Os ajustes ordinários de compensação e substituição serão avaliados a cada bimestre.

Para controle bimestral:

- o primeiro mês do bimestre poderá iniciar sem saldo anterior, caso a autoridade responsável deseje zerar o ciclo;
- o segundo mês do bimestre também poderá ser gerado sem compensação, apenas contabilizando os serviços;
- ao final do segundo mês, os saldos dos dois meses serão consolidados em uma planilha bimestral;
- a compensação será aplicada apenas no terceiro mês, usando o saldo bimestral consolidado.

Exemplo de transição:

- maio de 2026: tabela antiga importada apenas para contagem;
- junho de 2026: escala nova gerada sem compensação, apenas para contagem;
- maio + junho de 2026: saldos consolidados;
- julho de 2026: primeira escala com compensação, usando o saldo consolidado de maio e junho.

Caso a intenção seja manter compensação contínua entre bimestres, o saldo consolidado do bimestre anterior deverá ser usado como saldo anterior do primeiro mês do bimestre seguinte.

## 16. Importação de tabela antiga

Tabelas antigas em formato de calendário largo poderão ser importadas apenas para contabilidade.

Na importação da tabela antiga:

- `D` será contado como serviço diurno;
- `N` será contado como serviço noturno;
- outros textos serão ignorados para fins de contagem de serviço;
- nomes que não constarem na base oficial de pessoal serão ignorados;
- o resultado será uma planilha de saldo no mesmo formato usado pelo mecanismo novo.

Essa importação não gera escala nova e não altera a tabela antiga já publicada.

## 17. Ausência após publicação da escala

Após a publicação da escala, eventual ausência superveniente deverá gerar substituição pontual, sem refazimento integral da tabela.

A escala já publicada não deverá ser reorganizada em cadeia.

Como primeira referência objetiva, deverá ser consultado o retém indicado para o dia.

Se o retém não puder cobrir a função afetada ou também estiver indisponível, a substituição deverá seguir fila própria ou regra formal previamente estabelecida, para evitar decisão subjetiva no caso concreto.

## 18. Trocas voluntárias após publicação

Após a publicação da escala, trocas de serviço solicitadas voluntariamente pelos militares envolvidos poderão ser lançadas manualmente na planilha final.

A troca manual deverá alterar apenas as colunas visíveis da planilha `Escala`:

- `analista_dia`;
- `operador_dia`;
- `analista_noite`.
- `retem`.

As colunas ocultas de posição original não deverão ser alteradas:

- `grupo_original`;
- `analista_dia_original`;
- `operador_dia_original`;
- `analista_noite_original`.

Para fins de compensação do mês seguinte, a troca voluntária não será considerada. O saldo será calculado pela posição original da escala, preservada nas colunas ocultas.

Caso, excepcionalmente, a autoridade responsável determine que uma troca conte para fins de saldo, o saldo deverá ser gerado com a opção `--contar-trocas`.

## 19. Transparência e estabilidade dos critérios

Os critérios devem ser conhecidos antes da confecção da escala.

Nenhum critério deve ser criado ou alterado para resolver caso individual já ocorrido ou previsível dentro do ciclo em andamento.

Qualquer alteração de regra deverá ser registrada formalmente e aplicada apenas a ciclos futuros.

## 20. Arquivos utilizados

Os arquivos utilizados no processo são:

- `pessoas_ausencias.csv`: base de integrantes, antiguidade e ausências;
- `feriados.csv`: base de feriados considerados na classificação dos dias;
- `escala_servico.py`: script que aplica os critérios e gera a escala;
- `escala_ano_mes.xlsx`: arquivo de escala gerado para o mês escolhido;
- `saldo_ano_mes.xlsx`: arquivo de saldo de serviços e créditos de compensação;
- `detalhe_ano_mes_final.xlsx`: detalhe mensal formatado, quando solicitado;
- `detalhe_ano_mes_final.pdf`: versão opcional em PDF de página única do detalhe mensal, quando solicitada;
- `saldo_bimestre_ano_mes_mes.xlsx`: arquivo consolidado com dois meses de contagem.

Quando existirem na pasta, os arquivos do mês anterior serão considerados automaticamente.

Exemplo: ao gerar junho de 2026, o script procurará:

- `escala_2026_05.xlsx`;
- `saldo_2026_05.xlsx`.

Arquivos `.csv` antigos continuam podendo ser lidos quando informados manualmente ou quando não houver arquivo `.xlsx` correspondente.

## 21. Comando padrão

Para gerar a escala mensal, utilizar:

```bash
python3 escala_servico.py --ano 2026 --mes 5
```

Para informar outro arquivo de dados ou outro nome de saída:

```bash
python3 escala_servico.py --ano 2026 --mes 5 --dados pessoas_ausencias.csv --feriados feriados.csv --saida escala_2026_05.xlsx --saida-saldo saldo_2026_05.xlsx
```

Para informar manualmente a escala e o saldo do mês anterior:

```bash
python3 escala_servico.py --ano 2026 --mes 6 --escala-anterior escala_2026_05.xlsx --saldo-anterior saldo_2026_05.xlsx
```

Para gerar saldo a partir da escala publicada, ignorando trocas voluntárias registradas manualmente:

```bash
python3 escala_servico.py --ano 2026 --mes 5 --dados pessoas_ausencias.csv --saldo-por-escala escala_2026_05.xlsx --saida-saldo saldo_2026_05.xlsx
```

Para importar uma tabela antiga apenas para saldo:

```bash
python3 escala_servico.py --ano 2026 --mes 5 --dados pessoas_ausencias.csv --importar-legado escala_2026_05a.csv --saida-saldo saldo_2026_05.xlsx
```

Para gerar o segundo mês do bimestre sem compensação:

```bash
python3 escala_servico.py --ano 2026 --mes 6 --dados pessoas_ausencias.csv --sem-compensacao --sem-escala-anterior --saida escala_2026_06.xlsx --saida-saldo saldo_2026_06.xlsx
```

Para consolidar os dois meses:

```bash
python3 escala_servico.py --ano 2026 --mes 6 --dados pessoas_ausencias.csv --saldo-bimestre saldo_2026_05.xlsx saldo_2026_06.xlsx --saida-saldo saldo_bimestre_2026_05_06.xlsx
```

Para aplicar a compensação no terceiro mês:

```bash
python3 escala_servico.py --ano 2026 --mes 7 --dados pessoas_ausencias.csv --escala-anterior escala_2026_06.xlsx --saldo-anterior saldo_bimestre_2026_05_06.xlsx --saida escala_2026_07.xlsx --saida-saldo saldo_2026_07.xlsx
```
