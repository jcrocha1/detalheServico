# Tábuas de Decisão Atuais

## I. Preparação do mês

1. Carregar `grupo_AAAA_MM.csv`; se não existir, usar `grupo_fixo.csv`.
2. Carregar ausências, restrições e feriados.
3. Determinar o primeiro grupo pela continuidade da escala anterior.
4. Simular todos os dias para confirmar AN, AD, OD e RETÉM.
5. Se necessário, remanejar pessoal e salvar `grupo_AAAA_MM.csv`.
6. Se ainda houver dia sem quatro aptos, interromper e informar as datas.

## II. Escolha do grupo

```text
A -> B -> C -> A...
```

Ausências e restrições não mudam essa sequência.

## III. Filtros eliminatórios

Para o dia analisado:

1. considerar somente o grupo responsável;
2. excluir ausentes, incluindo a véspera e o dia seguinte, em dias corridos;
3. proteger também os fins de semana e feriados adjacentes às férias;
4. reservar os acompanhamentos de retorno nas passagens aptas do grupo,
   aproveitando as marcações existentes (90 a 179 dias exigem um, 180 ou mais
   exigem dois em datas distintas);
5. excluir de titular e RETÉM quem acompanha naquele dia ou ainda não concluiu
   os acompanhamentos obrigatórios;
6. aplicar restrições válidas naquela data e rejeitar funções incompatíveis.

## IV. Escolha dos titulares

O programa testa AN, AD e OD em conjunto.

Ordem dos critérios:

```text
menor desigualdade no total acumulado
-> melhor distribuição entre AN, AD e OD
-> menor carga nas funções atribuídas
-> antiguidade
-> nome
```

Total acumulado:

```text
serviços do saldo anterior + serviços já dados no mês
```

Quem deu mais serviços tende a folgar.

No empate de carga, preserva-se o mais antigo e escala-se o mais moderno.

## V. Restrições por período

- `so_diurno`: AD ou OD;
- `so_noturno`: somente AN;
- `so_analista`: AN ou AD;
- `so_operador`: somente OD;
- `so_dia_semana`: somente dia de semana;
- `so_fim_semana_feriado`: somente fim de semana ou feriado.

A restrição vale somente entre `inicio` e `fim`. Depois da data final, a
pessoa volta a concorrer normalmente.

## VI. Escolha do RETÉM

1. usar somente folgado apto do próprio grupo;
2. preferir quem possa cobrir as três funções;
3. depois, quem possa cobrir ao menos uma;
4. menor total acumulado;
5. preservar o mais antigo no empate.

O RETÉM não conta como serviço.

## VII. Atualização

Após o dia:

1. somar um serviço a cada titular;
2. somar a função correspondente;
3. somar a categoria do dia;
4. usar a nova contagem na decisão seguinte.

## VIII. Resumo

```text
grupo
-> disponibilidade
-> restrições da data
-> combinações válidas de AN/AD/OD
-> equilíbrio do total
-> equilíbrio das funções
-> antiguidade
-> RETÉM
```

