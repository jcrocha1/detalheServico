# Gerador de detalhe de serviço

## Requisitos

- Python 3.7 ou superior.
- Arquivos do projeto na mesma pasta.

Instale as bibliotecas:

```bash
python3 -m pip install -r requirements.txt
```

## Arquivos necessários

Para gerar o detalhe de junho/2026 com o comando completo, mantenha estes arquivos na mesma pasta:

- `escala_servico.py`
- `requirements.txt`
- `pessoas_ausencias.csv`
- `feriados.csv`
- `detalhe_2026_05_final.xlsx`

Para usar o comando simples, transporte também:

- `gerar_junho.py`

Esse arquivo é apenas um atalho para não precisar digitar o comando completo.

O modelo visual do detalhe já está incorporado ao `escala_servico.py`; não é mais obrigatório transportar `detalhe_2026_06_final_modelo.xlsx`.

## Comando simples

```bash
python3 gerar_junho.py
```

Esse comando gera:

- `detalhe_2026_06_final.xlsx`
- `detalhe_2026_06_final.csv`
- `saldo_2026_06_detalhe.csv`
- `saldo_2026_05_detalhe.xlsx`

Junho/2026 começa no Grupo A, por ser a primeira escala com grupos.

## Comando completo sem atalho

Se preferir transportar apenas `escala_servico.py` e rodar diretamente, use:

```bash
python3 escala_servico.py --ano 2026 --mes 6 --detalhe-anterior detalhe_2026_05_final.xlsx --grupo-inicial A --saida-saldo saldo_2026_06_detalhe.csv --saida-detalhe detalhe_2026_06_final.xlsx --saida-detalhe-csv detalhe_2026_06_final.csv
```

## PDF

O PDF não é gerado automaticamente. Se precisar, use o comando completo com:

```bash
--saida-detalhe-pdf detalhe_2026_06_final.pdf
```

Para PDF, instale também:

```bash
python3 -m pip install reportlab
```
