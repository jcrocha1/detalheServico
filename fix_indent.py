import sys
with open('detalhe.py', 'r') as f:
    lines = f.readlines()

start = -1
end = -1
for i, line in enumerate(lines):
    if "if deve_balancear_pessoas_padrao:" in line:
        start = i
    if "feriados = carregar_feriados(feriados_arquivo)" in line:
        end = i
        break

if start != -1 and end != -1:
    new_lines = """    if deve_balancear_pessoas_padrao:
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
"""
    lines[start:end] = [new_lines]
    with open('detalhe.py', 'w') as f:
        f.writelines(lines)
