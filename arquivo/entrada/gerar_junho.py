#!/usr/bin/env python3
"""Atalho para gerar o detalhe de junho/2026.

Uso:
    python3 gerar_junho.py
"""

from __future__ import annotations

import os
import sys
from pathlib import Path


BASE = Path(__file__).resolve().parent

ARQUIVOS_OBRIGATORIOS = (
    "escala_servico.py",
    "pessoas.csv",
    "ausencias.csv",
    "feriados.csv",
    "detalhe_2026_05_final.xlsx",
)

def main() -> None:
    os.chdir(BASE)
    validar_arquivos()

    import escala_servico

    sys.argv = [
        "escala_servico.py",
        "--ano",
        "2026",
        "--mes",
        "6",
        "--detalhe-anterior",
        "detalhe_2026_05_final.xlsx",
        "--grupo-inicial",
        "A",
        "--saida-saldo",
        "saldo_2026_06_detalhe.csv",
        "--saida-detalhe",
        "detalhe_2026_06_final.xlsx",
        "--saida-detalhe-csv",
        "detalhe_2026_06_final.csv",
    ]
    escala_servico.main()


def validar_arquivos() -> None:
    faltando = [nome for nome in ARQUIVOS_OBRIGATORIOS if not (BASE / nome).exists()]
    if faltando:
        lista = "\n".join(f"- {nome}" for nome in faltando)
        raise SystemExit(f"Arquivos obrigatórios ausentes:\n{lista}")


if __name__ == "__main__":
    main()
