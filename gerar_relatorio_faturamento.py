"""
Gerador de Extrato para Faturamento - MEC (linha de comando)
==============================================================

Lê um extrato bruto e gera o relatório de faturamento em .xlsx.
Toda a lógica está em faturamento_lib.py (compartilhada com o app.py).

COMO USAR
---------
1) Instale as dependências (uma vez só):
       pip install pandas openpyxl

2) Rode no terminal:
       python gerar_relatorio_faturamento.py "extrato.xlsx" "Extrato_Faturamento.xlsx"

   Se não informar o segundo argumento, o padrão é
   "Extrato_Faturamento_MEC.xlsx" na mesma pasta.

Dica: se preferir uma interface web (upload/download no navegador), use o
app.py (veja LEIA-ME_App_Web.txt).
"""

import sys
from pathlib import Path

from faturamento_lib import gerar_relatorio


def main():
    if len(sys.argv) < 2:
        print('Uso: python gerar_relatorio_faturamento.py "extrato_entrada.xlsx" ["saida.xlsx"]')
        sys.exit(1)

    entrada = sys.argv[1]
    saida = sys.argv[2] if len(sys.argv) > 2 else "Extrato_Faturamento_MEC.xlsx"

    if not Path(entrada).exists():
        print(f"Arquivo não encontrado: {entrada}")
        sys.exit(1)

    def progresso(frac, msg):
        print(f"[{frac*100:5.1f}%] {msg}")

    print(f"Lendo {entrada} ...")
    _df, xlsx_bytes, resumo = gerar_relatorio(entrada, progresso=progresso)

    Path(saida).write_bytes(xlsx_bytes)

    print()
    print(f"{resumo['linhas']:,} linhas / {resumo['protocolos']:,} protocolos processados.")
    print(f"Faturável: {resumo['faturaveis_sim']:,} linhas | Não faturável: {resumo['faturaveis_nao']:,} linhas")
    print(f"Protocolos multicanal: {resumo['protocolos_multicanal']} | multiunidade: {resumo['protocolos_multiunidade']}")
    print(f"Arquivo salvo em: {saida}")


if __name__ == "__main__":
    main()
