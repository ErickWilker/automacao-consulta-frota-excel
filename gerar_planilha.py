"""Gera a planilha de exemplo `dados/frota_exemplo.xlsx`.

Os dados são fictícios, mas seguem o formato real usado na operação:
uma linha por veículo por dia, com matrícula, código da frota, KM
rodado no dia e a data. Os valores são determinísticos (sem sorteio),
para a planilha gerada ser sempre a mesma.

Uso:
    python gerar_planilha.py
    python gerar_planilha.py --saida dados/minha_frota.xlsx
"""

import argparse
from datetime import date, timedelta

from openpyxl import Workbook

# (matrícula/placa, código da frota, KM base diário)
VEICULOS = [
    ("ABC-1234", "101", 180),
    ("DEF-5678", "102", 240),
    ("GHI-9012", "103", 120),
]

DATA_INICIO = date(2026, 10, 10)  # início de um período 10→09
DIAS = 47                          # cobre mais de um período completo


def gerar_linhas() -> list[list]:
    """Monta as linhas da planilha (cabeçalho + registros diários)."""
    linhas = [["matricula", "frota", "km", "data"]]
    for indice_veiculo, (matricula, frota, km_base) in enumerate(VEICULOS):
        for dia in range(DIAS):
            data = DATA_INICIO + timedelta(days=dia)
            # Variação simples e previsível do KM de um dia para outro
            km = km_base + ((dia * 7 + indice_veiculo * 13) % 60)
            # Domingo: operação reduzida (metade do KM, arredondado)
            if data.weekday() == 6:
                km = km // 2
            linhas.append([matricula, frota, km, data.isoformat()])
    return linhas


def main() -> None:
    parser = argparse.ArgumentParser(description="Gera a planilha de exemplo da frota.")
    parser.add_argument("--saida", default="dados/frota_exemplo.xlsx", help="Caminho do .xlsx gerado")
    args = parser.parse_args()

    import os

    os.makedirs(os.path.dirname(args.saida) or ".", exist_ok=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "Frota"
    for linha in gerar_linhas():
        ws.append(linha)
    wb.save(args.saida)
    print(f"Planilha gerada: {args.saida} ({DIAS} dias x {len(VEICULOS)} veículos)")


if __name__ == "__main__":
    main()
