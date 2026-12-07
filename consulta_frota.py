"""Consulta de KM de frota a partir de uma planilha Excel.

Simula, no terminal, o fluxo de consulta que era feito por mensagem
(WhatsApp) em uma operação de logística: a pessoa digitava a matrícula
ou o código da frota e recebia de volta os registros e o KM acumulado
do período de faturamento — que vai do dia 10 de um mês ao dia 09 do
mês seguinte.

Uso interativo (menu):
    python consulta_frota.py

Uso direto (sem menu):
    python consulta_frota.py --matricula ABC-1234
    python consulta_frota.py --frota 101 --data 2026-11-05
    python consulta_frota.py --matricula ABC-1234 --exportar resultado

A planilha padrão é dados/frota_exemplo.xlsx (gere com gerar_planilha.py).
"""

import argparse
from datetime import date, timedelta

from openpyxl import Workbook, load_workbook

PLANILHA_PADRAO = "dados/frota_exemplo.xlsx"
COLUNAS = ["matricula", "frota", "km", "data"]


# --------------------------- Leitura da planilha ---------------------------

def carregar_registros(caminho: str) -> list[dict]:
    """Lê a planilha e devolve uma lista de registros.

    Cada registro é um dicionário: {"matricula": str, "frota": str,
    "km": float, "data": datetime.date}.
    Linhas vazias ou com data inválida são ignoradas.
    """
    wb = load_workbook(caminho, data_only=True)
    ws = wb.active
    registros = []
    for linha in ws.iter_rows(min_row=2, values_only=True):
        if not linha or linha[0] is None:
            continue
        matricula, frota, km, data = linha[0], linha[1], linha[2], linha[3]
        # A data pode vir como datetime (célula de data do Excel) ou texto
        if hasattr(data, "date"):
            data = data.date()
        elif isinstance(data, str):
            try:
                data = date.fromisoformat(data)
            except ValueError:
                continue
        registros.append(
            {
                "matricula": str(matricula).strip().upper(),
                "frota": str(frota).strip(),
                "km": float(km or 0),
                "data": data,
            }
        )
    registros.sort(key=lambda r: r["data"])
    return registros


# ------------------------------- Consultas -------------------------------

def consultar_por_matricula(registros: list[dict], matricula: str) -> list[dict]:
    """Todos os registros de uma matrícula, em ordem de data."""
    alvo = matricula.strip().upper()
    return [r for r in registros if r["matricula"] == alvo]


def consultar_por_frota(registros: list[dict], frota: str) -> list[dict]:
    """Todos os registros de um código de frota, em ordem de data."""
    alvo = frota.strip()
    return [r for r in registros if r["frota"] == alvo]


def periodo_10_09(data_ref: date) -> tuple[date, date]:
    """Período de faturamento (dia 10 ao dia 09) que contém a data.

    Exemplos:
        05/11/2026 -> 10/10/2026 a 09/11/2026
        10/11/2026 -> 10/11/2026 a 09/12/2026
    """
    if data_ref.day >= 10:
        inicio = date(data_ref.year, data_ref.month, 10)
    else:
        # Dia 01 a 09: o período começou no dia 10 do mês anterior
        primeiro_deste_mes = date(data_ref.year, data_ref.month, 1)
        ultimo_mes_anterior = primeiro_deste_mes - timedelta(days=1)
        inicio = date(ultimo_mes_anterior.year, ultimo_mes_anterior.month, 10)
    # O período termina no dia 09 do mês seguinte ao do início
    if inicio.month == 12:
        fim = date(inicio.year + 1, 1, 9)
    else:
        fim = date(inicio.year, inicio.month + 1, 9)
    return inicio, fim


def acumulado_periodo(
    registros: list[dict], data_ref: date, matricula: str | None = None
) -> tuple[date, date, float, list[dict]]:
    """Soma o KM do período 10→09 da data de referência.

    Retorna (início, fim, total_km, registros do período). Se uma
    matrícula for informada, considera só os registros dela.
    """
    inicio, fim = periodo_10_09(data_ref)
    selecionados = [
        r for r in registros
        if inicio <= r["data"] <= fim
        and (matricula is None or r["matricula"] == matricula.strip().upper())
    ]
    total = sum(r["km"] for r in selecionados)
    return inicio, fim, total, selecionados


# ------------------------- Formatação (estilo WhatsApp) -------------------------

def formatar_consulta(registros: list[dict], titulo: str) -> str:
    """Monta a resposta em texto, no formato de uma mensagem de WhatsApp."""
    if not registros:
        return f"*{titulo}*\nNenhum registro encontrado."
    linhas = [f"*{titulo}*", ""]
    total = 0.0
    for r in registros:
        linhas.append(f"{r['data'].strftime('%d/%m/%Y')} — Frota {r['frota']} — {r['km']:.0f} km")
        total += r["km"]
    linhas.append("")
    linhas.append(f"*Total: {total:.0f} km* ({len(registros)} registros)")
    return "\n".join(linhas)


def formatar_acumulado(matricula: str, inicio: date, fim: date, total: float, qtd: int) -> str:
    """Mensagem com o KM acumulado do período 10→09."""
    return (
        f"*Acumulado do período — Matrícula {matricula}*\n"
        f"Período: {inicio.strftime('%d/%m/%Y')} a {fim.strftime('%d/%m/%Y')}\n"
        f"Registros: {qtd}\n"
        f"*KM acumulado: {total:.0f} km*"
    )


# ------------------------------- Exportação -------------------------------

def exportar_resultado(registros: list[dict], caminho_base: str) -> tuple[str, str]:
    """Exporta os registros para .xlsx e .txt. Retorna os dois caminhos."""
    caminho_xlsx = caminho_base + ".xlsx"
    caminho_txt = caminho_base + ".txt"

    wb = Workbook()
    ws = wb.active
    ws.title = "Consulta"
    ws.append(COLUNAS)
    for r in registros:
        ws.append([r["matricula"], r["frota"], r["km"], r["data"].isoformat()])
    wb.save(caminho_xlsx)

    with open(caminho_txt, "w", encoding="utf-8") as arq:
        arq.write(formatar_consulta(registros, "Resultado da consulta exportada"))
    return caminho_xlsx, caminho_txt


# --------------------------------- Menu CLI ---------------------------------

def menu(registros: list[dict]) -> None:
    """Menu interativo de consultas no terminal."""
    print("\n=== Consulta de Frota (matrícula / frota / período) ===")
    print("1 - Consultar por matrícula")
    print("2 - Consultar por frota")
    print("3 - KM acumulado do período (dia 10 ao dia 09)")
    print("4 - Exportar última consulta")
    print("0 - Sair")

    ultima_consulta: list[dict] = []
    while True:
        opcao = input("\nEscolha uma opção: ").strip()
        if opcao == "0":
            print("Encerrando. Até mais!")
            break
        elif opcao == "1":
            matricula = input("Matrícula: ")
            ultima_consulta = consultar_por_matricula(registros, matricula)
            print("\n" + formatar_consulta(ultima_consulta, f"Consulta — Matrícula {matricula.strip().upper()}"))
        elif opcao == "2":
            frota = input("Código da frota: ")
            ultima_consulta = consultar_por_frota(registros, frota)
            print("\n" + formatar_consulta(ultima_consulta, f"Consulta — Frota {frota.strip()}"))
        elif opcao == "3":
            matricula = input("Matrícula: ")
            texto_data = input("Data de referência (AAAA-MM-DD) ou Enter para hoje: ").strip()
            data_ref = date.fromisoformat(texto_data) if texto_data else date.today()
            inicio, fim, total, selecionados = acumulado_periodo(registros, data_ref, matricula)
            ultima_consulta = selecionados
            print("\n" + formatar_acumulado(matricula.strip().upper(), inicio, fim, total, len(selecionados)))
        elif opcao == "4":
            if not ultima_consulta:
                print("Faça uma consulta antes de exportar.")
            else:
                nome = input("Nome do arquivo (sem extensão) [resultado]: ").strip() or "resultado"
                xlsx, txt = exportar_resultado(ultima_consulta, nome)
                print(f"Exportado para: {xlsx} e {txt}")
        else:
            print("Opção inválida, tente de novo.")


def main() -> None:
    parser = argparse.ArgumentParser(description="Consulta de KM de frota a partir de planilha Excel.")
    parser.add_argument("--planilha", default=PLANILHA_PADRAO, help="Caminho da planilha .xlsx")
    parser.add_argument("--matricula", help="Consultar direto por matrícula (sem abrir o menu)")
    parser.add_argument("--frota", help="Consultar direto por código de frota (sem abrir o menu)")
    parser.add_argument("--data", help="Data de referência do período 10→09 (AAAA-MM-DD)")
    parser.add_argument("--exportar", help="Exporta o resultado para este nome base (.xlsx e .txt)")
    args = parser.parse_args()

    registros = carregar_registros(args.planilha)

    # Sem argumentos de consulta, abre o menu interativo
    if not args.matricula and not args.frota:
        menu(registros)
        return

    if args.matricula:
        resultado = consultar_por_matricula(registros, args.matricula)
        print(formatar_consulta(resultado, f"Consulta — Matrícula {args.matricula.strip().upper()}"))
        if args.data:
            data_ref = date.fromisoformat(args.data)
            inicio, fim, total, selecionados = acumulado_periodo(registros, data_ref, args.matricula)
            resultado = selecionados
            print("\n" + formatar_acumulado(args.matricula.strip().upper(), inicio, fim, total, len(selecionados)))
    else:
        resultado = consultar_por_frota(registros, args.frota)
        print(formatar_consulta(resultado, f"Consulta — Frota {args.frota.strip()}"))

    if args.exportar:
        xlsx, txt = exportar_resultado(resultado, args.exportar)
        print(f"\nExportado para: {xlsx} e {txt}")


if __name__ == "__main__":
    main()
