"""Testes das funções de consulta e do cálculo do período 10→09."""

import sys
from datetime import date
from pathlib import Path

# Permite importar os módulos da raiz do projeto
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from consulta_frota import (  # noqa: E402
    acumulado_periodo,
    consultar_por_frota,
    consultar_por_matricula,
    periodo_10_09,
)

REGISTROS = [
    {"matricula": "ABC-1234", "frota": "101", "km": 100.0, "data": date(2026, 10, 10)},
    {"matricula": "ABC-1234", "frota": "101", "km": 200.0, "data": date(2026, 11, 9)},
    {"matricula": "ABC-1234", "frota": "101", "km": 300.0, "data": date(2026, 11, 10)},
    {"matricula": "DEF-5678", "frota": "102", "km": 50.0, "data": date(2026, 10, 20)},
]


def test_periodo_dia_antes_do_10():
    inicio, fim = periodo_10_09(date(2026, 11, 5))
    assert inicio == date(2026, 10, 10)
    assert fim == date(2026, 11, 9)


def test_periodo_a_partir_do_dia_10():
    inicio, fim = periodo_10_09(date(2026, 11, 10))
    assert inicio == date(2026, 11, 10)
    assert fim == date(2026, 12, 9)


def test_periodo_virada_de_ano():
    inicio, fim = periodo_10_09(date(2026, 1, 5))
    assert inicio == date(2025, 12, 10)
    assert fim == date(2026, 1, 9)


def test_consulta_por_matricula_ignora_minusculas():
    resultado = consultar_por_matricula(REGISTROS, "abc-1234")
    assert len(resultado) == 3


def test_consulta_por_frota():
    resultado = consultar_por_frota(REGISTROS, "102")
    assert len(resultado) == 1
    assert resultado[0]["matricula"] == "DEF-5678"


def test_acumulado_periodo_soma_so_o_periodo():
    # Referência 05/11/2026 -> período 10/10 a 09/11: entram 100 + 200, não os 300 do dia 10/11
    inicio, fim, total, selecionados = acumulado_periodo(REGISTROS, date(2026, 11, 5), "ABC-1234")
    assert (inicio, fim) == (date(2026, 10, 10), date(2026, 11, 9))
    assert total == 300.0
    assert len(selecionados) == 2
