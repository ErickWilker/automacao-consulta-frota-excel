# Automação de Consulta de Frota via Excel

Script em **Python + openpyxl** que lê uma planilha de controle de frota e responde consultas de KM por matrícula ou por frota, com o **acumulado do período de faturamento (do dia 10 ao dia 09)** — simulando no terminal o fluxo de consulta que era feito por mensagens de WhatsApp.

## O problema real que resolve

Na operação de logística, o controle de KM da frota ficava em uma planilha (matrícula, frota, KM e data) e, toda vez que alguém precisava de uma informação, o processo era manual: abrir a planilha, filtrar o veículo, somar os valores do período e responder a mensagem. Isso tomava tempo e era sujeito a erro — principalmente no cálculo do período, que **não é o mês fechado**: o faturamento vai do **dia 10 de um mês ao dia 09 do mês seguinte**.

Este script automatiza exatamente esse fluxo:

1. A planilha é carregada uma única vez;
2. A consulta é feita digitando só a **matrícula** ou o **código da frota**;
3. A resposta já vem formatada como mensagem (pronta para copiar e enviar);
4. O **acumulado do período 10→09** é calculado automaticamente, sem somar linha por linha;
5. O resultado pode ser **exportado** em nova planilha (`.xlsx`) e em texto (`.txt`).

## Tecnologias

- **Python 3.11+** (biblioteca padrão para datas e argumentos de linha de comando)
- **openpyxl** — leitura e escrita de planilhas `.xlsx`
- **Pytest** — testes automatizados

## Estrutura do projeto

```
automacao-consulta-frota-excel/
├── consulta_frota.py    # Programa principal: consultas, período 10→09, menu e exportação
├── gerar_planilha.py    # Gera a planilha de exemplo com dados fictícios
├── dados/
│   └── frota_exemplo.xlsx   # Planilha gerada (matrícula, frota, km, data)
├── tests/
│   └── test_consulta.py     # Testes das consultas e do cálculo do período
├── requirements.txt
└── README.md
```

## Como rodar

```bash
# 1. Clonar o repositório
git clone https://github.com/ErickWilker/automacao-consulta-frota-excel.git
cd automacao-consulta-frota-excel

# 2. Instalar a dependência
pip install -r requirements.txt

# 3. Gerar a planilha de exemplo
python gerar_planilha.py

# 4. Abrir o menu de consultas
python consulta_frota.py
```

## Exemplos de uso

**Menu interativo**

```
=== Consulta de Frota (matrícula / frota / período) ===
1 - Consultar por matrícula
2 - Consultar por frota
3 - KM acumulado do período (dia 10 ao dia 09)
4 - Exportar última consulta
0 - Sair
```

**Consulta direta, sem menu**

```bash
# Todos os registros de uma matrícula
python consulta_frota.py --matricula ABC-1234

# Registros de um código de frota
python consulta_frota.py --frota 101

# Consulta + acumulado do período que contém a data informada
python consulta_frota.py --matricula ABC-1234 --data 2026-11-05

# Consulta já exportando o resultado (.xlsx e .txt)
python consulta_frota.py --frota 102 --exportar resultado
```

**Exemplo de resposta (formato de mensagem)**

```
*Acumulado do período — Matrícula ABC-1234*
Período: 10/10/2026 a 09/11/2026
Registros: 31
*KM acumulado: 5901 km*
```

## Como funciona o período 10→09

| Data de referência | Início do período | Fim do período |
|---|---|---|
| 05/11/2026 | 10/10/2026 | 09/11/2026 |
| 10/11/2026 | 10/11/2026 | 09/12/2026 |
| 05/01/2026 | 10/12/2025 | 09/01/2026 |

A função `periodo_10_09()` cuida de todos os casos, inclusive a virada de ano, e é coberta por testes.

## Formato da planilha

A primeira linha é o cabeçalho e cada linha seguinte é um registro diário:

| matricula | frota | km | data |
|---|---|---|---|
| ABC-1234 | 101 | 180 | 2026-10-10 |
| DEF-5678 | 102 | 240 | 2026-10-10 |

> Os dados da planilha de exemplo são fictícios e gerados pelo `gerar_planilha.py` (sempre os mesmos valores, para facilitar testes e demonstração).

## Testes

```bash
pytest -q
```

## Funcionalidades

- [x] Leitura de planilha Excel com matrícula, frota, KM e data
- [x] Consulta por matrícula e por código de frota
- [x] Acumulado de KM por período de faturamento (dia 10 ao dia 09)
- [x] Resposta formatada como mensagem, pronta para copiar
- [x] Menu interativo no terminal e modo direto por argumentos
- [x] Exportação do resultado em `.xlsx` e `.txt`
- [x] Gerador de planilha de exemplo com dados fictícios

## Próximos passos

- Integração real com a API do WhatsApp Business para responder automaticamente
- Leitura de várias planilhas (uma por mês) de forma consolidada
- Alerta automático de veículos sem registro em um dia
- Interface simples em página web reaproveitando as mesmas funções

---

Desenvolvido por **Erick Wilker** — a partir de um problema real vivido na operação de logística, resolvido com automação em Python.
