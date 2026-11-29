# 💰 Dashboard Financeiro — Excel + Power BI

🇧🇷 Português · [🇺🇸 English](README.en.md)

Dashboard de acompanhamento financeiro de uma empresa fictícia com 4 unidades: **receita, despesa, lucro, margem e atingimento de meta**, mês a mês, com filtro por unidade.

![Prévia do dashboard](outputs/dashboard_previa.png)

## 🖥️ Demo interativa
**[Abrir a demo →](https://ailtoncastro22.github.io/demos/financeiro.html)**: versão web do dashboard, com filtro por unidade e período, DRE × meta e simulador de cenários.

Para gerar localmente: `python src/dashboard_web.py` cria [`outputs/dashboard.html`](outputs/dashboard.html), um HTML autocontido que abre direto no navegador.

## 🎯 Desafio
A diretoria recebia os números em planilhas soltas e levava dias para saber se a meta do mês foi batida. O objetivo é **uma visão única, atualizada automaticamente** a partir da base de lançamentos.

## 🧩 O que tem no Excel ([`outputs/dashboard_financeiro.xlsx`](outputs/dashboard_financeiro.xlsx))
- Aba **Dados**: 336 lançamentos em uma *Tabela estruturada* (`Lancamentos`) — basta colar novas linhas que tudo se atualiza
- Aba **Dashboard**:
  - 5 cartões de KPI com fórmulas `SOMASES` (`SUMIFS`) sobre a tabela
  - **Filtro por unidade** na célula F3 (`*` = todas, ou ex.: `Curitiba`)
  - Tabela mensal com margem e % de atingimento da meta
  - **Formatação condicional**: verde quando bate a meta, vermelho quando não
  - Gráficos de linha (receita × despesa) e colunas (lucro)

## 📈 Resultados (2025, todas as unidades)
| Receita | Despesa | Lucro | Margem | Meta |
|---|---|---|---|---|
| R$ 18,9 mi | R$ 11,9 mi | R$ 7,0 mi | 37,0% | 101,5% |

## 📊 Power BI
O guia [`POWERBI.md`](POWERBI.md) traz o passo a passo para recriar o dashboard no Power BI, com **modelo de calendário e medidas DAX** (YTD, mês anterior, variação MoM).

## ▶️ Como rodar
```bash
pip install -r requirements.txt
python src/gerar_dashboard.py
```
Gera `data/lancamentos.csv`, `outputs/dashboard_financeiro.xlsx` e `outputs/dashboard_previa.png`.

## 🛠️ Tecnologias
Excel (SOMASES, Tabelas, formatação condicional, gráficos) · Power BI (DAX) · Python (pandas, openpyxl, matplotlib)
