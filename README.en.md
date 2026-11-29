# 💰 Financial Dashboard — Excel + Power BI

[🇧🇷 Português](README.md) · 🇺🇸 English

Financial tracking dashboard for a fictitious company with 4 business units: **revenue, expenses, profit, margin and target achievement**, month by month, with a filter by unit.

![Dashboard preview](outputs/dashboard_previa.png)

## 🖥️ Interactive demo
**[Open the demo →](https://ailtoncastro22.github.io/demos/financeiro.html?lang=en)** (in English, with a PT/EN switch): web version of the dashboard, with filters by unit and period, income statement × target and a scenario simulator.

To build it locally: `python src/dashboard_web.py` creates [`outputs/dashboard.html`](outputs/dashboard.html), a self-contained HTML file that opens straight in the browser.

## 🎯 Challenge
Management received the numbers in loose spreadsheets and took days to find out whether the monthly target had been met. The goal is **a single view, updated automatically** from the transactions table.

## 🧩 What is in the Excel file ([`outputs/dashboard_financeiro.xlsx`](outputs/dashboard_financeiro.xlsx))
- **Dados** (data) sheet: 336 transactions in a *structured Table* (`Lancamentos`): paste new rows and everything updates
- **Dashboard** sheet:
  - 5 KPI cards with `SUMIFS` formulas over the table
  - **Filter by unit** in cell F3 (`*` = all, or e.g. `Curitiba`)
  - Monthly table with margin and % of target achieved
  - **Conditional formatting**: green when the target is met, red when it is not
  - Line chart (revenue × expenses) and column chart (profit)

## 📈 Results (2025, all units)
| Revenue | Expenses | Profit | Margin | Target |
|---|---|---|---|---|
| R$ 18.9 million | R$ 11.9 million | R$ 7.0 million | 37.0% | 101.5% |

## 📊 Power BI
The guide [`POWERBI.md`](POWERBI.md) (in Portuguese) walks through rebuilding the dashboard in Power BI, with a **calendar model and DAX measures** (YTD, previous month, month-over-month change).

## ▶️ How to run
```bash
pip install -r requirements.txt
python src/gerar_dashboard.py
```
It creates `data/lancamentos.csv`, `outputs/dashboard_financeiro.xlsx` and `outputs/dashboard_previa.png`.

## 🛠️ Technologies
Excel (SUMIFS, Tables, conditional formatting, charts) · Power BI (DAX) · Python (pandas, openpyxl, matplotlib)

> The code and the static charts and maps are in Portuguese, the language of the original audience; the interactive demo can be switched to English, and this page summarizes the project in English.
