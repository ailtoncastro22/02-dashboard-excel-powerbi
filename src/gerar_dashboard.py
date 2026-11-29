"""Gera dados financeiros fictícios e monta um dashboard em Excel com fórmulas vivas
(SOMASES, metas, formatação condicional e gráficos). Também exporta um CSV para o Power BI
e uma imagem de prévia do dashboard."""
from pathlib import Path

import matplotlib.pyplot as plt
from matplotlib.ticker import FuncFormatter
import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

import estilo

BASE = Path(__file__).resolve().parents[1]
RNG = np.random.default_rng(7)
MESES = pd.date_range("2025-01-01", "2025-12-01", freq="MS")
UNIDADES = ["São Paulo", "Rio de Janeiro", "Belo Horizonte", "Curitiba"]
CONTAS = {  # tipo, valor mensal base por unidade
    "Vendas de produtos": ("Receita", 420_000),
    "Serviços": ("Receita", 110_000),
    "Folha de pagamento": ("Despesa", 190_000),
    "Aluguel": ("Despesa", 45_000),
    "Marketing": ("Despesa", 38_000),
    "Logística": ("Despesa", 62_000),
    "Tecnologia": ("Despesa", 25_000),
}

AZUL, AZUL_CLARO, CINZA = "1E3A8A", "DBEAFE", "F3F4F6"


def gerar_lancamentos() -> pd.DataFrame:
    linhas = []
    for i, mes in enumerate(MESES):
        saz = 1 + 0.25 * (mes.month in (11, 12)) - 0.1 * (mes.month in (1, 2))
        for u_idx, unidade in enumerate(UNIDADES):
            porte = [1.0, 0.75, 0.5, 0.45][u_idx]
            for conta, (tipo, base) in CONTAS.items():
                tendencia = 1 + 0.012 * i if tipo == "Receita" else 1 + 0.006 * i
                fator = saz if tipo == "Receita" else 1
                valor = base * porte * tendencia * fator * RNG.normal(1, 0.06)
                meta = base * porte * (1 + 0.01 * i) * fator
                linhas.append((mes.date(), unidade, tipo, conta, round(valor, 2), round(meta, 2)))
    return pd.DataFrame(linhas, columns=["Mes", "Unidade", "Tipo", "Conta", "Valor", "Meta"])


def estilo_cabecalho(cel):
    cel.font = Font(bold=True, color="FFFFFF")
    cel.fill = PatternFill("solid", fgColor=AZUL)
    cel.alignment = Alignment(horizontal="center", vertical="center")


def montar_excel(df: pd.DataFrame, destino: Path) -> None:
    wb = Workbook()
    dash = wb.active
    dash.title = "Dashboard"
    dados = wb.create_sheet("Dados")

    # --- Aba Dados (tabela estruturada) ---
    dados.append(list(df.columns))
    for row in df.itertuples(index=False):
        dados.append(list(row))
    n = len(df) + 1
    tabela = Table(displayName="Lancamentos", ref=f"A1:F{n}")
    tabela.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    dados.add_table(tabela)
    for r in range(2, n + 1):
        dados[f"A{r}"].number_format = "mmm/yyyy"
        dados[f"E{r}"].number_format = dados[f"F{r}"].number_format = '"R$" #,##0'
    for col, w in zip("ABCDEF", (12, 16, 10, 20, 14, 14)):
        dados.column_dimensions[col].width = w

    # --- Dashboard ---
    dash.sheet_view.showGridLines = False
    dash["B2"] = "Dashboard Financeiro 2025"
    dash["B2"].font = Font(size=20, bold=True, color=AZUL)
    dash["B3"] = "Filtro de unidade (digite um nome ou deixe * para todas):"
    dash["B3"].font = Font(italic=True, color="6B7280")
    dash["F3"] = "*"
    dash["F3"].fill = PatternFill("solid", fgColor="FEF3C7")
    dash["F3"].font = Font(bold=True)
    U = "$F$3"

    # Cartões de KPI
    kpis = [
        ("Receita", f'SUMIFS(Lancamentos[Valor],Lancamentos[Tipo],"Receita",Lancamentos[Unidade],{U})'),
        ("Despesa", f'SUMIFS(Lancamentos[Valor],Lancamentos[Tipo],"Despesa",Lancamentos[Unidade],{U})'),
        ("Lucro", "B6-C6"),
        ("Margem", "IFERROR(D6/B6,0)"),
        ("% Meta receita", f'IFERROR(B6/SUMIFS(Lancamentos[Meta],Lancamentos[Tipo],"Receita",Lancamentos[Unidade],{U}),0)'),
    ]
    borda = Border(*(Side(style="thin", color="CBD5E1"),) * 4)
    for i, (nome, formula) in enumerate(kpis):
        col = get_column_letter(2 + i)
        dash[f"{col}5"] = nome
        estilo_cabecalho(dash[f"{col}5"])
        c = dash[f"{col}6"]
        c.value = f"={formula}"
        c.font = Font(size=16, bold=True, color=AZUL)
        c.alignment = Alignment(horizontal="center")
        c.fill = PatternFill("solid", fgColor=AZUL_CLARO)
        c.border = borda
        c.number_format = "0.0%" if nome in ("Margem", "% Meta receita") else '"R$" #,##0.0,," mi"'
        dash.column_dimensions[col].width = 18
    dash.row_dimensions[6].height = 30

    # Tabela mensal
    cab = ["Mês", "Receita", "Despesa", "Lucro", "Margem", "Meta receita", "Atingimento"]
    for j, h in enumerate(cab):
        estilo_cabecalho(dash.cell(row=9, column=2 + j, value=h))
    for i, mes in enumerate(MESES):
        r = 10 + i
        dash.cell(row=r, column=2, value=mes.date()).number_format = "mmm/yy"
        crit = f'Lancamentos[Mes],B{r},Lancamentos[Unidade],{U}'
        dash.cell(row=r, column=3, value=f'=SUMIFS(Lancamentos[Valor],Lancamentos[Tipo],"Receita",{crit})')
        dash.cell(row=r, column=4, value=f'=SUMIFS(Lancamentos[Valor],Lancamentos[Tipo],"Despesa",{crit})')
        dash.cell(row=r, column=5, value=f"=C{r}-D{r}")
        dash.cell(row=r, column=6, value=f"=IFERROR(E{r}/C{r},0)").number_format = "0.0%"
        dash.cell(row=r, column=7, value=f'=SUMIFS(Lancamentos[Meta],Lancamentos[Tipo],"Receita",{crit})')
        dash.cell(row=r, column=8, value=f"=IFERROR(C{r}/G{r},0)").number_format = "0.0%"
        for c in (3, 4, 5, 7):
            dash.cell(row=r, column=c).number_format = '"R$" #,##0'
        if i % 2:
            for c in range(2, 9):
                dash.cell(row=r, column=c).fill = PatternFill("solid", fgColor=CINZA)
    dash.column_dimensions["G"].width = 16
    dash.column_dimensions["H"].width = 14
    faixa = "H10:H21"
    dash.conditional_formatting.add(faixa, CellIsRule(operator="greaterThanOrEqual", formula=["1"],
                                                      font=Font(color="15803D", bold=True)))
    dash.conditional_formatting.add(faixa, CellIsRule(operator="lessThan", formula=["1"],
                                                      font=Font(color="B91C1C", bold=True)))

    # Gráficos
    linha = LineChart()
    linha.title, linha.height, linha.width = "Receita × Despesa por mês", 8, 18
    linha.add_data(Reference(dash, min_col=3, max_col=4, min_row=9, max_row=21), titles_from_data=True)
    linha.set_categories(Reference(dash, min_col=2, min_row=10, max_row=21))
    linha.y_axis.numFmt = '"R$" #,##0,"k"'
    dash.add_chart(linha, "J5")

    barras = BarChart()
    barras.title, barras.height, barras.width = "Lucro mensal", 8, 18
    barras.add_data(Reference(dash, min_col=5, min_row=9, max_row=21), titles_from_data=True)
    barras.set_categories(Reference(dash, min_col=2, min_row=10, max_row=21))
    barras.legend = None
    dash.add_chart(barras, "J22")

    destino.parent.mkdir(exist_ok=True)
    wb.save(destino)


def previa_png(df: pd.DataFrame, destino: Path) -> None:
    """Imagem do dashboard para README/LinkedIn (Excel não renderiza no GitHub). Mesmas cores do Excel."""
    estilo.aplicar()
    n = estilo.numero
    p = df.pivot_table(index="Mes", columns="Tipo", values="Valor", aggfunc="sum")
    p["Lucro"] = p.Receita - p.Despesa
    meta = df[df.Tipo == "Receita"].groupby("Mes").Meta.sum()
    rec, desp = p.Receita.sum(), p.Despesa.sum()
    kpis = [("Receita", f"R$ {n(rec / 1e6, 1)} mi", "#1E3A8A"), ("Despesa", f"R$ {n(desp / 1e6, 1)} mi", "#C2410C"),
            ("Lucro", f"R$ {n((rec - desp) / 1e6, 1)} mi", "#15803D"), ("Margem", f"{n(100 * (rec - desp) / rec, 1)}%", "#1E3A8A"),
            ("Receita / meta", f"{n(100 * rec / meta.sum(), 1)}%", "#15803D" if rec >= meta.sum() else "#C2410C")]

    fig = plt.figure(figsize=(13, 7), facecolor="white")
    fig.text(0.05, 0.95, "Dashboard Financeiro 2025", fontsize=20, fontweight="bold", color="#1E3A8A", va="top")
    fig.text(0.05, 0.895, "Receita, despesa e lucro por mês · valores em reais", fontsize=10.5, color="#64748B", va="top")
    for i, (nome, val, cor) in enumerate(kpis):
        ax = fig.add_axes([0.05 + i * 0.185, 0.7, 0.17, 0.13])
        ax.set_facecolor("#F1F5FD")
        ax.set_xticks([]); ax.set_yticks([]); ax.grid(False)
        for s in ax.spines.values():
            s.set_visible(False)
        ax.axvline(0, color=cor, linewidth=6)
        ax.text(0.1, 0.68, nome.upper(), fontsize=9, color="#64748B", fontweight="bold", transform=ax.transAxes)
        ax.text(0.1, 0.22, val, fontsize=19, fontweight="bold", color=cor, transform=ax.transAxes)
    meses = estilo.MESES
    ax1 = fig.add_axes([0.05, 0.08, 0.42, 0.52])
    ax1.plot(meses, p.Receita / 1e6, marker="o", ms=5, lw=2.5, color="#2563EB", label="Receita")
    ax1.plot(meses, p.Despesa / 1e6, marker="o", ms=5, lw=2.5, color="#EA580C", label="Despesa")
    ax1.plot(meses, meta / 1e6, ls="--", lw=1.5, color="#94A3B8", label="Meta de receita")
    ax1.fill_between(meses, p.Despesa / 1e6, p.Receita / 1e6, color="#2563EB", alpha=0.06)
    ax1.set_title("Receita × despesa", color="#1E3A8A")
    ax1.yaxis.set_major_formatter(FuncFormatter(lambda v, _: f"R$ {n(v, 1)} mi"))
    ax1.legend(loc="upper left")
    ax2 = fig.add_axes([0.55, 0.08, 0.42, 0.52])
    cores = ["#16A34A" if v > 0 else "#DC2626" for v in p.Lucro]
    ax2.bar(meses, p.Lucro / 1e6, color=cores, width=0.7)
    for i, v in enumerate(p.Lucro / 1e6):
        ax2.text(i, v, n(v, 2), ha="center", va="bottom", fontsize=8, color="#334155")
    ax2.set_title("Lucro mensal", color="#1E3A8A")
    ax2.yaxis.set_major_formatter(FuncFormatter(lambda v, _: f"R$ {n(v, 1)} mi"))
    fig.savefig(destino, dpi=150, bbox_inches=None)


def main() -> None:
    df = gerar_lancamentos()
    (BASE / "data").mkdir(exist_ok=True)
    df.to_csv(BASE / "data" / "lancamentos.csv", index=False)
    montar_excel(df, BASE / "outputs" / "dashboard_financeiro.xlsx")
    previa_png(df, BASE / "outputs" / "dashboard_previa.png")
    print("Arquivos gerados em", BASE / "outputs")


if __name__ == "__main__":
    main()
