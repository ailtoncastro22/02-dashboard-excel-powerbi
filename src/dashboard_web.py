"""Versão web do dashboard financeiro (outputs/dashboard.html): mesmos dados do Excel/Power BI,
com filtros por unidade e período, DRE com metas e um simulador de cenários.

Uso:  python src/dashboard_web.py
"""
from pathlib import Path

import pandas as pd

from painel import gerar

RAIZ = Path(__file__).resolve().parents[1]


def main():
    df = pd.read_csv(RAIZ / "data" / "lancamentos.csv")
    df["Mes"] = df.Mes.str[:7]
    dados = {"linhas": df[["Mes", "Unidade", "Tipo", "Conta", "Valor", "Meta"]].round(2).values.tolist(),
             "meses": sorted(df.Mes.unique()), "unidades": df.Unidade.unique().tolist()}

    corpo = """
<div class="filtros">
  <label>Unidade<select id="f-un"></select></label>
  <label>De<select id="f-de"></select></label>
  <label>Até<select id="f-ate"></select></label>
  <button class="botao" id="limpar">Ano inteiro</button>
</div>
<section class="kpis" id="kpis"></section>
<div class="grade">
  <div class="cartao largo"><h2>Receita, despesa e lucro por mês</h2>
    <div class="area-grafico"><canvas id="g-mensal"></canvas></div></div>
  <div class="cartao"><h2>Receita realizada × meta por unidade</h2><p class="nota">Traço = meta do período</p>
    <div class="area-grafico"><canvas id="g-meta"></canvas></div></div>
  <div class="cartao"><h2>Composição das despesas</h2>
    <div class="area-grafico"><canvas id="g-desp"></canvas></div></div>
  <div class="cartao largo"><h2>DRE resumida × meta</h2><p class="nota">Receita acima da meta e despesa abaixo da meta = no alvo</p>
    <div class="tabela-wrap" id="dre"></div></div>
  <div class="cartao largo"><h2>Simulador de cenário</h2>
    <p class="nota">E se a receita e as despesas mudassem no período filtrado? Arraste para ver o efeito no lucro e na margem.</p>
    <div class="filtros" style="position:static;margin:0 0 10px">
      <label>Receita: <b id="v-rec">0%</b><input type="range" id="s-rec" min="-20" max="20" value="0"></label>
      <label>Folha de pagamento: <b id="v-folha">0%</b><input type="range" id="s-folha" min="-20" max="20" value="0"></label>
      <label>Demais despesas: <b id="v-desp">0%</b><input type="range" id="s-desp" min="-20" max="20" value="0"></label>
    </div>
    <section class="kpis" id="kpis-sim" style="margin:0"></section></div>
</div>"""

    script = r"""
const [MES, UN, TIPO, CONTA, VAL, META] = [0, 1, 2, 3, 4, 5];
opcoes("#f-un", D.unidades, "Todas");
const nomeMes = (m) => new Date(m + "-15").toLocaleDateString("pt-BR", { month: "short", year: "2-digit" });
opcoes("#f-de", D.meses.map(nomeMes), null); opcoes("#f-ate", D.meses.map(nomeMes), null);
$$("#f-de option").forEach((o, i) => (o.value = D.meses[i])); $$("#f-ate option").forEach((o, i) => (o.value = D.meses[i]));
$("#f-ate").value = D.meses.at(-1);
const filtrar = (semUnidade = false) => D.linhas.filter((l) => (semUnidade || !$("#f-un").value || l[UN] === $("#f-un").value) &&
  l[MES] >= $("#f-de").value && l[MES] <= $("#f-ate").value);
const totais = (ls) => { const r = soma(ls.filter((l) => l[TIPO] === "Receita"), (l) => l[VAL]), d = soma(ls.filter((l) => l[TIPO] === "Despesa"), (l) => l[VAL]);
  return { r, d, l: r - d, m: r ? 100 * (r - d) / r : 0 }; };

function atualizar() {
  if ($("#f-de").value > $("#f-ate").value) $("#f-ate").value = $("#f-de").value;
  const ls = filtrar(), t = totais(ls), s = SERIES();
  const metaR = soma(ls.filter((l) => l[TIPO] === "Receita"), (l) => l[META]);
  const metaD = soma(ls.filter((l) => l[TIPO] === "Despesa"), (l) => l[META]);
  kpis("#kpis", [
    { rotulo: "Receita", valor: brl(t.r), nota: `${pct(100 * t.r / metaR)} da meta` },
    { rotulo: "Despesas", valor: brl(t.d), nota: `${pct(100 * t.d / metaD)} do orçamento` },
    { rotulo: "Lucro operacional", valor: brl(t.l), nota: `meta ${brl(metaR - metaD)}` },
    { rotulo: "Margem", valor: pct(t.m), nota: `meta ${pct(100 * (metaR - metaD) / metaR)}` },
  ]);

  const meses = D.meses.filter((m) => m >= $("#f-de").value && m <= $("#f-ate").value);
  const pm = meses.map((m) => totais(ls.filter((l) => l[MES] === m)));
  grafico("g-mensal", { data: { labels: meses.map(nomeMes), datasets: [
      { type: "bar", label: "Receita", data: pm.map((x) => x.r), backgroundColor: s[0], order: 2 },
      { type: "bar", label: "Despesas", data: pm.map((x) => x.d), backgroundColor: s[1], order: 2 },
      { type: "line", label: "Lucro", data: pm.map((x) => x.l), borderColor: cor("--text"), backgroundColor: cor("--text"), pointRadius: 3, order: 1 }] },
    options: { scales: { y: eixoBRL, x: { grid: { display: false } } }, plugins: { tooltip: { callbacks: { label: (c) => `${c.dataset.label}: ${brl(c.raw)}` } } } } });

  const lu = filtrar(true).filter((l) => l[TIPO] === "Receita");
  const real = D.unidades.map((u) => soma(lu.filter((l) => l[UN] === u), (l) => l[VAL]));
  const meta = D.unidades.map((u) => soma(lu.filter((l) => l[UN] === u), (l) => l[META]));
  const un = $("#f-un").value;
  grafico("g-meta", { data: { labels: D.unidades, datasets: [
      { type: "bar", label: "Realizado", data: real, backgroundColor: D.unidades.map((u) => (!un || un === u ? s[0] : cor("--grid"))), order: 2 },
      { type: "line", label: "Meta", data: meta, showLine: false, pointStyle: "line", pointRadius: 22, pointHoverRadius: 22, borderWidth: 3, borderColor: cor("--text"), order: 1 }] },
    options: { scales: { y: eixoBRL, x: { grid: { display: false } } },
      plugins: { tooltip: { callbacks: { label: (c) => `${c.dataset.label}: ${brl(c.raw)}`, footer: (it) => `Atingimento: ${pct(100 * real[it[0].dataIndex] / meta[it[0].dataIndex])}` } } } } });

  const desp = agrupar(ls.filter((l) => l[TIPO] === "Despesa"), (l) => l[CONTA], (l) => l[VAL]);
  const od = [...desp.entries()].sort((a, b) => b[1] - a[1]);
  grafico("g-desp", { type: "bar", data: { labels: od.map((e) => e[0]), datasets: [{ data: od.map((e) => e[1]), backgroundColor: s[1] }] },
    options: { indexAxis: "y", scales: { x: eixoBRL, y: { grid: { display: false } } },
      plugins: { legend: { display: false }, tooltip: { callbacks: { label: (c) => `${brl(c.raw)} (${pct(100 * c.raw / t.d)} das despesas)` } } } } });

  const contas = [...new Set(ls.map((l) => l[TIPO] + "|" + l[CONTA]))];
  const dre = contas.map((k) => { const [tipo, conta] = k.split("|"); const g = ls.filter((l) => l[CONTA] === conta);
    const v = soma(g, (l) => l[VAL]), mt = soma(g, (l) => l[META]); const desvio = 100 * (v / mt - 1);
    const ok = tipo === "Receita" ? desvio >= 0 : desvio <= 0;
    return { tipo, conta, v, mt, desvio, ok, part: 100 * v / t.r }; });
  tabela("#dre", [
    { chave: "tipo", rotulo: "Tipo" }, { chave: "conta", rotulo: "Conta" },
    { chave: "v", rotulo: "Realizado", num: true, fmt: (v) => brl(v) }, { chave: "mt", rotulo: "Meta", num: true, fmt: (v) => brl(v) },
    { chave: "desvio", rotulo: "Desvio", num: true, fmt: (v) => (v > 0 ? "+" : "") + pct(v) },
    { chave: "part", rotulo: "% da receita", num: true, fmt: (v) => pct(v) },
    { chave: "ok", rotulo: "Situação", html: (l) => (l.ok ? selo("No alvo", "--good") : selo("Fora da meta", "--crit")) },
  ], dre);
  simular();
}

function simular() {
  const ls = filtrar(), t = totais(ls);
  const sr = +$("#s-rec").value, sf = +$("#s-folha").value, sd = +$("#s-desp").value;
  ["rec", "folha", "desp"].forEach((k) => ($("#v-" + k).textContent = ($("#s-" + k).value > 0 ? "+" : "") + $("#s-" + k).value + "%"));
  const folha = soma(ls.filter((l) => l[CONTA] === "Folha de pagamento"), (l) => l[VAL]);
  const r = t.r * (1 + sr / 100), d = folha * (1 + sf / 100) + (t.d - folha) * (1 + sd / 100), lucro = r - d;
  kpis("#kpis-sim", [
    { rotulo: "Receita simulada", valor: brl(r) },
    { rotulo: "Despesas simuladas", valor: brl(d) },
    { rotulo: "Lucro simulado", valor: brl(lucro), nota: `${lucro >= t.l ? "+" : ""}${brl(lucro - t.l)} vs realizado` },
    { rotulo: "Margem simulada", valor: pct(100 * lucro / r), nota: `realizada ${pct(t.m)}` },
  ]);
}
$$(".filtros select").forEach((s) => s.addEventListener("change", atualizar));
$$("input[type=range]").forEach((s) => s.addEventListener("input", simular));
$("#limpar").addEventListener("click", () => { $("#f-de").value = D.meses[0]; $("#f-ate").value = D.meses.at(-1); $("#f-un").value = ""; atualizar(); });
atualizar();
"""
    destino = gerar(RAIZ / "outputs" / "dashboard.html", "Dashboard Financeiro 2025",
                    "Versão web do dashboard em Excel/Power BI: 4 unidades, receitas e despesas mensais contra a meta. "
                    "Filtre por unidade e período e teste cenários no simulador.",
                    dados, corpo, script, repo="02-dashboard-excel-powerbi")
    print(f"Painel salvo em {destino} ({destino.stat().st_size / 1024:.0f} KB)")


if __name__ == "__main__":
    main()
