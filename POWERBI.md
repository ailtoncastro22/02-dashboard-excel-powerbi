# Guia: recriando o dashboard no Power BI

Use `data/lancamentos.csv` (mesmos dados da planilha).

## 1. Importar e modelar
1. **Obter dados → Texto/CSV** → `lancamentos.csv` → **Transformar dados**.
2. No Power Query: tipo de `Mes` = Data, `Valor` e `Meta` = Número decimal. Renomeie a consulta para `Lancamentos`.
3. Crie uma tabela de calendário (**Modelagem → Nova tabela**):
```DAX
Calendario = ADDCOLUMNS(
    CALENDAR(DATE(2025,1,1), DATE(2025,12,31)),
    "Ano", YEAR([Date]),
    "MesNum", MONTH([Date]),
    "Mes", FORMAT([Date], "mmm")
)
```
4. Relacione `Calendario[Date]` → `Lancamentos[Mes]` (1:N). Marque `Calendario` como tabela de datas.

## 2. Medidas DAX
```DAX
Receita = CALCULATE(SUM(Lancamentos[Valor]), Lancamentos[Tipo] = "Receita")
Despesa = CALCULATE(SUM(Lancamentos[Valor]), Lancamentos[Tipo] = "Despesa")
Lucro = [Receita] - [Despesa]
Margem = DIVIDE([Lucro], [Receita])
Meta Receita = CALCULATE(SUM(Lancamentos[Meta]), Lancamentos[Tipo] = "Receita")
% Meta = DIVIDE([Receita], [Meta Receita])
Receita Acumulada = TOTALYTD([Receita], Calendario[Date])
Receita Mês Anterior = CALCULATE([Receita], DATEADD(Calendario[Date], -1, MONTH))
Variação MoM = DIVIDE([Receita] - [Receita Mês Anterior], [Receita Mês Anterior])
```

## 3. Visuais sugeridos
| Visual | Campos |
|---|---|
| 5 Cartões | Receita, Despesa, Lucro, Margem, % Meta |
| Gráfico de linhas | Eixo: `Calendario[Mes]` (ordenar por MesNum) · Valores: Receita, Despesa, Meta Receita |
| Colunas | Eixo: Mes · Valor: Lucro · formatação condicional verde/vermelho |
| Matriz | Linhas: Conta · Colunas: Mes · Valores: Valor |
| Segmentação | `Lancamentos[Unidade]` |

## 4. Publicar no portfólio
Tire um print do relatório, salve como `outputs/powerbi_print.png` e adicione ao README.
Se tiver conta, use **Publicar na Web** e coloque o link no README e no LinkedIn.
