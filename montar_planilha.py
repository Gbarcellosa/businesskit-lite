#!/usr/bin/env python3
"""Gera a planilha demonstrativa do BusinessKit Lite (dados 100% fictícios)."""
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

OUT = Path(__file__).parent / "BusinessKit_Lite_Demo.xlsx"

NAVY = "12324F"
TEAL = "15917B"
LIGHT = "EAF2F8"
INPUT_FILL = PatternFill("solid", fgColor="FFF7D6")
FORMULA_FILL = PatternFill("solid", fgColor="EDF2F7")
HEADER_FILL = PatternFill("solid", fgColor=NAVY)
HEADER_FONT = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
TITLE_FONT = Font(name="Calibri", bold=True, color=NAVY, size=16)
SUB_FONT = Font(name="Calibri", color="44546A", size=11)
BOLD = Font(name="Calibri", bold=True, size=11)
MONEY = 'R$ #,##0.00'
DATE_FMT = "DD/MM/YYYY"


def style_header(ws, row=1):
    for cell in ws[row]:
        if cell.value is None:
            continue
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 30
    ws.freeze_panes = ws.cell(row=row + 1, column=1).coordinate
    ws.auto_filter.ref = ws.dimensions


def widths(ws, sizes):
    for i, size in enumerate(sizes, start=1):
        ws.column_dimensions[get_column_letter(i)].width = size


def add_rows(ws, rows, money_cols=(), date_cols=(), input_cols=(), formula_cols=()):
    for r, row in enumerate(rows, start=2):
        for c, value in enumerate(row, start=1):
            cell = ws.cell(row=r, column=c, value=value)
            cell.font = Font(name="Calibri", size=11)
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            if c in money_cols:
                cell.number_format = MONEY
            if c in date_cols:
                cell.number_format = DATE_FMT
            if c in input_cols:
                cell.fill = INPUT_FILL
            if c in formula_cols:
                cell.fill = FORMULA_FILL


wb = Workbook()
wb.properties.title = "BusinessKit Lite - Demonstração"
wb.properties.creator = "Gabriel Barcellos"

# ---------------- Dashboard ----------------
dash = wb.active
dash.title = "Dashboard"
dash.sheet_properties.tabColor = TEAL
widths(dash, [38, 22, 46])
dash.merge_cells("A1:C1")
dash["A1"] = "BusinessKit Lite — Demonstração"
dash["A1"].font = TITLE_FONT
dash.merge_cells("A2:C2")
dash["A2"] = "Controle simples de estoque, financeiro e clientes para pequenos negócios. Todos os dados desta planilha são fictícios."
dash["A2"].font = SUB_FONT
dash["A2"].alignment = Alignment(wrap_text=True, vertical="center")
dash.row_dimensions[2].height = 32

metrics = [
    ("Receitas pagas", '=SUMIFS(Financeiro!E:E,Financeiro!B:B,"Receita",Financeiro!F:F,"Pago")', MONEY),
    ("Despesas pagas", '=SUMIFS(Financeiro!E:E,Financeiro!B:B,"Despesa",Financeiro!F:F,"Pago")', MONEY),
    ("Saldo (receitas - despesas pagas)", "=B4-B5", MONEY),
    ("Valores a receber (pendentes)", '=SUMIFS(Financeiro!E:E,Financeiro!B:B,"Receita",Financeiro!F:F,"Pendente")', MONEY),
    ("Produtos cadastrados", "=COUNTA(Produtos!A2:A100)", "0"),
    ("Produtos para repor / no mínimo", '=COUNTIF(Produtos!H:H,"Repor agora")+COUNTIF(Produtos!H:H,"No mínimo")', "0"),
    ("Valor em estoque (pelo custo)", "=SUM(Produtos!I2:I100)", MONEY),
    ("Clientes cadastrados", "=COUNTA(Clientes!A2:A100)", "0"),
    ("Ticket médio por cliente", "=IFERROR(AVERAGE(Clientes!E2:E100),0)", MONEY),
    ("Movimentações registradas", "=COUNTA('Movimentações'!A2:A100)", "0"),
]
dash["A3"] = "Indicador"
dash["B3"] = "Valor"
dash["C3"] = "Como ler"
style_header(dash, row=3)
notes = [
    "Dinheiro que já entrou.",
    "Dinheiro que já saiu.",
    "Resultado simples do período lançado.",
    "Vendas ainda não recebidas.",
    "Itens controlados na aba Produtos.",
    "Veja o detalhe na coluna Status de Produtos.",
    "Quanto o estoque vale pelo custo de compra.",
    "Base de clientes da aba Clientes.",
    "Média do total gasto por cliente.",
    "Entradas e saídas lançadas no estoque.",
]
for i, ((label, formula, fmt), note) in enumerate(zip(metrics, notes), start=4):
    dash.cell(row=i, column=1, value=label).font = BOLD
    value = dash.cell(row=i, column=2, value=formula)
    value.number_format = fmt
    value.fill = FORMULA_FILL
    value.font = BOLD
    dash.cell(row=i, column=3, value=note).font = SUB_FONT
    for c in range(1, 4):
        dash.cell(row=i, column=c).alignment = Alignment(vertical="center", wrap_text=True)
    dash.row_dimensions[i].height = 22

legend_row = 4 + len(metrics) + 1
dash.merge_cells(f"A{legend_row}:C{legend_row}")
dash.cell(row=legend_row, column=1, value="Legenda: células amarelas são para preencher; células cinzas são fórmulas automáticas — não digite por cima delas.").font = SUB_FONT
dash.merge_cells(f"A{legend_row + 1}:C{legend_row + 1}")
dash.cell(row=legend_row + 1, column=1, value="Exemplo montado para barbearia/salão e pequeno comércio. Troque os dados fictícios pelos dados reais do negócio.").font = SUB_FONT
dash.sheet_properties.pageSetUpPr.fitToPage = True
dash.page_setup.orientation = "landscape"
dash.page_setup.fitToWidth = 1
dash.print_title_rows = "1:3"

# ---------------- Produtos ----------------
prod = wb.create_sheet("Produtos")
prod.sheet_properties.tabColor = NAVY
prod.append(["Código", "Produto", "Categoria", "Preço de venda", "Custo", "Estoque atual", "Estoque mínimo", "Status", "Valor em estoque (custo)"])
produtos = [
    ["P001", "Pomada modeladora 100g", "Revenda", 45.00, 24.00, 14, 5],
    ["P002", "Shampoo 300ml", "Revenda", 38.00, 19.50, 3, 6],
    ["P003", "Óleo para barba 30ml", "Revenda", 42.00, 21.00, 9, 4],
    ["P004", "Lâminas descartáveis (cx. 100)", "Uso interno", 28.00, 16.00, 2, 2],
    ["P005", "Toalhas descartáveis (pacote)", "Uso interno", 22.00, 12.50, 18, 6],
    ["P006", "Balm pós-barba 100ml", "Revenda", 36.00, 18.00, 7, 4],
    ["P007", "Cera em pó 20g", "Revenda", 40.00, 20.00, 1, 4],
    ["P008", "Álcool 70% 1L", "Limpeza", 12.00, 7.50, 11, 3],
]
rows = []
for p in produtos:
    r = len(rows) + 2
    rows.append(p + [f'=IF(F{r}<G{r},"Repor agora",IF(F{r}=G{r},"No mínimo","OK"))', f"=F{r}*E{r}"])
add_rows(prod, rows, money_cols=(4, 5, 9), input_cols=(1, 2, 3, 4, 5, 6, 7), formula_cols=(8, 9))
widths(prod, [12, 34, 16, 16, 14, 15, 15, 15, 22])
style_header(prod)

# ---------------- Movimentações ----------------
mov = wb.create_sheet("Movimentações")
mov.sheet_properties.tabColor = "7FB3D5"
mov.append(["Data", "Tipo", "Item", "Quantidade", "Valor unitário", "Total", "Observação"])
movs = [
    [date(2026, 12, 1), "Entrada", "Pomada modeladora 100g", 20, 24.00],
    [date(2026, 12, 2), "Saída", "Pomada modeladora 100g", 6, 45.00],
    [date(2026, 12, 3), "Entrada", "Shampoo 300ml", 12, 19.50],
    [date(2026, 12, 5), "Saída", "Shampoo 300ml", 9, 38.00],
    [date(2026, 12, 6), "Saída", "Óleo para barba 30ml", 4, 42.00],
    [date(2026, 12, 8), "Entrada", "Toalhas descartáveis (pacote)", 24, 12.50],
    [date(2026, 12, 9), "Saída", "Cera em pó 20g", 5, 40.00],
    [date(2026, 12, 10), "Saída", "Balm pós-barba 100ml", 3, 36.00],
]
obs = ["Compra do fornecedor (fictício)", "Vendas da semana", "Compra do fornecedor (fictício)", "Vendas da semana",
       "Vendas da semana", "Compra do fornecedor (fictício)", "Vendas da semana", "Vendas da semana"]
rows = []
for m, o in zip(movs, obs):
    r = len(rows) + 2
    rows.append(m + [f"=D{r}*E{r}", o])
add_rows(mov, rows, money_cols=(5, 6), date_cols=(1,), input_cols=(1, 2, 3, 4, 5, 7), formula_cols=(6,))
widths(mov, [14, 14, 34, 14, 16, 16, 36])
style_header(mov)

# ---------------- Financeiro ----------------
fin = wb.create_sheet("Financeiro")
fin.sheet_properties.tabColor = TEAL
fin.append(["Data", "Tipo", "Categoria", "Descrição", "Valor", "Status"])
fin_rows = [
    [date(2026, 12, 1), "Despesa", "Fornecedor", "Compra de produtos para revenda (fictício)", 620.00, "Pago"],
    [date(2026, 12, 2), "Receita", "Serviços", "Cortes e barba da semana (fictício)", 1450.00, "Pago"],
    [date(2026, 12, 3), "Receita", "Produtos", "Venda de pomadas e shampoos (fictício)", 612.00, "Pago"],
    [date(2026, 12, 5), "Despesa", "Aluguel", "Aluguel do ponto (fictício)", 900.00, "Pago"],
    [date(2026, 12, 6), "Despesa", "Energia/água", "Contas do mês (fictício)", 210.00, "Pago"],
    [date(2026, 12, 8), "Receita", "Serviços", "Pacote mensal de cliente (fictício)", 180.00, "Pendente"],
    [date(2026, 12, 9), "Receita", "Produtos", "Venda de ceras e balm (fictício)", 308.00, "Pago"],
    [date(2026, 12, 10), "Despesa", "Marketing", "Impulsionamento local (fictício)", 60.00, "Pago"],
]
add_rows(fin, fin_rows, money_cols=(5,), date_cols=(1,), input_cols=(1, 2, 3, 4, 5, 6))
widths(fin, [14, 14, 20, 48, 16, 14])
style_header(fin)

# ---------------- Clientes ----------------
cli = wb.create_sheet("Clientes")
cli.sheet_properties.tabColor = "F2B705"
cli.append(["Cliente", "WhatsApp (fictício)", "Último serviço/produto", "Última compra", "Total gasto", "Observação"])
cli_rows = [
    ["Cliente Fictício 01", "(11) 90000-0001", "Corte + barba", date(2026, 12, 9), 320.00, "Prefere horário no sábado"],
    ["Cliente Fictício 02", "(11) 90000-0002", "Pomada modeladora", date(2026, 12, 8), 145.00, "Compra produto todo mês"],
    ["Cliente Fictício 03", "(11) 90000-0003", "Corte degradê", date(2026, 12, 6), 210.00, ""],
    ["Cliente Fictício 04", "(11) 90000-0004", "Barba + óleo para barba", date(2026, 12, 5), 260.00, "Pacote mensal pendente"],
    ["Cliente Fictício 05", "(11) 90000-0005", "Shampoo 300ml", date(2026, 12, 3), 96.00, ""],
    ["Cliente Fictício 06", "(11) 90000-0006", "Corte + cera em pó", date(2026, 12, 2), 180.00, "Indicou um amigo"],
]
add_rows(cli, cli_rows, money_cols=(5,), date_cols=(4,), input_cols=(1, 2, 3, 4, 5, 6))
widths(cli, [24, 20, 28, 16, 16, 36])
style_header(cli)

for ws in wb.worksheets:
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.paperSize = ws.PAPERSIZE_A4

wb.active = wb["Dashboard"]
wb.save(OUT)
print(f"Planilha gerada: {OUT}")
