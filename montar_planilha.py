#!/usr/bin/env python3
"""
Gera o BusinessKit Lite v1.0 (dados de demonstração 100% fictícios).

Correções em relação à demo original:
- Estoque atual é fórmula: estoque inicial + entradas - saídas
  (a saída em Movimentações baixa o estoque de verdade).
- Linhas preparadas com fórmulas, formatos e validação até a linha 500:
  produto/lançamento novo já entra calculado, sem erro nem falso alerta.
- Compra e venda de produto são lançadas SÓ em Movimentações.
  O Financeiro guarda apenas serviços e contas, sem duplicidade.
  O Dashboard soma os dois lados e mostra a quebra.
- Validação de dados (listas, valores >= 0, datas) e formatação
  condicional (estoque negativo, "Repor agora", linha incompleta).
- Abas protegidas: só as células amarelas (entrada) são editáveis.
  A senha é "businesskit" e serve contra acidente, não é segredo.

Uso:
    python montar_planilha.py
Gera BusinessKit_Lite_v1.0.xlsx na mesma pasta. A demo antiga
(BusinessKit_Lite_Demo.xlsx) não é alterada.
"""
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill, Protection
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

OUT = Path(__file__).parent / "BusinessKit_Lite_v1.0.xlsx"
VERSAO = "v1.0"
DATA_VERSAO = "14/12/2026"
SENHA_ABAS = "businesskit"
ULTIMA_LINHA = 500  # linhas preparadas (fórmulas/validação/proteção)

NAVY = "12324F"
TEAL = "15917B"
INPUT_FILL = PatternFill("solid", fgColor="FFF2CC")    # amarelo: preencher
FORMULA_FILL = PatternFill("solid", fgColor="EDF2F7")  # cinza: fórmula
HEADER_FILL = PatternFill("solid", fgColor=NAVY)
HEADER_FONT = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
TITLE_FONT = Font(name="Calibri", bold=True, color=NAVY, size=16)
SUB_FONT = Font(name="Calibri", color="44546A", size=11)
BOLD = Font(name="Calibri", bold=True, size=11)
NORMAL = Font(name="Calibri", size=11)
SECTION_FILL = PatternFill("solid", fgColor="D9EAF3")
ALERT_FILL = PatternFill("solid", fgColor="F8CBAD")
ALERT_FONT = Font(name="Calibri", bold=True, color="9C0006", size=11)
WARN_FILL = PatternFill("solid", fgColor="FFE699")
MONEY = 'R$ #,##0.00'
DATE_FMT = "DD/MM/YYYY"
QTY_FMT = '#,##0.##'
UNLOCKED = Protection(locked=False)


def widths(ws, sizes):
    for i, size in enumerate(sizes, start=1):
        ws.column_dimensions[get_column_letter(i)].width = size


def style_header(ws, row=1, last_col=None):
    for cell in ws[row][:last_col]:
        if cell.value is None:
            continue
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 34
    ws.freeze_panes = ws.cell(row=row + 1, column=1).coordinate


def prepare_rows(ws, input_cols, formula_cols, money_cols=(), date_cols=(), qty_cols=()):
    """Formata as linhas 2..500: entrada amarela e desbloqueada, fórmula cinza."""
    for r in range(2, ULTIMA_LINHA + 1):
        for c in input_cols + formula_cols:
            cell = ws.cell(row=r, column=c)
            cell.font = NORMAL
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            if c in money_cols:
                cell.number_format = MONEY
            elif c in date_cols:
                cell.number_format = DATE_FMT
            elif c in qty_cols:
                cell.number_format = QTY_FMT
            if c in input_cols:
                cell.fill = INPUT_FILL
                cell.protection = UNLOCKED
            else:
                cell.fill = FORMULA_FILL


def protect(ws):
    """Protege a aba mantendo o filtro utilizável. Senha contra acidente."""
    p = ws.protection
    p.sheet = True
    p.password = SENHA_ABAS
    p.autoFilter = False       # filtro continua funcionando
    p.selectLockedCells = False
    p.selectUnlockedCells = False
    p.formatCells = True
    p.formatColumns = True
    p.formatRows = True
    p.insertColumns = True
    p.insertRows = True
    p.deleteColumns = True
    p.deleteRows = True
    p.sort = True
    p.pivotTables = True
    p.objects = True
    p.scenarios = True


def add_validation(ws, dv, ranges):
    dv.allow_blank = True
    dv.showDropDown = False
    dv.showErrorMessage = True
    ws.add_data_validation(dv)
    for rng in ranges:
        dv.add(rng)
    return dv


def list_validation(formula, title, prompt, error_style="stop"):
    return DataValidation(
        type="list", formula1=formula, errorStyle=error_style,
        promptTitle=title, prompt=prompt, showInputMessage=True,
        errorTitle="Valor fora da lista",
        error="Escolha uma das opções da lista para o cálculo não quebrar.",
    )


def nonnegative_validation(title):
    return DataValidation(
        type="decimal", operator="greaterThanOrEqual", formula1="0",
        errorStyle="stop", promptTitle=title,
        prompt="Digite um número maior ou igual a zero.",
        showInputMessage=True, errorTitle="Valor inválido",
        error="Este campo aceita só número maior ou igual a zero.",
    )


def date_validation():
    return DataValidation(
        type="date", operator="between",
        formula1="DATE(2020,1,1)", formula2="DATE(2100,12,31)",
        errorStyle="stop", promptTitle="Data",
        prompt="Digite uma data válida, por exemplo 14/12/2026.",
        showInputMessage=True, errorTitle="Data inválida",
        error="Digite uma data válida, por exemplo 14/12/2026.",
    )


def put_demo(ws, rows, cols):
    """Escreve os valores fictícios nas colunas de entrada, a partir da linha 2."""
    for i, row in enumerate(rows):
        r = i + 2
        for c, value in zip(cols, row):
            ws.cell(row=r, column=c, value=value)


wb = Workbook()
wb.properties.title = f"BusinessKit Lite {VERSAO}"
wb.properties.creator = "Gabriel Barcellos"

# ---------------------------------------------------------------- Como usar
como = wb.active
como.title = "Como usar"
como.sheet_properties.tabColor = "F2B705"
widths(como, [30, 98])
como.merge_cells("A1:B1")
como["A1"] = f"BusinessKit Lite {VERSAO} — como usar"
como["A1"].font = TITLE_FONT
como.merge_cells("A2:B2")
como["A2"] = (f"Versão {VERSAO}, de {DATA_VERSAO}. Controle simples de estoque, financeiro e clientes "
              "para pequenos negócios. Os dados que vêm na planilha são fictícios, só de exemplo: "
              "apague e troque pelos do seu negócio.")
como["A2"].font = SUB_FONT
como["A2"].alignment = Alignment(wrap_text=True, vertical="center")
como.row_dimensions[2].height = 36

instrucoes = [
    ("Regra de ouro",
     "Célula amarela = você preenche. Célula cinza = fórmula automática, não digite por cima. "
     "As abas estão protegidas para ninguém apagar fórmula sem querer; a senha é "
     f"\"{SENHA_ABAS}\" (proteção contra acidente, não é segredo). O filtro das colunas funciona normalmente."),
    ("Lançamento 1: comprou ou vendeu produto",
     "Lance SÓ na aba Movimentações: data, tipo (Entrada = compra/chegada, Saída = venda/saída), "
     "código do produto, quantidade e valor unitário (na compra, o custo; na venda, o preço cobrado). "
     "O estoque baixa/sobe sozinho e o valor entra no Dashboard. NÃO lance a mesma compra/venda no "
     "Financeiro, senão conta duas vezes."),
    ("Lançamento 2: serviço ou conta",
     "Lance SÓ na aba Financeiro: serviço prestado (Receita) e contas do negócio (Despesa: aluguel, "
     "energia, internet, marketing...). Marque Pago ou Pendente. Produto não entra aqui."),
    ("Lançamento 3: produto ou cliente novo",
     "Produto novo: cadastre na aba Produtos com um código único (ex.: P009), preço, custo, estoque "
     "inicial (o que já tem na prateleira hoje) e estoque mínimo. A partir daí, toda entrada/saída "
     "vai em Movimentações. Cliente novo: cadastre na aba Clientes."),
    ("Saída que não é venda",
     "Produto usado no serviço, perda ou quebra: lance a Saída em Movimentações com valor unitário 0 "
     "e explique na Observação (ex.: \"uso interno\"). Assim o estoque baixa sem virar venda no caixa."),
    ("Venda fiada (a receber)",
     "A venda de produto entra no Dashboard pelo total da Saída, como se já tivesse recebido. "
     "Se vendeu fiado, anote na Observação da movimentação e acompanhe pelo cliente na aba Clientes; "
     "não lance de novo no Financeiro. Já serviço fiado entra no Financeiro como Receita Pendente."),
    ("Conferência e alertas",
     "A coluna Conferência avisa \"Linha incompleta\" quando falta algum campo do lançamento. "
     "Em Produtos, o Status avisa \"Repor agora\", \"No mínimo\" e \"Estoque negativo\" — estoque "
     "negativo quase sempre é lançamento esquecido (faltou a Entrada) ou quantidade errada: confira "
     "antes de continuar vendendo esse item."),
    ("Backup semanal",
     "Uma vez por semana, salve uma cópia na sua nuvem (Google Drive, OneDrive...) com a data no nome, "
     "por exemplo BusinessKit_2026-12-14.xlsx. Se algo der errado, você volta para a cópia anterior. "
     "Não trabalhe direto no arquivo do backup."),
    ("O que não fazer",
     "Não digite nas células cinzas; não renomeie as abas; não reutilize o código de um produto para "
     "outro; não apague linhas de fórmula (para corrigir um lançamento, edite os valores amarelos da "
     "própria linha); não lance compra/venda de produto no Financeiro."),
    ("Limites desta versão",
     "É uma planilha de controle, não um sistema: não emite nota fiscal, não integra com banco, "
     "WhatsApp ou maquininha e não substitui contador. Ela organiza estoque, caixa e clientes "
     "para você enxergar o negócio sem mensalidade de sistema."),
]
row = 4
for titulo, texto in instrucoes:
    a = como.cell(row=row, column=1, value=titulo)
    a.font = BOLD
    a.fill = SECTION_FILL
    a.alignment = Alignment(vertical="center", wrap_text=True)
    b = como.cell(row=row, column=2, value=texto)
    b.font = NORMAL
    b.alignment = Alignment(vertical="center", wrap_text=True)
    como.row_dimensions[row].height = max(30, 15 * (len(texto) // 105 + 1))
    row += 1
protect(como)

# ---------------------------------------------------------------- Dashboard
dash = wb.create_sheet("Dashboard")
dash.sheet_properties.tabColor = TEAL
widths(dash, [44, 22, 58])
dash.merge_cells("A1:C1")
dash["A1"] = f"BusinessKit Lite {VERSAO} — Dashboard"
dash["A1"].font = TITLE_FONT
dash.merge_cells("A2:C2")
dash["A2"] = ("Resumo automático. Produto (compra/venda) vem de Movimentações; serviço e conta vêm do "
              "Financeiro. Nada é contado duas vezes. Dados de exemplo são fictícios.")
dash["A2"].font = SUB_FONT
dash["A2"].alignment = Alignment(wrap_text=True, vertical="center")
dash.row_dimensions[2].height = 32
dash["A3"], dash["B3"], dash["C3"] = "Indicador", "Valor", "Como ler"
style_header(dash, row=3, last_col=3)

FIN = "Financeiro!$E$2:$E$500"
MOV_TOTAL = "'Movimentações'!$G$2:$G$500"
MOV_TIPO = "'Movimentações'!$B$2:$B$500"
# (rótulo, fórmula, formato, explicação, destaque) ; fórmula None = título de seção
metrics = [
    ("RECEITAS", None, None, "", False),
    ("Serviços recebidos (Financeiro, pagos)",
     f'=SUMIFS({FIN},Financeiro!$B$2:$B$500,"Receita",Financeiro!$F$2:$F$500,"Pago")',
     MONEY, "Serviço lançado no Financeiro como Receita e Pago.", False),
    ("Vendas de produtos (Movimentações, saídas)",
     f'=SUMIFS({MOV_TOTAL},{MOV_TIPO},"Saída")',
     MONEY, "Total das Saídas de produto. Saída de uso interno entra com valor 0.", False),
    ("Receitas totais", "=B5+B6", MONEY, "Serviços recebidos + vendas de produtos.", True),
    ("DESPESAS", None, None, "", False),
    ("Contas e serviços pagos (Financeiro)",
     f'=SUMIFS({FIN},Financeiro!$B$2:$B$500,"Despesa",Financeiro!$F$2:$F$500,"Pago")',
     MONEY, "Aluguel, energia, internet etc. lançados como Despesa e Pago.", False),
    ("Compras de produtos (Movimentações, entradas)",
     f'=SUMIFS({MOV_TOTAL},{MOV_TIPO},"Entrada")',
     MONEY, "Total das Entradas de produto (o que pagou ao fornecedor).", False),
    ("Despesas totais", "=B9+B10", MONEY, "Contas pagas + compras de produtos.", True),
    ("Saldo (receitas - despesas)", "=B7-B11", MONEY,
     "Resultado simples de tudo que foi lançado. Não é lucro contábil.", True),
    ("A receber (serviços pendentes)",
     f'=SUMIFS({FIN},Financeiro!$B$2:$B$500,"Receita",Financeiro!$F$2:$F$500,"Pendente")',
     MONEY, "Serviço feito e ainda não recebido (Financeiro, Pendente).", False),
    ("A pagar (contas pendentes)",
     f'=SUMIFS({FIN},Financeiro!$B$2:$B$500,"Despesa",Financeiro!$F$2:$F$500,"Pendente")',
     MONEY, "Conta lançada e ainda não paga (Financeiro, Pendente).", False),
    ("OPERAÇÃO", None, None, "", False),
    ("Produtos cadastrados", "=COUNTA(Produtos!$A$2:$A$500)", "0",
     "Itens com código na aba Produtos.", False),
    ("Para repor / no mínimo / negativo",
     '=COUNTIF(Produtos!$K$2:$K$500,"Repor agora")+COUNTIF(Produtos!$K$2:$K$500,"No mínimo")'
     '+COUNTIF(Produtos!$K$2:$K$500,"Estoque negativo")', "0",
     "Veja o detalhe na coluna Status de Produtos.", False),
    ("Valor em estoque (pelo custo)", "=SUM(Produtos!$L$2:$L$500)", MONEY,
     "Estoque atual x custo de cada produto.", False),
    ("Clientes cadastrados", "=COUNTA(Clientes!$A$2:$A$500)", "0",
     "Base de clientes da aba Clientes.", False),
    ("Ticket médio por cliente", "=IFERROR(AVERAGE(Clientes!$E$2:$E$500),0)", MONEY,
     "Média do total gasto por cliente cadastrado.", False),
    ("Movimentações registradas", "=COUNTA('Movimentações'!$C$2:$C$500)", "0",
     "Entradas e saídas de produto lançadas.", False),
    ("Linhas incompletas para conferir",
     '=COUNTIF(\'Movimentações\'!$I$2:$I$500,"Linha incompleta")'
     '+COUNTIF(Financeiro!$G$2:$G$500,"Linha incompleta")', "0",
     "Lançamento faltando campo: complete ou apague os valores da linha.", False),
]
r = 4
for label, formula, fmt, note, bold in metrics:
    a = dash.cell(row=r, column=1, value=label)
    if formula is None:
        dash.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        a.font = Font(name="Calibri", bold=True, color=NAVY, size=11)
        for c in range(1, 4):
            dash.cell(row=r, column=c).fill = SECTION_FILL
    else:
        a.font = BOLD if bold else NORMAL
        b = dash.cell(row=r, column=2, value=formula)
        b.number_format = fmt
        b.fill = FORMULA_FILL
        b.font = BOLD
        dash.cell(row=r, column=3, value=note).font = SUB_FONT
    for c in range(1, 4):
        dash.cell(row=r, column=c).alignment = Alignment(vertical="center", wrap_text=True)
    dash.row_dimensions[r].height = 22
    r += 1
# Linha das "linhas incompletas" é a última métrica (r-1); destaca se > 0.
dash.conditional_formatting.add(
    f"B{r - 1}", CellIsRule(operator="greaterThan", formula=["0"], fill=ALERT_FILL, font=ALERT_FONT))
dash.merge_cells(f"A{r + 1}:C{r + 1}")
dash.cell(row=r + 1, column=1,
          value="Legenda: amarelo = preencher; cinza = fórmula automática. "
                f"Senha das abas: \"{SENHA_ABAS}\" (contra acidente). Veja a aba \"Como usar\".").font = SUB_FONT
protect(dash)

# ---------------------------------------------------------------- Produtos
prod = wb.create_sheet("Produtos")
prod.sheet_properties.tabColor = NAVY
prod.append(["Código", "Produto", "Categoria", "Preço de venda", "Custo",
             "Estoque inicial", "Entradas", "Saídas", "Estoque atual",
             "Estoque mínimo", "Status", "Valor em estoque (custo)"])
widths(prod, [12, 34, 16, 16, 14, 16, 12, 12, 15, 15, 18, 22])
prepare_rows(prod, input_cols=(1, 2, 3, 4, 5, 6, 10), formula_cols=(7, 8, 9, 11, 12),
             money_cols=(4, 5, 12), qty_cols=(6, 7, 8, 9, 10))
for r in range(2, ULTIMA_LINHA + 1):
    prod.cell(row=r, column=7, value=(
        f'=IF($A{r}="","",SUMIFS(\'Movimentações\'!$E$2:$E$500,'
        f'\'Movimentações\'!$C$2:$C$500,$A{r},\'Movimentações\'!$B$2:$B$500,"Entrada"))'))
    prod.cell(row=r, column=8, value=(
        f'=IF($A{r}="","",SUMIFS(\'Movimentações\'!$E$2:$E$500,'
        f'\'Movimentações\'!$C$2:$C$500,$A{r},\'Movimentações\'!$B$2:$B$500,"Saída"))'))
    prod.cell(row=r, column=9, value=f'=IF($A{r}="","",$F{r}+$G{r}-$H{r})')
    prod.cell(row=r, column=11, value=(
        f'=IF($A{r}="","",IF($I{r}<0,"Estoque negativo",'
        f'IF($J{r}="","OK",IF($I{r}<$J{r},"Repor agora",IF($I{r}=$J{r},"No mínimo","OK")))))'))
    prod.cell(row=r, column=12, value=f'=IF($A{r}="","",$I{r}*$E{r})')
# Código, Produto, Categoria, Preço, Custo, Estoque inicial, Estoque mínimo
put_demo(prod, [
    ["P001", "Pomada modeladora 100g", "Revenda", 45.00, 24.00, 8, 5],
    ["P002", "Shampoo 300ml", "Revenda", 38.00, 19.50, 5, 6],
    ["P003", "Óleo para barba 30ml", "Revenda", 42.00, 21.00, 6, 4],
    ["P004", "Lâminas descartáveis (cx. 100)", "Uso interno", 28.00, 16.00, 4, 2],
    ["P005", "Toalhas descartáveis (pacote)", "Uso interno", 22.00, 12.50, 6, 6],
    ["P006", "Balm pós-barba 100ml", "Revenda", 36.00, 18.00, 5, 4],
    ["P007", "Cera em pó 20g", "Revenda", 40.00, 20.00, 6, 4],
    ["P008", "Álcool 70% 1L", "Limpeza", 12.00, 7.50, 5, 3],
], cols=(1, 2, 3, 4, 5, 6, 10))
style_header(prod, last_col=12)
prod.auto_filter.ref = f"A1:L{ULTIMA_LINHA}"
add_validation(prod, list_validation(
    '"Revenda,Uso interno,Limpeza,Serviço,Outro"', "Categoria",
    "Escolha a categoria do produto."), [f"C2:C{ULTIMA_LINHA}"])
add_validation(prod, nonnegative_validation("Valor/quantidade"),
               [f"D2:F{ULTIMA_LINHA}", f"J2:J{ULTIMA_LINHA}"])
prod.conditional_formatting.add(
    f"I2:I{ULTIMA_LINHA}",
    CellIsRule(operator="lessThan", formula=["0"], fill=ALERT_FILL, font=ALERT_FONT))
prod.conditional_formatting.add(
    f"K2:K{ULTIMA_LINHA}",
    FormulaRule(formula=['$K2="Estoque negativo"'], fill=ALERT_FILL, font=ALERT_FONT))
prod.conditional_formatting.add(
    f"K2:K{ULTIMA_LINHA}",
    FormulaRule(formula=['$K2="Repor agora"'], fill=ALERT_FILL, font=ALERT_FONT))
prod.conditional_formatting.add(
    f"K2:K{ULTIMA_LINHA}",
    FormulaRule(formula=['$K2="No mínimo"'], fill=WARN_FILL, font=NORMAL))
protect(prod)

# ---------------------------------------------------------------- Movimentações
mov = wb.create_sheet("Movimentações")
mov.sheet_properties.tabColor = "7FB3D5"
mov.append(["Data", "Tipo", "Código do produto", "Produto", "Quantidade",
            "Valor unitário", "Total", "Observação", "Conferência"])
widths(mov, [14, 14, 18, 34, 14, 16, 16, 38, 22])
prepare_rows(mov, input_cols=(1, 2, 3, 5, 6, 8), formula_cols=(4, 7, 9),
             money_cols=(6, 7), date_cols=(1,), qty_cols=(5,))
for r in range(2, ULTIMA_LINHA + 1):
    mov.cell(row=r, column=4, value=(
        f'=IF($C{r}="","",IFERROR(INDEX(Produtos!$B$2:$B$500,'
        f'MATCH($C{r},Produtos!$A$2:$A$500,0)),"Código não encontrado"))'))
    mov.cell(row=r, column=7, value=(
        f'=IF(OR($C{r}="",$E{r}="",$F{r}=""),"",$E{r}*$F{r})'))
    mov.cell(row=r, column=9, value=(
        f'=IF(AND($A{r}="",$B{r}="",$C{r}="",$E{r}="",$F{r}=""),"",'
        f'IF(OR($A{r}="",$B{r}="",$C{r}="",$E{r}="",$F{r}=""),"Linha incompleta",'
        f'IF(AND($B{r}<>"Entrada",$B{r}<>"Saída"),"Tipo inválido",'
        f'IF($D{r}="Código não encontrado","Código não encontrado","OK"))))'))
# Data, Tipo, Código, Quantidade, Valor unitário, Observação (tudo fictício)
put_demo(mov, [
    [date(2026, 12, 1), "Entrada", "P001", 12, 24.00, "Compra do fornecedor (fictício)"],
    [date(2026, 12, 1), "Entrada", "P002", 10, 19.50, "Compra do fornecedor (fictício)"],
    [date(2026, 12, 2), "Saída", "P001", 6, 45.00, "Vendas da semana (fictício)"],
    [date(2026, 12, 3), "Entrada", "P003", 6, 21.00, "Compra do fornecedor (fictício)"],
    [date(2026, 12, 3), "Saída", "P002", 12, 38.00, "Vendas da semana (fictício)"],
    [date(2026, 12, 4), "Saída", "P003", 3, 42.00, "Vendas da semana (fictício)"],
    [date(2026, 12, 5), "Saída", "P004", 2, 0, "Uso interno (valor 0: não é venda)"],
    [date(2026, 12, 5), "Entrada", "P005", 24, 12.50, "Compra do fornecedor (fictício)"],
    [date(2026, 12, 6), "Saída", "P005", 12, 0, "Uso interno (valor 0: não é venda)"],
    [date(2026, 12, 6), "Entrada", "P006", 5, 18.00, "Compra do fornecedor (fictício)"],
    [date(2026, 12, 8), "Saída", "P006", 3, 36.00, "Vendas da semana (fictício)"],
    [date(2026, 12, 9), "Saída", "P007", 5, 40.00, "Vendas da semana (fictício)"],
    [date(2026, 12, 9), "Entrada", "P008", 9, 7.50, "Compra do fornecedor (fictício)"],
    [date(2026, 12, 10), "Saída", "P008", 3, 0, "Uso na limpeza (valor 0: não é venda)"],
], cols=(1, 2, 3, 5, 6, 8))
style_header(mov, last_col=9)
mov.auto_filter.ref = f"A1:I{ULTIMA_LINHA}"
add_validation(mov, date_validation(), [f"A2:A{ULTIMA_LINHA}"])
add_validation(mov, list_validation(
    '"Entrada,Saída"', "Tipo",
    "Entrada = compra/chegada. Saída = venda ou uso interno (valor 0)."),
    [f"B2:B{ULTIMA_LINHA}"])
add_validation(mov, list_validation(
    "Produtos!$A$2:$A$500", "Código do produto",
    "Escolha um código já cadastrado em Produtos.", error_style="warning"),
    [f"C2:C{ULTIMA_LINHA}"])
add_validation(mov, nonnegative_validation("Quantidade/valor"),
               [f"E2:F{ULTIMA_LINHA}"])
mov.conditional_formatting.add(
    f"I2:I{ULTIMA_LINHA}",
    FormulaRule(formula=['AND($I2<>"",$I2<>"OK")'], fill=ALERT_FILL, font=ALERT_FONT))
mov.conditional_formatting.add(
    f"D2:D{ULTIMA_LINHA}",
    FormulaRule(formula=['$D2="Código não encontrado"'], fill=ALERT_FILL, font=ALERT_FONT))
protect(mov)

# ---------------------------------------------------------------- Financeiro
# Só serviços e contas. Compra/venda de produto fica em Movimentações.
fin = wb.create_sheet("Financeiro")
fin.sheet_properties.tabColor = TEAL
fin.append(["Data", "Tipo", "Categoria", "Descrição", "Valor", "Status", "Conferência"])
widths(fin, [14, 14, 20, 48, 16, 14, 22])
prepare_rows(fin, input_cols=(1, 2, 3, 4, 5, 6), formula_cols=(7,),
             money_cols=(5,), date_cols=(1,))
for r in range(2, ULTIMA_LINHA + 1):
    fin.cell(row=r, column=7, value=(
        f'=IF(AND($A{r}="",$B{r}="",$C{r}="",$D{r}="",$E{r}="",$F{r}=""),"",'
        f'IF(OR($A{r}="",$B{r}="",$C{r}="",$D{r}="",$E{r}="",$F{r}=""),"Linha incompleta",'
        f'IF(AND($B{r}<>"Receita",$B{r}<>"Despesa"),"Tipo inválido",'
        f'IF(AND($F{r}<>"Pago",$F{r}<>"Pendente"),"Status inválido","OK"))))'))
put_demo(fin, [
    [date(2026, 12, 2), "Receita", "Serviços", "Cortes e barba da semana (fictício)", 1450.00, "Pago"],
    [date(2026, 12, 5), "Despesa", "Aluguel", "Aluguel do ponto (fictício)", 900.00, "Pago"],
    [date(2026, 12, 6), "Despesa", "Energia/água", "Contas do mês (fictício)", 210.00, "Pago"],
    [date(2026, 12, 8), "Receita", "Serviços", "Pacote mensal de cliente (fictício)", 180.00, "Pendente"],
    [date(2026, 12, 9), "Despesa", "Marketing", "Impulsionamento local (fictício)", 60.00, "Pago"],
    [date(2026, 12, 10), "Receita", "Serviços", "Cortes e barba (fictício)", 620.00, "Pago"],
    [date(2026, 12, 10), "Despesa", "Internet/Telefone", "Internet do ponto (fictício)", 120.00, "Pendente"],
], cols=(1, 2, 3, 4, 5, 6))
style_header(fin, last_col=7)
fin.auto_filter.ref = f"A1:G{ULTIMA_LINHA}"
add_validation(fin, date_validation(), [f"A2:A{ULTIMA_LINHA}"])
add_validation(fin, list_validation(
    '"Receita,Despesa"', "Tipo",
    "Receita = serviço. Despesa = conta. Produto não entra aqui."),
    [f"B2:B{ULTIMA_LINHA}"])
add_validation(fin, list_validation(
    '"Serviços,Aluguel,Energia/água,Internet/Telefone,Marketing,Impostos/Taxas,Manutenção,Outros"',
    "Categoria", "Escolha a categoria do serviço ou da conta."),
    [f"C2:C{ULTIMA_LINHA}"])
add_validation(fin, nonnegative_validation("Valor"), [f"E2:E{ULTIMA_LINHA}"])
add_validation(fin, list_validation(
    '"Pago,Pendente"', "Status", "Pago = já entrou/saiu. Pendente = a receber/a pagar."),
    [f"F2:F{ULTIMA_LINHA}"])
fin.conditional_formatting.add(
    f"G2:G{ULTIMA_LINHA}",
    FormulaRule(formula=['AND($G2<>"",$G2<>"OK")'], fill=ALERT_FILL, font=ALERT_FONT))
protect(fin)

# ---------------------------------------------------------------- Clientes
cli = wb.create_sheet("Clientes")
cli.sheet_properties.tabColor = "F2B705"
cli.append(["Cliente", "WhatsApp", "Último serviço/produto", "Última compra",
            "Total gasto", "Observação"])
widths(cli, [26, 20, 30, 16, 16, 38])
prepare_rows(cli, input_cols=(1, 2, 3, 4, 5, 6), formula_cols=(),
             money_cols=(5,), date_cols=(4,))
put_demo(cli, [
    ["Cliente Fictício 01", "(11) 90000-0001", "Corte + barba", date(2026, 12, 9), 320.00, "Prefere horário no sábado"],
    ["Cliente Fictício 02", "(11) 90000-0002", "Pomada modeladora", date(2026, 12, 8), 145.00, "Compra produto todo mês"],
    ["Cliente Fictício 03", "(11) 90000-0003", "Corte degradê", date(2026, 12, 6), 210.00, ""],
    ["Cliente Fictício 04", "(11) 90000-0004", "Barba + óleo para barba", date(2026, 12, 5), 260.00, "Pacote mensal pendente"],
    ["Cliente Fictício 05", "(11) 90000-0005", "Shampoo 300ml", date(2026, 12, 3), 96.00, ""],
    ["Cliente Fictício 06", "(11) 90000-0006", "Corte + cera em pó", date(2026, 12, 2), 180.00, "Indicou um amigo"],
], cols=(1, 2, 3, 4, 5, 6))
style_header(cli, last_col=6)
cli.auto_filter.ref = f"A1:F{ULTIMA_LINHA}"
add_validation(cli, date_validation(), [f"D2:D{ULTIMA_LINHA}"])
add_validation(cli, nonnegative_validation("Total gasto"), [f"E2:E{ULTIMA_LINHA}"])
protect(cli)

for ws in wb.worksheets:
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.print_title_rows = "1:1"
dash.page_setup.orientation = "landscape"
dash.print_title_rows = "1:3"

wb.active = wb["Dashboard"]
wb.save(OUT)
print(f"Planilha gerada: {OUT}")
