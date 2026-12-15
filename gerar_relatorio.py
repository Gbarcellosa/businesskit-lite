#!/usr/bin/env python3
"""
BusinessKit Lite v1.0 - gerador de relatório (script de portfólio).

Lê a planilha BusinessKit_Lite_v1.0.xlsx, consolida o resultado do mesmo
jeito que o Dashboard (serviços + vendas de produtos; contas + compras de
produtos, sem duplicar), lista produtos para repor e gera
Relatorio_BusinessKit.xlsx com um resumo no terminal.

Este script é peça de portfólio/demonstração técnica: ele NÃO faz parte do
pacote entregue ao cliente, que usa só a planilha.

Detalhes de robustez:
- Não depende dos valores calculados gravados no arquivo (planilha recém-
  gerada ainda não tem resultado de fórmula salvo): recalcula estoque e
  totais a partir dos lançamentos.
- Tipo/Status são comparados sem diferenciar maiúsculas, espaços ou
  acentos ("pago", " Pago " e "PAGO" contam igual).
- Arquivo corrompido, aba ou coluna faltando geram erro amigável,
  sem traceback.

Uso:
    python gerar_relatorio.py
    python gerar_relatorio.py minha_planilha.xlsx
"""
import sys
import unicodedata
from collections import defaultdict
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

BASE = Path(__file__).parent
ENTRADA = Path(sys.argv[1]) if len(sys.argv) > 1 else BASE / "BusinessKit_Lite_v1.0.xlsx"
SAIDA = BASE / "Relatorio_BusinessKit.xlsx"

HEADER_FILL = PatternFill("solid", fgColor="12324F")
HEADER_FONT = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
BOLD = Font(name="Calibri", bold=True, size=11)
MONEY = 'R$ #,##0.00'

ABAS_OBRIGATORIAS = ("Produtos", "Movimentações", "Financeiro", "Clientes")
COLUNAS = {
    "Produtos": ("Código", "Produto", "Custo", "Estoque inicial", "Estoque mínimo"),
    "Movimentações": ("Data", "Tipo", "Código do produto", "Quantidade", "Valor unitário"),
    "Financeiro": ("Data", "Tipo", "Categoria", "Descrição", "Valor", "Status"),
    "Clientes": ("Cliente", "Total gasto"),
}


def norm(valor):
    """Normaliza texto p/ comparação: sem espaços nas pontas, minúsculas, sem acento."""
    texto = unicodedata.normalize("NFKD", str(valor or "").strip().casefold())
    return "".join(c for c in texto if not unicodedata.combining(c))


def linhas(ws, chave):
    """Linhas de dados como dicts (cabeçalho da linha 1), ignorando linhas
    preparadas vazias. `chave` = colunas que identificam uma linha de verdade."""
    cabecalho = [c.value for c in ws[1]]
    for row in ws.iter_rows(min_row=2, values_only=True):
        registro = dict(zip(cabecalho, row))
        if all(registro.get(c) in (None, "") for c in chave):
            continue
        yield registro


def numero(valor, campo, avisos):
    if valor in (None, ""):
        return 0.0
    try:
        return float(valor)
    except (TypeError, ValueError):
        avisos.append(f"Valor não numérico em '{campo}': {valor!r} (tratado como 0)")
        return 0.0


def cabecalho(ws, titulos, larguras):
    ws.append(titulos)
    for cell in ws[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i, largura in enumerate(larguras, start=1):
        ws.column_dimensions[get_column_letter(i)].width = largura
    ws.freeze_panes = "A2"


def erro(mensagem):
    print(f"[erro] {mensagem}")
    return 1


def main():
    if not ENTRADA.exists():
        return erro(f"Planilha não encontrada: {ENTRADA}\n"
                    "       Rode antes: python montar_planilha.py")
    try:
        wb = load_workbook(ENTRADA, data_only=True)
    except Exception:
        return erro(f"Não consegui abrir '{ENTRADA.name}'. O arquivo pode estar "
                    "corrompido ou não ser uma planilha .xlsx válida. "
                    "Confira o arquivo e tente de novo.")

    faltando = [aba for aba in ABAS_OBRIGATORIAS if aba not in wb.sheetnames]
    if faltando:
        return erro("Aba(s) obrigatória(s) faltando na planilha: "
                    + ", ".join(faltando)
                    + ". Use a planilha do BusinessKit Lite v1.0 sem renomear as abas.")
    for aba, colunas in COLUNAS.items():
        presentes = {c.value for c in wb[aba][1]}
        ausentes = [c for c in colunas if c not in presentes]
        if ausentes:
            return erro(f"Coluna(s) faltando na aba '{aba}': " + ", ".join(ausentes)
                        + ". Confira se o cabeçalho da linha 1 não foi alterado.")

    avisos = []
    produtos = list(linhas(wb["Produtos"], chave=("Código", "Produto")))
    movimentacoes = list(linhas(wb["Movimentações"], chave=("Data", "Tipo", "Código do produto")))
    financeiro = list(linhas(wb["Financeiro"], chave=("Data", "Tipo", "Descrição", "Valor")))
    clientes = list(linhas(wb["Clientes"], chave=("Cliente",)))

    # --- Movimentações: compras, vendas e efeito no estoque ----------------
    compras = vendas = 0.0
    entradas_por_codigo = defaultdict(float)
    saidas_por_codigo = defaultdict(float)
    codigos_conhecidos = {str(p.get("Código")).strip() for p in produtos if p.get("Código")}
    for m in movimentacoes:
        tipo = norm(m.get("Tipo"))
        codigo = str(m.get("Código do produto") or "").strip()
        qtd = numero(m.get("Quantidade"), "Quantidade", avisos)
        unit = numero(m.get("Valor unitário"), "Valor unitário", avisos)
        total = qtd * unit
        if not m.get("Data") or not tipo or not codigo or m.get("Quantidade") in (None, "") \
                or m.get("Valor unitário") in (None, ""):
            avisos.append(f"Movimentação incompleta (código {codigo or '?'}): confira a linha na planilha.")
        if codigo and codigo not in codigos_conhecidos:
            avisos.append(f"Código '{codigo}' em Movimentações não existe na aba Produtos.")
        if tipo == "entrada":
            compras += total
            entradas_por_codigo[codigo] += qtd
        elif tipo == "saida":
            vendas += total
            saidas_por_codigo[codigo] += qtd
        elif tipo:
            avisos.append(f"Tipo de movimentação desconhecido: {m.get('Tipo')!r} (use Entrada ou Saída).")

    # --- Estoque recalculado: inicial + entradas - saídas ------------------
    repor = []
    valor_estoque = 0.0
    for p in produtos:
        codigo = str(p.get("Código") or "").strip()
        inicial = numero(p.get("Estoque inicial"), "Estoque inicial", avisos)
        minimo = numero(p.get("Estoque mínimo"), "Estoque mínimo", avisos)
        custo = numero(p.get("Custo"), "Custo", avisos)
        atual = inicial + entradas_por_codigo.get(codigo, 0.0) - saidas_por_codigo.get(codigo, 0.0)
        valor_estoque += atual * custo
        if atual < 0:
            repor.append((p.get("Produto"), atual, minimo, "Estoque negativo"))
        elif atual < minimo:
            repor.append((p.get("Produto"), atual, minimo, "Repor agora"))
        elif atual == minimo:
            repor.append((p.get("Produto"), atual, minimo, "No mínimo"))

    # --- Financeiro: só serviços e contas ----------------------------------
    servicos = contas = a_receber = a_pagar = 0.0
    por_categoria = defaultdict(float)
    for f in financeiro:
        valor = numero(f.get("Valor"), "Valor", avisos)
        tipo, status = norm(f.get("Tipo")), norm(f.get("Status"))
        categoria = f.get("Categoria") or "Sem categoria"
        if tipo == "receita" and status == "pago":
            servicos += valor
            por_categoria[categoria] += valor
        elif tipo == "receita" and status == "pendente":
            a_receber += valor
        elif tipo == "despesa" and status == "pago":
            contas += valor
            por_categoria[categoria] -= valor
        elif tipo == "despesa" and status == "pendente":
            a_pagar += valor
        elif tipo or status:
            avisos.append(f"Lançamento do Financeiro não reconhecido: "
                          f"Tipo={f.get('Tipo')!r}, Status={f.get('Status')!r} "
                          "(use Receita/Despesa e Pago/Pendente).")
    por_categoria["Vendas de produtos (Movimentações)"] += vendas
    por_categoria["Compras de produtos (Movimentações)"] -= compras

    receitas = servicos + vendas
    despesas = contas + compras
    saldo = receitas - despesas
    ticket = (sum(numero(c.get("Total gasto"), "Total gasto", avisos) for c in clientes)
              / len(clientes)) if clientes else 0.0

    # --- Relatório ----------------------------------------------------------
    rel = Workbook()
    rel.properties.title = "BusinessKit Lite v1.0 - Relatório"
    resumo = rel.active
    resumo.title = "Resumo"
    cabecalho(resumo, ["Indicador", "Valor"], [46, 22])
    dados = [
        ("Serviços recebidos (Financeiro, pagos)", servicos, MONEY),
        ("Vendas de produtos (Movimentações, saídas)", vendas, MONEY),
        ("Receitas totais", receitas, MONEY),
        ("Contas e serviços pagos (Financeiro)", contas, MONEY),
        ("Compras de produtos (Movimentações, entradas)", compras, MONEY),
        ("Despesas totais", despesas, MONEY),
        ("Saldo (receitas - despesas)", saldo, MONEY),
        ("A receber (serviços pendentes)", a_receber, MONEY),
        ("A pagar (contas pendentes)", a_pagar, MONEY),
        ("Produtos cadastrados", len(produtos), "0"),
        ("Produtos para repor / no mínimo / negativo", len(repor), "0"),
        ("Valor em estoque (pelo custo)", valor_estoque, MONEY),
        ("Clientes cadastrados", len(clientes), "0"),
        ("Ticket médio por cliente", ticket, MONEY),
        ("Movimentações registradas", len(movimentacoes), "0"),
    ]
    for nome, valor, fmt in dados:
        resumo.append([nome, valor])
        resumo.cell(row=resumo.max_row, column=1).font = BOLD
        celula = resumo.cell(row=resumo.max_row, column=2)
        celula.number_format = fmt
        celula.font = BOLD

    aba_repor = rel.create_sheet("Estoque para repor")
    cabecalho(aba_repor, ["Produto", "Estoque atual", "Estoque mínimo", "Status"], [40, 18, 18, 20])
    for item in repor:
        aba_repor.append(list(item))
    if not repor:
        aba_repor.append(["Nenhum produto abaixo do mínimo.", None, None, None])

    aba_cat = rel.create_sheet("Resultado por categoria")
    cabecalho(aba_cat, ["Categoria", "Resultado (receitas - despesas)"], [44, 36])
    for categoria, total in sorted(por_categoria.items(), key=lambda x: x[1], reverse=True):
        aba_cat.append([categoria, total])
        aba_cat.cell(row=aba_cat.max_row, column=2).number_format = MONEY

    try:
        rel.save(SAIDA)
    except OSError:
        return erro(f"Não consegui gravar '{SAIDA.name}'. Feche o relatório se ele "
                    "estiver aberto no Excel e tente de novo.")

    print(f"[ok] Relatório gerado: {SAIDA.name} (a partir de {ENTRADA.name})")
    print(f"     Receitas: R$ {receitas:,.2f} (serviços R$ {servicos:,.2f} + produtos R$ {vendas:,.2f})")
    print(f"     Despesas: R$ {despesas:,.2f} (contas R$ {contas:,.2f} + compras R$ {compras:,.2f})")
    print(f"     Saldo: R$ {saldo:,.2f} | A receber: R$ {a_receber:,.2f} | A pagar: R$ {a_pagar:,.2f}")
    print(f"     Produtos para repor: {len(repor)} | Valor em estoque: R$ {valor_estoque:,.2f} "
          f"| Clientes: {len(clientes)}")
    for aviso in avisos:
        print(f"[aviso] {aviso}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
