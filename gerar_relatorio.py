#!/usr/bin/env python3
"""
BusinessKit Lite - gerador de relatório.

Lê a planilha de controle (BusinessKit_Lite_Demo.xlsx), valida os dados,
consolida o financeiro, lista produtos para repor e gera um relatório
em Excel (Relatorio_BusinessKit.xlsx) com um log simples no terminal.

Uso:
    python gerar_relatorio.py
    python gerar_relatorio.py minha_planilha.xlsx
"""
import sys
from collections import defaultdict
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

BASE = Path(__file__).parent
ENTRADA = Path(sys.argv[1]) if len(sys.argv) > 1 else BASE / "BusinessKit_Lite_Demo.xlsx"
SAIDA = BASE / "Relatorio_BusinessKit.xlsx"

HEADER_FILL = PatternFill("solid", fgColor="12324F")
HEADER_FONT = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
BOLD = Font(name="Calibri", bold=True, size=11)
MONEY = 'R$ #,##0.00'


def linhas(ws):
    """Retorna as linhas de dados como dicionários usando o cabeçalho da linha 1."""
    cabecalho = [c.value for c in ws[1]]
    for row in ws.iter_rows(min_row=2, values_only=True):
        if all(v is None for v in row):
            continue
        yield dict(zip(cabecalho, row))


def numero(valor, campo, avisos):
    try:
        return float(valor or 0)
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
        ws.column_dimensions[chr(64 + i)].width = largura
    ws.freeze_panes = "A2"


def main():
    if not ENTRADA.exists():
        print(f"[erro] Planilha não encontrada: {ENTRADA}")
        return 1

    wb = load_workbook(ENTRADA, data_only=True)
    avisos = []
    for aba in ("Produtos", "Financeiro", "Clientes"):
        if aba not in wb.sheetnames:
            print(f"[erro] Aba obrigatória faltando: {aba}")
            return 1

    produtos = list(linhas(wb["Produtos"]))
    financeiro = list(linhas(wb["Financeiro"]))
    clientes = list(linhas(wb["Clientes"]))

    # Estoque
    repor = []
    valor_estoque = 0.0
    for p in produtos:
        atual = numero(p.get("Estoque atual"), "Estoque atual", avisos)
        minimo = numero(p.get("Estoque mínimo"), "Estoque mínimo", avisos)
        custo = numero(p.get("Custo"), "Custo", avisos)
        valor_estoque += atual * custo
        if atual <= minimo:
            repor.append((p.get("Produto"), atual, minimo))

    # Financeiro
    receitas = despesas = a_receber = 0.0
    por_categoria = defaultdict(float)
    for f in financeiro:
        valor = numero(f.get("Valor"), "Valor", avisos)
        tipo, status = f.get("Tipo"), f.get("Status")
        if tipo == "Receita" and status == "Pago":
            receitas += valor
            por_categoria[f.get("Categoria")] += valor
        elif tipo == "Receita" and status == "Pendente":
            a_receber += valor
        elif tipo == "Despesa" and status == "Pago":
            despesas += valor
            por_categoria[f.get("Categoria")] -= valor

    ticket = (sum(numero(c.get("Total gasto"), "Total gasto", avisos) for c in clientes) / len(clientes)) if clientes else 0.0

    # Relatório
    rel = Workbook()
    rel.properties.title = "BusinessKit Lite - Relatório"
    resumo = rel.active
    resumo.title = "Resumo"
    cabecalho(resumo, ["Indicador", "Valor"], [42, 22])
    dados = [
        ("Receitas pagas", receitas, MONEY),
        ("Despesas pagas", despesas, MONEY),
        ("Saldo (receitas - despesas pagas)", receitas - despesas, MONEY),
        ("Valores a receber (pendentes)", a_receber, MONEY),
        ("Produtos cadastrados", len(produtos), "0"),
        ("Produtos para repor / no mínimo", len(repor), "0"),
        ("Valor em estoque (pelo custo)", valor_estoque, MONEY),
        ("Clientes cadastrados", len(clientes), "0"),
        ("Ticket médio por cliente", ticket, MONEY),
    ]
    for nome, valor, fmt in dados:
        resumo.append([nome, valor])
        resumo.cell(row=resumo.max_row, column=1).font = BOLD
        celula = resumo.cell(row=resumo.max_row, column=2)
        celula.number_format = fmt
        celula.font = BOLD

    aba_repor = rel.create_sheet("Estoque para repor")
    cabecalho(aba_repor, ["Produto", "Estoque atual", "Estoque mínimo"], [40, 18, 18])
    for item in repor:
        aba_repor.append(list(item))
    if not repor:
        aba_repor.append(["Nenhum produto abaixo do mínimo.", None, None])

    aba_cat = rel.create_sheet("Financeiro por categoria")
    cabecalho(aba_cat, ["Categoria", "Resultado (receitas - despesas pagas)"], [32, 40])
    for categoria, total in sorted(por_categoria.items(), key=lambda x: x[1], reverse=True):
        aba_cat.append([categoria, total])
        aba_cat.cell(row=aba_cat.max_row, column=2).number_format = MONEY

    rel.save(SAIDA)

    print(f"[ok] Relatório gerado: {SAIDA.name}")
    print(f"     Receitas pagas: R$ {receitas:,.2f} | Despesas pagas: R$ {despesas:,.2f} | Saldo: R$ {receitas - despesas:,.2f}")
    print(f"     A receber: R$ {a_receber:,.2f} | Produtos para repor: {len(repor)} | Clientes: {len(clientes)}")
    for aviso in avisos:
        print(f"[aviso] {aviso}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
