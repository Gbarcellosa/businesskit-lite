# BusinessKit Lite — Demonstração

Controle simples de **estoque, financeiro e clientes** para pequenos negócios
(barbearias, salões e pequenos comércios), em planilha Excel com um script
Python que gera um relatório consolidado.

> Todos os dados desta demonstração são **fictícios** e servem só para mostrar
> como a ferramenta funciona.

## O que tem aqui

| Arquivo | Para que serve |
|---|---|
| `BusinessKit_Lite_Demo.xlsx` | Planilha de controle com Dashboard, Produtos, Movimentações, Financeiro e Clientes |
| `gerar_relatorio.py` | Script que lê a planilha e gera o relatório |
| `Relatorio_BusinessKit.xlsx` | Relatório gerado pelo script (resumo, estoque para repor e financeiro por categoria) |
| `montar_planilha.py` | Script que gera a planilha demonstrativa do zero |

## Como usar a planilha

- **Células amarelas**: você preenche (produtos, lançamentos, clientes).
- **Células cinzas**: fórmulas automáticas — não digite por cima.
- A aba **Dashboard** mostra receitas, despesas, saldo, valores a receber,
  produtos para repor, valor em estoque e ticket médio, tudo calculado
  automaticamente a partir das outras abas.
- Na aba **Produtos**, a coluna **Status** avisa quando um item está
  "No mínimo" ou precisa "Repor agora".

## Como gerar o relatório

Requer Python 3 e a biblioteca `openpyxl`:

```bash
pip install openpyxl
python gerar_relatorio.py
```

Isso lê `BusinessKit_Lite_Demo.xlsx` e gera `Relatorio_BusinessKit.xlsx`
na mesma pasta, com um resumo no terminal. Para usar outra planilha:

```bash
python gerar_relatorio.py minha_planilha.xlsx
```

## Ideia do projeto

Muitos pequenos negócios controlam estoque e caixa no caderno ou em planilhas
soltas. O BusinessKit Lite organiza isso numa planilha única, fácil de
preencher, com indicadores automáticos e um relatório gerado por script —
sem mensalidade de sistema e sem complicação.

Projeto de portfólio de Gabriel Barcellos — estudante de Análise e
Desenvolvimento de Sistemas, com foco em suporte técnico e automação prática
para pequenos negócios.
