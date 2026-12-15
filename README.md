# BusinessKit Lite v1.0

Controle simples de **estoque, financeiro e clientes** para pequenos negócios
(barbearias, salões e pequenos comércios), em planilha Excel — sem mensalidade
de sistema e sem complicação.

> Todos os dados que vêm na planilha são **fictícios**, só de exemplo.
> Apague e troque pelos dados reais do negócio.

## Arquivos

| Arquivo | Para que serve |
|---|---|
| `BusinessKit_Lite_v1.0.xlsx` | Planilha de controle: Como usar, Dashboard, Produtos, Movimentações, Financeiro e Clientes |
| `montar_planilha.py` | Script que gera a planilha v1.0 do zero (com os dados fictícios) |
| `gerar_relatorio.py` | Script de **portfólio** que lê a planilha e gera um relatório consolidado |
| `Relatorio_BusinessKit.xlsx` | Relatório gerado pelo script a partir dos dados fictícios |
| `BusinessKit_Lite_Demo.xlsx` | Demo antiga, mantida só como referência histórica — não use para controlar negócio de verdade |

## Como a v1.0 funciona

- **Células amarelas**: você preenche. **Células cinzas**: fórmulas automáticas.
  As abas são protegidas contra acidente (senha: `businesskit` — não é segredo,
  é só para ninguém apagar fórmula sem querer). O filtro funciona normalmente.
- **Produto (compra/venda) é lançado só em Movimentações.** A Entrada sobe o
  estoque, a Saída baixa, e o valor entra no Dashboard. Saída de uso interno,
  perda ou quebra entra com valor unitário **0**, para baixar o estoque sem
  virar venda.
- **Financeiro guarda só serviços e contas** (Receita/Despesa, Pago/Pendente).
  Não lance compra/venda de produto aqui, senão conta duas vezes — o Dashboard
  já soma os dois lados e mostra a quebra: serviços + vendas de produtos,
  contas + compras de produtos, saldo, a receber, a pagar.
- **Estoque atual é fórmula**: estoque inicial + entradas − saídas. O Status
  avisa "Repor agora", "No mínimo" e "Estoque negativo". Linhas já vêm
  preparadas com fórmulas e validação até a linha 500: produto novo entra
  calculado, sem erro nem falso alerta nas linhas vazias.
- **Conferência**: a coluna Conferência sinaliza "Linha incompleta" quando
  falta campo num lançamento. Listas suspensas (tipo, categoria, status,
  código do produto), valores negativos e datas inválidas são barrados na
  digitação.
- **Backup semanal**: salve uma cópia na sua nuvem com a data no nome
  (ex.: `BusinessKit_2026-12-14.xlsx`). Detalhes na aba **Como usar** da
  própria planilha.
- Limite conhecido: venda de produto fiada entra no Dashboard pelo total da
  Saída, como recebida — anote na Observação e acompanhe pelo cliente. A
  planilha não emite nota fiscal nem integra com banco/WhatsApp/maquininha.

## Sobre o script de relatório

`gerar_relatorio.py` é peça de **portfólio/demonstração técnica** e **não faz
parte do pacote do cliente**, que usa só a planilha. Ele recalcula estoque e
totais a partir dos lançamentos (sem depender de fórmula salva), aceita
"pago"/"PAGO"/" Pago " como o mesmo status e responde com erro amigável —
sem traceback — se o arquivo estiver corrompido ou faltar aba/coluna.

Requer Python 3 e `openpyxl`:

```bash
pip install openpyxl
python montar_planilha.py     # gera BusinessKit_Lite_v1.0.xlsx
python gerar_relatorio.py     # gera Relatorio_BusinessKit.xlsx
python gerar_relatorio.py minha_planilha.xlsx   # outra planilha v1.0
```

## Antes de cobrar: piloto

Planilha pronta solta vale pouco (template avulso é barato); o que tem valor é
**implantação + configuração inicial + treinamento**. Por isso, antes de vender,
o primeiro caso roda como **piloto gratuito de 2 semanas** em troca de feedback
honesto: se a pessoa não lançar no dia a dia, o problema é o processo, não o
preço — e é melhor descobrir isso no piloto do que depois de cobrar.

Projeto de Gabriel Barcellos — estudante de Análise e Desenvolvimento de
Sistemas, com foco em suporte técnico e automação prática para pequenos
negócios.
