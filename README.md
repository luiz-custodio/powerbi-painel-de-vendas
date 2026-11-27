# Power BI: painel de vendas a partir de uma planilha

Painel em Power BI que lê uma planilha Excel de vendas e mostra faturamento, margem, pedidos e o desempenho de vendedores, produtos e cidades, sempre comparando o ano escolhido com o mesmo período do ano anterior.

É o caso mais comum em pequenas empresas: os dados já existem em uma planilha exportada do sistema, e falta enxergar o que eles dizem.

![Visão geral](imagens/01-visao-geral-claro.png)

## Que perguntas ele responde

- Quanto vendemos no ano e quanto isso é a mais ou a menos que no mesmo período do ano passado?
- Em que meses ficamos acima ou abaixo do ano anterior?
- Quais categorias, produtos, vendedores e cidades puxam o resultado, e com que margem?

## Páginas

**1. Visão geral.** Faturamento, variação sobre o ano anterior, margem e ticket médio; faturamento mês a mês contra o ano anterior; faturamento por categoria.

**2. Vendedores e produtos.** Pedidos, clientes atendidos, itens e margem em reais; tabela de vendedores com ticket médio, margem e variação; produtos mais vendidos; faturamento por cidade.

![Vendedores e produtos](imagens/02-vendedores-e-produtos-claro.png)

Os filtros de ano e de categoria valem para as duas páginas.

## Recursos de construção

- **Comparação justa com o ano anterior.** Quando o ano ainda não acabou, o ano anterior é cortado no mesmo dia da última venda registrada. Sem isso, dez meses seriam comparados com doze.
- **Modelo em estrela.** Uma tabela de vendas ligada a produto, vendedor, cliente e calendário, todas lidas da mesma planilha.
- **Medidas explícitas.** Faturamento, margem, ticket médio, pedidos e variação são medidas DAX com descrição e formato; as colunas de valor ficam ocultas para ninguém somar errado.
- **Tema claro e escuro no mesmo relatório**, trocado por um botão.
- **Atualização em um clique.** Chegaram vendas novas: acrescente as linhas na planilha e atualize.

![Visão geral em tema escuro](imagens/01-visao-geral-escuro.png)

## Números conferidos

Os valores do painel para 2026 foram comparados com um cálculo feito direto na planilha, fora do Power BI, e coincidem: faturamento de R$ 758.577, variação de +14,7%, margem de 24,5% e 1.278 pedidos.

## Dados

A planilha `dados/vendas.xlsx` é sintética: uma distribuidora fictícia com 4.813 linhas de venda entre janeiro de 2025 e outubro de 2026. Clientes, vendedores, produtos e valores foram sorteados; qualquer coincidência com dados reais é acidental.

## Como abrir

1. Abra `Vendas.pbip` no Power BI Desktop.
2. Em Transformar dados > Editar parâmetros, aponte `CaminhoArquivo` para a planilha no seu computador.
3. Clique em Atualizar.

Para refazer do zero: `python gerar_dados.py`, `python _gerador/gerar_modelo.py` e `node _gerador/gerar-relatorio.js`.

---

## English

A two-page Power BI sales dashboard built on a single Excel sheet: revenue, margin, orders, and performance by salesperson, product, and city, always against the same period of the previous year. Star schema, explicit DAX measures, a like-for-like prior-year comparison that cuts the previous year at the date of the latest sale, and a light/dark theme switch. Sample data is synthetic; the dashboard figures were checked against a calculation made directly on the spreadsheet.
