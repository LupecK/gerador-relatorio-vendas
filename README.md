# 📊 Gerador de Relatório de Vendas

> Transforma uma planilha bruta de vendas em um relatório Excel executivo com KPIs, análises e gráficos — em segundos.

---

## Problema que resolve

Pequenos negócios têm os dados, mas não têm tempo nem conhecimento para extrair insight deles. A planilha de vendas fica aberta no computador sem nunca virar uma análise útil — sem saber qual categoria puxa o faturamento, qual vendedor performa melhor, em qual mês as vendas caem.

Este script faz exatamente isso: você entrega uma planilha simples e recebe de volta um relatório profissional pronto para apresentar ao sócio, ao cliente ou ao gestor.

---

## O que o relatório mostra

- 💰 **Faturamento total, ticket médio e total de itens vendidos** — os três números que todo negócio precisa saber
- 🏷️ **Faturamento por categoria** — onde está concentrada a receita
- 📅 **Evolução mensal do faturamento** — identifica tendências e sazonalidade
- 🏆 **Top 5 produtos por faturamento** — quais itens realmente puxam o caixa
- 🧑‍💼 **Ranking de vendedores** — quem performou mais no período
- 📈 **Gráficos embutidos** — barras por categoria e linha de evolução mensal

O relatório é gerado em Excel com duas abas: **Resumo** (análises e gráficos) e **Dados** (base completa com a coluna de total calculada).

---

## Como rodar

```bash
# 1. Instalar dependências
pip install -r requirements.txt

# 2. Gerar relatório com o arquivo de exemplo
python gerador.py

# 3. Apontar para outro arquivo
python gerador.py meu_arquivo.csv

# 4. Definir nome personalizado para o relatório
python gerador.py meu_arquivo.xlsx --saida relatorio_junho.xlsx
```

Os arquivos `relatorio_vendas.xlsx` (ou o nome definido) serão criados na mesma pasta.

---

## Adaptação para o arquivo do cliente

Abra `gerador.py` e localize a constante `COLUNAS_OBRIGATORIAS`. O script espera exatamente estas colunas (em qualquer ordem, sem distinção de maiúsculas):

| Coluna esperada  | Descrição                          |
|------------------|------------------------------------|
| `data`           | Data da venda (qualquer formato)   |
| `produto`        | Nome do produto                    |
| `categoria`      | Grupo/categoria do produto         |
| `quantidade`     | Unidades vendidas                  |
| `preco_unitario` | Preço por unidade                  |
| `vendedor`       | Nome do vendedor responsável       |

Se o arquivo do cliente usar nomes diferentes (ex: `nome_produto`, `valor_unit`), renomeie as colunas no Excel antes de rodar — ou ajuste o dicionário de mapeamento diretamente no script, conforme necessário.

---

## Tecnologias

| Biblioteca   | Uso                                                       |
|--------------|-----------------------------------------------------------|
| `pandas`     | Leitura de CSV/Excel, cálculos e agrupamentos             |
| `openpyxl`   | Geração de planilha Excel com formatação e gráficos nativos |
| `argparse`   | Interface de linha de comando com ajuda embutida          |
| `logging`    | Log de execução com nível e mensagens claras              |

---

## Precisa desse trabalho feito para o seu negócio?

Posso adaptar este relatório para **qualquer planilha de vendas** — com filtros por período, múltiplas filiais, comparativo mês a mês, ou integração direta com seu sistema de gestão.

📩 Entre em contato: **delriotirj@gmail.com**
