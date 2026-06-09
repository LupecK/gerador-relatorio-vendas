"""
Gerador de Relatório de Vendas
==============================
Transforma uma planilha bruta de vendas em um relatório Excel executivo
com KPIs, análise por categoria, mês, produto e vendedor — mais gráficos.

Uso:
    python gerador.py                      # usa dados_exemplo.csv
    python gerador.py meu_arquivo.csv      # outro arquivo de entrada
    python gerador.py planilha.xlsx        # aceita Excel também
    python gerador.py dados.csv --saida relatorio_maio.xlsx
"""

import argparse
import logging
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# Constantes
# ---------------------------------------------------------------------------
COLUNAS_OBRIGATORIAS: frozenset[str] = frozenset(
    {"data", "produto", "categoria", "quantidade", "preco_unitario", "vendedor"}
)
ARQUIVO_SAIDA  = "relatorio_vendas.xlsx"
ARQUIVO_PADRAO = "dados_exemplo.csv"

FORMAT_MOEDA   = '"R$" #,##0.00'
FORMAT_INTEIRO = "#,##0"

COR_AZUL_ESCURO = "1F3864"
COR_AZUL_MEDIO  = "2F5496"
COR_AZUL_CLARO  = "D9E1F2"

log = logging.getLogger(__name__)
logging.basicConfig(
    level=logging.INFO,
    format="%(levelname)s  %(message)s",
    stream=sys.stdout,
)

# ---------------------------------------------------------------------------
# Helpers de estilo
# ---------------------------------------------------------------------------

def _cabecalho(cel, fundo: str = COR_AZUL_MEDIO) -> None:
    """Estilo de cabeçalho de coluna: fundo azul, fonte branca em negrito."""
    cel.fill      = PatternFill("solid", fgColor=fundo)
    cel.font      = Font(bold=True, color="FFFFFF")
    cel.alignment = Alignment(horizontal="center", vertical="center")


def _secao(cel) -> None:
    """Estilo de título de seção: fundo azul escuro, fonte branca."""
    cel.fill      = PatternFill("solid", fgColor=COR_AZUL_ESCURO)
    cel.font      = Font(bold=True, color="FFFFFF", size=11)
    cel.alignment = Alignment(horizontal="left", vertical="center")


def _destaque(cel) -> None:
    """Fundo cinza-azulado em células de KPI."""
    cel.fill = PatternFill("solid", fgColor=COR_AZUL_CLARO)
    cel.font = Font(bold=True)

# ---------------------------------------------------------------------------
# Leitura e validação
# ---------------------------------------------------------------------------

def carregar_dados(caminho: Path) -> pd.DataFrame:
    """
    Lê CSV ou Excel, valida colunas obrigatórias e calcula colunas derivadas.

    Parameters
    ----------
    caminho : Path
        Arquivo de entrada (.csv, .xlsx ou .xls).

    Returns
    -------
    pd.DataFrame
        DataFrame com colunas 'total' (quantidade × preço) e 'mes' derivadas.

    Raises
    ------
    FileNotFoundError
        Se o arquivo não existir no caminho informado.
    ValueError
        Se o formato não for suportado ou colunas obrigatórias estiverem ausentes.
    """
    if not caminho.exists():
        raise FileNotFoundError(
            f"Arquivo não encontrado: '{caminho}'\n"
            "Verifique o caminho e tente novamente."
        )

    sufixo = caminho.suffix.lower()
    log.info("Lendo '%s' ...", caminho.name)

    if sufixo == ".csv":
        df = pd.read_csv(caminho, parse_dates=["data"], encoding="utf-8")
    elif sufixo in {".xlsx", ".xls"}:
        df = pd.read_excel(caminho, parse_dates=["data"])
    else:
        raise ValueError(
            f"Formato '{sufixo}' não suportado. Use .csv, .xlsx ou .xls."
        )

    df.columns = df.columns.str.strip().str.lower()

    ausentes = COLUNAS_OBRIGATORIAS - set(df.columns)
    if ausentes:
        raise ValueError(
            f"Colunas obrigatórias ausentes: {', '.join(sorted(ausentes))}\n"
            f"Colunas encontradas: {', '.join(df.columns)}\n"
            "Ajuste os nomes das colunas do arquivo ou edite COLUNAS_OBRIGATORIAS no script."
        )

    df["total"] = df["quantidade"] * df["preco_unitario"]
    df["mes"]   = df["data"].dt.to_period("M")

    log.info("%d registros carregados.", len(df))
    return df

# ---------------------------------------------------------------------------
# Análise
# ---------------------------------------------------------------------------

def calcular_metricas(df: pd.DataFrame) -> dict:
    """
    Calcula indicadores e agrupamentos de vendas.

    Returns
    -------
    dict
        Chaves: faturamento_total, ticket_medio, total_itens,
        por_categoria, por_mes, top_produtos, por_vendedor.
    """
    por_categoria = (
        df.groupby("categoria")["total"]
        .sum()
        .sort_values(ascending=False)
        .reset_index()
        .rename(columns={"total": "faturamento"})
    )

    por_mes = (
        df.groupby("mes")["total"]
        .sum()
        .sort_index()
        .reset_index()
        .rename(columns={"total": "faturamento"})
    )
    por_mes["mes"] = por_mes["mes"].astype(str)

    top_produtos = (
        df.groupby("produto")["total"]
        .sum()
        .sort_values(ascending=False)
        .head(5)
        .reset_index()
        .rename(columns={"total": "faturamento"})
    )

    por_vendedor = (
        df.groupby("vendedor")["total"]
        .sum()
        .sort_values(ascending=False)
        .reset_index()
        .rename(columns={"total": "faturamento"})
    )

    return {
        "faturamento_total": float(df["total"].sum()),
        "ticket_medio":      float(df["total"].mean()),
        "total_itens":       int(df["quantidade"].sum()),
        "por_categoria":     por_categoria,
        "por_mes":           por_mes,
        "top_produtos":      top_produtos,
        "por_vendedor":      por_vendedor,
    }

# ---------------------------------------------------------------------------
# Aba Resumo
# ---------------------------------------------------------------------------

def criar_aba_resumo(ws, metricas: dict) -> None:
    """Escreve KPIs, tabelas de análise e gráficos na aba Resumo."""

    # Título principal
    ws.merge_cells("A1:H1")
    t = ws.cell(row=1, column=1, value="RELATÓRIO EXECUTIVO DE VENDAS")
    t.fill      = PatternFill("solid", fgColor=COR_AZUL_ESCURO)
    t.font      = Font(bold=True, color="FFFFFF", size=14)
    t.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 32

    ws["A2"] = f"Gerado em: {datetime.now().strftime('%d/%m/%Y às %H:%M')}"
    ws["A2"].font = Font(italic=True, color="888888")

    row = 4

    # --- Indicadores Principais ---
    ws.merge_cells(f"A{row}:C{row}")
    c = ws.cell(row=row, column=1, value="INDICADORES PRINCIPAIS")
    _secao(c)
    ws.row_dimensions[row].height = 20
    row += 1

    for col, txt in enumerate(["INDICADOR", "VALOR"], start=1):
        _cabecalho(ws.cell(row=row, column=col, value=txt))
    row += 1

    for label, valor, fmt in [
        ("Faturamento Total",      metricas["faturamento_total"], FORMAT_MOEDA),
        ("Ticket Médio",            metricas["ticket_medio"],      FORMAT_MOEDA),
        ("Total de Itens Vendidos", metricas["total_itens"],       FORMAT_INTEIRO),
    ]:
        ws.cell(row=row, column=1, value=label).font = Font(bold=True)
        c = ws.cell(row=row, column=2, value=valor)
        c.number_format = fmt
        _destaque(c)
        row += 1

    row += 1

    # --- Faturamento por Categoria ---
    ws.merge_cells(f"A{row}:C{row}")
    c = ws.cell(row=row, column=1, value="FATURAMENTO POR CATEGORIA")
    _secao(c)
    ws.row_dimensions[row].height = 20
    row += 1

    for col, txt in enumerate(["CATEGORIA", "FATURAMENTO (R$)"], start=1):
        _cabecalho(ws.cell(row=row, column=col, value=txt))
    cat_header_row = row
    row += 1
    cat_data_start = row

    for _, r in metricas["por_categoria"].iterrows():
        ws.cell(row=row, column=1, value=r["categoria"])
        ws.cell(row=row, column=2, value=r["faturamento"]).number_format = FORMAT_MOEDA
        row += 1
    cat_data_end = row - 1

    row += 1

    # --- Faturamento por Mês ---
    ws.merge_cells(f"A{row}:C{row}")
    c = ws.cell(row=row, column=1, value="FATURAMENTO POR MÊS")
    _secao(c)
    ws.row_dimensions[row].height = 20
    row += 1

    for col, txt in enumerate(["MÊS", "FATURAMENTO (R$)"], start=1):
        _cabecalho(ws.cell(row=row, column=col, value=txt))
    mes_header_row = row
    row += 1
    mes_data_start = row

    for _, r in metricas["por_mes"].iterrows():
        ws.cell(row=row, column=1, value=r["mes"])
        ws.cell(row=row, column=2, value=r["faturamento"]).number_format = FORMAT_MOEDA
        row += 1
    mes_data_end = row - 1

    row += 1

    # --- Top 5 Produtos ---
    ws.merge_cells(f"A{row}:C{row}")
    c = ws.cell(row=row, column=1, value="TOP 5 PRODUTOS POR FATURAMENTO")
    _secao(c)
    ws.row_dimensions[row].height = 20
    row += 1

    for col, txt in enumerate(["PRODUTO", "FATURAMENTO (R$)"], start=1):
        _cabecalho(ws.cell(row=row, column=col, value=txt))
    row += 1

    for _, r in metricas["top_produtos"].iterrows():
        ws.cell(row=row, column=1, value=r["produto"])
        ws.cell(row=row, column=2, value=r["faturamento"]).number_format = FORMAT_MOEDA
        row += 1

    row += 1

    # --- Faturamento por Vendedor ---
    ws.merge_cells(f"A{row}:C{row}")
    c = ws.cell(row=row, column=1, value="FATURAMENTO POR VENDEDOR")
    _secao(c)
    ws.row_dimensions[row].height = 20
    row += 1

    for col, txt in enumerate(["VENDEDOR", "FATURAMENTO (R$)"], start=1):
        _cabecalho(ws.cell(row=row, column=col, value=txt))
    row += 1

    for _, r in metricas["por_vendedor"].iterrows():
        ws.cell(row=row, column=1, value=r["vendedor"])
        ws.cell(row=row, column=2, value=r["faturamento"]).number_format = FORMAT_MOEDA
        row += 1

    row += 2

    # --- Seção de Gráficos ---
    ws.merge_cells(f"A{row}:O{row}")
    c = ws.cell(row=row, column=1, value="ANÁLISE GRÁFICA")
    _secao(c)
    ws.row_dimensions[row].height = 20
    charts_row = row + 1

    # Gráfico de barras: faturamento por categoria
    chart_cat = BarChart()
    chart_cat.type        = "col"
    chart_cat.title       = "Faturamento por Categoria"
    chart_cat.y_axis.title = "R$"
    chart_cat.style       = 10
    chart_cat.width       = 13
    chart_cat.height      = 9

    data_ref = Reference(ws, min_col=2, min_row=cat_header_row, max_row=cat_data_end)
    cats_ref = Reference(ws, min_col=1, min_row=cat_data_start, max_row=cat_data_end)
    chart_cat.add_data(data_ref, titles_from_data=True)
    chart_cat.set_categories(cats_ref)
    ws.add_chart(chart_cat, f"A{charts_row}")

    # Gráfico de linha: evolução mensal
    chart_mes = LineChart()
    chart_mes.title        = "Evolução Mensal do Faturamento"
    chart_mes.y_axis.title = "R$"
    chart_mes.style        = 10
    chart_mes.width        = 13
    chart_mes.height       = 9

    data_ref = Reference(ws, min_col=2, min_row=mes_header_row, max_row=mes_data_end)
    cats_ref = Reference(ws, min_col=1, min_row=mes_data_start, max_row=mes_data_end)
    chart_mes.add_data(data_ref, titles_from_data=True)
    chart_mes.set_categories(cats_ref)
    ws.add_chart(chart_mes, f"H{charts_row}")

    # Larguras das colunas
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 15

# ---------------------------------------------------------------------------
# Aba Dados
# ---------------------------------------------------------------------------

def criar_aba_dados(ws, df: pd.DataFrame) -> None:
    """Escreve a base completa de vendas com cabeçalho formatado."""
    colunas    = ["data", "produto", "categoria", "quantidade", "preco_unitario", "vendedor", "total"]
    cabecalhos = ["DATA", "PRODUTO", "CATEGORIA", "QTDE", "PREÇO UNIT. (R$)", "VENDEDOR", "TOTAL (R$)"]

    for col_idx, cab in enumerate(cabecalhos, start=1):
        _cabecalho(ws.cell(row=1, column=col_idx, value=cab))
    ws.row_dimensions[1].height = 20

    for row_idx, (_, row) in enumerate(df[colunas].iterrows(), start=2):
        for col_idx, campo in enumerate(colunas, start=1):
            val = row[campo]

            if campo == "data" and hasattr(val, "to_pydatetime"):
                val = val.to_pydatetime()

            c = ws.cell(row=row_idx, column=col_idx, value=val)

            if campo == "data":
                c.number_format = "dd/mm/yyyy"
            elif campo in {"preco_unitario", "total"}:
                c.number_format = FORMAT_MOEDA
            elif campo == "quantidade":
                c.number_format = FORMAT_INTEIRO

    ws.freeze_panes = "A2"

    for col_letra, width in zip("ABCDEFG", [14, 28, 16, 8, 18, 20, 18]):
        ws.column_dimensions[col_letra].width = width

# ---------------------------------------------------------------------------
# Orquestração
# ---------------------------------------------------------------------------

def gerar_relatorio(df: pd.DataFrame, metricas: dict, caminho_saida: Path) -> None:
    """Cria o workbook Excel com as abas Resumo e Dados."""
    log.info("Gerando relatório Excel...")

    wb = Workbook()
    ws_resumo = wb.active
    ws_resumo.title = "Resumo"
    criar_aba_resumo(ws_resumo, metricas)

    ws_dados = wb.create_sheet("Dados")
    criar_aba_dados(ws_dados, df)

    wb.save(caminho_saida)
    log.info("Relatório salvo: '%s'", caminho_saida)

# ---------------------------------------------------------------------------
# Saída no terminal
# ---------------------------------------------------------------------------

def _fmt_brl(valor: float) -> str:
    """Formata float como moeda brasileira (R$ 1.234,56)."""
    return "R$ " + f"{valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def imprimir_resumo(metricas: dict, caminho_saida: Path) -> None:
    """Exibe resumo executivo no terminal."""
    cat_campea      = metricas["por_categoria"].iloc[0]
    melhor_vendedor = metricas["por_vendedor"].iloc[0]
    total_itens_fmt = f"{metricas['total_itens']:,}".replace(",", ".")

    linha = "=" * 60
    print(f"\n{linha}")
    print("   RELATÓRIO EXECUTIVO DE VENDAS")
    print(f"   Gerado em: {datetime.now().strftime('%d/%m/%Y às %H:%M')}")
    print(linha)
    print(f"\n   Faturamento Total  : {_fmt_brl(metricas['faturamento_total'])}")
    print(f"   Ticket Médio       : {_fmt_brl(metricas['ticket_medio'])}")
    print(f"   Total de Itens     : {total_itens_fmt}")
    print(f"   Categoria Campeã   : {cat_campea['categoria']} ({_fmt_brl(cat_campea['faturamento'])})")
    print(f"   Melhor Vendedor    : {melhor_vendedor['vendedor']} ({_fmt_brl(melhor_vendedor['faturamento'])})")
    print(f"\n   Relatório salvo em : {caminho_saida}")
    print(f"{linha}\n")

# ---------------------------------------------------------------------------
# Ponto de entrada
# ---------------------------------------------------------------------------

def main() -> None:
    """Processa argumentos, gera relatório e exibe resumo no terminal."""
    parser = argparse.ArgumentParser(
        description="Transforma planilha de vendas em relatório Excel executivo."
    )
    parser.add_argument(
        "arquivo",
        nargs="?",
        default=ARQUIVO_PADRAO,
        help=f"Arquivo de entrada (.csv ou .xlsx). Padrão: {ARQUIVO_PADRAO}",
    )
    parser.add_argument(
        "--saida",
        default=ARQUIVO_SAIDA,
        help=f"Nome do relatório gerado. Padrão: {ARQUIVO_SAIDA}",
    )
    args = parser.parse_args()

    try:
        df       = carregar_dados(Path(args.arquivo))
        metricas = calcular_metricas(df)
        gerar_relatorio(df, metricas, Path(args.saida))
        imprimir_resumo(metricas, Path(args.saida))
    except FileNotFoundError as exc:
        log.error("%s", exc)
        sys.exit(1)
    except ValueError as exc:
        log.error("Dados inválidos — %s", exc)
        sys.exit(1)


if __name__ == "__main__":
    main()
