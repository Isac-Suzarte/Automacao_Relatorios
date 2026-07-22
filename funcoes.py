import pandas as pd

from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


# =====================================================
# RESUMO EXECUTIVO
# =====================================================

def resumo_vendas(base_vendas):

    print("\n" + "=" * 60)
    print("PAINEL EXECUTIVO")
    print("=" * 60)

    print(f"📦 Total de registros : {len(base_vendas):,}")
    print(f"👥 Clientes únicos    : {base_vendas['ID Cliente'].nunique():,}")
    print(f"🏪 Lojas              : {base_vendas['ID Loja'].nunique():,}")
    print(f"🛒 Produtos (SKU)     : {base_vendas['SKU'].nunique():,}")
    print(f"📈 Quantidade vendida : {base_vendas['Qtd Vendida'].sum():,}")

    print("=" * 60)


# =====================================================
# TOP PRODUTOS
# =====================================================

def top_produtos(base_vendas):

    print("\nTOP 10 PRODUTOS (SKU)\n")

    ranking = (
        base_vendas
        .groupby("SKU")["Qtd Vendida"]
        .sum()
        .sort_values(ascending=False)
        .head(10)
    )

    print(ranking)


# =====================================================
# TOP LOJAS
# =====================================================

def top_lojas(base_vendas):

    print("\nTOP 10 LOJAS\n")

    ranking = (
        base_vendas
        .groupby("ID Loja")["Qtd Vendida"]
        .sum()
        .sort_values(ascending=False)
        .head(10)
    )

    print(ranking)


# =====================================================
# TOP CLIENTES
# =====================================================

def top_clientes(base_vendas):

    print("\nTOP 10 CLIENTES\n")

    ranking = (
        base_vendas
        .groupby(
            ["ID Cliente", "Primeiro Nome", "Sobrenome"]
        )["Qtd Vendida"]
        .sum()
        .sort_values(ascending=False)
        .head(10)
        .reset_index()
    )

    print(ranking)


# =====================================================
# RELATÓRIO EXECUTIVO
# =====================================================

def gerar_relatorio_excel(base_final):

    resumo = pd.DataFrame({
        "Indicador": [
            "Total de registros",
            "Clientes únicos",
            "Lojas",
            "Produtos (SKU)",
            "Quantidade vendida"
        ],
        "Valor": [
            len(base_final),
            base_final["ID Cliente"].nunique(),
            base_final["ID Loja"].nunique(),
            base_final["SKU"].nunique(),
            base_final["Qtd Vendida"].sum()
        ]
    })

    produtos = (
        base_final
        .groupby("SKU")["Qtd Vendida"]
        .sum()
        .sort_values(ascending=False)
        .head(10)
        .reset_index()
    )

    lojas = (
        base_final
        .groupby("ID Loja")["Qtd Vendida"]
        .sum()
        .sort_values(ascending=False)
        .head(10)
        .reset_index()
    )

    clientes = (
        base_final
        .groupby(
            ["ID Cliente", "Primeiro Nome", "Sobrenome"]
        )["Qtd Vendida"]
        .sum()
        .sort_values(ascending=False)
        .head(10)
        .reset_index()
    )

    caminho = "relatorios/Relatorio Executivo.xlsx"

    with pd.ExcelWriter(
        caminho,
        engine="openpyxl"
    ) as writer:

        resumo.to_excel(
            writer,
            sheet_name="Resumo",
            index=False
        )

        produtos.to_excel(
            writer,
            sheet_name="Top Produtos",
            index=False
        )

        lojas.to_excel(
            writer,
            sheet_name="Top Lojas",
            index=False
        )

        clientes.to_excel(
            writer,
            sheet_name="Top Clientes",
            index=False
        )

        workbook = writer.book

        azul = PatternFill(
            fill_type="solid",
            fgColor="1F4E78"
        )

        fonte = Font(
            color="FFFFFF",
            bold=True
        )

        alinhamento = Alignment(
            horizontal="center",
            vertical="center"
        )

        for aba in workbook.sheetnames:

            ws = workbook[aba]

            # Formatar cabeçalho
            for cell in ws[1]:
                cell.fill = azul
                cell.font = fonte
                cell.alignment = alinhamento

            # Ajustar largura das colunas
            for coluna in ws.columns:

                tamanho = max(
                    len(str(c.value)) if c.value else 0
                    for c in coluna
                )

                letra = get_column_letter(
                    coluna[0].column
                )

                ws.column_dimensions[
                    letra
                ].width = tamanho + 3

            # Congelar primeira linha
            ws.freeze_panes = "A2"

            # Adicionar filtros
            ws.auto_filter.ref = ws.dimensions

    print("\nRelatório Executivo exportado com sucesso!")