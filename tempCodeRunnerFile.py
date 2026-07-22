from funcoes import (
    resumo_vendas,
    top_produtos,
    top_lojas,
    top_clientes,
    gerar_relatorio_excel
)

print("Lendo arquivos...")

vendas2020 = pd.read_excel("dados/Base Vendas - 2020.xlsx")
vendas2021 = pd.read_excel("dados/Base Vendas - 2021.xlsx")
vendas2022 = pd.read_excel("dados/Base Vendas - 2022.xlsx")

devolucoes = pd.read_excel("dados/Base Devoluções.xlsx")

clientes = pd.read_excel(
    "dados/Cadastro Clientes.xlsx",
    header=2
)

clientes = clientes.drop(columns=["Unnamed: 10", "Unnamed: 11"])

devolucoes = devolucoes.drop_duplicates()

vendas = pd.concat(
    [vendas2020, vendas2021, vendas2022],
    ignore_index=True
)

base_final = vendas.merge(
    clientes,
    on="ID Cliente",
    how="left"
)

# ================================
# RELATÓRIO
# ================================

resumo_vendas(base_final)

top_produtos(base_final)

top_lojas(base_final)

top_clientes(base_final)

# ================================
# EXPORTAÇÃO
# ================================

base_final.to_excel(
    "relatorios/Base Final.xlsx",
    index=False
)

print("\nBase Final exportada com sucesso!")

gerar_relatorio_excel(base_final)