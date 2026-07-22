import pandas as pd

from funcoes import (
    resumo_vendas,
    top_produtos,
    top_lojas,
    top_clientes,
    gerar_relatorio_excel
)

print("=" * 60)
print("SISTEMA DE AUTOMAÇÃO DE RELATÓRIOS DE VENDAS")
print("=" * 60)
print("\nLendo arquivos...")

# =====================================
# LEITURA DOS ARQUIVOS
# =====================================

vendas2020 = pd.read_excel("dados/Base Vendas - 2020.xlsx")
vendas2021 = pd.read_excel("dados/Base Vendas - 2021.xlsx")
vendas2022 = pd.read_excel("dados/Base Vendas - 2022.xlsx")

devolucoes = pd.read_excel("dados/Base Devoluções.xlsx")

clientes = pd.read_excel(
    "dados/Cadastro Clientes.xlsx",
    header=2
)

# =====================================
# TRATAMENTO DOS DADOS
# =====================================

clientes = clientes.drop(
    columns=["Unnamed: 10", "Unnamed: 11"],
    errors="ignore"
)

devolucoes = devolucoes.drop_duplicates()

# Junta as vendas dos três anos
vendas = pd.concat(
    [vendas2020, vendas2021, vendas2022],
    ignore_index=True
)

# Junta as informações dos clientes
base_final = vendas.merge(
    clientes,
    on="ID Cliente",
    how="left"
)

print("\nDados processados com sucesso!")

# =====================================
# RELATÓRIOS NO TERMINAL
# =====================================

resumo_vendas(base_final)

top_produtos(base_final)

top_lojas(base_final)

top_clientes(base_final)

# =====================================
# EXPORTAÇÃO DOS ARQUIVOS
# =====================================

base_final.to_excel(
    "relatorios/Base Final.xlsx",
    index=False
)

gerar_relatorio_excel(base_final)

print("\nBase Final exportada com sucesso!")

print("\nProjeto finalizado com sucesso!")
print("Arquivos gerados na pasta 'relatorios'.")
print("=" * 60)