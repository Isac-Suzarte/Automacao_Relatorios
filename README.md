# 📊 Sistema de Automação de Relatórios de Vendas

## 📌 Sobre o Projeto

Este projeto foi desenvolvido em Python com o objetivo de automatizar a consolidação, análise e geração de relatórios de vendas a partir de múltiplas bases em Excel.

O sistema realiza todo o processamento automaticamente, desde a leitura dos arquivos até a criação de um relatório executivo em Excel.

---

## 🚀 Funcionalidades

- 📂 Leitura automática de múltiplos arquivos Excel
- 🧹 Limpeza e tratamento dos dados
- 🔄 Consolidação das vendas de diferentes anos
- 👥 Integração com cadastro de clientes
- 📈 Geração de indicadores executivos
- 🏆 Ranking dos 10 produtos mais vendidos
- 🏪 Ranking das 10 lojas com maior volume de vendas
- 👤 Ranking dos 10 clientes com maior quantidade de compras
- 📄 Exportação automática da base consolidada
- 📊 Geração de um Relatório Executivo formatado em Excel

---

## 🛠️ Tecnologias Utilizadas

- Python 3
- Pandas
- OpenPyXL

---

## 📁 Estrutura do Projeto

```
Automacao_Relatorios/
│
├── dados/
│   ├── Base Vendas - 2020.xlsx
│   ├── Base Vendas - 2021.xlsx
│   ├── Base Vendas - 2022.xlsx
│   ├── Base Devoluções.xlsx
│   └── Cadastro Clientes.xlsx
│
├── relatorios/
│   ├── Base Final.xlsx
│   └── Relatorio Executivo.xlsx
│
├── funcoes.py
├── main.py
├── requirements.txt
└── README.md
```

---

## ▶️ Como executar

### 1. Clone o repositório

```bash
git clone https://github.com/SEU-USUARIO/Automacao_Relatorios.git
```

### 2. Entre na pasta

```bash
cd Automacao_Relatorios
```

### 3. Instale as dependências

```bash
pip install -r requirements.txt
```

### 4. Execute o projeto

```bash
python main.py
```

---

## 📊 Resultado

Ao executar o sistema, são gerados automaticamente:

- Base Final.xlsx
- Relatorio Executivo.xlsx

Além disso, o terminal apresenta um painel executivo contendo:

- Total de registros
- Clientes únicos
- Quantidade de lojas
- Produtos (SKU)
- Quantidade vendida
- Ranking de produtos
- Ranking de lojas
- Ranking de clientes

---

## 💡 Aprendizados

Durante o desenvolvimento deste projeto foram aplicados conceitos de:

- Manipulação de dados com Pandas
- Leitura e escrita de arquivos Excel
- Agrupamentos e agregações
- Integração de bases de dados
- Automação de processos
- Organização de código em funções
- Geração de relatórios executivos

---

## 📄 Licença

Este projeto foi desenvolvido para fins de estudo, prática e construção de portfólio.
