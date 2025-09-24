import pandas as pd
from openpyxl import Workbook, load_workbook

# Lê o arquivo "Produtos.xlsx" e armazena os dados em um DataFrame do pandas
tabela = pd.read_excel("Produtos.xlsx")
print(tabela)

# Localiza todas as linhas onde a coluna "Tipo" tem o valor "Serviço" e define o "Multiplicador Imposto" como 1.5
tabela.loc[tabela["Tipo"] == "Serviço", "Multiplicador Imposto"] = 1.5

# Cria uma nova coluna "Preço Base Reais" multiplicando "Multiplicador Imposto" pelo "Preço Base Original"
tabela["Preço Base Reais"] = tabela["Multiplicador Imposto"] * tabela["Preço Base Original"]

# Salva a nova versão da tabela em um novo arquivo Excel chamado "ProdutosPandas.xlsx", sem incluir os índices do DataFrame
tabela.to_excel("ProdutosPandas.xlsx", index=False)

# Carrega o arquivo Excel "Produtos.xlsx" para edição usando a biblioteca OpenPyXL
planilha = load_workbook("Produtos.xlsx")

# Obtém a aba ativa (a planilha principal do arquivo)
aba_ativa = planilha.active

# Percorre todas as células da coluna "C"
for celula in aba_ativa["C"]:
    # Verifica se o valor da célula é "Serviço"
    if celula.value == "Serviço":
        linha = celula.row
  
        # Define o valor da célula na coluna "D" da mesma linha como 1.5 (Multiplicador de Imposto)
        aba_ativa[f"D{linha}"] = 1.5

planilha.save("ProdutosOpenpyxl.xlsx")
