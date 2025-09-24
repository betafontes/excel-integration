# Manipulação de Planilhas Excel com Pandas e OpenPyXL

Este projeto é relacionado aos meus estudos de python, focado em demonstrar como manipular e transformar dados de planilhas Excel utilizando as bibliotecas **Pandas** e **OpenPyXL** em Python.

## 🚀 Funcionalidades

- 📥 Lê o arquivo `Produtos.xlsx` e carrega os dados em um **DataFrame Pandas**.  
- 🔎 Identifica todos os itens do tipo **"Serviço"** e aplica um **multiplicador de imposto** de `1.5`.  
- 💰 Cria uma nova coluna chamada **"Preço Base Reais"**, calculada a partir do **Preço Base Original × Multiplicador Imposto**.  
- 💾 Salva o resultado em um novo arquivo `ProdutosPandas.xlsx`, sem índices extras.  
- ✍️ Utilizando **OpenPyXL**, percorre a planilha original e atualiza a coluna de multiplicadores diretamente nas células, gerando o arquivo `ProdutosOpenpyxl.xlsx`.  

## ⚙️ Tecnologias utilizadas
- Python 
- Pandas  
- OpenPyXL  

## 📂 Arquivos gerados
- `ProdutosPandas.xlsx` → tabela processada usando **Pandas**.  
- `ProdutosOpenpyxl.xlsx` → tabela atualizada diretamente no Excel usando **OpenPyXL**.  
