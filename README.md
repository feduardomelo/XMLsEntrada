---
title: Extrator XMLs Entrada
emoji: 📄
colorFrom: blue
colorTo: green
sdk: docker
app_port: 7860
pinned: false
---

# Extrator de XMLs - NFs Entrada

Aplicacao Streamlit para:

- receber um arquivo compactado `.zip` ou `.rar`
- descompactar recursivamente pastas e subpastas
- localizar todos os arquivos `.xml`
- extrair os dados fiscais com foco em ICMS e ICMS ST
- exportar o resultado final para Excel
- disponibilizar uma pagina com o dicionario de dados

## Observacoes

- O deploy foi preparado para Hugging Face Spaces com Docker.
- O container instala suporte a `.zip` e `.rar`.
- A aplicacao roda na porta `7860`, conforme exigido pelo Hugging Face Spaces.
