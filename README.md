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

## Log de auditoria no Google Sheets

O app pode registrar automaticamente os destinatarios unicos encontrados em cada execucao
em uma planilha privada do Google Sheets. O registro e opcional e so acontece quando os
`secrets` abaixo estiverem configurados.

Exemplo de `secrets.toml`:

```toml
[google_sheets_logging]
enabled = true
spreadsheet_id = "SEU_SPREADSHEET_ID"
worksheet_name = "log_empresas"

[gcp_service_account]
type = "service_account"
project_id = "..."
private_key_id = "..."
private_key = "-----BEGIN PRIVATE KEY-----\n...\n-----END PRIVATE KEY-----\n"
client_email = "..."
client_id = "..."
auth_uri = "https://accounts.google.com/o/oauth2/auth"
token_uri = "https://oauth2.googleapis.com/token"
auth_provider_x509_cert_url = "https://www.googleapis.com/oauth2/v1/certs"
client_x509_cert_url = "..."
universe_domain = "googleapis.com"
```

A planilha deve ser compartilhada com o `client_email` da conta de servico.
