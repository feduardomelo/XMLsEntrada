# Dicionario de Dados - Extracao de NF-e com foco em ICMS

Este documento descreve as colunas geradas pelo arquivo `extrair_nfe_entradas.py`, agora simplificado para foco em ICMS e, principalmente, ICMS ST em notas fiscais de entrada.

| Campo | Descricao | Tag XML / Origem |
|---|---|---|
| arquivo_origem | Nome do arquivo XML processado. | Nome do arquivo no sistema |
| arquivo_caminho | Caminho completo do arquivo XML processado. | Caminho do arquivo no sistema |
| nota_id | Chave da NF-e extraida do atributo `Id`, sem o prefixo `NFe`. | `infNFe/@Id` |
| nota_id_xml | Valor bruto do atributo identificador da NF-e. | `infNFe/@Id` |
| nota_chave_protocolo | Chave da NF-e no protocolo de autorizacao. | `protNFe/infProt/chNFe` |
| nota_numero | Numero da nota fiscal. | `ide/nNF` |
| nota_serie | Serie da nota fiscal. | `ide/serie` |
| nota_data_emissao | Data/hora de emissao da NF-e. | `ide/dhEmi` ou `ide/dEmi` |
| nota_natureza_operacao | Natureza da operacao. | `ide/natOp` |
| nota_modelo | Modelo do documento fiscal. | `ide/mod` |
| nota_tpNF | Tipo da NF-e: `0` entrada, `1` saida. | `ide/tpNF` |
| nota_entrada_saida | Classificacao textual derivada de `tpNF`. | Derivado de `ide/tpNF` |
| nota_uf | Codigo da UF da ocorrencia do fato gerador. | `ide/cUF` |
| nota_valor_total | Valor total da NF-e. | `total/ICMSTot/vNF` |
| nota_valor_produtos | Soma do valor dos produtos da NF-e. | `total/ICMSTot/vProd` |
| nota_info_complementar | Informacoes complementares da nota. | `infAdic/infCpl` |
| emit_cnpj | CNPJ do emitente. | `emit/CNPJ` |
| emit_cpf | CPF do emitente, quando houver. | `emit/CPF` |
| emit_nome | Razao social do emitente. | `emit/xNome` |
| emit_fantasia | Nome fantasia do emitente. | `emit/xFant` |
| emit_ie | Inscricao estadual do emitente. | `emit/IE` |
| emit_uf | UF do endereco do emitente. | `emit/enderEmit/UF` |
| emit_municipio | Municipio do endereco do emitente. | `emit/enderEmit/xMun` |
| dest_cnpj | CNPJ do destinatario. | `dest/CNPJ` |
| dest_cpf | CPF do destinatario, quando houver. | `dest/CPF` |
| dest_nome | Razao social do destinatario. | `dest/xNome` |
| dest_fantasia | Nome fantasia do destinatario, se informado. | `dest/xFant` |
| dest_ie | Inscricao estadual do destinatario. | `dest/IE` |
| dest_uf | UF do endereco do destinatario. | `dest/enderDest/UF` |
| dest_municipio | Municipio do endereco do destinatario. | `dest/enderDest/xMun` |
| item_numero | Numero sequencial do item na NF-e. | `det/@nItem` |
| produto_codigo | Codigo interno do produto. | `det/prod/cProd` |
| produto_nome | Descricao do produto. | `det/prod/xProd` |
| produto_ean | Codigo EAN comercial do produto. | `det/prod/cEAN` |
| produto_ean_tributavel | Codigo EAN tributavel do produto. | `det/prod/cEANTrib` |
| produto_ncm | Codigo NCM do produto. | `det/prod/NCM` |
| produto_cfop | Codigo Fiscal de Operacoes e Prestacoes do item. | `det/prod/CFOP` |
| descricao_cfop | Descricao textual do CFOP, preenchida a partir da tabela de apoio carregada do arquivo `descricao_cfop.xlsx`. | Derivado de `det/prod/CFOP` + mapeamento da planilha de CFOP |
| produto_cest | Codigo CEST do item, quando houver. | `det/prod/CEST` |
| produto_unidade | Unidade comercial do item. | `det/prod/uCom` |
| produto_quantidade | Quantidade comercial do item. | `det/prod/qCom` |
| produto_valor_unitario | Valor unitario comercial do item. | `det/prod/vUnCom` |
| produto_valor_total | Valor total do item. | `det/prod/vProd` |
| produto_valor_frete | Valor do frete do item. | `det/prod/vFrete` |
| produto_valor_seguro | Valor do seguro do item. | `det/prod/vSeg` |
| produto_valor_desconto | Valor do desconto do item. | `det/prod/vDesc` |
| produto_valor_outros | Outras despesas acessorias do item. | `det/prod/vOutro` |
| produto_ind_tot | Indicador se o item compoe o total da NF-e. | `det/prod/indTot` |
| produto_pedido | Identificacao do pedido vinculada ao item. | `det/prod/xPed` |
| produto_item_pedido | Numero do item do pedido. | `det/prod/nItemPed` |
| produto_informacao_adicional | Informacao adicional do item. | `det/infAdProd` |
| icms_tipo | Nome do subgrupo ICMS encontrado, como `ICMS00`, `ICMS10`, `ICMS60`, `ICMSSN500`. | Nome da primeira subtag dentro de `det/imposto/ICMS` |
| icms_cst_ou_csosn | Codigo CST ou CSOSN do ICMS. | `det/imposto/ICMS/*/CST` ou `det/imposto/ICMS/*/CSOSN` |
| icms_orig | Origem da mercadoria. | `det/imposto/ICMS/*/orig` |
| icms_modBC | Modalidade de determinacao da base de calculo do ICMS proprio. | `det/imposto/ICMS/*/modBC` |
| icms_base_calculo | Base de calculo do ICMS proprio. | `det/imposto/ICMS/*/vBC` |
| icms_pRedBC | Percentual de reducao da base de calculo do ICMS proprio. | `det/imposto/ICMS/*/pRedBC` |
| icms_aliquota | Aliquota do ICMS proprio. | `det/imposto/ICMS/*/pICMS` |
| icms_valor | Valor do ICMS proprio. | `det/imposto/ICMS/*/vICMS` |
| icms_modBCST | Modalidade de determinacao da base de calculo do ICMS ST. | `det/imposto/ICMS/*/modBCST` |
| icms_pMVAST | Percentual da MVA do ICMS ST. | `det/imposto/ICMS/*/pMVAST` |
| icms_pRedBCST | Percentual de reducao da base de calculo do ICMS ST. | `det/imposto/ICMS/*/pRedBCST` |
| icms_pICMSST | Aliquota do ICMS ST. | `det/imposto/ICMS/*/pICMSST` |
| icms_pST | Percentual adicional de ST, quando utilizado no grupo ICMS. | `det/imposto/ICMS/*/pST` |
| icms_vBCST | Base de calculo do ICMS ST. | `det/imposto/ICMS/*/vBCST` |
| icms_vICMSST | Valor do ICMS ST. | `det/imposto/ICMS/*/vICMSST` |
| icms_vBCSTRet | Base de calculo do ICMS ST retido anteriormente. | `det/imposto/ICMS/*/vBCSTRet` |
| icms_vICMSSTRet | Valor do ICMS ST retido anteriormente. | `det/imposto/ICMS/*/vICMSSTRet` |
| icms_vBCSTDest | Base de calculo do ICMS ST para UF de destino, quando houver. | `det/imposto/ICMS/*/vBCSTDest` |
| icms_vICMSSTDest | Valor do ICMS ST para UF de destino, quando houver. | `det/imposto/ICMS/*/vICMSSTDest` |
| icms_vBCSTRemet | Base de calculo do ICMS ST do remetente, quando houver. | `det/imposto/ICMS/*/vBCSTRemet` |
| icms_vICMSSTRemet | Valor do ICMS ST do remetente, quando houver. | `det/imposto/ICMS/*/vICMSSTRemet` |
| icms_vICMSSubstituto | Valor do ICMS do substituto tributario. | `det/imposto/ICMS/*/vICMSSubstituto` |
| icms_vBCFCPST | Base de calculo do FCP retido por ST. | `det/imposto/ICMS/*/vBCFCPST` |
| icms_pFCPST | Aliquota do FCP retido por ST. | `det/imposto/ICMS/*/pFCPST` |
| icms_vFCPST | Valor do FCP retido por ST. | `det/imposto/ICMS/*/vFCPST` |
| icms_vBCFCPSTRet | Base de calculo do FCP ST retido anteriormente. | `det/imposto/ICMS/*/vBCFCPSTRet` |
| icms_pFCPSTRet | Aliquota do FCP ST retido anteriormente. | `det/imposto/ICMS/*/pFCPSTRet` |
| icms_vFCPSTRet | Valor do FCP ST retido anteriormente. | `det/imposto/ICMS/*/vFCPSTRet` |
| icms_vICMSSTDeson | Valor do ICMS ST desonerado. | `det/imposto/ICMS/*/vICMSSTDeson` |
| icms_motDesICMSST | Motivo da desoneracao do ICMS ST. | `det/imposto/ICMS/*/motDesICMSST` |
| icms_tem_st | Indicador gerado pelo script se ha informacao de ST no item. | Derivado das tags ST do grupo ICMS |
| icms_detalhes_json | JSON com todos os campos lidos do subgrupo ICMS do item. | Derivado de todas as tags dentro de `det/imposto/ICMS/*` |
| erro_xml | Mensagem de erro, quando o XML nao pode ser lido corretamente. | Gerado pelo script |

## Observacoes importantes

- O `*` em `det/imposto/ICMS/*` significa que o script le o primeiro subgrupo valido dentro de `ICMS`, por exemplo `ICMS00`, `ICMS10`, `ICMS60`, `ICMSSN500`.
- As colunas numericas sao convertidas para numero no Pandas antes da exportacao e o CSV é salvo com `decimal=","`, para facilitar abertura no Excel no padrao brasileiro.
- Para analise de ICMS ST em notas de entrada, os campos mais importantes tendem a ser `nota_entrada_saida`, `icms_tipo`, `icms_cst_ou_csosn`, `icms_vBCST`, `icms_vICMSST`, `icms_vBCSTRet`, `icms_vICMSSTRet`, `icms_pICMSST`, `icms_pST`, `icms_pMVAST`, `icms_pRedBCST` e `icms_tem_st`.
