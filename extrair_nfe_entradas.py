from __future__ import annotations

import argparse
import json
import time
from functools import lru_cache
from pathlib import Path
from typing import Iterable
import xml.etree.ElementTree as ET

import pandas as pd
from openpyxl import load_workbook


NAMESPACE = {"nfe": "http://www.portalfiscal.inf.br/nfe"}
CFOP_XLSX_CANDIDATES = [
    Path(__file__).resolve().parent / "descricao_cfop.xlsx",
    Path(__file__).resolve().parent / "Descrição CFOP.xlsx",
]
NUMERIC_COLUMNS = [
    "nota_valor_total",
    "nota_valor_produtos",
    "produto_quantidade",
    "produto_valor_unitario",
    "produto_valor_total",
    "produto_valor_frete",
    "produto_valor_seguro",
    "produto_valor_desconto",
    "produto_valor_outros",
    "icms_modBC",
    "icms_base_calculo",
    "icms_pRedBC",
    "icms_aliquota",
    "icms_valor",
    "icms_modBCST",
    "icms_pMVAST",
    "icms_pRedBCST",
    "icms_pICMSST",
    "icms_pST",
    "icms_vBCST",
    "icms_vICMSST",
    "icms_vBCSTRet",
    "icms_vICMSSTRet",
    "icms_vBCSTDest",
    "icms_vICMSSTDest",
    "icms_vBCSTRemet",
    "icms_vICMSSTRemet",
    "icms_vICMSSubstituto",
    "icms_vBCFCPST",
    "icms_pFCPST",
    "icms_vFCPST",
    "icms_vBCFCPSTRet",
    "icms_pFCPSTRet",
    "icms_vFCPSTRet",
    "icms_vICMSSTDeson",
]
COLUNAS_SAIDA = [
    "arquivo_origem",
    "arquivo_caminho",
    "nota_id",
    "nota_id_xml",
    "nota_chave_protocolo",
    "nota_numero",
    "nota_serie",
    "nota_data_emissao",
    "nota_natureza_operacao",
    "nota_modelo",
    "nota_tpNF",
    "nota_entrada_saida",
    "nota_uf",
    "nota_valor_total",
    "nota_valor_produtos",
    "nota_info_complementar",
    "emit_cnpj",
    "emit_cpf",
    "emit_nome",
    "emit_fantasia",
    "emit_ie",
    "emit_uf",
    "emit_municipio",
    "dest_cnpj",
    "dest_cpf",
    "dest_nome",
    "dest_fantasia",
    "dest_ie",
    "dest_uf",
    "dest_municipio",
    "item_numero",
    "produto_codigo",
    "produto_nome",
    "produto_ean",
    "produto_ean_tributavel",
    "produto_ncm",
    "produto_cfop",
    "descricao_cfop",
    "produto_cest",
    "produto_unidade",
    "produto_quantidade",
    "produto_valor_unitario",
    "produto_valor_total",
    "produto_valor_frete",
    "produto_valor_seguro",
    "produto_valor_desconto",
    "produto_valor_outros",
    "produto_ind_tot",
    "produto_pedido",
    "produto_item_pedido",
    "produto_informacao_adicional",
    "icms_tipo",
    "icms_cst_ou_csosn",
    "icms_orig",
    "icms_modBC",
    "icms_base_calculo",
    "icms_pRedBC",
    "icms_aliquota",
    "icms_valor",
    "icms_modBCST",
    "icms_pMVAST",
    "icms_pRedBCST",
    "icms_pICMSST",
    "icms_pST",
    "icms_vBCST",
    "icms_vICMSST",
    "icms_vBCSTRet",
    "icms_vICMSSTRet",
    "icms_vBCSTDest",
    "icms_vICMSSTDest",
    "icms_vBCSTRemet",
    "icms_vICMSSTRemet",
    "icms_vICMSSubstituto",
    "icms_vBCFCPST",
    "icms_pFCPST",
    "icms_vFCPST",
    "icms_vBCFCPSTRet",
    "icms_pFCPSTRet",
    "icms_vFCPSTRet",
    "icms_vICMSSTDeson",
    "icms_motDesICMSST",
    "icms_tem_st",
    "icms_detalhes_json",
    "erro_xml",
]


def texto(node: ET.Element | None, path: str, default: str = "") -> str:
    if node is None:
        return default
    encontrado = node.find(path, NAMESPACE)
    if encontrado is None or encontrado.text is None:
        return default
    return encontrado.text.strip()



def primeiro_filho(elemento: ET.Element | None) -> ET.Element | None:
    if elemento is None:
        return None
    for filho in list(elemento):
        return filho
    return None



def limpar_tag(tag: str) -> str:
    if "}" in tag:
        return tag.split("}", 1)[1]
    return tag



def classificar_entrada_saida(tp_nf: str) -> str:
    if tp_nf == "0":
        return "entrada"
    if tp_nf == "1":
        return "saida"
    return "desconhecido"


def normalizar_cfop(valor: object) -> str:
    if valor in (None, ""):
        return ""
    if isinstance(valor, float):
        if valor.is_integer():
            return str(int(valor))
        return str(valor).replace(".", "").strip()
    if isinstance(valor, int):
        return str(valor)

    texto = str(valor).strip()
    if not texto:
        return ""
    if texto.endswith(".0") and texto[:-2].replace(".", "").isdigit():
        texto = texto[:-2]
    return texto.replace(".", "").strip()


@lru_cache(maxsize=1)
def carregar_mapa_cfop() -> dict[str, str]:
    caminho_cfop = next((path for path in CFOP_XLSX_CANDIDATES if path.exists()), None)
    if caminho_cfop is None:
        return {}

    wb = load_workbook(caminho_cfop, read_only=True, data_only=True)
    ws = wb.active
    mapa: dict[str, str] = {}

    for codigo, descricao in ws.iter_rows(min_row=2, max_col=2, values_only=True):
        codigo_normalizado = normalizar_cfop(codigo)
        if not codigo_normalizado or descricao in (None, ""):
            continue
        mapa[codigo_normalizado] = str(descricao).strip()

    wb.close()
    return mapa


def obter_descricao_cfop(cfop: object) -> str:
    codigo = normalizar_cfop(cfop)
    if not codigo:
        return ""
    return carregar_mapa_cfop().get(codigo, "")


def enriquecer_linha_com_cfop(linha: dict[str, object]) -> dict[str, object]:
    linha["descricao_cfop"] = obter_descricao_cfop(linha.get("produto_cfop"))
    return linha



def extrair_identificacao_empresa(no_empresa: ET.Element | None, prefixo: str) -> dict[str, str]:
    endereco_tag = "nfe:enderEmit" if prefixo == "emit" else "nfe:enderDest"
    return {
        f"{prefixo}_cnpj": texto(no_empresa, "nfe:CNPJ"),
        f"{prefixo}_cpf": texto(no_empresa, "nfe:CPF"),
        f"{prefixo}_nome": texto(no_empresa, "nfe:xNome"),
        f"{prefixo}_fantasia": texto(no_empresa, "nfe:xFant"),
        f"{prefixo}_ie": texto(no_empresa, "nfe:IE"),
        f"{prefixo}_uf": texto(no_empresa, f"{endereco_tag}/nfe:UF"),
        f"{prefixo}_municipio": texto(no_empresa, f"{endereco_tag}/nfe:xMun"),
    }



def extrair_grupo_imposto(grupo: ET.Element | None, prefixo: str) -> dict[str, str]:
    dados: dict[str, str] = {f"{prefixo}_grupo": ""}
    subgrupo = primeiro_filho(grupo)
    if subgrupo is None:
        return dados

    dados[f"{prefixo}_grupo"] = limpar_tag(subgrupo.tag)
    for filho in list(subgrupo):
        dados[f"{prefixo}_{limpar_tag(filho.tag)}"] = (filho.text or "").strip()
    return dados



def detalhes_json(dados: dict[str, str], prefixo: str) -> str:
    filtrado = {
        chave.removeprefix(f"{prefixo}_"): valor
        for chave, valor in dados.items()
        if chave.startswith(f"{prefixo}_") and valor not in ("", None)
    }
    return json.dumps(filtrado, ensure_ascii=False, sort_keys=True)



def extrair_icms(imposto: ET.Element | None) -> dict[str, str]:
    icms = extrair_grupo_imposto(imposto.find("nfe:ICMS", NAMESPACE) if imposto is not None else None, "icms")
    for campo in [
        "icms_CST",
        "icms_CSOSN",
        "icms_orig",
        "icms_modBC",
        "icms_vBC",
        "icms_pRedBC",
        "icms_pICMS",
        "icms_vICMS",
        "icms_modBCST",
        "icms_pMVAST",
        "icms_pRedBCST",
        "icms_pICMSST",
        "icms_pST",
        "icms_vBCST",
        "icms_vICMSST",
        "icms_vBCSTRet",
        "icms_vICMSSTRet",
        "icms_vBCSTDest",
        "icms_vICMSSTDest",
        "icms_vBCSTRemet",
        "icms_vICMSSTRemet",
        "icms_vICMSSubstituto",
        "icms_vBCFCPST",
        "icms_pFCPST",
        "icms_vFCPST",
        "icms_vBCFCPSTRet",
        "icms_pFCPSTRet",
        "icms_vFCPSTRet",
        "icms_vICMSSTDeson",
        "icms_motDesICMSST",
    ]:
        icms.setdefault(campo, "")

    icms["icms_tipo"] = icms.get("icms_grupo", "")
    icms["icms_cst_ou_csosn"] = icms.get("icms_CST") or icms.get("icms_CSOSN", "")
    icms["icms_base_calculo"] = icms.get("icms_vBC", "")
    icms["icms_aliquota"] = icms.get("icms_pICMS", "")
    icms["icms_valor"] = icms.get("icms_vICMS", "")
    icms["icms_tem_st"] = "1" if any(
        icms.get(campo)
        for campo in (
            "icms_vBCST",
            "icms_vICMSST",
            "icms_vBCSTRet",
            "icms_vICMSSTRet",
            "icms_vBCSTDest",
            "icms_vICMSSTDest",
            "icms_vBCSTRemet",
            "icms_vICMSSTRemet",
        )
    ) else "0"
    icms["icms_detalhes_json"] = detalhes_json(icms, "icms")
    return icms



def linha_erro(xml_path: Path, mensagem: str) -> dict[str, str]:
    linha = {coluna: "" for coluna in COLUNAS_SAIDA}
    linha["arquivo_origem"] = xml_path.name
    linha["arquivo_caminho"] = str(xml_path)
    linha["erro_xml"] = mensagem
    return linha



def normalizar_linha(linha: dict[str, str]) -> dict[str, str]:
    return {coluna: linha.get(coluna, "") for coluna in COLUNAS_SAIDA}



def extrair_linhas_do_xml(xml_path: Path) -> list[dict[str, str]]:
    try:
        raiz = ET.parse(xml_path).getroot()
    except ET.ParseError as exc:
        return [linha_erro(xml_path, f"Falha ao interpretar XML: {exc}")]
    except Exception as exc:
        return [linha_erro(xml_path, f"Erro inesperado ao ler XML: {exc}")]

    inf_nfe = raiz.find(".//nfe:infNFe", NAMESPACE)
    if inf_nfe is None:
        return [linha_erro(xml_path, "Tag infNFe nao encontrada")]

    emit = inf_nfe.find("nfe:emit", NAMESPACE)
    dest = inf_nfe.find("nfe:dest", NAMESPACE)
    ide = inf_nfe.find("nfe:ide", NAMESPACE)
    prot = raiz.find(".//nfe:protNFe/nfe:infProt", NAMESPACE)
    totais = inf_nfe.find("nfe:total/nfe:ICMSTot", NAMESPACE)
    tp_nf = texto(ide, "nfe:tpNF")

    dados_nota = {
        "arquivo_origem": xml_path.name,
        "arquivo_caminho": str(xml_path),
        "nota_id": (inf_nfe.get("Id") or "").replace("NFe", "", 1),
        "nota_id_xml": inf_nfe.get("Id", ""),
        "nota_chave_protocolo": texto(prot, "nfe:chNFe"),
        "nota_numero": texto(ide, "nfe:nNF"),
        "nota_serie": texto(ide, "nfe:serie"),
        "nota_data_emissao": texto(ide, "nfe:dhEmi") or texto(ide, "nfe:dEmi"),
        "nota_natureza_operacao": texto(ide, "nfe:natOp"),
        "nota_modelo": texto(ide, "nfe:mod"),
        "nota_tpNF": tp_nf,
        "nota_entrada_saida": classificar_entrada_saida(tp_nf),
        "nota_uf": texto(ide, "nfe:cUF"),
        "nota_valor_total": texto(totais, "nfe:vNF"),
        "nota_valor_produtos": texto(totais, "nfe:vProd"),
        "nota_info_complementar": texto(inf_nfe.find("nfe:infAdic", NAMESPACE), "nfe:infCpl"),
        **extrair_identificacao_empresa(emit, "emit"),
        **extrair_identificacao_empresa(dest, "dest"),
    }

    linhas: list[dict[str, str]] = []
    for det in inf_nfe.findall("nfe:det", NAMESPACE):
        prod = det.find("nfe:prod", NAMESPACE)
        imposto = det.find("nfe:imposto", NAMESPACE)

        linha = {
            **dados_nota,
            "item_numero": det.get("nItem", ""),
            "produto_codigo": texto(prod, "nfe:cProd"),
            "produto_nome": texto(prod, "nfe:xProd"),
            "produto_ean": texto(prod, "nfe:cEAN"),
            "produto_ean_tributavel": texto(prod, "nfe:cEANTrib"),
            "produto_ncm": texto(prod, "nfe:NCM"),
            "produto_cfop": texto(prod, "nfe:CFOP"),
            "descricao_cfop": "",
            "produto_cest": texto(prod, "nfe:CEST"),
            "produto_unidade": texto(prod, "nfe:uCom"),
            "produto_quantidade": texto(prod, "nfe:qCom"),
            "produto_valor_unitario": texto(prod, "nfe:vUnCom"),
            "produto_valor_total": texto(prod, "nfe:vProd"),
            "produto_valor_frete": texto(prod, "nfe:vFrete"),
            "produto_valor_seguro": texto(prod, "nfe:vSeg"),
            "produto_valor_desconto": texto(prod, "nfe:vDesc"),
            "produto_valor_outros": texto(prod, "nfe:vOutro"),
            "produto_ind_tot": texto(prod, "nfe:indTot"),
            "produto_pedido": texto(prod, "nfe:xPed"),
            "produto_item_pedido": texto(prod, "nfe:nItemPed"),
            "produto_informacao_adicional": texto(det, "nfe:infAdProd"),
        }

        linha.update(extrair_icms(imposto))
        linhas.append(normalizar_linha(linha))

    if not linhas:
        return [linha_erro(xml_path, "Nenhum item det encontrado")]
    return linhas



def iterar_xmls(pasta: Path) -> Iterable[Path]:
    return sorted(pasta.rglob("*.xml"))



def normalizar_dataframe_para_saida(df: pd.DataFrame) -> pd.DataFrame:
    if "produto_cfop" in df.columns:
        df["descricao_cfop"] = df["produto_cfop"].map(obter_descricao_cfop).fillna("")

    for coluna in NUMERIC_COLUMNS:
        if coluna in df.columns:
            df[coluna] = pd.to_numeric(df[coluna], errors="coerce")
    return df



def gravar_lote_csv(linhas: list[dict[str, str]], destino_csv: Path, escrever_cabecalho: bool) -> bool:
    if not linhas:
        return escrever_cabecalho

    df = pd.DataFrame(linhas, columns=COLUNAS_SAIDA)
    df = normalizar_dataframe_para_saida(df)
    df.to_csv(
        destino_csv,
        mode="a",
        index=False,
        header=escrever_cabecalho,
        sep=";",
        decimal=",",
        encoding="utf-8-sig" if escrever_cabecalho else "utf-8",
    )
    return False



def processar_xmls_em_lotes(
    pasta_xml: Path,
    destino_csv: Path,
    tamanho_lote: int,
    progresso_a_cada: int,
) -> tuple[int, int, int, float]:
    xmls = iterar_xmls(pasta_xml)
    total_xmls = len(xmls)
    destino_csv.parent.mkdir(parents=True, exist_ok=True)

    if destino_csv.exists():
        destino_csv.unlink()

    lote: list[dict[str, str]] = []
    escrever_cabecalho = True
    linhas_geradas = 0
    xmls_com_erro = 0
    inicio = time.time()

    for indice, xml_path in enumerate(xmls, start=1):
        linhas_xml = extrair_linhas_do_xml(xml_path)
        lote.extend(linhas_xml)
        linhas_geradas += len(linhas_xml)
        xmls_com_erro += sum(1 for linha in linhas_xml if linha.get("erro_xml"))

        if len(lote) >= tamanho_lote:
            escrever_cabecalho = gravar_lote_csv(lote, destino_csv, escrever_cabecalho)
            lote.clear()

        if indice % progresso_a_cada == 0:
            decorrido = time.time() - inicio
            taxa = indice / decorrido if decorrido > 0 else 0
            restante = (total_xmls - indice) / taxa if taxa > 0 else 0
            print(
                f"Processados {indice:,}/{total_xmls:,} XMLs | "
                f"Linhas {linhas_geradas:,} | "
                f"Erros {xmls_com_erro:,} | "
                f"Tempo {decorrido / 60:.1f} min | "
                f"Estimativa restante {restante / 60:.1f} min"
            )

    if lote:
        escrever_cabecalho = gravar_lote_csv(lote, destino_csv, escrever_cabecalho)

    decorrido_total = time.time() - inicio
    return total_xmls, linhas_geradas, xmls_com_erro, decorrido_total



def carregar_csv_em_dataframe(destino_csv: Path) -> pd.DataFrame:
    return pd.read_csv(destino_csv, sep=";", decimal=",", low_memory=False)



def main() -> None:
    parser = argparse.ArgumentParser(
        description="Extrai itens de NF-e para CSV incremental, focando em ICMS e ICMS ST."
    )
    parser.add_argument(
        "--pasta-xml",
        type=Path,
        default=Path("Dados v2"),
        help="Pasta com os arquivos XML de NF-e. Padrao: Dados",
    )
    parser.add_argument(
        "--saida",
        type=Path,
        default=Path("saida") / "nfe_entradas_itens_icms.csv",
        help="Arquivo CSV de saida. Padrao: saida/nfe_entradas_itens_icms.csv",
    )
    parser.add_argument(
        "--tamanho-lote",
        type=int,
        default=20000,
        help="Quantidade de linhas acumuladas antes de gravar no CSV. Padrao: 20000",
    )
    parser.add_argument(
        "--progresso-a-cada",
        type=int,
        default=1000,
        help="Mostra progresso a cada N XMLs. Padrao: 1000",
    )
    args = parser.parse_args()

    total_xmls, linhas_geradas, xmls_com_erro, decorrido_total = processar_xmls_em_lotes(
        pasta_xml=args.pasta_xml,
        destino_csv=args.saida,
        tamanho_lote=args.tamanho_lote,
        progresso_a_cada=args.progresso_a_cada,
    )

    print()
    print(f"Arquivos XML lidos: {total_xmls:,}")
    print(f"Linhas geradas: {linhas_geradas:,}")
    print(f"XMLs com erro: {xmls_com_erro:,}")
    print(f"Tempo total: {decorrido_total / 60:.1f} min")
    print(f"CSV salvo em: {args.saida}")
    print()
    print("Para abrir no Pandas depois:")
    print(f"df = pd.read_csv(r'{args.saida}', sep=';', decimal=',', low_memory=False)")


if __name__ == "__main__":
    main()
