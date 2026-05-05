from __future__ import annotations

import shutil
import subprocess
import tempfile
import time
import zipfile
from collections import Counter, deque
from pathlib import Path
from typing import Callable
from uuid import uuid4

from openpyxl import Workbook

from extrair_nfe_entradas import (
    COLUNAS_SAIDA,
    NUMERIC_COLUMNS,
    enriquecer_linha_com_cfop,
    extrair_linhas_do_xml,
)


StatusCallback = Callable[[dict], None]
UI_UPDATE_XML_INTERVAL = 5000
UI_UPDATE_ARCHIVE_INTERVAL = 5


class ExtractionError(Exception):
    pass


class RarSupportError(ExtractionError):
    pass


COMMON_7Z_PATHS = [
    Path(r"C:\Program Files\7-Zip\7z.exe"),
    Path(r"C:\Program Files (x86)\7-Zip\7z.exe"),
]


def encontrar_unrar() -> str | None:
    return shutil.which("unrar")


def encontrar_7zip() -> str | None:
    for comando in ("7z", "7zz"):
        encontrado = shutil.which(comando)
        if encontrado:
            return encontrado

    for path in COMMON_7Z_PATHS:
        if path.exists():
            return str(path)
    return None


def salvar_upload(uploaded_file, pasta_destino: Path) -> Path:
    pasta_destino.mkdir(parents=True, exist_ok=True)
    destino = pasta_destino / uploaded_file.name
    with destino.open("wb") as f:
        f.write(uploaded_file.getbuffer())
    return destino


def extrair_zip(caminho_zip: Path, pasta_saida: Path) -> None:
    with zipfile.ZipFile(caminho_zip, "r") as zip_ref:
        zip_ref.extractall(pasta_saida)


def extrair_rar(caminho_rar: Path, pasta_saida: Path) -> None:
    unrar = encontrar_unrar()
    if unrar:
        comando = [unrar, "x", "-o+", str(caminho_rar), str(pasta_saida)]
        resultado = subprocess.run(comando, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
        if resultado.returncode == 0:
            return

    seven_zip = encontrar_7zip()
    if not seven_zip:
        raise RarSupportError(
            "Nao foi encontrado suporte a RAR. Instale unrar ou 7-Zip/7z no ambiente de execucao."
        )

    comando = [seven_zip, "x", str(caminho_rar), f"-o{str(pasta_saida)}", "-y"]
    resultado = subprocess.run(comando, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
    if resultado.returncode != 0:
        raise ExtractionError(f"Falha ao extrair RAR: {resultado.stderr.strip() or caminho_rar.name}")


def extrair_arquivo_compactado(caminho_arquivo: Path, pasta_saida: Path) -> None:
    extensao = caminho_arquivo.suffix.lower()
    if extensao == ".zip":
        extrair_zip(caminho_arquivo, pasta_saida)
        return
    if extensao == ".rar":
        extrair_rar(caminho_arquivo, pasta_saida)
        return
    raise ExtractionError(f"Extensao nao suportada: {caminho_arquivo.suffix}")


def descobrir_xmls_em_compactado(upload_path: Path, workspace_dir: Path, status_callback: StatusCallback | None = None) -> list[Path]:
    fila_arquivos = deque([upload_path])
    xmls_encontrados: list[Path] = []
    arquivos_compactados = 0
    inicio = time.time()

    while fila_arquivos:
        arquivo_atual = fila_arquivos.popleft()
        arquivos_compactados += 1
        pasta_saida = workspace_dir / f"extraido_{arquivos_compactados:05d}"
        pasta_saida.mkdir(parents=True, exist_ok=True)

        extrair_arquivo_compactado(arquivo_atual, pasta_saida)

        for xml in pasta_saida.rglob("*.xml"):
            xmls_encontrados.append(xml)

        for interno in pasta_saida.rglob("*"):
            if interno.is_file() and interno.suffix.lower() in {".zip", ".rar"}:
                fila_arquivos.append(interno)

        if status_callback and (
            arquivos_compactados % UI_UPDATE_ARCHIVE_INTERVAL == 0 or not fila_arquivos
        ):
            status_callback(
                {
                    "fase": "descompactando",
                    "compactados_processados": arquivos_compactados,
                    "xmls_encontrados": len(xmls_encontrados),
                    "tempo_decorrido": time.time() - inicio,
                }
            )

    return xmls_encontrados


def converter_valor_numerico(valor: object) -> int | float | None:
    if valor in (None, ""):
        return None
    texto = str(valor).strip()
    if not texto:
        return None
    texto = texto.replace(",", ".")
    try:
        numero = float(texto)
    except ValueError:
        return None
    if numero.is_integer():
        return int(numero)
    return numero


def linha_para_excel(linha: dict[str, object]) -> list[object]:
    valores: list[object] = []
    for coluna in COLUNAS_SAIDA:
        valor = linha.get(coluna, "")
        if coluna in NUMERIC_COLUMNS:
            valores.append(converter_valor_numerico(valor))
        else:
            valores.append(valor)
    return valores


def processar_xmls_para_excel(
    xml_paths: list[Path],
    excel_path: Path,
    status_callback: StatusCallback | None = None,
) -> dict[str, object]:
    wb = Workbook(write_only=True)
    ws = wb.create_sheet("NFs Entrada")
    ws.append(COLUNAS_SAIDA)

    linhas_geradas = 0
    erros = 0
    erros_por_tipo: Counter[str] = Counter()
    destinatarios_agregados: dict[tuple[str, str, str], dict[str, object]] = {}
    inicio = time.time()
    total_xmls = len(xml_paths)

    for indice, xml_path in enumerate(xml_paths, start=1):
        linhas = extrair_linhas_do_xml(xml_path)
        for linha in linhas:
            linha = enriquecer_linha_com_cfop(linha)
            ws.append(linha_para_excel(linha))
            linhas_geradas += 1

            chave_destinatario = (
                str(linha.get("dest_cnpj", "") or "").strip(),
                str(linha.get("dest_nome", "") or "").strip(),
                str(linha.get("dest_fantasia", "") or "").strip(),
            )
            if any(chave_destinatario):
                destinatario = destinatarios_agregados.setdefault(
                    chave_destinatario,
                    {
                        "dest_cnpj": chave_destinatario[0],
                        "dest_nome": chave_destinatario[1],
                        "dest_fantasia": chave_destinatario[2],
                        "quantidade_linhas_destinatario": 0,
                        "nota_ids": set(),
                    },
                )
                destinatario["quantidade_linhas_destinatario"] = int(
                    destinatario["quantidade_linhas_destinatario"]
                ) + 1
                nota_id = str(
                    linha.get("nota_id")
                    or linha.get("nota_chave_protocolo")
                    or linha.get("nota_numero")
                    or ""
                ).strip()
                if nota_id:
                    destinatario["nota_ids"].add(nota_id)

            if linha.get("erro_xml"):
                erros += 1
                erros_por_tipo[str(linha.get("erro_xml"))] += 1

        if status_callback and (indice % UI_UPDATE_XML_INTERVAL == 0 or indice == total_xmls):
            decorrido = time.time() - inicio
            taxa = indice / decorrido if decorrido > 0 else 0
            restante = (total_xmls - indice) / taxa if taxa > 0 else 0
            status_callback(
                {
                    "fase": "extraindo",
                    "xmls_processados": indice,
                    "xmls_totais": total_xmls,
                    "linhas_geradas": linhas_geradas,
                    "erros": erros,
                    "tempo_decorrido": decorrido,
                    "tempo_restante_estimado": restante,
                }
            )

    wb.save(excel_path)
    destinatarios_resumo = [
        {
            "dest_cnpj": dados["dest_cnpj"],
            "dest_nome": dados["dest_nome"],
            "dest_fantasia": dados["dest_fantasia"],
            "quantidade_linhas_destinatario": int(dados["quantidade_linhas_destinatario"]),
            "quantidade_notas_destinatario": len(dados["nota_ids"]),
        }
        for dados in destinatarios_agregados.values()
    ]
    return {
        "xmls_totais": total_xmls,
        "linhas_geradas": linhas_geradas,
        "erros": erros,
        "erros_por_tipo": dict(erros_por_tipo),
        "tempo_total": time.time() - inicio,
        "excel_path": excel_path,
        "destinatarios_resumo": destinatarios_resumo,
    }


def executar_pipeline(uploaded_file, status_callback: StatusCallback | None = None) -> dict[str, object]:
    with tempfile.TemporaryDirectory() as tmp_dir:
        workspace_dir = Path(tmp_dir)
        entrada_dir = workspace_dir / "entrada"
        upload_path = salvar_upload(uploaded_file, entrada_dir)

        xml_paths = descobrir_xmls_em_compactado(upload_path, workspace_dir / "extraidos", status_callback)
        if not xml_paths:
            raise ExtractionError("Nenhum arquivo XML foi encontrado dentro do compactado enviado.")

        excel_path = workspace_dir / "resultado.xlsx"
        resumo = processar_xmls_para_excel(xml_paths, excel_path, status_callback)
        resumo["id_execucao"] = uuid4().hex
        resumo["xmls_descobertos"] = len(xml_paths)
        resumo["nome_excel"] = f"extracao_xmls_{Path(uploaded_file.name).stem}.xlsx"
        resumo["arquivo_enviado"] = uploaded_file.name
        resumo["excel_path"] = excel_path
        resumo["arquivo_excel_bytes"] = excel_path.read_bytes()
        return resumo
