import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path
from collections import deque


# ========= CONFIGURAÇÕES =========
PASTA_ORIGEM = Path(r"C:\Users\eduar\Downloads\Programa XMLs Entrada\XMLs Entrada Compactados")
PASTA_DESTINO = Path(r"C:\Users\eduar\Downloads\Programa XMLs Entrada\Dados v2")

# Caminho do executável do 7-Zip
SEVEN_ZIP_EXE = r"C:\Program Files\7-Zip\7z.exe"

# Extensões de arquivos compactados aceitas
EXTENSOES_COMPACTADAS = {".rar", ".zip"}
# =================================


def gerar_nome_unico(destino: Path) -> Path:
    """
    Se já existir um arquivo com o mesmo nome, cria um novo nome:
    arquivo.xml -> arquivo_1.xml -> arquivo_2.xml ...
    """
    if not destino.exists():
        return destino

    stem = destino.stem
    suffix = destino.suffix
    parent = destino.parent
    contador = 1

    while True:
        novo = parent / f"{stem}_{contador}{suffix}"
        if not novo.exists():
            return novo
        contador += 1


def extrair_zip(caminho_zip: Path, pasta_saida: Path) -> bool:
    """
    Extrai um .zip usando a biblioteca padrão do Python.
    """
    try:
        with zipfile.ZipFile(caminho_zip, "r") as zip_ref:
            zip_ref.extractall(pasta_saida)

        print(f"[OK] ZIP extraído: {caminho_zip}")
        return True

    except zipfile.BadZipFile:
        print(f"[ERRO] ZIP inválido ou corrompido: {caminho_zip}")
        return False
    except Exception as e:
        print(f"[ERRO] Exceção ao extrair ZIP {caminho_zip}: {e}")
        return False


def extrair_rar(caminho_rar: Path, pasta_saida: Path) -> bool:
    """
    Extrai um .rar usando 7-Zip.
    """
    try:
        comando = [
            SEVEN_ZIP_EXE,
            "x",
            str(caminho_rar),
            f"-o{str(pasta_saida)}",
            "-y"
        ]

        resultado = subprocess.run(
            comando,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True
        )

        if resultado.returncode != 0:
            print(f"[ERRO] Falha ao extrair RAR: {caminho_rar}")
            print(resultado.stderr)
            return False

        print(f"[OK] RAR extraído: {caminho_rar}")
        return True

    except FileNotFoundError:
        print(f"[ERRO] 7-Zip não encontrado em: {SEVEN_ZIP_EXE}")
        print("Instale o 7-Zip ou ajuste o caminho do executável.")
        return False
    except Exception as e:
        print(f"[ERRO] Exceção ao extrair RAR {caminho_rar}: {e}")
        return False


def extrair_arquivo_compactado(caminho_arquivo: Path, pasta_saida: Path) -> bool:
    """
    Decide automaticamente como extrair com base na extensão.
    """
    extensao = caminho_arquivo.suffix.lower()

    if extensao == ".zip":
        return extrair_zip(caminho_arquivo, pasta_saida)
    elif extensao == ".rar":
        return extrair_rar(caminho_arquivo, pasta_saida)
    else:
        print(f"[AVISO] Extensão não suportada: {caminho_arquivo}")
        return False


def copiar_xmls(pasta_base: Path, pasta_destino: Path) -> int:
    """
    Copia todos os XMLs encontrados em pasta_base para pasta_destino.
    """
    quantidade = 0

    for xml in pasta_base.rglob("*.xml"):
        destino_final = gerar_nome_unico(pasta_destino / xml.name)
        shutil.copy2(xml, destino_final)
        quantidade += 1
        print(f"[XML] Copiado: {xml} -> {destino_final}")

    return quantidade


def copiar_compactado_para_fila(arquivo_compactado: Path, fila: deque):
    """
    Copia arquivos compactados internos para uma pasta temporária persistente,
    porque a pasta temporária atual será apagada ao final do processamento.
    """
    pasta_temp_persistente = Path(tempfile.mkdtemp())
    destino = pasta_temp_persistente / arquivo_compactado.name
    shutil.copy2(arquivo_compactado, destino)
    fila.append(destino)
    print(f"[COMPACTADO] Encontrado arquivo interno: {arquivo_compactado}")


def processar_tudo():
    if not PASTA_ORIGEM.exists():
        print(f"[ERRO] Pasta de origem não encontrada: {PASTA_ORIGEM}")
        return

    PASTA_DESTINO.mkdir(parents=True, exist_ok=True)

    total_xmls = 0
    fila_arquivos = deque()

    # Adiciona todos os .rar e .zip encontrados na origem
    for arquivo in PASTA_ORIGEM.rglob("*"):
        if arquivo.is_file() and arquivo.suffix.lower() in EXTENSOES_COMPACTADAS:
            fila_arquivos.append(arquivo)

    if not fila_arquivos:
        print("[AVISO] Nenhum arquivo .rar ou .zip encontrado na pasta de origem.")
        return

    while fila_arquivos:
        arquivo_atual = fila_arquivos.popleft()

        with tempfile.TemporaryDirectory() as tmp_dir:
            pasta_temp = Path(tmp_dir)

            sucesso = extrair_arquivo_compactado(arquivo_atual, pasta_temp)
            if not sucesso:
                continue

            # Copia XMLs encontrados
            total_xmls += copiar_xmls(pasta_temp, PASTA_DESTINO)

            # Busca novos .rar e .zip dentro do conteúdo extraído
            for interno in pasta_temp.rglob("*"):
                if interno.is_file() and interno.suffix.lower() in EXTENSOES_COMPACTADAS:
                    copiar_compactado_para_fila(interno, fila_arquivos)

    print("\n===== PROCESSO CONCLUÍDO =====")
    print(f"Total de XMLs copiados: {total_xmls}")
    print(f"Pasta destino: {PASTA_DESTINO}")


if __name__ == "__main__":
    processar_tudo()