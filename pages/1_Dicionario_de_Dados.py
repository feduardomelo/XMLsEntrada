from pathlib import Path

import streamlit as st


st.set_page_config(page_title="Dicionario de Dados", page_icon="📘", layout="wide")
st.title("Dicionario de Dados")
st.caption("Consulta dos campos exportados pelo extrator.")

caminho_md = Path(__file__).resolve().parents[1] / "DICIONARIO_DADOS_NFE.md"

if caminho_md.exists():
    st.markdown(caminho_md.read_text(encoding="utf-8"))
else:
    st.error("Arquivo DICIONARIO_DADOS_NFE.md nao encontrado.")
