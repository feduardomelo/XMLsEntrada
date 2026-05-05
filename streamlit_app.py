from __future__ import annotations

from datetime import timedelta

import streamlit as st

from google_sheets_logger import (
    GoogleSheetsLoggerError,
    logging_habilitado,
    registrar_execucao_google_sheets,
)
from streamlit_pipeline import ExtractionError, RarSupportError, executar_pipeline


st.set_page_config(page_title="Extrator de XMLs - NFs Entrada", page_icon="📄", layout="wide")



def formatar_duracao(segundos: float | int | None) -> str:
    if segundos is None:
        return "--"
    segundos = max(0, int(segundos))
    return str(timedelta(seconds=segundos))


st.title("Extrator de XMLs - NFs Entrada  - Damascena Consultoria Tributária")
st.caption("Envie um arquivo .zip(garanta que seja a única extensão de compactação) contendo pastas, subpastas e XMLs de notas fiscais de entrada.")

with st.sidebar:
    st.markdown("### Como usar")
    st.markdown(
        "1. Selecione um arquivo `.zip` .\n"
        "2. Clique em **Processar arquivo**.\n"
        "3. Acompanhe a descompactação e a leitura dos XMLs.\n"
        "4. Baixe o Excel ao final do processamento."
    )
    # st.info("Para arquivos .rar, o ambiente de hospedagem precisa ter suporte a 7z/7-Zip.")

uploaded_file = st.file_uploader(
    "Arquivo compactado",
    type=["zip", "rar"],
    help="Envie um único arquivo compactado contendo os XMLs e suas subpastas.",
)

processar = st.button("Processar arquivo", type="primary", disabled=uploaded_file is None)

barra = st.progress(0)
status_placeholder = st.empty()
metricas = st.columns(5)
metricas[0].metric("XMLs lidos", "0")
metricas[1].metric("Linhas geradas", "0")
metricas[2].metric("Erros", "0")
metricas[3].metric("Tempo decorrido", "--")
metricas[4].metric("Tempo previsto", "--")

if processar and uploaded_file is not None:
    erros_placeholder = st.empty()
    auditoria_placeholder = st.empty()

    def atualizar_status(payload: dict) -> None:
        fase = payload.get("fase")
        if fase == "descompactando":
            barra.progress(5)
            status_placeholder.info(
                f"Descompactando arquivos... Compactados processados: {payload.get('compactados_processados', 0)} | "
                f"XMLs encontrados ate agora: {payload.get('xmls_encontrados', 0)} | "
                f"Tempo decorrido: {formatar_duracao(payload.get('tempo_decorrido'))}"
            )
            metricas[0].metric("XMLs lidos", str(payload.get("xmls_encontrados", 0)))
            metricas[1].metric("Linhas geradas", "0")
            metricas[2].metric("Erros", "0")
            metricas[3].metric("Tempo decorrido", formatar_duracao(payload.get("tempo_decorrido")))
            metricas[4].metric("Tempo previsto", "Calculando...")
            return

        if fase == "extraindo":
            total = max(int(payload.get("xmls_totais", 1)), 1)
            processados = int(payload.get("xmls_processados", 0))
            progresso = 5 + int((processados / total) * 95)
            barra.progress(min(progresso, 100))
            status_placeholder.success(
                f"Lendo XMLs e gerando Excel... {processados:,}/{total:,} XMLs processados"
            )
            metricas[0].metric("XMLs lidos", f"{processados:,}")
            metricas[1].metric("Linhas geradas", f"{int(payload.get('linhas_geradas', 0)):,}")
            metricas[2].metric("Erros", f"{int(payload.get('erros', 0)):,}")
            metricas[3].metric("Tempo decorrido", formatar_duracao(payload.get("tempo_decorrido")))
            metricas[4].metric("Tempo previsto", formatar_duracao(payload.get("tempo_restante_estimado")))

    try:
        with st.spinner("Processando arquivo compactado..."):
            resumo = executar_pipeline(uploaded_file, atualizar_status)

        barra.progress(100)
        status_placeholder.success("Processamento concluido com sucesso.")
        metricas[0].metric("XMLs lidos", f"{int(resumo.get('xmls_totais', 0)):,}")
        metricas[1].metric("Linhas geradas", f"{int(resumo.get('linhas_geradas', 0)):,}")
        metricas[2].metric("Erros", f"{int(resumo.get('erros', 0)):,}")
        metricas[3].metric("Tempo decorrido", formatar_duracao(resumo.get("tempo_total")))
        metricas[4].metric("Tempo previsto", "Concluido")

        st.download_button(
            "Baixar Excel",
            data=resumo["arquivo_excel_bytes"],
            file_name=resumo["nome_excel"],
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )

        if logging_habilitado():
            try:
                registros_inseridos = registrar_execucao_google_sheets(
                    resumo,
                    resumo.get("destinatarios_resumo", []),
                )
                print(
                    "Registro de auditoria salvo no Google Sheets. "
                    f"Execucao={resumo.get('id_execucao', '')} Linhas={registros_inseridos}"
                )
            except GoogleSheetsLoggerError as exc:
                print(f"Falha de configuracao no Google Sheets: {exc}")
                auditoria_placeholder.warning(
                    "Processamento concluido, mas houve uma falha no registro interno da auditoria."
                )
            except Exception as exc:
                print(f"Falha ao registrar auditoria no Google Sheets: {exc}")
                auditoria_placeholder.warning(
                    "Processamento concluido, mas houve uma falha no registro interno da auditoria."
                )

        if resumo.get("erros_por_tipo"):
            erros_placeholder.markdown("### Resumo de erros")
            st.dataframe(
                [
                    {"erro_xml": erro, "quantidade": quantidade}
                    for erro, quantidade in sorted(
                        resumo["erros_por_tipo"].items(), key=lambda item: item[1], reverse=True
                    )
                ],
                use_container_width=True,
                hide_index=True,
            )

    except RarSupportError as exc:
        barra.progress(0)
        status_placeholder.error(str(exc))
    except ExtractionError as exc:
        barra.progress(0)
        status_placeholder.error(str(exc))
    except Exception as exc:
        barra.progress(0)
        status_placeholder.error(f"Erro inesperado durante o processamento: {exc}")
