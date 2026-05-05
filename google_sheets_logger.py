from __future__ import annotations

from datetime import datetime
from typing import Iterable
from zoneinfo import ZoneInfo

import gspread
import streamlit as st


LOG_HEADERS = [
    "data_hora_execucao",
    "id_execucao",
    "arquivo_enviado",
    "quantidade_xmls",
    "quantidade_linhas",
    "quantidade_erros",
    "dest_cnpj",
    "dest_nome",
    "dest_fantasia",
    "quantidade_linhas_destinatario",
    "quantidade_notas_destinatario",
]


class GoogleSheetsLoggerError(Exception):
    pass


def _obter_secao_secrets(nome_secao: str) -> dict[str, object]:
    secao = st.secrets.get(nome_secao)
    if not secao:
        return {}
    return dict(secao)


def logging_habilitado() -> bool:
    config = _obter_secao_secrets("google_sheets_logging")
    credenciais = _obter_secao_secrets("gcp_service_account")
    return bool(config.get("enabled", False) and config.get("spreadsheet_id") and credenciais)


def _obter_planilha():
    config = _obter_secao_secrets("google_sheets_logging")
    credenciais = _obter_secao_secrets("gcp_service_account")
    if not config.get("spreadsheet_id"):
        raise GoogleSheetsLoggerError(
            "Secret 'google_sheets_logging.spreadsheet_id' nao configurado."
        )
    if not credenciais:
        raise GoogleSheetsLoggerError("Secret 'gcp_service_account' nao configurado.")

    conta = gspread.service_account_from_dict(credenciais)
    planilha = conta.open_by_key(str(config["spreadsheet_id"]))
    nome_aba = str(config.get("worksheet_name", "log_empresas")).strip() or "log_empresas"

    try:
        return planilha.worksheet(nome_aba)
    except gspread.WorksheetNotFound:
        return planilha.add_worksheet(title=nome_aba, rows=1000, cols=len(LOG_HEADERS) + 2)


def _garantir_cabecalho(aba) -> None:
    cabecalho_atual = aba.row_values(1)
    if cabecalho_atual == LOG_HEADERS:
        return
    if not cabecalho_atual:
        aba.append_row(LOG_HEADERS, value_input_option="USER_ENTERED")


def _agora_local() -> str:
    return datetime.now(ZoneInfo("America/Fortaleza")).strftime("%Y-%m-%d %H:%M:%S")


def registrar_execucao_google_sheets(
    resumo_execucao: dict[str, object],
    destinatarios: Iterable[dict[str, object]],
) -> int:
    aba = _obter_planilha()
    _garantir_cabecalho(aba)

    linhas = []
    for destinatario in destinatarios:
        linhas.append(
            [
                _agora_local(),
                str(resumo_execucao.get("id_execucao", "") or ""),
                str(resumo_execucao.get("arquivo_enviado", "") or ""),
                int(resumo_execucao.get("xmls_totais", 0) or 0),
                int(resumo_execucao.get("linhas_geradas", 0) or 0),
                int(resumo_execucao.get("erros", 0) or 0),
                str(destinatario.get("dest_cnpj", "") or ""),
                str(destinatario.get("dest_nome", "") or ""),
                str(destinatario.get("dest_fantasia", "") or ""),
                int(destinatario.get("quantidade_linhas_destinatario", 0) or 0),
                int(destinatario.get("quantidade_notas_destinatario", 0) or 0),
            ]
        )

    if not linhas:
        return 0

    aba.append_rows(linhas, value_input_option="USER_ENTERED")
    return len(linhas)
