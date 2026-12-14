"""Acesso à planilha Google (cadastros, parâmetros, banco de dados e formulário)."""
from __future__ import annotations

import json
import re
import unicodedata
from datetime import datetime

import gspread
import pandas as pd
import streamlit as st

from core.parametros import Parametros

SHEET_ID_PADRAO = "17LKTIN_wEMCqbN7L04cT2fqTsCABCJDsgLY7wKP88xo"
CRED_FILE = "credenciais.json"

ABA_MUN = "Mun"
ABA_BANCO = "Banco de Dados"
ABA_FORM = "Formulario"
ABA_PARAM = "Parametros"

CABECALHO_BANCO = [
    "Carimbo", "Status", "Solicitante", "Tripulação",
    "Destino", "Finalidade", "Veículo/Placa", "Período (Início e Fim)",
    "Total Pessoas", "Qtd Cafés (Equipe)", "Total R$ Cafés",
    "Qtd Almoços (Equipe)", "Total R$ Almoços", "Qtd Jantas (Equipe)", "Total R$ Jantas",
    "Qtd Pernoites (Equipe)", "Total R$ Pernoites",
    "Despesa Extra (Ped/Comb)", "Despesa Inesperada", "TOTAL GERAL ADIANTAMENTO",
    "Nº Adiantamento", "Dados (JSON)", "Gerado por", "Solicitação de Origem",
]
COL_NUMERO = 20
COL_JSON = 21

# Formulario: Carimbo, Solicitante, Cargo, Setor, Destino, Finalidade, Veículo,
# Data Saída, Hora Saída, Data Retorno, Hora Retorno, Passageiros, Status
COL_FORM_STATUS = 12
STATUS_PENDENTE = "PENDENTE"

_RE_DATA = re.compile(r"^\d{2}/\d{2}/\d{4}")


def remove_accents(s):
    if not isinstance(s, str):
        return s
    return "".join(c for c in unicodedata.normalize("NFKD", s) if not unicodedata.combining(c))


def _sheet_id() -> str:
    try:
        return st.secrets.get("sheet_id", SHEET_ID_PADRAO)
    except Exception:
        return SHEET_ID_PADRAO


@st.cache_resource
def cliente():
    try:
        try:
            tem_secrets = "gcp_service_account" in st.secrets
        except Exception:
            tem_secrets = False
        if tem_secrets:
            cred = dict(st.secrets["gcp_service_account"])
            cred["private_key"] = cred["private_key"].replace("\\n", "\n")
            return gspread.service_account_from_dict(cred)
        return gspread.service_account(filename=CRED_FILE)
    except Exception as e:
        st.error(f"Erro ao autenticar com o Google Sheets: {e}")
        return None


def planilha():
    gc = cliente()
    if gc is None:
        raise ConnectionError("Sem conexão com o Google Sheets.")
    return gc.open_by_key(_sheet_id())


def _aba(nome: str):
    try:
        return planilha().worksheet(nome)
    except gspread.exceptions.WorksheetNotFound:
        return None


# ---------------------------------------------------------------- cadastros
@st.cache_data(ttl=300, show_spinner="Carregando cadastros...")
def carregar_cadastros():
    """Retorna (df_cidades, df_pessoas, df_veiculos, avisos)."""
    df = pd.DataFrame(_aba(ABA_MUN).get_all_values())
    avisos = []

    cid = df.iloc[1:, 1:6].copy()
    cid.columns = ["Cod", "Municipio", "UF", "Populacao", "Porte"]
    cid = cid[cid["Municipio"].str.strip() != ""]
    cid["Porte"] = cid["Porte"].str.strip().str.upper()
    cid["Municipio_UF"] = (cid["Municipio"] + " - " + cid["UF"]).apply(remove_accents).str.upper()

    pes = df.iloc[1:, 14:18].copy()
    pes.columns = ["Matricula", "Nome", "Cargo", "Setor"]
    pes = pes[pes["Nome"].str.strip() != ""]
    pes["Nome"] = pes["Nome"].str.strip()

    vei = df.iloc[1:, 25:29].copy()
    vei.columns = ["Placa", "Veiculo", "Ano", "Combustivel"]
    vei = vei[vei["Placa"].str.strip() != ""]
    vei["Label"] = vei["Placa"].str.strip() + " - " + vei["Veiculo"].str.strip()

    # Conferência do layout: se alguém inserir/mover colunas na aba "Mun",
    # os dados seriam lidos errados sem nenhum erro aparente.
    if len(cid) and (~cid["Porte"].isin(["GP", "MP", "PP"])).mean() > 0.2:
        avisos.append("Coluna F (Porte) da aba Mun com valores inesperados — o layout mudou?")
    if len(cid) and (cid["UF"].str.strip().str.len() != 2).mean() > 0.2:
        avisos.append("Coluna D (UF) da aba Mun com valores inesperados — o layout mudou?")
    if pes.empty:
        avisos.append("Nenhuma pessoa encontrada na coluna P da aba Mun.")
    if vei.empty:
        avisos.append("Nenhum veículo encontrado na coluna Z da aba Mun.")
    return cid, pes, vei, avisos


def cadastrar_pessoa(nome: str, cargo: str, setor: str):
    ws = _aba(ABA_MUN)
    linha = len(ws.col_values(16)) + 1
    ws.update(range_name=f"O{linha}:R{linha}",
              values=[["NOVO REGISTRO", nome.upper(), cargo.upper(), setor.upper()]])
    st.cache_data.clear()


def cadastrar_veiculo(placa: str, modelo: str):
    ws = _aba(ABA_MUN)
    linha = len(ws.col_values(26)) + 1
    ws.update(range_name=f"Z{linha}:AC{linha}", values=[[placa.upper(), modelo.upper(), "", ""]])
    st.cache_data.clear()


# --------------------------------------------------------------- parâmetros
@st.cache_data(ttl=300)
def _linhas_parametros():
    ws = _aba(ABA_PARAM)
    return None if ws is None else ws.get_all_values()


def carregar_parametros() -> tuple[Parametros, bool]:
    """Retorna (parametros, existe_aba)."""
    linhas = _linhas_parametros()
    if linhas is None:
        return Parametros(), False
    return Parametros.de_linhas(linhas), True


def criar_aba_parametros(p: Parametros):
    sh = planilha()
    ws = sh.add_worksheet(title=ABA_PARAM, rows=60, cols=3)
    ws.update(range_name="A1", values=p.linhas_para_planilha(), value_input_option="USER_ENTERED")
    st.cache_data.clear()


# ---------------------------------------------------------- banco de dados
@st.cache_data(ttl=60)
def linhas_banco() -> list[list[str]]:
    ws = _aba(ABA_BANCO)
    return [] if ws is None else ws.get_all_values()


def _ano_do_carimbo(carimbo: str) -> int | None:
    m = re.match(r"^\d{2}/\d{2}/(\d{4})", carimbo or "")
    return int(m.group(1)) if m else None


def numeros_usados(ano: int) -> set[str]:
    usados = set()
    for r in linhas_banco()[1:]:
        if len(r) > COL_NUMERO and r[COL_NUMERO].strip() and _ano_do_carimbo(r[0]) == ano:
            usados.add(r[COL_NUMERO].strip())
    return usados


def proximo_numero(ano: int) -> str:
    nums = [int(n) for n in numeros_usados(ano) if n.isdigit()]
    return str(max(nums) + 1) if nums else "1"


def salvar_pedido(dados: dict, json_dados: str, usuario: str, origem: str = ""):
    sh = planilha()
    try:
        ws = sh.worksheet(ABA_BANCO)
    except gspread.exceptions.WorksheetNotFound:
        ws = sh.add_worksheet(title=ABA_BANCO, rows=1000, cols=len(CABECALHO_BANCO))

    cab = ws.row_values(1)
    if len(cab) < len(CABECALHO_BANCO):
        ws.update(range_name="A1", values=[CABECALHO_BANCO])

    row = [
        dados["Carimbo"], dados["Status"], dados["Solicitante"], dados["Nomes_Passageiros"],
        dados["Destino"], dados["Finalidade"], dados["Veiculo"],
        f"{dados['Data_Saida']} a {dados['Data_Retorno']}",
        dados["Qtd_Pessoas"],
        dados["Qtd_Cafes"], dados["V_Cafes"],
        dados["Qtd_Almocos"], dados["V_Almocos"],
        dados["Qtd_Jantas"], dados["V_Jantas"],
        dados["Qtd_Pernoites"], dados["V_Pernoites"],
        dados["Extras"], dados["Inesperadas"], dados["Valor_Final"],
        dados.get("Numero_Adiantamento", ""), json_dados, usuario, origem,
    ]
    ws.append_row(row)
    linhas_banco.clear()


def extrair_json(row: list[str]) -> dict | None:
    for val in reversed(row):
        if isinstance(val, str) and val.startswith("{") and '"dados"' in val:
            try:
                return json.loads(val)
            except json.JSONDecodeError:
                return None
    return None


# --------------------------------------------------- formulário (pendentes)
@st.cache_data(ttl=60)
def solicitacoes_pendentes() -> list[dict]:
    ws = _aba(ABA_FORM)
    if ws is None:
        return []
    pendentes = []
    for i, r in enumerate(ws.get_all_values(), start=1):
        if not r or not _RE_DATA.match(r[0].strip()):  # cabeçalho / linha vazia
            continue
        r = r + [""] * (13 - len(r))
        if r[COL_FORM_STATUS].strip().upper() != STATUS_PENDENTE:
            continue
        pendentes.append({
            "linha": i, "Carimbo": r[0], "Solicitante": r[1].strip(), "Cargo": r[2],
            "Setor": r[3], "Destino": r[4].strip(), "Finalidade": r[5],
            "Veiculo": r[6].strip(), "Data_Saida": r[7], "Hora_Saida": r[8],
            "Data_Retorno": r[9], "Hora_Retorno": r[10], "Passageiros": r[11],
        })
    return pendentes


def marcar_solicitacao(linha: int, status: str):
    _aba(ABA_FORM).update_cell(linha, COL_FORM_STATUS + 1, status)
    solicitacoes_pendentes.clear()


def salvar_formulario(dados: dict):
    ws = _aba(ABA_FORM)
    if ws is None:
        raise RuntimeError(f"A aba '{ABA_FORM}' não existe na planilha.")
    ws.append_row([
        datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
        dados["Solicitante"], dados["Cargo_Solicitante"], dados["Setor_Solicitante"],
        dados["Destino"], dados["Finalidade"], dados["Veiculo"],
        dados["Data_Saida"], dados["Hora_Saida"], dados["Data_Retorno"], dados["Hora_Retorno"],
        dados["Nomes_Passageiros"], STATUS_PENDENTE,
    ], value_input_option="USER_ENTERED")
