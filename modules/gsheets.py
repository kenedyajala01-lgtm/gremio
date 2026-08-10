"""
Motor de dados — Google Sheets (persistente de verdade).

O Streamlit Community Cloud NÃO tem disco persistente: o container é
recriado do zero sempre que o app reinicia (por inatividade, deploy novo,
ou manutenção). Qualquer arquivo gravado em disco (ex.: um .db do SQLite)
é apagado nesse processo — foi isso que causava os dados sumirem de um
dia para o outro.

Este módulo grava tudo numa planilha do Google Sheets, que existe fora do
container e não é afetada por reinicializações. A API pública (nomes de
função, parâmetros, retornos) é idêntica à versão anterior, então nenhum
outro módulo do app precisa mudar.

Configuração necessária em `.streamlit/secrets.toml` (local) ou em
"Settings → Secrets" no Streamlit Community Cloud:

    SPREADSHEET_ID = "id_da_planilha_aqui"

    [gcp_service_account]
    type = "service_account"
    project_id = "..."
    private_key_id = "..."
    private_key = "..."
    client_email = "..."
    client_id = "..."
    auth_uri = "https://accounts.google.com/o/oauth2/auth"
    token_uri = "https://oauth2.googleapis.com/token"
    auth_provider_x509_cert_url = "https://www.googleapis.com/oauth2/v1/certs"
    client_x509_cert_url = "..."

Veja o guia de configuração para o passo a passo completo.
"""
from datetime import date as _date

import gspread
import pandas as pd
import streamlit as st
from google.oauth2.service_account import Credentials
from gspread.exceptions import WorksheetNotFound

# ─────────────────────────────────────────────────────────────────────────────
# Constantes
# ─────────────────────────────────────────────────────────────────────────────

MESES = [
    "Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
    "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro",
]
CAIXA_COLS  = ["Data", "Descrição", "Tipo", "Categoria", "Valor"]
SOCIOS_COLS = ["Nome", "Telefone"] + MESES

SOLICITACOES_COLS = [
    "id", "Diretoria", "Descrição", "Valor",
    "Data Solicitação", "Status", "Observação", "Data Resposta",
]
RESERVAS_COLS     = ["id", "Nome", "Meta", "Saldo", "Criado em"]
RESERVAS_MOV_COLS = ["id", "reserva_id", "Tipo", "Valor", "Data", "Descrição"]

_SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]


# ─────────────────────────────────────────────────────────────────────────────
# Conexão (cacheada — não recria o cliente a cada interação)
# ─────────────────────────────────────────────────────────────────────────────

@st.cache_resource(show_spinner=False)
def _client() -> gspread.Client:
    creds = Credentials.from_service_account_info(
        dict(st.secrets["gcp_service_account"]), scopes=_SCOPES,
    )
    return gspread.authorize(creds)


@st.cache_resource(show_spinner=False)
def _spreadsheet():
    return _client().open_by_key(st.secrets["SPREADSHEET_ID"])


def _ws(nome: str, cabecalho: list[str]):
    """Retorna a aba (worksheet); cria com o cabeçalho se ainda não existir."""
    ss = _spreadsheet()
    try:
        return ss.worksheet(nome)
    except WorksheetNotFound:
        ws = ss.add_worksheet(nome, rows=200, cols=max(len(cabecalho), 10))
        ws.append_row(cabecalho)
        return ws


def _df(ws, cols: list[str]) -> pd.DataFrame:
    registros = ws.get_all_records()
    if not registros:
        return pd.DataFrame(columns=cols)
    df = pd.DataFrame(registros)
    for c in cols:
        if c not in df.columns:
            df[c] = ""
    return df[cols]


def _rewrite(ws, cols: list[str], df: pd.DataFrame) -> None:
    """Substitui todo o conteúdo da aba por cabeçalho + linhas do df."""
    ws.clear()
    valores = [cols] + df[cols].astype(object).where(pd.notna(df[cols]), "").values.tolist()
    ws.update(valores, value_input_option="USER_ENTERED")


def _next_id(df: pd.DataFrame) -> int:
    if df.empty or "id" not in df.columns:
        return 1
    ids = pd.to_numeric(df["id"], errors="coerce").dropna()
    return int(ids.max()) + 1 if not ids.empty else 1


# ─────────────────────────────────────────────────────────────────────────────
# API pública de leitura
# ─────────────────────────────────────────────────────────────────────────────

def load_caixa() -> pd.DataFrame:
    df = _df(_ws("FluxoCaixa", CAIXA_COLS), CAIXA_COLS)
    if df.empty:
        return pd.DataFrame(columns=CAIXA_COLS)
    df["Data"]  = pd.to_datetime(df["Data"], errors="coerce").dt.date
    df["Valor"] = pd.to_numeric(df["Valor"], errors="coerce").fillna(0.0)
    return df.sort_values("Data", ascending=False).reset_index(drop=True)


def load_socios() -> pd.DataFrame:
    return _df(_ws("Socios", SOCIOS_COLS), SOCIOS_COLS)


def get_caixa_anos() -> list[int]:
    df = load_caixa()
    if df.empty:
        return []
    anos = pd.to_datetime(df["Data"], errors="coerce").dropna()
    return sorted({d.year for d in anos}, reverse=True)


def count_caixa_por_ano(ano: int) -> int:
    df = load_caixa()
    if df.empty:
        return 0
    return int((pd.to_datetime(df["Data"], errors="coerce").dt.year == ano).sum())


def count_socios() -> int:
    return len(load_socios())


# ─────────────────────────────────────────────────────────────────────────────
# API pública de escrita
# ─────────────────────────────────────────────────────────────────────────────

def append_caixa(row: dict) -> None:
    ws = _ws("FluxoCaixa", CAIXA_COLS)
    ws.append_row(
        [str(row["Data"]), row["Descrição"], row["Tipo"], row["Categoria"], float(row["Valor"])],
        value_input_option="USER_ENTERED",
    )


def save_socios(df: pd.DataFrame) -> None:
    out = df.copy()
    for c in SOCIOS_COLS:
        if c not in out.columns:
            out[c] = "Pendente" if c in MESES else ""
    _rewrite(_ws("Socios", SOCIOS_COLS), SOCIOS_COLS, out)


def add_socio(nome: str, telefone: str) -> bool:
    df = load_socios()
    if not df.empty and nome in df["Nome"].values:
        return False
    ws = _ws("Socios", SOCIOS_COLS)
    ws.append_row(
        [nome, telefone] + ["Pendente"] * len(MESES),
        value_input_option="USER_ENTERED",
    )
    return True


# ─────────────────────────────────────────────────────────────────────────────
# API de limpeza (apenas ADM)
# ─────────────────────────────────────────────────────────────────────────────

def delete_caixa_por_ano(ano: int) -> int:
    df = load_caixa()
    if df.empty:
        return 0
    mask = pd.to_datetime(df["Data"], errors="coerce").dt.year == ano
    removidos = int(mask.sum())
    if removidos:
        _rewrite(_ws("FluxoCaixa", CAIXA_COLS), CAIXA_COLS, df.loc[~mask])
    return removidos


def delete_caixa_tudo() -> int:
    df = load_caixa()
    removidos = len(df)
    _rewrite(_ws("FluxoCaixa", CAIXA_COLS), CAIXA_COLS, pd.DataFrame(columns=CAIXA_COLS))
    return removidos


def delete_socio(nome: str) -> bool:
    df = load_socios()
    if df.empty or nome not in df["Nome"].values:
        return False
    _rewrite(_ws("Socios", SOCIOS_COLS), SOCIOS_COLS, df.loc[df["Nome"] != nome])
    return True


def delete_socios_tudo() -> int:
    df = load_socios()
    removidos = len(df)
    _rewrite(_ws("Socios", SOCIOS_COLS), SOCIOS_COLS, pd.DataFrame(columns=SOCIOS_COLS))
    return removidos


def reset_mensalidades() -> None:
    df = load_socios()
    if df.empty:
        return
    for m in MESES:
        df[m] = "Pendente"
    _rewrite(_ws("Socios", SOCIOS_COLS), SOCIOS_COLS, df)


# ─────────────────────────────────────────────────────────────────────────────
# Solicitações de Verba
# ─────────────────────────────────────────────────────────────────────────────

def append_solicitacao(diretoria: str, descricao: str, valor: float) -> None:
    df = load_solicitacoes()
    novo_id = _next_id(df)
    ws = _ws("Solicitacoes", SOLICITACOES_COLS)
    ws.append_row(
        [novo_id, diretoria.strip(), descricao.strip(), float(valor),
         str(_date.today()), "Pendente", "", ""],
        value_input_option="USER_ENTERED",
    )


def load_solicitacoes() -> pd.DataFrame:
    df = _df(_ws("Solicitacoes", SOLICITACOES_COLS), SOLICITACOES_COLS)
    if df.empty:
        return pd.DataFrame(columns=SOLICITACOES_COLS)
    df["id"] = pd.to_numeric(df["id"], errors="coerce")
    return df.sort_values("id", ascending=False).reset_index(drop=True)


def count_solicitacoes_pendentes() -> int:
    df = load_solicitacoes()
    if df.empty:
        return 0
    return int((df["Status"] == "Pendente").sum())


def responder_solicitacao(sol_id: int, status: str, observacao: str = "") -> None:
    df = load_solicitacoes()
    if df.empty:
        return
    idx = df.index[df["id"] == sol_id]
    if len(idx) == 0:
        return
    df.loc[idx, "Status"] = status
    df.loc[idx, "Observação"] = observacao.strip()
    df.loc[idx, "Data Resposta"] = str(_date.today())
    _rewrite(_ws("Solicitacoes", SOLICITACOES_COLS), SOLICITACOES_COLS, df)


# ─────────────────────────────────────────────────────────────────────────────
# Reservas / Metas de Poupança
# ─────────────────────────────────────────────────────────────────────────────

def load_reservas() -> pd.DataFrame:
    df = _df(_ws("Reservas", RESERVAS_COLS), RESERVAS_COLS)
    if df.empty:
        return pd.DataFrame(columns=RESERVAS_COLS)
    df["id"]    = pd.to_numeric(df["id"], errors="coerce")
    df["Meta"]  = pd.to_numeric(df["Meta"], errors="coerce").fillna(0.0)
    df["Saldo"] = pd.to_numeric(df["Saldo"], errors="coerce").fillna(0.0)
    return df


def add_reserva(nome: str, meta: float) -> bool:
    df = load_reservas()
    if not df.empty and nome.strip() in df["Nome"].values:
        return False
    novo_id = _next_id(df)
    ws = _ws("Reservas", RESERVAS_COLS)
    ws.append_row(
        [novo_id, nome.strip(), float(meta), 0.0, str(_date.today())],
        value_input_option="USER_ENTERED",
    )
    return True


def saldo_total_reservado() -> float:
    df = load_reservas()
    return float(df["Saldo"].sum()) if not df.empty else 0.0


def saldo_geral_caixa() -> float:
    df = load_caixa()
    if df.empty:
        return 0.0
    entradas = df.loc[df["Tipo"] == "Entrada", "Valor"].sum()
    saidas   = df.loc[df["Tipo"] != "Entrada", "Valor"].sum()
    return float(entradas - saidas)


def aportar_reserva(reserva_id: int, valor: float, descricao: str = "") -> tuple[bool, str]:
    valor = float(valor)
    if valor <= 0:
        return False, "O valor deve ser maior que zero."

    disponivel = saldo_geral_caixa() - saldo_total_reservado()
    if valor > disponivel:
        return False, f"Saldo livre insuficiente. Disponível: R$ {disponivel:,.2f}."

    df = load_reservas()
    idx = df.index[df["id"] == reserva_id]
    if len(idx) == 0:
        return False, "Reserva não encontrada."
    df.loc[idx, "Saldo"] = df.loc[idx, "Saldo"] + valor
    _rewrite(_ws("Reservas", RESERVAS_COLS), RESERVAS_COLS, df)

    mov = load_reservas_mov_all()
    novo_id = _next_id(mov)
    _ws("ReservasMov", RESERVAS_MOV_COLS).append_row(
        [novo_id, reserva_id, "Aporte", valor, str(_date.today()), descricao.strip()],
        value_input_option="USER_ENTERED",
    )
    return True, "Aporte realizado com sucesso."


def resgatar_reserva(reserva_id: int, valor: float, descricao: str = "") -> tuple[bool, str]:
    valor = float(valor)
    if valor <= 0:
        return False, "O valor deve ser maior que zero."

    df = load_reservas()
    idx = df.index[df["id"] == reserva_id]
    if len(idx) == 0:
        return False, "Reserva não encontrada."
    saldo_atual = float(df.loc[idx, "Saldo"].iloc[0])
    if valor > saldo_atual:
        return False, f"A reserva possui apenas R$ {saldo_atual:,.2f}."

    df.loc[idx, "Saldo"] = saldo_atual - valor
    _rewrite(_ws("Reservas", RESERVAS_COLS), RESERVAS_COLS, df)

    mov = load_reservas_mov_all()
    novo_id = _next_id(mov)
    _ws("ReservasMov", RESERVAS_MOV_COLS).append_row(
        [novo_id, reserva_id, "Resgate", valor, str(_date.today()), descricao.strip()],
        value_input_option="USER_ENTERED",
    )
    return True, "Resgate realizado com sucesso."


def load_reservas_mov_all() -> pd.DataFrame:
    df = _df(_ws("ReservasMov", RESERVAS_MOV_COLS), RESERVAS_MOV_COLS)
    if df.empty:
        return pd.DataFrame(columns=RESERVAS_MOV_COLS)
    df["id"] = pd.to_numeric(df["id"], errors="coerce")
    return df


def load_reservas_mov(reserva_id: int) -> pd.DataFrame:
    df = load_reservas_mov_all()
    if df.empty:
        return pd.DataFrame(columns=["Tipo", "Valor", "Data", "Descrição"])
    df = df.loc[pd.to_numeric(df["reserva_id"], errors="coerce") == reserva_id]
    return df[["Tipo", "Valor", "Data", "Descrição"]].sort_index(ascending=False).reset_index(drop=True)


def delete_reserva(reserva_id: int) -> bool:
    df = load_reservas()
    if df.empty or reserva_id not in df["id"].values:
        return False
    _rewrite(_ws("Reservas", RESERVAS_COLS), RESERVAS_COLS, df.loc[df["id"] != reserva_id])

    mov = load_reservas_mov_all()
    if not mov.empty:
        _rewrite(
            _ws("ReservasMov", RESERVAS_MOV_COLS), RESERVAS_MOV_COLS,
            mov.loc[pd.to_numeric(mov["reserva_id"], errors="coerce") != reserva_id],
        )
    return True
