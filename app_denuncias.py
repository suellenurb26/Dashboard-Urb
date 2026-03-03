import streamlit as st
import pandas as pd
from datetime import datetime

st.set_page_config(page_title="URB - Fiscalização | Denúncias 2026", layout="wide")

st.title("URB Caruaru • Fiscalização • Denúncias 2026")
st.caption("Importe a planilha 'AÇÕES DE MONITORAMENTO E DENÚNCIAS 2026' e gere indicadores automaticamente.")

# -----------------------------
# Helpers
# -----------------------------
def normalize_text(x) -> str:
    if pd.isna(x):
        return ""
    return str(x).strip().upper()

def to_datetime_safe(series: pd.Series) -> pd.Series:
    # tenta converter datas mesmo se vierem como texto
    return pd.to_datetime(series, errors="coerce", dayfirst=True)

def human_timedelta_days(days: float) -> str:
    if pd.isna(days):
        return "-"
    return f"{days:.1f} dias"

# -----------------------------
# Upload
# -----------------------------
uploaded = st.file_uploader("Envie o arquivo Excel (.xlsx)", type=["xlsx"])

if not uploaded:
    st.info("Envie a planilha para começar.")
    st.stop()

# Lê nomes das abas
xls = pd.ExcelFile(uploaded)
sheet_names = xls.sheet_names

# tenta selecionar automaticamente
default_sheet = "DENÚNCIAS 2026" if "DENÚNCIAS 2026" in sheet_names else sheet_names[0]
sheet = st.selectbox("Selecione a aba", sheet_names, index=sheet_names.index(default_sheet))

df = pd.read_excel(uploaded, sheet_name=sheet)

st.subheader("Prévia dos dados")
st.dataframe(df.head(30), use_container_width=True)

# -----------------------------
# Mapeamento de colunas (por letra)
# -----------------------------
st.divider()
st.subheader("Configuração de colunas")

col_status_default = df.columns[1]   # B (índice 1)
col_entrada_default = df.columns[2]  # C (índice 2)
col_origem_default = df.columns[8]   # I (índice 8)
# AG = 33 (A=0, B=1, ... AG=32?) -> vamos calcular corretamente:
# A(0) B(1) C(2) ... Z(25) AA(26) AB(27) AC(28) AD(29) AE(30) AF(31) AG(32)
col_vistoria_default = df.columns[32] if len(df.columns) > 32 else df.columns[-1]

c1, c2, c3, c4 = st.columns(4)
with c1:
    col_status = st.selectbox("Coluna STATUS (B)", df.columns, index=df.columns.get_loc(col_status_default))
with c2:
    col_entrada = st.selectbox("Coluna Data Entrada/Origem (C)", df.columns, index=df.columns.get_loc(col_entrada_default))
with c3:
    col_origem = st.selectbox("Coluna Origem (I)", df.columns, index=df.columns.get_loc(col_origem_default))
with c4:
    col_vistoria = st.selectbox("Coluna Data Vistoria (AG)", df.columns, index=df.columns.get_loc(col_vistoria_default))

status_token = st.text_input("Texto que identifica denúncia válida no STATUS", value="CENTRAL 2026")

# -----------------------------
# Processamento
# -----------------------------
# STATUS normalizado
status_norm = df[col_status].apply(normalize_text)
token_norm = normalize_text(status_token)

# Linhas que realmente são denúncias (STATUS preenchido e contém token)
mask_denuncia = (status_norm != "") & (status_norm.str.contains(token_norm, na=False))

df_den = df.loc[mask_denuncia].copy()

# Datas
df_den["_entrada_dt"] = to_datetime_safe(df_den[col_entrada])
df_den["_vistoria_dt"] = to_datetime_safe(df_den[col_vistoria])

# Tempo resposta em dias (apenas onde há as duas datas)
df_den["_resp_dias"] = (df_den["_vistoria_dt"] - df_den["_entrada_dt"]).dt.total_seconds() / 86400

# Pendentes: denúncia válida sem data de vistoria
mask_pendente = df_den["_vistoria_dt"].isna()

# Origem
origem_norm = df_den[col_origem].fillna("").astype(str).str.strip()
origem_norm = origem_norm.replace({"": "Não informado"})

# -----------------------------
# Métricas
# -----------------------------
total_denuncias = len(df_den)
pendentes = int(mask_pendente.sum())
concluidas = total_denuncias - pendentes

resp_valid = df_den.loc[df_den["_resp_dias"].notna() & (df_den["_resp_dias"] >= 0), "_resp_dias"]
tempo_medio = float(resp_valid.mean()) if len(resp_valid) else float("nan")
tempo_mediano = float(resp_valid.median()) if len(resp_valid) else float("nan")

# distribuição origem
origem_counts = origem_norm.value_counts(dropna=False).rename_axis("Origem").reset_index(name="Qtd")
origem_counts["%"] = (origem_counts["Qtd"] / origem_counts["Qtd"].sum() * 100).round(1)

# -----------------------------
# Dashboard
# -----------------------------
st.divider()
st.subheader("Indicadores (Denúncias 2026)")

m1, m2, m3, m4 = st.columns(4)
m1.metric("Total de denúncias (STATUS = CENTRAL 2026)", f"{total_denuncias:,}".replace(",", "."))
m2.metric("Pendentes (sem vistoria)", f"{pendentes:,}".replace(",", "."))
m3.metric("Concluídas (com vistoria)", f"{concluidas:,}".replace(",", "."))
m4.metric("Taxa de conclusão", f"{(concluidas/total_denuncias*100):.1f}%" if total_denuncias else "-")

m5, m6, m7 = st.columns(3)
m5.metric("Tempo médio de resposta", human_timedelta_days(tempo_medio))
m6.metric("Tempo mediano", human_timedelta_days(tempo_mediano))
m7.metric("Amostra c/ datas válidas", f"{len(resp_valid):,}".replace(",", "."))

st.markdown("### Origem das O.S (a partir das denúncias válidas)")
c_left, c_right = st.columns([1.2, 1])
with c_left:
    st.dataframe(origem_counts, use_container_width=True)
with c_right:
    st.bar_chart(origem_counts.set_index("Origem")[["Qtd"]])

st.markdown("### Tempo de resposta (dias)")
if len(resp_valid):
    st.write("Distribuição dos tempos de resposta (somente denúncias com data de entrada e vistoria).")
    st.line_chart(resp_valid.reset_index(drop=True))
else:
    st.warning("Não há registros suficientes com as duas datas para calcular tempo de resposta.")

st.markdown("### Lista de pendentes (para cobrar vistoria)")
df_pend = df_den.loc[mask_pendente, [col_status, col_entrada, col_origem, col_vistoria]].copy()
df_pend = df_pend.rename(columns={
    col_status: "STATUS",
    col_entrada: "ENTRADA",
    col_origem: "ORIGEM",
    col_vistoria: "VISTORIA"
})
st.dataframe(df_pend, use_container_width=True)

# Export CSV
st.download_button(
    "Baixar pendentes (CSV)",
    data=df_pend.to_csv(index=False).encode("utf-8"),
    file_name="pendentes_denuncias_2026.csv",
    mime="text/csv",
)
