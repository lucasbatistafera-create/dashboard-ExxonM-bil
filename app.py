"""
Dashboard interativo ExxonMobil (1987–2022).

Execução:  streamlit run app.py
Fonte padrão: EXXON_MOBIL_base_limpa.xlsx na mesma pasta (ou envie outra planilha na barra lateral).
"""
from __future__ import annotations

from pathlib import Path

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st
from scipy.stats import gaussian_kde

import dados as D

# --------------------------------------------------------------- configuração
st.set_page_config(page_title="ExxonMobil | Financial Intelligence", page_icon="🛢️", layout="wide")


st.markdown("""
<style>
:root {
  --navy: #10263D;
  --navy-2: #173B5C;
  --blue: #176B9B;
  --red: #C62835;
  --gold: #C5A46D;
  --ink: #1D2B3A;
  --muted: #69798B;
  --line: #DCE4EC;
  --surface: #FFFFFF;
  --canvas: #F3F6FA;
}
.stApp, [data-testid="stAppViewContainer"] { background: var(--canvas); color: var(--ink); }
[data-testid="stHeader"] { background: rgba(243,246,250,.88); }
.block-container { max-width: 1640px; padding: 1.55rem 2.35rem 3rem; }
h1, h2, h3 { color: var(--navy); letter-spacing: -.025em; }
h2 { font-size: 1.35rem !important; font-weight: 720 !important; margin-top: 1.2rem !important; }
h3 { font-size: 1.08rem !important; font-weight: 680 !important; }
p, label, [data-testid="stMarkdownContainer"] { color: var(--ink); }
small, .muted { color: var(--muted); }

/* Executive masthead */
.hero-shell {
  position: relative; overflow: hidden; color: #F7FAFD;
  background: linear-gradient(112deg, #0B1E31 0%, #153B5B 62%, #1C4B6C 100%);
  border: 1px solid rgba(255,255,255,.08); border-radius: 18px;
  padding: 25px 30px 19px; margin: 0 0 23px;
  box-shadow: 0 12px 30px rgba(16,38,61,.12);
}
.hero-shell:after {
  content: ""; position: absolute; right: -65px; top: -135px; width: 360px; height: 360px;
  border: 1px solid rgba(255,255,255,.09); border-radius: 50%;
  box-shadow: 0 0 0 34px rgba(255,255,255,.025), 0 0 0 70px rgba(255,255,255,.02);
}
.hero-top, .hero-main, .hero-bottom { position: relative; z-index: 1; }
.hero-top { display: flex; align-items: center; gap: 11px; color: #D7E4EF; font-size: .68rem;
  font-weight: 750; letter-spacing: .16em; text-transform: uppercase; }
.hero-mark { display: inline-flex; align-items: center; justify-content: center; width: 31px; height: 31px;
  border-radius: 9px; color: white; background: var(--red); font-size: 1rem; font-weight: 850; letter-spacing: 0; }
.hero-tag { margin-left: auto; color: #E8D9BB; border: 1px solid rgba(197,164,109,.5);
  border-radius: 999px; padding: 6px 11px; letter-spacing: .12em; font-size: .61rem; }
.hero-main { display: flex; align-items: flex-end; justify-content: space-between; gap: 25px; padding: 25px 0 21px; }
.hero-eyebrow { color: #AFC5D8; font-size: .68rem; font-weight: 700; letter-spacing: .17em; text-transform: uppercase; margin-bottom: 8px; }
.hero-title { color: #FFFFFF; font-size: clamp(1.8rem, 3vw, 2.65rem); line-height: 1.1; font-weight: 780; letter-spacing: -.045em; }
.hero-title span { color: #C7D9E8; font-weight: 420; }
.hero-copy { color: #D0DCE7 !important; margin: 10px 0 0 !important; max-width: 740px; font-size: .91rem; }
.hero-period { min-width: 190px; padding: 14px 17px; border-left: 2px solid var(--gold); background: rgba(255,255,255,.055); }
.hero-period span, .hero-period small { display: block; color: #ADC2D3; font-size: .62rem; letter-spacing: .12em; text-transform: uppercase; }
.hero-period strong { display: block; color: white; font-size: 1.35rem; letter-spacing: .02em; margin: 4px 0; }
.hero-period small { letter-spacing: .04em; text-transform: none; }
.hero-bottom { display: flex; justify-content: space-between; gap: 12px; border-top: 1px solid rgba(255,255,255,.14);
  padding-top: 12px; color: #B9CAD8; font-size: .68rem; }
.hero-bottom strong { color: #F0DDB9; letter-spacing: .11em; }

/* Sidebar */
[data-testid="stSidebar"] { background: #10263D; border-right: 1px solid #233F59; }
[data-testid="stSidebar"] > div:first-child { background: #10263D; }
[data-testid="stSidebar"] * { color: #E4EDF5; }
[data-testid="stSidebar"] [data-testid="stMarkdownContainer"] p { color: #C3D1DE; }
.sidebar-brand { display: flex; align-items: center; gap: 11px; padding: 5px 0 20px; margin-bottom: 18px;
  border-bottom: 1px solid rgba(225,237,247,.15); }
.sidebar-mark { display: flex; align-items: center; justify-content: center; width: 39px; height: 39px;
  border-radius: 11px; background: var(--red); color: white !important; font-size: 1.18rem; font-weight: 850; }
.sidebar-brand strong { display: block; color: white; font-size: .88rem; letter-spacing: .12em; }
.sidebar-brand small { display: block; color: #9FB4C6; font-size: .58rem; letter-spacing: .15em; margin-top: 3px; }
.sidebar-kicker { color: #C5A46D !important; font-size: .63rem; letter-spacing: .16em; font-weight: 750; text-transform: uppercase; }
[data-testid="stSidebar"] h2 { color: white !important; font-size: 1.08rem !important; margin-top: .35rem !important; }
[data-testid="stSidebar"] [data-testid="stWidgetLabel"] p,
[data-testid="stSidebar"] label { color: #D5E1EB !important; font-size: .79rem; font-weight: 600; }
[data-testid="stSidebar"] [data-baseweb="select"] > div,
[data-testid="stSidebar"] [data-baseweb="input"] > div { background: #19364F; border-color: #3A566E; }
[data-testid="stSidebar"] [data-testid="stFileUploader"] section { background: #17344E; border: 1px dashed #55718A; }
[data-testid="stSidebar"] [data-testid="stCaptionContainer"] { color: #9EB3C5 !important; }
[data-testid="stSidebar"] hr { border-color: rgba(225,237,247,.16); }

/* KPI cards */
[data-testid="stMetric"] { background: var(--surface); border: 1px solid var(--line); border-top: 3px solid #1C6592;
  border-radius: 13px; padding: 15px 16px 13px; min-height: 108px;
  box-shadow: 0 4px 14px rgba(28,54,78,.045); }
[data-testid="stMetricLabel"] { color: #65768A !important; font-size: .70rem !important;
  font-weight: 720 !important; letter-spacing: .055em; text-transform: uppercase; }
[data-testid="stMetricValue"] { color: var(--navy) !important; font-size: clamp(1.05rem, 1.65vw, 1.55rem) !important; font-weight: 760 !important; }
[data-testid="stMetricDelta"] { font-size: .73rem !important; }

/* Navigation */
[data-testid="stTabs"] { margin-top: 4px; }
[data-testid="stTabs"] [data-baseweb="tab-list"] {
  gap: 5px; padding: 6px; background: #E8EEF4; border: 1px solid #DCE4EC;
  border-radius: 13px; overflow-x: auto; flex-wrap: nowrap;
}
[data-testid="stTabs"] button[data-baseweb="tab"] {
  border-radius: 9px; padding: 9px 13px; color: #526579; font-size: .77rem; font-weight: 680;
  white-space: nowrap; border: 1px solid transparent; background: transparent;
}
[data-testid="stTabs"] button[data-baseweb="tab"][aria-selected="true"] {
  color: #123653; background: #FFFFFF; border-color: #D7E1EA;
  box-shadow: 0 2px 7px rgba(16,38,61,.07);
}
[data-testid="stTabs"] [data-baseweb="tab-highlight"] { background: var(--red); height: 2px; }
[data-testid="stTabs"] [data-baseweb="tab-border"] { background: transparent; }

/* Charts, tables and controls */
[data-testid="stPlotlyChart"] { background: white; border: 1px solid #E1E7EE; border-radius: 14px;
  padding: 7px 8px 2px; box-shadow: 0 4px 14px rgba(28,54,78,.035); }
[data-testid="stDataFrame"], [data-testid="stTable"] { border: 1px solid #DCE4EC; border-radius: 11px; overflow: hidden; }
[data-testid="stExpander"] { background: #FFFFFF; border: 1px solid var(--line); border-radius: 12px; }
[data-testid="stAlert"] { border-radius: 11px; }
.stButton button, .stDownloadButton button { border-radius: 9px; font-weight: 680; }
.stButton button[kind="primary"], .stDownloadButton button { background: var(--navy-2); border-color: var(--navy-2); }
.stButton button[kind="primary"]:hover, .stDownloadButton button:hover { background: #20577F; border-color: #20577F; }
[data-testid="stWidgetLabel"] p { color: #40546A; font-weight: 650; font-size: .82rem; }
hr { border-color: #DCE4EC; }
.footer-line { margin-top: 28px; padding-top: 13px; border-top: 1px solid #DCE4EC; color: #758497;
  display: flex; justify-content: space-between; gap: 12px; font-size: .68rem; }
.footer-line strong { color: #41566C; letter-spacing: .08em; }
@media (max-width: 900px) {
  .block-container { padding: 1rem .9rem 2rem; }
  .hero-shell { padding: 20px 18px 16px; }
  .hero-main { align-items: flex-start; flex-direction: column; padding: 19px 0 16px; }
  .hero-period { min-width: 0; width: 100%; }
  .hero-tag { display: none; }
  .hero-bottom { flex-direction: column; }
  [data-testid="stMetric"] { min-height: 98px; padding: 12px; }
}
</style>
""", unsafe_allow_html=True)


AZUL, VERMELHO, VERDE, LARANJA, CINZA, ROXO = "#1F4E78", "#C00000", "#70AD47", "#ED7D31", "#7F7F7F", "#7030A0"
CORES = {"Receita": AZUL, "Despesas": VERMELHO, "Lucro": VERDE, "FCO": LARANJA, "Div": "#548235",
         "PL": "#9DC3E6", "DLP": VERMELHO, "CAPEX": "#4472C4", "DPS": ROXO}
TEMPLATE = "plotly_white"
PASTA = Path(__file__).resolve().parent


def br(v: float, d: int = 1) -> str:
    """Número no formato brasileiro (1.234,5)."""
    if v is None or pd.isna(v):
        return "–"
    return f"{v:,.{d}f}".replace(",", "X").replace(".", ",").replace("X", ".")


def bi(v_mi: float, d: int = 1) -> str:
    """US$ milhões -> texto em US$ bilhões."""
    return "–" if v_mi is None or pd.isna(v_mi) else f"US$ {br(v_mi / 1000, d)} bi"


def pct(v: float, d: int = 1) -> str:
    return "–" if v is None or pd.isna(v) else f"{br(v * 100 if abs(v) <= 2 else v, d)}%"


def layout(fig: go.Figure, titulo: str, altura: int = 420, yaxis_title: str | None = None) -> go.Figure:
    """Padroniza os gráficos com linguagem visual de research financeiro."""
    fig.update_layout(
        title=dict(text=titulo, font=dict(size=15, color="#18344D", family="Arial, sans-serif")),
        template=TEMPLATE,
        height=altura,
        margin=dict(l=18, r=18, t=62, b=24),
        paper_bgcolor="rgba(255,255,255,0)",
        plot_bgcolor="#FFFFFF",
        font=dict(family="Arial, sans-serif", color="#40546A", size=11),
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0,
                    font=dict(size=10, color="#526579")),
        hovermode="x unified",
        hoverlabel=dict(bgcolor="#10263D", bordercolor="#10263D", font=dict(color="#FFFFFF", size=11)),
    )
    fig.update_xaxes(showgrid=False, zeroline=False, linecolor="#DCE4EC", tickfont=dict(color="#66788A"))
    fig.update_yaxes(showgrid=True, gridcolor="#EDF1F5", zeroline=False, linecolor="#DCE4EC",
                     tickfont=dict(color="#66788A"))
    if yaxis_title:
        fig.update_yaxes(title=yaxis_title, title_font=dict(color="#65768A", size=11))
    return fig


ROTULO_SERIE = {"Receita": "Receita", "Despesas": "Despesas", "Lucro": "Lucro líquido", "FCO": "Caixa operacional",
                "Div": "Dividendos pagos", "PL": "Patrimônio líquido", "DLP": "Dívida de longo prazo",
                "CAPEX": "CAPEX", "DPS": "DPS (US$/ação)"}
SERIES_MI = ["Receita", "Despesas", "Lucro", "FCO", "Div", "PL", "DLP", "CAPEX"]


# --------------------------------------------------------------- dados
@st.cache_data(show_spinner="Carregando planilha…")
def obter_base(conteudo: bytes | None, caminho: str) -> dict:
    origem = conteudo if conteudo is not None else caminho
    return D.carregar_base(origem)


def fonte_padrao() -> Path | None:
    for p in [PASTA / D.ARQUIVO_PADRAO, PASTA.parent / D.ARQUIVO_PADRAO]:
        if p.exists():
            return p
    return None


# --------------------------------------------------------------- barra lateral
with st.sidebar:
    st.markdown("""
    <div class="sidebar-brand">
      <div class="sidebar-mark">X</div>
      <div><strong>EXXONMOBIL</strong><small>FINANCIAL RESEARCH TERMINAL</small></div>
    </div>
    <div class="sidebar-kicker">Controles do relatório</div>
    """, unsafe_allow_html=True)
    st.header("Parâmetros da análise")
    upload = st.file_uploader("Usar outra planilha tratada (opcional)", type=["xlsx"],
                              help="Deve ter as abas Base_Anual, Dividendos_Trimestrais e Reservas_Provadas.")
    padrao = fonte_padrao()
    if upload is None and padrao is None:
        st.error(f"Não encontrei '{D.ARQUIVO_PADRAO}' ao lado do app. Envie a planilha acima.")
        st.stop()

    base = obter_base(upload.getvalue() if upload is not None else None,
                      str(padrao) if padrao is not None else "")
    anual_full = base["anual"]
    anos_disp = sorted(anual_full.Ano.unique().tolist())

    periodo = st.slider("Período", min_value=int(anos_disp[0]), max_value=int(anos_disp[-1]),
                        value=(int(anos_disp[0]), int(anos_disp[-1])))
    ini, fim = periodo
    st.caption(f"{ini}–{fim} · {fim - ini + 1} anos")

    anos_periodo = [a for a in anos_disp if ini <= a <= fim]
    ano_ref = st.selectbox("Ano de referência (KPIs)", options=anos_periodo, index=len(anos_periodo) - 1)

    escala = st.radio("Escala (visão geral)", ["Linear", "Logarítmica"], horizontal=True)
    st.divider()
    st.caption("Fonte: EXXON_MOBIL_base_limpa.xlsx. Valores em US$ milhões na base, exibidos em bilhões. "
               "Gráficos interativos: passe o mouse, dê zoom e use a legenda para ocultar séries.")

anual = D.filtrar_periodo(anual_full, ini, fim)
div = base["div"][(base["div"].Ano >= ini) & (base["div"].Ano <= fim)].copy()
res = base["res"][(base["res"].Ano >= ini) & (base["res"].Ano <= fim)].copy()

# --------------------------------------------------------------- cabeçalho executivo
st.markdown(f"""
<div class="hero-shell">
  <div class="hero-top">
    <span class="hero-mark">X</span>
    <span>ExxonMobil</span>
    <span>·</span>
    <span>Energy equity research</span>
    <span class="hero-tag">FINANCIAL INTELLIGENCE</span>
  </div>
  <div class="hero-main">
    <div>
      <div class="hero-eyebrow">Análise fundamentalista · NYSE: XOM</div>
      <div class="hero-title">Painel financeiro <span>e operacional</span></div>
      <p class="hero-copy">Uma leitura integrada de desempenho, rentabilidade, geração de caixa, dividendos e estrutura de capital.</p>
    </div>
    <div class="hero-period">
      <span>Período em análise</span>
      <strong>{ini} — {fim}</strong>
      <small>{fim - ini + 1} anos · Dados anuais e trimestrais</small>
    </div>
  </div>
  <div class="hero-bottom">
    <span><strong>NYSE · XOM</strong> &nbsp; | &nbsp; Pesquisa financeira</span>
    <span>Valores monetários em US$ · Base histórica 1987–2022</span>
  </div>
</div>
""", unsafe_allow_html=True)

st.markdown("#### Navegação analítica")
st.caption("Selecione uma seção para explorar os indicadores, séries históricas e verificações da base.")

abas = st.tabs(["01 · Resumo", "02 · Rentabilidade", "03 · Caixa & dividendos", "04 · Capital",
                "05 · Crescimento", "06 · Estatística", "07 · Qualidade", "08 · Dados"])

# ============================================================== 1. VISÃO GERAL
with abas[0]:
    k = D.kpis(anual_full, ano_ref)
    st.subheader(f"Indicadores de {ano_ref}")
    cols = st.columns(6)
    cartoes = [
        ("Receita", bi(k["Receita"]["valor"]), k["Receita"]["delta"], "normal"),
        ("Lucro líquido", bi(k["Lucro líquido"]["valor"]) if "Lucro líquido" in k else bi(k["Lucro"]["valor"]),
         k["Lucro"]["delta"], "normal"),
        ("Margem líquida", pct(k["Margem"]["valor"]), k["Margem"]["delta"], "normal"),
        ("Dividendos pagos", bi(k["Dividendos pagos"]["valor"]), k["Dividendos pagos"]["delta"], "normal"),
        ("Caixa operacional", bi(k["Caixa operacional (FCO)"]["valor"]), k["Caixa operacional (FCO)"]["delta"], "normal"),
        ("Dívida LP / PL", f"{br(k['Dívida LP / PL']['valor'], 2)}x", k["Dívida LP / PL"]["delta"], "inverse"),
    ]
    for c, (rot, val, delta, cor) in zip(cols, cartoes):
        if delta is None:
            c.metric(rot, val)
        elif rot == "Margem líquida":
            c.metric(rot, val, f"{br(delta, 1)} p.p.", delta_color=cor)
        elif rot == "Dívida LP / PL":
            c.metric(rot, val, f"{br(delta, 2)}", delta_color=cor)
        else:
            c.metric(rot, val, f"{br(delta, 1)}%", delta_color=cor)
    st.caption("Variação em relação ao ano anterior. Não há variação percentual quando o ano anterior é prejuízo.")

    st.subheader("Evolução das séries")
    escolhidas = st.multiselect("Séries no gráfico", options=SERIES_MI,
                                default=["Receita", "Despesas", "Lucro"],
                                format_func=lambda c: ROTULO_SERIE[c])
    fig = go.Figure()
    for c in escolhidas:
        s = D.serie(anual, c) / 1000
        fig.add_trace(go.Scatter(x=s.index, y=s.values, name=ROTULO_SERIE[c], mode="lines+markers",
                                 line=dict(color=CORES.get(c, AZUL), width=2.2), marker=dict(size=5)))
    if escolhidas:
        fig.add_hline(y=0, line_color="black", line_width=.8)
        layout(fig, "Séries anuais (US$ bilhões)", 440, "US$ bilhões")
        if escala == "Logarítmica":
            if any((D.serie(anual, c) <= 0).any() for c in escolhidas):
                st.info("Escala logarítmica ignora valores não positivos (ex.: prejuízo).")
            fig.update_yaxes(type="log")
        st.plotly_chart(fig, width="stretch")
    else:
        st.info("Selecione ao menos uma série.")

    st.subheader("Resumo por série no período")
    linhas = []
    for c in escolhidas:
        s = D.serie(anual, c)
        cg, a, z = D.cagr_periodo(s, ini, fim)
        linhas.append({"Série": ROTULO_SERIE[c], "Início": f"{s.index.min()}" if len(s) else "–",
                       "Valor inicial (US$ bi)": br(s.iloc[0] / 1000, 1) if len(s) else "–",
                       "Valor final (US$ bi)": br(s.iloc[-1] / 1000, 1) if len(s) else "–",
                       "CAGR (% a.a.)": br(cg * 100, 1) if pd.notna(cg) else "n.a.",
                       "Média (US$ bi)": br(s.mean() / 1000, 1) if len(s) else "–",
                       "Mediana (US$ bi)": br(s.median() / 1000, 1) if len(s) else "–"})
    if linhas:
        st.dataframe(pd.DataFrame(linhas), width="stretch", hide_index=True)
        st.caption("CAGR calculada entre o primeiro e o último ano com dado no período. 'n.a.' = não aplicável "
                   "(valor não positivo nas extremidades).")

# ============================================================== 2. RENTABILIDADE
with abas[1]:
    st.subheader("Receita x despesas")
    f1 = go.Figure()
    f1.add_trace(go.Scatter(x=anual.Ano, y=anual.Receita / 1000, name="Receita", mode="lines+markers",
                            line=dict(color=AZUL, width=2.4), marker=dict(size=5)))
    f1.add_trace(go.Scatter(x=anual.Ano, y=anual.Despesas / 1000, name="Despesas", mode="lines+markers",
                            line=dict(color=VERMELHO, width=2.4), marker=dict(size=5, symbol="square")))
    st.plotly_chart(layout(f1, "Receita (azul) x despesas (vermelho), US$ bilhões", 400, "US$ bilhões"),
                    width="stretch")

    c1, c2 = st.columns(2)
    with c1:
        lucro = anual.dropna(subset=["Lucro"])
        cores = [VERMELHO if v < 0 else VERDE for v in lucro.Lucro]
        f2 = go.Figure(go.Bar(x=lucro.Ano, y=lucro.Lucro / 1000, marker_color=cores, name="Lucro líquido"))
        st.plotly_chart(layout(f2, "Lucro líquido anual (verde; vermelho = prejuízo)", 380, "US$ bilhões"),
                        width="stretch")
    with c2:
        limiar = st.slider("Margem de referência (%)", min_value=0.0, max_value=15.0, value=7.0, step=0.5)
        m = anual.dropna(subset=["Margem"])
        f3 = go.Figure(go.Scatter(x=m.Ano, y=m.Margem * 100, mode="lines+markers", name="Margem líquida",
                                  line=dict(color=AZUL, width=2.2), marker=dict(size=5)))
        f3.add_hline(y=limiar, line_dash="dash", line_color=LARANJA, annotation_text=f"{br(limiar, 1)}%")
        f3.add_hline(y=0, line_color="black", line_width=.7)
        st.plotly_chart(layout(f3, "Margem líquida (%)", 380, "%"), width="stretch")
        acima = (m.Margem * 100 >= limiar).sum()
        st.caption(f"{acima} de {len(m)} anos do período com margem ≥ {br(limiar, 1)}%.")

    st.subheader("Lucro x receita (relação ano a ano)")
    d = anual.dropna(subset=["Receita", "Lucro"])
    f4 = go.Figure(go.Scatter(x=d.Receita / 1000, y=d.Lucro / 1000, mode="markers+text",
                              text=d.Ano.astype(int).astype(str), textposition="top center", textfont=dict(size=9),
                              marker=dict(size=11, color=d.Ano, colorscale="Viridis", showscale=True,
                                          colorbar=dict(title="Ano")),
                              name="Ano", hovertemplate="%{text}<br>Receita %{x:.1f} bi<br>Lucro %{y:.1f} bi<extra></extra>"))
    f4.add_hline(y=0, line_color="black", line_width=.7)
    st.plotly_chart(layout(f4, "Receita (x) x lucro líquido (y), cada ponto é um ano, US$ bilhões", 460),
                    width="stretch")

# ============================================================== 3. CAIXA E DIVIDENDOS
with abas[2]:
    st.subheader("Caixa operacional x dividendos")
    f5 = go.Figure()
    f5.add_trace(go.Scatter(x=anual.Ano, y=anual.FCO / 1000, name="Caixa operacional", mode="lines+markers",
                            line=dict(color=LARANJA, width=2.4), marker=dict(size=5, symbol="square")))
    f5.add_trace(go.Scatter(x=anual.Ano, y=anual.Div / 1000, name="Dividendos pagos", mode="lines+markers",
                            line=dict(color="#548235", width=2.4), marker=dict(size=5), fill="tozeroy",
                            fillcolor="rgba(112,173,71,0.12)"))
    st.plotly_chart(layout(f5, "Caixa operacional (laranja) x dividendos (verde), US$ bilhões", 400, "US$ bilhões"),
                    width="stretch")

    uso = D.uso_do_caixa(anual)
    c1, c2 = st.columns(2)
    with c1:
        f6 = go.Figure()
        f6.add_trace(go.Bar(x=uso.Ano, y=uso.Div / 1000, name="Dividendos", marker_color="#70AD47"))
        f6.add_trace(go.Bar(x=uso.Ano, y=uso.CAPEX / 1000, name="CAPEX", marker_color="#4472C4"))
        f6.add_trace(go.Scatter(x=uso.Ano, y=uso.FCO / 1000, name="Caixa operacional", mode="lines+markers",
                                line=dict(color=VERMELHO, width=2.2), marker=dict(size=5)))
        f6.update_layout(barmode="stack")
        st.plotly_chart(layout(f6, "Dividendos + CAPEX (barras) x caixa operacional (linha)", 420, "US$ bilhões"),
                        width="stretch")
    with c2:
        cob = uso.copy()
        f7 = go.Figure(go.Bar(x=cob.Ano, y=cob.Cobertura_div, marker_color=[VERMELHO if v < 1 else VERDE for v in cob.Cobertura_div],
                              name="Cobertura"))
        f7.add_hline(y=1, line_dash="dash", line_color="black", annotation_text="1x")
        st.plotly_chart(layout(f7, "Cobertura dos dividendos pelo caixa (x)", 420, "vezes"), width="stretch")
        deficit = uso[uso.Saldo < 0]
        st.caption(f"{len(deficit)} de {len(uso)} anos com CAPEX na fonte em que dividendos + CAPEX superaram "
                   f"o caixa operacional." + (f" Maior déficit: {int(deficit.loc[deficit.Saldo.idxmin(), 'Ano'])} "
                                              f"({bi(deficit.Saldo.min())})." if len(deficit) else ""))

    st.subheader("Dividendo trimestral por pagamento")
    mostrar_split = st.checkbox("Marcar desdobramento de 1997", value=True)
    f8 = go.Figure(go.Scatter(x=div.Pagto, y=div.Valor, mode="lines+markers", line=dict(shape="hv", color=AZUL, width=1.6),
                              marker=dict(size=5), name="Dividendo (US$)"))
    if mostrar_split and ini <= 1997 <= fim:
        f8.add_vline(x=pd.Timestamp("1997-04-01").to_pydatetime(), line_dash="dot", line_color=VERMELHO,
                     annotation_text="desdobramento", annotation_position="top")
    st.plotly_chart(layout(f8, "Dividendo por pagamento (US$ por ação)", 380, "US$ por ação"), width="stretch")
    st.caption("Antes de abril/1997 os valores não estão ajustados pelo desdobramento de ações.")

# ============================================================== 4. CAPITAL E DÍVIDA
with abas[3]:
    cap = anual.dropna(subset=["PL", "DLP"]).copy()
    if cap.empty:
        st.info("Sem dados de capital no período selecionado.")
    else:
        st.subheader("Estrutura de capital")
        f9 = go.Figure()
        f9.add_trace(go.Scatter(x=cap.Ano, y=cap.PL / 1000, name="Patrimônio líquido", stackgroup="one",
                                mode="lines", line=dict(color="#9DC3E6"), fillcolor="rgba(157,195,230,0.8)"))
        f9.add_trace(go.Scatter(x=cap.Ano, y=cap.DLP / 1000, name="Dívida de longo prazo", stackgroup="one",
                                mode="lines", line=dict(color=VERMELHO), fillcolor="rgba(192,0,0,0.75)"))
        st.plotly_chart(layout(f9, "Patrimônio e dívida (áreas empilhadas), US$ bilhões", 420, "US$ bilhões"),
                        width="stretch")

        c1, c2 = st.columns(2)
        with c1:
            cap["Part"] = cap.DLP / (cap.PL + cap.DLP) * 100
            f10 = go.Figure(go.Scatter(x=cap.Ano, y=cap.Part, mode="lines+markers", line=dict(color=VERMELHO, width=2.2),
                                       fill="tozeroy", fillcolor="rgba(192,0,0,0.1)", name="% dívida"))
            st.plotly_chart(layout(f10, "Participação da dívida no capital (%)", 380, "%"), width="stretch")
        with c2:
            f11 = go.Figure(go.Bar(x=cap.Ano, y=cap.DLP / 1000, marker_color=VERMELHO, name="Dívida LP"))
            st.plotly_chart(layout(f11, "Dívida de longo prazo por ano (US$ bilhões)", 380, "US$ bilhões"),
                            width="stretch")

        st.caption(f"Dívida LP / PL: mediana de {br(cap.DLP_PL.median(), 2)}x no período; "
                   f"máximo de {br(cap.DLP_PL.max(), 2)}x em {int(cap.loc[cap.DLP_PL.idxmax(), 'Ano'])}.")

# ============================================================== 5. CRESCIMENTO
with abas[4]:
    st.subheader("Crescimento relativo (índice)")
    c1, c2 = st.columns([1, 2])
    with c1:
        base_ano = st.selectbox("Ano-base do índice (= 100)", options=anos_periodo, index=0)
    with c2:
        series_idx = st.multiselect("Séries no índice", options=SERIES_MI,
                                    default=["Receita", "FCO", "Div", "DLP"], format_func=lambda c: ROTULO_SERIE[c],
                                    key="idx")
    if series_idx:
        idx = D.indice_base(anual, series_idx, base_ano)
        f12 = go.Figure()
        for c in idx.columns:
            f12.add_trace(go.Scatter(x=idx.index, y=idx[c], name=ROTULO_SERIE[c], mode="lines",
                                     line=dict(color=CORES.get(c, AZUL), width=2.2)))
        f12.add_hline(y=100, line_color="black", line_width=.7)
        f12.update_yaxes(type="log")
        st.plotly_chart(layout(f12, f"Índice (escala log), {base_ano} = 100", 420, "índice"), width="stretch")
    else:
        st.info("Selecione séries para o índice.")

    st.subheader("Variação ano a ano")
    c3, c4 = st.columns([1, 3])
    with c3:
        var_serie = st.selectbox("Série", options=SERIES_MI, index=0, format_func=lambda c: ROTULO_SERIE[c], key="var")
    with c4:
        s = D.serie(anual, var_serie)
        vv = D.variacao_anual(s).dropna()
        f13 = go.Figure(go.Bar(x=vv.index, y=vv.values, marker_color=[VERDE if v >= 0 else VERMELHO for v in vv.values],
                               name="variação"))
        f13.add_hline(y=0, line_color="black", line_width=.7)
        st.plotly_chart(layout(f13, f"Variação anual de {ROTULO_SERIE[var_serie].lower()} (%)", 320, "%"),
                        width="stretch")
    if len(vv):
        st.caption(f"{int((vv > 0).sum())} altas e {int((vv < 0).sum())} quedas no período. "
                   f"Maior alta: {int(vv.idxmax())} ({br(vv.max(), 1)}%). "
                   f"Maior queda: {int(vv.idxmin())} ({br(vv.min(), 1)}%).")

    st.subheader("CAGR em janela escolhida")
    janela = st.slider("Janela (início e fim)", min_value=ini, max_value=fim, value=(ini, fim), key="janela")
    linhas = []
    for c in SERIES_MI + ["DPS"]:
        cg, a, z = D.cagr_periodo(D.serie(anual_full, c), janela[0], janela[1])
        linhas.append({"Série": ROTULO_SERIE[c], "Anos": f"{a}–{z}" if pd.notna(a) else "–",
                       "CAGR (% a.a.)": br(cg * 100, 2) if pd.notna(cg) else "n.a."})
    st.dataframe(pd.DataFrame(linhas), width="stretch", hide_index=True)
    st.caption("CAGR = (valor final ÷ valor inicial)^(1/anos) − 1. Janelas curtas (≤ 3 anos) são instáveis.")

# ============================================================== 6. ESTATÍSTICA
with abas[5]:
    st.subheader("Distribuição e medidas descritivas")
    opcoes = {**{c: ROTULO_SERIE[c] for c in SERIES_MI + ["DPS"]}, "Payout_num": "Payout (%)",
              "Margem": "Margem líquida", "Valor": "Dividendo trimestral (US$)"}
    var = st.selectbox("Variável", options=list(opcoes.keys()), format_func=lambda c: opcoes[c])
    if var == "Valor":
        s = div.set_index("Pagto")["Valor"].dropna().astype(float)
        unidade = "US$"
    elif var == "Payout_num":
        s = anual.set_index("Ano")["Payout_num"].dropna().astype(float) * 100
        unidade = "%"
    elif var == "Margem":
        s = anual.set_index("Ano")["Margem"].dropna().astype(float) * 100
        unidade = "%"
    else:
        s = anual.set_index("Ano")[var].dropna().astype(float)
        if var in SERIES_MI:
            s = s / 1000
            unidade = "US$ bi"
        else:
            unidade = "US$"

    if len(s) < 3:
        st.info("Poucos dados no período selecionado para estatísticas.")
    else:
        est = D.estatisticas(s)
        m1, m2 = st.columns([1, 1])
        with m1:
            tabela = pd.DataFrame({"Medida": list(est.keys()),
                                   "Valor": [("sem moda" if v is None else br(v, 0) if k == "n" else br(v, 3))
                                             if not isinstance(v, str) else v for k, v in est.items()]})
            tabela["Valor"] = tabela.apply(lambda r: "–" if r["Valor"] == "nan" else r["Valor"], axis=1)
            st.dataframe(tabela, width="stretch", hide_index=True)
            st.caption(f"Unidade: {unidade}. Desvio-padrão e variância amostrais. "
                       "Moda 'sem moda' = nenhum valor se repete.")
        with m2:
            ax_kde = np.linspace(s.min() - .1 * np.ptp(s), s.max() + .1 * np.ptp(s), 300)
            dens = gaussian_kde(s.values)(ax_kde)
            f14 = go.Figure()
            f14.add_trace(go.Histogram(x=s.values, histnorm="probability density", nbinsx=min(15, max(5, len(s) // 2)),
                                       marker_color="rgba(31,78,120,0.55)", name="histograma"))
            f14.add_trace(go.Scatter(x=ax_kde, y=dens, mode="lines", line=dict(color=VERMELHO, width=2.2), name="KDE"))
            f14.add_vline(x=est["média"], line_dash="dash", line_color="black", annotation_text="média")
            f14.add_vline(x=est["mediana"], line_dash="dot", line_color=VERDE, annotation_text="mediana")
            st.plotly_chart(layout(f14, f"Histograma e densidade ({unidade})", 360), width="stretch")

        c5, c6 = st.columns(2)
        with c5:
            f15 = go.Figure(go.Violin(y=s.values, box_visible=True, meanline_visible=True, points="all",
                                      line_color=AZUL, fillcolor="rgba(157,195,230,0.6)", name=opcoes[var]))
            st.plotly_chart(layout(f15, f"Violin ({unidade})", 380), width="stretch")
        with c6:
            f16 = go.Figure(go.Box(y=s.values, boxpoints="all", jitter=.3, pointpos=-1.6, name=opcoes[var],
                                   marker_color=AZUL, line_color=AZUL))
            st.plotly_chart(layout(f16, f"Boxplot ({unidade})", 380), width="stretch")

        st.subheader("Outliers (critério 1,5 × IQR)")
        tab_out, lo, hi = D.outliers_iqr(s)
        st.write(f"Limites: inferior **{br(lo, 2)}**, superior **{br(hi, 2)}** ({unidade}).")
        if len(tab_out):
            tab_out = tab_out.assign(Ano=tab_out.Ano.astype(str), Valor=tab_out.Valor.map(lambda v: br(v, 2)),
                                     z=tab_out.z.map(lambda v: br(v, 2)))
            st.dataframe(tab_out.rename(columns={"z": "z-score"}), width="stretch", hide_index=True)
        else:
            st.success("Nenhum outlier pelo critério do IQR neste período.")
        st.caption("Outliers são sinalizados, não removidos: em geral são eventos reais (ex.: prejuízo de 2020).")

# ============================================================== 7. QUALIDADE
with abas[6]:
    st.subheader("Completude por variável")
    cols_comp = ["Receita", "Despesas", "Lucro", "Margem", "PL", "DLP", "FCO", "Div", "DPS", "CAPEX", "Payout_num"]
    base_comp = anual.copy()
    st.dataframe(D.completude(base_comp, cols_comp), width="stretch", hide_index=True)
    st.caption("Ausências não são imputadas. Os anos ausentes refletem a cobertura de cada série na fonte. "
               "O DPS de 2000 foi preenchido pela soma dos pagamentos do próprio ano (ver relatório de tratamento).")

    st.subheader("Validações de consistência")
    val = D.validacoes(anual_full, base["div"], base["res"])
    def cor_status(v):
        if v == "OK": return "background-color: #E2EFDA"
        if v in ("Sinalizado", "VERIFICAR"): return "background-color: #FFF2CC"
        return ""
    st.dataframe(val.style.map(cor_status, subset=["Status"]), width="stretch", hide_index=True)
    st.caption("Validações sobre o período completo (1987–2022). 'Sinalizado' = inconsistência conhecida, "
               "documentada no relatório de tratamento, não corrigida.")

    st.subheader("Reservas provadas (período selecionado)")
    r = res[["Ano", "Oleo", "Gas", "LGN", "Total", "Soma", "Dif"]].rename(columns={
        "Oleo": "Óleo (MM bbl)", "Gas": "Gás (bcf)", "LGN": "LGN (MM bbl)", "Total": "Total (MM boe)",
        "Soma": "Óleo+LGN+gás/6", "Dif": "Diferença"})
    st.dataframe(r, width="stretch", hide_index=True)
    st.caption("Anos sem linha ou com células vazias na fonte aparecem em branco. Não há imputação.")

# ============================================================== 8. DADOS
with abas[7]:
    st.subheader("Base anual (período selecionado)")
    st.dataframe(anual.drop(columns=["Payout_num"], errors="ignore"), width="stretch", hide_index=True)
    st.download_button("⬇️ Baixar base anual (CSV)", data=D.tabela_csv(anual.drop(columns=["Payout_num"], errors="ignore")),
                       file_name=f"exxon_base_anual_{ini}_{fim}.csv", mime="text/csv")
    st.subheader("Dividendos trimestrais")
    dv = div[["Pagto", "Valor", "Freq", "Ano"]].copy()
    dv["Pagto"] = dv.Pagto.dt.date
    st.dataframe(dv, width="stretch", hide_index=True)
    st.download_button("⬇️ Baixar dividendos (CSV)", data=D.tabela_csv(dv),
                       file_name=f"exxon_dividendos_{ini}_{fim}.csv", mime="text/csv")

st.markdown("""
<div class="footer-line">
  <span><strong>EXXONMOBIL · FINANCIAL DASHBOARD</strong> &nbsp; Pesquisa histórica e indicadores fundamentalistas</span>
  <span>Fonte: base tratada do projeto · Valores sujeitos à cobertura histórica da planilha</span>
</div>
""", unsafe_allow_html=True)
