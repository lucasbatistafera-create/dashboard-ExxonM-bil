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
st.set_page_config(page_title="ExxonMobil · Dashboard", page_icon="🛢️", layout="wide")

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
    fig.update_layout(title=titulo, template=TEMPLATE, height=altura, margin=dict(l=10, r=10, t=50, b=10),
                      legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0),
                      hovermode="x unified")
    if yaxis_title:
        fig.update_yaxes(title=yaxis_title)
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
    st.header("⚙️ Controles")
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

# --------------------------------------------------------------- cabeçalho
st.title("🛢️ ExxonMobil · Painel financeiro 1987–2022")
st.markdown(f"Período selecionado: **{ini}–{fim}**. Use os controles na barra lateral para filtrar; "
            "os gráficos e indicadores se atualizam automaticamente.")

abas = st.tabs(["📊 Visão geral", "💰 Rentabilidade", "🛢️ Caixa e dividendos", "🏦 Capital e dívida",
                "📈 Crescimento", "🔬 Estatística", "🧪 Qualidade", "📋 Dados"])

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
