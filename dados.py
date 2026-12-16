"""
Camada de dados do dashboard ExxonMobil.

Lê a planilha tratada (EXXON_MOBIL_base_limpa.xlsx) e oferece funções puras para
filtros, KPIs, estatísticas, variações, CAGR, outliers e validações.
Nada aqui depende do Streamlit, o que permite testar as contas isoladamente.
"""
from __future__ import annotations

import io
from typing import Iterable

import numpy as np
import pandas as pd
from scipy import stats

ARQUIVO_PADRAO = "EXXON_MOBIL_base_limpa.xlsx"

# Nomes curtos usados no código -> rótulos legíveis para a interface
ROTULOS = {
    "Receita": "Receita",
    "Despesas": "Despesas",
    "ResOper": "Receita − Despesas",
    "Lucro": "Lucro líquido",
    "Margem": "Margem líquida",
    "PL": "Patrimônio líquido",
    "DLP": "Dívida de longo prazo",
    "DLP_PL": "Dívida LP / PL",
    "FCO": "Caixa operacional (FCO)",
    "Div": "Dividendos pagos",
    "DPS": "Dividendo por ação (US$)",
    "CAPEX": "CAPEX",
    "Payout": "Payout",
}
# Variáveis em US$ milhões (as demais são razões ou US$ por ação)
VALORES_MI = ["Receita", "Despesas", "ResOper", "Lucro", "PL", "DLP", "FCO", "Div", "CAPEX"]
ANO_MIN, ANO_MAX = 1987, 2022


# ---------------------------------------------------------------- carregamento
def _renomear_anual(df: pd.DataFrame) -> pd.DataFrame:
    df = df.rename(columns={
        "Receita menos Despesas": "ResOper", "Lucro líquido": "Lucro", "Margem líquida (%)": "Margem",
        "Patrimônio líquido": "PL", "Dívida de longo prazo": "DLP", "Dívida LP / PL (x)": "DLP_PL",
        "Fluxo de caixa operacional": "FCO", "Dividendos pagos (caixa)": "Div",
        "Payout (dividendos / lucro)": "Payout", "Dividendo por ação (US$)": "DPS", "Observações": "Obs",
    })
    # "n.s." (prejuízo) vira NaN para permitir médias e gráficos
    df["Payout_num"] = pd.to_numeric(df["Payout"], errors="coerce")
    return df


def _renomear_div(df: pd.DataFrame) -> pd.DataFrame:
    return df.rename(columns={
        "Ex-dividendo (provável)": "ExDiv", "Registro (provável)": "Registro", "Pagamento": "Pagto",
        "Declaração (provável)": "Declaracao", "Dividendo (US$)": "Valor", "Frequência": "Freq",
        "Ano de pagamento": "Ano",
    })


def _renomear_res(df: pd.DataFrame) -> pd.DataFrame:
    return df.rename(columns={
        "Óleo cru (MM barris)": "Oleo", "Gás natural (bcf)": "Gas",
        "Líquidos de gás natural (MM barris)": "LGN", "Total equivalente (MM boe)": "Total",
        "Verificação: óleo + LGN + gás/6": "Soma", "Diferença: total - componentes": "Dif",
        "Observações": "Obs",
    })


def carregar_base(origem) -> dict[str, pd.DataFrame]:
    """
    Carrega as três tabelas tratadas.
    `origem` pode ser um caminho (str/Path) ou bytes/buffer de um upload.
    """
    if isinstance(origem, (bytes, bytearray)):
        origem = io.BytesIO(origem)
    anual = _renomear_anual(pd.read_excel(origem, "Base_Anual", header=2))
    origem.seek(0) if hasattr(origem, "seek") else None
    div = _renomear_div(pd.read_excel(origem, "Dividendos_Trimestrais", header=2))
    origem.seek(0) if hasattr(origem, "seek") else None
    res = _renomear_res(pd.read_excel(origem, "Reservas_Provadas", header=2))
    anual = anual.sort_values("Ano").reset_index(drop=True)
    return {"anual": anual, "div": div.sort_values("Pagto").reset_index(drop=True), "res": res}


# ---------------------------------------------------------------- filtros
def filtrar_periodo(anual: pd.DataFrame, ini: int, fim: int) -> pd.DataFrame:
    return anual[(anual.Ano >= ini) & (anual.Ano <= fim)].copy()


def serie(anual: pd.DataFrame, col: str) -> pd.Series:
    """Série indexada por ano, sem valores ausentes."""
    return anual.set_index("Ano")[col].dropna().astype(float)


# ---------------------------------------------------------------- KPIs
def kpis(anual: pd.DataFrame, ano: int) -> dict:
    """KPIs do ano informado, com variação em relação ao ano anterior (se existir)."""
    b = anual.set_index("Ano")
    if ano not in b.index:
        raise ValueError(f"Ano {ano} fora da base")
    ant = ano - 1
    campos = {"Receita": "Receita", "Lucro": "Lucro", "Margem": "Margem", "Div": "Dividendos pagos",
              "FCO": "Caixa operacional (FCO)", "DLP_PL": "Dívida LP / PL"}
    out = {}
    for col, nome in campos.items():
        atual = b.at[ano, col]
        anterior = b.at[ant, col] if ant in b.index else np.nan
        if col == "Margem" or col == "DLP_PL":
            delta = atual - anterior if pd.notna(anterior) and pd.notna(atual) else None
        else:
            # variação percentual só faz sentido com base positiva (ex.: prejuízo não tem variação)
            ok = pd.notna(anterior) and anterior > 0 and pd.notna(atual)
            delta = (atual / anterior - 1) * 100 if ok else None
        out[nome] = {"valor": None if pd.isna(atual) else float(atual), "delta": None if delta is None else float(delta),
                     "col": col}
    return out


# ---------------------------------------------------------------- crescimento
def cagr(v0: float, v1: float, n: float) -> float:
    """Taxa de crescimento anual composta. NaN quando algum valor não é positivo ou n <= 0."""
    if any(pd.isna(x) for x in (v0, v1)) or v0 <= 0 or v1 <= 0 or n <= 0:
        return np.nan
    return (v1 / v0) ** (1 / n) - 1


def cagr_periodo(s: pd.Series, ini: int, fim: int) -> tuple[float, int, int]:
    """CAGR usando o primeiro e o último ano com dado dentro do intervalo."""
    s = s[(s.index >= ini) & (s.index <= fim)]
    if len(s) < 2:
        return np.nan, np.nan, np.nan
    a, z = int(s.index.min()), int(s.index.max())
    return cagr(s.iloc[0], s.iloc[-1], z - a), a, z


def variacao_anual(s: pd.Series) -> pd.Series:
    """Variação percentual ano a ano. Não calcula variação sobre valores não positivos."""
    prev = s.shift(1)
    v = (s / prev - 1) * 100
    return v.where(prev > 0)


def indice_base(df: pd.DataFrame, cols: Iterable[str], ano_base: int) -> pd.DataFrame:
    """Índice com ano_base = 100 para cada coluna (ignora anos sem dado)."""
    out = {}
    b = df.set_index("Ano")
    for c in cols:
        s = b[c].dropna()
        if ano_base in s.index and s.loc[ano_base] != 0:
            out[c] = s / s.loc[ano_base] * 100
    return pd.DataFrame(out)


def uso_do_caixa(anual: pd.DataFrame) -> pd.DataFrame:
    """Dividendos + CAPEX comparados ao fluxo de caixa operacional (anos com CAPEX)."""
    d = anual.dropna(subset=["CAPEX", "Div", "FCO"]).copy()
    d["Uso"] = d.Div + d.CAPEX
    d["Saldo"] = d.FCO - d.Uso
    d["Cobertura_div"] = d.FCO / d.Div
    return d[["Ano", "FCO", "Div", "CAPEX", "Uso", "Saldo", "Cobertura_div"]]


# ---------------------------------------------------------------- estatística
def estatisticas(s: pd.Series) -> dict:
    s = s.dropna().astype(float)
    n = len(s)
    if n == 0:
        return {}
    vc = s.round(6).value_counts()
    moda = vc.index[0] if vc.iloc[0] > 1 else None
    m, sd = s.mean(), s.std(ddof=1)
    q1, q3 = s.quantile([.25, .75])
    return {
        "n": n, "média": m, "mediana": s.median(), "moda": moda,
        "desvio-padrão": sd, "variância": s.var(ddof=1), "mínimo": s.min(), "Q1": q1, "Q3": q3,
        "máximo": s.max(), "IQR": q3 - q1, "CV (%)": sd / m * 100 if m else np.nan,
        "assimetria": stats.skew(s, bias=False) if n > 2 else np.nan,
        "curtose (excesso)": stats.kurtosis(s, bias=False) if n > 3 else np.nan,
    }


def outliers_iqr(s: pd.Series) -> tuple[pd.DataFrame, float, float]:
    """Outliers pelo critério de 1,5 x IQR. Devolve (tabela, limite inferior, limite superior)."""
    s = s.dropna().astype(float)
    q1, q3 = s.quantile([.25, .75])
    iqr = q3 - q1
    lo, hi = q1 - 1.5 * iqr, q3 + 1.5 * iqr
    flag = s[(s < lo) | (s > hi)]
    z = (s - s.mean()) / s.std(ddof=1)
    tab = pd.DataFrame({"Ano": flag.index, "Valor": flag.values, "z": z[flag.index].values})
    return tab, lo, hi


# ---------------------------------------------------------------- validação e qualidade
def completude(anual: pd.DataFrame, cols: Iterable[str]) -> pd.DataFrame:
    linhas = []
    for c in cols:
        s = anual.set_index("Ano")[c]
        linhas.append({"Variável": ROTULOS.get(c, c), "Válidos": int(s.notna().sum()),
                       "Ausentes": int(s.isna().sum()),
                       "Anos ausentes": ", ".join(str(int(a)) for a in s[s.isna()].index) or "–"})
    return pd.DataFrame(linhas)


def validacoes(anual: pd.DataFrame, div: pd.DataFrame, res: pd.DataFrame) -> pd.DataFrame:
    """Checagens de consistência com o resultado de cada uma."""
    out = []
    # 1) margem = lucro / receita
    m = anual.dropna(subset=["Lucro", "Receita", "Margem"])
    erro = float((m.Lucro / m.Receita - m.Margem).abs().max())
    out.append(["Margem = lucro ÷ receita", f"erro máximo {erro:.2e}", "OK" if erro < 1e-6 else "VERIFICAR"])
    # 2) lucro não deve exceder receita − despesas
    d = anual.dropna(subset=["Lucro", "ResOper"])
    viol = d.loc[d.Lucro > d.ResOper, "Ano"].astype(int).tolist()
    out.append(["Lucro ≤ receita − despesas", "anos: " + (", ".join(map(str, viol)) or "nenhum"),
                "Sinalizado" if viol else "OK"])
    # 3) DPS anual x soma dos pagamentos trimestrais do ano
    soma = div.groupby("Ano").Valor.sum()
    comp = anual.set_index("Ano")[["DPS"]].join(soma.rename("Soma"), how="inner").dropna()
    comp = comp.drop(2000, errors="ignore")  # 2000 foi preenchido com esta mesma soma: não é comparação independente
    dif = (comp.Soma - comp.DPS).round(4)
    div_anos = dif[dif.abs() > 0.005].index.astype(int).tolist()
    out.append(["DPS anual = soma trimestral (exclui 2000, preenchido)", f"{len(comp) - len(div_anos)} de {len(comp)} anos coincidem; "
                f"divergentes: {', '.join(map(str, div_anos)) or 'nenhum'}",
                "OK" if not div_anos else "Sinalizado"])
    # 4) reservas: total x componentes
    r = res.dropna(subset=["Soma", "Total"])
    dr = r.Dif.abs() > 0.5
    out.append(["Reservas: total = óleo + LGN + gás/6", f"diferença em {int(dr.sum())} de {len(r)} anos com dados completos",
                "Sinalizado" if dr.any() else "OK"])
    # 5) duplicidade em pagamentos (mesma data e valor)
    dup = int(div.duplicated(subset=["Pagto", "Valor"]).sum())
    out.append(["Pagamentos duplicados (data e valor)", str(dup), "OK" if dup == 0 else "VERIFICAR"])
    return pd.DataFrame(out, columns=["Verificação", "Resultado", "Status"])


def tabela_csv(df: pd.DataFrame) -> bytes:
    return df.to_csv(index=False, sep=";", decimal=",").encode("utf-8-sig")
