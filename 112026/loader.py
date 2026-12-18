# ============================================================
# loader.py — Auditoria Mensal | Transportadora Moraes e Silveira
# Base: DrgCP.xlsx (competência) — cabeçalho na linha 1
# ============================================================
import os
import pandas as pd
import numpy as np

# ---------- PARÂMETROS DO MÊS (editar aqui, só aqui) ----------
MES_FOCO = "Novembro"      # <- mudar todo mês
ANO_FOCO = 2026           # <- mudar todo ano
ARQUIVO  = os.path.join(os.path.dirname(os.path.abspath(__file__)), "DrgCP.xlsx")

# ---------- Constantes da base ----------
ORDEM_MESES = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
               "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"]
MES_NUM = {m: f"{i+1:02d}" for i, m in enumerate(ORDEM_MESES)}

COL_CATEG = "Categoria DRG CP"
COL_MASK  = "Máscara"
COL_VALOR = "Valor Original"
COL_TIPO  = "Tipo"
COL_CLI   = "Cliente/Fornecedor"

NAO_IDENTIFICADO = "NÃO IDENTIFICADO"

def carregar_base(caminho: str = None) -> pd.DataFrame:
    """Lê a DrgCP inteira (2025 + 2026) e valida consistência."""
    df = pd.read_excel(caminho or ARQUIVO, sheet_name="Sheet1", header=0)

    df["Ano"] = pd.to_numeric(df["Ano"], errors="coerce").astype("Int64")
    if df["Ano"].isna().any():
        raise ValueError("Existem linhas com Ano inválido/ausente na base.")
    if ANO_FOCO not in df["Ano"].unique():
        raise ValueError(f"Ano {ANO_FOCO} não existe na base. Anos disponíveis: "
                         f"{sorted(df['Ano'].dropna().unique())}")

    df["MesNome"] = pd.Categorical(df["MesNome"], categories=ORDEM_MESES, ordered=True)
    df["Competência"] = pd.to_datetime(df["Competência"], dayfirst=True, errors="coerce")
    df["AnoMes"] = df["Ano"].astype(str) + "-" + df["MesNome"].astype(str).map(MES_NUM)

    # Cliente: usa o campo oficial cru. Vazio ou "não identificado" permanece
    # como NÃO IDENTIFICADO de propósito — é evidência de auditoria, não erro a corrigir.
    cli = df[COL_CLI].fillna("").astype(str).str.strip()
    vazio = cli.eq("") | cli.str.upper().str.replace("Ã", "A").str.contains(
        "NAO IDENTIFICADO", na=False)
    df["Cliente"] = cli.mask(vazio, NAO_IDENTIFICADO)

    return df

def recorte_foco(df: pd.DataFrame) -> pd.DataFrame:
    """Mês/ano de referência. A base completa continua disponível fora daqui."""
    foco = df[(df["Ano"] == ANO_FOCO) & (df["MesNome"] == MES_FOCO)]
    if foco.empty:
        raise ValueError(f"Nenhum lançamento em {MES_FOCO}/{ANO_FOCO}. "
                         "Confira MES_FOCO/ANO_FOCO no topo do loader.")
    return foco

def janela_13m(df: pd.DataFrame) -> pd.DataFrame:
    """Últimos 13 meses: do mesmo mês do ano anterior até o mês de foco."""
    i = ORDEM_MESES.index(MES_FOCO)
    ini = f"{ANO_FOCO-1}-{i+1:02d}"
    fim = f"{ANO_FOCO}-{i+1:02d}"
    return df[(df["AnoMes"] >= ini) & (df["AnoMes"] <= fim)]

def top_clientes(df: pd.DataFrame, n: int = 5, categoria: str = "A",
                 apenas_receitas: bool = True) -> pd.DataFrame:
    """Top N clientes do mês de foco na Categoria, com % sobre o total.
    Clientes sem identificação aparecem como NÃO IDENTIFICADO — evidência
    de que o financeiro não está preenchendo o campo."""
    foco = recorte_foco(df)
    sub = foco[foco[COL_CATEG] == categoria]
    if apenas_receitas:
        sub = sub[sub[COL_TIPO] == "Receita"]
    tot = sub.groupby("Cliente", observed=True)[COL_VALOR].sum()
    top = tot.sort_values(ascending=False).head(n)
    out = top.to_frame("Valor").reset_index()
    out["% da Receita"] = out["Valor"] / abs(tot.sum()) * 100 if tot.sum() else np.nan
    return out

def pct_nao_identificado(df: pd.DataFrame, categoria: str = "A") -> float:
    """% das linhas do mês de foco (por valor) sem cliente identificado.
    Use no relatório para dimensionar o problema."""
    foco = recorte_foco(df)
    sub = foco[foco[COL_CATEG] == categoria]
    if sub.empty:
        return np.nan
    total = sub[COL_VALOR].sum()
    ni = sub.loc[sub["Cliente"] == NAO_IDENTIFICADO, COL_VALOR].sum()
    return ni / abs(total) * 100 if total else np.nan

def media_ano_fechada(df: pd.DataFrame, categoria: str,
                      mascara: str | None = None) -> float:
    """Média mensal de ANO_FOCO considerando apenas os meses FECHADOS."""
    sub = df[(df[COL_CATEG] == categoria) & (df["Ano"] == ANO_FOCO)]
    if mascara:
        sub = sub[sub[COL_MASK] == mascara]
    serie = sub.groupby("MesNome", observed=True)[COL_VALOR].sum()
    i = ORDEM_MESES.index(MES_FOCO)
    return serie[serie.index.isin(ORDEM_MESES[:i + 1])].mean()

def resumo_mensal(df: pd.DataFrame, col_grupo: str = COL_CATEG) -> pd.DataFrame:
    t = df.pivot_table(index="AnoMes", columns=col_grupo,
                       values=COL_VALOR, aggfunc="sum", observed=True)
    return t.sort_index()

def tabela_mascara(df: pd.DataFrame, categoria: str) -> pd.DataFrame:
    sub = df[df[COL_CATEG] == categoria]
    return sub.pivot_table(index=COL_MASK, columns="AnoMes",
                           values=COL_VALOR, aggfunc="sum", observed=True)

def comparativo(df: pd.DataFrame, categoria: str, mascara: str | None = None) -> dict:
    sub = df[df[COL_CATEG] == categoria]
    if mascara:
        sub = sub[sub[COL_MASK] == mascara]
    def total(ano, mes):
        return sub.loc[(sub["Ano"] == ano) & (sub["MesNome"] == mes), COL_VALOR].sum()
    i = ORDEM_MESES.index(MES_FOCO)
    mes_ant = ORDEM_MESES[i - 1] if i > 0 else ORDEM_MESES[-1]
    ano_ant = ANO_FOCO if i > 0 else ANO_FOCO - 1
    serie12 = sub[sub["Ano"] == ANO_FOCO].groupby("MesNome", observed=True)[COL_VALOR].sum()
    return {
        "foco":              total(ANO_FOCO, MES_FOCO),
        "mes_anterior":      total(ano_ant if i == 0 else ANO_FOCO, mes_ant),
        "mesmo_mes_ano_ant": total(ANO_FOCO - 1, MES_FOCO),
        "media_ano":         serie12.mean(),
        "desvio_padrao":     serie12.std(),
        "var_mes_ant_%":     _pct(total(ANO_FOCO, MES_FOCO),
                                  total(ano_ant if i == 0 else ANO_FOCO, mes_ant)),
        "var_ano_ant_%":     _pct(total(ANO_FOCO, MES_FOCO), total(ANO_FOCO - 1, MES_FOCO)),
    }

def _pct(atual, base):
    return np.nan if base == 0 else (atual - base) / abs(base) * 100

def analise_vertical(df: pd.DataFrame, ano: int = None, mes: str = None) -> pd.DataFrame:
    ano, mes = ano or ANO_FOCO, mes or MES_FOCO
    sub = df[(df["Ano"] == ano) & (df["MesNome"] == mes)]
    receita = sub.loc[sub[COL_CATEG] == "A", COL_VALOR].sum()
    av = sub.groupby(COL_CATEG, observed=True)[COL_VALOR].sum().to_frame("Valor")
    av["AV %"] = av["Valor"] / abs(receita) * 100 if receita else np.nan
    return av

def brl(v: float) -> str:
    s = f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"R$ {s}"