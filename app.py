import streamlit as st
import requests
import pandas as pd
import yfinance as yf
import re
import time
from datetime import datetime, date, timedelta
from io import BytesIO

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

MAPA_YF_INCOME = {
    "Total Revenue": "revenue",
    "Cost Of Revenue": "costOfRevenue",
    "Gross Profit": "grossProfit",
    "Operating Expense": "operatingExpenses",
    "Operating Income": "operatingIncome",
    "Net Income": "netIncome",
    "EBITDA": "ebitda",
}
MAPA_YF_BALANCE = {
    "Cash And Cash Equivalents": "cashAndCashEquivalents",
    "Current Assets": "totalCurrentAssets",
    "Net PPE": "propertyPlantEquipmentNet",
    "Total Assets": "totalAssets",
    "Current Liabilities": "totalCurrentLiabilities",
    "Total Debt": "totalDebt",
    "Total Liabilities Net Minority Interest": "totalLiabilities",
    "Stockholders Equity": "totalStockholdersEquity",
}
MAPA_YF_CASHFLOW = {
    "Cash Flow From Continuing Operating Activities": "netCashProvidedByOperatingActivities",
    "Operating Cash Flow": "netCashProvidedByOperatingActivities",
    "Capital Expenditure": "capitalExpenditure",
    "Free Cash Flow": "freeCashFlow",
}

# --- 1. CONFIGURAÇÃO DA PÁGINA ---
st.set_page_config(page_title="Arché", layout="wide", initial_sidebar_state="collapsed")


_CSS_TEMA_GLOBAL = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Cormorant+Garamond:wght@500;600;700&family=Inter:wght@400;500;600;700&display=swap');

:root {
  --arche-bg: #0E1117;
  --arche-panel: #161B24;
  --arche-panel-2: #1B212C;
  --arche-line: rgba(255,255,255,0.08);
  --arche-accent: #FF8A65;
  --arche-accent-2: #FF4B4B;
  --arche-gold: #FFD7A0;
  --arche-text: #E6E8EC;
  --arche-muted: #9AA0AB;
}

html, body, [data-testid="stAppViewContainer"], [data-testid="stSidebar"] {
  font-family: 'Inter', system-ui, -apple-system, sans-serif;
}
[data-testid="stAppViewContainer"] { background: var(--arche-bg); }

/* ---------- Títulos com serifa ---------- */
[data-testid="stHeading"] h1, [data-testid="stHeading"] h2, [data-testid="stHeading"] h3,
[data-testid="stMarkdownContainer"] h1,
[data-testid="stMarkdownContainer"] h2,
[data-testid="stMarkdownContainer"] h3 {
  font-family: 'Cormorant Garamond', serif !important;
  letter-spacing: 0.02em; font-weight: 700;
}
[data-testid="stHeading"] h1, [data-testid="stHeading"] h2,
[data-testid="stMarkdownContainer"] h1,
[data-testid="stMarkdownContainer"] h2 {
  background: linear-gradient(120deg, #FFFFFF 0%, var(--arche-gold) 55%, var(--arche-accent) 100%);
  -webkit-background-clip: text; background-clip: text;
  -webkit-text-fill-color: transparent;
}
[data-testid="stHeading"] h3, [data-testid="stMarkdownContainer"] h3 {
  color: var(--arche-gold); font-size: 1.5rem;
}

/* ---------- Botões ---------- */
button[kind="primary"], button[kind="primaryFormSubmit"],
[data-testid="stBaseButton-primary"], [data-testid="stBaseButton-primaryFormSubmit"],
[data-testid="stDownloadButton"] button {
  background: linear-gradient(135deg, var(--arche-accent-2) 0%, var(--arche-accent) 100%) !important;
  color: #fff !important; border: none !important; border-radius: 12px !important;
  font-weight: 700 !important; letter-spacing: 0.02em;
  box-shadow: 0 8px 24px rgba(255,75,75,0.28);
  transition: transform .2s ease, box-shadow .2s ease, filter .2s ease;
}
button[kind="primary"]:hover, [data-testid="stBaseButton-primary"]:hover,
[data-testid="stDownloadButton"] button:hover {
  transform: translateY(-2px); filter: brightness(1.06);
  box-shadow: 0 14px 34px rgba(255,138,101,0.5);
}
button[kind="secondary"], [data-testid="stBaseButton-secondary"],
[data-testid="stBaseButton-secondaryFormSubmit"] {
  background: var(--arche-panel-2) !important; color: var(--arche-text) !important;
  border: 1px solid var(--arche-line) !important; border-radius: 12px !important;
  font-weight: 600 !important;
  transition: transform .2s ease, border-color .2s ease, color .2s ease;
}
button[kind="secondary"]:hover, [data-testid="stBaseButton-secondary"]:hover {
  border-color: var(--arche-accent) !important; color: #fff !important;
  transform: translateY(-2px);
}

/* ---------- Contentores sem caixas ---------- */
[data-testid="stVerticalBlockBorderWrapper"] {
  border: none !important;
  background: transparent !important;
  border-radius: 0 !important;
}

/* ---------- Métricas (sem caixa, só tipografia) ---------- */
[data-testid="stMetricValue"] { font-weight: 700; }
[data-testid="stMetricDelta"] { font-weight: 600; }
[data-testid="stMetricLabel"] { color: var(--arche-muted); }

/* ---------- Separadores (tabs) ---------- */
[data-baseweb="tab-list"] {
  border-bottom: 1px solid var(--arche-line);
  gap: 0.25rem; flex-wrap: wrap; row-gap: 0.2rem;
}
button[data-baseweb="tab"] {
  padding: 0.55rem 0.95rem !important;
  border-radius: 10px 10px 0 0 !important;
  color: var(--arche-muted) !important;
  font-weight: 600 !important; white-space: nowrap;
  transition: color .2s ease, background .2s ease;
}
button[data-baseweb="tab"]:hover {
  color: var(--arche-text) !important;
  background: rgba(255,255,255,0.04) !important;
}
[data-baseweb="tab-highlight"], [data-baseweb="tab-border"] {
  background-color: var(--arche-accent) !important;
}
button[data-baseweb="tab"][aria-selected="true"] { color: var(--arche-accent) !important; }

/* ---------- Inputs ---------- */
[data-baseweb="input"], [data-baseweb="base-input"], [data-baseweb="select"] > div {
  border-radius: 10px !important;
}

/* ---------- Barra de progresso ---------- */
[data-testid="stProgress"] div[role="progressbar"] > div {
  background: linear-gradient(90deg, var(--arche-accent-2), var(--arche-accent)) !important;
}

/* ---------- Sidebar ---------- */
[data-testid="stSidebar"] { background: #0B0E14; border-right: 1px solid var(--arche-line); }

/* ---------- Links ---------- */
[data-testid="stMarkdownContainer"] a, [data-testid="stMarkdownContainer"] a:visited {
  color: var(--arche-accent); text-decoration: none;
}
[data-testid="stMarkdownContainer"] a:hover { color: var(--arche-gold); }

/* ---------- Scrollbar ---------- */
::-webkit-scrollbar { width: 10px; height: 10px; }
::-webkit-scrollbar-thumb { background: #2A303C; border-radius: 8px; }
::-webkit-scrollbar-thumb:hover { background: #39404E; }
</style>
"""


def _inject_estilos(modo="wizard"):
    """Tema global Arché + ajustes de largura/sidebar por modo."""
    st.markdown(_CSS_TEMA_GLOBAL, unsafe_allow_html=True)
    ocultar_sidebar = modo in ("welcome", "wizard")
    largura = {"welcome": "58rem", "wizard": "54rem", "analise": "90rem"}.get(modo, "100%")
    sidebar_css = (
        "section[data-testid='stSidebar'] { display: none !important; }"
        if ocultar_sidebar else ""
    )
    st.markdown(
        f"<style>{sidebar_css}"
        f".block-container {{ max-width: {largura}; margin: 0 auto; }}</style>",
        unsafe_allow_html=True,
    )


WIZARD_PASSOS = [
    {"id": 1, "titulo": "Empresa", "descricao": "Ticker e período de análise"},
    {"id": 2, "titulo": "Histórico", "descricao": "Demonstrações financeiras"},
    {"id": 3, "titulo": "Parâmetros", "descricao": "WACC, CAPM e valor terminal"},
    {"id": 4, "titulo": "Projeção", "descricao": "Premissas para os próximos 5 anos"},
]


def _render_cabecalho_passo(passo_atual):
    passo = WIZARD_PASSOS[passo_atual - 1]
    st.caption(f"Passo {passo_atual} de {len(WIZARD_PASSOS)}")
    st.subheader(passo["titulo"])
    st.caption(passo["descricao"])


def _render_wizard_progresso(passo_atual):
    st.progress(passo_atual / len(WIZARD_PASSOS))
    cols = st.columns(len(WIZARD_PASSOS))
    for col, passo in zip(cols, WIZARD_PASSOS):
        pid = passo["id"]
        with col:
            if pid < passo_atual:
                st.markdown(f"✓ **{passo['titulo']}**")
            elif pid == passo_atual:
                st.markdown(f"**→ {passo['titulo']}**")
            else:
                st.markdown(f"{pid}. {passo['titulo']}")
            st.caption(passo["descricao"])


INPUTS_DEFAULTS = {
    "rf_pct": 0.0,
    "erp_pct": 0.0,
    "beta": 0.0,
    "kd_pretax_pct": 0.0,
    "tax_rate_pct": 0.0,
    "market_cap_m": 0.0,
    "debt_m": 0.0,
    "terminal_ev_ebitda": 0.0,
    "perpetual_g_pct": 2.5,
    "diluted_shares_m": 0.0,
    "cash_m": 0.0,
    "rev_growth_pct": 0.0,
    "ebitda_margin_pct": 0.0,
}

PEERS_PADRAO = ["UL", "KMB", "CL", "CHD"]

URL_TNX = "https://finance.yahoo.com/quote/%5ETNX/"
URL_DAMODARAN_ERP = "https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/implpr.html"
URL_DAMODARAN_HOME = "http://damodaran.com/"
URL_DAMODARAN_ERP_XLSX = "https://pages.stern.nyu.edu/~adamodar/pc/implprem/ERPbymonth.xlsx"

FONTES_INPUTS = [
    ("Risk-free rate (rf)", "US 10Y Treasury", "https://home.treasury.gov/resource-center/data-chart-center/interest-rates/"),
    ("Equity Risk Premium (ERP)", "Damodaran Implied ERP", URL_DAMODARAN_ERP),
    ("Beta (5Y monthly)", "Yahoo Finance", "https://finance.yahoo.com/quote/{t}/key-statistics/"),
    ("Pre-tax cost of debt (kD)", "finbox", "https://finbox.com/"),
    ("Tax Rate", "Taxa média efetiva do setor", None),
    ("Market Cap (USD m)", "Yahoo Finance", "https://finance.yahoo.com/quote/{t}/"),
    ("Debt (USD m)", "Annual Report / 10-K", "https://www.sec.gov/cgi-bin/browse-edgar?action=getcompany&CIK=0000080424&type=10-K"),
    ("Terminal EV/EBITDA multiple", "Yahoo Finance — EV/EBITDA corrente", None),
    ("Perpetual growth rate (g)", "Inflação + PIB longo prazo", None),
    ("Diluted shares (millions)", "Annual Report / 10-K", "https://www.sec.gov/cgi-bin/browse-edgar?action=getcompany&CIK=0000080424&type=10-K"),
    ("Cash + Marketable Sec (USD m)", "Annual Report / 10-K", None),
]


def obter_links_fonte(ticker):
    """Devolve links clicáveis para as fontes Yahoo Finance."""
    t = ticker.upper()
    return [
        ("Yahoo Finance — Demonstração de Resultados", f"https://finance.yahoo.com/quote/{t}/financials/"),
        ("Yahoo Finance — Balanço", f"https://finance.yahoo.com/quote/{t}/balance-sheet/"),
        ("Yahoo Finance — Fluxo de Caixa", f"https://finance.yahoo.com/quote/{t}/cash-flow/"),
    ]


def obter_links_fonte_sis(ticker):
    """Devolve links clicáveis para as fontes usadas na aba SI's."""
    t = ticker.upper()
    return [
        ("Yahoo Finance — Resumo", f"https://finance.yahoo.com/quote/{t}/"),
        ("Yahoo Finance — Histórico de Preços", f"https://finance.yahoo.com/quote/{t}/history/"),
    ]


NOMES_RUBRICAS = {
    "revenue": "Receita",
    "costOfRevenue": "Custo das Vendas",
    "grossProfit": "Resultado Bruto",
    "operatingExpenses": "Gastos Operacionais",
    "operatingIncome": "Resultado Operacional (EBIT)",
    "netIncome": "Resultado Líquido",
    "ebitda": "EBITDA",
    "cashAndCashEquivalents": "Caixa e Equivalentes",
    "totalCurrentAssets": "Ativo Corrente",
    "propertyPlantEquipmentNet": "Ativos Fixos Tangíveis Líquidos",
    "totalAssets": "Ativo Total",
    "totalCurrentLiabilities": "Passivo Corrente",
    "totalDebt": "Dívida Total",
    "totalLiabilities": "Passivo Total",
    "totalStockholdersEquity": "Capital Próprio",
    "netCashProvidedByOperatingActivities": "Cash Flow Operacional (CFO)",
    "capitalExpenditure": "CapEx",
    "freeCashFlow": "Free Cash Flow (FCF)",
}


FOLHAS_EXCEL = [
    "Parâmetros", "Histórico", "Concorrência", "Pressupostos da Projeção",
    "Projeção", "DCF", "Sensibilidade", "Múltiplos", "Resumo",
]


INPUTS_VERSION = 7
SYNC_GEN_KEY = "inputs_sync_generation"


ANOS_ANALISE_DEFAULT = 4
ANOS_ANALISE_MIN = 1
# O Yahoo Finance (fonte gratuita) só disponibiliza ~4 anos de demonstrações anuais.
ANOS_ANALISE_MAX = 4


def _clamp_anos(n_anos):
    """Garante que o nº de anos fica dentro dos limites suportados."""
    try:
        n = int(n_anos)
    except (TypeError, ValueError):
        n = ANOS_ANALISE_DEFAULT
    return max(ANOS_ANALISE_MIN, min(ANOS_ANALISE_MAX, n))


def _intervalo_por_anos(n_anos):
    """Devolve (data_inicio, data_fim) para os últimos N anos a partir de hoje."""
    hoje = date.today()
    n = int(n_anos)
    try:
        inicio = hoje.replace(year=hoje.year - n)
    except ValueError:
        # 29 de fevereiro em ano não bissexto.
        inicio = hoje - timedelta(days=n * 365)
    return inicio, hoje


def _intervalo_analise_default():
    return _intervalo_por_anos(ANOS_ANALISE_DEFAULT)


def filtrar_ultimos_anos(df, n_anos):
    """Mantém apenas os N anos fiscais mais recentes (do mais recente para trás)."""
    if df is None or df.empty:
        return df
    anos = sorted(
        (col for col in df.columns if str(col).isdigit()),
        key=lambda x: int(x),
    )
    if not anos:
        return pd.DataFrame()
    n = int(n_anos)
    selecionados = anos[-n:] if n > 0 else anos
    return df[selecionados]


def _formatar_intervalo(data_inicio, data_fim):
    return f"{data_inicio.strftime('%d/%m/%Y')} – {data_fim.strftime('%d/%m/%Y')}"


def _inicializar_inputs():
    if st.session_state.get("inputs_version") != INPUTS_VERSION:
        restaurar_defaults_inputs()
        st.session_state["inputs_version"] = INPUTS_VERSION
    else:
        for chave, valor in INPUTS_DEFAULTS.items():
            st.session_state.setdefault(chave, valor)
    for chave in list(st.session_state.keys()):
        if chave.endswith("_slider"):
            del st.session_state[chave]


def restaurar_defaults_inputs():
    for chave, valor in INPUTS_DEFAULTS.items():
        st.session_state[chave] = valor
    # Remove chaves de widgets para que voltem a refletir os defaults.
    for chave in list(st.session_state.keys()):
        if chave.endswith("_slider") or chave.startswith(("param_", "proj_")):
            del st.session_state[chave]
        if chave.endswith("_sync"):
            del st.session_state[chave]
    for chave in (
        "inputs_fontes", "inputs_autofill_ticker", "inputs_autofill_em",
        "terminal_corrente_ticker", "df_inputs", "df_proj",
        "fonte_dados", "fonte_links", "metricas_valuation", "ticker_ativo",
        "df_inputs_full", "data_inicio", "data_fim", "intervalo_versao", "intervalo_aplicado",
        "wizard_step", "wizard_completo", "n_anos_analise", "wizard_n_anos", "sidebar_n_anos",
        "proj_assumicoes", "proj_assumicoes_token",
    ):
        st.session_state.pop(chave, None)


def calcular_metricas_valuation():
    rf = float(st.session_state.rf_pct) / 100
    erp = float(st.session_state.erp_pct) / 100
    beta = float(st.session_state.beta)
    kd_pretax = float(st.session_state.kd_pretax_pct) / 100
    tax_rate = float(st.session_state.tax_rate_pct) / 100
    market_cap = float(st.session_state.market_cap_m)
    debt = float(st.session_state.debt_m)

    ke = rf + beta * erp
    kd_after = kd_pretax * (1 - tax_rate)
    total_capital = market_cap + debt
    we = market_cap / total_capital if total_capital else 0
    wd = debt / total_capital if total_capital else 0
    wacc = we * ke + wd * kd_after

    return {
        "Cost of Equity (kE)": ke,
        "After-tax cost of debt": kd_after,
        "Total Capital": total_capital,
        "Weight of Equity (wE)": we,
        "Weight of Debt (wD)": wd,
        "WACC": wacc,
    }


def _calcular_wacc_com_rf(rf_frac):
    """WACC para um valor de taxa sem risco (rf), mantendo os restantes pressupostos."""
    erp = float(st.session_state.erp_pct) / 100
    beta = float(st.session_state.beta)
    kd_pretax = float(st.session_state.kd_pretax_pct) / 100
    tax_rate = float(st.session_state.tax_rate_pct) / 100
    market_cap = float(st.session_state.market_cap_m)
    debt = float(st.session_state.debt_m)
    ke = float(rf_frac) + beta * erp
    kd_after = kd_pretax * (1 - tax_rate)
    total_capital = market_cap + debt
    we = market_cap / total_capital if total_capital else 0
    wd = debt / total_capital if total_capital else 0
    return we * ke + wd * kd_after



CAMPOS_MANUAIS = {
    "perpetual_g_pct": {
        "fonte": "Premissa macro",
        "url": None,
        "nota": "Inflação + PIB longo prazo",
    },
}

CAMPOS_MERCADO = {
    "rf_pct": ("Yahoo Finance — ^TNX", URL_TNX, "Rendibilidade da Obrigação do Tesouro dos EUA a 10 anos"),
    "erp_pct": ("Damodaran — Implied ERP", URL_DAMODARAN_ERP, "Prémio de risco acionista"),
}

CAMPOS_TICKER = {
    "beta": ("Yahoo Finance — Key Statistics", "key-statistics"),
    "market_cap_m": ("Yahoo Finance — Resumo", ""),
    "debt_m": ("Yahoo Finance — Balanço", "balance-sheet"),
    "cash_m": ("Yahoo Finance — Balanço", "balance-sheet"),
    "diluted_shares_m": ("Yahoo Finance — Key Statistics", "key-statistics"),
    "kd_pretax_pct": ("Yahoo Finance — calculado", "financials"),
    "tax_rate_pct": ("Yahoo Finance — calculado", "financials"),
    "terminal_ev_ebitda": ("Yahoo Finance — EV/EBITDA", "key-statistics"),
    "rev_growth_pct": ("Yahoo Finance — histórico", "financials"),
    "ebitda_margin_pct": ("Yahoo Finance — histórico", "financials"),
}


def _url_yahoo_ticker(ticker, pagina=""):
    base = f"https://finance.yahoo.com/quote/{ticker.upper()}/"
    return base + (f"{pagina}/" if pagina else "")


def _garantir_metadados_manuais():
    fontes = st.session_state.setdefault("inputs_fontes", {})
    for chave, ref in CAMPOS_MANUAIS.items():
        if chave not in fontes:
            fontes[chave] = _meta_input(
                None, "manual", ref["fonte"], ref["url"], nota=ref["nota"],
            )
    st.session_state["inputs_fontes"] = fontes


def _meta_pendente(chave, ticker):
    if chave in CAMPOS_MERCADO:
        fonte, url, nota = CAMPOS_MERCADO[chave]
        return _meta_input(
            None, "pendente", fonte, url,
            nota="Clica «Carregar dados» na barra lateral",
        )
    if chave not in CAMPOS_TICKER:
        return None
    fonte, pagina = CAMPOS_TICKER[chave]
    return _meta_input(
        None, "pendente", fonte,
        _url_yahoo_ticker(ticker, pagina),
        nota="Clica «Carregar dados» na barra lateral",
    )


def _obter_meta_campo(chave, ticker):
    fontes = st.session_state.get("inputs_fontes", {})
    if chave in fontes:
        return fontes[chave]
    if chave in CAMPOS_MANUAIS:
        ref = CAMPOS_MANUAIS[chave]
        return _meta_input(None, "manual", ref["fonte"], ref["url"], nota=ref["nota"])
    if chave in CAMPOS_MERCADO or chave in CAMPOS_TICKER:
        return _meta_pendente(chave, ticker)
    return None


def _meta_input(valor, tipo, fonte, url=None, data_ref=None, nota=None):
    return {
        "valor": valor,
        "tipo": tipo,
        "fonte": fonte,
        "url": url,
        "data_ref": data_ref or datetime.now().strftime("%Y-%m-%d"),
        "nota": nota,
    }


def _yf_valor_recente(df, nomes_possiveis):
    if df is None or df.empty:
        return None, None
    for nome in nomes_possiveis:
        if nome not in df.index:
            continue
        serie = df.loc[nome].dropna().sort_index(ascending=False)
        if serie.empty:
            continue
        data_ref = pd.Timestamp(serie.index[0]).strftime("%Y-%m-%d")
        return float(serie.iloc[0]), data_ref
    return None, None


@st.cache_data(ttl=3600)
def fetch_damodaran_erp():
    """
    Implied ERP mensal do Damodaran.
    Fonte primária: ERPbymonth.xlsx (Trailing 12m, sustainable payout).
    Fallback: scrape da homepage damodaran.com.
    """
    coluna_erp = "ERP (T12 m with sustainable payout)"
    try:
        response = requests.get(URL_DAMODARAN_ERP_XLSX, timeout=30)
        response.raise_for_status()
        df = pd.read_excel(BytesIO(response.content), sheet_name=0)
        df = df.dropna(subset=["Start of month"])
        if coluna_erp not in df.columns or df.empty:
            raise ValueError("Coluna ERP não encontrada no xlsx")

        ultima = df.iloc[-1]
        erp_decimal = float(ultima[coluna_erp])
        data_ref = pd.Timestamp(ultima["Start of month"]).strftime("%Y-%m-%d")
        return (
            erp_decimal * 100,
            data_ref,
            "Damodaran — ERPbymonth.xlsx",
            URL_DAMODARAN_ERP_XLSX,
            "ERP (T12 m with sustainable payout)",
        )
    except Exception:
        pass

    try:
        response = requests.get(URL_DAMODARAN_HOME, timeout=30)
        response.raise_for_status()
        texto = re.sub(r"<[^>]+>", " ", response.text)
        texto = re.sub(r"\s+", " ", texto)
        match = re.search(
            r"Implied ERP on ([A-Za-z]+ \d+, \d{4})\s*=\s*([\d.\s]+)\s*%\s*"
            r"\(Trailing 12 month, with adjusted payout\)",
            texto,
            re.I,
        )
        if match:
            data_str = match.group(1)
            erp = float(match.group(2).replace(" ", ""))
            try:
                data_ref = datetime.strptime(data_str, "%B %d, %Y").strftime("%Y-%m-%d")
            except ValueError:
                data_ref = data_str
            return (
                erp,
                data_ref,
                "Damodaran.com — homepage",
                URL_DAMODARAN_HOME,
                "Trailing 12 month, with adjusted payout",
            )
    except Exception:
        pass

    return None, None, None, None, None


@st.cache_data(ttl=3600)
def fetch_rf_treasury():
    """US 10Y Treasury yield via Yahoo Finance (^TNX)."""
    hist = yf.Ticker("^TNX").history(period="10d")
    if hist.empty:
        return None, None
    data_ref = pd.Timestamp(hist.index[-1]).strftime("%Y-%m-%d")
    return float(hist["Close"].iloc[-1]), data_ref


@st.cache_data(ttl=3600)
def fetch_inputs_autofill(ticker_symbol):
    """
    Obtém valores autofilláveis e sugestões com metadados de fonte.
    Devolve dict[chave] -> meta.
    """
    t = ticker_symbol.upper()
    out = {}

    rf, rf_data = fetch_rf_treasury()
    if rf is not None:
        out["rf_pct"] = _meta_input(
            rf, "auto", "Yahoo Finance — ^TNX", URL_TNX, rf_data,
            "Rendibilidade da Obrigação do Tesouro dos EUA a 10 anos",
        )

    erp, erp_data, erp_fonte, erp_url, erp_nota = fetch_damodaran_erp()
    if erp is not None:
        out["erp_pct"] = _meta_input(
            erp, "auto", erp_fonte, erp_url, erp_data, erp_nota,
        )

    try:
        dados = yf.Ticker(t)
        info = dados.info or {}
        fin = dados.financials
        bs = dados.balance_sheet
    except Exception:
        return out

    if info.get("beta") is not None:
        out["beta"] = _meta_input(
            float(info["beta"]), "auto",
            "Yahoo Finance — Key Statistics",
            f"https://finance.yahoo.com/quote/{t}/key-statistics/",
            nota="Beta a 5 anos (mensal)",
        )

    if info.get("marketCap"):
        out["market_cap_m"] = _meta_input(
            float(info["marketCap"]) / 1_000_000, "auto",
            "Yahoo Finance — Resumo",
            f"https://finance.yahoo.com/quote/{t}/",
            nota="Capitalização Bolsista (USD m)",
        )

    shares = info.get("impliedSharesOutstanding") or info.get("sharesOutstanding")
    if shares:
        out["diluted_shares_m"] = _meta_input(
            float(shares) / 1_000_000, "auto",
            "Yahoo Finance — Key Statistics",
            f"https://finance.yahoo.com/quote/{t}/key-statistics/",
            nota="Ações em circulação (milhões)",
        )

    debt_val, debt_data = _yf_valor_recente(bs, ["Total Debt"])
    if not debt_val and info.get("totalDebt"):
        debt_val = float(info["totalDebt"])
        debt_data = datetime.now().strftime("%Y-%m-%d")
    if debt_val:
        out["debt_m"] = _meta_input(
            debt_val / 1_000_000, "auto",
            "Yahoo Finance — Balanço",
            f"https://finance.yahoo.com/quote/{t}/balance-sheet/",
            debt_data, "Dívida Total (USD m)",
        )

    cash_val, cash_data = _yf_valor_recente(
        bs,
        [
            "Cash Cash Equivalents And Short Term Investments",
            "Cash And Cash Equivalents",
        ],
    )
    if cash_val:
        out["cash_m"] = _meta_input(
            cash_val / 1_000_000, "auto",
            "Yahoo Finance — Balanço",
            f"https://finance.yahoo.com/quote/{t}/balance-sheet/",
            cash_data, "Caixa + investimentos de curto prazo (USD m)",
        )

    tax_prov, tax_data = _yf_valor_recente(fin, ["Tax Provision"])
    pretax, _ = _yf_valor_recente(fin, ["Pretax Income"])
    if tax_prov and pretax and pretax != 0:
        tax_val = abs(tax_prov) / abs(pretax) * 100
        out["tax_rate_pct"] = _meta_input(
            tax_val, "auto",
            "Yahoo Finance — Demonstração de Resultados (calculado)",
            f"https://finance.yahoo.com/quote/{t}/financials/",
            tax_data, "Imposto Apurado ÷ Resultado Antes de Impostos",
        )

    interest, int_data = _yf_valor_recente(
        fin, ["Interest Expense", "Interest Expense Non Operating"],
    )
    debt_for_kd = debt_val or (info.get("totalDebt") if info.get("totalDebt") else None)
    if interest and debt_for_kd and debt_for_kd > 0:
        kd_pct = abs(interest) / abs(debt_for_kd) * 100
        out["kd_pretax_pct"] = _meta_input(
            kd_pct, "auto",
            "Yahoo Finance — Demonstração de Resultados + Balanço (calculado)",
            f"https://finance.yahoo.com/quote/{t}/financials/",
            int_data, "Gastos com Juros ÷ Dívida Total",
        )

    revenue, _ = _yf_valor_recente(fin, ["Total Revenue"])
    ebit, ebit_data = _yf_valor_recente(fin, ["Operating Income"])
    if revenue and ebit and revenue != 0:
        out["ebitda_margin_pct"] = _meta_input(
            ebit / revenue * 100, "sugestao",
            "Yahoo Finance — Demonstração de Resultados (histórico)",
            f"https://finance.yahoo.com/quote/{t}/financials/",
            ebit_data, "Resultado Operacional ÷ Receita (ano fiscal mais recente)",
        )

    if fin is not None and not fin.empty and "Total Revenue" in fin.index:
        receitas = fin.loc["Total Revenue"].dropna().sort_index(ascending=False)
        if len(receitas) >= 2:
            rev_atual = float(receitas.iloc[0])
            rev_anterior = float(receitas.iloc[1])
            if rev_anterior != 0:
                growth = (rev_atual / rev_anterior - 1) * 100
                rev_data = pd.Timestamp(receitas.index[0]).strftime("%Y-%m-%d")
                out["rev_growth_pct"] = _meta_input(
                    growth, "sugestao",
                    "Yahoo Finance — Demonstração de Resultados (histórico)",
                    f"https://finance.yahoo.com/quote/{t}/financials/",
                    rev_data, "Crescimento homólogo da receita",
                )

    corrente = fetch_ev_ebitda_corrente(t)
    if corrente is not None:
        out["terminal_ev_ebitda"] = _meta_input(
            round(corrente, 2), "auto",
            "Yahoo Finance — EV/EBITDA corrente",
            _url_yahoo_ticker(t, "key-statistics"),
            nota="Múltiplo de mercado atual (momento da consulta)",
        )

    return out


@st.cache_data(ttl=3600)
def fetch_ev_ebitda_corrente(ticker_symbol):
    ev = yf.Ticker(ticker_symbol).info.get("enterpriseToEbitda")
    return float(ev) if ev else None


def _atribuir_input(chave, valor):
    """Atribui valor ao input — separado dos widgets para permitir autofill."""
    if valor is not None:
        st.session_state[chave] = valor


def _coluna_ano_yf(df_yf, ano):
    if df_yf is None or df_yf.empty:
        return None
    alvo = int(ano)
    for col in df_yf.columns:
        if pd.Timestamp(col).year == alvo:
            return col
    return None


def _calcular_tax_kd_do_intervalo(ticker, ano_fiscal, fontes, fonte_dados):
    """Tax rate e kD do último ano fiscal dentro do intervalo."""
    t = ticker.upper()
    url_fin = f"https://finance.yahoo.com/quote/{t}/financials/"
    url_bs = f"https://finance.yahoo.com/quote/{t}/balance-sheet/"
    ref = f"FY{ano_fiscal}"

    try:
        dados = yf.Ticker(t)
        fin = dados.financials
        bs = dados.balance_sheet
    except Exception:
        return

    col_fin = _coluna_ano_yf(fin, ano_fiscal)
    col_bs = _coluna_ano_yf(bs, ano_fiscal)
    if col_fin is None:
        return

    if "Tax Provision" in fin.index and "Pretax Income" in fin.index:
        tax = fin.loc["Tax Provision", col_fin]
        pretax = fin.loc["Pretax Income", col_fin]
        if pd.notna(tax) and pd.notna(pretax) and pretax != 0:
            tax_val = abs(float(tax)) / abs(float(pretax)) * 100
            _atribuir_input("tax_rate_pct", tax_val)
            fontes["tax_rate_pct"] = _meta_input(
                tax_val, "auto",
                f"{fonte_dados} — Demonstração de Resultados ({ref})",
                url_fin, ref, "Tax Provision ÷ Pretax Income",
            )

    interest = None
    for nome in ["Interest Expense", "Interest Expense Non Operating"]:
        if nome in fin.index:
            val = fin.loc[nome, col_fin]
            if pd.notna(val):
                interest = float(val)
                break

    debt = None
    if col_bs is not None and "Total Debt" in bs.index:
        val = bs.loc["Total Debt", col_bs]
        if pd.notna(val):
            debt = float(val)

    if interest and debt and debt > 0:
        kd_val = abs(interest) / abs(debt) * 100
        _atribuir_input("kd_pretax_pct", kd_val)
        fontes["kd_pretax_pct"] = _meta_input(
            kd_val, "auto",
            f"{fonte_dados} — D.R. + Balanço ({ref})",
            url_fin, ref, "Interest Expense ÷ Total Debt",
        )


def _enriquecer_autofill_historico(ticker, df_hist, fonte_dados, fontes):
    """Calcula parâmetros a partir das demonstrações já carregadas."""
    if df_hist is None or df_hist.empty:
        return

    t = ticker.upper()
    anos = sorted(
        df_hist.columns,
        key=lambda x: int(x) if str(x).isdigit() else 0,
    )
    ultimo = anos[-1]
    url_bs = f"https://finance.yahoo.com/quote/{t}/balance-sheet/"
    url_fin = f"https://finance.yahoo.com/quote/{t}/financials/"

    debt_hist = obter_rubrica(df_hist, ["Dívida Total", "Total Debt"], ultimo)
    if debt_hist:
        valor = debt_hist / 1_000_000
        _atribuir_input("debt_m", valor)
        fontes["debt_m"] = _meta_input(
            valor, "auto",
            f"{fonte_dados} — Balanço",
            url_bs, f"FY{ultimo}", "Dívida Total (demonstrações carregadas)",
        )

    cash_hist = obter_rubrica(df_hist, ["Caixa e Equivalentes", "Cash and Cash Equivalents"], ultimo)
    if cash_hist:
        valor = cash_hist / 1_000_000
        _atribuir_input("cash_m", valor)
        fontes["cash_m"] = _meta_input(
            valor, "auto",
            f"{fonte_dados} — Balanço",
            url_bs, f"FY{ultimo}", "Caixa e Equivalentes",
        )

    revenue = obter_rubrica(df_hist, ["Receita", "Revenue"], ultimo)
    ebit = obter_rubrica(
        df_hist,
        ["Resultado Operacional (EBIT)", "Operating Income (EBIT)", "Operating Income"],
        ultimo,
    )
    if revenue and ebit and revenue != 0:
        margin = ebit / revenue * 100
        _atribuir_input("ebitda_margin_pct", margin)
        fontes["ebitda_margin_pct"] = _meta_input(
            margin, "auto",
            f"{fonte_dados} — Demonstração de Resultados (histórico)",
            url_fin, f"FY{ultimo}", "Resultado Operacional ÷ Receita",
        )

    if len(anos) >= 2:
        rev_curr = obter_rubrica(df_hist, ["Receita", "Revenue"], anos[-1])
        rev_prev = obter_rubrica(df_hist, ["Receita", "Revenue"], anos[-2])
        if rev_prev and rev_prev != 0:
            growth = (rev_curr / rev_prev - 1) * 100
            _atribuir_input("rev_growth_pct", growth)
            fontes["rev_growth_pct"] = _meta_input(
                growth, "auto",
                f"{fonte_dados} — Demonstração de Resultados (histórico)",
                url_fin, f"FY{anos[-1]}", "Crescimento homólogo da receita",
            )

    _calcular_tax_kd_do_intervalo(ticker, ultimo, fontes, fonte_dados)


CAMPOS_PROJECAO = ["rev_growth_pct", "ebitda_margin_pct"]


def atualizar_parametros_intervalo(ticker, df_hist, fonte_dados="Yahoo Finance"):
    """Atualiza parâmetros dependentes do intervalo — sem repor snapshot Yahoo."""
    if df_hist is None or df_hist.empty:
        return
    fontes = st.session_state.get("inputs_fontes", {})
    _enriquecer_autofill_historico(ticker, df_hist, fonte_dados, fontes)
    st.session_state["inputs_fontes"] = fontes
    st.session_state["intervalo_versao"] = st.session_state.get("intervalo_versao", 0) + 1
    _bump_inputs_sync_generation()
    _sincronizar_widgets_parametros(_chaves_parametros())
    _sincronizar_widgets_parametros(CAMPOS_PROJECAO, prefix="proj")


def aplicar_autofill(ticker, df_hist=None, fonte_dados="Yahoo Finance"):
    """Preenche inputs fiáveis e guarda metadados de fonte para a UI."""
    metas = fetch_inputs_autofill(ticker)
    fontes = {}
    for chave, ref in CAMPOS_MANUAIS.items():
        fontes[chave] = _meta_input(
            None, "manual", ref["fonte"], ref["url"], nota=ref["nota"],
        )

    for chave, meta in metas.items():
        fontes[chave] = meta
        if meta["tipo"] in ("auto", "sugestao") and meta.get("valor") is not None:
            _atribuir_input(chave, meta["valor"])

    _enriquecer_autofill_historico(ticker, df_hist, fonte_dados, fontes)

    st.session_state["inputs_fontes"] = fontes
    st.session_state["inputs_autofill_ticker"] = ticker.upper()
    st.session_state["inputs_autofill_em"] = datetime.now().strftime("%Y-%m-%d %H:%M")
    _bump_inputs_sync_generation()
    _sincronizar_widgets_parametros(_chaves_parametros())
    _sincronizar_widgets_parametros(CAMPOS_PROJECAO, prefix="proj")


def preencher_inputs_automaticos(ticker, df_hist=None, fonte_dados="Yahoo Finance"):
    aplicar_autofill(ticker, df_hist, fonte_dados)


def _badge_fonte(tipo):
    estilos = {
        "auto": ("Automático", "#1a4d2e"),
        "calculado": ("Calculado", "#1a3d4d"),
        "sugestao": ("Sugestão", "#4d3d1a"),
        "manual": ("Manual", "#3d3d3d"),
        "pendente": ("Por carregar", "#4d2d1a"),
    }
    texto, cor = estilos.get(tipo, ("—", "#2d2d2d"))
    return (
        f'<span style="background:{cor};color:#e8eef7;padding:2px 8px;'
        f'border-radius:4px;font-size:0.72rem;font-weight:600;">{texto}</span>'
    )


def _html_fonte_inline(chave, ticker):
    """Badge + link + notas numa única linha compacta."""
    meta = _obter_meta_campo(chave, ticker)
    if not meta:
        return "—"

    partes = [_badge_fonte(meta["tipo"])]
    if meta.get("url"):
        partes.append(
            f'<a href="{meta["url"]}" target="_blank" rel="noopener noreferrer" '
            f'style="color:#6eb6ff;text-decoration:none;font-size:0.85rem;">'
            f'{meta["fonte"]}</a>'
        )
    else:
        partes.append(
            f'<span style="color:#b0b8c4;font-size:0.85rem;">{meta["fonte"]}</span>'
        )

    extras = []
    if meta.get("data_ref"):
        extras.append(meta["data_ref"])
    if meta.get("nota"):
        extras.append(meta["nota"])
    if extras:
        partes.append(
            f'<span style="color:#888;font-size:0.72rem;">· {" · ".join(extras)}</span>'
        )

    return " ".join(partes)


def _render_linha_fonte(chave, ticker):
    """Origem completa (com botão Aplicar) — usada na aba Projeção."""
    meta = _obter_meta_campo(chave, ticker)
    if not meta:
        st.caption("—")
        return

    st.markdown(_html_fonte_inline(chave, ticker), unsafe_allow_html=True)

    if meta["tipo"] == "sugestao" and meta.get("valor") is not None:
        valor_fmt = meta["valor"]
        if chave.endswith("_pct"):
            valor_fmt = f"{meta['valor']:.2f}%"
        elif chave == "terminal_ev_ebitda":
            valor_fmt = f"{meta['valor']:.1f}x"
        if st.button(f"Aplicar {valor_fmt}", key=f"usar_sugestao_{chave}"):
            st.session_state[chave] = meta["valor"]
            fontes = st.session_state.get("inputs_fontes", {})
            fontes[chave] = {**meta, "tipo": "auto"}
            st.session_state["inputs_fontes"] = fontes
            st.rerun()


def _render_secao_parametros_compacta(secao, ticker):
    """Secção de parâmetros — layout compacto, edição imediata."""
    st.markdown(f"**{secao['titulo']}**")
    if secao.get("descricao"):
        st.caption(secao["descricao"])

    h1, h2, h3 = st.columns([4, 2, 6])
    with h1:
        st.caption("Parâmetro")
    with h2:
        st.caption("Valor")
    with h3:
        st.caption("Origem")

    for chave, rotulo, min_v, max_v, step, formato, help_txt in secao["campos"]:
        c1, c2, c3 = st.columns([4, 2, 6], vertical_alignment="center")
        with c1:
            st.markdown(rotulo)
        with c2:
            _render_number_input_param(
                chave, rotulo, min_v, max_v, step, formato, help_txt,
            )
        with c3:
            st.markdown(
                _html_fonte_inline(chave, ticker),
                unsafe_allow_html=True,
            )


def _render_resultados_calculados(metricas, carregado, modo_wizard=False):
    blocos = [
        ("kE", "Cost of Equity (kE)", "rf + Beta × ERP"),
        ("kD", "After-tax cost of debt", "kD × (1 − Taxa)"),
        ("WACC", "WACC", "wE × kE + wD × kD"),
        ("Capital Total", "Total Capital", "Market Cap + Dívida"),
        ("wE", "Weight of Equity (wE)", "Cap. Bolsista ÷ Total"),
        ("wD", "Weight of Debt (wD)", "Dívida ÷ Total"),
    ]
    if modo_wizard:
        blocos_wizard = [
            ("Cost of Equity (kE)", "kE", "rf + Beta × ERP"),
            ("After-tax cost of debt", "kD", "kD × (1 − Taxa)"),
            ("WACC", "WACC", "wE × kE + wD × kD"),
            ("Total Capital", "Capital total (USD m)", "Market Cap + Dívida"),
            ("Weight of Equity (wE)", "wE", "Cap. Bolsista ÷ Total"),
            ("Weight of Debt (wD)", "wD", "Dívida ÷ Total"),
        ]
        for inicio in (0, 3):
            cols = st.columns(3)
            for col, (chave, rotulo, formula) in zip(cols, blocos_wizard[inicio:inicio + 3]):
                with col:
                    if carregado:
                        val = metricas[chave]
                        if chave == "Total Capital":
                            texto = f"{val:,.0f}"
                        elif chave.startswith("Weight"):
                            texto = f"{val:.1%}"
                        else:
                            texto = f"{val:.2%}"
                    else:
                        texto = "—"
                    st.metric(rotulo, texto, help=formula)
        return

    cols = st.columns(6)
    for col, (rotulo, chave, formula) in zip(cols, blocos):
        with col:
            if carregado:
                val = metricas[chave]
                if chave == "Total Capital":
                    texto = f"{val:,.0f}"
                elif "Weight" in chave:
                    texto = f"{val:.1%}"
                else:
                    texto = f"{val:.2%}"
            else:
                texto = "—"
            st.metric(rotulo, texto, help=formula)


def _chaves_parametros():
    return [campo[0] for secao in SECOES_PARAMETROS for campo in secao["campos"]]


def _widget_key(chave, prefix="param"):
    return f"{prefix}_{chave}"


def _bump_inputs_sync_generation():
    st.session_state[SYNC_GEN_KEY] = st.session_state.get(SYNC_GEN_KEY, 0) + 1


def _garantir_chaves_de_fontes():
    """Repor parâmetros canónicos a partir de metadados quando ainda estão por inicializar."""
    fontes = st.session_state.get("inputs_fontes", {})
    if not fontes:
        return False
    reposto = False
    for chave in INPUTS_DEFAULTS:
        if chave in CAMPOS_MANUAIS:
            atual = float(st.session_state.get(chave, 0.0))
            default = float(INPUTS_DEFAULTS[chave])
            if abs(atual) < 1e-12 and abs(default) > 1e-12:
                st.session_state[chave] = default
                reposto = True
            continue
        meta = fontes.get(chave, {})
        valor = meta.get("valor")
        if valor is None or meta.get("tipo") not in ("auto", "sugestao", "calculado"):
            continue
        canon = float(valor)
        atual = float(st.session_state.get(chave, INPUTS_DEFAULTS.get(chave, 0.0)))
        if abs(atual) < 1e-12 and abs(canon) > 1e-12:
            st.session_state[chave] = canon
            reposto = True
    if reposto:
        _bump_inputs_sync_generation()
    return reposto


def _sincronizar_widgets_parametros(chaves, prefix="param"):
    """Invalida widgets para voltarem a semear a partir dos valores canónicos."""
    for chave in chaves:
        wkey = _widget_key(chave, prefix)
        st.session_state.pop(wkey, None)
        st.session_state.pop(f"{wkey}_sync", None)


def _render_number_input_param(
    chave, rotulo, min_v, max_v, step, formato, help_txt, prefix="param",
):
    wkey = _widget_key(chave, prefix)
    sync_gen = st.session_state.get(SYNC_GEN_KEY, 0)
    canon = float(st.session_state.get(chave, INPUTS_DEFAULTS.get(chave, 0.0)))

    # Re-semear após autofill / intervalo / restauro (invalidação das chaves de widget).
    if wkey not in st.session_state or st.session_state.get(f"{wkey}_sync") != sync_gen:
        st.session_state[wkey] = canon
        st.session_state[f"{wkey}_sync"] = sync_gen

    st.number_input(
        rotulo,
        min_value=min_v,
        max_value=max_v,
        step=step,
        format=formato,
        key=wkey,
        label_visibility="collapsed",
        help=help_txt,
    )
    st.session_state[chave] = float(st.session_state[wkey])


def _sincronizar_intervalo_analise(ticker, n_anos):
    """Filtra histórico e recalcula parâmetros quando o nº de anos muda."""
    if not st.session_state.get("inputs_autofill_em") or not ticker:
        return
    if "df_inputs_full" not in st.session_state:
        return

    n_anos = int(n_anos)
    if st.session_state.get("intervalo_aplicado") == n_anos:
        return

    data_inicio, data_fim = _intervalo_por_anos(n_anos)
    st.session_state["n_anos_analise"] = n_anos
    st.session_state["data_inicio"] = data_inicio
    st.session_state["data_fim"] = data_fim
    df_filtrado = filtrar_ultimos_anos(st.session_state["df_inputs_full"], n_anos)
    st.session_state["df_inputs"] = df_filtrado

    if not df_filtrado.empty:
        atualizar_parametros_intervalo(
            ticker,
            df_filtrado,
            st.session_state.get("fonte_dados", "Yahoo Finance"),
        )
        _sincronizar_widgets_parametros(_chaves_parametros())

    st.session_state["intervalo_aplicado"] = n_anos


SECOES_PARAMETROS = [
    {
        "titulo": "Custo do Capital Próprio (CAPM)",
        "descricao": "Parâmetros de mercado usados para estimar o retorno exigido pelos acionistas.",
        "campos": [
            ("rf_pct", "Taxa sem risco (rf) %", 0.0, 15.0, 0.001, "%.3f",
             "Rendibilidade da Obrigação do Tesouro dos EUA a 10 anos (^TNX)."),
            ("erp_pct", "Prémio de Risco de Mercado (ERP) %", 0.0, 15.0, 0.01, "%.2f",
             "Prémio de risco acionista implícito (Damodaran)."),
            ("beta", "Beta (5 anos, mensal)", 0.0, 3.0, 0.01, "%.2f",
             "Sensibilidade da ação face ao mercado (Yahoo Finance)."),
        ],
    },
    {
        "titulo": "Custo da Dívida",
        "descricao": "Custo da dívida e benefício fiscal usados no WACC.",
        "campos": [
            ("kd_pretax_pct", "Custo da dívida antes de impostos (kD) %", 0.0, 20.0, 0.1, "%.1f",
             "Juros ÷ Dívida Total (calculado a partir das demonstrações)."),
            ("tax_rate_pct", "Taxa de Imposto %", 0.0, 50.0, 0.1, "%.1f",
             "Taxa efetiva: Tax Provision ÷ Pretax Income."),
        ],
    },
    {
        "titulo": "Estrutura de Capital",
        "descricao": "Pesos do capital próprio e da dívida no WACC.",
        "campos": [
            ("market_cap_m", "Capitalização Bolsista (USD m)", 0.0, 5_000_000.0, 100.0, "%.0f",
             "Valor de mercado do capital próprio."),
            ("debt_m", "Dívida Total (USD m)", 0.0, 2_000_000.0, 100.0, "%.0f",
             "Dívida financeira total do balanço mais recente."),
        ],
    },
    {
        "titulo": "Valor Terminal & Ações",
        "descricao": "Premissas para o valor terminal e conversão de EV em valor por ação.",
        "campos": [
            ("terminal_ev_ebitda", "Múltiplo EV/EBITDA terminal", 0.0, 40.0, 0.5, "%.1f",
             "Múltiplo de mercado corrente (Yahoo Finance)."),
            ("perpetual_g_pct", "Taxa de crescimento perpétuo (g) %", 0.0, 10.0, 0.1, "%.1f",
             "Premissa macro de crescimento após o período explícito."),
            ("diluted_shares_m", "Ações diluídas (milhões)", 0.0, 10_000.0, 0.001, "%.3f",
             "Ações em circulação (Yahoo Finance)."),
            ("cash_m", "Caixa + Aplicações Financeiras (USD m)", 0.0, 500_000.0, 10.0, "%.0f",
             "Caixa e equivalentes do balanço mais recente."),
        ],
    },
]


def _render_secao_parametros(titulo, campos, ticker):
    """Layout compacto para outras abas (ex.: Projeção)."""
    if titulo:
        st.markdown(f"**{titulo}**")

    h1, h2, h3 = st.columns([4, 2, 6])
    with h1:
        st.caption("Parâmetro")
    with h2:
        st.caption("Valor")
    with h3:
        st.caption("Origem")

    for chave, rotulo, min_v, max_v, step, formato, help_txt in campos:
        c1, c2, c3 = st.columns([4, 2, 6], vertical_alignment="center")
        with c1:
            st.markdown(rotulo)
        with c2:
            _render_number_input_param(
                chave, rotulo, min_v, max_v, step, formato, help_txt, prefix="proj",
            )
        with c3:
            _render_linha_fonte(chave, ticker)


def render_folha_inputs(ticker_symbol, modo_wizard=False):
    """Aba Parâmetros — resultados calculados + secções editáveis."""
    t = ticker_symbol.upper()
    _garantir_chaves_de_fontes()

    if modo_wizard:
        if st.button("Restaurar predefinidos", use_container_width=False):
            restaurar_defaults_inputs()
            _garantir_metadados_manuais()
            _bump_inputs_sync_generation()
            st.rerun()
        for secao in SECOES_PARAMETROS:
            with st.container(border=True):
                _render_secao_parametros_compacta(secao, t)

        metricas = calcular_metricas_valuation()
        st.session_state["metricas_valuation"] = metricas
        with st.container(border=True):
            st.markdown("**Resultados do modelo**")
            ultimo_ano = ""
            if "df_inputs" in st.session_state and not st.session_state["df_inputs"].empty:
                ultimo_ano = st.session_state["df_inputs"].columns[-1]
            if ultimo_ano:
                st.caption(
                    f"Calculados · base FY{ultimo_ano} do intervalo · "
                    "atualizam ao mudar intervalo ou parâmetros"
                )
            else:
                st.caption("Calculados · atualizam ao mudar intervalo ou parâmetros")
            _render_resultados_calculados(metricas, True, modo_wizard=True)
        return

    box_resultados = st.container(border=True)

    _, btn_rest = st.columns([5, 1])
    with btn_rest:
        if st.button("Restaurar valores predefinidos", use_container_width=True):
            restaurar_defaults_inputs()
            _garantir_metadados_manuais()
            _bump_inputs_sync_generation()
            st.rerun()

    col_esq, col_dir = st.columns(2)
    pares = [
        (col_esq, [SECOES_PARAMETROS[0], SECOES_PARAMETROS[1]]),
        (col_dir, [SECOES_PARAMETROS[2], SECOES_PARAMETROS[3]]),
    ]
    for coluna, secoes in pares:
        with coluna:
            for secao in secoes:
                with st.container(border=True):
                    _render_secao_parametros_compacta(secao, t)

    metricas = calcular_metricas_valuation()
    st.session_state["metricas_valuation"] = metricas

    with box_resultados:
        st.markdown("**Resultados do modelo**")
        ultimo_ano = ""
        if "df_inputs" in st.session_state and not st.session_state["df_inputs"].empty:
            ultimo_ano = st.session_state["df_inputs"].columns[-1]
        if ultimo_ano:
            st.caption(
                f"Calculados · base FY{ultimo_ano} do intervalo · "
                "atualizam ao mudar intervalo ou parâmetros"
            )
        else:
            st.caption("Calculados · atualizam ao mudar intervalo ou parâmetros")
        _render_resultados_calculados(metricas, True)


_CSS_WELCOME = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Cormorant+Garamond:wght@500;600;700&family=Inter:wght@400;500;600&display=swap');

.arche-stage { display:none; }

/* ---------- Centragem robusta do contentor (independente da sidebar) ---------- */
[data-testid="stSidebar"], [data-testid="collapsedControl"],
button[data-testid="stBaseButton-headerNoPadding"] { display: none !important; }
[data-testid="stAppViewContainer"] > .main,
[data-testid="stMain"] { width: 100% !important; left: 0 !important; }
[data-testid="stMainBlockContainer"],
section.main > div.block-container,
.block-container {
  max-width: 58rem !important;
  margin-left: auto !important;
  margin-right: auto !important;
  padding-top: 2.5rem;
  padding-left: 1rem !important;
  padding-right: 1rem !important;
}

/* ---------- Animações ---------- */
@keyframes arche-ripple {
  0%   { transform: scale(0.28); opacity: 0.85; }
  100% { transform: scale(1);    opacity: 0;    }
}
@keyframes arche-core {
  0%, 100% { transform: scale(1);   box-shadow: 0 0 26px 4px rgba(255,138,101,0.55); }
  50%      { transform: scale(1.12); box-shadow: 0 0 42px 10px rgba(255,138,101,0.85); }
}
@keyframes arche-fade-up {
  0%   { opacity: 0; transform: translateY(18px); }
  100% { opacity: 1; transform: translateY(0);    }
}
@keyframes arche-veil {
  0%   { opacity: 0; }
  100% { opacity: 1; }
}
@keyframes arche-word-in {
  0%   { opacity: 0; letter-spacing: 0.55em; transform: translateY(8px); filter: blur(6px); }
  55%  { opacity: 1; filter: blur(0); }
  100% { opacity: 1; letter-spacing: 0.16em; transform: translateY(0); filter: blur(0); }
}
@keyframes arche-line-in {
  0%   { width: 0; opacity: 0; }
  60%  { opacity: 1; }
  100% { width: 128px; opacity: 1; }
}

/* ---------- Ícone (metáfora: origem que irradia) ---------- */
.arche-icon { position: relative; width: 132px; height: 132px; margin: 0 auto 1.4rem; }
.arche-icon .ring {
  position: absolute; top: 50%; left: 50%;
  width: 132px; height: 132px; margin: -66px 0 0 -66px;
  border-radius: 50%;
  border: 1.5px solid rgba(255,138,101,0.55);
  animation: arche-ripple 3.6s ease-out infinite;
}
.arche-icon .ring.d2 { animation-delay: 1.2s; }
.arche-icon .ring.d3 { animation-delay: 2.4s; }
.arche-icon .core {
  position: absolute; top: 50%; left: 50%;
  width: 26px; height: 26px; margin: -13px 0 0 -13px;
  border-radius: 50%;
  background: radial-gradient(circle at 35% 30%, #FFE1C4, #FF8A65 55%, #FF4B4B);
  animation: arche-core 3.2s ease-in-out infinite;
}

/* ---------- Hero ---------- */
.arche-hero {
  display: flex; flex-direction: column; align-items: center;
  text-align: center; animation: arche-fade-up 0.8s ease both;
}
.arche-hero > * { margin-left: auto; margin-right: auto; }
.arche-title {
  font-family: 'Cormorant Garamond', serif;
  font-size: 5.2rem; font-weight: 700; line-height: 1;
  letter-spacing: 0.06em; margin: 0;
  background: linear-gradient(120deg, #FFFFFF 0%, #FFD7A0 45%, #FF8A65 100%);
  -webkit-background-clip: text; background-clip: text;
  -webkit-text-fill-color: transparent;
}
.arche-greek {
  font-family: 'Cormorant Garamond', serif;
  font-size: 1.5rem; color: #FF8A65; letter-spacing: 0.14em;
  margin: 0.35rem 0 0.1rem;
}
.arche-tagline {
  font-family: 'Inter', sans-serif; font-size: 1.02rem; line-height: 1.7;
  color: #C7CAD1; max-width: 40rem; margin: 1rem auto 0.2rem;
  text-align: center;
}
.arche-tagline b { color: #FFFFFF; }
.arche-meta {
  font-family: 'Inter', sans-serif; font-size: 0.82rem;
  color: #8A8F9A; letter-spacing: 0.04em; margin-top: 0.6rem;
}

/* ---------- Passos (sem caixas) ---------- */
.arche-steps {
  display: grid; grid-template-columns: repeat(4, 1fr); gap: 0;
  margin: 2.6rem auto 0.5rem; max-width: 54rem;
  animation: arche-fade-up 1s ease both;
}
.arche-step {
  padding: 0.4rem 1.4rem; text-align: left;
  border-left: 1px solid rgba(255,255,255,0.08);
  transition: border-color .25s ease;
}
.arche-step:first-child { border-left: none; }
.arche-step:hover { border-color: rgba(255,138,101,0.6); }
.arche-step .num {
  font-family: 'Cormorant Garamond', serif; font-size: 1.9rem; font-weight: 700;
  color: #FF8A65; line-height: 1;
}
.arche-step .ttl {
  font-family: 'Inter', sans-serif; font-weight: 600; font-size: 1rem;
  color: #F2F3F5; margin-top: 0.45rem;
}
.arche-step .dsc {
  font-family: 'Inter', sans-serif; font-size: 0.82rem; color: #9AA0AB;
  margin-top: 0.3rem; line-height: 1.45;
}

/* ---------- Botão primário (destaque no ecrã inicial) ---------- */
div[data-testid="stButton"] > button {
  font-size: 1.05rem !important; padding: 0.85rem 1rem !important;
  border-radius: 14px !important;
}

/* ---------- Overlay de transição (revelação da marca) ---------- */
.arche-overlay {
  position: fixed; inset: 0; z-index: 99999;
  display: flex; flex-direction: column; align-items: center; justify-content: center;
  pointer-events: none;
  background: radial-gradient(circle at 50% 45%, #151A24 0%, #0E1117 68%);
  animation: arche-veil 0.4s ease forwards;
}
.arche-overlay .word {
  font-family: 'Cormorant Garamond', serif;
  font-size: 4.2rem; font-weight: 700; line-height: 1; letter-spacing: 0.16em;
  background: linear-gradient(120deg, #FFFFFF 0%, #FFD7A0 55%, #FF8A65 100%);
  -webkit-background-clip: text; background-clip: text; -webkit-text-fill-color: transparent;
  animation: arche-word-in 0.9s cubic-bezier(0.22, 1, 0.36, 1) forwards;
}
.arche-overlay .line {
  height: 2px; margin-top: 16px; width: 128px;
  background: linear-gradient(90deg, transparent, #FF8A65, transparent);
  animation: arche-line-in 0.95s ease forwards;
}
</style>
"""

_HERO_HTML = """
<div class="arche-hero">
  <div class="arche-icon">
    <span class="ring"></span>
    <span class="ring d2"></span>
    <span class="ring d3"></span>
    <span class="core"></span>
  </div>
  <h1 class="arche-title">Arché</h1>
  <div class="arche-greek">ἀρχή · o princípio de que tudo procede</div>
  <p class="arche-tagline">
    Na Grécia Antiga, Tales e Anaximandro procuravam a <b>Arché</b> do universo.
    Arché representa a substância primordial, a origem ou começo de algo. Neste sentido,
    <b>Arché</b> é uma solução que simplifica o processo de recolha e compilação de dados
    e indicadores de uma empresa, ou seja, é o <b>começo da análise financeira</b>.
  </p>
  <div class="arche-meta">Fontes: Yahoo Finance · Damodaran (ERP)</div>
</div>
"""


def _render_ecra_inicial():
    """Landing — entrada do assistente."""
    _inject_estilos("welcome")
    st.markdown(_CSS_WELCOME, unsafe_allow_html=True)

    # Efeito de transição após clique: revelação elegante da marca e navega.
    if st.session_state.get("arche_transicao"):
        st.session_state["arche_transicao"] = False
        st.markdown(
            '<div class="arche-overlay">'
            '<div class="word">Arché</div>'
            '<div class="line"></div>'
            '</div>',
            unsafe_allow_html=True,
        )
        time.sleep(0.95)
        st.session_state["wizard_step"] = 1
        st.session_state["wizard_completo"] = False
        st.rerun()

    st.markdown(_HERO_HTML, unsafe_allow_html=True)

    passos_html = "".join(
        f"""<div class="arche-step">
                <div class="num">{p['id']}</div>
                <div class="ttl">{p['titulo']}</div>
                <div class="dsc">{p['descricao']}</div>
            </div>"""
        for p in WIZARD_PASSOS
    )
    st.markdown(f'<div class="arche-steps">{passos_html}</div>', unsafe_allow_html=True)

    st.write("")
    _, centro, _ = st.columns([1, 2, 1])
    with centro:
        if st.button("Iniciar avaliação", type="primary", use_container_width=True):
            st.session_state["arche_transicao"] = True
            st.rerun()


def carregar_dados_ticker(ticker, n_anos):
    """Carrega dados Yahoo e preenche parâmetros. Devolve True se obteve income statement."""
    df_income, df_balance, df_cashflow, fonte, mensagens = extrair_demonstracoes(ticker)
    for mensagem in mensagens:
        st.warning(mensagem)
    if df_income is None:
        st.error("Não foi possível obter dados para este ticker.")
        return False

    n_anos = int(n_anos)
    data_inicio, data_fim = _intervalo_por_anos(n_anos)
    df_folha = processar_folha_inputs(df_income, df_balance, df_cashflow)
    st.session_state["n_anos_analise"] = n_anos
    st.session_state["data_inicio"] = data_inicio
    st.session_state["data_fim"] = data_fim
    if not df_folha.empty:
        st.session_state["df_inputs_full"] = df_folha
        df_folha = filtrar_ultimos_anos(df_folha, n_anos)
        if df_folha.empty:
            st.warning(
                "Sem anos fiscais disponíveis para este ticker. "
                "Aumenta o número de anos e tenta novamente."
            )
        st.session_state["df_inputs"] = df_folha
        st.session_state["fonte_dados"] = fonte
        st.session_state["fonte_links"] = obter_links_fonte(ticker)
    else:
        st.error(
            "Não foi possível estruturar o histórico; "
            "os parâmetros serão preenchidos via Yahoo Finance."
        )

    st.session_state["ticker_ativo"] = ticker
    preencher_inputs_automaticos(ticker, st.session_state.get("df_inputs"), fonte)
    st.session_state["intervalo_aplicado"] = n_anos
    return True


def _historico_racios():
    """Deriva rácios (D&A, CapEx, NWC) da receita a partir do último ano fiscal."""
    df_hist = st.session_state.get("df_inputs")
    if df_hist is None or df_hist.empty:
        return None
    ultimo = df_hist.columns[-1]
    receita = obter_rubrica(df_hist, ["Receita", "Revenue", "Vendas/Receitas"], ultimo)
    if not receita:
        return None

    ebit = obter_rubrica(
        df_hist, ["Resultado Operacional (EBIT)", "Operating Income (EBIT)", "Operating Income"], ultimo,
    )
    ebitda = obter_rubrica(df_hist, ["EBITDA"], ultimo)
    capex = abs(obter_rubrica(df_hist, ["CapEx", "Capital Expenditure"], ultimo))
    ativo_corr = obter_rubrica(df_hist, ["Ativo Corrente", "Current Assets"], ultimo)
    passivo_corr = obter_rubrica(df_hist, ["Passivo Corrente", "Current Liabilities"], ultimo)

    da = (ebitda - ebit) if (ebitda and ebit and ebitda > ebit) else 0.0
    # Sem D&A explícito, assume estado estacionário: D&A ≈ CapEx
    if da <= 0 and capex > 0:
        da = capex
    nwc = (ativo_corr or 0.0) - (passivo_corr or 0.0)

    return {
        "ano_base": ultimo,
        "receita_base": receita,
        "ebit_base": ebit,
        "da_pct": da / receita if receita else 0.0,
        "capex_pct": capex / receita if receita else 0.0,
        "nwc_base": nwc,
        "nwc_pct": nwc / receita if receita else 0.0,
    }


ANOS_PROJECAO = 5

LINHAS_ASSUMPCOES = [
    "Crescimento receita %",
    "Margem EBIT %",
    "D&A % receita",
    "CapEx % receita",
    "NWC % receita",
    "Taxa de imposto %",
]

_ASSUMPCAO_CHAVE = {
    "Crescimento receita %": "rev_growth",
    "Margem EBIT %": "ebit_margin",
    "D&A % receita": "da_pct",
    "CapEx % receita": "capex_pct",
    "NWC % receita": "nwc_pct",
    "Taxa de imposto %": "tax",
}


def _anos_projecao(ano_base):
    return [ano_base + i for i in range(1, ANOS_PROJECAO + 1)]


def _assumicoes_default(racios):
    """Grelha de pressupostos por ano, semeada a partir do histórico/autofill (constante)."""
    ano_base = int(racios["ano_base"])
    cols = [f"FY{a}E" for a in _anos_projecao(ano_base)]
    receita_base = racios.get("receita_base") or 0.0
    rev_g = float(st.session_state.get("rev_growth_pct", 0.0))
    ebit_m = float(st.session_state.get("ebitda_margin_pct", 0.0))
    if abs(ebit_m) < 1e-9 and receita_base:
        ebit_m = (racios.get("ebit_base") or 0.0) / receita_base * 100
    tax = float(st.session_state.get("tax_rate_pct", 0.0))
    valores = {
        "Crescimento receita %": rev_g,
        "Margem EBIT %": ebit_m,
        "D&A % receita": racios["da_pct"] * 100,
        "CapEx % receita": racios["capex_pct"] * 100,
        "NWC % receita": racios["nwc_pct"] * 100,
        "Taxa de imposto %": tax,
    }
    return pd.DataFrame(
        {col: [valores[l] for l in LINHAS_ASSUMPCOES] for col in cols},
        index=LINHAS_ASSUMPCOES,
    )


def _assumicoes_token(racios):
    return (
        st.session_state.get("ticker_ativo", ""),
        int(racios["ano_base"]),
        st.session_state.get("intervalo_aplicado"),
    )


def _garantir_assumicoes(racios):
    """Mantém a grelha de pressupostos; recria os defaults quando muda ticker/intervalo."""
    token = _assumicoes_token(racios)
    df = st.session_state.get("proj_assumicoes")
    if (
        df is None
        or st.session_state.get("proj_assumicoes_token") != token
        or list(df.index) != LINHAS_ASSUMPCOES
    ):
        df = _assumicoes_default(racios)
        st.session_state["proj_assumicoes"] = df
        st.session_state["proj_assumicoes_token"] = token
    return st.session_state["proj_assumicoes"]


def _assumicoes_listas(racios):
    """Devolve dict[chave] -> lista de frações por ano, a partir da grelha editável."""
    df = _garantir_assumicoes(racios)
    out = {}
    for rotulo in LINHAS_ASSUMPCOES:
        chave = _ASSUMPCAO_CHAVE[rotulo]
        out[chave] = [float(df.loc[rotulo, c]) / 100.0 for c in df.columns]
    return out


def _calcular_projecao_fcff():
    """Projeta FCFF a 5 anos com pressupostos por ano. Devolve dict ou None."""
    racios = _historico_racios()
    if not racios:
        return None
    try:
        ano_base = int(racios["ano_base"])
    except (ValueError, TypeError):
        return None

    metricas = calcular_metricas_valuation()
    wacc = metricas["WACC"]
    ass = _assumicoes_listas(racios)

    anos = [str(a) for a in _anos_projecao(ano_base)]
    rubricas = [
        "Receita", "EBIT", "D&A", "EBITDA", "NOPAT",
        "CapEx", "Δ NWC", "FCFF", "Fator de desconto", "FCFF descontado",
    ]
    df_proj = pd.DataFrame(index=rubricas, columns=anos, dtype=float)

    receita = racios["receita_base"]
    # Base do NWC reexpressa ao pressuposto do 1.º ano (consistência do ΔNWC).
    nwc_prev = ass["nwc_pct"][0] * receita
    pv_fcff = 0.0
    fcff_5 = 0.0
    ebitda_5 = 0.0
    for idx, ano in enumerate(anos):
        g = ass["rev_growth"][idx]
        margin = ass["ebit_margin"][idx]
        da_pct = ass["da_pct"][idx]
        capex_pct = ass["capex_pct"][idx]
        nwc_pct = ass["nwc_pct"][idx]
        tax = ass["tax"][idx]

        receita = receita * (1 + g)
        ebit = receita * margin
        da = receita * da_pct
        ebitda = ebit + da
        nopat = ebit * (1 - tax)
        capex = receita * capex_pct
        nwc = receita * nwc_pct
        delta_nwc = nwc - nwc_prev
        nwc_prev = nwc
        fcff = nopat + da - capex - delta_nwc
        i = idx + 1
        fator = 1 / ((1 + wacc) ** i) if wacc > -1 else 0.0
        pv = fcff * fator
        pv_fcff += pv
        fcff_5 = fcff
        ebitda_5 = ebitda

        df_proj.loc["Receita", ano] = receita
        df_proj.loc["EBIT", ano] = ebit
        df_proj.loc["D&A", ano] = da
        df_proj.loc["EBITDA", ano] = ebitda
        df_proj.loc["NOPAT", ano] = nopat
        df_proj.loc["CapEx", ano] = -capex
        df_proj.loc["Δ NWC", ano] = -delta_nwc
        df_proj.loc["FCFF", ano] = fcff
        df_proj.loc["Fator de desconto", ano] = fator
        df_proj.loc["FCFF descontado", ano] = pv

    return {
        "anos": anos,
        "df_proj": df_proj,
        "wacc": wacc,
        "tax": ass["tax"][-1],
        "g_rev": ass["rev_growth"][-1],
        "ebit_margin": ass["ebit_margin"][-1],
        "racios": racios,
        "pv_fcff": pv_fcff,
        "fcff_5": fcff_5,
        "ebitda_5": ebitda_5,
    }


def _formatar_df_proj_display(df_proj):
    """Formata a tabela de projeção FCFF para apresentação (USD m + fator)."""
    linhas_usd = {"Receita", "EBIT", "D&A", "EBITDA", "NOPAT", "CapEx",
                  "Δ NWC", "FCFF", "FCFF descontado"}
    df_disp = df_proj.copy().astype(object)
    for linha in df_disp.index:
        if linha in linhas_usd:
            df_disp.loc[linha] = df_proj.loc[linha].apply(formatar_milhoes_usd)
        elif linha == "Fator de desconto":
            df_disp.loc[linha] = df_proj.loc[linha].apply(lambda v: f"{float(v):.3f}")
    df_disp.columns = [f"FY{c}E" for c in df_disp.columns]
    return df_disp


def _garantir_projecao():
    """Recalcula df_proj (FCFF) com base nos pressupostos actuais."""
    proj = _calcular_projecao_fcff()
    if proj is None:
        st.session_state.pop("df_proj", None)
        return None
    st.session_state["df_proj"] = proj["df_proj"]
    return proj


def calcular_dcf(metodo_terminal="perpetuidade"):
    """DCF completo (FCFF). Devolve dict com EV, equity value e preço-alvo, ou None."""
    proj = _calcular_projecao_fcff()
    if proj is None:
        return None
    st.session_state["df_proj"] = proj["df_proj"]

    wacc = proj["wacc"]
    g_perp = float(st.session_state.perpetual_g_pct) / 100
    exit_mult = float(st.session_state.terminal_ev_ebitda)

    if metodo_terminal == "perpetuidade":
        tv = proj["fcff_5"] * (1 + g_perp) / (wacc - g_perp) if wacc > g_perp else 0.0
    else:
        tv = proj["ebitda_5"] * exit_mult

    fator_5 = 1 / ((1 + wacc) ** 5) if wacc > -1 else 0.0
    pv_tv = tv * fator_5
    ev = proj["pv_fcff"] + pv_tv

    net_debt = (float(st.session_state.debt_m) - float(st.session_state.cash_m)) * 1_000_000
    equity_value = ev - net_debt
    shares = float(st.session_state.diluted_shares_m) * 1_000_000
    market_cap = float(st.session_state.market_cap_m) * 1_000_000

    target_price = equity_value / shares if shares else 0.0
    current_price = market_cap / shares if shares else 0.0
    upside = (target_price / current_price - 1) if current_price else 0.0

    return {
        **proj,
        "metodo_terminal": metodo_terminal,
        "g_perp": g_perp,
        "exit_mult": exit_mult,
        "spread": wacc - g_perp,
        "tv": tv,
        "pv_tv": pv_tv,
        "ev": ev,
        "net_debt": net_debt,
        "equity_value": equity_value,
        "shares": shares,
        "market_cap": market_cap,
        "target_price": target_price,
        "current_price": current_price,
        "upside": upside,
        "peso_tv": pv_tv / ev if ev else 0.0,
    }


def render_conteudo_projecao(ticker_ativo):
    """Pressupostos editáveis por ano e tabela de projeção FCFF."""
    if "df_inputs" not in st.session_state or st.session_state["df_inputs"].empty:
        st.warning("Histórico necessário para projeções.")
        return

    _garantir_chaves_de_fontes()

    racios = _historico_racios()
    if not racios:
        st.warning("Não foi possível derivar rácios do histórico — verifica a receita e o EBIT.")
        return

    st.markdown("**Pressupostos da projeção** — editáveis por ano")
    st.caption(
        "Valores em % (crescimento e imposto sobre o respetivo total; D&A, CapEx e NWC "
        "sobre a receita). Semeados a partir do histórico — ajusta cada célula à tua tese."
    )

    df_ass = _garantir_assumicoes(racios)
    editado = st.data_editor(
        df_ass,
        use_container_width=True,
        num_rows="fixed",
        column_config={
            c: st.column_config.NumberColumn(format="%.2f", step=0.1)
            for c in df_ass.columns
        },
    )
    st.session_state["proj_assumicoes"] = editado

    bcol, _ = st.columns([1, 3])
    with bcol:
        if st.button("Repor do histórico", use_container_width=True,
                     help="Volta a semear os pressupostos a partir do histórico."):
            st.session_state.pop("proj_assumicoes", None)
            st.session_state.pop("proj_assumicoes_token", None)
            st.rerun()

    st.caption(
        "Nota: o NWC é fundo de maneio em % da receita; a base do 1.º ano é reexpressa "
        "a esse rácio para o ΔNWC ser consistente."
    )

    with st.expander("Rácios derivados do histórico (referência, base FY{})".format(
        racios["ano_base"]
    )):
        margem_base = (
            racios["ebit_base"] / racios["receita_base"]
            if racios.get("receita_base") else 0.0
        )
        r1, r2, r3, r4 = st.columns(4)
        r1.metric("D&A / Receita", f"{racios['da_pct']:.1%}",
                  help="Estimada a partir de EBITDA − EBIT.")
        r2.metric("CapEx / Receita", f"{racios['capex_pct']:.1%}",
                  help="Investimento em capital fixo sobre a receita.")
        r3.metric("NWC / Receita", f"{racios['nwc_pct']:.1%}",
                  help="Ativo Corrente − Passivo Corrente sobre a receita.")
        r4.metric("Margem EBIT", f"{margem_base:.1%}",
                  help="EBIT ÷ receita no ano-base.")

    proj = _garantir_projecao()
    if proj is None:
        st.warning("Não foi possível projetar — verifica a receita e o EBIT no histórico.")
        return

    st.markdown("**Projeção do Free Cash Flow to Firm (USD m)**")
    st.caption(
        "FCFF = NOPAT + D&A − CapEx − ΔNWC · descontado ao WACC de "
        f"{proj['wacc']:.2%}"
    )
    st.dataframe(_formatar_df_proj_display(proj["df_proj"]), use_container_width=True)


def _reiniciar_avaliacao():
    st.cache_data.clear()
    restaurar_defaults_inputs()
    _garantir_metadados_manuais()
    st.session_state["wizard_step"] = 0
    st.session_state["wizard_completo"] = False
    st.rerun()


def _render_wizard_navegacao(
    passo_atual,
    pode_avancar=True,
    texto_avancar="Continuar",
    passo_final=False,
):
    c1, c2, c3 = st.columns([1, 2, 1])
    with c1:
        if passo_atual > 1 and st.button("← Anterior", use_container_width=True):
            st.session_state["wizard_step"] = passo_atual - 1
            st.rerun()
    with c3:
        if passo_final:
            if st.button(
                "Abrir painel de análise →",
                type="primary",
                use_container_width=True,
                disabled=not pode_avancar,
            ):
                st.session_state["wizard_completo"] = True
                st.rerun()
        elif passo_atual < len(WIZARD_PASSOS) and st.button(
            f"{texto_avancar} →",
            type="primary",
            use_container_width=True,
            disabled=not pode_avancar,
        ):
            st.session_state["wizard_step"] = passo_atual + 1
            st.rerun()


def _wizard_passo_empresa():
    _render_cabecalho_passo(1)

    # Semente única (sem value= + key= em simultâneo, que reinicia o widget a cada rerun).
    st.session_state.setdefault("wizard_ticker", st.session_state.get("ticker_ativo", ""))
    st.session_state.setdefault(
        "wizard_n_anos",
        _clamp_anos(st.session_state.get("n_anos_analise", ANOS_ANALISE_DEFAULT)),
    )

    ticker = st.text_input(
        "Ticker (EUA)",
        placeholder="Ex.: PG, AAPL, MSFT",
        key="wizard_ticker",
        help="Símbolo cotado numa bolsa americana.",
    ).upper().strip()

    st.markdown("**Período de análise**")
    n_anos = int(st.number_input(
        f"Número de anos (máx. {ANOS_ANALISE_MAX})",
        min_value=ANOS_ANALISE_MIN,
        max_value=ANOS_ANALISE_MAX,
        step=1,
        key="wizard_n_anos",
        help=(
            "A análise vai do ano fiscal mais recente para trás. "
            f"Máximo de {ANOS_ANALISE_MAX} anos — limite das demonstrações anuais "
            "disponíveis no Yahoo Finance."
        ),
    ))

    carregado = bool(st.session_state.get("inputs_autofill_em"))
    if carregado:
        anos_carregados = int(st.session_state.get("n_anos_analise", n_anos))
        st.success(
            f"**{st.session_state.get('ticker_ativo', ticker)}** carregado · "
            f"últimos {anos_carregados} anos"
        )
    else:
        st.warning("Carrega os dados para avançar ao passo seguinte.")

    if st.button("Carregar dados", type="primary", use_container_width=True):
        if not ticker:
            st.error("Indica um ticker.")
        else:
            with st.spinner(f"A obter dados de {ticker}..."):
                if carregar_dados_ticker(ticker, n_anos):
                    st.rerun()
    return carregado


def _wizard_passo_historico(ticker_ativo):
    _render_cabecalho_passo(2)
    st.markdown(
        f"Demonstrações de **{ticker_ativo}** no intervalo selecionado. "
        "Confirma que os valores fazem sentido."
    )
    if "df_inputs" in st.session_state and not st.session_state["df_inputs"].empty:
        st.dataframe(
            preparar_tabela_display(st.session_state["df_inputs"]),
            use_container_width=True,
        )
        st.markdown("**Fontes**")
        for rotulo, url in st.session_state.get("fonte_links", obter_links_fonte(ticker_ativo)):
            st.markdown(f"- [{rotulo}]({url})")
        return True
    st.warning("Sem histórico estruturado — os parâmetros usam dados do Yahoo Finance.")
    return bool(st.session_state.get("inputs_autofill_em"))


def _wizard_passo_parametros(ticker_ativo):
    _render_cabecalho_passo(3)
    st.caption(
        "Valores preenchidos automaticamente. Ajusta o que precisares — "
        "podes editar tudo depois no painel completo."
    )
    render_folha_inputs(ticker_ativo, modo_wizard=True)
    return True


def _wizard_passo_projecao(ticker_ativo):
    _render_cabecalho_passo(4)
    render_conteudo_projecao(ticker_ativo)
    return "df_proj" in st.session_state


def render_dcf(ticker_ativo):
    """Avaliação DCF completa — FCFF, valor terminal e preço-alvo por ação."""
    if "df_inputs" not in st.session_state or st.session_state["df_inputs"].empty:
        st.info("Carrega o histórico e define os pressupostos na aba **Pressupostos & Projeção**.")
        return

    metodo_rotulo = st.radio(
        "Método do valor terminal",
        ["Perpetuidade (Gordon)", "Terminal Value (EV/EBITDA)"],
        horizontal=True,
        key="dcf_metodo_terminal",
        help=(
            "Perpetuidade: FCFF do último ano cresce indefinidamente à taxa g. "
            "Terminal Value: EBITDA terminal × múltiplo EV/EBITDA."
        ),
    )
    metodo = "perpetuidade" if metodo_rotulo.startswith("Perpetuidade") else "multiplo"

    dcf = calcular_dcf(metodo)
    if dcf is None:
        st.warning("Não foi possível calcular o DCF — verifica a receita e o EBIT no histórico.")
        return

    wacc = dcf["wacc"]
    g_perp = dcf["g_perp"]
    if metodo == "perpetuidade" and wacc <= g_perp:
        st.error(
            f"O WACC ({wacc:.2%}) tem de ser superior à taxa de crescimento perpétuo "
            f"({g_perp:.2%}) para o método da perpetuidade. Ajusta os pressupostos."
        )
    elif metodo == "perpetuidade" and dcf["spread"] < 0.015:
        st.warning(
            f"O spread WACC − g é de apenas {dcf['spread']:.2%}. O valor terminal por "
            "perpetuidade fica muito sensível a pequenas variações no WACC ou no g — "
            "confirma estes pressupostos ou usa o Terminal Value como referência."
        )

    st.markdown("### Preço-alvo por ação")
    c1, c2, c3 = st.columns(3)
    c1.metric(
        "Preço-alvo (intrínseco)", f"${dcf['target_price']:,.2f}",
        help="Valor do capital próprio ÷ ações diluídas.",
    )
    c2.metric(
        "Preço atual (implícito)", f"${dcf['current_price']:,.2f}",
        help="Capitalização bolsista ÷ ações diluídas.",
    )
    c3.metric(
        "Potencial (upside)", f"{dcf['upside']:+.1%}",
        delta=f"{dcf['upside']:+.1%}",
        help="Diferença entre preço-alvo e preço atual implícito.",
    )

    if dcf["target_price"] > dcf["current_price"] and dcf["current_price"]:
        st.success("O modelo sugere que a ação está **subavaliada** face ao preço de mercado.")
    elif dcf["current_price"]:
        st.warning("O modelo sugere que a ação está **sobreavaliada** face ao preço de mercado.")

    st.divider()
    st.markdown("### Ponte de avaliação (USD m)")
    p1, p2, p3, p4 = st.columns(4)
    p1.metric("VP dos FCFF", formatar_milhoes_usd(dcf["pv_fcff"]),
              help="Valor presente dos fluxos de caixa explícitos (5 anos).")
    p2.metric("VP do valor terminal", formatar_milhoes_usd(dcf["pv_tv"]),
              help=f"Valor terminal descontado · {dcf['peso_tv']:.0%} do EV.")
    p3.metric("Enterprise Value (EV)", formatar_milhoes_usd(dcf["ev"]),
              help="VP dos FCFF + VP do valor terminal.")
    p4.metric("Dívida líquida", formatar_milhoes_usd(dcf["net_debt"]),
              help="Dívida total − caixa e equivalentes.")

    e1, e2, e3 = st.columns(3)
    e1.metric("Equity Value", formatar_milhoes_usd(dcf["equity_value"]),
              help="EV − dívida líquida.")
    e2.metric("Ações diluídas (m)", f"{st.session_state.diluted_shares_m:,.0f}")
    e3.metric("WACC", f"{wacc:.2%}")

    st.divider()
    st.markdown("### Detalhe da projeção (USD m)")
    if metodo == "perpetuidade":
        st.caption(
            f"Valor terminal por perpetuidade · g = {g_perp:.2%} · "
            f"VT = FCFF₅ × (1+g) ÷ (WACC − g)"
        )
    else:
        st.caption(
            f"Terminal Value · EV/EBITDA = {dcf['exit_mult']:.1f}x · "
            f"VT = EBITDA₅ × múltiplo"
        )

    st.dataframe(_formatar_df_proj_display(dcf["df_proj"]), use_container_width=True)

    valor_terminal = dcf["tv"]
    st.caption(
        f"Valor terminal (não descontado): {formatar_milhoes_usd(valor_terminal)} USD m · "
        f"descontado: {formatar_milhoes_usd(dcf['pv_tv'])} USD m"
    )


def render_wizard(ticker_ativo, n_anos):
    """Assistente passo a passo — layout centrado tipo modal."""
    _inject_estilos("wizard")
    passo = int(st.session_state.get("wizard_step", 1))
    pronto = False

    topo_esq, topo_dir = st.columns([5, 1])
    with topo_esq:
        st.title("Arché")
    with topo_dir:
        if st.button("Sair", type="secondary", use_container_width=True):
            _reiniciar_avaliacao()

    _render_wizard_progresso(passo)

    with st.container(border=True):
        if passo == 1:
            pronto = _wizard_passo_empresa()
        elif passo == 2:
            pronto = _wizard_passo_historico(ticker_ativo)
        elif passo == 3:
            _sincronizar_intervalo_analise(ticker_ativo, n_anos)
            _wizard_passo_parametros(ticker_ativo)
            pronto = True
        elif passo == 4:
            _garantir_projecao()
            pronto = _wizard_passo_projecao(ticker_ativo)

    if passo == 1:
        _render_wizard_navegacao(1, pode_avancar=pronto)
    elif passo == 2:
        _render_wizard_navegacao(2, pode_avancar=pronto)
    elif passo == 3:
        _render_wizard_navegacao(3)
    elif passo == 4:
        _render_wizard_navegacao(4, pode_avancar=pronto, passo_final=True)


def render_sidebar_analise(ticker_ativo):
    st.subheader(ticker_ativo)
    n_atual = _clamp_anos(st.session_state.get("n_anos_analise", ANOS_ANALISE_DEFAULT))
    data_inicio = st.session_state.get("data_inicio")
    data_fim = st.session_state.get("data_fim")
    if data_inicio and data_fim:
        st.caption(
            f"Últimos {n_atual} anos · {_formatar_intervalo(data_inicio, data_fim)}"
        )
    st.caption(f"Atualizado {st.session_state.get('inputs_autofill_em', '—')}")

    st.divider()
    st.markdown("**Período de análise**")
    st.session_state.setdefault("sidebar_n_anos", n_atual)
    st.number_input(
        f"Número de anos (máx. {ANOS_ANALISE_MAX})",
        min_value=ANOS_ANALISE_MIN,
        max_value=ANOS_ANALISE_MAX,
        step=1,
        key="sidebar_n_anos",
        help=(
            "Anos fiscais a incluir, do mais recente para trás. "
            f"Máximo de {ANOS_ANALISE_MAX} — limite do Yahoo Finance."
        ),
    )

    if st.button("Nova avaliação", use_container_width=True):
        _reiniciar_avaliacao()


def _fmt_pct_frac(valor, casas=1):
    """Formata fração (0.19) como percentagem (19.0%)."""
    try:
        return f"{float(valor) * 100:.{casas}f}%"
    except (TypeError, ValueError):
        return "—"


def _fmt_num(valor, casas=2, sufixo=""):
    try:
        return f"{float(valor):,.{casas}f}{sufixo}"
    except (TypeError, ValueError):
        return "—"


def _fmt_data_iso(valor):
    """Converte timestamps/ISO strings em data legível (DD/MM/YYYY HH:MM)."""
    if valor is None:
        return "—"
    try:
        ts = pd.to_datetime(valor)
        if pd.isna(ts):
            return "—"
        return ts.strftime("%d/%m/%Y %H:%M")
    except (TypeError, ValueError):
        return str(valor)


def render_cenario_macro(ticker_ativo, data_ini, data_fim):
    """Aba Cenário Macro — mercado/setor da empresa-alvo e indicadores de mercado."""
    perfil = fetch_perfil_empresa(ticker_ativo)
    if not perfil:
        st.warning("Não foi possível obter o perfil de mercado para este ticker.")
        return

    st.markdown("### Mercado da empresa-alvo")
    c1, c2, c3 = st.columns(3)
    c1.metric("Setor", perfil.get("sector") or "—")
    c2.metric("Indústria", perfil.get("industry") or "—")
    c3.metric("País", perfil.get("country") or "—")

    c4, c5, c6 = st.columns(3)
    empregados = perfil.get("fullTimeEmployees")
    c4.metric("Colaboradores", f"{empregados:,.0f}" if empregados else "—")
    c5.metric("Bolsa", perfil.get("exchange") or "—")
    c6.metric("Moeda", perfil.get("financialCurrency") or perfil.get("currency") or "—")

    resumo = perfil.get("longBusinessSummary")
    if resumo:
        with st.expander("Descrição do negócio (Yahoo Finance)", expanded=False):
            st.write(resumo)

    st.divider()
    st.markdown("### Indicadores de mercado")
    st.caption(
        f"Variação no período {_formatar_intervalo(data_ini, data_fim)} · Yahoo Finance"
    )

    chave_setor = perfil.get("sectorKey")
    etf_setor = SETOR_ETF.get(chave_setor)
    simbolos = [s for s, _ in INDICES_MERCADO]
    rotulos = {s: nome for s, nome in INDICES_MERCADO}
    if etf_setor:
        simbolos = [etf_setor[0]] + simbolos
        rotulos[etf_setor[0]] = f"ETF do Setor — {etf_setor[1]} ({etf_setor[0]})"

    macro = fetch_indicadores_macro(tuple(simbolos), data_ini, data_fim)
    if macro:
        linhas = []
        for sym in simbolos:
            if sym not in macro:
                continue
            dados = macro[sym]
            var = dados.get("variacao")
            linhas.append({
                "Indicador": rotulos.get(sym, sym),
                "Último": _fmt_num(dados.get("ultimo"), 2),
                "Variação no período": _fmt_pct_frac(var) if var is not None else "—",
            })
        if linhas:
            st.dataframe(pd.DataFrame(linhas), hide_index=True, use_container_width=True)
    else:
        st.info("Indicadores de mercado indisponíveis para o período selecionado.")

    st.markdown("**Fontes**")
    st.markdown(
        f"- [Yahoo Finance — Perfil]"
        f"(https://finance.yahoo.com/quote/{ticker_ativo.upper()}/profile/)"
    )
    if chave_setor:
        st.markdown(
            f"- [Yahoo Finance — Setor: {perfil.get('sector')}]"
            f"(https://finance.yahoo.com/sectors/{chave_setor}/)"
        )


_REC_PERIODO_ROTULO = {
    "0m": "Mês atual",
    "-1m": "Há 1 mês",
    "-2m": "Há 2 meses",
    "-3m": "Há 3 meses",
}
_REC_COLUNAS = {
    "strongBuy": "Comprar forte",
    "buy": "Comprar",
    "hold": "Manter",
    "sell": "Vender",
    "strongSell": "Vender forte",
}


def _render_evolucao_recomendacoes(rec):
    """Mostra a distribuição de recomendações dos analistas (tabela + gráfico)."""
    st.markdown("**Evolução das recomendações de analistas**")
    st.caption(
        "Número de analistas em cada categoria, do mês atual aos 3 meses anteriores. "
        "Fonte: Yahoo Finance."
    )

    df = rec.copy()
    categorias = [c for c in _REC_COLUNAS if c in df.columns]
    if "period" not in df.columns or not categorias:
        st.dataframe(rec, hide_index=True, use_container_width=True)
        return

    df["Período"] = df["period"].map(_REC_PERIODO_ROTULO).fillna(df["period"])
    for col in categorias:
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)
    df["Total"] = df[categorias].sum(axis=1)

    positivos = [c for c in ("strongBuy", "buy") if c in categorias]
    negativos = [c for c in ("sell", "strongSell") if c in categorias]
    df["% Comprar"] = df.apply(
        lambda r: (r[positivos].sum() / r["Total"]) if r["Total"] else 0.0, axis=1,
    )
    df["% Vender"] = df.apply(
        lambda r: (r[negativos].sum() / r["Total"]) if r["Total"] else 0.0, axis=1,
    )

    tabela = df[["Período"] + categorias + ["Total", "% Comprar", "% Vender"]].rename(
        columns=_REC_COLUNAS,
    )
    tabela_disp = tabela.copy()
    tabela_disp["% Comprar"] = tabela_disp["% Comprar"].apply(_fmt_pct_frac)
    tabela_disp["% Vender"] = tabela_disp["% Vender"].apply(_fmt_pct_frac)
    for col in list(_REC_COLUNAS.values()) + ["Total"]:
        if col in tabela_disp.columns:
            tabela_disp[col] = tabela_disp[col].astype(int)

    st.dataframe(tabela_disp, hide_index=True, use_container_width=True)

    grafico = df.set_index("Período")[categorias].rename(columns=_REC_COLUNAS)
    ordem = [_REC_PERIODO_ROTULO.get(p, p) for p in ("-3m", "-2m", "-1m", "0m")]
    grafico = grafico.reindex([o for o in ordem if o in grafico.index])
    if not grafico.empty:
        st.bar_chart(grafico, stack=True, use_container_width=True, height=260)


def render_insights_analistas(ticker_ativo):
    """Aba Insights de Analistas — recomendações, revisões e manchetes."""
    perfil = fetch_perfil_empresa(ticker_ativo)
    insights = fetch_insights_analistas(ticker_ativo)

    st.markdown("### Consenso de analistas")
    if perfil:
        rec_chave = perfil.get("recommendationKey")
        n_analistas = perfil.get("numberOfAnalystOpinions")
        c1, c2, c3, c4 = st.columns(4)
        c1.metric(
            "Recomendação", (rec_chave or "—").upper(),
            help="Consenso atual dos analistas (Yahoo Finance).",
        )
        c2.metric("Nota média", _fmt_num(perfil.get("recommendationMean"), 2),
                  help="1 = Strong Buy · 5 = Strong Sell.")
        c3.metric("Nº de analistas", f"{n_analistas:,.0f}" if n_analistas else "—")
        c4.metric("Preço atual", _fmt_num(perfil.get("currentPrice"), 2, " $"))

        st.markdown("**Preços-alvo (12 meses)**")
        p1, p2, p3, p4 = st.columns(4)
        p1.metric("Mínimo", _fmt_num(perfil.get("targetLowPrice"), 2, " $"))
        p2.metric("Médio", _fmt_num(perfil.get("targetMeanPrice"), 2, " $"))
        p3.metric("Mediano", _fmt_num(perfil.get("targetMedianPrice"), 2, " $"))
        p4.metric("Máximo", _fmt_num(perfil.get("targetHighPrice"), 2, " $"))

        atual = perfil.get("currentPrice")
        alvo = perfil.get("targetMeanPrice")
        if atual and alvo:
            potencial = alvo / atual - 1
            st.caption(
                f"Potencial face ao preço-alvo médio: **{potencial:+.1%}**"
            )

    rec = insights.get("recomendacoes")
    if rec is not None and not rec.empty:
        _render_evolucao_recomendacoes(rec)

    st.divider()
    st.markdown("### Opiniões de analistas (revisões com data e autor)")
    ud = insights.get("upgrades")
    if ud is not None and not ud.empty:
        tabela = ud.copy()
        if "GradeDate" in tabela.columns:
            tabela["Data"] = tabela["GradeDate"].apply(_fmt_data_iso)
        renomear = {
            "Firm": "Analista / Instituição",
            "Action": "Ação",
            "FromGrade": "Nota anterior",
            "ToGrade": "Nota nova",
            "currentPriceTarget": "Preço-alvo",
            "priorPriceTarget": "Preço-alvo anterior",
        }
        colunas = ["Data"] + [c for c in renomear if c in tabela.columns]
        tabela = tabela[colunas].rename(columns=renomear)
        st.dataframe(tabela.head(25), hide_index=True, use_container_width=True)
        st.caption("Fonte: Yahoo Finance — Upgrades & Downgrades.")
    else:
        st.info("Sem revisões de analistas disponíveis para este ticker.")

    st.divider()
    st.markdown("### Manchetes (News headlines)")
    noticias = fetch_noticias(ticker_ativo)
    if not noticias:
        st.info("Sem notícias disponíveis no Yahoo Finance para este ticker.")
    else:
        for noticia in noticias:
            titulo = noticia["titulo"]
            url = noticia.get("url")
            cabecalho = f"[{titulo}]({url})" if url else titulo
            st.markdown(f"**{cabecalho}**")
            meta = []
            if noticia.get("fonte"):
                meta.append(noticia["fonte"])
            if noticia.get("data"):
                meta.append(_fmt_data_iso(noticia["data"]))
            if meta:
                st.caption(" · ".join(meta))
            st.divider()

    st.markdown("**Fontes**")
    t = ticker_ativo.upper()
    st.markdown(f"- [Yahoo Finance — Análise]({_url_yahoo_ticker(t, 'analysis')})")
    st.markdown(f"- [Yahoo Finance — Notícias](https://finance.yahoo.com/quote/{t}/news/)")


def render_concorrencia(ticker_ativo):
    """Aba Concorrência — rivais identificados e tabela de múltiplos comparáveis."""
    st.markdown("### Empresas rivais identificadas")
    st.caption("Concorrentes da mesma indústria (Yahoo Finance), por peso de mercado.")

    peers_auto = fetch_peers_industria(ticker_ativo)
    if peers_auto:
        df_peers = pd.DataFrame(peers_auto)
        df_peers = df_peers.rename(columns={
            "symbol": "Ticker", "name": "Empresa",
            "rating": "Recomendação", "peso": "Peso na indústria",
        })
        df_peers_disp = df_peers.copy()
        df_peers_disp["Peso na indústria"] = df_peers_disp["Peso na indústria"].apply(
            lambda v: _fmt_pct_frac(v) if pd.notna(v) else "—"
        )
        st.dataframe(df_peers_disp, hide_index=True, use_container_width=True)
        sugestao = [
            p["symbol"] for p in peers_auto
            if p["symbol"].upper() != ticker_ativo.upper()
        ][:6]
    else:
        st.info("Não foi possível identificar rivais automaticamente — define-os manualmente.")
        sugestao = [p for p in PEERS_PADRAO if p.upper() != ticker_ativo.upper()]

    st.divider()
    st.markdown("### Tabela de comparáveis (múltiplos de mercado)")

    default_peers = st.session_state.get("conc_peers_input")
    if default_peers is None:
        default_peers = ", ".join(sugestao)
    peers_txt = st.text_input(
        "Empresas comparáveis (tickers separados por vírgula)",
        value=default_peers,
        key="conc_peers_input",
        help="A empresa-alvo é adicionada automaticamente à tabela.",
    )

    peers_lista = [p.strip().upper() for p in peers_txt.split(",") if p.strip()]
    tickers = [ticker_ativo.upper()] + [p for p in peers_lista if p != ticker_ativo.upper()]

    with st.spinner("A obter múltiplos das comparáveis..."):
        linhas = fetch_multiplos_comparaveis(tuple(tickers))

    if not linhas:
        st.warning("Não foi possível obter múltiplos para as empresas indicadas.")
        return

    df_comp = pd.DataFrame(linhas)
    cols_frac = ["Margem EBITDA", "Margem Líquida", "Cresc. Receita"]
    cols_num = ["EV/EBITDA", "EV/Vendas", "PER (trailing)", "PER (forward)",
                "P/Vendas", "Div. Yield %", "Beta"]

    mediana = {"Empresa": "Mediana (peers)", "Ticker": "—"}
    peers_only = df_comp[df_comp["Ticker"].str.upper() != ticker_ativo.upper()]
    base_mediana = peers_only if not peers_only.empty else df_comp
    for col in ["Cap. Bolsista (USD m)"] + cols_num + cols_frac:
        if col in df_comp.columns:
            mediana[col] = pd.to_numeric(base_mediana[col], errors="coerce").median()
    df_comp = pd.concat([df_comp, pd.DataFrame([mediana])], ignore_index=True)

    df_disp = df_comp.copy()
    if "Cap. Bolsista (USD m)" in df_disp.columns:
        df_disp["Cap. Bolsista (USD m)"] = df_disp["Cap. Bolsista (USD m)"].apply(
            lambda v: f"{float(v):,.0f}" if pd.notna(v) else "—"
        )
    for col in cols_num:
        if col in df_disp.columns:
            df_disp[col] = df_disp[col].apply(
                lambda v: f"{float(v):,.2f}" if pd.notna(v) else "—"
            )
    for col in cols_frac:
        if col in df_disp.columns:
            df_disp[col] = df_disp[col].apply(
                lambda v: _fmt_pct_frac(v) if pd.notna(v) else "—"
            )

    st.dataframe(df_disp, hide_index=True, use_container_width=True)
    st.caption(
        "A empresa-alvo surge na 1.ª linha; a última linha mostra a mediana dos "
        "comparáveis. Múltiplos correntes de mercado (Yahoo Finance)."
    )

    ev_ebitda_alvo = df_comp.loc[0, "EV/EBITDA"] if "EV/EBITDA" in df_comp.columns else None
    ev_ebitda_med = mediana.get("EV/EBITDA")
    if pd.notna(ev_ebitda_alvo) and pd.notna(ev_ebitda_med) and ev_ebitda_med:
        if ev_ebitda_alvo > ev_ebitda_med:
            st.info(
                f"A empresa transaciona a um EV/EBITDA de {ev_ebitda_alvo:.1f}x, "
                f"**acima** da mediana dos comparáveis ({ev_ebitda_med:.1f}x) — "
                "prémio face aos pares."
            )
        else:
            st.info(
                f"A empresa transaciona a um EV/EBITDA de {ev_ebitda_alvo:.1f}x, "
                f"**abaixo** da mediana dos comparáveis ({ev_ebitda_med:.1f}x) — "
                "desconto face aos pares."
            )

    st.markdown("**Fontes**")
    st.markdown(
        f"- [Yahoo Finance — Estatísticas]"
        f"({_url_yahoo_ticker(ticker_ativo.upper(), 'key-statistics')})"
    )


def _resolver_peers(ticker_ativo, limite=4):
    """Lista de comparáveis: usa a definida na aba Concorrência ou os pares da indústria."""
    peers_txt = st.session_state.get("conc_peers_input", "")
    peers = [x.strip().upper() for x in peers_txt.split(",") if x.strip()]
    if not peers:
        peers = [
            pp["symbol"] for pp in fetch_peers_industria(ticker_ativo)
            if pp["symbol"].upper() != ticker_ativo.upper()
        ]
    peers = [x for x in peers if x != ticker_ativo.upper()]
    return peers[:limite]


def render_sensibilidade(ticker_ativo):
    """Aba Sensibilidade — preço-alvo vs WACC, Terminal Value, Gordon e macro (g × rf)."""
    if "df_inputs" not in st.session_state or st.session_state["df_inputs"].empty:
        st.info("Carrega o histórico e define os pressupostos na aba **Pressupostos e Projeção**.")
        return

    proj = _calcular_projecao_fcff()
    if proj is None:
        st.warning("Não foi possível projetar — verifica a receita e o EBIT no histórico.")
        return

    wacc_base = proj["wacc"]
    fcff_list = [float(v) for v in proj["df_proj"].loc["FCFF"].tolist()]
    n = len(fcff_list)
    ebitda_n = proj["ebitda_5"]
    fcff_n = proj["fcff_5"]
    cash = float(st.session_state.cash_m) * 1_000_000
    debt = float(st.session_state.debt_m) * 1_000_000
    shares = float(st.session_state.diluted_shares_m) * 1_000_000
    mult_base = float(st.session_state.terminal_ev_ebitda)
    g_base = float(st.session_state.perpetual_g_pct) / 100
    rf_base = float(st.session_state.rf_pct) / 100
    market_cap = float(st.session_state.market_cap_m) * 1_000_000
    preco_atual = market_cap / shares if shares else 0.0

    if shares <= 0:
        st.warning("Define o número de ações diluídas para calcular o preço por ação.")
        return

    def pv_fcff(w):
        return sum(f / (1 + w) ** (i + 1) for i, f in enumerate(fcff_list))

    def preco_mult(w, m):
        if w <= -1:
            return float("nan")
        ev = pv_fcff(w) + (ebitda_n * m) / (1 + w) ** n
        return (ev + cash - debt) / shares

    def preco_gordon(w, g):
        if w <= g:
            return float("nan")
        tv = fcff_n * (1 + g) / (w - g)
        ev = pv_fcff(w) + tv / (1 + w) ** n
        return (ev + cash - debt) / shares

    def preco_tv_inflacao(w, g, m=None):
        """Terminal Value (EV/EBITDA) — EBITDA terminal ajustado à inflação (g)."""
        if w <= -1:
            return float("nan")
        mult = mult_base if m is None else m
        tv = ebitda_n * (1 + g) * mult
        ev = pv_fcff(w) + tv / (1 + w) ** n
        return (ev + cash - debt) / shares

    wacc_offsets = [-0.02, -0.01, 0.0, 0.01, 0.02]
    waccs = [round(wacc_base + d, 6) for d in wacc_offsets]
    wacc_labels = [f"{w:.2%}" for w in waccs]
    col_base_idx = 2

    _cabecalho_tabela_sensibilidade("Preço por ação — Terminal Value × WACC", preco_atual)
    st.caption(
        f"Caso base destacado · WACC {wacc_base:.2%} · EV/EBITDA {mult_base:.1f}x · "
        f"VT = EBITDA₅ × múltiplo."
    )
    mult_vals = [max(0.5, round(mult_base + d, 1)) for d in (-4, -2, 0, 2, 4)]
    linha_base_mult = 2
    dados_mult = {}
    for j, w in enumerate(waccs):
        dados_mult[wacc_labels[j]] = [preco_mult(w, m) for m in mult_vals]
    df_mult = pd.DataFrame(dados_mult, index=[f"{m:.1f}x" for m in mult_vals])
    _mostrar_tabela_sensibilidade(df_mult, linha_base_mult, col_base_idx, preco_atual)

    st.divider()
    _cabecalho_tabela_sensibilidade("Preço por ação — Perpetuidade (Gordon) × WACC", preco_atual)
    st.caption(
        f"Caso base destacado · WACC {wacc_base:.2%} · g {g_base:.2%} · "
        f"VT = FCFF₅ × (1+g) ÷ (WACC − g)."
    )
    g_vals = [max(0.0, round(g_base + d, 4)) for d in (-0.01, -0.005, 0.0, 0.005, 0.01)]
    linha_base_g = 2
    dados_g = {}
    for j, w in enumerate(waccs):
        dados_g[wacc_labels[j]] = [preco_gordon(w, g) for g in g_vals]
    df_g = pd.DataFrame(dados_g, index=[f"{g:.2%}" for g in g_vals])
    _mostrar_tabela_sensibilidade(df_g, linha_base_g, col_base_idx, preco_atual)

    st.divider()
    _cabecalho_tabela_sensibilidade("Preço por ação — Inflação (g) × Taxa de Juro (rf)", preco_atual)
    st.caption(
        f"Caso base destacado · rf {rf_base:.2%} · g (inflação) {g_base:.2%} · "
        f"Terminal Value — VT = EBITDA₅ × (1+g) × {mult_base:.1f}x · "
        "WACC recalculado a partir da taxa de juro (CAPM)."
    )
    rf_offsets = [-0.01, -0.005, 0.0, 0.005, 0.01]
    rf_vals = [max(0.0, round(rf_base + d, 4)) for d in rf_offsets]
    rf_labels = [f"{r:.2%}" for r in rf_vals]
    linha_base_macro = 2
    col_base_macro = 2
    dados_macro = {}
    for j, rf in enumerate(rf_vals):
        w = _calcular_wacc_com_rf(rf)
        dados_macro[rf_labels[j]] = [preco_tv_inflacao(w, g) for g in g_vals]
    df_macro = pd.DataFrame(dados_macro, index=[f"{g:.2%}" for g in g_vals])
    _mostrar_tabela_sensibilidade(df_macro, linha_base_macro, col_base_macro, preco_atual)

    st.caption(
        "Interpretação: valores a **verde** estão acima do preço atual (subavaliação); "
        "a **vermelho**, abaixo (sobreavaliação). A célula do caso base tem fundo cinza."
    )


def _cabecalho_tabela_sensibilidade(titulo, preco_atual):
    """Título da matriz de sensibilidade com o preço atual à direita."""
    col_tit, col_px = st.columns([5, 1])
    with col_tit:
        st.markdown(f"### {titulo}")
    with col_px:
        label = f"${preco_atual:,.2f}" if preco_atual else "—"
        st.metric("Preço atual", label)


def _estilos_matriz_sensibilidade(df, linha_base, col_base, preco_atual):
    """Cores verde/vermelho para todas as células exceto a base (tratada à parte)."""
    styles = pd.DataFrame("", index=df.index, columns=df.columns)
    for r_idx in range(df.shape[0]):
        for c_idx in range(df.shape[1]):
            if r_idx == linha_base and c_idx == col_base:
                continue
            val = df.iloc[r_idx, c_idx]
            if pd.isna(val):
                color = "#6B7280"
            elif preco_atual and float(val) >= preco_atual:
                color = "#166534"
            else:
                color = "#991B1B"
            styles.iloc[r_idx, c_idx] = f"color: {color};"
    return styles


def _cor_celula_base(val, preco_atual):
    if pd.isna(val):
        return "#E5E7EB"
    if preco_atual and float(val) >= preco_atual:
        return "#86EFAC"
    return "#FCA5A5"


def _mostrar_tabela_sensibilidade(df, linha_base, col_base, preco_atual):
    """Formata e mostra uma matriz de sensibilidade com o caso base destacado."""
    row_lbl = df.index[linha_base]
    col_lbl = df.columns[col_base]
    val_base = df.iloc[linha_base, col_base]

    sty = (
        df.style
        .format(lambda v: "—" if pd.isna(v) else f"${v:,.2f}")
        .apply(
            lambda data: _estilos_matriz_sensibilidade(data, linha_base, col_base, preco_atual),
            axis=None,
        )
        .set_properties(
            subset=pd.IndexSlice[row_lbl, col_lbl],
            **{
                "color": _cor_celula_base(val_base, preco_atual),
                "font-weight": "700",
                "background-color": "#64748B",
                "border": "2px solid #CBD5E1",
            },
        )
    )
    st.dataframe(sty, use_container_width=True)


def _estilo_celula_sensibilidade_excel(cel, is_base_row, is_base_col):
    """Destaca apenas a célula central do caso base."""
    if is_base_row and is_base_col:
        _destacar_celula_sensibilidade(cel)


def render_multiplos(ticker_ativo):
    """Aba Múltiplos — trading multiples vs pares e preço implícito por múltiplos."""
    df_hist = st.session_state.get("df_inputs")
    if df_hist is None or df_hist.empty:
        st.info("Carrega o histórico para a avaliação relativa por múltiplos.")
        return

    ultimo = df_hist.columns[-1]
    net_income = obter_rubrica(df_hist, ["Resultado Líquido", "Net Income"], ultimo)
    ebit = obter_rubrica(
        df_hist, ["Resultado Operacional (EBIT)", "Operating Income"], ultimo,
    )
    ebitda = obter_rubrica(df_hist, ["EBITDA"], ultimo) or ebit
    equity = obter_rubrica(df_hist, ["Capital Próprio", "Stockholders Equity"], ultimo)

    ni_m = net_income / 1_000_000 if net_income else None
    ebitda_m = ebitda / 1_000_000 if ebitda else None
    equity_m = equity / 1_000_000 if equity else None
    mc_m = float(st.session_state.market_cap_m)
    shares_m = float(st.session_state.diluted_shares_m)
    cash_m = float(st.session_state.cash_m)
    debt_m = float(st.session_state.debt_m)
    evebitda_alvo = float(st.session_state.terminal_ev_ebitda)

    pe_alvo = (mc_m / ni_m) if (ni_m and ni_m != 0) else None
    pb_alvo = (mc_m / equity_m) if (equity_m and equity_m != 0) else None

    peers = _resolver_peers(ticker_ativo)
    with st.spinner("A obter múltiplos das comparáveis..."):
        dados_peers = fetch_dados_concorrencia(tuple(peers)) if peers else []

    st.markdown("### Trading multiples (correntes)")
    linhas = [{
        "Empresa": ticker_ativo,
        "P/E (TTM)": pe_alvo,
        "EV/EBITDA": evebitda_alvo,
        "P/B": pb_alvo,
        "Cap. Bolsista (USD m)": mc_m or None,
    }]
    for dp in dados_peers:
        pe = dp.get("pe")
        ev_eb = dp.get("ev_ebitda")
        eq = dp.get("equity_m")
        mc = dp.get("market_cap_m")
        linhas.append({
            "Empresa": dp.get("nome") or dp.get("ticker"),
            "P/E (TTM)": pe,
            "EV/EBITDA": ev_eb,
            "P/B": (mc / eq) if (mc and eq) else None,
            "Cap. Bolsista (USD m)": mc,
        })
    df_mult = pd.DataFrame(linhas)

    pe_peers = [dp.get("pe") for dp in dados_peers if dp.get("pe")]
    ev_peers = [dp.get("ev_ebitda") for dp in dados_peers if dp.get("ev_ebitda")]
    if len(df_mult) > 1:
        mediana = {
            "Empresa": "Mediana (pares)",
            "P/E (TTM)": pd.Series(pe_peers).median() if pe_peers else None,
            "EV/EBITDA": pd.Series(ev_peers).median() if ev_peers else None,
            "P/B": pd.to_numeric(
                df_mult.iloc[1:]["P/B"], errors="coerce",
            ).median(),
            "Cap. Bolsista (USD m)": None,
        }
        df_mult = pd.concat([df_mult, pd.DataFrame([mediana])], ignore_index=True)

    df_disp = df_mult.copy()
    for col in ["P/E (TTM)", "P/B"]:
        df_disp[col] = df_disp[col].apply(lambda v: f"{v:,.2f}" if pd.notna(v) else "—")
    df_disp["EV/EBITDA"] = df_disp["EV/EBITDA"].apply(
        lambda v: f"{v:,.1f}x" if pd.notna(v) else "—"
    )
    df_disp["Cap. Bolsista (USD m)"] = df_disp["Cap. Bolsista (USD m)"].apply(
        lambda v: f"{v:,.0f}" if pd.notna(v) else "—"
    )
    st.dataframe(df_disp, hide_index=True, use_container_width=True)

    st.divider()
    st.markdown("### Preço implícito por múltiplos")
    if not shares_m:
        st.warning("Define o número de ações diluídas para o preço implícito.")
        return

    pe_peer_med = pd.Series(pe_peers).median() if pe_peers else None
    ev_peer_med = pd.Series(ev_peers).median() if ev_peers else None

    cards = []
    if pe_alvo and ni_m:
        cards.append(("P/E do próprio", pe_alvo * ni_m / shares_m))
    if pe_peer_med and ni_m:
        cards.append(("P/E mediano dos pares", pe_peer_med * ni_m / shares_m))
    if ev_peer_med and ebitda_m:
        ev_impl = ev_peer_med * ebitda_m
        equity_impl = ev_impl + cash_m - debt_m
        cards.append(("EV/EBITDA mediano dos pares", equity_impl / shares_m))

    if not cards:
        st.info("Sem dados suficientes dos pares para estimar o preço implícito.")
    else:
        preco_atual = (mc_m / shares_m) if shares_m else 0.0
        cols = st.columns(len(cards) + 1)
        cols[0].metric("Preço atual (implícito)", f"${preco_atual:,.2f}")
        for col, (rotulo, preco) in zip(cols[1:], cards):
            delta = (preco / preco_atual - 1) if preco_atual else None
            col.metric(
                rotulo, f"${preco:,.2f}",
                delta=f"{delta:+.1%}" if delta is not None else None,
            )
        st.caption(
            "Preço implícito = múltiplo do par × métrica da empresa-alvo ÷ ações diluídas. "
            "O EV/EBITDA converte EV em equity descontando a dívida líquida."
        )

    st.markdown("**Fontes**")
    st.markdown(
        f"- [Yahoo Finance — Estatísticas]"
        f"({_url_yahoo_ticker(ticker_ativo.upper(), 'key-statistics')})"
    )


_OPCOES_COLUNAS = {
    "contractSymbol": "Contrato",
    "strike": "Strike",
    "lastPrice": "Último",
    "bid": "Compra (bid)",
    "ask": "Venda (ask)",
    "percentChange": "Variação %",
    "volume": "Volume",
    "openInterest": "Posições em aberto",
    "impliedVolatility": "Volat. implícita",
}


def _formatar_cadeia_opcoes(df):
    """Formata uma cadeia de opções (calls ou puts) para apresentação."""
    if df is None or df.empty:
        return pd.DataFrame()
    d = df.copy()
    for col in ["strike", "lastPrice", "bid", "ask"]:
        if col in d.columns:
            d[col] = d[col].apply(lambda v: f"{v:,.2f}" if pd.notna(v) else "—")
    if "percentChange" in d.columns:
        d["percentChange"] = d["percentChange"].apply(
            lambda v: f"{v:+.2f}%" if pd.notna(v) else "—"
        )
    if "impliedVolatility" in d.columns:
        d["impliedVolatility"] = d["impliedVolatility"].apply(
            lambda v: f"{v*100:,.1f}%" if pd.notna(v) else "—"
        )
    for col in ["volume", "openInterest"]:
        if col in d.columns:
            d[col] = d[col].apply(lambda v: f"{int(v):,}" if pd.notna(v) else "—")
    d = d.drop(columns=[c for c in ["change", "inTheMoney"] if c in d.columns])
    return d.rename(columns=_OPCOES_COLUNAS)


def _calcular_put_call_ratio(calls, puts):
    """Rácio Put/Call por volume e por posições em aberto (open interest)."""
    def _soma(df, coluna):
        if df is None or df.empty or coluna not in df.columns:
            return 0.0
        return float(pd.to_numeric(df[coluna], errors="coerce").fillna(0).sum())

    vol_calls = _soma(calls, "volume")
    vol_puts = _soma(puts, "volume")
    oi_calls = _soma(calls, "openInterest")
    oi_puts = _soma(puts, "openInterest")

    pcr_vol = vol_puts / vol_calls if vol_calls > 0 else None
    pcr_oi = oi_puts / oi_calls if oi_calls > 0 else None
    return {
        "pcr_volume": pcr_vol,
        "pcr_open_interest": pcr_oi,
        "volume_calls": vol_calls,
        "volume_puts": vol_puts,
        "oi_calls": oi_calls,
        "oi_puts": oi_puts,
    }


def _interpretar_put_call_ratio(pcr):
    """Texto curto de leitura do Put/Call Ratio."""
    if pcr is None:
        return "Sem dados suficientes para calcular."
    if pcr > 1.0:
        return (
            "Acima de 1 — mais atividade/posições em puts do que em calls; "
            "pode indicar cobertura ou visão mais defensiva."
        )
    if pcr < 0.7:
        return (
            "Abaixo de 0,7 — predominância de calls; "
            "pode refletir posicionamento mais otimista ou especulativo."
        )
    return "Entre 0,7 e 1 — equilíbrio relativo entre puts e calls."


def render_opcoes(ticker_ativo):
    """Aba Opções — cadeias de opções (calls/puts) do Yahoo Finance e links."""
    st.markdown("### Opções financeiras")
    st.caption(
        "Cadeias de opções (calls e puts) cotadas no Yahoo Finance para a data de "
        "expiração selecionada."
    )

    expiracoes = fetch_opcoes_expiracoes(ticker_ativo)
    t = ticker_ativo.upper()
    if not expiracoes:
        st.info("Sem opções cotadas disponíveis no Yahoo Finance para este ticker.")
        st.markdown("**Fontes**")
        st.markdown(f"- [Yahoo Finance — Opções](https://finance.yahoo.com/quote/{t}/options/)")
        return

    preco = fetch_preco_corrente(ticker_ativo)
    c1, c2 = st.columns([2, 3])
    with c1:
        expiracao = st.selectbox(
            "Data de expiração",
            expiracoes,
            format_func=_fmt_data_iso,
            key="opcoes_expiracao",
        )
    with c2:
        if preco:
            st.metric("Preço atual", f"${preco:,.2f}",
                      help="Strikes próximos deste valor estão perto do dinheiro (ATM).")

    calls, puts = fetch_cadeia_opcoes(ticker_ativo, expiracao)
    if calls is None and puts is None:
        st.warning("Não foi possível obter a cadeia de opções para esta expiração.")
    else:
        n_calls = 0 if calls is None else len(calls)
        n_puts = 0 if puts is None else len(puts)
        pcr = _calcular_put_call_ratio(calls, puts)

        st.markdown("#### Put/Call Ratio")
        m1, m2, m3, m4 = st.columns(4)
        m1.metric(
            "PCR (volume)",
            f"{pcr['pcr_volume']:.2f}" if pcr["pcr_volume"] is not None else "—",
            help="Volume total de puts ÷ volume total de calls nesta expiração.",
        )
        m2.metric(
            "PCR (pos. em aberto)",
            f"{pcr['pcr_open_interest']:.2f}" if pcr["pcr_open_interest"] is not None else "—",
            help="Open interest de puts ÷ open interest de calls.",
        )
        m3.metric(
            "Volume puts / calls",
            f"{pcr['volume_puts']:,.0f} / {pcr['volume_calls']:,.0f}",
        )
        m4.metric(
            "OI puts / calls",
            f"{pcr['oi_puts']:,.0f} / {pcr['oi_calls']:,.0f}",
            help="Posições em aberto (open interest).",
        )
        ref_pcr = pcr["pcr_volume"] if pcr["pcr_volume"] is not None else pcr["pcr_open_interest"]
        st.caption(_interpretar_put_call_ratio(ref_pcr))

        st.caption(
            f"Expiração {_fmt_data_iso(expiracao)} · {n_calls} calls · {n_puts} puts. "
            "Volat. implícita = expectativa de volatilidade embutida no preço da opção."
        )
        sub_calls, sub_puts = st.tabs(["Calls (compra)", "Puts (venda)"])
        with sub_calls:
            df_c = _formatar_cadeia_opcoes(calls)
            if df_c.empty:
                st.info("Sem calls para esta expiração.")
            else:
                st.dataframe(df_c, hide_index=True, use_container_width=True)
        with sub_puts:
            df_p = _formatar_cadeia_opcoes(puts)
            if df_p.empty:
                st.info("Sem puts para esta expiração.")
            else:
                st.dataframe(df_p, hide_index=True, use_container_width=True)

    st.markdown("**Fontes**")
    st.markdown(f"- [Yahoo Finance — Opções](https://finance.yahoo.com/quote/{t}/options/)")
    st.markdown(f"- [Yahoo Finance — Resumo](https://finance.yahoo.com/quote/{t}/)")


XL_SHEETS = {
    "mac": "Cenário Macro",
    "par": "Parâmetros",
    "his": "Histórico",
    "con": "Concorrência",
    "pre": "Pressupostos da Projeção",
    "pro": "Projeção",
    "dcf": "DCF",
    "sen": "Sensibilidade",
    "mul": "Múltiplos",
    "res": "Resumo",
    "opc": "Opções",
}

FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_USD = "#,##0"
FMT_MULT = '0.0"x"'
FMT_PRICE = "$#,##0.00"
FMT_NUM2 = "0.00"

_XL_AZUL = "1F4E78"
_XL_CINZA = "D9E1F2"
_XL_TITULO_FONT = Font(bold=True, size=13, color="FFFFFF")
_XL_TITULO_FILL = PatternFill("solid", fgColor=_XL_AZUL)
_XL_HDR_FONT = Font(bold=True, color="FFFFFF")
_XL_HDR_FILL = PatternFill("solid", fgColor=_XL_AZUL)
_XL_SUB_FONT = Font(bold=True, color="1F4E78")
_XL_SUB_FILL = PatternFill("solid", fgColor=_XL_CINZA)
_XL_DESTAQUE_FILL = PatternFill("solid", fgColor="D9E1F2")
_XL_DESTAQUE_BORDA = Border(
    left=Side(style="medium", color="1F4E78"),
    right=Side(style="medium", color="1F4E78"),
    top=Side(style="medium", color="1F4E78"),
    bottom=Side(style="medium", color="1F4E78"),
)


def _destacar_celula_sensibilidade(cel):
    """Destaca o caso base nas tabelas de sensibilidade do Excel."""
    cel.fill = _XL_DESTAQUE_FILL
    cel.font = Font(bold=True, color="1F4E78")
    cel.border = _XL_DESTAQUE_BORDA


def _ref(chave, coord):
    """Referência a uma célula noutra folha, com aspas no nome da folha."""
    return f"'{XL_SHEETS[chave]}'!{coord}"


def _xc(ws, coord, value, fmt=None, bold=False, font=None, fill=None, align=None):
    cel = ws[coord]
    cel.value = value
    if font is not None:
        cel.font = font
    elif bold:
        cel.font = Font(bold=True)
    if fill is not None:
        cel.fill = fill
    if fmt:
        cel.number_format = fmt
    if align:
        cel.alignment = Alignment(horizontal=align, vertical="center", wrap_text=(align == "left"))
    return cel


def _xl_titulo(ws, coord, texto):
    _xc(ws, coord, texto, font=_XL_TITULO_FONT, fill=_XL_TITULO_FILL)


def _xlink(ws, coord, texto, url):
    """Escreve um hiperligação clicável na célula."""
    cel = ws[coord]
    cel.value = texto
    if url:
        cel.hyperlink = url
        cel.font = Font(color="0563C1", underline="single")
    return cel


def _hist_valor_rubrica(df_hist, nomes, ano):
    return obter_rubrica(df_hist, nomes if isinstance(nomes, list) else [nomes], ano)


def gerar_excel_valuation(ticker_ativo):
    """Constrói o relatório de avaliação em Excel com fórmulas ligadas entre folhas."""
    df_hist = st.session_state.get("df_inputs")
    if df_hist is None or df_hist.empty:
        return None

    racios = _historico_racios()
    proj = _calcular_projecao_fcff()
    if not racios or proj is None:
        return None

    _garantir_assumicoes(racios)
    ass = _assumicoes_listas(racios)
    n = len(ass["rev_growth"])
    ano_base = int(racios["ano_base"])
    fy_labels = [f"FY{ano_base + i}E" for i in range(1, n + 1)]
    proj_cols = [get_column_letter(3 + i) for i in range(n)]  # C, D, E, ...

    anos_hist = list(df_hist.columns)
    hist_cols = [get_column_letter(3 + i) for i in range(len(anos_hist))]
    ultimo_hist_col = hist_cols[-1] if hist_cols else "C"

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ws = {k: wb.create_sheet(title=v) for k, v in XL_SHEETS.items()}

    # ---------------- PARÂMETROS (Inputs) ----------------
    p = ws["par"]
    p.column_dimensions["B"].width = 42
    p.column_dimensions["C"].width = 4
    p.column_dimensions["D"].width = 16
    p.column_dimensions["E"].width = 52
    _xl_titulo(p, "A1", ticker_ativo)
    _xc(p, "B4", "Data da avaliação:", bold=True)
    _xc(p, "D4", date.today(), fmt="DD/MM/YYYY")

    _xc(p, "B6", "Custo do Capital Próprio (CAPM)", font=_XL_SUB_FONT, fill=_XL_SUB_FILL)
    _xc(p, "B7", "Taxa sem risco (rf)")
    _xc(p, "D7", float(st.session_state.rf_pct) / 100, fmt=FMT_PCT2)
    _xc(p, "E7", "Fonte: US 10Y Treasury (Yahoo ^TNX)")
    _xc(p, "B8", "Equity Risk Premium (ERP)")
    _xc(p, "D8", float(st.session_state.erp_pct) / 100, fmt=FMT_PCT2)
    _xc(p, "E8", "Fonte: Damodaran Implied ERP")
    _xc(p, "B9", "Beta (5Y mensal)")
    _xc(p, "D9", float(st.session_state.beta), fmt=FMT_NUM2)
    _xc(p, "E9", "Fonte: Yahoo Finance")
    _xc(p, "B10", "Custo do Capital Próprio (kE)", bold=True)
    _xc(p, "D10", "=D7+D9*D8", fmt=FMT_PCT2, bold=True)

    _xc(p, "B12", "Custo da Dívida", font=_XL_SUB_FONT, fill=_XL_SUB_FILL)
    _xc(p, "B13", "Custo da dívida antes de imposto (kD)")
    _xc(p, "D13", float(st.session_state.kd_pretax_pct) / 100, fmt=FMT_PCT2)
    _xc(p, "E13", "Juros ÷ Dívida Total")
    _xc(p, "B14", "Taxa de Imposto")
    _xc(p, "D14", float(st.session_state.tax_rate_pct) / 100, fmt=FMT_PCT2)
    _xc(p, "E14", "Taxa efetiva: Imposto ÷ Resultado antes de imposto")
    _xc(p, "B15", "Custo da dívida após imposto", bold=True)
    _xc(p, "D15", "=D13*(1-D14)", fmt=FMT_PCT2, bold=True)

    _xc(p, "B17", "Estrutura de Capital", font=_XL_SUB_FONT, fill=_XL_SUB_FILL)
    _xc(p, "B18", "Capitalização Bolsista (USD m)")
    _xc(p, "D18", float(st.session_state.market_cap_m), fmt=FMT_USD)
    _xc(p, "E18", "Fonte: Yahoo Finance")
    _xc(p, "B19", "Dívida Total (USD m)")
    _xc(p, "D19", float(st.session_state.debt_m), fmt=FMT_USD)
    _xc(p, "E19", "Fonte: Balanço (Yahoo Finance)")
    _xc(p, "B20", "Capital Total", bold=True)
    _xc(p, "D20", "=D18+D19", fmt=FMT_USD, bold=True)
    _xc(p, "B21", "Peso do Capital Próprio (wE)")
    _xc(p, "D21", "=D18/D20", fmt=FMT_PCT)
    _xc(p, "B22", "Peso da Dívida (wD)")
    _xc(p, "D22", "=D19/D20", fmt=FMT_PCT)

    _xc(p, "B24", "Cálculo do WACC", font=_XL_SUB_FONT, fill=_XL_SUB_FILL)
    _xc(p, "B25", "WACC", bold=True)
    _xc(p, "D25", "=D21*D10+D22*D15", fmt=FMT_PCT2, bold=True)

    _xc(p, "B27", "Pressupostos do Valor Terminal", font=_XL_SUB_FONT, fill=_XL_SUB_FILL)
    _xc(p, "B28", "Múltiplo EV/EBITDA terminal")
    _xc(p, "D28", float(st.session_state.terminal_ev_ebitda), fmt=FMT_MULT)
    _xc(p, "E28", "Fonte: Yahoo Finance — EV/EBITDA corrente")
    _xc(p, "B29", "Taxa de crescimento perpétuo (g)")
    _xc(p, "D29", float(st.session_state.perpetual_g_pct) / 100, fmt=FMT_PCT2)
    _xc(p, "E29", "Inflação + PIB de longo prazo")
    _xc(p, "B30", "Valor Terminal (Gordon Growth)")
    _xc(p, "D30", f"=({_ref('dcf','F9')}*(1+D29))/(D25-D29)", fmt=FMT_USD)
    _xc(p, "B31", "VP do Gordon Growth")
    _xc(p, "D31", "=D30/(1+D25)^5", fmt=FMT_USD)
    _xc(p, "B32", "EV (Gordon Growth)")
    _xc(p, "D32", f"={_ref('dcf','B11')}+D31", fmt=FMT_USD)
    _xc(p, "B33", "Equity Value (Gordon Growth)")
    _xc(p, "D33", f"={_ref('dcf','B25')}+D32", fmt=FMT_USD)
    _xc(p, "B34", "Valor Intrínseco por Ação (Gordon)", bold=True)
    _xc(p, "D34", f"=D33/{_ref('dcf','B29')}", fmt=FMT_PRICE, bold=True)

    _xc(p, "B36", "Ações em Circulação", font=_XL_SUB_FONT, fill=_XL_SUB_FILL)
    _xc(p, "B37", "Ações diluídas (milhões)")
    _xc(p, "D37", float(st.session_state.diluted_shares_m), fmt="#,##0.000")
    _xc(p, "B38", "Caixa + Aplicações Financeiras (USD m)")
    _xc(p, "D38", float(st.session_state.cash_m), fmt=FMT_USD)

    # ---------------- HISTÓRICO ----------------
    h = ws["his"]
    h.column_dimensions["B"].width = 36
    for col in hist_cols:
        h.column_dimensions[col].width = 14
    _xl_titulo(h, "B1", f"{ticker_ativo} — Dados Históricos (USD milhões)")
    _xc(h, "B3", "Rubrica", font=_XL_HDR_FONT, fill=_XL_HDR_FILL)
    for i, ano in enumerate(anos_hist):
        _xc(h, f"{hist_cols[i]}3", f"FY{ano}", font=_XL_HDR_FONT, fill=_XL_HDR_FILL, align="center")

    hist_row = {}
    linha = 4
    for rubrica in df_hist.index:
        _xc(h, f"B{linha}", str(rubrica))
        for i, ano in enumerate(anos_hist):
            valor = df_hist.loc[rubrica, ano]
            try:
                num = float(valor) / 1_000_000
            except (TypeError, ValueError):
                num = None
            if num is not None:
                _xc(h, f"{hist_cols[i]}{linha}", round(num, 2), fmt=FMT_USD)
        hist_row[str(rubrica)] = linha
        linha += 1

    def hrow(*nomes):
        for nm in nomes:
            if nm in hist_row:
                return hist_row[nm]
        return None

    r_rev = hrow("Receita", "Revenue")
    r_ebit = hrow("Resultado Operacional (EBIT)", "Operating Income")
    r_ebitda = hrow("EBITDA")
    r_ni = hrow("Resultado Líquido", "Net Income")
    r_assets = hrow("Ativo Total", "Total Assets")
    r_equity = hrow("Capital Próprio", "Stockholders Equity")

    def hcell(row):
        return f"{_ref('his', ultimo_hist_col + str(row))}" if row else "0"

    # Margens (linhas de rácios) — apenas se houver receita.
    lr = linha + 1
    if r_rev and r_ebit:
        _xc(h, f"B{lr}", "Margem Operacional", font=_XL_SUB_FONT)
        for i, col in enumerate(hist_cols):
            _xc(h, f"{col}{lr}", f"={col}{r_ebit}/{col}{r_rev}", fmt=FMT_PCT)
        lr += 1
    if r_rev and r_ni:
        _xc(h, f"B{lr}", "Margem Líquida", font=_XL_SUB_FONT)
        for i, col in enumerate(hist_cols):
            _xc(h, f"{col}{lr}", f"={col}{r_ni}/{col}{r_rev}", fmt=FMT_PCT)
        lr += 1

    # ---------------- PRESSUPOSTOS DA PROJEÇÃO ----------------
    pr = ws["pre"]
    pr.column_dimensions["B"].width = 30
    for col in proj_cols:
        pr.column_dimensions[col].width = 13
    pr.column_dimensions[get_column_letter(3 + n)].width = 50
    _xl_titulo(pr, "B1", "Pressupostos da Projeção")
    _xc(pr, "B3", "Pressuposto", font=_XL_HDR_FONT, fill=_XL_HDR_FILL)
    for i, lbl in enumerate(fy_labels):
        _xc(pr, f"{proj_cols[i]}3", lbl, font=_XL_HDR_FONT, fill=_XL_HDR_FILL, align="center")
    _xc(pr, f"{get_column_letter(3 + n)}3", "Racional", font=_XL_HDR_FONT, fill=_XL_HDR_FILL, align="center")

    base_rev_cell = hcell(r_rev)
    _xc(pr, "B4", "Crescimento da Receita")
    for i, col in enumerate(proj_cols):
        _xc(pr, f"{col}4", ass["rev_growth"][i], fmt=FMT_PCT)
    _xc(pr, "B5", "Receita (USD m)", bold=True)
    _xc(pr, "C5", f"={base_rev_cell}*(1+C4)", fmt=FMT_USD, bold=True)
    for i in range(1, n):
        col, prev = proj_cols[i], proj_cols[i - 1]
        _xc(pr, f"{col}5", f"={prev}5*(1+{col}4)", fmt=FMT_USD, bold=True)
    _xc(pr, "B6", "Margem EBIT")
    for i, col in enumerate(proj_cols):
        _xc(pr, f"{col}6", ass["ebit_margin"][i], fmt=FMT_PCT)
    _xc(pr, "B7", "Taxa de Imposto")
    for i, col in enumerate(proj_cols):
        _xc(pr, f"{col}7", ass["tax"][i], fmt=FMT_PCT)
    _xc(pr, "B8", "D&A (% Receita)")
    for i, col in enumerate(proj_cols):
        _xc(pr, f"{col}8", ass["da_pct"][i], fmt=FMT_PCT)
    _xc(pr, "B9", "CapEx (% Receita)")
    for i, col in enumerate(proj_cols):
        _xc(pr, f"{col}9", ass["capex_pct"][i], fmt=FMT_PCT)
    _xc(pr, "B10", "NWC (% Receita)")
    for i, col in enumerate(proj_cols):
        _xc(pr, f"{col}10", ass["nwc_pct"][i], fmt=FMT_PCT)
    _xc(pr, "B11", "NWC base (USD m)")
    _xc(pr, "C11", f"={base_rev_cell}*C10", fmt=FMT_USD)

    # ---------------- PROJEÇÃO ----------------
    pj = ws["pro"]
    pj.column_dimensions["B"].width = 30
    for col in proj_cols:
        pj.column_dimensions[col].width = 13
    _xl_titulo(pj, "B1", f"{ticker_ativo} — Projeção Financeira (USD milhões)")
    for i, lbl in enumerate(fy_labels):
        _xc(pj, f"{proj_cols[i]}3", lbl, font=_XL_HDR_FONT, fill=_XL_HDR_FILL, align="center")

    def pre_ref(col, row):
        return f"={_ref('pre', col + str(row))}"

    _xc(pj, "B4", "Receita")
    _xc(pj, "B5", "Margem EBIT")
    _xc(pj, "B6", "EBIT", bold=True)
    _xc(pj, "B7", "Taxa de Imposto")
    _xc(pj, "B8", "NOPAT = EBIT×(1−T)", bold=True)
    _xc(pj, "B10", "D&A (% Receita)")
    _xc(pj, "B11", "D&A")
    _xc(pj, "B12", "CapEx (% Receita)")
    _xc(pj, "B13", "CapEx")
    _xc(pj, "B14", "NWC (% Receita)")
    _xc(pj, "B15", "NWC")
    _xc(pj, "B16", "Δ NWC")
    _xc(pj, "B18", "FREE CASH FLOW TO FIRM (FCFF)", font=_XL_SUB_FONT, fill=_XL_SUB_FILL)
    _xc(pj, "B19", "FCFF = NOPAT + D&A − CapEx − ΔNWC", bold=True)
    _xc(pj, "B20", "EBITDA (Valor Terminal)")
    for i, col in enumerate(proj_cols):
        _xc(pj, f"{col}4", pre_ref(col, 5), fmt=FMT_USD)
        _xc(pj, f"{col}5", pre_ref(col, 6), fmt=FMT_PCT)
        _xc(pj, f"{col}6", f"={col}4*{col}5", fmt=FMT_USD, bold=True)
        _xc(pj, f"{col}7", pre_ref(col, 7), fmt=FMT_PCT)
        _xc(pj, f"{col}8", f"={col}6*(1-{col}7)", fmt=FMT_USD, bold=True)
        _xc(pj, f"{col}10", pre_ref(col, 8), fmt=FMT_PCT)
        _xc(pj, f"{col}11", f"={col}4*{col}10", fmt=FMT_USD)
        _xc(pj, f"{col}12", pre_ref(col, 9), fmt=FMT_PCT)
        _xc(pj, f"{col}13", f"={col}4*{col}12", fmt=FMT_USD)
        _xc(pj, f"{col}14", pre_ref(col, 10), fmt=FMT_PCT)
        _xc(pj, f"{col}15", f"={col}4*{col}14", fmt=FMT_USD)
        if i == 0:
            _xc(pj, f"{col}16", f"={col}15-{_ref('pre', 'C11')}", fmt=FMT_USD)
        else:
            _xc(pj, f"{col}16", f"={col}15-{proj_cols[i-1]}15", fmt=FMT_USD)
        _xc(pj, f"{col}19", f"={col}8+{col}11-{col}13-{col}16", fmt=FMT_USD, bold=True)
        _xc(pj, f"{col}20", f"={col}6+{col}11", fmt=FMT_USD)

    # FCFF/EBITDA do último ano de projeção (para folhas que assumem 5 anos).
    ult = proj_cols[-1]

    # ---------------- DCF ----------------
    d = ws["dcf"]
    d.column_dimensions["A"].width = 34
    for col in ["B", "C", "D", "E", "F"]:
        d.column_dimensions[col].width = 14
    _xl_titulo(d, "A1", f"AVALIAÇÃO DCF — {ticker_ativo}")
    _xc(d, "A3", "FATORES DE DESCONTO", font=_XL_SUB_FONT, fill=_XL_SUB_FILL)
    _xc(d, "A4", "WACC")
    _xc(d, "B4", f"={_ref('par', 'D25')}", fmt=FMT_PCT2)
    dcf_cols = [get_column_letter(2 + i) for i in range(n)]  # B..(B+n-1)
    for i, col in enumerate(dcf_cols):
        _xc(d, f"{col}5", f"Ano {i+1}", bold=True, align="center")
        _xc(d, f"{col}6", f"=1/(1+$B$4)^{i+1}", fmt=FMT_NUM2)
    _xc(d, "A6", "Fator de Desconto")
    _xc(d, "A8", "FCFF (da Projeção)", font=_XL_SUB_FONT, fill=_XL_SUB_FILL)
    _xc(d, "A9", "FCFF")
    _xc(d, "A10", "VP do FCFF")
    for i, col in enumerate(dcf_cols):
        _xc(d, f"{col}9", f"={_ref('pro', proj_cols[i] + '19')}", fmt=FMT_USD)
        _xc(d, f"{col}10", f"={col}9*{col}6", fmt=FMT_USD)
    fim_col = dcf_cols[-1]
    _xc(d, "A11", "Soma do VP dos FCFF", bold=True)
    _xc(d, "B11", f"=SUM(B10:{fim_col}10)", fmt=FMT_USD, bold=True)
    _xc(d, "A13", "VALOR TERMINAL", font=_XL_SUB_FONT, fill=_XL_SUB_FILL)
    _xc(d, "A14", "EBITDA do Ano final")
    _xc(d, "B14", f"={_ref('pro', ult + '20')}", fmt=FMT_USD)
    _xc(d, "A15", "Múltiplo EV/EBITDA")
    _xc(d, "B15", f"={_ref('par', 'D28')}", fmt=FMT_MULT)
    _xc(d, "A16", "Valor Terminal")
    _xc(d, "B16", "=B14*B15", fmt=FMT_USD)
    _xc(d, "A17", "VP do Valor Terminal")
    _xc(d, "B17", f"=B16*{fim_col}6", fmt=FMT_USD)
    _xc(d, "A19", "ENTERPRISE VALUE", font=_XL_SUB_FONT, fill=_XL_SUB_FILL)
    _xc(d, "A20", "EV = VP FCFF + VP VT", bold=True)
    _xc(d, "B20", "=B11+B17", fmt=FMT_USD, bold=True)
    _xc(d, "A22", "EQUITY VALUE", font=_XL_SUB_FONT, fill=_XL_SUB_FILL)
    _xc(d, "A23", "Caixa + Aplicações Financeiras")
    _xc(d, "B23", f"={_ref('par', 'D38')}", fmt=FMT_USD)
    _xc(d, "A24", "Dívida Total")
    _xc(d, "B24", f"={_ref('par', 'D19')}", fmt=FMT_USD)
    _xc(d, "A25", "Caixa Líquida (Dívida)")
    _xc(d, "B25", "=B23-B24", fmt=FMT_USD)
    _xc(d, "A26", "Equity Value = EV + Caixa Líquida", bold=True)
    _xc(d, "B26", "=B20+B25", fmt=FMT_USD, bold=True)
    _xc(d, "A28", "PREÇO POR AÇÃO", font=_XL_SUB_FONT, fill=_XL_SUB_FILL)
    _xc(d, "A29", "Ações Diluídas (milhões)")
    _xc(d, "B29", f"={_ref('par', 'D37')}", fmt="#,##0.000")
    _xc(d, "A30", "VALOR INTRÍNSECO POR AÇÃO (Terminal Value)", bold=True)
    _xc(d, "B30", "=B26/B29", fmt=FMT_PRICE, bold=True)
    _xc(d, "C30", f"={_ref('par', 'D34')}", fmt=FMT_PRICE)
    _xc(d, "D30", "Valor intrínseco por ação (Gordon Growth)")
    _xc(d, "A32", "Preço de Mercado (implícito)")
    _xc(d, "B32", f"={_ref('par', 'D18')}/{_ref('par', 'D37')}", fmt=FMT_PRICE)
    _xc(d, "A33", "Prémio / (Desconto) ao intrínseco")
    _xc(d, "B33", "=(B32-B30)/B30", fmt=FMT_PCT)
    _xc(d, "C33", "=(B32-C30)/C30", fmt=FMT_PCT)

    # ---------------- SENSIBILIDADE ----------------
    s = ws["sen"]
    _xl_titulo(s, "A1", "Análise de Sensibilidade")
    preco_mercado_ref = f"={_ref('dcf', 'B32')}"
    _xc(s, "A3", "Preço por Ação — Terminal Value (EV/EBITDA) vs WACC", font=_XL_SUB_FONT, fill=_XL_SUB_FILL)
    _xc(s, "G3", "Preço atual", font=_XL_SUB_FONT, align="right")
    _xc(s, "H3", preco_mercado_ref, fmt=FMT_PRICE, bold=True, align="right")
    _xc(s, "B5", "WACC", bold=True, align="center")
    _xc(s, "A6", "EV/EBITDA", bold=True)
    wacc_off = [-0.02, -0.01, 0.0, 0.01, 0.02]
    wacc_cols = ["B", "C", "D", "E", "F"]
    for i, col in enumerate(wacc_cols):
        off = wacc_off[i]
        sinal = f"+{off}" if off > 0 else (f"{off}" if off < 0 else "")
        _xc(s, f"{col}6", f"={_ref('dcf', 'B4')}{sinal}", fmt=FMT_PCT2, bold=True, align="center")
    base_mult = float(st.session_state.terminal_ev_ebitda) or 10.0
    mult_vals = [max(0.5, base_mult + delta) for delta in (-4, -2, 0, 2, 4)]
    fcff_refs = [_ref('pro', f"$" + proj_cols[i] + "$19") for i in range(n)]
    ebitda_ref = _ref('pro', f"${ult}$20")
    cash_ref = _ref('par', '$D$38')
    debt_ref = _ref('par', '$D$19')
    sh_ref = _ref('par', '$D$37')
    for r, mv in enumerate(mult_vals):
        rownum = 7 + r
        is_base_row = abs(mv - base_mult) < 1e-9
        _xc(s, f"A{rownum}", round(mv, 1), fmt=FMT_MULT, bold=True)
        for col in wacc_cols:
            is_base_col = col == "D"
            w = f"{col}$6"
            termos = "+".join(
                f"{fcff_refs[i]}/(1+{w})^{i+1}" for i in range(n)
            )
            formula = (
                f"=({termos}+({ebitda_ref}*$A{rownum})/(1+{w})^{n}"
                f"+{cash_ref}-{debt_ref})/{sh_ref}"
            )
            cel = _xc(s, f"{col}{rownum}", formula, fmt=FMT_PRICE)
            _estilo_celula_sensibilidade_excel(cel, is_base_row, is_base_col)

    _xc(s, "I3", "Preço por Ação (Gordon Growth) — g vs WACC", font=_XL_SUB_FONT, fill=_XL_SUB_FILL)
    _xc(s, "O3", "Preço atual", font=_XL_SUB_FONT, align="right")
    _xc(s, "P3", preco_mercado_ref, fmt=FMT_PRICE, bold=True, align="right")
    _xc(s, "I6", "g \\ WACC", bold=True, align="center")
    g_wacc_cols = ["J", "K", "L", "M", "N"]
    for i, col in enumerate(g_wacc_cols):
        off = wacc_off[i]
        sinal = f"+{off}" if off > 0 else (f"{off}" if off < 0 else "")
        _xc(s, f"{col}6", f"={_ref('dcf', 'B4')}{sinal}", fmt=FMT_PCT2, bold=True, align="center")
    g_base = float(st.session_state.perpetual_g_pct) / 100
    g_vals = [max(0.0, g_base + delta) for delta in (-0.01, -0.005, 0.0, 0.005, 0.01)]
    fcff_fim = _ref('dcf', '$F$9') if n >= 5 else _ref('dcf', f"${fim_col}$9")
    sumpv_ref = _ref('dcf', '$B$11')
    netcash_ref = _ref('dcf', '$B$25')
    shares_dcf = _ref('dcf', '$B$29')
    for r, gv in enumerate(g_vals):
        rownum = 7 + r
        is_base_row = abs(gv - g_base) < 1e-9
        _xc(s, f"I{rownum}", round(gv, 4), fmt=FMT_PCT2, bold=True)
        for col in g_wacc_cols:
            is_base_col = col == "L"
            w = f"{col}$6"
            formula = (
                f"=(((({fcff_fim}*(1+$I{rownum}))/({w}-$I{rownum}))/(1+{w})^{n})"
                f"+{sumpv_ref}+{netcash_ref})/{shares_dcf}"
            )
            cel = _xc(s, f"{col}{rownum}", formula, fmt=FMT_PRICE)
            _estilo_celula_sensibilidade_excel(cel, is_base_row, is_base_col)

    _xc(s, "A15", "Preço por Ação (Terminal Value) — Inflação (g) vs Taxa de Juro (rf)", font=_XL_SUB_FONT, fill=_XL_SUB_FILL)
    _xc(s, "G15", "Preço atual", font=_XL_SUB_FONT, align="right")
    _xc(s, "H15", preco_mercado_ref, fmt=FMT_PRICE, bold=True, align="right")
    _xc(s, "B16", "Taxa de Juro (rf) \\ Inflação (g)", bold=True, align="center")
    rf_off = [-0.01, -0.005, 0.0, 0.005, 0.01]
    rf_cols = ["C", "D", "E", "F", "G"]
    par_we = _ref("par", "$D$21")
    par_beta = _ref("par", "$D$9")
    par_erp = _ref("par", "$D$8")
    par_wd = _ref("par", "$D$22")
    par_kd = _ref("par", "$D$15")
    mult_ref = _ref("par", "$D$28")
    for i, col in enumerate(rf_cols):
        off = rf_off[i]
        sinal = f"+{off}" if off > 0 else (f"{off}" if off < 0 else "")
        _xc(s, f"{col}16", f"={_ref('par', 'D7')}{sinal}", fmt=FMT_PCT2, bold=True, align="center")
    for r, gv in enumerate(g_vals):
        rownum = 17 + r
        is_base_row = abs(gv - g_base) < 1e-9
        _xc(s, f"A{rownum}", round(gv, 4), fmt=FMT_PCT2, bold=True)
        for col in rf_cols:
            is_base_col = col == "E"
            rf = f"{col}$16"
            w_expr = f"({par_we}*({rf}+{par_beta}*{par_erp})+{par_wd}*{par_kd})"
            termos = "+".join(
                f"{fcff_refs[i]}/(1+({w_expr}))^{i+1}" for i in range(n)
            )
            formula = (
                f"=(({termos})+({ebitda_ref}*(1+$A{rownum})*{mult_ref})"
                f"/(1+({w_expr}))^{n}+{cash_ref}-{debt_ref})/{sh_ref}"
            )
            cel = _xc(s, f"{col}{rownum}", formula, fmt=FMT_PRICE)
            _estilo_celula_sensibilidade_excel(cel, is_base_row, is_base_col)
    s.column_dimensions["A"].width = 12
    s.column_dimensions["I"].width = 12

    # ---------------- CONCORRÊNCIA ----------------
    c = ws["con"]
    c.column_dimensions["B"].width = 26
    peers_txt = st.session_state.get("conc_peers_input", "")
    peers_lista = [x.strip().upper() for x in peers_txt.split(",") if x.strip()]
    if not peers_lista:
        peers_lista = [
            pp["symbol"] for pp in fetch_peers_industria(ticker_ativo)
            if pp["symbol"].upper() != ticker_ativo.upper()
        ]
    peers_lista = [x for x in peers_lista if x != ticker_ativo.upper()][:4]
    dados_peers = fetch_dados_concorrencia(tuple(peers_lista))

    _xl_titulo(c, "B1", f"Análise da Concorrência — {ticker_ativo}")
    _xc(c, "B3", "Métrica (USD m)", font=_XL_HDR_FONT, fill=_XL_HDR_FILL)
    _xc(c, "C3", f"{ticker_ativo} (FY{ano_base})", font=_XL_HDR_FONT, fill=_XL_HDR_FILL, align="center")
    peer_cols = [get_column_letter(4 + i) for i in range(len(dados_peers))]
    for i, dp in enumerate(dados_peers):
        c.column_dimensions[peer_cols[i]].width = 18
        _xc(c, f"{peer_cols[i]}3", dp["nome"], font=_XL_HDR_FONT, fill=_XL_HDR_FILL, align="center")

    metricas_con = [
        ("Receita (USD m)", 4, FMT_USD),
        ("Resultado Operacional (USD m)", 5, FMT_USD),
        ("Resultado Líquido (USD m)", 6, FMT_USD),
        ("Ativo Total (USD m)", 7, FMT_USD),
        ("Capital Próprio (USD m)", 8, FMT_USD),
        ("Margem Operacional", 9, FMT_PCT),
        ("Margem Líquida", 10, FMT_PCT),
        ("ROE (aprox.)", 11, FMT_PCT),
        ("Capitalização Bolsista (USD m)", 12, FMT_USD),
        ("P/E (TTM)", 13, FMT_NUM2),
        ("EV/EBITDA", 14, FMT_MULT),
        ("Beta", 15, FMT_NUM2),
    ]
    for nome, rownum, fmt in metricas_con:
        _xc(c, f"B{rownum}", nome)

    _xc(c, "C4", f"={hcell(r_rev)}", fmt=FMT_USD)
    _xc(c, "C5", f"={hcell(r_ebit)}", fmt=FMT_USD)
    _xc(c, "C6", f"={hcell(r_ni)}", fmt=FMT_USD)
    _xc(c, "C7", f"={hcell(r_assets)}", fmt=FMT_USD)
    _xc(c, "C8", f"={hcell(r_equity)}", fmt=FMT_USD)
    _xc(c, "C9", "=C5/C4", fmt=FMT_PCT)
    _xc(c, "C10", "=C6/C4", fmt=FMT_PCT)
    _xc(c, "C11", "=C6/C8", fmt=FMT_PCT)
    _xc(c, "C12", f"={_ref('par', 'D18')}", fmt=FMT_USD)
    _xc(c, "C13", "=C12/C6", fmt=FMT_NUM2)
    _xc(c, "C14", f"={_ref('par', 'D28')}", fmt=FMT_MULT)
    _xc(c, "C15", f"={_ref('par', 'D9')}", fmt=FMT_NUM2)

    for i, dp in enumerate(dados_peers):
        col = peer_cols[i]
        _xc(c, f"{col}4", dp["revenue_m"], fmt=FMT_USD)
        _xc(c, f"{col}5", dp["op_income_m"], fmt=FMT_USD)
        _xc(c, f"{col}6", dp["net_income_m"], fmt=FMT_USD)
        _xc(c, f"{col}7", dp["total_assets_m"], fmt=FMT_USD)
        _xc(c, f"{col}8", dp["equity_m"], fmt=FMT_USD)
        _xc(c, f"{col}9", f"={col}5/{col}4" if dp["revenue_m"] else None, fmt=FMT_PCT)
        _xc(c, f"{col}10", f"={col}6/{col}4" if dp["revenue_m"] else None, fmt=FMT_PCT)
        _xc(c, f"{col}11", f"={col}6/{col}8" if dp["equity_m"] else None, fmt=FMT_PCT)
        _xc(c, f"{col}12", dp["market_cap_m"], fmt=FMT_USD)
        _xc(c, f"{col}13", dp["pe"], fmt=FMT_NUM2)
        _xc(c, f"{col}14", dp["ev_ebitda"], fmt=FMT_MULT)
        _xc(c, f"{col}15", dp["beta"], fmt=FMT_NUM2)

    _xc(c, "B18", "Notas: fundamentais correntes via Yahoo Finance (último período disponível).")

    # ---------------- MÚLTIPLOS ----------------
    m = ws["mul"]
    m.column_dimensions["A"].width = 30
    for col in ["B", "C", "D", "E"]:
        m.column_dimensions[col].width = 16
    _xl_titulo(m, "A1", "Avaliação Relativa — Trading Multiples")
    _xc(m, "A4", "Empresa", font=_XL_HDR_FONT, fill=_XL_HDR_FILL)
    _xc(m, "B4", "P/E (TTM)", font=_XL_HDR_FONT, fill=_XL_HDR_FILL, align="center")
    _xc(m, "C4", "EV/EBITDA", font=_XL_HDR_FONT, fill=_XL_HDR_FILL, align="center")
    _xc(m, "D4", "P/B", font=_XL_HDR_FONT, fill=_XL_HDR_FILL, align="center")
    _xc(m, "E4", "Cap. Bolsista (USD m)", font=_XL_HDR_FONT, fill=_XL_HDR_FILL, align="center")
    _xc(m, "A5", ticker_ativo, bold=True)
    _xc(m, "B5", f"={_ref('con', 'C13')}", fmt=FMT_NUM2)
    _xc(m, "C5", f"={_ref('par', 'D28')}", fmt=FMT_MULT)
    _xc(m, "D5", f"={_ref('con', 'C12')}/{_ref('con', 'C8')}", fmt=FMT_NUM2)
    _xc(m, "E5", f"={_ref('con', 'C12')}", fmt=FMT_USD)
    pe_peer_cells = []
    for i, dp in enumerate(dados_peers):
        rownum = 6 + i
        ccol = peer_cols[i]
        _xc(m, f"A{rownum}", dp["nome"])
        _xc(m, f"B{rownum}", f"={_ref('con', ccol + '13')}", fmt=FMT_NUM2)
        _xc(m, f"C{rownum}", f"={_ref('con', ccol + '14')}", fmt=FMT_MULT)
        _xc(m, f"D{rownum}", f"={_ref('con', ccol + '12')}/{_ref('con', ccol + '8')}", fmt=FMT_NUM2)
        _xc(m, f"E{rownum}", f"={_ref('con', ccol + '12')}", fmt=FMT_USD)
        pe_peer_cells.append(f"B{rownum}")

    base = 6 + len(dados_peers) + 1
    _xc(m, f"A{base}", "MÉTRICAS DO ALVO", font=_XL_SUB_FONT, fill=_XL_SUB_FILL)
    _xc(m, f"A{base+1}", "Resultado Líquido (TTM)")
    _xc(m, f"B{base+1}", f"={hcell(r_ni)}", fmt=FMT_USD)
    _xc(m, f"A{base+2}", "EBITDA (TTM)")
    _xc(m, f"B{base+2}", f"={hcell(r_ebitda)}" if r_ebitda else f"={hcell(r_ebit)}", fmt=FMT_USD)
    _xc(m, f"A{base+3}", "Ações (milhões)")
    _xc(m, f"B{base+3}", f"={_ref('dcf', 'B29')}", fmt="#,##0.000")
    _xc(m, f"A{base+5}", "PREÇO IMPLÍCITO POR MÚLTIPLOS", font=_XL_SUB_FONT, fill=_XL_SUB_FILL)
    _xc(m, f"A{base+6}", "Usando o P/E do próprio")
    _xc(m, f"B{base+6}", f"=B5*B{base+1}/B{base+3}", fmt=FMT_PRICE)
    if pe_peer_cells:
        media = "AVERAGE(" + ",".join(pe_peer_cells) + ")"
        _xc(m, f"A{base+7}", "Usando média P/E dos pares")
        _xc(m, f"B{base+7}", f"={media}*B{base+1}/B{base+3}", fmt=FMT_PRICE)

    # ---------------- RESUMO ----------------
    rsm = ws["res"]
    rsm.column_dimensions["A"].width = 42
    rsm.column_dimensions["B"].width = 18
    _xl_titulo(rsm, "A1", f"Resumo da Avaliação — {ticker_ativo}")
    _xc(rsm, "A3", "RESULTADOS DO DCF", font=_XL_SUB_FONT, fill=_XL_SUB_FILL)
    _xc(rsm, "A4", "Valor Intrínseco/Ação (Terminal Value)")
    _xc(rsm, "B4", f"={_ref('dcf', 'B30')}", fmt=FMT_PRICE, bold=True)
    _xc(rsm, "A5", "Valor Intrínseco/Ação (Gordon Growth)")
    _xc(rsm, "B5", f"={_ref('dcf', 'C30')}", fmt=FMT_PRICE, bold=True)
    _xc(rsm, "A6", "Preço de Mercado (implícito)")
    _xc(rsm, "B6", f"={_ref('dcf', 'B32')}", fmt=FMT_PRICE)
    _xc(rsm, "A7", "Prémio / (Desconto) vs Terminal Value")
    _xc(rsm, "B7", f"={_ref('dcf', 'B33')}", fmt=FMT_PCT)
    _xc(rsm, "A9", "INTERVALO DE SENSIBILIDADE (Terminal Value)", font=_XL_SUB_FONT, fill=_XL_SUB_FILL)
    _xc(rsm, "A10", "Cenário baixo (mult. mín., WACC máx.)")
    _xc(rsm, "B10", f"={_ref('sen', 'F7')}", fmt=FMT_PRICE)
    _xc(rsm, "A11", "Cenário base")
    _xc(rsm, "B11", f"={_ref('sen', 'D9')}", fmt=FMT_PRICE)
    _xc(rsm, "A12", "Cenário alto (mult. máx., WACC mín.)")
    _xc(rsm, "B12", f"={_ref('sen', 'B11')}", fmt=FMT_PRICE)
    _xc(rsm, "A14", "INTERVALO DE SENSIBILIDADE (Inflação × Taxa de Juro)", font=_XL_SUB_FONT, fill=_XL_SUB_FILL)
    _xc(rsm, "A15", "Cenário baixo (rf ↑, g ↑)")
    _xc(rsm, "B15", f"={_ref('sen', 'G21')}", fmt=FMT_PRICE)
    _xc(rsm, "A16", "Cenário base")
    _xc(rsm, "B16", f"={_ref('sen', 'E19')}", fmt=FMT_PRICE)
    _xc(rsm, "A17", "Cenário alto (rf ↓, g ↓)")
    _xc(rsm, "B17", f"={_ref('sen', 'C17')}", fmt=FMT_PRICE)
    _xc(rsm, "A19", "PRESSUPOSTOS-CHAVE", font=_XL_SUB_FONT, fill=_XL_SUB_FILL)
    _xc(rsm, "A20", "WACC")
    _xc(rsm, "B20", f"={_ref('par', 'D25')}", fmt=FMT_PCT2)
    _xc(rsm, "A21", "Múltiplo EV/EBITDA terminal")
    _xc(rsm, "B21", f"={_ref('par', 'D28')}", fmt=FMT_MULT)
    _xc(rsm, "A22", "g perpétuo (inflação)")
    _xc(rsm, "B22", f"={_ref('par', 'D29')}", fmt=FMT_PCT2)
    _xc(rsm, "A23", "Taxa de juro (rf)")
    _xc(rsm, "B23", f"={_ref('par', 'D7')}", fmt=FMT_PCT2)
    _xc(rsm, "A24", f"Receita {fy_labels[-1]}")
    _xc(rsm, "B24", f"={_ref('pro', ult + '4')}", fmt=FMT_USD)
    _xc(rsm, "A25", f"Margem EBIT {fy_labels[-1]}")
    _xc(rsm, "B25", f"={_ref('pro', ult + '5')}", fmt=FMT_PCT)

    t = ticker_ativo.upper()
    default_inicio, default_fim = _intervalo_analise_default()
    data_ini = st.session_state.get("data_inicio", default_inicio)
    data_fim = st.session_state.get("data_fim", default_fim)

    # ---------------- CENÁRIO MACRO ----------------
    mc = ws["mac"]
    mc.column_dimensions["B"].width = 30
    mc.column_dimensions["C"].width = 20
    mc.column_dimensions["D"].width = 22
    perfil = fetch_perfil_empresa(ticker_ativo)
    _xl_titulo(mc, "B1", f"Cenário Macro — {ticker_ativo}")
    _xc(mc, "B3", "Mercado da empresa-alvo", font=_XL_SUB_FONT, fill=_XL_SUB_FILL)
    info_macro = [
        ("Setor", perfil.get("sector")),
        ("Indústria", perfil.get("industry")),
        ("País", perfil.get("country")),
        ("Colaboradores", perfil.get("fullTimeEmployees")),
        ("Bolsa", perfil.get("exchange")),
        ("Moeda", perfil.get("financialCurrency") or perfil.get("currency")),
    ]
    linha = 4
    for rotulo, valor in info_macro:
        _xc(mc, f"B{linha}", rotulo, bold=True)
        if rotulo == "Colaboradores" and valor:
            _xc(mc, f"C{linha}", valor, fmt=FMT_USD)
        else:
            _xc(mc, f"C{linha}", valor if valor is not None else "—")
        linha += 1

    resumo_neg = perfil.get("longBusinessSummary")
    if resumo_neg:
        linha += 1
        _xc(mc, f"B{linha}", "Descrição do negócio", font=_XL_SUB_FONT, fill=_XL_SUB_FILL)
        linha += 1
        cel = _xc(mc, f"B{linha}", resumo_neg, align="left")
        mc.merge_cells(start_row=linha, start_column=2, end_row=linha, end_column=4)
        mc.row_dimensions[linha].height = 90
        linha += 1

    linha += 1
    _xc(mc, f"B{linha}", "Indicadores de Mercado", font=_XL_SUB_FONT, fill=_XL_SUB_FILL)
    cel_periodo = linha
    linha += 1
    _xc(mc, f"B{linha}", "Indicador", font=_XL_HDR_FONT, fill=_XL_HDR_FILL)
    _xc(mc, f"C{linha}", "Último", font=_XL_HDR_FONT, fill=_XL_HDR_FILL, align="center")
    _xc(mc, f"D{linha}", "Variação no período", font=_XL_HDR_FONT, fill=_XL_HDR_FILL, align="center")
    _xc(mc, f"C{cel_periodo}", _formatar_intervalo(data_ini, data_fim))
    linha += 1

    chave_setor = perfil.get("sectorKey")
    etf_setor = SETOR_ETF.get(chave_setor)
    simbolos = [s for s, _ in INDICES_MERCADO]
    rotulos = {s: nome for s, nome in INDICES_MERCADO}
    if etf_setor:
        simbolos = [etf_setor[0]] + simbolos
        rotulos[etf_setor[0]] = f"ETF do Setor — {etf_setor[1]} ({etf_setor[0]})"
    macro_dados = fetch_indicadores_macro(tuple(simbolos), data_ini, data_fim)
    for sym in simbolos:
        if sym not in macro_dados:
            continue
        d_ind = macro_dados[sym]
        _xc(mc, f"B{linha}", rotulos.get(sym, sym))
        _xc(mc, f"C{linha}", d_ind.get("ultimo"), fmt=FMT_NUM2)
        var = d_ind.get("variacao")
        _xc(mc, f"D{linha}", var if var is not None else None, fmt=FMT_PCT)
        linha += 1

    linha += 1
    _xc(mc, f"B{linha}", "Fontes e Links", font=_XL_SUB_FONT, fill=_XL_SUB_FILL)
    linha += 1
    _xlink(mc, f"B{linha}", "Yahoo Finance — Perfil",
           f"https://finance.yahoo.com/quote/{t}/profile/")
    linha += 1
    if chave_setor:
        _xlink(mc, f"B{linha}", f"Yahoo Finance — Setor: {perfil.get('sector')}",
               f"https://finance.yahoo.com/sectors/{chave_setor}/")
        linha += 1
    _xlink(mc, f"B{linha}", "Yahoo Finance — Resumo", f"https://finance.yahoo.com/quote/{t}/")

    # ---------------- OPÇÕES ----------------
    op = ws["opc"]
    for col in ["B", "C", "D", "E", "F", "G", "H", "I", "J"]:
        op.column_dimensions[col].width = 16
    _xl_titulo(op, "B1", f"Opções — {ticker_ativo}")
    expiracoes = fetch_opcoes_expiracoes(ticker_ativo)
    preco_op = fetch_preco_corrente(ticker_ativo)
    if preco_op:
        _xc(op, "B3", "Preço atual", bold=True)
        _xc(op, "C3", preco_op, fmt=FMT_PRICE)

    if not expiracoes:
        _xc(op, "B5", "Sem opções cotadas disponíveis no Yahoo Finance para este ticker.")
    else:
        expiracao = expiracoes[0]
        _xc(op, "B4", "Expiração apresentada", bold=True)
        _xc(op, "C4", _fmt_data_iso(expiracao))
        _xc(op, "E3", "Expirações disponíveis", bold=True)
        _xc(op, "E4", ", ".join(expiracoes[:12]) + (" ..." if len(expiracoes) > 12 else ""))

        calls, puts = fetch_cadeia_opcoes(ticker_ativo, expiracao)
        pcr = _calcular_put_call_ratio(calls, puts)
        _xc(op, "B5", "Put/Call Ratio (volume)", bold=True)
        if pcr["pcr_volume"] is not None:
            _xc(op, "C5", pcr["pcr_volume"], fmt=FMT_NUM2)
        _xc(op, "D5", "Put/Call Ratio (OI)", bold=True)
        if pcr["pcr_open_interest"] is not None:
            _xc(op, "E5", pcr["pcr_open_interest"], fmt=FMT_NUM2)
        _xc(op, "G5", "Vol. puts / calls", bold=True)
        _xc(op, "H5", f"{pcr['volume_puts']:,.0f} / {pcr['volume_calls']:,.0f}")
        _xc(op, "I5", "OI puts / calls", bold=True)
        _xc(op, "J5", f"{pcr['oi_puts']:,.0f} / {pcr['oi_calls']:,.0f}")

        col_cfg = [
            ("contractSymbol", "Contrato", None),
            ("strike", "Strike", FMT_NUM2),
            ("lastPrice", "Último", FMT_NUM2),
            ("bid", "Compra (bid)", FMT_NUM2),
            ("ask", "Venda (ask)", FMT_NUM2),
            ("volume", "Volume", FMT_USD),
            ("openInterest", "Posições em aberto", FMT_USD),
            ("impliedVolatility", "Volat. implícita", FMT_PCT),
        ]

        def _escrever_cadeia(ws_op, df, linha_ini, titulo):
            _xc(ws_op, f"B{linha_ini}", titulo, font=_XL_SUB_FONT, fill=_XL_SUB_FILL)
            cab = linha_ini + 1
            cols = ["B", "C", "D", "E", "F", "G", "H", "I"]
            for c, (_, rotulo, _) in zip(cols, col_cfg):
                _xc(ws_op, f"{c}{cab}", rotulo, font=_XL_HDR_FONT, fill=_XL_HDR_FILL,
                    align="center")
            if df is None or df.empty:
                _xc(ws_op, f"B{cab+1}", "Sem contratos para esta expiração.")
                return cab + 2
            r = cab + 1
            for _, registo in df.iterrows():
                for c, (campo, _, fmt) in zip(cols, col_cfg):
                    if campo not in df.columns:
                        continue
                    valor = registo[campo]
                    if pd.isna(valor):
                        continue
                    _xc(ws_op, f"{c}{r}", float(valor) if fmt else str(valor), fmt=fmt)
                r += 1
            return r + 1

        prox = _escrever_cadeia(op, calls, 8, "CALLS (compra)")
        prox = _escrever_cadeia(op, puts, prox, "PUTS (venda)")

        prox += 1
        _xc(op, f"B{prox}", "Fontes e Links", font=_XL_SUB_FONT, fill=_XL_SUB_FILL)
        _xlink(op, f"B{prox+1}", "Yahoo Finance — Opções",
               f"https://finance.yahoo.com/quote/{t}/options/")
        _xlink(op, f"B{prox+2}", "Yahoo Finance — Resumo",
               f"https://finance.yahoo.com/quote/{t}/")

    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer


def render_app_analise(ticker_ativo):
    """Painel completo — após concluir o assistente."""
    _inject_estilos("analise")
    tem_dados = "df_inputs" in st.session_state

    default_inicio, default_fim = _intervalo_analise_default()
    data_ini = st.session_state.get("data_inicio", default_inicio)
    data_fim = st.session_state.get("data_fim", default_fim)

    st.title(ticker_ativo)
    st.caption(
        f"{_formatar_intervalo(data_ini, data_fim)} · "
        f"Carregado em {st.session_state['inputs_autofill_em']} · "
        f"Yahoo Finance + Damodaran"
    )

    (
        tab_macro, tab_hist, tab_inputs, tab_proj, tab_dcf,
        tab_conc, tab_sens, tab_mult, tab_insights, tab_sis, tab_opc, tab_exp,
    ) = st.tabs(
        [
            "Cenário Macro", "Histórico", "Parâmetros",
            "Pressupostos e Projeção", "DCF", "Concorrência",
            "Sensibilidade", "Múltiplos",
            "Insights de Analistas", "Indicadores Técnicos", "Opções", "Exportar",
        ]
    )

    with tab_inputs:
        render_folha_inputs(ticker_ativo)

    with tab_hist:
        if tem_dados:
            st.dataframe(
                preparar_tabela_display(st.session_state["df_inputs"]),
                use_container_width=True,
            )
            st.markdown("**Fontes**")
            for rotulo, url in st.session_state.get(
                "fonte_links", obter_links_fonte(ticker_ativo),
            ):
                st.markdown(f"- [{rotulo}]({url})")
        else:
            st.warning(
                "Histórico indisponível — os parâmetros foram preenchidos via Yahoo Finance."
            )

    with tab_sis:
        st.markdown("### Indicadores Técnicos (SI's)")
        st.caption(
            f"Preços de {_formatar_intervalo(data_ini, data_fim)} · Yahoo Finance"
        )

        intervalo_preco = st.selectbox(
            "Intervalo de candles",
            ["1d", "1wk"],
            index=0,
            key="sis_intervalo_preco",
        )

        df_prices, err = fetch_price_history(
            ticker_ativo,
            start=data_ini,
            end=data_fim,
            interval=intervalo_preco,
        )

        if err:
            st.error(err)
        else:
            df_si, resumo_si = calcular_indicadores_sentimento(df_prices)

            if df_si.empty or not resumo_si:
                st.warning("Não foi possível calcular os indicadores para este ticker.")
            else:
                m1, m2, m3, m4 = st.columns(4)
                m1.metric("Preço", f"{resumo_si['Preço']:.2f}",
                          help="Último preço de fecho disponível para o período selecionado.")
                m2.metric("RSI (14)", f"{resumo_si['RSI (14)']:.2f}",
                          help="Relative Strength Index a 14 períodos.")
                m3.metric("Sinal RSI", resumo_si["Sinal RSI"],
                          help="Sobrecomprado ≥70 · Sobrevendido ≤30 · Neutro entre os dois.")
                m4.metric("Histograma MACD", f"{resumo_si['Histograma MACD']:.2f}",
                          help="Diferença entre MACD e linha de Sinal.")

                m5, m6, m7 = st.columns(3)
                m5.metric("SMA 20", f"{resumo_si['SMA 20']:.2f}",
                          help="Média Móvel Simples de 20 períodos.")
                m6.metric("EMA 20", f"{resumo_si['EMA 20']:.2f}",
                          help="Média Móvel Exponencial de 20 períodos.")
                m7.metric("MACD", f"{resumo_si['MACD']:.2f}",
                          help="EMA 12 − EMA 26.")

                st.markdown("#### Últimos valores")
                tabela_si = pd.DataFrame({
                    "Indicador": list(resumo_si.keys()),
                    "Valor": [
                        f"{v:.2f}" if isinstance(v, (int, float)) else v
                        for v in resumo_si.values()
                    ],
                })
                st.dataframe(tabela_si, hide_index=True, use_container_width=True)

                st.markdown("#### Série histórica")
                colunas_chart = [
                    c for c in ["Close", "SMA_20", "EMA_20", "BB_UPPER", "BB_MID", "BB_LOWER"]
                    if c in df_si.columns
                ]
                st.line_chart(df_si[colunas_chart], use_container_width=True)

                st.markdown("#### RSI")
                st.line_chart(df_si[["RSI_14"]], use_container_width=True)

                st.markdown("#### MACD")
                st.line_chart(df_si[["MACD", "MACD_SIGNAL", "MACD_HIST"]], use_container_width=True)

                st.markdown("**Fontes**")
                for rotulo, url in obter_links_fonte_sis(ticker_ativo):
                    st.markdown(f"- [{rotulo}]({url})")

    with tab_proj:
        if tem_dados:
            with st.container(border=True):
                st.markdown("### Pressupostos de projeção (forward)")
                st.caption("Premissas futuras com origem indicada na coluna da direita.")
                render_conteudo_projecao(ticker_ativo)
        else:
            st.warning("Histórico necessário para projeções — tenta carregar novamente.")

    with tab_dcf:
        render_dcf(ticker_ativo)

    with tab_conc:
        render_concorrencia(ticker_ativo)

    with tab_sens:
        render_sensibilidade(ticker_ativo)

    with tab_mult:
        render_multiplos(ticker_ativo)

    with tab_macro:
        render_cenario_macro(ticker_ativo, data_ini, data_fim)

    with tab_insights:
        render_insights_analistas(ticker_ativo)

    with tab_opc:
        render_opcoes(ticker_ativo)

    with tab_exp:
        st.markdown("### Exportar relatório de avaliação (.xlsx)")
        st.caption(
            "Gera um ficheiro Excel com uma folha por secção e células ligadas por "
            "fórmulas reais (Parâmetros → Projeção → DCF → Sensibilidade → Resumo)."
        )
        st.markdown("**Folhas do ficheiro**")
        st.write(", ".join(XL_SHEETS.values()))

        if not tem_dados:
            st.warning("Carrega o histórico para poder exportar o relatório.")
        else:
            if st.button("Gerar Excel", type="primary", use_container_width=True):
                with st.spinner("A construir o relatório Excel..."):
                    try:
                        buffer = gerar_excel_valuation(ticker_ativo)
                    except Exception as exc:
                        buffer = None
                        st.error(f"Erro ao gerar o Excel: {exc}")
                if buffer is None:
                    st.warning(
                        "Não foi possível gerar o relatório — confirma o histórico e a projeção."
                    )
                else:
                    st.session_state["excel_export"] = buffer.getvalue()
                    st.success("Relatório pronto. Usa o botão abaixo para descarregar.")

            if st.session_state.get("excel_export"):
                nome = (
                    f"Avaliacao_{ticker_ativo}_"
                    f"{datetime.now().strftime('%Y%m%d')}.xlsx"
                )
                st.download_button(
                    "Descarregar .xlsx",
                    data=st.session_state["excel_export"],
                    file_name=nome,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )


def formatar_milhoes_usd(valor):
    try:
        return f"{float(valor) / 1_000_000:,.0f}"
    except (TypeError, ValueError):
        return "—"


def preparar_tabela_display(df):
    df_disp = df.copy()
    df_disp.columns = [f"FY{col}" for col in df_disp.columns]
    for coluna in df_disp.columns:
        df_disp[coluna] = df_disp[coluna].apply(formatar_milhoes_usd)
    return df_disp

# --- 3. LÓGICA DE EXTRAÇÃO E PROCESSAMENTO ---
def _yf_para_formato_anual(df_yf, mapeamento, ticker_symbol, limite=20):
    if df_yf is None or df_yf.empty:
        return pd.DataFrame()

    registos = []
    colunas = sorted(df_yf.columns, key=lambda c: pd.Timestamp(c), reverse=True)[:limite]
    for coluna in colunas:
        data = pd.Timestamp(coluna)
        registo = {
            "date": data.strftime("%Y-%m-%d"),
            "calendarYear": str(data.year),
            "symbol": ticker_symbol,
        }
        for nome_yf, nome_campo in mapeamento.items():
            if nome_yf not in df_yf.index:
                continue
            valor = df_yf.loc[nome_yf, coluna]
            if pd.isna(valor):
                continue
            if nome_campo == "capitalExpenditure":
                valor = abs(float(valor))
            registo[nome_campo] = float(valor)
        registos.append(registo)

    return pd.DataFrame(registos)


@st.cache_data(ttl=3600)
def fetch_yahoo_data(ticker_symbol):
    """Obtém demonstrações financeiras via Yahoo Finance."""
    try:
        dados = yf.Ticker(ticker_symbol)
        df_income = _yf_para_formato_anual(dados.financials, MAPA_YF_INCOME, ticker_symbol)
        df_balance = _yf_para_formato_anual(dados.balance_sheet, MAPA_YF_BALANCE, ticker_symbol)
        df_cashflow = _yf_para_formato_anual(dados.cashflow, MAPA_YF_CASHFLOW, ticker_symbol)

        if df_income.empty or df_balance.empty or df_cashflow.empty:
            return None, None, None, (
                f"Yahoo Finance não devolveu demonstrações completas para {ticker_symbol}. "
                "Verifica se o ticker é válido (ex.: PG, AAPL)."
            )
        return df_income, df_balance, df_cashflow, None
    except Exception as exc:
        return None, None, None, f"Erro ao obter dados do Yahoo Finance: {exc}"


@st.cache_data(ttl=3600)
def fetch_price_history(ticker_symbol, start=None, end=None, interval="1d"):
    """Obtém histórico de preços via Yahoo Finance para o intervalo indicado."""
    try:
        ticker = yf.Ticker(ticker_symbol)
        if start is not None and end is not None:
            start_str = pd.Timestamp(start).strftime("%Y-%m-%d")
            end_str = (pd.Timestamp(end) + pd.Timedelta(days=1)).strftime("%Y-%m-%d")
            hist = ticker.history(start=start_str, end=end_str, interval=interval, auto_adjust=False)
        else:
            hist = ticker.history(period="6mo", interval=interval, auto_adjust=False)
        if hist is None or hist.empty:
            return None, f"Yahoo Finance não devolveu preços para {ticker_symbol}."
        return hist, None
    except Exception as exc:
        return None, f"Erro ao obter preços do Yahoo Finance: {exc}"


SETOR_ETF = {
    "technology": ("XLK", "Tecnologia"),
    "financial-services": ("XLF", "Serviços Financeiros"),
    "healthcare": ("XLV", "Saúde"),
    "consumer-cyclical": ("XLY", "Consumo Cíclico"),
    "consumer-defensive": ("XLP", "Consumo Defensivo"),
    "energy": ("XLE", "Energia"),
    "industrials": ("XLI", "Indústria"),
    "basic-materials": ("XLB", "Materiais Básicos"),
    "utilities": ("XLU", "Serviços Públicos (Utilities)"),
    "real-estate": ("XLRE", "Imobiliário"),
    "communication-services": ("XLC", "Comunicações"),
}

INDICES_MERCADO = [
    ("^GSPC", "S&P 500"),
    ("^IXIC", "Nasdaq Composite"),
    ("^DJI", "Dow Jones Industrial"),
    ("^VIX", "VIX (Volatilidade)"),
    ("^TNX", "Tesouro EUA 10 Anos (%)"),
    ("DX-Y.NYB", "Índice do Dólar (DXY)"),
]


@st.cache_data(ttl=3600)
def fetch_perfil_empresa(ticker_symbol):
    """Perfil + múltiplos correntes da empresa (Yahoo Finance info)."""
    try:
        info = yf.Ticker(ticker_symbol).info or {}
    except Exception:
        return {}
    campos = [
        "longName", "shortName", "sector", "industry", "sectorKey", "industryKey",
        "country", "city", "website", "longBusinessSummary", "fullTimeEmployees",
        "marketCap", "currency", "financialCurrency", "exchange", "quoteType",
        "trailingPE", "forwardPE", "priceToSalesTrailing12Months", "priceToBook",
        "enterpriseToEbitda", "enterpriseToRevenue", "profitMargins", "grossMargins",
        "operatingMargins", "ebitdaMargins", "revenueGrowth", "earningsGrowth",
        "dividendYield", "returnOnEquity", "beta", "fiftyTwoWeekHigh", "fiftyTwoWeekLow",
        "targetMeanPrice", "targetHighPrice", "targetLowPrice", "targetMedianPrice",
        "recommendationMean", "recommendationKey", "numberOfAnalystOpinions", "currentPrice",
    ]
    return {chave: info.get(chave) for chave in campos}


@st.cache_data(ttl=3600)
def fetch_indicadores_macro(simbolos, start, end):
    """Último valor e variação no período para índices/ETFs de mercado."""
    if not simbolos:
        return {}
    try:
        start_str = pd.Timestamp(start).strftime("%Y-%m-%d")
        end_str = (pd.Timestamp(end) + pd.Timedelta(days=1)).strftime("%Y-%m-%d")
        dados = yf.download(
            list(simbolos), start=start_str, end=end_str,
            progress=False, auto_adjust=False,
        )
    except Exception:
        return {}
    if dados is None or dados.empty:
        return {}

    fechos = dados["Close"] if "Close" in dados.columns.get_level_values(0) else dados
    if isinstance(fechos, pd.Series):
        fechos = fechos.to_frame(name=list(simbolos)[0])

    saida = {}
    for sym in simbolos:
        if sym not in fechos.columns:
            continue
        serie = fechos[sym].dropna()
        if serie.empty:
            continue
        ini = float(serie.iloc[0])
        fim = float(serie.iloc[-1])
        saida[sym] = {
            "ultimo": fim,
            "variacao": (fim / ini - 1) if ini else None,
        }
    return saida


@st.cache_data(ttl=3600)
def fetch_insights_analistas(ticker_symbol):
    """Recomendações e revisões (upgrades/downgrades) de analistas."""
    saida = {"upgrades": None, "recomendacoes": None}
    try:
        t = yf.Ticker(ticker_symbol)
    except Exception:
        return saida
    try:
        ud = t.upgrades_downgrades
        if ud is not None and not ud.empty:
            saida["upgrades"] = ud.reset_index()
    except Exception:
        pass
    try:
        rec = t.recommendations
        if rec is not None and not rec.empty:
            saida["recomendacoes"] = rec
    except Exception:
        pass
    return saida


@st.cache_data(ttl=1800)
def fetch_noticias(ticker_symbol, limite=15):
    """Manchetes (news headlines) do Yahoo Finance com fonte, data e link."""
    try:
        bruto = yf.Ticker(ticker_symbol).news or []
    except Exception:
        return []
    noticias = []
    for item in bruto:
        conteudo = item.get("content", item) or {}
        titulo = conteudo.get("title")
        if not titulo:
            continue
        provedor = (conteudo.get("provider") or {}).get("displayName")
        data = conteudo.get("pubDate") or conteudo.get("displayTime")
        url = (
            (conteudo.get("clickThroughUrl") or {}).get("url")
            or (conteudo.get("canonicalUrl") or {}).get("url")
        )
        noticias.append({
            "titulo": titulo,
            "fonte": provedor,
            "data": data,
            "url": url,
            "resumo": conteudo.get("summary"),
        })
    return noticias[:limite]


@st.cache_data(ttl=3600)
def fetch_peers_industria(ticker_symbol):
    """Empresas rivais identificadas via indústria Yahoo Finance."""
    try:
        info = yf.Ticker(ticker_symbol).info or {}
        chave_ind = info.get("industryKey")
        if not chave_ind:
            return []
        top = yf.Industry(chave_ind).top_companies
    except Exception:
        return []
    if top is None or top.empty:
        return []
    peers = []
    for simbolo, linha in top.iterrows():
        peers.append({
            "symbol": str(simbolo),
            "name": linha.get("name"),
            "rating": linha.get("rating"),
            "peso": linha.get("market weight"),
        })
    return peers


@st.cache_data(ttl=1800)
def fetch_opcoes_expiracoes(ticker_symbol):
    """Datas de expiração disponíveis para opções (Yahoo Finance)."""
    try:
        return list(yf.Ticker(ticker_symbol).options or [])
    except Exception:
        return []


@st.cache_data(ttl=900)
def fetch_cadeia_opcoes(ticker_symbol, expiracao):
    """Cadeia de opções (calls/puts) para uma data de expiração."""
    colunas = [
        "contractSymbol", "strike", "lastPrice", "bid", "ask",
        "change", "percentChange", "volume", "openInterest",
        "impliedVolatility", "inTheMoney",
    ]
    try:
        cadeia = yf.Ticker(ticker_symbol).option_chain(expiracao)
    except Exception:
        return None, None
    def _preparar(df):
        if df is None or df.empty:
            return pd.DataFrame()
        existentes = [c for c in colunas if c in df.columns]
        return df[existentes].copy()
    return _preparar(cadeia.calls), _preparar(cadeia.puts)


@st.cache_data(ttl=1800)
def fetch_preco_corrente(ticker_symbol):
    """Último preço de mercado (para destacar strikes próximos do dinheiro)."""
    try:
        info = yf.Ticker(ticker_symbol).info or {}
        return info.get("currentPrice") or info.get("regularMarketPrice")
    except Exception:
        return None


@st.cache_data(ttl=3600)
def fetch_multiplos_comparaveis(tickers):
    """Múltiplos de mercado correntes para a tabela de comparáveis."""
    linhas = []
    for sym in tickers:
        sym = sym.strip().upper()
        if not sym:
            continue
        try:
            info = yf.Ticker(sym).info or {}
        except Exception:
            continue
        if not info.get("marketCap") and not info.get("shortName"):
            continue
        linhas.append({
            "Empresa": info.get("shortName") or info.get("longName") or sym,
            "Ticker": sym,
            "Cap. Bolsista (USD m)": (info.get("marketCap") or 0) / 1_000_000 or None,
            "EV/EBITDA": info.get("enterpriseToEbitda"),
            "EV/Vendas": info.get("enterpriseToRevenue"),
            "PER (trailing)": info.get("trailingPE"),
            "PER (forward)": info.get("forwardPE"),
            "P/Vendas": info.get("priceToSalesTrailing12Months"),
            "Margem EBITDA": info.get("ebitdaMargins"),
            "Margem Líquida": info.get("profitMargins"),
            "Cresc. Receita": info.get("revenueGrowth"),
            "Div. Yield %": info.get("dividendYield"),
            "Beta": info.get("beta"),
        })
    return linhas


@st.cache_data(ttl=3600)
def fetch_dados_concorrencia(tickers):
    """Fundamentais absolutos das comparáveis (USD m) para a folha Concorrência."""
    linhas = []
    for sym in tickers:
        sym = sym.strip().upper()
        if not sym:
            continue
        try:
            info = yf.Ticker(sym).info or {}
        except Exception:
            continue
        revenue = info.get("totalRevenue")
        op_margin = info.get("operatingMargins")
        shares = info.get("sharesOutstanding")
        book = info.get("bookValue")
        equity = (book * shares) if (book and shares) else None
        linhas.append({
            "ticker": sym,
            "nome": info.get("shortName") or info.get("longName") or sym,
            "revenue_m": (revenue / 1_000_000) if revenue else None,
            "op_income_m": (revenue * op_margin / 1_000_000) if (revenue and op_margin) else None,
            "net_income_m": (info.get("netIncomeToCommon") / 1_000_000)
            if info.get("netIncomeToCommon") else None,
            "total_assets_m": (info.get("totalAssets") / 1_000_000)
            if info.get("totalAssets") else None,
            "equity_m": (equity / 1_000_000) if equity else None,
            "market_cap_m": (info.get("marketCap") / 1_000_000) if info.get("marketCap") else None,
            "pe": info.get("trailingPE"),
            "ev_ebitda": info.get("enterpriseToEbitda"),
            "beta": info.get("beta"),
        })
    return linhas


def calcular_rsi(series_close, periodo=14):
    """Calcula o RSI (Relative Strength Index)."""
    delta = series_close.diff()
    ganhos = delta.clip(lower=0)
    perdas = -delta.clip(upper=0)

    media_ganhos = ganhos.rolling(window=periodo, min_periods=periodo).mean()
    media_perdas = perdas.rolling(window=periodo, min_periods=periodo).mean()

    rs = media_ganhos / media_perdas.replace(0, pd.NA)
    rsi = 100 - (100 / (1 + rs))
    return rsi


def calcular_indicadores_sentimento(df_prices):
    """Calcula indicadores técnicos com base em preços históricos."""
    df = df_prices.copy()

    if "Close" not in df.columns or df.empty:
        return pd.DataFrame(), {}

    close = df["Close"]

    df["SMA_20"] = close.rolling(window=20, min_periods=20).mean()
    df["EMA_20"] = close.ewm(span=20, adjust=False).mean()
    df["RSI_14"] = calcular_rsi(close, 14)

    ema_12 = close.ewm(span=12, adjust=False).mean()
    ema_26 = close.ewm(span=26, adjust=False).mean()
    df["MACD"] = ema_12 - ema_26
    df["MACD_SIGNAL"] = df["MACD"].ewm(span=9, adjust=False).mean()
    df["MACD_HIST"] = df["MACD"] - df["MACD_SIGNAL"]

    df["BB_MID"] = close.rolling(window=20, min_periods=20).mean()
    bb_std = close.rolling(window=20, min_periods=20).std()
    df["BB_UPPER"] = df["BB_MID"] + 2 * bb_std
    df["BB_LOWER"] = df["BB_MID"] - 2 * bb_std

    df_valid = df.dropna(subset=["RSI_14", "SMA_20", "EMA_20", "MACD", "MACD_SIGNAL", "MACD_HIST", "BB_UPPER", "BB_MID", "BB_LOWER"])
    ultimo = df_valid.iloc[-1] if not df_valid.empty else None
    resumo = {}

    if ultimo is not None:
        rsi = float(ultimo["RSI_14"])
        if rsi >= 70:
            sinal_rsi = "Sobrecomprado"
        elif rsi <= 30:
            sinal_rsi = "Sobrevendido"
        else:
            sinal_rsi = "Neutro"

        resumo = {
            "Preço": float(ultimo["Close"]),
            "RSI (14)": rsi,
            "Sinal RSI": sinal_rsi,
            "SMA 20": float(ultimo["SMA_20"]),
            "EMA 20": float(ultimo["EMA_20"]),
            "MACD": float(ultimo["MACD"]),
            "Sinal MACD": float(ultimo["MACD_SIGNAL"]),
            "Histograma MACD": float(ultimo["MACD_HIST"]),
            "Banda de Bollinger Superior": float(ultimo["BB_UPPER"]),
            "Banda de Bollinger Média": float(ultimo["BB_MID"]),
            "Banda de Bollinger Inferior": float(ultimo["BB_LOWER"]),
        }

    return df, resumo


def extrair_demonstracoes(ticker_symbol):
    """Obtém income, balance e cashflow via Yahoo Finance."""
    df_income, df_balance, df_cashflow, err = fetch_yahoo_data(ticker_symbol)
    if err:
        return None, None, None, "Yahoo Finance", [err]
    return df_income, df_balance, df_cashflow, "Yahoo Finance", []


def extrair_valor_unico(valor):
    """Garante um único escalar numérico, mesmo com índices/colunas duplicados."""
    if isinstance(valor, pd.Series):
        valor = valor.iloc[-1]
    try:
        return float(valor)
    except (ValueError, TypeError):
        return 0.0


def obter_rubrica(df, nomes_possiveis, coluna):
    for nome in nomes_possiveis:
        if nome in df.index:
            return extrair_valor_unico(df.loc[nome, coluna])
    return 0.0

def processar_folha_inputs(df_income, df_balance, df_cashflow):
    def clean_df(df_original, cols_to_keep):
        df_safe = df_original.copy()
        if df_safe.empty:
            return pd.DataFrame()

        if "date" in df_safe.columns:
            df_safe["date"] = pd.to_datetime(df_safe["date"], errors="coerce")
            df_safe["year"] = df_safe["date"].dt.year.astype(str)
        elif "calendarYear" in df_safe.columns:
            df_safe["year"] = df_safe["calendarYear"].astype(str)
        else:
            return pd.DataFrame()

        df_safe = df_safe.dropna(subset=["year"])
        if "date" in df_safe.columns:
            df_safe = df_safe.sort_values("date")
        df_safe = df_safe.drop_duplicates(subset="year", keep="last")

        cols_existentes = ["year"] + [c for c in cols_to_keep if c in df_safe.columns]
        if len(cols_existentes) <= 1:
            return pd.DataFrame()

        df_out = df_safe[cols_existentes].set_index("year").T
        anos_ordenados = sorted(df_out.columns, key=lambda x: int(x) if str(x).isdigit() else x)
        return df_out.reindex(columns=anos_ordenados)

    cols_is = ['revenue', 'costOfRevenue', 'grossProfit', 'operatingExpenses', 'operatingIncome', 'netIncome', 'ebitda']
    cols_bs = ['cashAndCashEquivalents', 'totalCurrentAssets', 'propertyPlantEquipmentNet', 'totalAssets', 'totalCurrentLiabilities', 'totalDebt', 'totalLiabilities', 'totalStockholdersEquity']
    cols_cf = ['netCashProvidedByOperatingActivities', 'capitalExpenditure', 'freeCashFlow']

    df_is_clean = clean_df(df_income, cols_is)
    df_bs_clean = clean_df(df_balance, cols_bs)
    df_cf_clean = clean_df(df_cashflow, cols_cf)

    if df_is_clean.empty or df_bs_clean.empty or df_cf_clean.empty:
        st.error("Falha a estruturar os dados. As tabelas não vieram com o formato de data esperado.")
        return pd.DataFrame()

    anos_comuns = [
        ano for ano in df_is_clean.columns
        if ano in df_bs_clean.columns and ano in df_cf_clean.columns
    ]
    if not anos_comuns:
        st.error("Não foi possível alinhar os anos entre as três demonstrações financeiras.")
        return pd.DataFrame()

    df_inputs_raw = pd.concat([df_is_clean, df_bs_clean, df_cf_clean], axis=0)
    df_inputs_raw = df_inputs_raw.loc[:, anos_comuns]
    df_inputs_raw = df_inputs_raw.loc[:, ~df_inputs_raw.columns.duplicated(keep="last")]

    return df_inputs_raw.rename(index=NOMES_RUBRICAS)

# --- 4. INTERFACE ---
def main():
    _inicializar_inputs()
    _garantir_metadados_manuais()
    st.session_state.setdefault("peers_tickers", ",".join(PEERS_PADRAO))
    st.session_state.setdefault("wizard_step", 0)
    st.session_state.setdefault("wizard_completo", False)

    ticker_ativo = st.session_state.get("ticker_ativo", "")
    dados_carregados = bool(st.session_state.get("inputs_autofill_em"))
    wizard_step = int(st.session_state.get("wizard_step", 0))
    wizard_completo = bool(st.session_state.get("wizard_completo", False))

    if wizard_completo and dados_carregados and ticker_ativo:
        with st.sidebar:
            render_sidebar_analise(ticker_ativo)
        n_anos = int(st.session_state.get(
            "sidebar_n_anos",
            st.session_state.get("n_anos_analise", ANOS_ANALISE_DEFAULT),
        ))
        _sincronizar_intervalo_analise(ticker_ativo, n_anos)
        render_app_analise(ticker_ativo)
    elif wizard_step >= 1:
        if wizard_step > 1 and not dados_carregados:
            st.session_state["wizard_step"] = 1
            st.rerun()
        n_anos = int(st.session_state.get("n_anos_analise", ANOS_ANALISE_DEFAULT))
        render_wizard(ticker_ativo, n_anos)
    else:
        _render_ecra_inicial()


if __name__ == "__main__":
    main()