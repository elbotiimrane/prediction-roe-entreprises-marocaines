"""
BVC Financial Dashboard
━━━━━━━━━━━━━━━━━━━━━━
Futuristic Streamlit dashboard for visualizing BVC scraped data.
Loads from bvc_financial_data.xlsx (output of scraper_v5.py).
"""

import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots
import numpy as np
from pathlib import Path
import warnings
import subprocess
import sys
import os
import json
import time as _time
from datetime import datetime, timedelta
warnings.filterwarnings("ignore")

# ══════════════════════════════════════════════════════════
# PAGE CONFIG
# ══════════════════════════════════════════════════════════
st.set_page_config(
    page_title="BVC Intelligence — ROE Analytics",
    page_icon="📡",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ══════════════════════════════════════════════════════════
# FUTURISTIC CSS — Deep Space Glassmorphism
# ══════════════════════════════════════════════════════════
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Rajdhani:wght@300;400;500;600;700&family=Orbitron:wght@400;500;700;900&display=swap');

/* ── Global ── */
html, body, [class*="css"] {
    font-family: 'Rajdhani', sans-serif;
    color: #e0e8ff;
}

.stApp {
    background: radial-gradient(ellipse at 10% 20%, #0d1b3e 0%, #050a15 40%, #0a0515 100%);
    background-attachment: fixed;
}

/* ── Hide Streamlit chrome ── */
#MainMenu, footer, header { visibility: hidden; }
.block-container { padding-top: 1rem; padding-bottom: 2rem; }

/* ── Scrollbar ── */
::-webkit-scrollbar { width: 6px; height: 6px; }
::-webkit-scrollbar-track { background: #050a15; }
::-webkit-scrollbar-thumb { background: #00d4ff44; border-radius: 3px; }
::-webkit-scrollbar-thumb:hover { background: #00d4ff88; }

/* ── Title / Hero ── */
.hero-title {
    font-family: 'Orbitron', monospace;
    font-size: 2.6rem;
    font-weight: 900;
    background: linear-gradient(135deg, #00d4ff 0%, #a855f7 50%, #00d4ff 100%);
    background-size: 200% auto;
    -webkit-background-clip: text;
    -webkit-text-fill-color: transparent;
    background-clip: text;
    animation: shine 4s linear infinite;
    letter-spacing: 0.05em;
    margin-bottom: 0;
}
.hero-sub {
    font-size: 1rem;
    color: #6b8cba;
    letter-spacing: 0.15em;
    text-transform: uppercase;
    margin-top: 0.2rem;
}
@keyframes shine {
    0%   { background-position: 0%   50%; }
    50%  { background-position: 100% 50%; }
    100% { background-position: 0%   50%; }
}

/* ── KPI cards ── */
.kpi-card {
    background: linear-gradient(135deg, rgba(255,255,255,0.05) 0%, rgba(0,212,255,0.04) 100%);
    border: 1px solid rgba(0,212,255,0.18);
    border-radius: 16px;
    padding: 1.2rem 1.5rem;
    backdrop-filter: blur(12px);
    -webkit-backdrop-filter: blur(12px);
    box-shadow: 0 8px 32px rgba(0,212,255,0.08), inset 0 1px 0 rgba(255,255,255,0.06);
    transition: all 0.3s ease;
    position: relative;
    overflow: hidden;
}
.kpi-card::before {
    content: '';
    position: absolute;
    top: 0; left: 0; right: 0;
    height: 2px;
    background: linear-gradient(90deg, transparent, #00d4ff, transparent);
    animation: scan 3s linear infinite;
}
@keyframes scan {
    0%   { transform: translateX(-100%); }
    100% { transform: translateX(100%); }
}
.kpi-label {
    font-size: 0.7rem;
    letter-spacing: 0.18em;
    text-transform: uppercase;
    color: #6b8cba;
    margin-bottom: 0.4rem;
}
.kpi-value {
    font-family: 'Orbitron', monospace;
    font-size: 2rem;
    font-weight: 700;
    color: #00d4ff;
    line-height: 1;
}
.kpi-delta {
    font-size: 0.8rem;
    margin-top: 0.3rem;
}
.kpi-positive { color: #00ff88; }
.kpi-negative { color: #ff4d6d; }
.kpi-neutral  { color: #a0aec0; }

/* ── Section titles ── */
.section-title {
    font-family: 'Orbitron', monospace;
    font-size: 0.9rem;
    letter-spacing: 0.2em;
    text-transform: uppercase;
    color: #00d4ff;
    border-left: 3px solid #00d4ff;
    padding-left: 0.8rem;
    margin: 1.5rem 0 1rem 0;
}

/* ── Glass panel ── */
.glass-panel {
    background: rgba(255,255,255,0.03);
    border: 1px solid rgba(255,255,255,0.08);
    border-radius: 12px;
    padding: 1.2rem;
    backdrop-filter: blur(10px);
    margin-bottom: 1rem;
}

/* ── Sidebar ── */
[data-testid="stSidebar"] {
    background: linear-gradient(180deg, #050d1f 0%, #0a0e1a 100%);
    border-right: 1px solid rgba(0,212,255,0.1);
}
[data-testid="stSidebar"] * { color: #b0c4de !important; }
[data-testid="stSidebar"] .stSelectbox label,
[data-testid="stSidebar"] .stMultiSelect label,
[data-testid="stSidebar"] .stSlider label {
    color: #6b8cba !important;
    font-size: 0.75rem;
    letter-spacing: 0.1em;
    text-transform: uppercase;
}

/* ── Tabs ── */
.stTabs [data-baseweb="tab-list"] {
    background: rgba(0,0,0,0.3);
    border-radius: 12px;
    padding: 4px;
    gap: 4px;
    border: 1px solid rgba(0,212,255,0.1);
}
.stTabs [data-baseweb="tab"] {
    background: transparent;
    border-radius: 8px;
    color: #6b8cba;
    font-family: 'Rajdhani', sans-serif;
    font-size: 0.85rem;
    letter-spacing: 0.08em;
    padding: 0.5rem 1.2rem;
    transition: all 0.2s;
}
.stTabs [aria-selected="true"] {
    background: linear-gradient(135deg, rgba(0,212,255,0.2), rgba(168,85,247,0.2)) !important;
    color: #00d4ff !important;
    border: 1px solid rgba(0,212,255,0.3) !important;
}

/* ── Dataframe ── */
[data-testid="stDataFrame"] {
    border: 1px solid rgba(0,212,255,0.15);
    border-radius: 8px;
}

/* ── Selectbox / Multiselect ── */
div[data-baseweb="select"] > div {
    background: rgba(0,212,255,0.05) !important;
    border-color: rgba(0,212,255,0.2) !important;
    border-radius: 8px !important;
}

/* ── Alert / info boxes ── */
.stAlert {
    background: rgba(0,212,255,0.06) !important;
    border: 1px solid rgba(0,212,255,0.2) !important;
    border-radius: 8px !important;
}

/* ── Divider ── */
hr {
    border: none;
    border-top: 1px solid rgba(0,212,255,0.1);
    margin: 1rem 0;
}

/* ── No data warning ── */
.no-data-box {
    background: rgba(168,85,247,0.08);
    border: 1px dashed rgba(168,85,247,0.4);
    border-radius: 12px;
    padding: 2.5rem;
    text-align: center;
}
.no-data-box h3 {
    font-family: 'Orbitron', monospace;
    color: #a855f7;
    margin-bottom: 0.5rem;
}
</style>
""", unsafe_allow_html=True)


# ══════════════════════════════════════════════════════════
# PLOTLY THEME
# ══════════════════════════════════════════════════════════
PLOTLY_TEMPLATE = "plotly_dark"
CYAN    = "#00d4ff"
PURPLE  = "#a855f7"
GREEN   = "#00ff88"
ORANGE  = "#f97316"
RED     = "#ff4d6d"
COLORS  = [CYAN, PURPLE, GREEN, ORANGE, RED, "#fbbf24", "#818cf8", "#34d399", "#fb7185", "#60a5fa"]

SECTOR_COLORS = {
    "Banques":                  CYAN,
    "Télécommunications":       "#fbbf24",
    "Matériaux construction":   ORANGE,
    "Mines & Chimie":           "#818cf8",
    "Mines":                    "#818cf8",
    "Agroalimentaire":          GREEN,
    "Transport & Logistique":   "#34d399",
    "Services collectivités":   "#60a5fa",
    "Assurances":               PURPLE,
    "Immobilier":               "#fb7185",
    "Distribution":             "#fbbf24",
    "Technologie":              "#a3e635",
    "Conglomérat":              "#f472b6",
    "Distribution auto":        RED,
    "Sidérurgie":               "#94a3b8",
}

def apply_chart_style(fig, height=420, title=None):
    fig.update_layout(
        template=PLOTLY_TEMPLATE,
        height=height,
        title=dict(text=title, font=dict(family="Orbitron", size=13, color=CYAN)) if title else None,
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family="Rajdhani", size=12, color="#b0c4de"),
        margin=dict(l=10, r=10, t=40 if title else 10, b=10),
        legend=dict(
            bgcolor="rgba(0,0,0,0.4)",
            bordercolor="rgba(0,212,255,0.2)",
            borderwidth=1,
        ),
    )
    fig.update_xaxes(gridcolor="rgba(255,255,255,0.05)", showgrid=True)
    fig.update_yaxes(gridcolor="rgba(255,255,255,0.05)", showgrid=True)
    return fig


# ══════════════════════════════════════════════════════════
# DATA LOADING
# ══════════════════════════════════════════════════════════
BASE_DIR    = Path(__file__).parent
EXCEL_PATH  = BASE_DIR / "bvc_financial_data.xlsx"
CSV_PATH    = BASE_DIR / "bvc_financial_data.csv"
CACHE_DIR   = BASE_DIR / "cache"
LOG_FILE    = BASE_DIR / "bvc_scraper.log"
SCRAPER_PID = BASE_DIR / "scraper.pid"

# ── Company list (dynamically imported from scraper) for progress tracking
try:
    from scraper_v5 import COMPANIES as SCRAPER_COMPANIES
    ALL_TICKERS = [(c[0], c[1]) for c in SCRAPER_COMPANIES]
except ImportError:
    ALL_TICKERS = []
    st.error("Importer scraper_v5.py a échoué. Le suivi de progression risque d'être vide.")


# ── Scraper process helpers ──────────────────────────────────────────────────
def is_scraper_running() -> bool:
    if not SCRAPER_PID.exists():
        return False
    try:
        pid = int(SCRAPER_PID.read_text().strip())
        # On Windows: check via tasklist
        result = subprocess.run(
            ["tasklist", "/FI", f"PID eq {pid}", "/NH"],
            capture_output=True, text=True
        )
        return str(pid) in result.stdout
    except Exception:
        return False

def start_scraper(force: bool = False):
    cmd = [sys.executable, str(BASE_DIR / "scraper_v5.py")]
    if force:
        cmd.append("--force")
    proc = subprocess.Popen(
        cmd,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        creationflags=subprocess.CREATE_NEW_PROCESS_GROUP if os.name == "nt" else 0,
    )
    SCRAPER_PID.write_text(str(proc.pid))
    return proc.pid

def stop_scraper():
    if not SCRAPER_PID.exists():
        return
    try:
        pid = int(SCRAPER_PID.read_text().strip())
        if os.name == "nt":
            subprocess.run(["taskkill", "/PID", str(pid), "/F", "/T"],
                           capture_output=True)
        else:
            os.kill(pid, 15)
    except Exception:
        pass
    SCRAPER_PID.unlink(missing_ok=True)

def cached_tickers() -> set:
    if not CACHE_DIR.exists():
        return set()
    return {f.stem.replace("_CS", "").replace("_", "/") for f in CACHE_DIR.glob("*.json")}

def cache_age(ticker_raw: str) -> str:
    """Return human-readable age of cache file for given ticker."""
    ticker_key = ticker_raw.replace(".", "_")
    p = CACHE_DIR / f"{ticker_key}_CS.json"
    if not p.exists():
        p = CACHE_DIR / f"{ticker_key}.json"
    if not p.exists():
        return ""
    try:
        with open(p) as f:
            ts = json.load(f).get("ts", "")
        age = datetime.now() - datetime.fromisoformat(ts)
        if age.days > 0:
            return f"{age.days}j"
        return f"{age.seconds // 3600}h{(age.seconds % 3600) // 60}m"
    except Exception:
        return "?"

def tail_log(n_lines: int = 60) -> str:
    if not LOG_FILE.exists():
        return "(pas encore de log)"
    try:
        lines = LOG_FILE.read_text(encoding="utf-8", errors="replace").splitlines()
        return "\n".join(lines[-n_lines:])
    except Exception as e:
        return f"Erreur lecture log : {e}"

@st.cache_data(ttl=300, show_spinner=False)
def load_data():
    """Load from Excel first, then CSV fallback."""
    # Try Excel
    if EXCEL_PATH.exists():
        try:
            df     = pd.read_excel(EXCEL_PATH, sheet_name="Données BVC", engine="openpyxl")
            df_cov = pd.read_excel(EXCEL_PATH, sheet_name="Couverture",  engine="openpyxl")
            return df, df_cov, "Excel"
        except Exception as e:
            st.warning(f"Erreur lecture Excel : {e}")

    # Try CSV
    if CSV_PATH.exists():
        try:
            df = pd.read_csv(CSV_PATH)
            return df, pd.DataFrame(), "CSV"
        except Exception as e:
            st.warning(f"Erreur lecture CSV : {e}")

    return pd.DataFrame(), pd.DataFrame(), None


def kpi(label, value, delta=None, delta_suffix=""):
    delta_html = ""
    if delta is not None:
        cls  = "kpi-positive" if delta > 0 else ("kpi-negative" if delta < 0 else "kpi-neutral")
        icon = "▲" if delta > 0 else ("▼" if delta < 0 else "●")
        delta_html = f'<div class="kpi-delta {cls}">{icon} {abs(delta):.1f}{delta_suffix}</div>'
    return f"""
    <div class="kpi-card">
        <div class="kpi-label">{label}</div>
        <div class="kpi-value">{value}</div>
        {delta_html}
    </div>"""


# ══════════════════════════════════════════════════════════
# MAIN APP
# ══════════════════════════════════════════════════════════

# ── Hero header
st.markdown("""
<div style="display:flex; align-items:center; gap:1rem; margin-bottom:0.5rem;">
  <div style="font-size:2.5rem;">📡</div>
  <div>
    <div class="hero-title">BVC INTELLIGENCE</div>
    <div class="hero-sub">Bourse de Casablanca · Financial Analytics Platform</div>
  </div>
</div>
<hr>
""", unsafe_allow_html=True)

# ── Load data
with st.spinner("Chargement des données..."):
    df_raw, df_cov, source = load_data()

# ── No data flag (don’t stop — Scraper tab must stay accessible)
has_data = not df_raw.empty

if not has_data:
    st.markdown("""
    <div class="no-data-box" style="margin-bottom:1rem;">
      <h3>📂 Aucune donnée trouvée</h3>
      <p style="color:#94a3b8;">Lance le scraper depuis l’onglet <strong style='color:#00d4ff;'>🚀 Scraper</strong>
      pour démarrer la collecte.</p>
    </div>
    """, unsafe_allow_html=True)

# ── Normalize columns (only if data exists)
if has_data:
    df_raw.columns = df_raw.columns.str.strip()
    if "Société" in df_raw.columns and "Année" in df_raw.columns:
        df_raw = df_raw.drop_duplicates(subset=["Société", "Année"], keep="last")
if has_data and "Année" in df_raw.columns:
    df_raw["Année"] = pd.to_numeric(df_raw["Année"], errors="coerce").astype("Int64")

ROE_COL  = next((c for c in df_raw.columns if "ROE" in c and "%" in c), None) if has_data else None
CA_COL   = next((c for c in df_raw.columns if c.startswith("CA")), None)       if has_data else None
RN_COL   = next((c for c in df_raw.columns if "Résultat Net" in c), None)      if has_data else None
CP_COL   = next((c for c in df_raw.columns if "Capitaux Propres" in c), None)  if has_data else None
TA_COL   = next((c for c in df_raw.columns if "Total Actifs" in c), None)      if has_data else None
ROA_COL  = next((c for c in df_raw.columns if "ROA" in c), None)               if has_data else None
MN_COL   = next((c for c in df_raw.columns if "Marge Nette" in c), None)       if has_data else None
DN_COL   = next((c for c in df_raw.columns if "Dette Nette" in c), None)       if has_data else None

# ── Sidebar
with st.sidebar:
    st.markdown("""
    <div style="font-family:'Orbitron',monospace; font-size:1rem; color:#00d4ff;
         letter-spacing:0.15em; text-align:center; padding:0.5rem 0 1rem 0;
         border-bottom: 1px solid rgba(0,212,255,0.15); margin-bottom:1rem;">
      ⚙ FILTRES
    </div>
    """, unsafe_allow_html=True)

    # Source badge
    st.markdown(f"<div style='font-size:0.7rem; color:#6b8cba; margin-bottom:1rem;'>📦 Source : <span style='color:#00d4ff;'>{source}</span> · {len(df_raw)} lignes</div>", unsafe_allow_html=True)

    all_sectors   = sorted(df_raw["Secteur"].dropna().unique().tolist()) if has_data and "Secteur" in df_raw.columns else []
    sel_sectors   = st.multiselect("Secteur(s)", all_sectors, default=all_sectors)

    all_years = sorted(df_raw["Année"].dropna().unique().tolist()) if has_data and "Année" in df_raw.columns else []
    if all_years:
        yr_min, yr_max = int(min(all_years)), int(max(all_years))
        sel_years = st.slider("Période", yr_min, yr_max, (yr_min, yr_max))
    else:
        sel_years = (0, 9999)

    all_companies = sorted(df_raw["Société"].dropna().unique().tolist()) if has_data and "Société" in df_raw.columns else []
    sel_company   = st.selectbox("Société (onglet Deep Dive)", all_companies or ["—"])

    st.markdown("---")
    if st.button("🔄 Rafraîchir l'affichage", use_container_width=True):
        st.cache_data.clear()
        st.rerun()

    if has_data:
        m_csv = df_raw.to_csv(index=False, encoding="utf-8-sig")
        st.download_button(
            label="⬇️ Télécharger données (CSV)",
            data=m_csv,
            file_name="bvc_financial_data.csv",
            mime="text/csv",
            use_container_width=True
        )

# ── Apply filters (guard: df_raw may be empty)
if has_data:
    mask = pd.Series([True] * len(df_raw), index=df_raw.index)
    if "Secteur" in df_raw.columns and sel_sectors:
        mask &= df_raw["Secteur"].isin(sel_sectors)
    if "Année" in df_raw.columns:
        mask &= (df_raw["Année"] >= sel_years[0]) & (df_raw["Année"] <= sel_years[1])
    df = df_raw[mask].copy()
else:
    df = pd.DataFrame()


# ══════════════════════════════════════════════════════════
# TABS
# ══════════════════════════════════════════════════════════
tab1, tab2, tab3, tab4, tab5 = st.tabs([
    "🌐  Vue d'Ensemble",
    "🔬  Société",
    "🏭  Secteurs",
    "🛡️  Qualité des Données",
    "🚀  Scraper",
])


# ══════════════════════════════════════════════════════════
# TAB 1 — OVERVIEW
# ══════════════════════════════════════════════════════════
with tab1:
    # ── KPI cards
    n_soc    = df["Société"].nunique() if "Société" in df.columns else 0
    avg_roe  = df[ROE_COL].mean()  if ROE_COL and ROE_COL in df.columns else None
    best_soc = (df.groupby("Société")[ROE_COL].mean().idxmax()
                if ROE_COL and not df.empty else "—")
    best_val = (df.groupby("Société")[ROE_COL].mean().max()
                if ROE_COL and not df.empty else None)
    avg_ca   = df[CA_COL].mean() if CA_COL and CA_COL in df.columns else None
    cover    = (df[ROE_COL].notna().sum() / len(df) * 100
                if ROE_COL and not df.empty else None)

    k1, k2, k3, k4 = st.columns(4)
    with k1:
        st.markdown(kpi("Sociétés analysées", n_soc), unsafe_allow_html=True)
    with k2:
        st.markdown(kpi("ROE moyen (%)",
                        f"{avg_roe:.1f}%" if avg_roe is not None else "—"),
                    unsafe_allow_html=True)
    with k3:
        st.markdown(kpi("Meilleur ROE moyen",
                        best_soc,
                        delta=best_val if best_val else None,
                        delta_suffix="%"),
                    unsafe_allow_html=True)
    with k4:
        st.markdown(kpi("Couverture ROE",
                        f"{cover:.0f}%" if cover is not None else "—"),
                    unsafe_allow_html=True)

    st.markdown("<div style='margin:1rem 0'></div>", unsafe_allow_html=True)

    # ── ROE Heatmap
    if ROE_COL and "Société" in df.columns and "Année" in df.columns:
        st.markdown('<div class="section-title">ROE par Société × Année</div>', unsafe_allow_html=True)
        pivot = df.pivot_table(index="Société", columns="Année", values=ROE_COL, aggfunc="mean")
        if not pivot.empty and not pivot.columns.empty:
            pivot = pivot.sort_values(by=pivot.columns[-1], ascending=False)
            
            fig_hm = go.Figure(data=go.Heatmap(
                z=pivot.values,
                x=[str(c) for c in pivot.columns],
                y=pivot.index.tolist(),
                colorscale=[
                    [0.0,  "#1a0a2e"],
                    [0.3,  "#2d1b69"],
                    [0.5,  "#7c3aed"],
                    [0.75, "#00d4ff"],
                    [1.0,  "#00ff88"],
                ],
                text=np.where(
                    pd.isna(pivot.values),
                    "",
                    np.vectorize(lambda v: f"{v:.1f}%")(np.nan_to_num(pivot.values))
                ),
                texttemplate="%{text}",
                textfont=dict(size=9, family="Rajdhani"),
                hoverongaps=False,
                colorbar=dict(
                    title=dict(text="ROE (%)", font=dict(color=CYAN, size=10)),
                    tickfont=dict(color="#b0c4de"),
                    outlinecolor="rgba(0,212,255,0.2)",
                ),
            ))
            apply_chart_style(fig_hm, height=max(380, n_soc * 22 + 80), title="ROE (%) — Heatmap")
            st.plotly_chart(fig_hm, use_container_width=True)
        else:
            st.info("Aucune donnée disponible pour afficher la Heatmap.")

    # ── Top 10 ROE bar
    col_l, col_r = st.columns(2)
    with col_l:
        if ROE_COL and "Société" in df.columns:
            st.markdown('<div class="section-title">Top 10 ROE Moyen</div>', unsafe_allow_html=True)
            top10 = (df.groupby("Société")[ROE_COL].mean()
                       .sort_values(ascending=False).head(10).reset_index())
            top10.columns = ["Société", "ROE (%)"]
            fig_bar = px.bar(top10, x="ROE (%)", y="Société", orientation="h",
                             color="ROE (%)",
                             color_continuous_scale=[[0, PURPLE], [0.5, CYAN], [1, GREEN]])
            fig_bar.update_traces(texttemplate="%{x:.1f}%", textposition="outside",
                                  textfont=dict(size=10, color="white"))
            apply_chart_style(fig_bar, height=360)
            st.plotly_chart(fig_bar, use_container_width=True)

    with col_r:
        if CA_COL and "Secteur" in df.columns:
            st.markdown('<div class="section-title">CA Moyen par Secteur (Mrd MAD)</div>', unsafe_allow_html=True)
            sec_ca = (df.groupby("Secteur")[CA_COL].mean()
                        .sort_values(ascending=True).reset_index())
            fig_sec = px.bar(sec_ca, x=CA_COL, y="Secteur", orientation="h",
                             color="Secteur",
                             color_discrete_map=SECTOR_COLORS)
            fig_sec.update_layout(showlegend=False)
            fig_sec.update_traces(texttemplate="%{x:.2f}", textposition="outside",
                                  textfont=dict(size=10))
            apply_chart_style(fig_sec, height=360)
            st.plotly_chart(fig_sec, use_container_width=True)

    # ── ROE distribution
    if ROE_COL and "Secteur" in df.columns:
        st.markdown('<div class="section-title">Distribution du ROE par Secteur</div>', unsafe_allow_html=True)
        fig_box = px.box(df.dropna(subset=[ROE_COL]),
                         x="Secteur", y=ROE_COL, color="Secteur",
                         color_discrete_map=SECTOR_COLORS,
                         points="all")
        fig_box.update_layout(showlegend=False, xaxis_tickangle=-35)
        apply_chart_style(fig_box, height=380)
        st.plotly_chart(fig_box, use_container_width=True)


# ══════════════════════════════════════════════════════════
# TAB 2 — COMPANY DEEP DIVE
# ══════════════════════════════════════════════════════════
with tab2:
    df_co = df_raw[df_raw["Société"] == sel_company].sort_values("Année") if "Société" in df_raw.columns else pd.DataFrame()

    if df_co.empty:
        st.info(f"Pas de données pour '{sel_company}'.")
    else:
        # Company header
        sector = df_co["Secteur"].iloc[0] if "Secteur" in df_co.columns else ""
        ticker = df_co["Ticker"].iloc[0] if "Ticker" in df_co.columns else ""
        years  = df_co["Année"].tolist()
        st.markdown(f"""
        <div class="glass-panel">
          <div style="font-family:'Orbitron',monospace; font-size:1.4rem; color:#00d4ff;">{sel_company}</div>
          <div style="color:#6b8cba; font-size:0.85rem; letter-spacing:0.1em;">
            {sector} &nbsp;·&nbsp; {ticker} &nbsp;·&nbsp; {min(years)}–{max(years)}
          </div>
        </div>
        """, unsafe_allow_html=True)

        # KPIs for selected company
        kc1, kc2, kc3, kc4 = st.columns(4)
        last_roe = df_co[ROE_COL].iloc[-1]  if (ROE_COL and ROE_COL in df_co.columns) else None
        avg_roe_co = df_co[ROE_COL].mean()  if (ROE_COL and ROE_COL in df_co.columns) else None
        last_ca  = df_co[CA_COL].iloc[-1]   if (CA_COL and CA_COL in df_co.columns) else None
        last_rn  = df_co[RN_COL].iloc[-1]   if (RN_COL and RN_COL in df_co.columns) else None

        with kc1:
            st.markdown(kpi("ROE actuel (%)", f"{last_roe:.1f}%" if pd.notna(last_roe) else "—"),
                        unsafe_allow_html=True)
        with kc2:
            st.markdown(kpi("ROE moyen (%)", f"{avg_roe_co:.1f}%" if pd.notna(avg_roe_co) else "—"),
                        unsafe_allow_html=True)
        with kc3:
            st.markdown(kpi("CA dernier (Mrd)", f"{last_ca:.2f}" if pd.notna(last_ca) else "—"),
                        unsafe_allow_html=True)
        with kc4:
            st.markdown(kpi("Résultat Net (Mrd)", f"{last_rn:.2f}" if pd.notna(last_rn) else "—"),
                        unsafe_allow_html=True)

        st.markdown("<div style='margin:0.5rem 0'></div>", unsafe_allow_html=True)

        # ── Trend lines
        trend_cols = [c for c in [ROE_COL, ROA_COL, MN_COL] if c and c in df_co.columns]
        if trend_cols:
            st.markdown('<div class="section-title">Évolution des Ratios de Rentabilité</div>', unsafe_allow_html=True)
            fig_trends = go.Figure()
            for i, col in enumerate(trend_cols):
                fig_trends.add_trace(go.Scatter(
                    x=df_co["Année"].astype(str), y=df_co[col],
                    mode="lines+markers",
                    name=col,
                    line=dict(color=COLORS[i], width=2.5),
                    marker=dict(size=7, symbol="circle",
                                line=dict(width=1.5, color="white")),
                ))
            apply_chart_style(fig_trends, height=360)
            st.plotly_chart(fig_trends, use_container_width=True)

        cl, cr = st.columns(2)
        with cl:
            # ── CA & Net Income
            fin_cols = [c for c in [CA_COL, RN_COL] if c and c in df_co.columns]
            if fin_cols:
                st.markdown('<div class="section-title">CA & Résultat Net (Mrd MAD)</div>', unsafe_allow_html=True)
                fig_fin = make_subplots(specs=[[{"secondary_y": True}]])
                if CA_COL and CA_COL in df_co.columns:
                    fig_fin.add_trace(go.Bar(
                        x=df_co["Année"].astype(str), y=df_co[CA_COL],
                        name="CA", marker_color=CYAN, opacity=0.7,
                    ), secondary_y=False)
                if RN_COL and RN_COL in df_co.columns:
                    fig_fin.add_trace(go.Scatter(
                        x=df_co["Année"].astype(str), y=df_co[RN_COL],
                        mode="lines+markers", name="Résultat Net",
                        line=dict(color=GREEN, width=2.5),
                        marker=dict(size=7),
                    ), secondary_y=True)
                fig_fin.update_layout(
                    template=PLOTLY_TEMPLATE,
                    paper_bgcolor="rgba(0,0,0,0)",
                    plot_bgcolor="rgba(0,0,0,0)",
                    font=dict(family="Rajdhani", color="#b0c4de"),
                    height=320,
                    margin=dict(l=10, r=10, t=10, b=10),
                    legend=dict(bgcolor="rgba(0,0,0,0.4)"),
                )
                fig_fin.update_xaxes(gridcolor="rgba(255,255,255,0.05)")
                fig_fin.update_yaxes(gridcolor="rgba(255,255,255,0.05)")
                st.plotly_chart(fig_fin, use_container_width=True)

        with cr:
            # ── Radar chart
            radar_metrics = {
                "ROE (%)": ROE_COL, "ROA (%)": ROA_COL,
                "Marge Nette (%)": MN_COL,
            }
            radar_data = {}
            for label, col in radar_metrics.items():
                if col and col in df_co.columns:
                    v = df_co[col].mean()
                    if pd.notna(v):
                        radar_data[label] = round(v, 2)

            if len(radar_data) >= 3:
                st.markdown('<div class="section-title">Profil de Rentabilité (moyennes)</div>', unsafe_allow_html=True)
                cats = list(radar_data.keys())
                vals = list(radar_data.values())
                cats += [cats[0]]; vals += [vals[0]]  # close polygon
                fig_radar = go.Figure(go.Scatterpolar(
                    r=vals, theta=cats, fill="toself",
                    fillcolor=f"rgba(0,212,255,0.1)",
                    line=dict(color=CYAN, width=2),
                    marker=dict(color=CYAN),
                ))
                fig_radar.update_layout(
                    polar=dict(
                        bgcolor="rgba(0,0,0,0)",
                        radialaxis=dict(visible=True, gridcolor="rgba(255,255,255,0.1)",
                                       color="#6b8cba"),
                        angularaxis=dict(gridcolor="rgba(255,255,255,0.1)", color="#b0c4de"),
                    ),
                    template=PLOTLY_TEMPLATE,
                    paper_bgcolor="rgba(0,0,0,0)",
                    height=320,
                    margin=dict(l=10, r=10, t=10, b=10),
                    showlegend=False,
                    font=dict(family="Rajdhani", color="#b0c4de"),
                )
                st.plotly_chart(fig_radar, use_container_width=True)

        # ── Full metrics table for this company
        st.markdown('<div class="section-title">Données Complètes</div>', unsafe_allow_html=True)
        show_cols = [c for c in df_co.columns
                     if c not in ["Société", "Ticker", "Secteur"] and not df_co[c].isna().all()]
        st.dataframe(
            df_co[show_cols].set_index("Année").style
              .format({c: "{:.2f}" for c in show_cols if c != "Année" and df_co[c].dtype in ["float64","float32"]})
              .background_gradient(subset=[ROE_COL] if ROE_COL in show_cols else [],
                                   cmap="YlGnBu"),
            use_container_width=True,
        )


# ══════════════════════════════════════════════════════════
# TAB 3 — SECTORS
# ══════════════════════════════════════════════════════════
with tab3:
    if "Secteur" not in df.columns or df.empty:
        st.info("Pas assez de données pour l'analyse sectorielle.")
    else:
        # ── Radar multi-sector ROE trend
        st.markdown('<div class="section-title">Évolution du ROE Moyen par Secteur</div>', unsafe_allow_html=True)
        if ROE_COL and "Année" in df.columns:
            sec_yr = df.groupby(["Secteur", "Année"])[ROE_COL].mean().reset_index()
            fig_line = px.line(sec_yr, x="Année", y=ROE_COL, color="Secteur",
                               color_discrete_map=SECTOR_COLORS,
                               markers=True)
            fig_line.update_traces(line_width=2.5, marker_size=7)
            apply_chart_style(fig_line, height=400, title="ROE moyen par secteur et par année")
            st.plotly_chart(fig_line, use_container_width=True)

        sl, sr = st.columns(2)
        with sl:
            # Bubble chart: CA vs ROE, size=Total Actifs
            if CA_COL and ROE_COL and TA_COL:
                st.markdown('<div class="section-title">CA vs ROE (taille = Actifs)</div>', unsafe_allow_html=True)
                bub = (df.dropna(subset=[CA_COL, ROE_COL, TA_COL])
                         .groupby("Société", as_index=False)
                         .agg({CA_COL: "mean", ROE_COL: "mean", TA_COL: "mean", "Secteur": "first"}))
                fig_bub = px.scatter(bub, x=CA_COL, y=ROE_COL, size=TA_COL,
                                     color="Secteur", color_discrete_map=SECTOR_COLORS,
                                     hover_name="Société", size_max=55,
                                     labels={CA_COL: "CA moyen (Mrd MAD)",
                                             ROE_COL: "ROE moyen (%)",
                                             TA_COL: "Total Actifs"})
                apply_chart_style(fig_bub, height=380)
                st.plotly_chart(fig_bub, use_container_width=True)

        with sr:
            # Stacked bar: avg metrics by sector
            if ROE_COL and ROA_COL:
                st.markdown('<div class="section-title">ROE vs ROA par Secteur</div>', unsafe_allow_html=True)
                prof = df.groupby("Secteur")[[ROE_COL, ROA_COL]].mean().reset_index()
                fig_prof = go.Figure()
                fig_prof.add_trace(go.Bar(name="ROE (%)", x=prof["Secteur"], y=prof[ROE_COL],
                                          marker_color=CYAN, opacity=0.85))
                fig_prof.add_trace(go.Bar(name="ROA (%)", x=prof["Secteur"], y=prof[ROA_COL],
                                          marker_color=PURPLE, opacity=0.85))
                fig_prof.update_layout(barmode="group", xaxis_tickangle=-35)
                apply_chart_style(fig_prof, height=380)
                st.plotly_chart(fig_prof, use_container_width=True)

        # ── Leverage by sector
        if DN_COL and "Secteur" in df.columns:
            st.markdown('<div class="section-title">Dette Nette Moyenne par Secteur (Mrd MAD)</div>', unsafe_allow_html=True)
            det = df.groupby("Secteur")[DN_COL].mean().sort_values().reset_index()
            fig_det = px.bar(det, x=DN_COL, y="Secteur", orientation="h",
                             color=DN_COL,
                             color_continuous_scale=[[0, GREEN], [0.5, ORANGE], [1, RED]])
            apply_chart_style(fig_det, height=380)
            st.plotly_chart(fig_det, use_container_width=True)

        # ── Summary table
        st.markdown('<div class="section-title">Synthèse Sectorielle</div>', unsafe_allow_html=True)
        agg_cols = {c: "mean" for c in [ROE_COL, ROA_COL, MN_COL, CA_COL, RN_COL] if c and c in df.columns}
        agg_cols["Société"] = "nunique"
        summary = df.groupby("Secteur").agg(agg_cols).round(2).reset_index()
        summary.rename(columns={"Société": "# Sociétés"}, inplace=True)
        st.dataframe(summary.sort_values(ROE_COL if ROE_COL in summary.columns else summary.columns[0],
                                          ascending=False),
                     use_container_width=True, hide_index=True)


# ══════════════════════════════════════════════════════════
# TAB 4 — DATA QUALITY
# ══════════════════════════════════════════════════════════
with tab4:
    st.markdown('<div class="section-title">Taux de Remplissage par Colonne</div>', unsafe_allow_html=True)

    # Completeness by column
    numeric_cols = [c for c in df_raw.columns if df_raw[c].dtype in ["float64", "float32", "int64"]]
    completeness = (df_raw[numeric_cols].notna().mean() * 100).sort_values(ascending=True).reset_index()
    completeness.columns = ["Métrique", "Complétude (%)"]

    fig_comp = px.bar(completeness, x="Complétude (%)", y="Métrique", orientation="h",
                      color="Complétude (%)",
                      color_continuous_scale=[[0, RED], [0.5, ORANGE], [0.8, CYAN], [1, GREEN]])
    fig_comp.add_vline(x=80, line_dash="dash", line_color=ORANGE,
                       annotation_text="Seuil 80%",
                       annotation_font=dict(color=ORANGE, size=10))
    apply_chart_style(fig_comp, height=max(400, len(numeric_cols) * 20 + 60),
                      title="Complétude des données (%)")
    st.plotly_chart(fig_comp, use_container_width=True)

    # Coverage heatmap (présent/absent par société)
    if ROE_COL and "Société" in df_raw.columns and "Année" in df_raw.columns:
        st.markdown('<div class="section-title">Présence du ROE par Société × Année</div>', unsafe_allow_html=True)
        pres = df_raw.pivot_table(index="Société", columns="Année",
                                   values=ROE_COL,
                                   aggfunc=lambda x: 1 if x.notna().any() else 0)
        fig_pres = go.Figure(go.Heatmap(
            z=pres.values,
            x=[str(c) for c in pres.columns],
            y=pres.index.tolist(),
            colorscale=[[0, "#1a0a2e"], [1, "#00d4ff"]],
            showscale=False,
            text=np.where(pres.values == 1, "✓", "—"),
            texttemplate="%{text}",
            textfont=dict(size=10),
            hoverongaps=False,
        ))
        apply_chart_style(fig_pres, height=max(360, len(pres) * 22 + 80),
                          title="Disponibilité du ROE (bleu = présent)")
        st.plotly_chart(fig_pres, use_container_width=True)

    # Coverage table from scraper
    if not df_cov.empty:
        st.markdown('<div class="section-title">Rapport de Couverture (Couverture BVC)</div>', unsafe_allow_html=True)
        st.dataframe(df_cov, use_container_width=True, hide_index=True)

    # Per-company stats
    st.markdown('<div class="section-title">Statistiques par Société</div>', unsafe_allow_html=True)
    if "Société" in df_raw.columns and "Année" in df_raw.columns:
        stats = []
        for soc, grp in df_raw.groupby("Société"):
            years = sorted(grp["Année"].dropna().astype(int).unique())
            gaps  = [y for y in range(min(years), max(years)+1) if y not in years] if years else []
            roe_pct = (grp[ROE_COL].notna().sum() / len(grp) * 100) if ROE_COL in grp else 0
            stats.append({
                "Société": soc,
                "Secteur": grp["Secteur"].iloc[0] if "Secteur" in grp else "",
                "Années": f"{min(years)}–{max(years)}" if years else "—",
                "N années": len(years),
                "Gaps": ", ".join(map(str, gaps)) if gaps else "—",
                "ROE dispo (%)": round(roe_pct, 0),
            })
        df_stats = pd.DataFrame(stats)
        st.dataframe(
            df_stats.style.applymap(
                lambda v: "color: #ff4d6d" if isinstance(v, str) and v != "—" and v.replace(",","").replace(" ","").isnumeric() else "",
                subset=["Gaps"]
            ),
            use_container_width=True, hide_index=True,
        )


# ══════════════════════════════════════════════════════════
# TAB 5 — SCRAPER CONTROL
# ══════════════════════════════════════════════════════════
with tab5:
    running = is_scraper_running()

    # ── Status banner
    if running:
        st.markdown(f"""
        <div style="background:rgba(0,255,136,0.08); border:1px solid rgba(0,255,136,0.35);
             border-radius:10px; padding:0.8rem 1.2rem; display:flex; align-items:center; gap:1rem;">
          <span style="font-size:1.4rem;">🟢</span>
          <div>
            <div style="font-family:'Orbitron',monospace; color:#00ff88; font-size:0.9rem;">SCRAPER ACTIF</div>
            <div style="font-size:0.75rem; color:#6b8cba;">Collecte des données en cours...</div>
          </div>
        </div>""", unsafe_allow_html=True)
    else:
        st.markdown("""
        <div style="background:rgba(0,212,255,0.05); border:1px solid rgba(0,212,255,0.2);
             border-radius:10px; padding:0.8rem 1.2rem; display:flex; align-items:center; gap:1rem;">
          <span style="font-size:1.4rem;">⚪</span>
          <div>
            <div style="font-family:'Orbitron',monospace; color:#6b8cba; font-size:0.9rem;">SCRAPER INACTIF</div>
            <div style="font-size:0.75rem; color:#3d5068;">Lance une session pour collecter les données</div>
          </div>
        </div>""", unsafe_allow_html=True)

    st.markdown("<div style='margin:1rem 0'></div>", unsafe_allow_html=True)

    # ── Control buttons
    bc1, bc2, bc3, bc4 = st.columns([1.5, 1.5, 1.5, 3])
    with bc1:
        if not running:
            if st.button("▶ Lancer le scraper", use_container_width=True,
                         type="primary", key="btn_run"):
                pid = start_scraper(force=False)
                st.success(f"Scraper démarré (PID {pid})")
                _time.sleep(1)
                st.rerun()
        else:
            st.button("▶ Lancer le scraper", use_container_width=True,
                      disabled=True, key="btn_run_dis")
    with bc2:
        if running:
            if st.button("⏹ Arrêter", use_container_width=True,
                         type="secondary", key="btn_stop"):
                stop_scraper()
                st.warning("Scraper arrêté.")
                _time.sleep(0.5)
                st.rerun()
        else:
            st.button("⏹ Arrêter", use_container_width=True,
                      disabled=True, key="btn_stop_dis")
    with bc3:
        if st.button("🔄 Force Refresh", use_container_width=True,
                     disabled=running, key="btn_force",
                     help="Ignore le cache et re-scrape toutes les sociétés"):
            pid = start_scraper(force=True)
            st.success(f"Force refresh démarré (PID {pid})")
            _time.sleep(1)
            st.rerun()

    st.markdown("<hr>", unsafe_allow_html=True)

    # ── Per-company progress grid
    st.markdown('<div class="section-title">Progression — Sociétés</div>', unsafe_allow_html=True)

    cached = cached_tickers()
    done   = sum(1 for _, tk in ALL_TICKERS
                 if tk in cached or tk.replace("/","_") in cached)
    total  = len(ALL_TICKERS)
    pct    = done / total if total else 0

    # Progress bar
    bar_html = f"""
    <div style="margin-bottom:0.8rem;">
      <div style="display:flex; justify-content:space-between; margin-bottom:4px;">
        <span style="font-size:0.8rem; color:#6b8cba;">{done} / {total} sociétés collectées</span>
        <span style="font-family:'Orbitron',monospace; color:#00d4ff; font-size:0.85rem;">{pct*100:.0f}%</span>
      </div>
      <div style="background:rgba(255,255,255,0.06); border-radius:6px; height:8px; overflow:hidden;">
        <div style="background:linear-gradient(90deg,#7c3aed,#00d4ff); height:100%;
             width:{pct*100:.1f}%; transition:width 0.5s ease;
             box-shadow:0 0 10px #00d4ff66;"></div>
      </div>
    </div>"""
    st.markdown(bar_html, unsafe_allow_html=True)

    # Grid of company tiles
    cols_per_row = 5
    rows = [ALL_TICKERS[i:i+cols_per_row]
            for i in range(0, len(ALL_TICKERS), cols_per_row)]
    for row_group in rows:
        gcols = st.columns(cols_per_row)
        for col_w, (company, ticker) in zip(gcols, row_group):
            in_cache  = (ticker in cached or
                         ticker.replace("/","_") in cached or
                         any(ticker in k for k in cached))
            age_str   = cache_age(ticker)
            bg_color  = "rgba(0,255,136,0.08)"  if in_cache else "rgba(255,255,255,0.03)"
            bd_color  = "rgba(0,255,136,0.35)"  if in_cache else "rgba(255,255,255,0.08)"
            icon      = "✓" if in_cache else "○"
            txt_color = "#00ff88" if in_cache else "#3d5068"
            col_w.markdown(f"""
            <div style="background:{bg_color}; border:1px solid {bd_color};
                 border-radius:8px; padding:0.5rem 0.6rem; text-align:center; margin-bottom:6px;">
              <div style="font-size:0.9rem; color:{txt_color}; font-weight:600;">{icon} {ticker}</div>
              <div style="font-size:0.65rem; color:#3d5068; margin-top:2px;">{company[:14]}</div>
              {f'<div style="font-size:0.6rem; color:#00d4ff55;">{age_str}</div>' if age_str else ''}
            </div>""", unsafe_allow_html=True)

    st.markdown("<hr>", unsafe_allow_html=True)

    # ── Live log
    st.markdown('<div class="section-title">Log en Temps Réel</div>',
                unsafe_allow_html=True)

    log_col, _ = st.columns([4, 1])
    with log_col:
        log_content = tail_log(60)
        st.markdown(f"""
        <div style="background:#050a15; border:1px solid rgba(0,212,255,0.15);
             border-radius:8px; padding:1rem; font-family:'Courier New',monospace;
             font-size:0.72rem; color:#7fba9e; max-height:320px; overflow-y:auto;
             white-space:pre-wrap;">{log_content}</div>
        """, unsafe_allow_html=True)

    # ── Clear log button
    if st.button("🗑 Vider le log", key="btn_clear_log"):
        if LOG_FILE.exists():
            LOG_FILE.write_text("", encoding="utf-8")
        st.rerun()

    # ── Auto-refresh while running
    if running:
        st.markdown(
            "<div style='font-size:0.7rem; color:#3d5068; text-align:center;'>"
            "🔄 Rafraîchissement automatique toutes les 5s...</div>",
            unsafe_allow_html=True)
        _time.sleep(5)
        st.rerun()


# ── Footer
st.markdown(f"""
<hr>
<div style="text-align:center; font-size:0.7rem; color:#3d5068; letter-spacing:0.1em; padding-bottom:1rem;">
  BVC INTELLIGENCE · Données : {source} · {len(df_raw)} enregistrements · {df_raw['Société'].nunique() if 'Société' in df_raw.columns else 0} sociétés
</div>
""", unsafe_allow_html=True)
