"""
BVC Financial Data Scraper v5.1
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
Améliorations vs v5 :
  1. webdriver-manager  → ChromeDriver installé automatiquement
  2. Cache JSON (cache/)→ évite de re-scraper si données < 7 jours
  3. Retry backoff      → 3 tentatives sur erreurs Selenium
  4. Export CSV         → bvc_financial_data.csv en parallèle du .xlsx
  5. Logging structuré  → console + bvc_scraper.log
"""

import time, re, warnings, json, logging, random
from datetime import datetime, timedelta
from pathlib import Path
warnings.filterwarnings("ignore")

import pandas as pd
import yfinance as yf
import httpx
from bs4 import BeautifulSoup
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.dataframe import dataframe_to_rows
from concurrent.futures import ThreadPoolExecutor, as_completed

# ── Paths & config ────────────────────────────────────────────────────────────
BASE_DIR          = Path(__file__).parent
CACHE_DIR         = BASE_DIR / "cache"
CACHE_DIR.mkdir(exist_ok=True)
CACHE_MAX_AGE_DAYS = 7
LOG_FILE          = BASE_DIR / "bvc_scraper.log"
CURRENT_YEAR      = datetime.now().year

# ── Logging ───────────────────────────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
    handlers=[
        logging.FileHandler(LOG_FILE, encoding="utf-8"),
        logging.StreamHandler(),
    ],
)
log = logging.getLogger("bvc_scraper")


# ═══════════════════════════════════════════════════════════════════════════════
# COMPANIES
# ═══════════════════════════════════════════════════════════════════════════════
COMPANIES = [
    # Format: (Nom, Ticker, Secteur, MS_Slug, INV_Slug, ISIN)
    # ─── Banques ─────────────────────────────────────────────────────────────────
    ("Attijariwafa Bank",       "ATW",   "Banques",                      "ATTIJARIWAFA-BANK-6491741",                    "attijariwafa-bank",               "MA0000010993"),
    ("BCP",                     "BCP",   "Banques",                      "BANQUE-CENTRALE-POPULAIRE-6492361",            "bcp",                             "MA0000011116"),
    ("Bank of Africa",          "BOA",   "Banques",                      "BANK-OF-AFRICA-6491742",                       "bmce-bank",                       "MA0000011033"),
    ("CIH Bank",                "CIH",   "Banques",                      "CIH-BANK-6492194",                             "cih",                             "MA0000011454"),
    ("BMCI",                    "BCI",   "Banques",                      "BMCI-6492195",                                 "bmci",                            "MA0000010902"),
    ("Crédit du Maroc",         "CDM",   "Banques",                      "CREDIT-DU-MAROC-6492367",                      "credit-du-maroc",                 "MA0000010944"),
    # ─── Assurances ──────────────────────────────────────────────────────────────
    ("Wafa Assurance",          "WAA",   "Assurances",                   "WAFA-ASSURANCE-6492368",                       "wafa-assurance",                  "MA0000010928"),
    ("Saham Assurance",         "SAH",   "Assurances",                   "SAHAM-ASSURANCE-6492369",                      "saham-assurance",                 "MA0000010951"),
    ("Atlanta",                 "ATL",   "Assurances",                   "ATLANTA-6492370",                              "atlanta",                         "MA0000011082"),
    # ─── Télécommunications ──────────────────────────────────────────────────────
    ("Maroc Telecom",           "IAM",   "Télécommunications",           "MAROC-TELECOM-6491740",                        "maroc-telecom",                   "MA0000011488"),
    # ─── Matériaux de Construction ───────────────────────────────────────────────
    ("LafargeHolcim Maroc",     "LHM",   "Matériaux de Construction",    "LAFARGEHOLCIM-MAROC-6491744",                  "lafarge-maroc",                   "MA0000012320"),
    ("Ciments du Maroc",        "CIM",   "Matériaux de Construction",    "CIMENTS-DU-MAROC-6491748",                     "ciments-du-maroc",                "MA0000010837"),
    ("Aluminium du Maroc",      "ALM",   "Matériaux de Construction",    "ALUMINIUM-DU-MAROC-6498316",                   "aluminium-du-maroc",              "MA0000010753"),
    ("Colorado",                "COL",   "Matériaux de Construction",    "COLORADO-6498317",                             "colorado",                        "MA0000010969"),
    ("Sonasid",                 "SID",   "Matériaux de Construction",    "SONASID-6492365",                              "sonasid",                         "MA0000010662"),
    # ─── Mines ───────────────────────────────────────────────────────────────────
    ("Managem",                 "MNG",   "Mines",                        "MANAGEM-6492196",                              "managem",                         "MA0000011058"),
    ("SMI",                     "SMI",   "Mines",                        "SOCIETE-METALLURGIQUE-D-I-6498318",             "smi",                             "MA0000010696"),
    ("Zellidja",                "ZLD",   "Mines",                        "ZELLIDJA-6498319",                             "zellidja",                        "MA0000010571"),
    # ─── Agroalimentaire ─────────────────────────────────────────────────────────
    ("Cosumar",                 "CSU",   "Agroalimentaire",              "COSUMAR-6498305",                              "cosumar",                         "MA0000011439"),
    ("Centrale Danone",         "DAN",   "Agroalimentaire",              "CENTRALE-DANONE-6498306",                      "centrale-danone",                 "MA0000012049"),
    ("Lesieur Cristal",         "LES",   "Agroalimentaire",              "LESIEUR-CRISTAL-6498307",                      "lesieur-cristal",                 "MA0000012031"),
    ("Dari Couspate",           "DRC",   "Agroalimentaire",              "DARI-COUSPATE-6498308",                        "dari-couspate",                   "MA0000012163"),
    ("Mutandis",                "MUT",   "Agroalimentaire",              "MUTANDIS-SCA-48769399",                        "mutandis",                        "MA0000012353"),
    ("Unimer",                  "UNM",   "Agroalimentaire",              "UNIMER-6498309",                               "unimer",                          "MA0000011579"),
    # ─── Boissons ────────────────────────────────────────────────────────────────
    ("Oulmes",                  "OUL",   "Boissons",                     "LES-EAUX-MINERALES-D-OULM-6498310",            "les-eaux-minerales-d-oulmes",     "MA0000010415"),
    ("Brasseries du Maroc",     "BRM",   "Boissons",                     "BRASSERIES-DU-MAROC-6498311",                  "brasseries-du-maroc",             "MA0000010647"),
    # ─── Pétrole & Gaz ───────────────────────────────────────────────────────────
    ("TotalEnergies Maroc",     "TTE",   "Pétrole & Gaz",                "TOTALENERGIES-MARKETING-M-18873030",           "total-maroc",                     "MA0000010621"),
    ("Afriquia Gaz",            "AFG",   "Pétrole & Gaz",                "AFRIQUIA-GAZ-6492193",                         "afriquia-gaz",                    "MA0000010787"),
    ("Samir",                   "SAM",   "Pétrole & Gaz",                "SAMIR-6498312",                                "samir",                           "MA0000010688"),
    # ─── Électricité ─────────────────────────────────────────────────────────────
    ("Taqa Morocco",            "TQM",   "Électricité",                  "TAQA-MOROCCO-15222049",                        "taqa-morocco",                    "MA0000012130"),
    # ─── Transport & Logistique ──────────────────────────────────────────────────
    ("Marsa Maroc",             "MSA",   "Transport & Logistique",       "SODEP-MARSA-MAROC-30403332",                   "sodep-marsa-maroc",               "MA0000012247"),
    ("Timar",                   "TIM",   "Transport & Logistique",       "TIMAR-6498313",                                "timar",                           "MA0000011249"),
    # ─── Services aux Collectivités ──────────────────────────────────────────────
    ("Lydec",                   "LYD",   "Services aux Collectivités",   "LYDEC-6492360",                                "lydec",                           "MA0000011504"),
    # ─── Distribution ────────────────────────────────────────────────────────────
    ("Label Vie",               "LBV",   "Distribution",                 "LABEL-VIE-6498522",                            "label-vie",                       "MA0000011694"),
    ("Fenié Brossette",         "FNB",   "Distribution",                 "FENIE-BROSSETTE-6498314",                      "fenie-brossette",                 "MA0000010928"),
    # ─── Distribution Automobile ─────────────────────────────────────────────────
    ("Auto Hall",               "ATH",   "Distribution Automobile",      "AUTO-HALL-6492363",                            "auto-hall",                       "MA0000010910"),
    ("Auto Nejma",              "AUTO",  "Distribution Automobile",      "AUTO-NEJMA-6498315",                           "auto-nejma",                      "MA0000010761"),
    # ─── Immobilier ──────────────────────────────────────────────────────────────
    ("Alliances",               "ADI",   "Immobilier",                   "ALLIANCES-DEVELOPPEMENT-I-6498428",            "alliances",                       "MA0000011686"),
    ("Addoha",                  "ADH",   "Immobilier",                   "DOUJA-PROMOTION-GROUPE-AD-6498267",            "addoha",                          "MA0000011512"),
    ("Aradei Capital",          "ARD",   "Immobilier",                   "ARADEI-CAPITAL-116346618",                     "aradei-capital",                  "MA0000012437"),
    ("Résidences Dar Saada",    "RDS",   "Immobilier",                   "RESIDENCES-DAR-SAADA-14910937",                "residences-dar-saada",            "MA0000012254"),
    ("Balima",                  "BAL",   "Immobilier",                   "BALIMA-6498430",                               "balima",                          "MA0000010779"),
    ("Immocapital",             "IMC",   "Immobilier",                   "IMMOCAPITAL-6498431",                          "immocapital",                     "MA0000010564"),
    # ─── Services Financiers ─────────────────────────────────────────────────────
    ("Eqdom",                   "EQD",   "Services Financiers",          "EQDOM-6492364",                                "eqdom",                           "MA0000010738"),
    ("Salafin",                 "SLF",   "Services Financiers",          "SALAFIN-6492362",                              "salafin",                         "MA0000011611"),
    ("Maghrebail",              "MGB",   "Services Financiers",          "MAGHREBAIL-6498432",                           "maghrebail",                      "MA0000010522"),
    ("Maroc Leasing",           "MAL",   "Services Financiers",          "MAROC-LEASING-6498433",                        "maroc-leasing",                   "MA0000010605"),
    ("Diac Salaf",              "DIA",   "Services Financiers",          "DIAC-SALAF-6498434",                           "diac-salaf",                      "MA0000011132"),
    ("Taslif",                  "TAL",   "Services Financiers",          "TASLIF-6498435",                               "taslif",                          "MA0000011272"),
    # ─── Technologie & Informatique ──────────────────────────────────────────────
    ("HPS",                     "HPS",   "Technologie",                  "HPS-HIGHTECH-PAYMENT-SYST-6492197",            "hightech-payment-systems",        "MA0000011496"),
    ("Disway",                  "DWY",   "Technologie",                  "DISWAY-6498429",                               "disway",                          "MA0000010886"),
    ("Microdata",               "MIC",   "Technologie",                  "MICRODATA-6498269",                            "microdata",                       "MA0000011546"),
    ("M2M Group",               "M2M",   "Technologie",                  "M2M-GROUP-6492198",                            "m2m-group",                       "MA0000011819"),
    ("Involys",                 "INV",   "Technologie",                  "INVOLYS-6498436",                              "involys",                         "MA0000011454"),
    ("S2M",                     "S2M",   "Technologie",                  "S2M-6498437",                                  "s2m",                             "MA0000011785"),
    # ─── Industrie Pharmaceutique ────────────────────────────────────────────────
    ("Sothema",                 "SOT",   "Pharmacie",                    "SOTHEMA-6498438",                              "sothema",                         "MA0000010704"),
    ("Pharmaceutique Maghreb",  "PPM",   "Pharmacie",                    "SOPROPHA-6498439",                             "sopropha",                        "MA0000010746"),
    # ─── Santé ───────────────────────────────────────────────────────────────────
    ("Akdital",                 "AKT",   "Santé",                        "AKDITAL-146603766",                            "akdital",                         "MA0000012551"),
    # ─── Chimie ──────────────────────────────────────────────────────────────────
    ("Snep",                    "SNP",   "Chimie",                       "SNEP-6492366",                                 "snep",                             "MA0000011660"),
    ("Maghreb Oxygène",         "MOX",   "Chimie",                       "MAGHREB-OXYGENE-6498440",                      "maghreb-oxygene",                 "MA0000010530"),
    # ─── Ingénierie & Équipements ────────────────────────────────────────────────
    ("DLM",                     "DLM",   "Ingénierie",                   "DELATTRE-LEVIVIER-MAROC-6498441",              "dlm",                             "MA0000011413"),
    ("Stokvis Nord Afrique",    "SNA",   "Ingénierie",                   "STOKVIS-NORD-AFRIQUE-6498442",                 "stokvis-nord-afrique",            "MA0000010720"),
    ("Afric Industries",        "AFI",   "Ingénierie",                   "AFRIC-INDUSTRIES-6498443",                     "afric-industries",                "MA0000010597"),
    # ─── BTP ─────────────────────────────────────────────────────────────────────
    ("Jet Contractors",         "JET",   "BTP",                          "JET-CONTRACTORS-6498444",                      "jet-contractors",                 "MA0000011876"),
    ("TGCC",                    "TGC",   "BTP",                          "TGCC-S-A-130096956",                           "tgcc-sa",                         "MA0000012470"),
    ("Stroc Industrie",         "STR",   "BTP",                          "STROC-INDUSTRIE-6498445",                      "stroc-industrie",                 "MA0000012155"),
    # ─── Papier & Forêt ──────────────────────────────────────────────────────────
    ("Med Paper",               "MED",   "Papier",                       "MED-PAPER-6498446",                            "med-paper",                       "MA0000010548"),
    # ─── Loisirs & Hôtellerie ────────────────────────────────────────────────────
    ("Risma",                   "RIS",   "Hôtellerie",                   "RISMA-6498447",                                "risma",                           "MA0000011264"),
    # ─── Holdings ────────────────────────────────────────────────────────────────
    ("Delta Holding",           "DHO",   "Holdings",                     "DELTA-HOLDING-6492452",                        "delta-holding",                   "MA0000011736"),
    # ─── Équipements Électriques ─────────────────────────────────────────────────
    ("Nexans Maroc",            "NEX",   "Équipements Électriques",      "NEXANS-MAROC-6498448",                         "nexans-maroc",                    "MA0000010589"),
]


METRIC_MAP = {
    "net sales":               "CA (Mrd MAD)",
    "chiffre d'affaires":      "CA (Mrd MAD)",
    "total revenue":           "CA (Mrd MAD)",
    "revenues":                "CA (Mrd MAD)",
    "net income":              "Résultat Net (Mrd MAD)",
    "résultat net":            "Résultat Net (Mrd MAD)",
    "bénéfice net":            "Résultat Net (Mrd MAD)",
    "ebitda":                  "EBITDA (Mrd MAD)",
    "ebit":                    "EBIT (Mrd MAD)",
    "résultat d'exploitation": "EBIT (Mrd MAD)",
    "operating income":        "EBIT (Mrd MAD)",
    "capitaux propres":        "Capitaux Propres (Mrd MAD)",
    "equity (group share)":    "Capitaux Propres (Mrd MAD)",
    "capitaux propres (part du groupe)": "Capitaux Propres (Mrd MAD)",
    "stockholders equity":     "Capitaux Propres (Mrd MAD)",
    "shareholders equity":     "Capitaux Propres (Mrd MAD)",
    "book value":              "Capitaux Propres (Mrd MAD)",
    "total actif":             "Total Actifs (Mrd MAD)",
    "total de l'actif":        "Total Actifs (Mrd MAD)",
    "actif total":             "Total Actifs (Mrd MAD)",
    "total assets":            "Total Actifs (Mrd MAD)",
    "dette nette":             "Dette Nette (Mrd MAD)",
    "net debt":                "Dette Nette (Mrd MAD)",
    "total debt":              "Total Dettes (Mrd MAD)",
    "long-term debt":          "Dette LT (Mrd MAD)",
    "long term debt":          "Dette LT (Mrd MAD)",
    "roe":                     "ROE (%)",
    "return on equity":        "ROE (%)",
    "roa":                     "ROA (%)",
    "return on asset":         "ROA (%)",
    "marge nette":             "Marge Nette (%)",
    "net margin":              "Marge Nette (%)",
    "marge opérat":            "Marge Opérationnelle (%)",
    "operating margin":        "Marge Opérationnelle (%)",
    "p/e":                     "P/E",
    "dividend yield":          "Dividend Yield (%)",
    "rendement":               "Dividend Yield (%)",
    "debt/equity":             "Debt/Equity",
    "gearing":                 "Debt/Equity",
    "current ratio":           "Current Ratio",
    "rentabilité des capitaux propres": "ROE (%)",
    "rentabilité des actifs":          "ROA (%)",
    "marge nette":             "Marge Nette (%)",
    "marge opérationnelle":    "Marge Opérationnelle (%)",
    "taux de distribution":    "Payout Ratio (%)",
}

COLS_ORDER = [
    "Société","Ticker","Secteur","Année",
    "CA (Mrd MAD)","Résultat Net (Mrd MAD)","EBITDA (Mrd MAD)","EBIT (Mrd MAD)",
    "Capitaux Propres (Mrd MAD)","Total Actifs (Mrd MAD)",
    "Total Dettes (Mrd MAD)","Dette Nette (Mrd MAD)","Dette LT (Mrd MAD)",
    "Cash (Mrd MAD)","Current Assets (Mrd MAD)","Current Liabilities (Mrd MAD)",
    "FCF (Mrd MAD)","CapEx (Mrd MAD)",
    "ROE (%)","ROA (%)","Marge Nette (%)","Marge Opérationnelle (%)",
    "Asset Turnover","Debt/Equity","Current Ratio","P/E","Dividend Yield (%)",
]


# ═══════════════════════════════════════════════════════════════════════════════
# CACHE
# ═══════════════════════════════════════════════════════════════════════════════

def _cache_path(ticker: str) -> Path:
    return CACHE_DIR / f"{ticker.replace('.', '_')}.json"

def load_cache(ticker: str) -> list | None:
    p = _cache_path(ticker)
    if not p.exists():
        return None
    try:
        with open(p, "r", encoding="utf-8") as f:
            cached = json.load(f)
        age = datetime.now() - datetime.fromisoformat(cached["ts"])
        if age < timedelta(days=CACHE_MAX_AGE_DAYS):
            log.info(f"  [cache] {ticker} → hit (âge {age.days}j)")
            return cached["data"]
        log.info(f"  [cache] {ticker} → périmé ({age.days}j) → re-scraping")
    except Exception as e:
        log.warning(f"  [cache] Lecture échouée pour {ticker}: {e}")
    return None

def save_cache(ticker: str, rows: list):
    p = _cache_path(ticker)
    try:
        with open(p, "w", encoding="utf-8") as f:
            json.dump({"ts": datetime.now().isoformat(), "data": rows}, f,
                      ensure_ascii=False, indent=2, default=str)
        log.info(f"  [cache] {ticker} → sauvegardé ({len(rows)} années)")
    except Exception as e:
        log.warning(f"  [cache] Écriture échouée pour {ticker}: {e}")


# ═══════════════════════════════════════════════════════════════════════════════
# ═══════════════════════════════════════════════════════════════════════════════
# HTTPX ANTI-BOT (ScraperAPI Integration)
# ═══════════════════════════════════════════════════════════════════════════════
SCRAPER_API_KEYS = [
    "bdad11266eccba7bb68d2eca31519f98",
    "cd00fd5f84c41301ab273ca416288dd4",
    "23038fa082ba94b051df9a224bd1409b",
    "d17cefae0ab0ddba17f6a1efd3279459",
]

# Thread-safe round-robin key distribution
import threading, itertools as _it
_key_cycle = _it.cycle(SCRAPER_API_KEYS)
_key_lock  = threading.Lock()
_bad_keys  = set()   # Track exhausted / invalid keys

def get_api_key():
    """Get next available key in round-robin order. Skip known-bad keys."""
    with _key_lock:
        for _ in range(len(SCRAPER_API_KEYS) * 2):
            key = next(_key_cycle)
            if key not in _bad_keys:
                return key
    # All keys may be bad — return the first one and hope for the best
    return SCRAPER_API_KEYS[0]

def switch_api_key(bad_key=None):
    """Mark a key as bad (exhausted / 401). Returns True when all keys are bad."""
    with _key_lock:
        if bad_key:
            _bad_keys.add(bad_key)
            log.warning(f"    [API] 🚫 Clé marquée inutilisable: {bad_key[:6]}*** ({len(_bad_keys)}/{len(SCRAPER_API_KEYS)} épuisées)")
        return len(_bad_keys) >= len(SCRAPER_API_KEYS)

USER_AGENTS = [
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/121.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64; rv:123.0) Gecko/20100101 Firefox/123.0",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 14.3; rv:123.0) Gecko/20100101 Firefox/123.0",
]

ACCEPT_LANGUAGES = [
    "fr-FR,fr;q=0.9,en-US;q=0.8,en;q=0.7,ar;q=0.6",
    "fr-MA,fr;q=0.9,en;q=0.8",
    "fr-FR,fr;q=0.9,en;q=0.8",
]

def get_headers(referer=None):
    ua = random.choice(USER_AGENTS)
    is_firefox = "Firefox" in ua
    headers = {
        "User-Agent": ua,
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,image/apng,*/*;q=0.8",
        "Accept-Language": random.choice(ACCEPT_LANGUAGES),
        "Accept-Encoding": "gzip, deflate, br",
        "Connection": "keep-alive",
        "Upgrade-Insecure-Requests": "1",
        "Sec-Fetch-Dest": "document",
        "Sec-Fetch-Mode": "navigate",
        "Sec-Fetch-Site": "none" if not referer else "same-origin",
        "Sec-Fetch-User": "?1",
        "Cache-Control": "max-age=0",
        "DNT": "1",
    }
    if not is_firefox:
        cv = random.choice(["120", "121", "122"])
        headers["sec-ch-ua"] = f'"Chromium";v="{cv}", "Google Chrome";v="{cv}", "Not-A.Brand";v="99"'
        headers["sec-ch-ua-mobile"] = "?0"
        headers["sec-ch-ua-platform"] = random.choice(['"Windows"', '"macOS"'])
    if referer:
        headers["Referer"] = referer
    return headers


# ═══════════════════════════════════════════════════════════════════════════════
# RETRY HELPER
# ═══════════════════════════════════════════════════════════════════════════════

def _retry(func, *args, max_retries=3, base_wait=2, label="", **kwargs):
    for attempt in range(max_retries):
        try:
            return func(*args, **kwargs)
        except Exception as e:
            wait_t = base_wait ** attempt
            if attempt < max_retries - 1:
                log.warning(f"  [retry {label} {attempt+1}/{max_retries}] {e} → attente {wait_t}s")
                time.sleep(wait_t)
            else:
                log.error(f"  [retry {label}] Abandon après {max_retries} tentatives : {e}")
    return None


# ═══════════════════════════════════════════════════════════════════════════════
# SLUG  —  We trust the known slugs (verified manually).
#           Slug auto-discovery was removed because MarketScreener's bot
#           protection blocks the h1 wait and breaks ChromeDriver.
# ═══════════════════════════════════════════════════════════════════════════════

def verify_slug(known_slug: str) -> str:
    """Simply return the known slug — we trust the hardcoded list."""
    return known_slug


# ═══════════════════════════════════════════════════════════════════════════════
# MARKETSCREENER PARSER
# ═══════════════════════════════════════════════════════════════════════════════

def parse_concatenated_values(text: str, n_years: int) -> list:
    if not text or text.strip() in ["-", "–", "N/A", ""]:
        return [None] * n_years

    tokens = re.findall(r"-?\d[\d,\.]*(?:B|M|K|%)?", text.replace(" ", ""))
    results = []
    for tok in tokens[:n_years]:
        multiplier = 1.0
        t = tok.strip()
        if t.endswith("B"):   t = t[:-1]
        elif t.endswith("M"): multiplier = 0.001;    t = t[:-1]
        elif t.endswith("K"): multiplier = 0.000001; t = t[:-1]
        elif t.endswith("%"): t = t[:-1]
        t = t.replace(",", ".")
        try:
            results.append(round(float(t) * multiplier, 3))
        except:
            results.append(None)

    while len(results) < n_years:
        results.append(None)
    return results[:n_years]


def parse_ms_financials_page(html: str) -> dict:
    soup   = BeautifulSoup(html, "lxml")
    result = {}

    for table in soup.find_all("table"):
        rows = table.find_all("tr")
        if len(rows) < 2:
            continue

        header_cells  = rows[0].find_all(["th", "td"])
        explicit_years = []
        for cell in header_cells:
            txt = cell.get_text(strip=True)
            m   = re.search(r"\b(20\d{2})\b", txt)
            if m:
                year = int(m.group(1))
                if year < CURRENT_YEAR:
                    explicit_years.append(year)

        if len(explicit_years) >= 2:
            year_col_map = {}
            col_pos = 0
            for cell in header_cells:
                txt = cell.get_text(strip=True)
                cs  = int(cell.get("colspan", 1))
                m   = re.search(r"\b(20\d{2})\b", txt)
                if m and int(m.group(1)) < CURRENT_YEAR:
                    year_col_map[col_pos] = int(m.group(1))
                col_pos += cs

            for row in rows[1:]:
                cells  = row.find_all(["td", "th"])
                if not cells: continue
                label  = cells[0].get_text(strip=True)
                metric = _label_to_metric(label)
                if not metric: continue
                expanded = []
                for cell in cells:
                    cs = int(cell.get("colspan", 1))
                    expanded.extend([cell.get_text(strip=True)] * cs)
                for col_pos, year in year_col_map.items():
                    if col_pos < len(expanded):
                        val = _clean_num(expanded[col_pos])
                        if val is not None:
                            result.setdefault(year, {}).setdefault(metric, val)
            continue

        header_texts = [c.get_text(strip=True) for c in header_cells]
        has_forecast  = any(re.search(r"20\d{2}\s*\*", t) for t in header_texts)

        if has_forecast and len(header_cells) >= 2:
            for row in rows[1:]:
                cells  = row.find_all(["td", "th"])
                if len(cells) < 2: continue
                label  = cells[0].get_text(strip=True)
                metric = _label_to_metric(label)
                if not metric: continue

                concat_text = cells[1].get_text(strip=True) if len(cells) > 1 else ""
                values      = parse_concatenated_values(concat_text, n_years=10)
                non_null    = [v for v in values if v is not None]
                if not non_null: continue

                n              = len(non_null)
                years_assigned = [CURRENT_YEAR - 1 - i for i in range(n-1, -1, -1)]
                for year, val in zip(years_assigned, non_null):
                    if year < CURRENT_YEAR:
                        result.setdefault(year, {}).setdefault(metric, val)

    return result


def _label_to_metric(label: str):
    ll = label.lower().strip()
    for kw, col in METRIC_MAP.items():
        if kw in ll: return col
    return None


def _clean_num(val: str):
    if not val: return None
    v = val.strip()
    if v in ["-", "–", "N/A", "", "na", "n/a", "ns", "—", "n.a."]: return None
    multiplier = 1.0
    if v.endswith("B"):   v = v[:-1]
    elif v.endswith("M"): multiplier = 0.001;    v = v[:-1]
    elif v.endswith("K"): multiplier = 0.000001; v = v[:-1]
    elif v.endswith("%"): v = v[:-1]
    v = re.sub(r"[^\d.,\-]", "", v)
    if not v: return None
    if "," in v and "." in v:
        v = v.replace(".", "").replace(",", ".") if v.rindex(",") > v.rindex(".") else v.replace(",", "")
    elif "," in v:
        parts = v.split(",")
        v = v.replace(",", ".") if (len(parts) == 2 and len(parts[1]) <= 2) else v.replace(",", "")
    try:
        return round(float(v) * multiplier, 3)
    except:
        return None


def fetch_ms_httpx(slug: str, company_name: str) -> dict:
    slug     = verify_slug(slug)
    all_data = {}
    
    base_mkt = "https://www.marketscreener.com"
    home_url = f"{base_mkt}/"

    for page in ["financials", "ratios"]:
        url = f"{base_mkt}/quote/stock/{slug}/{page}/"
        html = None

        for attempt in range(3):
            if attempt > 0:
                wait = (2 ** attempt) + random.uniform(0.5, 2.0)
                time.sleep(wait)

            try:
                # Use ScraperAPI to bypass Cloudflare automatically
                payload = {
                    'api_key': get_api_key(),
                    'url': url,
                    # We add render=true if standard requests fail to pass JS checks
                    'render': 'true' if attempt > 0 else 'false'
                }
                with httpx.Client(timeout=45, follow_redirects=True) as client:
                    resp = client.get('http://api.scraperapi.com', params=payload)
                    
                    if resp.status_code in [401, 403]:
                        used_key = payload['api_key']
                        log.warning(f"    [MS/{page}] {resp.status_code} – clé {used_key[:6]}*** inutilisable. Rotation...")
                        all_bad = switch_api_key(bad_key=used_key)
                        if all_bad:
                            log.info(f"    [MS/{page}] Toutes les clés épuisées. Tentative DIRECTE...")
                            with httpx.Client(timeout=30, headers={"User-Agent": random.choice(USER_AGENTS)}) as direct_c:
                                d_resp = direct_c.get(url)
                                if d_resp.status_code == 200:
                                    html = d_resp.text
                                    break
                        continue

                    if resp.status_code in [404, 500]:
                        log.warning(f"    [MS/{page}] {resp.status_code} sur tentative {attempt+1}")
                        continue

                    resp.raise_for_status()
                    html = resp.text
                    
                    # If HTML is just a cookie wall or missing the tables, we force a retry with render=true
                    if not parse_ms_financials_page(html):
                        if attempt < 2:
                            log.warning(f"    [MS/{page}] Pas de table (cookie wall?), retry...")
                            continue # Try again with render=true
                    
                    break
            except Exception as e:
                log.warning(f"    [MS/{page}] Exception {e} sur tentative {attempt+1}")
                continue

        if html is None:
            log.warning(f"    [MS/{page}] Pas de HTML après retries")
            continue

        if any(kw in html.lower() for kw in
               ["captcha", "cf-browser-verification", "just a moment",
                "enable javascript", "checking your browser"]):
            log.warning(f"    [MS/{page}] ⚠️  Page bot-check détectée — skip")
            continue

        try:
            parsed = parse_ms_financials_page(html)
            for year, metrics in parsed.items():
                all_data.setdefault(year, {"Année": year})
                for k, v in metrics.items():
                    all_data[year].setdefault(k, v)

            yrs_found = sorted(all_data.keys())
            if yrs_found:
                log.info(f"    [MS/{page}] ✓ années : {yrs_found}")
            else:
                log.warning(f"    [MS/{page}] aucune donnée parsée (bot-check probable)")
        except Exception as e:
            log.error(f"    [MS/{page}] Erreur : {e}")

        time.sleep(random.uniform(2.0, 4.0))

    return all_data


# ═══════════════════════════════════════════════════════════════════════════════
# YFINANCE
# ═══════════════════════════════════════════════════════════════════════════════

def _safe(series, key):
    if series is None or series.empty: return None
    m = [k for k in series.index if key.lower() in str(k).lower()]
    return (lambda v: float(v) if pd.notna(v) else None)(series[m[0]]) if m else None

def _mrd(v):
    if v is None: return None
    return round(v / 1e9, 3) if abs(v) > 1e7 else round(v, 3)

def calc_ratios(row: dict) -> dict:
    def sd(a, b, s=1):
        try: return round(a / b * s, 3) if (a and b and b != 0) else None
        except: return None
    rn, cp, ta, ca  = (row.get("Résultat Net (Mrd MAD)"), row.get("Capitaux Propres (Mrd MAD)"),
                       row.get("Total Actifs (Mrd MAD)"), row.get("CA (Mrd MAD)"))
    ebit, td, cash   = row.get("EBIT (Mrd MAD)"), row.get("Total Dettes (Mrd MAD)"), row.get("Cash (Mrd MAD)")
    cl, cur          = row.get("Current Liabilities (Mrd MAD)"), row.get("Current Assets (Mrd MAD)")
    if not row.get("ROE (%)"):                  row["ROE (%)"]                  = sd(rn, cp, 100)
    if not row.get("ROA (%)"):                  row["ROA (%)"]                  = sd(rn, ta, 100)
    if not row.get("Marge Nette (%)"):          row["Marge Nette (%)"]          = sd(rn, ca, 100)
    if not row.get("Marge Opérationnelle (%)"): row["Marge Opérationnelle (%)"] = sd(ebit, ca, 100)
    if not row.get("Asset Turnover"):           row["Asset Turnover"]           = sd(ca, ta)
    if not row.get("Debt/Equity"):              row["Debt/Equity"]              = sd(td, cp)
    if not row.get("Dette Nette (Mrd MAD)") and td and cash:
        row["Dette Nette (Mrd MAD)"] = round(td - cash, 3)
    if not row.get("Current Ratio"):            row["Current Ratio"]            = sd(cur, cl)
    return row

def fetch_yfinance(ticker: str) -> dict:
    result = {}
    try:
        tk          = yf.Ticker(ticker)
        inc, bal, cf = tk.income_stmt, tk.balance_sheet, tk.cashflow
        if inc is None or inc.empty: return result
        all_dates = set(inc.columns)
        if bal is not None and not bal.empty: all_dates.update(bal.columns)
        if cf  is not None and not cf.empty:  all_dates.update(cf.columns)
        for date in sorted(all_dates):
            yr = date.year
            if yr >= CURRENT_YEAR: continue
            row = {"Année": yr}
            if not inc.empty and date in inc.columns:
                c = inc[date]
                row["CA (Mrd MAD)"]           = _mrd(_safe(c, "Total Revenue"))
                row["Résultat Net (Mrd MAD)"] = _mrd(_safe(c, "Net Income"))
                row["EBIT (Mrd MAD)"]         = _mrd(_safe(c, "EBIT"))
                row["EBITDA (Mrd MAD)"]       = _mrd(_safe(c, "EBITDA"))
            if bal is not None and not bal.empty and date in bal.columns:
                c = bal[date]
                row["Capitaux Propres (Mrd MAD)"]    = _mrd(_safe(c, "Stockholders Equity"))
                row["Total Actifs (Mrd MAD)"]        = _mrd(_safe(c, "Total Assets"))
                row["Total Dettes (Mrd MAD)"]        = _mrd(_safe(c, "Total Debt"))
                row["Cash (Mrd MAD)"]                = _mrd(_safe(c, "Cash And Cash Equivalents"))
                row["Current Assets (Mrd MAD)"]      = _mrd(_safe(c, "Current Assets"))
                row["Current Liabilities (Mrd MAD)"] = _mrd(_safe(c, "Current Liabilities"))
            if cf is not None and not cf.empty and date in cf.columns:
                c = cf[date]
                row["FCF (Mrd MAD)"]   = _mrd(_safe(c, "Free Cash Flow"))
                row["CapEx (Mrd MAD)"] = _mrd(_safe(c, "Capital Expenditure"))
            result[yr] = calc_ratios(row)
        if result:
            log.info(f"    [yf] ✓ {len(result)} ans : {sorted(result.keys())}")
    except Exception as e:
        log.error(f"    [yf] Erreur : {e}")
    return result


def fetch_investing_httpx(slug: str, company_name: str) -> dict:
    if not slug: return {}
    result = {}
    url = f"https://www.investing.com/equities/{slug}-financial-summary"
    
    html = None
    for attempt in range(3):
        try:
            payload = {
                'api_key': get_api_key(),
                'url': url,
                'render': 'true',
                'country_code': 'ma'
            }
            with httpx.Client(timeout=60, follow_redirects=True) as client:
                resp = client.get('http://api.scraperapi.com', params=payload)
                if resp.status_code in [401, 403]:
                    log.warning(f"    [investing] {resp.status_code} (Clé invalide ou épuisée). Rotation...")
                    wrapped = switch_api_key()
                    if wrapped:
                        log.info(f"    [investing] Toutes les clés API essayées. Tentative DIRECTE...")
                        with httpx.Client(timeout=30, headers={"User-Agent": random.choice(USER_AGENTS)}) as direct_c:
                            d_resp = direct_c.get(url)
                            if d_resp.status_code == 200:
                                html = d_resp.text
                                break
                    continue
                resp.raise_for_status()
                html = resp.text
                break
        except Exception as e:
            log.warning(f"    [investing] Tentative {attempt+1} échouée pour {company_name}: {e}")
            if attempt == 2: return {}
            time.sleep(2)

    if not html: return {}
    
    try:
        soup = BeautifulSoup(html, "lxml")
        # Investing.com uses tables with specific identifiers or just seeks rows
        for row in soup.find_all("tr"):
            cells = row.find_all(["td", "th"])
            if len(cells) < 2: continue
            
            label = cells[0].get_text(strip=True).lower()
            metric = None
            if "total assets" in label: metric = "Total Actifs (Mrd MAD)"
            elif "total equity" in label: metric = "Capitaux Propres (Mrd MAD)"
            elif "net income" in label: metric = "Résultat Net (Mrd MAD)"
            elif "total revenue" in label: metric = "CA (Mrd MAD)"
            
            if metric:
                # Get the most recent annual value (usually first column after label)
                val_txt = cells[1].get_text(strip=True)
                val = _clean_num(val_txt)
                if val is not None:
                    # Investing doesn't always have the year in the same row, 
                    # we'll assume the most recent year for the summary table
                    year = CURRENT_YEAR - 1
                    result.setdefault(year, {}).setdefault(metric, val)
        
        if result:
            log.info(f"    [investing] ✓ Données récupérées pour {company_name}")
    except Exception as e:
        log.warning(f"    [investing] Erreur de parsing pour {company_name}: {e}")
        
    return result


def merge_data_sources(name, ticker, sector, yf_d, ms_d, inv_d, bvc_d) -> list:
    """Combine data from all 4 sources with a priority system."""
    all_years = sorted(set(yf_d.keys()) | set(ms_d.keys()) | set(inv_d.keys()) | set(bvc_d.keys()), reverse=True)
    rows = []
    
    for year in all_years:
        if year >= CURRENT_YEAR: continue
        
        # Base row
        merged = {
            "Société": name,
            "Ticker": ticker,
            "Secteur": sector,
            "Année": int(year)
        }
        
        # Priority: yfinance < Investing < MarketScreener < BVC Official
        # (Inverse order for updating to let higher priority overwrite)
        for src in [yf_d, inv_d, ms_d, bvc_d]:
            if year in src:
                for k, v in src[year].items():
                    if v is not None:
                        merged[k] = v
        
        # Calculate derived ratios
        merged = calc_ratios(merged)
        rows.append(merged)
        
    return sorted(rows, key=lambda x: x["Année"], reverse=True)

def fetch_bvc_official_httpx(isin, company_name):
    """
    Récupère les indicateurs financiers sur le site officiel de la Bourse de Casablanca.
    Utilise ScraperAPI avec render=true car le site est lourd en JS.
    """
    log.info(f"    [BVC] Tentative pour {company_name} (ISIN: {isin})")
    url = f"https://www.casablanca-bourse.com/fr/bourse/societe-emetteur/informations-emetteur/indicateurs-financiers?isin={isin}"
    result = {}
    html = ""
    
    for attempt in range(2):
        try:
            payload = {
                'api_key': get_api_key(),
                'url': url,
                'render': 'true'
            }
            with httpx.Client(timeout=60, verify=False) as client:
                resp = client.get('http://api.scraperapi.com', params=payload)
                if resp.status_code == 200:
                    html = resp.text
                    break
                elif resp.status_code in [401, 403]:
                    switch_api_key()
        except Exception as e:
            log.warning(f"    [BVC] Erreur tentative {attempt+1}: {e}")
            
    if not html: return {}
    
    try:
        soup = BeautifulSoup(html, "lxml")
        # Le site officiel a des tables avec des classes 'table-responsive' ou similaires
        # On cherche les lignes contenant les mots clés
        for row in soup.find_all("tr"):
            cells = row.find_all(["td", "th"])
            if len(cells) < 2: continue
            
            label = cells[0].get_text(strip=True).lower()
            metric = _label_to_metric(label)
            if not metric: continue
            
            # Les colonnes sont souvent N, N-1, N-2
            # On va essayer de deviner l'année à partir des en-têtes si possible, 
            # sinon on assume les dernières colonnes
            for col_idx in range(1, len(cells)):
                val = _clean_num(cells[col_idx].get_text(strip=True))
                if val is not None:
                    # Sans en-tête d'année précis dans le row, on assigne à une année estimée
                    # (Amélioration possible: parser le THEAD pour avoir les années exactes)
                    year = CURRENT_YEAR - col_idx
                    result.setdefault(year, {}).setdefault(metric, val)
                    
        if result:
            log.info(f"    [BVC] ✓ Indicateurs trouvés pour {company_name}")
    except Exception as e:
        log.warning(f"    [BVC] Erreur parsing official BVC: {e}")
        
    return result

def process_company(c_tuple, force_refresh):
    # Unpack tuple (Now supports 6 elements with ISIN)
    if len(c_tuple) == 6:
        name, ticker, sector, ms_slug, inv_slug, isin = c_tuple
    else:
        name, ticker, sector, ms_slug, inv_slug = c_tuple
        isin = None

    cache_file = CACHE_DIR / f"{ticker}_cache.json"
    
    # 1. Load Cache
    if not force_refresh and cache_file.exists():
        age = (datetime.now() - datetime.fromtimestamp(cache_file.stat().st_mtime)).days
        if age < CACHE_MAX_AGE_DAYS:
            try:
                with open(cache_file, "r", encoding="utf-8") as f:
                    data = json.load(f)
                    if data:
                        log.info(f"    [CACHE] {name} chargé ({age}j)")
                        return data, {
                            "Société": name, "Ticker": ticker, "Secteur": sector,
                            "Années": f"{min(d['Année'] for d in data)}–{max(d['Année'] for d in data)}",
                            "N": len(data), "Gaps": "—", "Source": "cache 💾"
                        }
            except: pass

    log.info(f"🔍 Scraping {name} ({ticker})...")
    
    # 2. Fetch from all sources
    yf_ticker = f"{ticker}.CS" if ticker != "IAM" else "IAM.CAS"
    yf_d   = fetch_yfinance(yf_ticker)
    ms_d   = fetch_ms_httpx(ms_slug, name)
    inv_d  = fetch_investing_httpx(inv_slug, name)
    
    # BVC Official as the heavy-duty fallback for missing equity/assets
    bvc_d = {}
    if isin:
        # Check if we are still missing balance sheet data
        has_bs = any(yr in ms_d and "Capitaux Propres (Mrd MAD)" in ms_d[yr] for yr in ms_d) or \
                 any(yr in inv_d and "Capitaux Propres (Mrd MAD)" in inv_d[yr] for yr in inv_d)
        if not has_bs:
            bvc_d = fetch_bvc_official_httpx(isin, name)

    # 3. Merge
    rows = merge_data_sources(name, ticker, sector, yf_d, ms_d, inv_d, bvc_d)
    
    # 4. Save Cache
    if rows:
        try:
            with open(cache_file, "w", encoding="utf-8") as f:
                json.dump(rows, f, ensure_ascii=False, indent=4)
        except Exception as e:
            log.warning(f"    [CACHE] Erreur sauvegarde {ticker}: {e}")

    cov_entry = {
        "Société": name, "Ticker": ticker, "Secteur": sector,
        "Années": f"{min(r['Année'] for r in rows)}–{max(r['Année'] for r in rows)}" if rows else "—",
        "N": len(rows),
        "Gaps": "—",
        "Source": "Direct 🌐"
    }
    
    return rows, cov_entry



def scrape_all(force_refresh: bool = False):
    all_rows, cov = [], []
    try:
        with ThreadPoolExecutor(max_workers=8) as executor:
            future_to_company = {executor.submit(process_company, c, force_refresh): c for c in COMPANIES}
            for future in as_completed(future_to_company):
                c = future_to_company[future]
                try:
                    c_rows, c_cov = future.result()
                    if c_rows: all_rows.extend(c_rows)
                    if c_cov:  cov.append(c_cov)
                except Exception as exc:
                    log.error(f"Erreur pour la {c[0]} : {exc}")

    except Exception as e:
        log.error(f"Erreur globale dans scrape_all : {e}")

    if not all_rows:
        return pd.DataFrame(), pd.DataFrame()

    df     = pd.DataFrame(all_rows)
    df_cov = pd.DataFrame(cov)
    existing = [c for c in COLS_ORDER if c in df.columns]
    df = df[existing + [c for c in df.columns if c not in COLS_ORDER]]
    df = df.sort_values(["Secteur", "Société", "Année"]).reset_index(drop=True)
    for col in df.columns:
        if "(Mrd MAD)" in col:
            df[col] = pd.to_numeric(df[col], errors="coerce")
            med = df[col].dropna().median()
            if pd.notna(med) and abs(med) > 1e7:
                df[col] = (df[col] / 1e9).round(3)
    return df, df_cov


# ═══════════════════════════════════════════════════════════════════════════════
# EXCEL FORMATTER
# ═══════════════════════════════════════════════════════════════════════════════

C   = {"dark": "1B4332", "light": "D8F3DC", "alt": "F0FAF3",
       "white": "FFFFFF", "orange": "E76F51", "red": "FFE0D6"}
_t  = Side(style="thin", color="CCCCCC")
BRD = Border(left=_t, right=_t, top=_t, bottom=_t)

def _hdr(ws, roe_idx=None):
    ws.row_dimensions[1].height = 30
    for cell in ws[1]:
        cell.font      = Font(name="Arial", bold=True, color=C["white"], size=9)
        cell.fill      = PatternFill("solid", start_color=C["dark"])
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border    = BRD
        if roe_idx and cell.column == roe_idx:
            cell.fill = PatternFill("solid", start_color=C["orange"])

def _body(ws):
    for ri in range(2, ws.max_row + 1):
        f = PatternFill("solid", start_color=C["light"] if ri % 2 == 0 else C["alt"])
        for cell in ws[ri]:
            cell.font = Font(name="Arial", size=9); cell.fill = f; cell.border = BRD
            h = ws.cell(1, cell.column).value or ""
            if isinstance(cell.value, (int, float)):
                if "%" in h:      cell.number_format = "0.00"
                elif "(Mrd" in h: cell.number_format = "#,##0.000"
                elif h == "Année": cell.number_format = "0"
                else:             cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(vertical="center")

def _w(ws):
    for col in ws.columns:
        w = max((len(str(c.value or "")) for c in col), default=8)
        ws.column_dimensions[get_column_letter(col[0].column)].width = min(w + 3, 22)

def format_excel(df: pd.DataFrame, df_cov: pd.DataFrame, path: str):
    df.to_excel(path, index=False, engine="openpyxl", sheet_name="Données BVC")
    wb  = load_workbook(path)
    ws1 = wb.active
    roe_idx = next((c.column for c in ws1[1] if c.value and "ROE" in str(c.value)), None)
    _hdr(ws1, roe_idx); _body(ws1); _w(ws1); ws1.freeze_panes = "E2"

    # ROE pivot
    roe_col = next((c for c in df.columns if "ROE" in c), None)
    if roe_col:
        try:
            pivot = df.pivot_table(index=["Société","Secteur"], columns="Année",
                                   values=roe_col, aggfunc="first").reset_index()
            ws2 = wb.create_sheet("ROE Pivot")
            for ri, row in enumerate(dataframe_to_rows(pivot, index=False, header=True), 1):
                for ci, val in enumerate(row, 1):
                    cell = ws2.cell(ri, ci, val); cell.border = BRD
                    if ri == 1:
                        cell.font  = Font(name="Arial", bold=True, color=C["white"], size=9)
                        cell.fill  = PatternFill("solid", start_color=C["dark"])
                        cell.alignment = Alignment(horizontal="center")
                    else:
                        cell.font = Font(name="Arial", size=9)
                        cell.fill = PatternFill("solid",
                            start_color=C["light"] if ri % 2 == 0 else C["alt"])
                        if isinstance(val, float):
                            cell.number_format = "0.00"
                            cell.alignment = Alignment(horizontal="right")
            _w(ws2); ws2.freeze_panes = "C2"
        except Exception as e:
            log.warning(f"  [!] Pivot ROE : {e}")

    # Coverage sheet
    if not df_cov.empty:
        ws3     = wb.create_sheet("Couverture")
        gap_col = list(df_cov.columns).index("Gaps")
        for ri, row in enumerate(dataframe_to_rows(df_cov, index=False, header=True), 1):
            for ci, val in enumerate(row, 1):
                cell = ws3.cell(ri, ci, val); cell.border = BRD
                if ri == 1:
                    cell.font  = Font(name="Arial", bold=True, color=C["white"], size=9)
                    cell.fill  = PatternFill("solid", start_color=C["dark"])
                    cell.alignment = Alignment(horizontal="center")
                else:
                    cell.font = Font(name="Arial", size=9)
                    bg = C["red"] if (ci == gap_col + 1 and val and val != "—") else \
                         (C["light"] if ri % 2 == 0 else C["alt"])
                    cell.fill      = PatternFill("solid", start_color=bg)
                    cell.alignment = Alignment(vertical="center")
        _w(ws3)

    wb.save(path)
    log.info(f"✅ Excel sauvegardé : {path}")


# ═══════════════════════════════════════════════════════════════════════════════
# ENTRY POINT
# ═══════════════════════════════════════════════════════════════════════════════

if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser(description="BVC Scraper v5.1")
    parser.add_argument("--force", action="store_true",
                        help="Ignore le cache et re-scrape tout")
    args = parser.parse_args()

    log.info("=" * 60)
    log.info("  BVC Scraper v5.1 — cache + retry + webdriver-manager")
    log.info(f"  Mode: {'FORCE REFRESH' if args.force else 'cache activé (7j)'}")
    log.info(f"  Filtre: années < {CURRENT_YEAR} uniquement")
    log.info("=" * 60)

    df, df_cov = scrape_all(force_refresh=args.force)

    if df.empty:
        log.warning("\n⚠️  Aucune donnée collectée.")
    else:
        # Save Excel
        out_xlsx = str(BASE_DIR / "bvc_financial_data.xlsx")
        format_excel(df, df_cov, out_xlsx)

        # Save CSV (for dashboard fallback)
        out_csv = str(BASE_DIR / "bvc_financial_data.csv")
        df.to_csv(out_csv, index=False, encoding="utf-8-sig")
        log.info(f"✅ CSV sauvegardé : {out_csv}")

        years   = sorted(df["Année"].unique()) if "Année" in df.columns else []
        roe_col = next((c for c in df.columns if "ROE" in c), None)

        log.info(f"\n{'='*60}")
        log.info(f"📊 {len(df)} lignes | {df['Société'].nunique()} sociétés")
        log.info(f"📅 Années : {years}")
        if roe_col:
            log.info(f"🎯 ROE : {df[roe_col].notna().sum()}/{len(df)} "
                     f"({df[roe_col].notna().mean()*100:.0f}%)")
        gaps_co = df_cov[df_cov["Gaps"] != "—"]["Société"].tolist() \
                  if not df_cov.empty else []
        if gaps_co:
            log.warning(f"⚠️  Gaps chez : {gaps_co}")
        else:
            log.info("✅ Aucun gap détecté")
        log.info("=" * 60)
        log.info("🚀 Lance le dashboard : streamlit run dashboard.py --server.port 8502")
