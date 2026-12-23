"""
etf_screener.py  -  the MICS ETF screener.

Reads the newest TradingView ETF export and the newest Dataroma file, puts every fund in a
peer group, scores it against that group and writes the web screener, the feed for the deep
analysis app and an Excel workbook.

  Reads    data/*.csv            the TradingView ETF export, any file name
           dataroma_portfolio_*  from data/ or from a checkout of the Stock-Screener repo
           template.html         the page
  Writes   index.html, data.js   the screener (GitHub Pages serves these)
           etfs.json             the same funds, read by the deep analysis app
           output/MICS_ETF_Screener.xlsx

Run:  python etf_screener.py
      python etf_screener.py --standalone page.html   one file that opens without a server
"""
import argparse
import glob
import json
import math
import os
import re
import sys
from datetime import date, datetime, timezone

import numpy as np
import pandas as pd

HERE = os.path.dirname(os.path.abspath(__file__))

# ------------------------------------------------------------------ settings ----------
OUTPUT_DIR = HERE                                   # index.html, data.js, etfs.json
EXCEL_DIR = os.path.join(OUTPUT_DIR, 'output')      # the workbook
DATA_DIR = os.path.join(HERE, 'data')
DATAROMA_DIRS = [os.path.join(HERE, '_stock', 'data'), DATA_DIR]   # newest file wins

DEEP_APP_URL = 'https://mics-deep-analysis-dcxigpgnhvhywvq2599eh3.streamlit.app'
STOCK_SCREENER_URL = 'https://wealthmics.github.io/Stock-Screener/'

WEIGHTS = {'Cost and tracking': 25, 'Strength of the fund': 20, 'Momentum': 20,
           'Risk and return': 20, 'Holdings and flows': 15}
PREFERRED_AT, ACCEPTABLE_AT = 65, 45      # 65 marks out about the best one in twelve
MIN_COVERAGE = 60            # percent of expected figures needed before a verdict is given
MIN_GROUP = 8                # smaller peer groups are merged into a broader one

US_EXCHANGES = {'NYSE Arca', 'NASDAQ', 'CBOE', 'NYSE'}
YAHOO_SUFFIX = {**dict.fromkeys(US_EXCHANGES, ''), 'LSE': '.L', 'LSIN': '.L', 'XETR': '.DE'}
MAIN_EXCHANGES = {'LSE', 'LSIN', 'EURONEXT', 'XETR', 'SIX'} | US_EXCHANGES
LEAVE_OUT_PLACES = r'\bindia\b|nifty|sensex|\binde\b'      # funds that invest only here are not covered
# funds a superinvestor runs itself, so holding them says nothing
OWN_FUNDS = {'DUSA', 'DINT', 'DFNL', 'DWLD', 'FPAG', 'FPAS', 'MAVF', 'JGRW', 'TCHP', 'MINN'}

COLS = {
    'price': 'Price', 'ccy': 'Price - Currency', 'relvol': 'Relative volume, 1 day',
    'aum': 'Assets under management', 'holdings': 'Total holdings', 'cost': 'Expense ratio',
    'asset': 'Asset class', 'focus': 'Focus', 'isin': 'ISIN', 'category': 'Category',
    'exchange': 'Exchange', 'niche': 'Niche', 'strategy': 'Strategy', 'index': 'Index tracked',
    'issuer': 'Issuer', 'region': 'Holdings region',
    'domicile': 'Country or region of registration', 'inception': 'Inception date',
    'ucits': 'UCITS compliance', 'leverage': 'Leverage', 'hedged': 'Currency hedged',
    'top10': 'Top 10 weight (% in top)', 'n1': 'NAV total return, 1 year',
    'n3': 'NAV total return, 3 years', 'n5': 'NAV total return, 5 years',
    'flow12': 'Fund flows, 1 year', 'flow3': 'Fund flows, 3 months', 'flow1': 'Fund flows, 1 month',
    'beta': 'Beta, 5 years', 'gap': 'Discount/premium to NAV',
    'traded': 'Price × average volume, 30 days', 'pytd': 'Performance %, Year to date',
    'p1m': 'Performance %, 1 month', 'p3m': 'Performance %, 3 months',
    'p6m': 'Performance %, 6 months', 'p12': 'Performance %, 1 year',
    'vol': 'Volatility, 1 month', 'payout': 'Dividend treatment',
    'yield': 'Dividend yield % (indicated)', 'ema50': 'Exponential moving average, 50, 1 day',
    'rsi': 'Relative strength index, 14, 1 day', 'ema200': 'Exponential moving average, 200, 1 day',
    'hi52': 'High, 52 weeks', 'lo52': 'Low, 52 weeks', 'weighting': 'Weighting scheme',
}
TEXT = {'ccy', 'asset', 'focus', 'isin', 'category', 'exchange', 'niche', 'strategy', 'index',
        'issuer', 'region', 'domicile', 'inception', 'ucits', 'leverage', 'hedged', 'payout',
        'weighting'}
ESSENTIAL = ['price', 'ccy', 'aum', 'cost', 'asset', 'isin', 'exchange', 'ucits', 'traded']


# ------------------------------------------------------------------ reading -----------
def file_date(path):
    m = re.search(r'(\d{4}-\d{2}-\d{2})', os.path.basename(path))
    return m.group(1) if m else ''


def find_export():
    """The newest CSV in data/ that looks like a TradingView ETF export, whatever its name."""
    hits = []
    for p in glob.glob(os.path.join(DATA_DIR, '*.csv')):
        head = set(pd.read_csv(p, nrows=0).columns)
        if {'Symbol', 'ISIN', 'Expense ratio', 'Assets under management'} <= head:
            hits.append(p)
    if not hits:
        sys.exit('No TradingView ETF export found in data/. It needs at least the Symbol, ISIN, '
                 'Expense ratio and Assets under management columns.')
    return max(hits, key=lambda p: (file_date(p), os.path.basename(p)))


def load_export(path):
    raw = pd.read_csv(path, low_memory=False)
    e = pd.DataFrame({'ticker': raw['Symbol'].astype(str).str.strip(),
                      'name': raw['Description'].astype(str).str.strip()})
    for key, col in COLS.items():
        if col not in raw.columns:
            if key in ESSENTIAL:
                sys.exit(f'The export has no "{col}" column, and the build cannot work without it.')
            print(f'  [WARN] no "{col}" column, so that figure is left blank')
            e[key] = np.nan
        elif key in TEXT:
            e[key] = raw[col].astype(object).where(raw[col].notna(), None)
        else:
            e[key] = pd.to_numeric(raw[col], errors='coerce')
    return e[e['isin'].notna()].reset_index(drop=True)


def load_marquee():
    files = [p for d in DATAROMA_DIRS for p in glob.glob(os.path.join(d, 'dataroma_portfolio_*.csv'))]
    if not files:
        print('  [WARN] no Dataroma file, superinvestor columns will be empty')
        return {}, None
    path = max(files, key=file_date)
    print(f'Dataroma: {os.path.relpath(path, HERE)}')
    d = pd.read_csv(path).iloc[:, [0, 1, 3, 5]]
    d.columns = ['sym', 'name', 'held', 'top']
    return {str(r.sym).strip().replace('-', '.'): (str(r.name), int(r.held), float(r.top or 0))
            for r in d.itertuples(index=False) if pd.notna(r.held)}, file_date(path)


def load_holders():
    """{ticker: [[manager, % of that manager's portfolio, latest activity]]}, largest first.
    Written by the Stock-Screener build. The names are the text it extracted from Dataroma."""
    for d in DATAROMA_DIRS:
        try:
            with open(os.path.join(d, 'dataroma_holders.json'), encoding='utf-8') as fh:
                managers = json.load(fh)['managers']
        except (OSError, ValueError, KeyError):
            continue
        by = {}
        for m in managers.values():
            for sym, (pct, act) in m['holdings'].items():
                by.setdefault(sym.replace('-', '.'), []).append([m['name'], pct, act])
        return {k: sorted(v, key=lambda h: (-(h[1] or 0), h[0])) for k, v in by.items()}
    print('  [WARN] no holder names yet; they appear after the next Stock-Screener build')
    return {}


def holders_text(rows):
    return '; '.join(n if p is None else f'{n} ({p:g}%)' for n, p, _ in rows or []) or None


ETF_NAME = re.compile(r'\betf\b|ishares|spdr|^vanguard|proshares|vaneck|kraneshares|direxion|dir dai'
                      r'|^invesco (?!ltd)|^schwab .*etf|alerian|^davis select', re.I)


# products on the same index that do not simply hold it
NOT_TWIN = re.compile(r'\boptions?\b|\bshort -|covered call|\binverse\b|leverag|-\d+x|\b[2-9]x\b', re.I)


def words(text):
    skip = {'etf', 'trust', 'fund', 'the', 'inc', 'of', 'and'}
    return set(re.findall(r'[a-z0-9]+', str(text).lower())) - skip


def marquee_by_isin(marquee, e):
    """{isin: (holders, largest position, ticker)}. Dataroma has tickers and names but no ISIN, and a ticker
    can belong to another security elsewhere. So the ISIN is read from the ticker's own US listing,
    accepted only if the two names share a word, and everything after this joins on ISIN."""
    us = e[e['exchange'].isin(US_EXCHANGES)].drop_duplicates('ticker')
    listed = {r.ticker: (r.isin, r.name) for r in us[['ticker', 'isin', 'name']].itertuples(index=False)}
    out, clash, absent = {}, [], []
    for sym, (name, held, top) in marquee.items():
        if sym in listed:
            isin, full = listed[sym]
            if words(name) & words(full):
                out[isin] = (held, top, sym)
            else:
                clash.append(f'{sym} ({name} / {full})')
        elif ETF_NAME.search(name):
            absent.append(f'{sym} ({name})')
    print(f'  {len(out)} superinvestor held ETFs matched by ISIN')
    if clash:
        print('  [WARN] same ticker, different name, left out: ' + '; '.join(clash))
    if absent:
        print('  look like funds but are not in the ETF export: ' + '; '.join(absent))
    return out


# ------------------------------------------------------------------ currency ----------
RETURNS = ['p1m', 'p3m', 'p6m', 'pytd', 'p12', 'n1', 'n3', 'n5']


def to_usd_returns(e):
    """Put every return in US dollars.

    TradingView reports a return in the currency of the listing. Hundreds of funds trade in
    dollars and in another currency at once, and the median gap between the two is the move in
    that currency, so no outside exchange rate is needed. Currencies with too few such funds
    are left blank rather than guessed.
    """
    base = e['ccy'].replace({'GBX': 'GBP'})
    for col in RETURNS:
        g = (1 + e[col] / 100).where(e[col] > -99.9)
        t = pd.DataFrame({'isin': e['isin'], 'c': base, 'g': g}).groupby(['isin', 'c'])['g'].median().unstack()
        factor = {'USD': 1.0}
        for c in t.columns:
            if c != 'USD' and 'USD' in t.columns:
                r = (t[c] / t['USD']).dropna()
                if len(r) >= 20:
                    factor[c] = r.median()
        e[col] = (g / base.map(factor) - 1) * 100
    return e


def pick_listings(e):
    """One row per fund. Trading value is added up across every exchange it is listed on."""
    e = e[e['exchange'] != 'OTC'].copy()
    e['on_us'] = e['exchange'].isin(US_EXCHANGES)
    total = e.groupby('isin')['traded'].sum(min_count=1)
    lines = e.groupby('isin')['ticker'].size()
    best = e.groupby('isin')['traded'].transform('max')
    # US line first; then a dollar line on a main exchange if it really trades; then the busiest
    usd_ok = (e['ccy'] == 'USD') & e['exchange'].isin(MAIN_EXCHANGES) & (e['traded'] >= best * 0.05)
    e['order'] = np.where(e['on_us'], 3, np.where(usd_ok, 2, np.where(e['exchange'].isin(MAIN_EXCHANGES), 1, 0)))
    e = e.sort_values(['order', 'traded'], ascending=[False, False], na_position='last')
    u = e.drop_duplicates('isin').copy()
    u['traded'] = u['isin'].map(total)
    u['lines'] = u['isin'].map(lines)
    # One line of a fund can carry a wrong return (CSPX in London showed 1% for the year when its
    # other lines all showed 7%). With three or more lines, one that disagrees gives way.
    for c in RETURNS:
        g = e.groupby('isin')[c]
        mid, n = u['isin'].map(g.median()), u['isin'].map(g.count())
        u[c] = u[c].where(~((n >= 3) & ((u[c] - mid).abs() > 2)), mid)
    # Yahoo's symbol follows from a US, London or Xetra ticker, so prefer a line it can be read from
    known = e[e['exchange'].isin(YAHOO_SUFFIX) & e['ticker'].str.fullmatch(r'[A-Z0-9.]+')].copy()
    known = known[known['on_us'] | ~known['ticker'].str.contains('.', regex=False)]
    known['ys'] = known['ticker'].str.replace('.', '-', regex=False) + known['exchange'].map(YAHOO_SUFFIX)
    u['ys'] = u['isin'].map(known.drop_duplicates('isin').set_index('isin')['ys'])
    # a missing return on the chosen line is filled from another line of the same fund
    for c in RETURNS + ['beta', 'top10', 'holdings', 'yield']:
        u[c] = u[c].fillna(u['isin'].map(e.groupby('isin')[c].median()))
    return u.reset_index(drop=True)


# ------------------------------------------------------------------ what is covered ---
NOTE = re.compile(r'\bET[CNP]s?\b|\bipath\b|\bexchange traded notes?\b', re.I)
UCITS_HOMES = {'IE', 'LU', 'FR', 'DE', 'NL', 'ES', 'SE', 'DK', 'FI', 'BG', 'GR', 'AT', 'IT', 'PT', 'BE', 'NO', 'LI'}


def covered(r):
    """'US', 'UCITS' or None. The screener covers US listed ETFs and UCITS funds only.
    TradingView marks many exchange traded notes and leveraged products as UCITS compliant. They are
    debt, not funds, so its flag counts only for a fund registered where UCITS funds are."""
    text = f"{r['name']} {r['index'] or ''}"
    if LEAVE_OUT_PLACES and re.search(LEAVE_OUT_PLACES, re.sub(r'\bex[- ]?india\b', '', text, flags=re.I), re.I):
        return None
    if re.search(r'\bucits\b', r['name'], re.I):
        return 'UCITS'
    if NOTE.search(r['name']):
        return None
    if r['on_us']:
        return 'US'
    fund = r['asset'] not in ('Commodities', 'Currency') and not (r['isin'][:2] == 'IE' and is_levered(r))
    return 'UCITS' if r['ucits'] == 'Compliant' and r['isin'][:2] in UCITS_HOMES and fund else None


BRANDS = {'ssga': 'SPDR', 'bnp': 'BNP Paribas Easy', 'goldman': 'Goldman Sachs', 'first': 'First Trust',
          'global': 'Global X', 'legal': 'L&G', 'the': '', 'multi': '', 'investment': ''}


def tidy_name(name):
    """Drops the legal umbrella ('UBS ETF SICAV - ') and spells share class words one way."""
    t, brand = re.sub(r'\s+', ' ', name), None
    for _ in range(2):
        m = re.match(r'(.{3,60}?\b(?:plc|public limited company|sicav|icav|fcp|solutions|luxembourg|lu|ii|iv|v|vii|tr\.?)\b[^-]{0,12}?) ?- ?(.{10,})$', t, re.I)
        if not m or re.search(r'\betf\b.*\d', m.group(1), re.I):
            break
        first = m.group(1).split()[0]
        brand = BRANDS.get(first.lower(), first) if brand is None else brand
        t = m.group(2)
    t = re.sub(r'^(?:UBS ETF|iShares|Amundi) ?- (?=\w)', '', t)
    if brand and brand.split()[0].lower() not in t.lower():
        t = f'{brand} {t}'
    t = re.sub(r'\b(?:Accum\.?Ptg\.?(?: Shs)?|Accum(?:ulating)?(?: Shs| Ptg)*|Capitalisation)(?=[ -]|USD|EUR|GBP|CHF|Hedged|Unhedged|$)', 'Acc ', t)
    t = re.sub(r'\b(?:Distribution|Distributing)\b', 'Dist', t)
    t = re.sub(r'\bUCITS ETF UCITS ETF\b', 'UCITS ETF', re.sub(r'- ?UCITS ETF ?-?', 'UCITS ETF', t))
    t = re.sub(r'\s+', ' ', re.sub(r'\b(Acc|Dist)(?: (?:Acc|CAP|Dist))+\b', r'\1', t)).strip(' -')
    return t if len(t) >= 8 else name


# ------------------------------------------------------------------ peer groups -------
PLACES = [('Japan', r'\bjapan\b|topix|nikkei|\bjpx'),
          ('China and Hong Kong', r'\bchina\b|hang seng|\bcsi ?\d|hong kong|star 50|chinext'),
          ('South Korea', r'\bkorea\b|kospi'), ('Taiwan', r'\btaiwan\b'), ('Brazil', r'\bbrazil\b|ibovespa'),
          ('Canada', r'\bcanad'), ('Mexico', r'\bmexico\b'),
          ('United Kingdom', r'united kingdom|\buk\b|ftse 100|ftse 250|ftse all-share'),
          ('Germany', r'\bgermany\b|\bdax\b|\bmdax\b'), ('France', r'\bfrance\b|\bcac\b'),
          ('Switzerland', r'switzerland|\bsmi\b|\bspi\b|swiss'), ('Italy', r'\bitaly\b|ftse mib'),
          ('Spain', r'\bspain\b|ibex'), ('Australia', r'australia|asx'),
          ('Gulf markets', r'saudi|\buae\b|qatar|kuwait|\bgulf\b|\bgcc\b'),
          ('Other single countries', r'turkey|south africa|vietnam|indonesia|thailand|malaysia|poland|'
           r'philippines|singapore|sweden|netherlands|belgium|austria|norway|denmark|finland|ireland|'
           r'israel|argentina|chile|peru|colombia|greece|new zealand|egypt|\bwig20'),
          ('Eurozone', r'\bemu\b|euro stoxx|eurozone|euro area')]
REGION = {'North America': 'US', 'Global': 'Global', 'Europe': 'Europe',
          'Developed markets': 'Developed markets', 'Asia-Pacific': 'Asia Pacific',
          'Emerging markets': 'Emerging markets', 'Global Ex-U.S.': 'World ex US',
          'Latin America': 'Latin America', 'Middle East & Africa': 'Gulf markets',
          'Frontier markets': 'Emerging markets'}
NICHES = [('Semiconductors', r'semiconductor'), ('Software', r'software'), ('Cybersecurity', r'cyber'),
          ('Robotics and AI', r'robotics'), ('Biotechnology', r'biotech'), ('Banks', r'\bbanks?\b'),
          ('Gold miners', r'gold miner'), ('Aerospace and defence', r'aerospace|defen[cs]e'), ('Energy pipelines', r'mlp'),
          ('Infrastructure', r'infrastructure'), ('Nuclear and uranium', r'nuclear|uranium'),
          ('Clean energy', r'renewable|clean energy|environment|hydrogen|solar|\bwind\b'),
          ('Blockchain', r'blockchain|crypto'), ('Space', r'^space$'),
          ('Water', r'\bwater\b'), ('Agriculture and timber', r'agricult|agribus|timber|forest|\bfood\b'),
          ('Electric vehicles and batteries', r'mobility|batter|electric vehicle|lithium|autonomous'),
          ('Video games and esports', r'video game|e-?sports|gaming'),
          ('Internet and digital economy', r'internet|digital|social media|e-?commerce|cloud|fintech'),
          ('Natural resources', r'natural resources')]
OPTION_INCOME = re.compile(r'premium income|covered call|buy-?write|option income|options income|equity income boost', re.I)
US_NAME = re.compile(r'\bUSA?\b|\bU\.S\.|S&P (?:500|400|600)|Russell \d|Nasdaq|Dow Jones Ind')
SINGLE = {p[0] for p in PLACES} - {'Eurozone', 'Gulf markets'}
CRYPTO = re.compile(r'bitcoin|ethereum|crypto|solana|ripple|\bxrp\b|cardano|polkadot|avax|stellar|doge|'
                    r'\bsui\b|hype|link,|litecoin|tron', re.I)
LEVERED_NAME = re.compile(r'\b(?:[2-5]x|ultrapro|ultrashort|inverse|leveraged|leverage shares)\b|-\d+x\b', re.I)


def place_of(r):
    text = re.sub(r'\bex[- ]?(\w+)|china a[- ]?(?:shares )?incl\w*', '', f"{r['name']} {r['index'] or ''}", flags=re.I)
    for name, pat in PLACES:
        if re.search(pat, text, re.I):
            return name
    place = REGION.get(r['region'], 'Global')
    if place == 'Global' and US_NAME.search(text) and not re.search(r'\bworld\b|global|acwi|international', text, re.I):
        return 'US'
    return place


def is_levered(r):
    if re.search(r'-\d+x\b', r['name'], re.I):      # TradingView marks some of these non-leveraged
        return True
    lev = r['leverage']
    return lev != 'Non-leveraged' if lev else bool(LEVERED_NAME.search(r['name']))


def classify(r):
    """Asset class shown on the page and a chain of peer groups, narrowest first."""
    a, cat, foc = r['asset'], r['category'] or '', r['focus'] or ''
    nic, strat = r['niche'] or '', r['strategy'] or ''
    if is_levered(r):
        return 'Leveraged and inverse', ['Leveraged and inverse']
    if a == 'Equity':
        if nic == 'Single Stock':
            return 'Equity', ['Single stock products']
        if strat in ('Buy-write', 'Options collar') or OPTION_INCOME.search(r['name']):
            return 'Equity', ['Equity option income']
        place = place_of(r)
        if cat == 'High dividend yield' or strat == 'Dividends' or re.search(r'(?<!no )\bdividend', f"{r['name']} {r['index'] or ''}", re.I):
            near = place if place in ('US', 'Europe') else 'Global'
            return 'Equity', [f'{near} dividend', 'Global dividend']
        # a broad market index with an ESG or climate screen is still a broad market fund
        screened = cat == 'Sector' and nic == 'Low carbon' and not re.search(
            r'clean|renewable|solar|wind|hydrogen|energy|tech', r['name'], re.I)
        if cat == 'Sector' and not screened:
            broad = nic in ('Broad thematic', 'Broad technology', 'Low carbon', 'Consumer', '')
            for name, pat in NICHES:
                if re.search(pat, r['name'] if broad else nic, re.I):
                    return 'Equity', [name, 'Other themes']
            if nic == 'Telecoms':
                return 'Equity', ['Communication services sector']
            if nic == 'Broad technology':
                return 'Equity', ['Information technology sector']
            if re.search(r'genom', nic, re.I):
                return 'Equity', ['Biotechnology']
            if foc in ('Theme', ''):
                return 'Equity', ['Other themes']
            return 'Equity', [f'{foc} sector']
        size = {'Large cap': 'large cap', 'Mid cap': 'mid cap', 'Small cap': 'small cap',
                'Micro cap': 'small cap', 'Extended market': 'mid and small cap'}.get(foc, 'total market')
        if place == 'US':
            if 'nasdaq' in nic.lower() or 'nasdaq 100' in (r['index'] or '').lower():
                return 'Equity', ['US Nasdaq 100', 'US large cap']
            style = {'Value': 'value', 'Growth': 'growth'}.get(nic)
            return 'Equity', ([f'US {size} {style}'] if style else []) + [f'US {size}', 'US total market']
        if size in ('small cap', 'mid cap', 'mid and small cap'):
            return 'Equity', [f'{place} small and mid cap', f'{place} equity', 'Global equity']
        if place in SINGLE:
            return 'Equity', [f'{place} equity', 'Other single countries equity', 'Global equity']
        return 'Equity', [f'{place} equity', 'Global equity']
    if a == 'Fixed income':
        place = {'US': 'US', 'Europe': 'Euro', 'Emerging markets': 'Emerging market'}.get(
            REGION.get(r['region'], 'Global'), 'Global')
        text = f"{r['name']} {r['index'] or ''}"
        if place == 'Global' and re.search(r'\b(euro|eur) (short|ultra|aggregate|corp|gov|treasury|high|overnight|liquid|invest)', text, re.I):
            place = 'Euro'
        if place != 'US' and re.search(r'\bgilts?\b|sterling|\bsonia\b|\buk\b', f"{r['name']} {r['index'] or ''}", re.I):
            return 'Fixed income', ['Sterling bonds and cash']
        if strat == 'Bullet maturity':
            return 'Fixed income', [f'{place} target maturity bonds', 'Global target maturity bonds']
        if 'municipal' in cat:
            return 'Fixed income', ['US municipal bonds']
        if 'inflation' in cat:
            return 'Fixed income', [f'{place} inflation-linked bonds', 'Global inflation-linked bonds']
        if 'loans' in cat or 'asset-backed' in cat or 'mortgage' in cat:
            return 'Fixed income', ['Loans, CLOs and securitised']
        if 'preferred' in cat or 'convertible' in cat:
            return 'Fixed income', ['Preferreds and convertibles']
        if place == 'Emerging market':
            return 'Fixed income', ['Emerging market bonds']
        short = nic == 'Ultra-short term'
        if place == 'Global' and not re.search(r'0-1|t-?bill|short|cash|ultra|overnight|floating', text, re.I):
            short = False
        if re.search(r'fed funds|\bsofr\b', text, re.I):
            return 'Fixed income', ['US cash and T-bills']
        if re.search(r'overnight|money market|\bsaron\b|\bestr\b|€str', text, re.I):
            return 'Fixed income', [f'{place} cash and T-bills', 'Global cash and T-bills']
        if cat.startswith('Government'):
            if short:
                return 'Fixed income', [f'{place} cash and T-bills', 'Global cash and T-bills']
            term = {'Short-term': 'short term', 'Intermediate': 'intermediate',
                    'Long-term': 'long term'}.get(nic, 'all maturities')
            return 'Fixed income', [f'{place} government bonds, {term}', f'{place} government bonds, all maturities',
                                    'Global government bonds']
        if foc == 'High yield':
            return 'Fixed income', [f'{place} high yield bonds', 'Global high yield bonds']
        if short or nic == 'Floating rate':
            return 'Fixed income', [f'{place} ultra short and floating rate', 'Global ultra short and floating rate']
        if cat.startswith('Corporate'):
            return 'Fixed income', [f'{place} corporate bonds', 'Global corporate bonds']
        if nic == 'Short-term':
            return 'Fixed income', [f'{place} short term bonds, mixed', 'Global short term bonds, mixed']
        if foc == 'Broad credit':
            return 'Fixed income', [f'{place} multi-sector bonds', 'Global multi-sector bonds']
        return 'Fixed income', [f'{place} aggregate bonds', 'Global aggregate bonds']
    if a == 'Commodities':
        if foc in ('Gold', 'Silver', 'Crude oil', 'Natural gas', 'Copper', 'Platinum', 'Palladium'):
            return 'Commodities', [foc, 'Other commodities']
        return 'Commodities', ['Broad commodities' if cat == 'Broad market' else 'Other commodities']
    if a == 'Currency':
        text = f"{foc} {r['name']}"
        if CRYPTO.search(text):
            for coin in ('Bitcoin', 'Ethereum'):
                if coin.lower() in foc.lower():
                    return 'Crypto', [coin, 'Other crypto']
            return 'Crypto', ['Other crypto']
        return 'Currency', ['Currencies']
    if a == 'Alternatives':
        return 'Alternatives', ['Buffer and defined outcome' if cat == 'Structured outcome'
                                else 'Hedge fund strategies']
    if a == 'Asset allocation':
        return 'Multi-asset', ['Multi-asset']
    return 'Not classified', ['Not classified']


def assign_groups(u):
    pairs = [classify(r) for r in u.to_dict('records')]
    u['class_'] = [p[0] for p in pairs]
    chains = [p[1] for p in pairs]
    level = [0] * len(u)
    for _ in range(3):                     # move thin groups up to their broader parent
        now = pd.Series([c[l] for c, l in zip(chains, level)])
        size = now.map(now.value_counts())
        level = [min(l + 1, len(c) - 1) if n < MIN_GROUP else l
                 for c, l, n in zip(chains, level, size)]
    u['group'] = [c[l] for c, l in zip(chains, level)]
    return u


CCY = r'(?:usd|eur|gbp|chf|jpy|cad|aud|sek|dkk|nok|pln|cny|cnh|hkd|inr|sgd)'
INDEX_NOISE = re.compile(
    r'benchmark (?:tr|price return)(?: (?:net|gross))?(?: hedged)?|(?:net|gross)_return'
    r'|(?:net |gross )?total return(?: index)?|\bdiscontinued as of [\w-]+|^dupe -(?: bi\d+ -)?'
    r'|\((?:' + CCY + r'|nr|tr|gr|ntr|gtr|net|tr gross|amex|us ric|sector|industry|all|mid price|benchmark tr net'
    r'|usd unhedged|inception [^)]*|[^()]*/(?:ozt|bbl))\)'
    r'|- (?:' + CCY + r'|united states dollar|us dollar|euro|swiss franc|japan yen|ss|sec)(?= index| -|\s*$)')


def index_key(text):
    """The index name without quote currency or return type, so versions of one index match.
    Maturity, rating, sector and basket parts stay: they make it a different index."""
    if not text or 'No Underlying' in text:
        return None
    t = re.sub(r'\s+', ' ', text.lower()).strip()
    for _ in range(3):          # removing one part can leave the next one at the end
        t = re.sub(r'\s+', ' ', INDEX_NOISE.sub(' ', t)).strip(' -')
    t = re.sub(r'(\d)\s*-\s*(\d)', r'\1to\2', t)
    t = re.sub(r'(\d\+?)[ -]*(?:years?|yrs?|y)\b', r'\1y', t)
    t = re.sub(r'(\d\+?)[ -]*(?:months?|m)\b', r'\1m', t).replace('<', ' under ')
    t = re.sub(r'\b(?:index|the)\b|[^a-z0-9/&+.% ]', ' ', t)
    t = re.sub(r'(?<![0-9])\.|\.(?![0-9])', '', t)
    return re.sub(r'\s+', ' ', t).strip() or None


# ------------------------------------------------------------------ momentum ----------
NO_TREND = re.compile(r'cash and T-bills|ultra short')
CONDITIONS = ['turning', 'stretched', 'rsi', 'pace', 'room', 'volume']
MOM_WEIGHTS = {'turning': 25, 'pace': 25, 'rsi': 20, 'stretched': 15, 'room': 10, 'volume': 5}


def momentum(r):
    """The same six conditions and five stages the stock screener uses."""
    px, a, b, rsi = r['price'], r['ema50'], r['ema200'], r['rsi']
    ok = lambda *v: all(pd.notna(x) for x in v)
    c = dict.fromkeys(CONDITIONS)
    if ok(px, a, b) and a > 0 and b > 0:
        c['turning'] = bool(px > a and 0.97 <= a / b <= 1.10)
    if ok(px, a) and a > 0:
        c['stretched'] = bool(px <= a * 1.15)
    if ok(rsi):
        c['rsi'] = bool(50 <= rsi <= 70)
    if ok(r['p3m'], r['p6m']):
        c['pace'] = bool(r['p3m'] > 0 and r['p3m'] > r['p6m'] / 2)
    if ok(px, r['hi52']) and r['hi52'] > 0:
        c['room'] = bool(5 <= (1 - px / r['hi52']) * 100 <= 25)
    if ok(r['relvol']):
        c['volume'] = bool(r['relvol'] >= 1.2)
    if c['turning'] is None:
        return c, None, None, None
    if px > a * 1.25 or (ok(rsi) and rsi > 75 and px > a):
        base = 'Extended'
    elif px < a < b:
        base = 'Downtrend'
    elif px > a > b * 1.10:
        base = 'Established'
    else:
        base = 'No clear trend'
    have = {k: v for k, v in c.items() if v is not None}
    score = round(100 * sum(MOM_WEIGHTS[k] for k, v in have.items() if v)
                  / sum(MOM_WEIGHTS[k] for k in have))
    return c, base, 'Early' if all(v is True for v in c.values()) else base, score


# ------------------------------------------------------------------ scoring -----------
def percentile(s, higher=True):
    """3 to 97, the share of the peer group this fund beats. Needs five values."""
    if s.notna().sum() < 5:
        return pd.Series(np.nan, index=s.index)
    p = (s.rank(method='average') - 0.5) / s.notna().sum() * 100
    return (p if higher else 100 - p).clip(3, 97)


def peer_percentile(u, col, higher=True):
    """Against funds of the same peer group and side (US listed, or Europe). A side with fewer
    than MIN_GROUP funds is compared with the whole group."""
    side = np.where(u['type'] == 'US', 'US', 'EU')
    key = u['group'] + '|' + side
    small = key.map(key.value_counts()) < MIN_GROUP
    key = key.where(~small, u['group'])
    out = u.groupby(key)[col].transform(lambda s: percentile(s, higher))
    whole = u.groupby('group')[col].transform(lambda s: percentile(s, higher))
    return out.where(~small, whole)


def log_score(s, worst, best):
    x = (np.log(s.where(s > 0)) - math.log(worst)) / (math.log(best) - math.log(worst)) * 100
    return x.clip(0, 100)


# the figures behind each pillar, in the order score() lists them
PARTS = {'Cost and tracking': ['Cost', 'Return against funds on the same index'],
         'Strength of the fund': ['Size', 'Trading value', 'Track record', 'Price against NAV'],
         'Momentum': ['Trend'],
         'Risk and return': ['1 year return', '3 year return', '5 year return', 'Price swings'],
         'Holdings and flows': ['3 month flows', '1 year flows', 'Spread across holdings',
                                'Superinvestor position']}
STAGE_SCORE = {'Early': 80, 'Established': 70, 'Extended': 50, 'No clear trend': 45, 'Downtrend': 20}


def score(u):
    # what a fund kept against others on the same index, over three years or else one
    same = u['ikey'].notna() & (u['class_'] != 'Leveraged and inverse')
    key = u['ikey'].fillna('') + '|' + u['hedged'].fillna('') + '|' + u['payout'].fillna('')
    u['track'] = np.nan
    for col, years in (('r1', 1), ('r3', 3)):
        s = u[col].where(same)
        n = s.groupby(key).transform('count')
        u['track'] = (s - s.groupby(key).transform('median')).where(n >= 3).combine_first(u['track'])
    u['lead6'] = u['p6m'] - u.groupby('group')['p6m'].transform('median')
    # TradingView's flows for European funds are not usable: it reported $593bn going into a
    # $39bn fund in a year. They are kept for US funds only, and never above the fund's size.
    us = u['type'] == 'US'
    for c, f in (('flow3p', 'flow3'), ('flow12p', 'flow12')):
        x = (u[f] / u['aum'] * 100).where(us & (u['aum'] > 0))
        u[c] = x.where(x <= 102).clip(lower=-100)
    u['absgap'] = u['gap'].abs()

    stage = u['stage'].map(STAGE_SCORE)
    going = ~u['stage'].isin(['Extended', 'Downtrend'])
    mom = stage + np.where((u['c_pace'] == True) & going, 5, 0) + (u['lead6'] / 2).clip(-15, 15).fillna(0)  # noqa: E712
    u['s_marquee'] = np.where((u['mq_kind'] == 'Specific exposure') & (u['mq_top'] >= 1), 75.0, np.nan)
    parts = {
        'Cost and tracking': [('cost', 'Cost', peer_percentile(u, 'cost', False)),
                              ('track', 'Return against funds on the same index',
                               (50 + u['track'] * 50).clip(3, 97))],
        'Strength of the fund': [('aum', 'Size', log_score(u['aum'], 20e6, 5e9)),
                                 ('traded', 'Trading value', log_score(u['traded'], 0.05e6, 50e6)),
                                 ('age', 'Track record', (u['age'] * 10).clip(0, 100)),
                                 ('absgap', 'Price against NAV', (100 - u['absgap'] * 100).clip(0, 100))],
        'Momentum': [('stage', 'Trend', mom.clip(3, 97))],
        'Risk and return': [('r1', '1 year return', peer_percentile(u, 'r1')),
                            ('r3', '3 year return', peer_percentile(u, 'r3')),
                            ('r5', '5 year return', peer_percentile(u, 'r5')),
                            ('vol', 'Price swings', peer_percentile(u, 'vol', False))],
        'Holdings and flows': [('flow3p', '3 month flows', peer_percentile(u, 'flow3p')),
                               ('flow12p', '1 year flows', peer_percentile(u, 'flow12p')),
                               ('top10', 'Spread across holdings', peer_percentile(u, 'top10', False)),
                               ('mq', 'Superinvestor position', u['s_marquee'])],
    }
    optional = {'track', 'mq'}                   # not every fund can have these
    na_top10 = u['class_'].isin(['Commodities', 'Crypto', 'Currency'])
    na_trend = u['group'].str.contains(NO_TREND)
    total, weight = pd.Series(0.0, u.index), pd.Series(0.0, u.index)
    have, expect = pd.Series(0, u.index), pd.Series(0, u.index)
    u['detail'] = [[] for _ in range(len(u))]
    assert {n: [i[1] for i in v] for n, v in parts.items()} == PARTS
    for name, items in parts.items():
        t = pd.concat([s.rename(k) for k, _, s in items], axis=1).astype(float)
        p = t.mean(axis=1)
        if name == 'Momentum':          # no trend yet is neutral, so it cannot lift a new fund
            p = p.where(p.notna() | na_trend, 45)
        u['s_' + name] = p.round()
        total += (p * WEIGHTS[name]).fillna(0)
        weight += p.notna() * WEIGHTS[name]
        for k, label, s in items:
            for d, v in zip(u['detail'], s):
                d.append(None if pd.isna(v) else int(round(v)))
            if k not in optional:
                need = ~na_top10 if k == 'top10' else ~na_trend if k == 'stage' else us if k.startswith('flow') else pd.Series(True, u.index)
                have += (s.notna() & need).astype(int)
                expect += need.astype(int)
    u['coverage'] = (have / expect * 100).round().astype(int)
    u['score'] = (total / weight).round()
    q = [n for n in WEIGHTS if n != 'Momentum']      # the fund itself, leaving timing out
    qs = pd.concat([u['s_' + n] * WEIGHTS[n] for n in q], axis=1).sum(axis=1)
    qw = pd.concat([u['s_' + n].notna() * WEIGHTS[n] for n in q], axis=1).sum(axis=1)
    u['fund_score'] = (qs / qw).round()

    flags = [[] for _ in range(len(u))]
    def flag(mask, text):
        for f, m in zip(flags, mask.fillna(False)):
            if m:
                f.append(text)
    flag(u['aum'] < 50e6, 'Under $50m in assets, so closure is a real risk')
    flag(u['flow12p'] < -25, 'Investors pulled out more than a quarter of its assets in a year')
    flag(u['absgap'] > 1, 'Price is more than 1% away from the value of its holdings')
    flag((u['traded'] < 0.1e6), 'Trades under $0.1m a day')
    flag(u['age'] < 3, 'Less than three years old')
    flag((u['cost'] > 1) & (u['class_'] != 'Leveraged and inverse'), 'Costs more than 1% a year')
    u['flags'] = flags
    capped = u['flags'].map(bool)
    v = np.select([u['score'] >= PREFERRED_AT, u['score'] >= ACCEPTABLE_AT], ['Preferred', 'Acceptable'], 'Weak')
    v = np.where((v == 'Preferred') & capped, 'Acceptable', v)
    v = np.where((u['coverage'] < MIN_COVERAGE) | u['score'].isna() | ~(u['age'] >= 1), 'Too little data', v)
    off = u['class_'].isin(['Leveraged and inverse', 'Not classified']) | (u['group'] == 'Single stock products')
    u['verdict'] = np.where(off, 'Not rated', v)
    u.loc[u['verdict'].isin(['Not rated', 'Too little data']), ['score', 'fund_score']] = np.nan
    return u


def alternatives(u):
    """For each US fund the best UCITS fund that can stand in."""
    eu = u[(u['type'] == 'UCITS') & u['score'].notna() & (u['hedged'] != 'Hedged')
           & (u['aum'] >= 50e6)].sort_values(['score', 'aum'], ascending=False)
    by_index = eu[eu['ikey'].notna()].drop_duplicates('ikey').set_index('ikey')['isin'].to_dict()
    by_group = eu.drop_duplicates('group').set_index('group')['isin'].to_dict()
    alt, kind = [], []
    for r in u[['type', 'ikey', 'group', 'verdict']].itertuples():
        a = k = None
        if r.type == 'US' and r.verdict != 'Not rated':
            if r.ikey in by_index:
                a, k = by_index[r.ikey], 'Same index'
            elif r.group in by_group and r.group != 'Other themes':
                a, k = by_group[r.group], 'Same peer group'
        alt.append(a)
        kind.append(k)
    u['alt'], u['alt_kind'] = alt, kind
    return u


def marquee_kind(r):
    if not r['mq_held']:
        return None
    if r['ticker'] in OWN_FUNDS:
        return "Manager's own fund"
    if r['class_'] == 'Leveraged and inverse':
        return 'Leveraged position'
    if 'cash and T-bills' in r['group']:
        return 'Cash parking'
    if r['class_'] == 'Equity' and r['group'] in (
            'US large cap', 'US total market', 'US Nasdaq 100', 'US small cap', 'US mid cap', 'US mid and small cap',
            'Global equity', 'Developed markets equity', 'World ex US equity', 'Emerging markets equity',
            'Developed markets small and mid cap', 'World ex US small and mid cap'):
        return 'Broad index'
    return 'Specific exposure'


# ------------------------------------------------------------------ build -------------
def build():
    path = find_export()
    as_of = file_date(path) or date.today().isoformat()
    print(f'ETF export: {os.path.basename(path)}')
    e = load_export(path)
    listings = len(e)
    marquee, mq_date = load_marquee()
    held = marquee_by_isin(marquee, e)
    u = pick_listings(to_usd_returns(e))
    u['type'] = [covered(r) for r in u.to_dict('records')]
    print(f"  {int(u['type'].isna().sum()):,} left out: notes, ETCs, other non-UCITS products and India funds")
    u = u[u['type'].notna()].reset_index(drop=True)
    # first the names: 'JPMorgan ETFs (Ireland) ICAV - US Value' is not an Irish equity fund
    u['name'] = u['name'].map(tidy_name)
    u = assign_groups(u)
    inc = pd.to_datetime(u['inception'], errors='coerce')
    u['age'] = ((pd.Timestamp(as_of) - inc).dt.days / 365.25).round(1).clip(lower=0)
    # figures that can only be data errors
    u['gap'] = u['gap'].where(u['gap'].abs() <= 20)
    u['top10'] = u['top10'].where(u['top10'].between(0, 100.5))
    for c in ('aum', 'cost', 'traded'):
        u[c] = u[c].where(u[c] >= 0)
    # some US funds really are free; a zero on a European fund is a gap in the data
    u['cost'] = u['cost'].where((u['cost'] > 0) | (u['type'] == 'US'))
    # total return on NAV where TradingView has it, price return otherwise
    u['r1'] = u['n1'].combine_first(u['p12'])
    u['r1_price'] = u['n1'].isna() & u['p12'].notna()
    # a return can only cover the years the fund has existed
    u['r1'] = u['r1'].where(~(u['age'] < 0.98))
    for y, c in ((3, 'n3'), (5, 'n5')):
        g = (1 + u[c] / 100).where(u[c] > -99.9)
        u[f'r{y}'] = ((g ** (1 / y) - 1) * 100).where(~(u['age'] < y - 0.05))
    # Funds on one index with the same hedging cannot be several points a year apart, so an odd
    # one out is a data error (often a fund given a return from before it had a full record).
    u['ikey'] = u['index'].map(index_key)
    one = u['ikey'].fillna('') + '|' + u['hedged'].fillna('')
    for c in ('r1', 'r3', 'r5'):
        s = u[c].where(u['ikey'].notna() & (u['class_'] != 'Leveraged and inverse'))
        g = s.groupby(one)
        odd = (g.transform('count') >= 5) & ((s - g.transform('median')).abs() > 4)
        print(f'  {c}: {int(odd.sum())} returns dropped as out of line with their index')
        u[c] = u[c].where(~odd)
    m = [momentum(r) for r in u.to_dict('records')]
    # cash-like funds drop in price at every payout, so a trend reading would be false
    m = [(dict.fromkeys(CONDITIONS), None, None, None) if NO_TREND.search(g) else x
         for x, g in zip(m, u['group'])]
    for k in CONDITIONS:
        u['c_' + k] = [x[0][k] for x in m]
    u['base'], u['stage'], u['mom'] = [x[1] for x in m], [x[2] for x in m], [x[3] for x in m]
    hold = [held.get(i, (0, 0, None)) for i in u['isin']]
    names = load_holders()
    u['mq_names'] = [names.get(h[2], []) for h in hold]
    u['mq_held'], u['mq_top'] = [h[0] for h in hold], [h[1] for h in hold]
    u['mq_kind'] = [marquee_kind(r) for r in u.to_dict('records')]
    u = alternatives(score(u))
    # superinvestors file US holdings only, so a European fund is linked through the index it shares
    # with an ETF they hold
    own = u[(u['mq_held'] > 0) & u['ikey'].notna() & (u['mq_kind'] != "Manager's own fund")
            & (u['class_'] != 'Leveraged and inverse')]
    twin = own.sort_values('mq_held', ascending=False).drop_duplicates('ikey').set_index('ikey')['isin'].to_dict()
    u['mq_twin'] = [twin.get(k) if ty == 'UCITS' and c != 'Leveraged and inverse' and not NOT_TWIN.search(n) else None
                    for k, ty, c, n in zip(u['ikey'], u['type'], u['class_'], u['name'])]
    print(f"  {u['mq_twin'].notna().sum()} European funds track the same index as one of them")
    u = u.sort_values(['score', 'aum'], ascending=False, na_position='last').reset_index(drop=True)
    built = datetime.now(timezone.utc)
    meta = {'as_of': as_of, 'marquee_as_of': mq_date, 'built': built.strftime('%Y-%m-%d %H:%M UTC'),
            'listings': listings, 'funds': len(u), 'weights': WEIGHTS, 'preferred': PREFERRED_AT,
            'acceptable': ACCEPTABLE_AT, 'deep': DEEP_APP_URL, 'stocks': STOCK_SCREENER_URL}
    return u, meta


# name in the feed -> (column, decimals)
FEED = [('isin', 'isin', None), ('t', 'ticker', None), ('n', 'name', None), ('type', 'type', None),
        ('cls', 'class_', None), ('g', 'group', None), ('iss', 'issuer', None), ('ix', 'index', None),
        ('ex', 'exchange', None), ('ys', 'ys', None), ('ccy', 'ccy', None), ('dom', 'domicile', None),
        ('strat', 'strategy', None), ('lev', 'leverage', None), ('hedge', 'hedged', None),
        ('pay', 'payout', None), ('lines', 'lines', 0), ('px', 'price', 4), ('cost', 'cost', 4),
        ('aum', 'aum', -4), ('trd', 'traded', -2), ('age', 'age', 1), ('gap', 'gap', 2),
        ('nh', 'holdings', 0), ('top', 'top10', 1), ('r1', 'r1', 1), ('r3', 'r3', 1), ('r5', 'r5', 1),
        ('r1p', 'r1_price', None), ('ytd', 'pytd', 1), ('p1', 'p1m', 1), ('p3', 'p3m', 1), ('p6', 'p6m', 1),
        ('yld', 'yield', 2), ('beta', 'beta', 2), ('vol', 'vol', 2), ('f3', 'flow3p', 1),
        ('f12', 'flow12p', 1), ('trk', 'track', 2), ('e50', 'ema50', 4), ('e200', 'ema200', 4),
        ('rsi', 'rsi', 1), ('hi', 'hi52', 4), ('lo', 'lo52', 4), ('base', 'base', None),
        ('stage', 'stage', None), ('mom', 'mom', 0), ('sc', 'score', 0), ('fs', 'fund_score', 0),
        ('v', 'verdict', None), ('cov', 'coverage', 0), ('mh', 'mq_held', 0), ('mt', 'mq_top', 2),
        ('mk', 'mq_kind', None), ('mx', 'mq_twin', None), ('alt', 'alt', None), ('altk', 'alt_kind', None)]


def cell(v, dp):
    if v is None or (isinstance(v, (float, np.floating)) and not math.isfinite(v)) or v is pd.NaT:
        return None
    if isinstance(v, (bool, np.bool_)):
        return int(v)
    if dp is None:
        return str(v)
    x = round(float(v), dp)
    return int(x) if x == int(x) else x


def feed(u, meta):
    rows = []
    for r in u.to_dict('records'):
        row = [cell(r[c], dp) for _, c, dp in FEED]
        row.append([cell(r['s_' + n], 0) for n in WEIGHTS])
        row.append(''.join('?' if r['c_' + k] is None else str(int(r['c_' + k])) for k in CONDITIONS))
        row.append(r['flags'])
        row.append(r['detail'])
        row.append(r['mq_names'])
        rows.append(row)
    return {**meta, 'cols': [f[0] for f in FEED] + ['pil', 'cond', 'flags', 'det', 'hb'], 'parts': PARTS, 'rows': rows}


# ------------------------------------------------------------------ the page's data ----
# The page is the stock screener's page, so its data has the same shape: asset classes stand where
# the stock screener has GICS sectors, and peer groups where it has industries.
CLASSES = ['Equity', 'Fixed income', 'Multi-asset', 'Alternatives', 'Commodities', 'Crypto', 'Currency']
# key, field, direction. A median bar is taken from the peer group and the asset class.
RULES = [('cost_max', 'cost', 'max'), ('trk_min', 'trk', 'min'), ('r1_min', 'r1', 'min'), ('r3_min', 'r3', 'min'), ('r5_min', 'r5', 'min'),
         ('vol_max', 'vol', 'max'), ('top_max', 'top', 'max'), ('nh_min', 'nh', 'min'), ('yld_min', 'yld', 'min'),
         ('f3_min', 'f3', 'min'), ('f12_min', 'f12', 'min'), ('mcap_min', 'mcap', 'min'), ('trd_min', 'trd', 'min'),
         ('age_min', 'age', 'min'), ('gap_max', 'gap', 'max')]
FLOORS = {'trk_min': -0.25, 'mcap_min': 100e6, 'trd_min': 0.25e6, 'age_min': 3, 'gap_max': 1}     # the same for every fund
START_ON = ['cost_max', 'r1_min', 'r3_min', 'r5_min'] + list(FLOORS)            # ticked when the page opens
# rules that say nothing about these asset classes
ONE_ASSET = ('no basket', 'the fund holds one asset or futures, not a basket of securities')
NOT_USED = {c: {'top_max': ONE_ASSET, 'nh_min': ONE_ASSET, 'yld_min': ('no income', 'the asset pays no income')}
            for c in ('Commodities', 'Crypto', 'Currency')}
LEAN = 5                     # a peer group of n funds has weight n / (n + LEAN); the rest is its asset class
PAGE_FIELDS = [('sym', 'ticker', None), ('name', 'name', None), ('gics', None, None), ('isin', 'isin', None),
               ('ctry', 'type', None), ('dom', 'domicile', None), ('mq', None, None), ('inv', 'mq_held', 0),
               ('wt', 'mq_top', 2), ('mk', 'mq_kind', None), ('mcap', 'aum', -4), ('trd', 'traded', -2),
               ('cost', 'cost', 4), ('age', 'age', 1), ('nh', 'holdings', 0), ('top', 'top10', 1),
               ('yld', 'yield', 2), ('vol', 'vol', 2), ('beta', 'beta', 2), ('gap', 'absgap', 2),
               ('f3', 'flow3p', 1), ('f12', 'flow12p', 1), ('ytd', 'pytd', 1), ('r1', 'r1', 1), ('r3', 'r3', 1),
               ('r5', 'r5', 1), ('trk', 'track', 2), ('px', 'price', 4), ('ccy', 'ccy', None), ('ind', None, None),
               ('e50', None, 4), ('e200', 'ema200', 4), ('rsi', 'rsi', 1), ('m1', 'p1m', 1), ('m3', 'p3m', 1),
               ('m6', 'p6m', 1), ('y1', 'p12', 1), ('h52', 'hi52', 4), ('rv', 'relvol', 2), ('alt', None, None),
               ('altk', 'alt_kind', None), ('hb', None, None), ('tw', None, None), ('ix', 'index', None), ('iss', 'issuer', None)]


def spread(s):
    """21 points from the lowest to the highest value, 5% apart."""
    s = s.dropna()
    return [round(float(x), 4) for x in np.percentile(s, range(0, 101, 5))] if len(s) >= 5 else None


def page_data(u, meta):
    u = u.copy()
    u['yld_'] = u['yield']
    src = {'cost': 'cost', 'r1': 'r1', 'r3': 'r3', 'r5': 'r5', 'vol': 'vol', 'top': 'top10', 'nh': 'holdings',
           'yld': 'yield', 'f3': 'flow3p', 'f12': 'flow12p', 'mcap': 'aum', 'trd': 'traded', 'age': 'age', 'gap': 'absgap'}
    out = {'Leveraged and inverse': 'leveraged and inverse funds reset daily, so long term figures mislead',
           'Single stock products': 'tied to one share, so there is no peer group to compare with',
           'Not classified': 'TradingView gives no asset class'}
    rated = u[u['score'].notna() & ~u['group'].isin(out)]
    keys = [k for k, _, _ in RULES if k not in FLOORS]
    field = {k: f for k, f, _ in RULES}
    dist = {c: {k: spread(g[src[field[k]]]) for k in keys} for c, g in rated.groupby('class_')}
    market = {k: spread(rated[src[field[k]]]) for k in keys}
    groups = sorted(u['group'].unique())
    ind = {}
    for g, x in rated.groupby('group'):
        w = len(x) / (len(x) + LEAN)
        cls = dist[x['class_'].iloc[0]]
        d = {}
        for k in keys:
            a, b = spread(x[src[field[k]]]), cls[k]
            if a and b and k not in NOT_USED.get(x['class_'].iloc[0], {}):
                d[k] = [round(w * p + (1 - w) * q, 4) for p, q in zip(a, b)]
        ind[g] = {'n': len(x), 'w': round(w, 2), 'r': list(d) + list(FLOORS), 'p': dict.fromkeys(d, 50), 'd': d}
    for g in groups:
        ind.setdefault(g, {'x': 1})
    med = lambda d, c=None: {**{k: (v[10] if v and k not in NOT_USED.get(c, {}) else None) for k, v in d.items()}, **FLOORS}
    names = list(WEIGHTS)
    labels = [lab for n in names for lab in PARTS[n]]
    tick = u.set_index('isin')['ticker'].to_dict()
    pos = {g: i for i, g in enumerate(groups)}
    people = sorted({h[0] for hs in u['mq_names'] for h in hs})
    who = {n: i for i, n in enumerate(people)}
    order = {i: k for k, i in enumerate(u['isin'])}      # a fund's place in rows
    rows, deep = [], {}
    for r in u.to_dict('records'):
        special = {'gics': CLASSES.index(r['class_']) if r['class_'] in CLASSES else None, 'mq': int(r['mq_held'] > 0),
                   'hb': [[who[n], w, act] for n, w, act in r['mq_names']] or None,
                   # the held US ETF on the same index, for a UCITS fund
                   'tw': order.get(r['mq_twin']), 'ind': pos[r['group']], 'alt': tick.get(r['alt']),
                   # no trend reading for cash-like funds
                   'e50': None if NO_TREND.search(r['group']) else cell(r['ema50'], 4)}
        rows.append([special[f] if f in special else cell(r[c], dp) for f, c, dp in PAGE_FIELDS])
        if not pd.isna(r['score']):
            v = [(lab, s) for lab, s in zip(labels, r['detail']) if s is not None]
            say = lambda z: [f'{a}, {b} of 100' for a, b in z]
            deep[r['isin']] = {'s': int(r['score']), 'o': r['verdict'], 'c': int(r['coverage']),
                               **{k: cell(r['s_' + n], 0) for k, n in zip('qfmvg', names)},
                               'l': say(sorted((z for z in v if z[1] >= 65), key=lambda z: -z[1])[:3]),
                               'd': say(sorted((z for z in v if z[1] <= 40), key=lambda z: z[1])[:3]), 'x': r['flags']}
    long = lambda s: f"{int(s[8:])} {date.fromisoformat(s).strftime('%B %Y')}" if s else 'n/a'
    base = med(market)
    every = 'All asset classes'
    return {'fields': [f[0] for f in PAGE_FIELDS], 'rows': rows, 'sectors': CLASSES, 'industries': groups, 'managers': people,
            'filters': [{'key': k, 'field': f, 'dir': d} for k, f, d in RULES], 'floors': FLOORS, 'startOn': START_ON,
            'tuned': {**{c: med(dist[c], c) for c in CLASSES if c in dist}, every: base}, 'base': {every: base},
            'defaults': base, 'dist': {**dist, every: market}, 'marketDist': market, 'indData': ind,
            'notUsedWhy': NOT_USED, 'ruleSets': {c: [k for k, _, _ in RULES if k not in NOT_USED.get(c, {})] for c in [*CLASSES, every]},
            'excluded': {k: v for k, v in out.items() if k in pos}, 'positiveOnly': [], 'required': ['cost_max', 'r1_min'],
            'minCoverage': 0.6, 'deep': deep, 'allLabel': every, 'mode': 'tuned', 'perSector': True, 'blankFails': False,
            'deepUrl': DEEP_APP_URL, 'stockUrl': STOCK_SCREENER_URL, 'method': METHOD,
            'stamp': {'data': long(meta['as_of']), 'marquee': long(meta['marquee_as_of']), 'iso': meta['as_of'],
                      'builtAt': datetime.strptime(meta['built'], '%Y-%m-%d %H:%M UTC').strftime('%d %b %Y, %H:%M UTC')}}


def write_excel(u, meta):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    os.makedirs(EXCEL_DIR, exist_ok=True)
    wb = Workbook(write_only=False)
    head, fill = Font(name='Arial', size=11, bold=True, color='FFFFFF'), PatternFill('solid', fgColor='1F3864')
    text, url = Font(name='Arial', size=11, color='000000'), Font(name='Arial', size=11, bold=True, underline='single', color='1F3864')
    line = Border(bottom=Side(style='thin', color='D8DEE9'))
    tint = {'Preferred': 'E2F0E6', 'Acceptable': 'FBF3DC', 'Weak': 'F8E3E1'}
    tint = {k: PatternFill('solid', fgColor=v) for k, v in tint.items()}
    isin_at = {'Ticker': 'ISIN', 'UCITS alternative': None, 'Best European fund on the same index': 'Its ISIN'}

    def printing(ws):
        ws.sheet_view.showGridLines = False
        ws.page_setup.orientation, ws.page_setup.paperSize = 'landscape', 9
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.oddFooter.left.text = f"MICS International, ETF data {meta['as_of']}"
        ws.oddFooter.right.text = 'Page &P of &N'

    def sheet(ws, cols, rows):
        for j, (title, width, _) in enumerate(cols, 1):
            c = ws.cell(1, j, title)
            c.font, c.fill, c.alignment = head, fill, Alignment(wrap_text=True, vertical='center', horizontal='right' if cols[j - 1][2] else 'left', indent=0 if cols[j - 1][2] or j == 1 else 1)
            ws.column_dimensions[get_column_letter(j)].width = width
        for row in rows:
            ws.append(row)
        names = [c[0] for c in cols]
        link = [(names.index(a), names.index(b)) for a, b in isin_at.items() if a in names and b in names]
        verdict = names.index('Verdict') if 'Verdict' in names else None
        for row in ws.iter_rows(min_row=2):
            for c, (_, _, fmt) in zip(row, cols):
                c.font, c.border = text, line
                if fmt:
                    c.number_format = fmt
                elif c.column > 1:
                    c.alignment = Alignment(indent=1)
            for a, b in link:
                if row[a].value and row[b].value:
                    row[a].hyperlink = f"{DEEP_APP_URL}/?view=etf&isin={row[b].value}"
                    row[a].font = url
            if verdict is not None and row[verdict].value in tint:
                row[verdict].fill = tint[row[verdict].value]
        ws.row_dimensions[1].height = 46
        ws.freeze_panes = 'C2'
        ws.auto_filter.ref = ws.dimensions
        ws.print_title_rows = '1:1'
        printing(ws)

    ws = wb.active
    ws.title = 'Rated funds'
    tick = u.set_index('isin')['ticker'].to_dict()
    cols = [('Ticker', 11, None), ('Fund', 46, None), ('Type', 9, None), ('ISIN', 15, None),
            ('Peer group', 30, None), ('Verdict', 13, None), ('Score', 8, '0'), ('Fund score, no timing', 10, '0')] + \
           [(n, 11, '0') for n in WEIGHTS] + \
           [('Cost % a year', 9, '0.00'), ('Assets, USD m', 12, '#,##0'), ('Traded a day, USD m', 12, '#,##0.0'),
            ('Age, years', 8, '0.0'), ('1 year %', 9, '0.0'), ('3 years % a year', 9, '0.0'),
            ('5 years % a year', 9, '0.0'), ('3 month flows, % of assets', 11, '0.0'), ('Yield %', 8, '0.00'),
            ('Top 10 %', 8, '0.0'), ('Price to NAV gap %', 9, '0.00'), ('Momentum', 15, None),
            ('Superinvestors', 12, '0'), ('Held by', 50, None), ('Reading', 18, None), ('UCITS alternative', 14, None),
            ('Match', 16, None), ('Flags', 60, None)]
    r = u[u['score'].notna()]
    val = lambda v, d=1: None if pd.isna(v) else float(v) / d
    sheet(ws, cols, ([x.ticker, x.name_, x.type, x.isin, x.group, x.verdict, val(x.score), val(x.fund_score)]
                     + [val(p) for p in pil]
                     + [val(x.cost), val(x.aum, 1e6), val(x.traded, 1e6), val(x.age), val(x.r1), val(x.r3),
                        val(x.r5), val(x.flow3p), val(x.yld), val(x.top10), val(x.gap), x.stage,
                        x.mq_held or None, holders_text(x.mq_names), x.mq_kind, tick.get(x.alt), x.alt_kind, '; '.join(x.flags)]
                     for x, pil in zip(r.rename(columns={'name': 'name_', 'yield': 'yld'}).itertuples(),
                                       r[['s_' + n for n in WEIGHTS]].values)))
    g = u[u['score'].notna()].groupby('group')
    ws2 = wb.create_sheet('Peer groups')
    top = r.drop_duplicates(['group', 'type'])
    best = {t: top[top['type'] == t].set_index('group')['ticker'].to_dict() for t in ('US', 'UCITS')}
    sheet(ws2, [('Peer group', 38, None), ('Rated funds', 10, '0'), ('Median cost %', 10, '0.00'),
                ('Median 1 year %', 10, '0.0'), ('Median 3 years % a year', 11, '0.0'),
                ('Top scored US fund', 14, None), ('Top scored UCITS fund', 14, None)],
          ([k, len(x), val(x['cost'].median()), val(x['r1'].median()), val(x['r3'].median()),
            best['US'].get(k), best['UCITS'].get(k)] for k, x in g))
    mq = u[u['mq_held'] > 0].sort_values(['mq_held', 'mq_top'], ascending=False)
    eu = u[u['mq_twin'].notna()].sort_values(['score', 'aum'], ascending=False).drop_duplicates('ikey')
    near = {x['ikey']: x for x in eu.to_dict('records')}
    ws4 = wb.create_sheet('Marquee ETFs')
    sheet(ws4, [('Ticker', 10, None), ('Fund', 46, None), ('ISIN', 15, None), ('Peer group', 30, None),
                ('Investors holding it', 11, '0'), ('Held by', 60, None), ('Largest position, % of a portfolio', 14, '0.00'),
                ('Reading', 20, None), ('Verdict', 14, None), ('Score', 8, '0'),
                ('Best European fund on the same index', 16, None), ('Its ISIN', 15, None), ('Its cost %', 9, '0.00')],
          ([x['ticker'], x['name'], x['isin'], x['group'], x['mq_held'], holders_text(x['mq_names']), x['mq_top'], x['mq_kind'], x['verdict'],
            val(x['score'])] + ([near[x['ikey']]['ticker'], near[x['ikey']]['isin'], val(near[x['ikey']]['cost'])]
                                if x['ikey'] in near else [None] * 3) for x in mq.to_dict('records')))
    ws3 = wb.create_sheet('Method')
    for a, b in [('ETF data', meta['as_of']), ('Superinvestor data', meta['marquee_as_of'])] + METHOD:
        ws3.append([a, b])
    ws3.column_dimensions['A'].width, ws3.column_dimensions['B'].width = 26, 115
    printing(ws3)
    for row in ws3.iter_rows():
        row[0].font, row[1].font = Font(name='Arial', size=11, bold=True), text
        row[0].alignment = Alignment(vertical='top')
        row[1].alignment = Alignment(wrap_text=True, vertical='top')
    wb.save(os.path.join(EXCEL_DIR, 'MICS_ETF_Screener.xlsx'))


METHOD = [
    ('What the score is', 'A 0 to 100 rating of a fund against its own peer group. Cost and tracking 25%, '
     'strength of the fund 20%, momentum 20%, risk and return 20%, holdings and flows 15%. It compares funds '
     'that do the same job; it does not say the market they track is worth owning.'),
    ('Verdict', f'Preferred from {PREFERRED_AT}, Acceptable from {ACCEPTABLE_AT}, Weak below. A red flag caps '
     'a fund at Acceptable. Leveraged, inverse and single stock products are not rated, nor are funds under a year old.'),
    ('Peer comparison', 'US listed funds are scored against US listed funds and European funds against European '
     f'funds, unless a side has fewer than {MIN_GROUP}, when the whole group is used.'),
    ('What is covered', 'US listed ETFs and UCITS funds. Exchange traded notes and commodities (ETNs, ETCs) are debt '
     'and are left out, even where TradingView marks them as UCITS. Funds that invest only in India are left out.'),
    ('One row per fund', 'Listings are matched by ISIN. If one listing shows a return the others do not, the median is used. Trading value is the total across exchanges. The line shown '
     'is the US one, else a US dollar line that really trades, else the busiest.'),
    ('Returns', 'In US dollars. 1, 3 and 5 year returns are total returns on NAV; where TradingView has no NAV '
     'figure for one year the price return is used and marked. The currency effect is measured from funds that '
     'trade in dollars and another currency at once. A return more than 4 points a year from others on the same '
     'index is treated as a data error and left out. The trend uses the listing currency.'),
    ('Tracking', 'The return over three years, or one, less the median of funds on the same index with the same '
     'hedging and dividend treatment. It needs three such funds.'),
    ('Momentum', 'The same six conditions and five stages as the MICS stock screener.'),
    ('Superinvestors', 'Dataroma holders of the ETF itself, joined by ISIN. Names are shown exactly as extracted from Dataroma, with the share of each portfolio. Dataroma gives tickers only, so the ISIN comes from '
     'the US listing with that ticker and a matching name. European funds are not in US filings, so they show the '
     'held US ETF that tracks the same index; this earns no credit in the score. Cash parking, broad index funds and a manager\'s own '
     'funds earn no credit; a specific exposure of at least 1% of a portfolio does.'),
    ('Tax', 'US listed ETFs can expose non-US investors to US estate tax and higher dividend withholding. '
     'Confirm individual cases with a tax adviser.'),
    ('Limits', 'Currency hedged and unhedged share classes share a peer group. The weights and cut-offs are MICS judgement and have not been backtested. Volatility covers one '
     'month only. The export carries no bid-ask spread. Fund flows are used for '
     'US funds only, because the figures TradingView gives for European funds are not usable.'),
]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--standalone', default='', help='also write one self-contained HTML file here')
    args, _ = ap.parse_known_args()
    u, meta = build()
    data = feed(u, meta)
    data['method'] = METHOD
    text = json.dumps(data, ensure_ascii=False, separators=(',', ':'), allow_nan=False)
    with open(os.path.join(HERE, 'template.html'), encoding='utf-8') as fh:
        page = fh.read()
    js = 'window.ETF_DATA=' + json.dumps(page_data(u, meta), ensure_ascii=False, separators=(',', ':'), allow_nan=False).replace('</', '<\\/') + ';'
    write = lambda p, t: open(p, 'w', encoding='utf-8').write(t)
    write(os.path.join(OUTPUT_DIR, 'etfs.json'), text)
    write(os.path.join(OUTPUT_DIR, 'data.js'), js)
    stamp = re.sub(r'\D', '', meta['built'])       # so browsers never pair a new page with old data
    write(os.path.join(OUTPUT_DIR, 'index.html'), page.replace('data.js', f'data.js?v={stamp}'))
    if args.standalone:
        write(args.standalone, page.replace('<script src="data.js"></script>', '<script>' + js + '</script>'))
    write_excel(u, meta)
    print(f"{meta['listings']:,} listings -> {meta['funds']:,} funds")
    print(u.groupby('type')['verdict'].value_counts().unstack(fill_value=0).to_string())
    print(f'Saved to {OUTPUT_DIR}')


if __name__ == '__main__':
    main()
