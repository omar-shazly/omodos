"""Generate the synthetic data for the Omodos Markets Ltd case.

Omodos Markets Ltd is a fictional online broker. Every name, client, trade and
amount produced here is made up. The random seed is fixed, so running the
script again produces exactly the same files.

Usage:  python generate.py <output folder>
Writes: postgres/*.csv, payments/<provider>/*.csv, excel/omodos_marketing_and_budget.xlsx,
        onboarding/identity_checks.json, fx/eur_reference_rates.csv
"""

import csv
import datetime as dt
import hashlib
import json
import math
import os
import sys
import unicodedata
from collections import defaultdict

import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment

SEED = 20261201
rng = np.random.default_rng(SEED)

START = dt.date(2025, 1, 1)
END = dt.date(2026, 11, 30)          # last day of data
EXPORT_TIME = dt.datetime(2026, 12, 1, 2, 0, 0)
OUT = sys.argv[1] if len(sys.argv) > 1 else "out"

N_CLIENTS = 2400


def days(a, b):
    """Calendar days from a to b inclusive."""
    return [a + dt.timedelta(d) for d in range((b - a).days + 1)]


ALL_DAYS = days(START, END)

# ---------------------------------------------------------------- calendars
NO_TRADING = {dt.date(2025, 1, 1), dt.date(2025, 12, 25), dt.date(2026, 1, 1)}
TRADING_DAYS = [d for d in ALL_DAYS if d.weekday() < 5 and d not in NO_TRADING]
TRADING_SET = set(TRADING_DAYS)

ECB_HOLIDAYS = {
    dt.date(2025, 1, 1), dt.date(2025, 4, 18), dt.date(2025, 4, 21), dt.date(2025, 5, 1),
    dt.date(2025, 12, 25), dt.date(2025, 12, 26), dt.date(2026, 1, 1), dt.date(2026, 4, 3),
    dt.date(2026, 4, 6), dt.date(2026, 5, 1),
}
FX_DAYS = [d for d in ALL_DAYS if d.weekday() < 5 and d not in ECB_HOLIDAYS]

# ---------------------------------------------------------------- FX rates (units of currency per 1 EUR)
FX_PARAMS = {"USD": (1.036, 1.158, 0.0040), "PLN": (4.268, 4.232, 0.0022), "SEK": (11.49, 10.96, 0.0038)}
fx_table = {}
for ccy, (r0, r1, vol) in FX_PARAMS.items():
    n = len(FX_DAYS)
    steps = rng.normal(0, vol, n)
    walk = np.cumsum(steps)
    bridge = walk - np.linspace(0, 1, n) * walk[-1]
    logr = np.linspace(math.log(r0), math.log(r1), n) + bridge
    fx_table[ccy] = {d: round(float(math.exp(v)), 4) for d, v in zip(FX_DAYS, logr)}

# a rate for every calendar day (last published rate, or the first one for 1 Jan 2025)
fx_daily = {c: {} for c in FX_PARAMS}
for c in FX_PARAMS:
    last = fx_table[c][FX_DAYS[0]]
    for d in ALL_DAYS:
        if d in fx_table[c]:
            last = fx_table[c][d]
        fx_daily[c][d] = last


def eur_to(ccy, amount_eur, d):
    return amount_eur if ccy == "EUR" else amount_eur * fx_daily[ccy][d]


def usd_to(ccy, amount_usd, d):
    eur = amount_usd / fx_daily["USD"][d]
    return eur_to(ccy, eur, d)


def to_eur(ccy, amount, d):
    return amount if ccy == "EUR" else amount / fx_daily[ccy][d]


# ---------------------------------------------------------------- reference data
DESKS = [
    (1, "DACH & Nordics", 1),
    (2, "Southern Europe", 5),
    (3, "Central & Eastern Europe", 9),
]
MANAGERS = [  # id, name, desk, start date
    (1, "Katrin Vogel", 1, dt.date(2022, 3, 1)),
    (2, "Henrik Dahl", 1, dt.date(2023, 9, 4)),
    (3, "Lisa Brandt", 1, dt.date(2024, 1, 8)),
    (4, "Tobias Hartmann", 1, dt.date(2025, 6, 2)),
    (5, "Elena Christou", 2, dt.date(2021, 11, 1)),
    (6, "Marco Bellini", 2, dt.date(2023, 2, 13)),
    (7, "Sofia Andreou", 2, dt.date(2024, 5, 6)),
    (8, "Javier Morales", 2, dt.date(2026, 2, 2)),
    (9, "Marta Zielinska", 3, dt.date(2022, 7, 4)),
    (10, "Pavel Horak", 3, dt.date(2023, 10, 2)),
    (11, "Andrei Stanciu", 3, dt.date(2024, 9, 2)),
    (12, "Agnes Kovacs", 3, dt.date(2025, 3, 3)),
]

# code, English name, region, desk, name pool, weight, local-language name
COUNTRIES = [
    ("DE", "Germany", "Western Europe", 1, "de", 16, "Deutschland"),
    ("AT", "Austria", "Western Europe", 1, "de", 4, "Österreich"),
    ("NL", "Netherlands", "Western Europe", 1, "nl", 6, "Nederland"),
    ("BE", "Belgium", "Western Europe", 1, "fr", 3, "Belgique"),
    ("SE", "Sweden", "Northern Europe", 1, "sv", 4, "Sverige"),
    ("IE", "Ireland", "Northern Europe", 1, "en", 2, "Éire"),
    ("IT", "Italy", "Southern Europe", 2, "it", 12, "Italia"),
    ("ES", "Spain", "Southern Europe", 2, "es", 10, "España"),
    ("PT", "Portugal", "Southern Europe", 2, "pt", 4, "Portugal"),
    ("GR", "Greece", "Southern Europe", 2, "el", 5, "Ellada"),
    ("CY", "Cyprus", "Southern Europe", 2, "el", 3, "Kypros"),
    ("FR", "France", "Western Europe", 2, "fr", 8, "France"),
    ("PL", "Poland", "Central and Eastern Europe", 3, "pl", 9, "Polska"),
    ("CZ", "Czechia", "Central and Eastern Europe", 3, "cs", 4, "Česko"),
    ("RO", "Romania", "Central and Eastern Europe", 3, "ro", 5, "România"),
    ("HU", "Hungary", "Central and Eastern Europe", 3, "hu", 3, "Magyarország"),
]
C_BY_CODE = {c[0]: c for c in COUNTRIES}

NAMES = {
    "de": ("Lukas Leon Felix Jonas Maximilian Anna Lena Sophie Marie Katharina Jürgen Sabine".split(),
           "Müller Schmidt Schneider Fischer Weber Meyer Wagner Becker Hoffmann Schäfer Koch Richter".split()),
    "nl": ("Daan Sem Lucas Bram Emma Julia Sanne Lotte Thijs Femke".split(),
           ["de Jong", "Jansen", "de Vries", "van den Berg", "Bakker", "Visser", "Smit", "Meijer", "Mulder", "Bos"]),
    "fr": ("Lucas Hugo Louis Gabriel Léa Chloé Manon Camille Théo Inès".split(),
           "Martin Bernard Dubois Thomas Robert Richard Petit Durand Leroy Moreau Lefèvre".split()),
    "sv": ("Erik Lars Oskar Hugo Elsa Maja Astrid Ingrid Johan Linnea".split(),
           "Andersson Johansson Karlsson Nilsson Eriksson Larsson Olsson Persson Svensson Lindqvist".split()),
    "en": ("Conor Seán Liam Aoife Niamh Ciara Patrick Siobhán Darragh Róisín".split(),
           "Murphy Kelly O'Sullivan Walsh Byrne Ryan O'Brien Doyle McCarthy Lynch".split()),
    "it": ("Marco Luca Giuseppe Alessandro Francesca Giulia Chiara Sara Matteo Elena".split(),
           ["Rossi", "Russo", "Ferrari", "Esposito", "Bianchi", "Romano", "Colombo", "Ricci", "Marino", "Greco", "Conti", "De Luca"]),
    "es": ("Alejandro Javier Pablo Sergio Lucía María Carmen Laura José Álvaro".split(),
           "García Fernández González Rodríguez López Martínez Sánchez Pérez Gómez Martín Jiménez".split()),
    "pt": ("João Tiago Rui Pedro Inês Ana Beatriz Mariana Diogo Catarina".split(),
           "Silva Santos Ferreira Pereira Oliveira Costa Rodrigues Martins Sousa Fernandes".split()),
    "el": ("Giorgos Nikos Dimitris Kostas Andreas Maria Eleni Katerina Sofia Christina".split(),
           "Papadopoulos Georgiou Nikolaou Konstantinou Ioannou Christodoulou Charalambous Antoniou Pavlou Demetriou".split()),
    "pl": ("Jakub Piotr Tomasz Łukasz Michał Anna Katarzyna Magdalena Agnieszka Zofia".split(),
           "Nowak Kowalski Wiśniewski Wójcik Kowalczyk Kamiński Lewandowski Zieliński Szymański Woźniak".split()),
    "cs": ("Jan Petr Tomáš Martin Jakub Tereza Lucie Eva Kateřina Veronika".split(),
           "Novák Svoboda Novotný Dvořák Černý Procházka Kučera Veselý Horák Němec".split()),
    "ro": ("Andrei Alexandru Mihai Ionuț Cristian Elena Ioana Andreea Maria Alexandra".split(),
           "Popescu Ionescu Popa Pop Radu Dumitru Stan Stoica Gheorghe Matei".split()),
    "hu": ("Bence Máté Dániel Levente Péter Anna Eszter Réka Zsófia Katalin".split(),
           "Nagy Kovács Tóth Szabó Horváth Varga Kiss Molnár Németh Farkas".split()),
}

CHANNELS = ["Paid search", "Paid social", "Affiliates", "Display", "Organic", "Referral"]
CHANNEL_W = [0.30, 0.22, 0.20, 0.06, 0.15, 0.07]
FTD_P = {"Paid search": 0.46, "Paid social": 0.34, "Affiliates": 0.42, "Display": 0.26, "Organic": 0.52, "Referral": 0.58}

# symbol, name, asset class, quote ccy, contract size, weight, notional/lot USD, spread/lot USD, risk/lot USD, swap/lot/night USD
INSTRUMENTS = [
    ("EURUSD", "Euro vs US dollar", "Forex", "USD", 100000, 14, 110000, 8, 250, 7),
    ("GBPUSD", "British pound vs US dollar", "Forex", "USD", 100000, 6, 128000, 10, 280, 7),
    ("USDJPY", "US dollar vs Japanese yen", "Forex", "JPY", 100000, 5, 100000, 9, 260, 6),
    ("USDCHF", "US dollar vs Swiss franc", "Forex", "CHF", 100000, 2, 100000, 10, 250, 5),
    ("AUDUSD", "Australian dollar vs US dollar", "Forex", "USD", 100000, 2, 65000, 9, 200, 5),
    ("USDCAD", "US dollar vs Canadian dollar", "Forex", "CAD", 100000, 2, 100000, 10, 240, 5),
    ("EURGBP", "Euro vs British pound", "Forex", "GBP", 100000, 2, 110000, 10, 230, 6),
    ("EURJPY", "Euro vs Japanese yen", "Forex", "JPY", 100000, 2, 110000, 12, 270, 6),
    ("EURCHF", "Euro vs Swiss franc", "Forex", "CHF", 100000, 1, 110000, 12, 220, 5),
    ("USDPLN", "US dollar vs Polish zloty", "Forex", "PLN", 100000, 1, 100000, 25, 300, 9),
    ("NZDUSD", "New Zealand dollar vs US dollar", "Forex", "USD", 100000, 1, 60000, 11, 200, 5),
    ("US500", "US 500 index", "Indices", "USD", 10, 7, 58000, 6, 300, 6),
    ("US100", "US Tech 100 index", "Indices", "USD", 10, 10, 205000, 15, 450, 14),
    ("US30", "US 30 index", "Indices", "USD", 1, 5, 43000, 3, 250, 5),
    ("GER40", "Germany 40 index", "Indices", "EUR", 10, 8, 225000, 14, 450, 15),
    ("UK100", "UK 100 index", "Indices", "GBP", 10, 2, 110000, 10, 300, 8),
    ("EU50", "Euro 50 index", "Indices", "EUR", 10, 2, 58000, 8, 280, 6),
    ("FRA40", "France 40 index", "Indices", "EUR", 10, 1, 85000, 9, 280, 7),
    ("JP225", "Japan 225 index", "Indices", "JPY", 100, 1, 260000, 12, 400, 12),
    ("XAUUSD", "Gold vs US dollar", "Commodities", "USD", 100, 12, 265000, 25, 600, 20),
    ("XAGUSD", "Silver vs US dollar", "Commodities", "USD", 5000, 3, 155000, 22, 500, 10),
    ("USOIL", "WTI crude oil", "Commodities", "USD", 1000, 5, 70000, 30, 400, 8),
    ("UKOIL", "Brent crude oil", "Commodities", "USD", 1000, 2, 74000, 30, 400, 8),
    ("NATGAS", "Natural gas", "Commodities", "USD", 10000, 1, 32000, 40, 500, 6),
    ("VLMR", "Velmora Motors", "Shares", "USD", 100, 2, 24000, 12, 220, 3),
    ("QLLN", "Quillon Semiconductors", "Shares", "USD", 100, 2, 31000, 12, 250, 3),
    ("BRNT", "Brantis Pharma", "Shares", "EUR", 100, 1, 9000, 8, 150, 2),
    ("CRVN", "Corvane Bank", "Shares", "EUR", 100, 1, 6500, 8, 150, 2),
    ("ARDS", "Ardentis Energy", "Shares", "EUR", 100, 1, 4800, 8, 150, 2),
    ("LMTR", "Lumetra Retail", "Shares", "USD", 100, 1, 12000, 10, 180, 2),
    ("NXVA", "Nexova Cloud", "Shares", "USD", 100, 1, 18000, 10, 200, 3),
    ("SDRF", "Sundrell Foods", "Shares", "EUR", 100, 1, 7000, 8, 150, 2),
]
INST_W = np.array([i[5] for i in INSTRUMENTS], float)
INST_W /= INST_W.sum()

PROVIDERS = ["Pelorus Pay", "Tidewell Payments", "Corvex"]


def ascii_fold(s):
    return unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode().lower().replace(" ", "").replace("'", "")


def rand_time(d, h0=0, h1=24):
    secs = int(rng.integers(h0 * 3600, h1 * 3600))
    return dt.datetime.combine(d, dt.time()) + dt.timedelta(seconds=secs)


# ---------------------------------------------------------------- clients
def month_starts():
    m = dt.date(START.year, START.month, 1)
    out = []
    while m <= END:
        out.append(m)
        m = dt.date(m.year + (m.month == 12), m.month % 12 + 1, 1)
    return out


MONTHS = month_starts()
SEASON = {1: 1.15, 2: 1.05, 3: 1.10, 4: 1.0, 5: 0.98, 6: 0.95, 7: 0.92, 8: 0.80, 9: 1.02, 10: 1.08, 11: 1.05, 12: 0.85}
w = np.array([(1 + 0.28 * i / (len(MONTHS) - 1)) * SEASON[m.month] for i, m in enumerate(MONTHS)])
month_counts = rng.multinomial(N_CLIENTS, w / w.sum())

HOUR_W = np.array([1, 1, 1, 1, 1, 1, 2, 3, 4, 5, 5, 5, 5, 5, 5, 6, 6, 7, 8, 9, 9, 8, 5, 3], float)
HOUR_W /= HOUR_W.sum()
reg_times = []
for m, n in zip(MONTHS, month_counts):
    last = (dt.date(m.year + (m.month == 12), m.month % 12 + 1, 1) - dt.timedelta(1))
    last = min(last, END)
    span = (last - m).days + 1
    for _ in range(n):
        d = m + dt.timedelta(int(rng.integers(0, span)))
        # registrations peak in the evening
        hour = int(rng.choice(24, p=HOUR_W))
        reg_times.append(dt.datetime.combine(d, dt.time(hour, int(rng.integers(60)), int(rng.integers(60)))))
reg_times.sort()

cw = np.array([c[5] for c in COUNTRIES], float)
cw /= cw.sum()
clients = []
emails_seen = set()
for i, rt in enumerate(reg_times):
    cid = 100001 + i
    c = COUNTRIES[rng.choice(len(COUNTRIES), p=cw)]
    firsts, lasts = NAMES[c[4]]
    fn, ln = str(rng.choice(firsts)), str(rng.choice(lasts))
    base = f"{ascii_fold(fn)}.{ascii_fold(ln)}"
    em = f"{base}{int(rng.integers(1, 99))}@example.{rng.choice(['com', 'net', 'org'])}"
    while em in emails_seen:
        em = f"{base}{int(rng.integers(100, 999))}@example.com"
    emails_seen.add(em)
    age = int(np.clip(rng.gamma(9, 4.3), 21, 72))
    dob = rt.date() - dt.timedelta(days=int(age * 365.25 + rng.integers(0, 365)))
    ch = str(rng.choice(CHANNELS, p=CHANNEL_W))
    clients.append(dict(client_id=cid, first_name=fn, last_name=ln, email=em, date_of_birth=dob,
                        country_code=c[0], acquisition_channel=ch, registered_at=rt))

# ---------------------------------------------------------------- onboarding (identity checks)
cases = []
approved_at = {}
for cl in clients:
    rt = cl["registered_at"]
    events = []
    status = "pending"
    t = rt
    if rng.random() < 0.88:
        attempts = 0
        while True:
            attempts += 1
            t = t + dt.timedelta(hours=float(rng.exponential(10 if attempts == 1 else 30)))
            doc = str(rng.choice(["passport", "id_card", "driving_licence"], p=[0.45, 0.5, 0.05]))
            events.append({"type": "document_uploaded", "at": t,
                           "document": {"kind": doc, "issuing_country": cl["country_code"]}})
            manual = rng.random() < 0.25
            t = t + dt.timedelta(hours=float(rng.exponential(20 if manual else 0.1)))
            fail_doc = rng.random() < 0.10
            fail_live = rng.random() < 0.06
            hit = rng.random() < 0.015
            checks = [
                {"name": "document_authenticity", "outcome": "fail" if fail_doc else "pass"},
                {"name": "liveness", "outcome": "fail" if fail_live else "pass"},
                {"name": "sanctions_screening", "outcome": "hit" if hit else "clear"},
            ]
            result = "fail" if (fail_doc or fail_live or hit) else "pass"
            events.append({"type": "check_completed", "at": t, "result": result,
                           "review": "manual" if manual else "automatic", "checks": checks})
            if result == "pass":
                t = t + dt.timedelta(minutes=float(rng.exponential(30)))
                events.append({"type": "case_approved", "at": t, "decided_by": "manual" if manual else "automatic"})
                status = "approved"
                approved_at[cl["client_id"]] = t
                break
            if hit or attempts >= 2 or rng.random() < 0.45:
                t = t + dt.timedelta(hours=float(rng.exponential(12)))
                events.append({"type": "case_rejected", "at": t,
                               "reason": "sanctions_match" if hit else ("document_invalid" if fail_doc else "liveness_failed")})
                status = "rejected"
                break
    # cases opened after the export cut-off keep only what happened before it
    events = [e for e in events if e["at"] <= EXPORT_TIME]
    if status == "approved" and cl["client_id"] in approved_at and approved_at[cl["client_id"]] > EXPORT_TIME:
        status = "pending"
        del approved_at[cl["client_id"]]
    if status == "rejected" and not any(e["type"] == "case_rejected" for e in events):
        status = "pending"
    cl["kyc_status"] = status
    cases.append({"case_id": f"VL-{rt:%y%m}-{cl['client_id'] % 100000:05d}", "client_reference": f"OMD-{cl['client_id']}",
                  "opened_at": rt, "status": status, "applicant": {"residence_country": cl["country_code"]},
                  "events": events})

# ---------------------------------------------------------------- payments
attempt_rows = []          # every attempt, all providers
transactions = []          # completed movements in the platform DB
ref_counter = [1000000]
tx_counter = [0]


def next_ref(prefix):
    ref_counter[0] += 1
    return f"OMD-{prefix}-{ref_counter[0]}"


def approval_prob(provider, country, when, amount_eur, ftd):
    p = {"Pelorus Pay": 0.87, "Tidewell Payments": 0.82, "Corvex": 0.93}[provider]
    if ftd:
        p -= 0.07
    if amount_eur > 5000:
        p -= 0.08
    # Tidewell's card approvals in Italy and Spain fall from May 2026
    if provider == "Tidewell Payments" and country in ("IT", "ES") and when.date() >= dt.date(2026, 5, 1):
        p -= 0.17
    return max(0.3, p)


DECLINES = {
    "Pelorus Pay": (["Insufficient funds", "Do not honour", "3-D Secure authentication failed", "Suspected fraud", "Card expired"],
                    [0.35, 0.25, 0.22, 0.10, 0.08]),
    "Tidewell Payments": (["51", "05", "65", "59", "54"], [0.36, 0.28, 0.16, 0.12, 0.08]),
    "Corvex": (["insufficient_balance", "user_cancelled", "risk_rejected"], [0.45, 0.35, 0.20]),
}


def provider_fee(provider, method, amount, approved):
    if provider == "Pelorus Pay":
        return round(amount * 0.019 + 0.25, 2) if approved else 0.0
    if provider == "Tidewell Payments":
        if not approved:
            return None   # exported as "n/a"
        return 1.00 if method == "Bank transfer" else round(amount * 0.015 + 0.30, 2)
    return round(amount * 0.024, 2) if approved else 0.10


def try_deposit(acct, when, amount, ftd):
    """Simulate payment attempts. Returns (approved timestamp, provider) or (None, None)."""
    country = acct["country_code"]
    method = str(rng.choice(["Card", "Bank transfer", "E-wallet"], p=[0.66, 0.13, 0.21]))
    t = when
    for k in range(3):
        if method == "Card":
            provider = "Pelorus Pay" if rng.random() < 0.6 else "Tidewell Payments"
        elif method == "Bank transfer":
            provider = "Tidewell Payments"
        else:
            provider = "Corvex"
        amount_eur = to_eur(acct["base_currency"], amount, t.date())
        ok = rng.random() < approval_prob(provider, country, t, amount_eur, ftd)
        ref = next_ref("DEP")
        fee = provider_fee(provider, method, amount, ok)
        reasons, rp = DECLINES[provider]
        attempt_rows.append(dict(provider=provider, reference=ref, time=t, amount=amount, currency=acct["base_currency"],
                                 method=method, approved=ok, reason=None if ok else str(rng.choice(reasons, p=rp)),
                                 fee=fee, country=country))
        if ok:
            tx_counter[0] += 1
            transactions.append(dict(transaction_id=tx_counter[0], account_id=acct["account_id"], transaction_type="Deposit",
                                     amount=amount, currency=acct["base_currency"], payment_method=method,
                                     payment_provider=provider, provider_reference=ref, status="Completed", created_at=t))
            acct["last_provider"] = (provider, method)
            return t, provider
        if rng.random() > 0.55:
            return None, None
        t = t + dt.timedelta(minutes=float(rng.uniform(1, 25)))
        if method == "Card" and rng.random() < 0.4:
            method = str(rng.choice(["Card", "E-wallet"]))
    return None, None


def withdraw(acct, when, amount):
    provider, method = acct.get("last_provider", ("Pelorus Pay", "Card"))
    status = "Completed" if rng.random() < 0.95 else "Cancelled"
    if when.date() >= END - dt.timedelta(2) and rng.random() < 0.6:
        status = "Pending"
    tx_counter[0] += 1
    transactions.append(dict(transaction_id=tx_counter[0], account_id=acct["account_id"], transaction_type="Withdrawal",
                             amount=round(amount, 2), currency=acct["base_currency"], payment_method=method,
                             payment_provider=provider, provider_reference=next_ref("WDR"), status=status, created_at=when))
    return status == "Completed"


def deposit_amount(ccy, d, first):
    eur = float(rng.choice([100, 200, 250, 300, 500, 750, 1000, 1500, 2000, 2500, 5000, 10000],
                           p=[.10, .12, .14, .08, .20, .06, .13, .05, .05, .03, .03, .01]))
    if not first:
        eur *= float(rng.uniform(0.5, 1.2))
    amt = eur_to(ccy, eur, d)
    step = 50 if ccy in ("PLN", "SEK") else 10
    return float(max(step, round(amt / step) * step))


# ---------------------------------------------------------------- accounts and trading
accounts = []
trades = []
balances = []
acct_counter = [5000000]


def base_currency(cc):
    r = rng.random()
    if cc == "PL":
        return "PLN" if r < 0.7 else ("EUR" if r < 0.9 else "USD")
    if cc == "SE":
        return "SEK" if r < 0.6 else ("EUR" if r < 0.9 else "USD")
    if cc in ("CZ", "RO", "HU"):
        return "EUR" if r < 0.7 else "USD"
    return "EUR" if r < 0.85 else "USD"


def new_account(cl, opened, ccy=None, atype=None):
    acct_counter[0] += 1
    atype = atype or str(rng.choice(["Standard", "Pro", "Swap-free"], p=[0.8, 0.15, 0.05]))
    a = dict(account_id=acct_counter[0], client_id=cl["client_id"], account_type=atype,
             base_currency=ccy or base_currency(cl["country_code"]), leverage=100 if atype == "Pro" else 30,
             manager_id=None, opened_at=opened, closed_at=None, status=None, country_code=cl["country_code"])
    accounts.append(a)
    return a


def pick_manager(cc, d):
    desk = C_BY_CODE[cc][3]
    pool = [m[0] for m in MANAGERS if m[2] == desk and m[3] <= d]
    return int(rng.choice(pool))


trade_counter = [0]


def simulate_account(a, first_day, life_end, first_deposit_amount, ftd_flag):
    """Day-by-day simulation of one funded account. first deposit already approved on first_day."""
    ccy = a["base_currency"]
    balance = first_deposit_amount
    p_trade = float(np.clip(rng.beta(2, 4.5), 0.04, 0.8))
    lam = float(rng.gamma(2.0, 0.7))
    risk_f = float(rng.uniform(0.012, 0.06))
    mu = float(rng.normal(-0.11, 0.06))
    favs = rng.choice(len(INSTRUMENTS), size=int(rng.integers(1, 5)), replace=False, p=INST_W)
    dep_rate = float(rng.gamma(1.6, 0.45)) / 30
    wd_rate = float(rng.uniform(0.05, 0.3)) / 30
    pending = []      # open trades: dict with close_time, profit, swap, row
    closed_at = None
    final_wd_day = life_end + dt.timedelta(int(rng.integers(3, 30))) if rng.random() < 0.6 else None
    close_day = None
    d = first_day
    while d <= END:
        # deposits
        if d <= life_end and d > first_day and rng.random() < dep_rate:
            amt = deposit_amount(ccy, d, False)
            ok, _ = try_deposit(a, rand_time(d, 7, 23), amt, False)
            if ok:
                balance += amt
        # trading
        if d <= life_end and d in TRADING_SET and balance > 15 and rng.random() < p_trade:
            for _ in range(1 + int(rng.poisson(lam))):
                if balance <= 15:
                    break
                inst_idx = int(rng.choice(favs)) if rng.random() < 0.8 else int(rng.choice(len(INSTRUMENTS), p=INST_W))
                inst = INSTRUMENTS[inst_idx]
                open_t = rand_time(d, 7, 21)
                dur_h = float(np.clip(rng.lognormal(math.log(2.5), 1.6), 0.02, 24 * 40))
                close_t = open_t + dt.timedelta(hours=dur_h)
                while close_t.date().weekday() >= 5 or close_t.date() in NO_TRADING:   # markets closed
                    close_t += dt.timedelta(days=1)
                risk = balance * risk_f
                risk_usd = risk / usd_to(ccy, 1.0, d)
                lots = max(0.01, round(risk_usd / inst[8], 2))
                notional = round(lots * inst[6] * float(rng.uniform(0.95, 1.05)), 2)
                pro = a["account_type"] == "Pro"
                spread = round(usd_to(ccy, lots * inst[7] * (0.3 if pro else 1.0), d), 2)
                comm = round(usd_to(ccy, lots * 7.0, d), 2) if pro and inst[2] in ("Forex", "Commodities") else 0.0
                profit = float(np.clip(risk * rng.normal(mu, 1.0), -2.5 * risk, 4 * risk))
                trade_counter[0] += 1
                row = dict(trade_id=trade_counter[0], account_id=a["account_id"], instrument_id=inst_idx + 1,
                           side=str(rng.choice(["Buy", "Sell"], p=[0.58, 0.42])), volume_lots=lots, notional_usd=notional,
                           open_time=open_t, close_time=None, profit=None, commission=comm, swap=None, spread_cost=spread)
                trades.append(row)
                balance -= comm
                nights = (close_t.date() - open_t.date()).days
                swap_usd = 0.0 if a["account_type"] == "Swap-free" else nights * lots * inst[9]
                pending.append(dict(close_time=close_t, profit=profit, swap_usd=swap_usd, row=row, open_time=open_t))
        # closes during the day
        still = []
        for p in sorted(pending, key=lambda x: x["close_time"]):
            if p["close_time"].date() == d:
                swap = round(usd_to(ccy, p["swap_usd"], d), 2)
                profit = round(max(p["profit"], -(balance - swap)), 2)   # negative balance protection
                balance += profit - swap
                p["row"].update(close_time=p["close_time"], profit=profit, swap=swap)
            else:
                still.append(p)
        pending = still
        # withdrawals
        if d <= life_end and balance > 300 and rng.random() < wd_rate:
            amt = round(balance * float(rng.uniform(0.2, 0.6)), -1)
            if withdraw(a, rand_time(d, 8, 22), amt):
                balance -= amt
        if final_wd_day and d == final_wd_day and balance > 50 and not pending:
            amt = round(balance, 2)
            if withdraw(a, rand_time(d, 8, 22), amt):
                balance -= amt
                if rng.random() < 0.55:
                    close_day = d + dt.timedelta(int(rng.integers(1, 60)))
        if close_day and d >= close_day and not pending:
            closed_at = rand_time(d, 9, 18)
            break
        # end-of-day snapshot on trading days
        if d in TRADING_SET and (balance > 0.005 or pending):
            floating = 0.0
            for p in pending:
                span = (p["close_time"] - p["open_time"]).total_seconds()
                eod = dt.datetime.combine(d, dt.time(22, 0))
                frac = min(1.0, max(0.0, (eod - p["open_time"]).total_seconds() / span)) if span > 0 else 1.0
                floating += p["profit"] * frac * float(rng.uniform(0.6, 1.4))
            equity = max(0.0, balance + floating)
            balances.append((d, a["account_id"], round(balance, 2), round(equity, 2), len(pending)))
        d += dt.timedelta(1)
    a["closed_at"] = closed_at
    return closed_at


ftd_clients = set()
for cl in clients:
    a = new_account(cl, cl["registered_at"])
    if cl["kyc_status"] != "approved":
        a["status"] = "Rejected" if cl["kyc_status"] == "rejected" else "Pending verification"
        continue
    a["status"] = "Active"
    ap = approved_at[cl["client_id"]]
    if rng.random() > FTD_P[cl["acquisition_channel"]]:
        continue
    # first deposit, with one retry session on another day if every attempt fails
    when = ap + dt.timedelta(hours=float(rng.exponential(6 * 24)))
    ok = None
    for session in range(2):
        if when.date() > END:
            break
        amt = deposit_amount(a["base_currency"], when.date(), True)
        ok, _ = try_deposit(a, when, amt, True)
        if ok or rng.random() > 0.5:
            break
        when = when + dt.timedelta(days=float(rng.uniform(1, 5)))
    if not ok:
        continue
    ftd_clients.add(cl["client_id"])
    a["manager_id"] = pick_manager(cl["country_code"], ok.date())
    life = dt.timedelta(days=float(max(1, 210 * rng.weibull(0.8))))
    life_end = ok.date() + life
    closed = simulate_account(a, ok.date(), life_end, amt, True)
    if closed:
        a["status"] = "Closed"
    # some clients open a second account later
    if rng.random() < 0.12:
        second_day = ok.date() + dt.timedelta(int(rng.integers(20, 200)))
        if second_day < min(life_end, END):
            ccy2 = "USD" if a["base_currency"] != "USD" else "EUR"
            b = new_account(cl, rand_time(second_day, 8, 22), ccy=ccy2, atype="Pro" if rng.random() < 0.4 else "Standard")
            b["status"] = "Active"
            b["manager_id"] = a["manager_id"]
            amt2 = deposit_amount(ccy2, second_day, False)
            ok2, _ = try_deposit(b, rand_time(second_day, 8, 22), amt2, False)
            if ok2:
                closed2 = simulate_account(b, ok2.date(), life_end, amt2, False)
                if closed2:
                    b["status"] = "Closed"

# ---------------------------------------------------------------- planted defects
# 1. inconsistent and missing country values, trailing spaces
for cl in clients:
    code = cl["country_code"]
    eng = C_BY_CODE[code][1]
    r = rng.random()
    if r < 0.02:
        val = None
    elif r < 0.08:
        val = code
    elif r < 0.11:
        val = eng.lower()
    elif r < 0.13:
        val = C_BY_CODE[code][6]
    elif r < 0.16:
        val = eng + " "
    else:
        val = eng
    cl["country"] = val
    if rng.random() < 0.02:
        cl["last_name"] = cl["last_name"] + "  "
    if rng.random() < 0.015:
        cl["acquisition_channel"] = cl["acquisition_channel"] + " "

# 2. an account whose client is missing from the CRM table (client deleted, account kept)
funded = [a for a in accounts if a["manager_id"] is not None and a["status"] == "Active"]
orphan = funded[len(funded) // 3]
orphan_client = orphan["client_id"]
clients = [c for c in clients if c["client_id"] != orphan_client]
for a in accounts:
    if a["client_id"] == orphan_client:
        a["client_id"] = 199999

# 3. exact duplicate client rows (a CRM sync glitch)
dup_idx = sorted(rng.choice(len(clients), size=8, replace=False))
dups = [dict(clients[i]) for i in dup_idx]
clients_out = clients + dups
clients_out.sort(key=lambda c: (c["registered_at"], c["client_id"]))

# 4. a few impossible amounts in the platform's transactions
some_accts = rng.choice([a["account_id"] for a in funded], size=5, replace=False)
bad_amounts = [-250.0, -1000.0, 0.0, 0.0, 999999999.99]
for acc_id, amt in zip(some_accts, bad_amounts):
    acc = next(a for a in accounts if a["account_id"] == acc_id)
    tx_counter[0] += 1
    d = START + dt.timedelta(int(rng.integers(30, (END - START).days - 30)))
    transactions.append(dict(transaction_id=tx_counter[0], account_id=int(acc_id), transaction_type="Deposit", amount=amt,
                             currency=acc["base_currency"], payment_method="Card", payment_provider="Pelorus Pay",
                             provider_reference=next_ref("DEP"), status="Completed", created_at=rand_time(d, 9, 20)))

transactions.sort(key=lambda t: t["created_at"])
for i, t in enumerate(transactions, 1):
    t["transaction_id"] = i
trades.sort(key=lambda t: t["open_time"])
for i, t in enumerate(trades, 1):
    t["trade_id"] = i
balances.sort()


# ---------------------------------------------------------------- write: PostgreSQL CSVs
def fmt(v):
    if v is None:
        return ""
    if isinstance(v, dt.datetime):
        return v.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(v, dt.date):
        return v.isoformat()
    if isinstance(v, float):
        return f"{v:.2f}"
    return v


def write_csv(path, header, rows, delimiter=","):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f, delimiter=delimiter, lineterminator="\n")
        w.writerow(header)
        for r in rows:
            w.writerow([fmt(x) for x in r])


pg = os.path.join(OUT, "postgres")
write_csv(f"{pg}/desks.csv", ["desk_id", "desk_name", "head_manager_id"], DESKS)
write_csv(f"{pg}/account_managers.csv", ["manager_id", "full_name", "email", "desk_id", "start_date"],
          [(m[0], m[1], m[1].lower().replace(" ", ".") + "@omodos-markets.example", m[2], m[3]) for m in MANAGERS])
write_csv(f"{pg}/countries.csv", ["country_code", "country_name", "region"], [(c[0], c[1], c[2]) for c in COUNTRIES])
write_csv(f"{pg}/instruments.csv", ["instrument_id", "symbol", "instrument_name", "asset_class", "quote_currency", "contract_size"],
          [(i + 1, x[0], x[1], x[2], x[3], x[4]) for i, x in enumerate(INSTRUMENTS)])
write_csv(f"{pg}/clients.csv", ["client_id", "first_name", "last_name", "email", "date_of_birth", "country",
                                "acquisition_channel", "registered_at"],
          [(c["client_id"], c["first_name"], c["last_name"], c["email"], c["date_of_birth"], c["country"],
            c["acquisition_channel"], c["registered_at"]) for c in clients_out])
write_csv(f"{pg}/accounts.csv", ["account_id", "client_id", "account_type", "base_currency", "leverage", "manager_id",
                                 "status", "opened_at", "closed_at"],
          [(a["account_id"], a["client_id"], a["account_type"], a["base_currency"], a["leverage"], a["manager_id"],
            a["status"], a["opened_at"], a["closed_at"]) for a in accounts])
write_csv(f"{pg}/trades.csv", ["trade_id", "account_id", "instrument_id", "side", "volume_lots", "notional_usd", "open_time",
                               "close_time", "profit", "commission", "swap", "spread_cost"],
          [(t["trade_id"], t["account_id"], t["instrument_id"], t["side"], t["volume_lots"], t["notional_usd"], t["open_time"],
            t["close_time"], t["profit"], t["commission"], t["swap"], t["spread_cost"]) for t in trades])
write_csv(f"{pg}/transactions.csv", ["transaction_id", "account_id", "transaction_type", "amount", "currency", "payment_method",
                                     "payment_provider", "provider_reference", "status", "created_at"],
          [(t["transaction_id"], t["account_id"], t["transaction_type"], t["amount"], t["currency"], t["payment_method"],
            t["payment_provider"], t["provider_reference"], t["status"], t["created_at"]) for t in transactions])
write_csv(f"{pg}/account_balances_daily.csv", ["balance_date", "account_id", "balance", "equity", "open_positions"], balances)

# ---------------------------------------------------------------- write: payment-provider exports (one file per provider per month)
by_pm = defaultdict(list)
for i, r in enumerate(attempt_rows):
    if r["time"].date() <= END:
        by_pm[(r["provider"], r["time"].strftime("%Y-%m"))].append(r)

for (prov, ym), rows in sorted(by_pm.items()):
    rows.sort(key=lambda r: r["time"])
    if prov == "Pelorus Pay":
        out = [("pl_" + hashlib.md5(r["reference"].encode()).hexdigest()[:12], r["reference"], r["time"].strftime("%Y-%m-%dT%H:%M:%SZ"),
                f"{r['amount']:.2f}", r["currency"], r["method"].lower().replace(" ", "_"),
                "APPROVED" if r["approved"] else "DECLINED", r["reason"] or "", f"{r['fee']:.2f}", r["country"]) for r in rows]
        write_csv(f"{OUT}/payments/pelorus/pelorus_{ym}.csv",
                  ["attempt_id", "merchant_reference", "created_utc", "amount", "currency", "method", "status",
                   "decline_reason", "fee", "card_country"], out)
    elif prov == "Tidewell Payments":
        out = [(str(7000000000 + int(r["reference"].split("-")[-1])), r["reference"], r["time"].strftime("%d/%m/%Y %H:%M"),
                f"{r['amount']:.2f}", r["currency"], r["method"], "Approved" if r["approved"] else "Declined",
                r["reason"] or "", "n/a" if r["fee"] is None else f"{r['fee']:.2f}") for r in rows]
        write_csv(f"{OUT}/payments/tidewell/Tidewell_Omodos_{ym}.csv",
                  ["TransactionID", "OrderRef", "Date", "Amount", "Currency", "PaymentMethod", "Result", "ReasonCode", "Fee"],
                  out, delimiter=";")
    else:
        out = []
        for r in rows:
            fee_eur = to_eur(r["currency"], r["fee"], r["time"].date())
            u = rng.integers(0, 16, 32)
            uid = "".join("0123456789abcdef"[x] for x in u)
            uid = f"{uid[:8]}-{uid[8:12]}-{uid[12:16]}-{uid[16:20]}-{uid[20:]}"
            out.append((uid, r["reference"], r["time"].strftime("%Y-%m-%d %H:%M:%S"), f"{r['amount']:.2f}", r["currency"],
                        "success" if r["approved"] else "failed", r["reason"] or "", f"{fee_eur:.2f}", "EUR",
                        "open_banking" if rng.random() < 0.3 else "wallet"))
        write_csv(f"{OUT}/payments/corvex/corvex_{ym}.csv",
                  ["id", "reference", "timestamp", "amount", "currency", "state", "failure_reason", "fee_amount",
                   "fee_currency", "funding_source"], out)

# ---------------------------------------------------------------- write: FX
write_csv(f"{OUT}/fx/eur_reference_rates.csv", ["Date", "USD", "PLN", "SEK"],
          [(d, f"{fx_table['USD'][d]:.4f}", f"{fx_table['PLN'][d]:.4f}", f"{fx_table['SEK'][d]:.4f}") for d in FX_DAYS])


# ---------------------------------------------------------------- write: onboarding JSON
def iso(t):
    return t.strftime("%Y-%m-%dT%H:%M:%SZ")


json_cases = []
for c in cases:
    evs = []
    for e in c["events"]:
        e2 = {k: (iso(v) if isinstance(v, dt.datetime) else v) for k, v in e.items()}
        evs.append(e2)
    json_cases.append({"case_id": c["case_id"], "client_reference": c["client_reference"], "opened_at": iso(c["opened_at"]),
                       "status": c["status"], "applicant": c["applicant"], "events": evs})
os.makedirs(f"{OUT}/onboarding", exist_ok=True)
with open(f"{OUT}/onboarding/identity_checks.json", "w", encoding="utf-8") as f:
    json.dump({"export": {"vendor": "Verilune ID (fictional)", "merchant": "Omodos Markets Ltd (fictional)",
                          "generated_at": iso(EXPORT_TIME), "case_count": len(json_cases)},
               "cases": json_cases}, f, ensure_ascii=False, indent=1)

# ---------------------------------------------------------------- monthly actuals for the workbook
month_key = lambda d: dt.date(d.year, d.month, 1)
acct_ccy = {a["account_id"]: a["base_currency"] for a in accounts}
client_of = {a["account_id"]: a["client_id"] for a in accounts}
reg_by = defaultdict(int)
for c in clients:
    reg_by[(month_key(c["registered_at"].date()), c["acquisition_channel"].strip())] += 1
first_dep = {}
for t in transactions:
    if t["transaction_type"] == "Deposit" and t["amount"] > 0 and t["amount"] < 1e8:
        cid = client_of[t["account_id"]]
        if cid not in first_dep:
            first_dep[cid] = t["created_at"].date()
ch_of = {c["client_id"]: c["acquisition_channel"].strip() for c in clients}
ftd_by = defaultdict(int)
for cid, d in first_dep.items():
    if cid in ch_of:
        ftd_by[(month_key(d), ch_of[cid])] += 1
rev = defaultdict(float)
for t in trades:
    ccy = acct_ccy[t["account_id"]]
    m = month_key(t["open_time"].date())
    rev[(m, "Spread revenue")] += to_eur(ccy, t["spread_cost"], t["open_time"].date())
    rev[(m, "Commission revenue")] += to_eur(ccy, t["commission"], t["open_time"].date())
    if t["swap"] is not None:
        rev[(m, "Swap revenue")] += to_eur(ccy, t["swap"], t["close_time"].date())
fees = defaultdict(float)
for r in attempt_rows:
    if r["fee"]:
        fees[month_key(r["time"].date())] += to_eur(r["currency"], r["fee"], r["time"].date())

CPR = {"Paid search": 92, "Paid social": 68, "Display": 125}
spend = {}
for m in MONTHS:
    for ch in ["Paid search", "Paid social", "Affiliates", "Display"]:
        if ch == "Affiliates":
            v = ftd_by[(m, ch)] * 320 + 1500
        else:
            v = reg_by[(m, ch)] * CPR[ch]
        spend[(m, ch)] = round(v * float(rng.uniform(0.9, 1.1)), -1)

# ---------------------------------------------------------------- write: Excel workbook
wb = Workbook()
ws = wb.active
ws.title = "Marketing spend"
bold = Font(bold=True)
ws["A1"] = "Omodos Markets Ltd - marketing spend by channel (EUR)"
ws["A1"].font = Font(bold=True, size=13)
ws["A2"] = "Exported by Marketing on 1 Dec 2026. Fictional company, synthetic data."
hdr = ["Channel"] + [m.strftime("%b %Y") for m in MONTHS] + ["Total"]
for j, h in enumerate(hdr, 1):
    ws.cell(row=4, column=j, value=h).font = bold
for i, ch in enumerate(["Paid search", "Paid social", "Affiliates", "Display"], 5):
    ws.cell(row=i, column=1, value=ch)
    for j, m in enumerate(MONTHS, 2):
        v = spend[(m, ch)]
        if ch == "Affiliates" and m == MONTHS[-1]:
            ws.cell(row=i, column=j, value="tbc")      # invoice not received yet
        else:
            ws.cell(row=i, column=j, value=v).number_format = "#,##0"
    row_total = sum(spend[(m, ch)] for m in MONTHS if not (ch == "Affiliates" and m == MONTHS[-1]))
    ws.cell(row=i, column=len(MONTHS) + 2, value=row_total).number_format = "#,##0"
ws.cell(row=9, column=1, value="Total").font = bold
for j in range(2, len(MONTHS) + 3):
    col_sum = sum(ws.cell(row=r, column=j).value for r in range(5, 9) if isinstance(ws.cell(row=r, column=j).value, (int, float)))
    c = ws.cell(row=9, column=j, value=col_sum)
    c.font = bold
    c.number_format = "#,##0"
ws.column_dimensions["A"].width = 16
ws.freeze_panes = "B5"

BUDGET_MONTHS = [dt.date(y, m, 1) for y in (2025, 2026) for m in range(1, 13)]
wb2 = wb.create_sheet("Budget")
wb2["A1"] = "Omodos Markets Ltd - budget FY2025 and FY2026 (EUR)"
wb2["A1"].font = Font(bold=True, size=13)
wb2["A2"] = "Approved by Finance. Fictional company, synthetic data."
hdr = ["Line", "Type"] + [m.strftime("%b %Y") for m in BUDGET_MONTHS]
for j, h in enumerate(hdr, 1):
    wb2.cell(row=4, column=j, value=h).font = bold


def smooth_actual(key_fn, m):
    """Average of the actuals around month m (or a projection for December 2026)."""
    vals = []
    for k in (-1, 0, 1):
        mm = dt.date(m.year + (m.month + k - 1) // 12, (m.month + k - 1) % 12 + 1, 1)
        if START <= mm <= END:
            vals.append(key_fn(mm))
    return sum(vals) / len(vals)


lines = [("Spread revenue", "Revenue", lambda m: rev[(m, "Spread revenue")]),
         ("Commission revenue", "Revenue", lambda m: rev[(m, "Commission revenue")]),
         ("Swap revenue", "Revenue", lambda m: rev[(m, "Swap revenue")]),
         ("Marketing - paid search", "Cost", lambda m: spend.get((m, "Paid search"), 0)),
         ("Marketing - paid social", "Cost", lambda m: spend.get((m, "Paid social"), 0)),
         ("Marketing - affiliates", "Cost", lambda m: spend.get((m, "Affiliates"), 0)),
         ("Marketing - display", "Cost", lambda m: spend.get((m, "Display"), 0)),
         ("Payment provider fees", "Cost", lambda m: fees[m])]
for i, (name, typ, fn) in enumerate(lines, 5):
    wb2.cell(row=i, column=1, value=name)
    wb2.cell(row=i, column=2, value=typ)
    for j, m in enumerate(BUDGET_MONTHS, 3):
        base = smooth_actual(fn, m if m <= END else dt.date(2026, 11, 1))
        factor = 1.08 if typ == "Revenue" else 0.97
        wb2.cell(row=i, column=j, value=round(base * factor * float(rng.uniform(0.95, 1.05)), -1)).number_format = "#,##0"
wb2.column_dimensions["A"].width = 26
wb2.freeze_panes = "C5"

wb3 = wb.create_sheet("KPI targets")
wb3["A1"] = "Management KPI targets 2026"
wb3["A1"].font = Font(bold=True, size=13)
months26 = [dt.date(2026, m, 1) for m in range(1, 13)]
for j, h in enumerate(["KPI"] + [m.strftime("%b %Y") for m in months26], 1):
    wb3.cell(row=3, column=j, value=h).font = bold
reg_m = defaultdict(int)
for c in clients:
    reg_m[month_key(c["registered_at"].date())] += 1
ftd_m = defaultdict(int)
for cid, d in first_dep.items():
    ftd_m[month_key(d)] += 1
netdep_m = defaultdict(float)
for t in transactions:
    if t["status"] == "Completed" and 0 < t["amount"] < 1e8:
        sgn = 1 if t["transaction_type"] == "Deposit" else -1
        netdep_m[month_key(t["created_at"].date())] += sgn * to_eur(t["currency"], t["amount"], t["created_at"].date())
kpis = [("Registrations", lambda m: reg_m[m], 1.10, 0),
        ("First-time depositors", lambda m: ftd_m[m], 1.10, 0),
        ("Net deposits (EUR)", lambda m: netdep_m[m], 1.12, -3)]
for i, (name, fn, f, rd) in enumerate(kpis, 4):
    wb3.cell(row=i, column=1, value=name)
    for j, m in enumerate(months26, 2):
        base = smooth_actual(fn, m if m <= END else dt.date(2026, 11, 1))
        wb3.cell(row=i, column=j, value=round(base * f, rd) if rd else int(round(base * f))).number_format = "#,##0"
wb3.column_dimensions["A"].width = 22
os.makedirs(f"{OUT}/excel", exist_ok=True)
wb.save(f"{OUT}/excel/omodos_marketing_and_budget.xlsx")

# ---------------------------------------------------------------- summary
print("clients rows", len(clients_out), "(unique", len(clients), ")")
print("accounts", len(accounts), "funded clients", len(ftd_clients))
print("trades", len(trades), "open", sum(1 for t in trades if t["close_time"] is None))
print("transactions", len(transactions))
print("balance rows", len(balances))
print("payment attempts", len(attempt_rows), "approved", sum(r["approved"] for r in attempt_rows))
print("onboarding cases", len(cases), {s: sum(1 for c in cases if c["status"] == s) for s in ("approved", "rejected", "pending")})
print("orphan account", orphan["account_id"])
tot = defaultdict(float)
for (m, k), v in rev.items():
    tot[m.year] += v
print("revenue EUR by year", {k: round(v) for k, v in tot.items()})
