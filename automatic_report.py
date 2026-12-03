import html
import io
import re
from datetime import date

import altair as alt
import pandas as pd
import streamlit as st
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import column_index_from_string, get_column_letter

# =====================================================================
# KONFIGURASI
# =====================================================================

# Kolom di file Agent Production Report yang kamu tandai kuning
# (data mulai dari baris 11 di Excel)
COL = {
    "agent": "A",             # Agent Name
    "data_base": "E",         # Data Campaign > Total
    "utilized": "I",          # Data Distributed > Data Utilized > Total
    "attempted": "R",         # Call Attempt
    "connected": "T",         # Connected > Y
    "contacted": "AC",        # Contacted > Y
    "interest": "CC",         # Interested > Total Interest
    "business_result": "CH",  # Total Br
}
START_ROW = 11

# Pengelompokan campaign -> program. Nama campaign harus sama dengan yang di file
# (huruf besar/kecil tidak masalah).
# "exclude" = agent yang tidak ikut dihitung di program itu (sesuai tabel manual kamu).
PROGRAMS = {
    "Ketersambungan Bale Syariah": {
        "campaigns": [
            "Aktivasi Bale_NTB ALL",
            "aktivasi bale 27 oktober 2026",
            "BSN_BALESYARIAH_BALIKPAPAN",
            "butuh_bantu_aktivasibales_ecb_kemenag",
        ],
        "exclude": ["Wilyana Parhan Nur Zaman"],
    },
    "BSN Prioritas-Drop Fund": {
        "campaigns": ["BSN_DROPFUND_150"],
        "exclude": [],
    },
    "BSN-Cicil Emas": {
        "campaigns": [
            "BSN_GEMAS_HARMONI",
            "CILEMBANDUNG",
            "CROSS_SELLING",
            "cross_selling_28_oktober_2026",
            "CROSS_SELLING_CICIL_EMAS",
        ],
        "exclude": ["Muhammad Farell Ardhan", "Amaliah"],
    },
    "MRF-Refinancing": {
        "campaigns": ["BSN_MRF_REFINANCING"],
        "exclude": ["Fadhilah Amalia"],
    },
    "RFD Deposito": {
        "campaigns": ["BSN_RFD_DEPOSITO_1"],
        "exclude": [],
    },
    "ETB ONE": {
        "campaigns": [
            "data_all_etbone_belum_call_27_oktober_2026",
            "data all etbone as of 27 oktober 2026",
            "ETBone_Berminat",
            "ETBone_Delivered",
            "ETBone_Read",
        ],
        "exclude": [],
    },
    "Complaint to Sell": {
        "campaigns": ["complaint_to_sell_10_oktober_2026"],
        "exclude": ["Dini Julianti"],
    },
}

# Kolom di file Campaign Productivity Report (satu baris = satu campaign, data mulai baris 11)
CAMPAIGN_COL = {
    "campaign": "A",          # Campaign
    "data_base": "F",         # Data Campaign > Total
    "utilized": "J",          # Data Distributed > Data Utilized > Total
    "attempted": "S",         # Call Attempt
    "connected": "U",         # Connected > Y
    "contacted": "AB",        # Contacted > Y
    "interest": "CG",         # Interested > total
    "business_result": "CM",  # Business Result > TOTAL
}
CAMPAIGN_START_ROW = 11

# Pengelompokan campaign -> program untuk Campaign Production Report.
# Format: (judul grup atau None, nama program di tabel, [nama campaign di file]).
# Baris pertama sebuah grup menampilkan judul grup di atasnya (contoh: "X-Sell by Outbound").
CAMPAIGN_GROUPS = [
    (None, "Ketersambungan Bale Syariah", [
        "Aktivasi Bale_NTB ALL",
        "aktivasi bale 27 oktober 2026",
        "butuh_bantu_aktivasibales_ecb_kemenag",
        "KC_Malang_Aktivasi_Bale_Syariah_FINAL3",
        "BSN_BALESYARIAH_BALIKPAPAN",
    ]),
    (None, "BSN Prioritas-Drop Fund", ["BSN_DROPFUND_150"]),
    (None, "BSN Cicil Emas", ["BSN_GEMAS_HARMONI", "CILEMBANDUNG"]),
    (None, "MRF Refinancing", ["BSN_MRF_REFINANCING"]),
    (None, "RFD Deposito", ["BSN_RFD_DEPOSITO_1"]),
    (None, "ETB ONE", [
        "data_all_etbone_belum_call_27_oktober_2026",
        "data all etbone as of 27 oktober 2026",
        "ETBone_Berminat", "ETBONE_BERMINAT",
        "ETBone_Delivered", "ETBONE_DELIVERED",
        "ETBone_Read", "ETBONE_READ",
    ]),
    (None, "COMPLAINT TO SELL", ["complaint_to_sell_10_oktober_2026"]),
    (None, "Inbound - Refinancing", ["DARI_INBOUND_UNTUK_OUTBOUND"]),
    (None, "Inbound - E-Deposito", ["INBOUND E-DEPOSITO"]),
    ("X-Sell by Outbound", "CROSS_SELLING (X-Sell Bale's to REFINANCING)", ["CROSS_SELLING_REFINANCING"]),
    ("X-Sell by Outbound", "cross_selling_28_oktober_2026 (X-SELL Bale's to Cicil Emas)", ["cross_selling_28_oktober_2026"]),
    ("X-Sell by Outbound", "X-Sell Bale's to CICIL_EMAS", ["CROSS_SELLING_CICIL_EMAS"]),
    ("X-Sell by Outbound", "X-Sell Bales to REFINANCING to Cicil Emas", ["CROSS_SELLING"]),
    ("X-Sell by Outbound", "X-Sell Bale's to E-DEPOSITO", ["CROSS SELLING_EDEPOSITO"]),
]

METRICS = ["data_base", "utilized", "connected", "attempted",
           "contacted", "interest", "business_result"]

LABELS = {
    "agent": "AGENT",
    "data_base": "DATA BASE",
    "utilized": "UTILIZED",
    "connected": "CONNECTED",
    "attempted": "ATTEMPTED",
    "contacted": "CONTACTED",
    "interest": "INTEREST",
    "business_result": "BUSINESS RESULT",
    "connected_rate": "CONNECTED RATE",
    "contacted_rate": "CONTACTED RATE",
    "business_result_rate": "BUSINESS RESULT RATE",
    "attempt_ratio": "ATTEMPT RATIO",
}
RATE_COLS = ["connected_rate", "contacted_rate", "business_result_rate"]

# Kategori hasil call (kode 101-704 di report) dan warnanya di grafik
CATEGORIES = [
    ("Tidak Tersambung", range(101, 107), "#C3D2C9"),
    ("Tidak Terkontak", range(201, 206), "#9CC3AF"),
    ("Thinking", range(301, 307), "#6CC59A"),
    ("No Interest", range(401, 409), "#3FA876"),
    ("Not Qualified", range(501, 508), "#2A8A5E"),
    ("Interested", range(601, 607), "#F2B83B"),
    ("Converted", range(701, 705), "#0B6B3A"),
]
CODE_NAMES = {
    101: "Invalid Number", 102: "Number Inactive / Not Registered", 103: "Busy Line",
    104: "No Answer", 105: "Voicemail / Mailbox", 106: "Call Rejected / Declined",
    201: "Wrong Number", 202: "Customer Not Available", 203: "Customer in Meeting / Busy",
    204: "Asked to Call Later", 205: "Hung Up Before Verification",
    301: "Still Considering", 302: "Request Call Back", 303: "Request More Information",
    304: "Need Discussion", 305: "Request Branch / Sales Officer Follow Up",
    306: "Pending Document / Data",
    401: "Reject Upfront", 402: "No Current Need", 403: "Product Benefit Not Relevant",
    404: "Price / Rate / Fee Not Suitable", 405: "Already Using Similar Product",
    406: "Prefer Other Bank / Provider", 407: "Refuse Transaction by Phone",
    408: "Bad Experience / Trust Issue",
    501: "Age Not Eligible", 502: "Income / Financing Criteria Not Eligible",
    503: "Employment / Business Criteria Not Eligible", 504: "Existing Product Restriction",
    505: "Data Mismatch", 506: "Customer Risk / Compliance Restriction",
    507: "Other Eligibility Issue",
    605: "Interested but Needs Product Comparison", 606: "Interested and Requests Next Process",
    701: "Customer Agreed to Proceed", 702: "Appointment Created",
    703: "Application Submitted", 704: "Appointment out of KC",
}
ALL_CODES = [c for _, codes, _ in CATEGORIES for c in codes]


# =====================================================================
# BACA & OLAH FILE
# =====================================================================

def _norm(text):
    return " ".join(str(text).split()).casefold()


def read_raw(file_bytes: bytes) -> pd.DataFrame:
    """Baca sheet pertama tanpa header. File .xls dari sistem ternyata isinya xlsx,
    jadi coba openpyxl dulu, kalau gagal baru xlrd (xls asli)."""
    try:
        return pd.read_excel(io.BytesIO(file_bytes), header=None, engine="openpyxl")
    except Exception:
        return pd.read_excel(io.BytesIO(file_bytes), header=None, engine="xlrd")


def find_code_columns(raw: pd.DataFrame) -> dict:
    """Cari kolom tiap kode (101, 102, ...) dari baris header 7 dan 8."""
    found = {}
    for r in (6, 7):
        for j in range(raw.shape[1]):
            v = raw.iat[r, j]
            if pd.isna(v):
                continue
            try:
                code = int(float(str(v).strip()))
            except ValueError:
                continue
            if code in ALL_CODES and code not in found:
                found[code] = j
    return found


def parse_report(raw: pd.DataFrame) -> pd.DataFrame:
    """Ubah laporan bertingkat jadi tabel datar: campaign, agent, metrik, dan jumlah per kode."""
    idx = {k: column_index_from_string(v) - 1 for k, v in COL.items()}
    code_cols = find_code_columns(raw)
    records = []
    campaign = None
    prev_header = False  # baris sebelumnya adalah baris judul (campaign/supervisor/TL)

    for i in range(START_ROW - 1, len(raw)):
        name = raw.iat[i, idx["agent"]]
        if pd.isna(name):
            prev_header = False
            continue
        name = str(name).strip()

        # Baris "Total xxx": kalau itu total campaign yang sedang dibaca, tutup campaign
        if name.casefold().startswith("total "):
            if campaign and _norm(name[6:]) == _norm(campaign):
                campaign = None
            prev_header = False
            continue

        has_number = pd.notna(pd.to_numeric(raw.iat[i, idx["data_base"]], errors="coerce"))

        if not has_number:
            # Deretan baris judul: campaign -> supervisor -> TL. Yang pertama = campaign.
            if not prev_header:
                campaign = name
            prev_header = True
            continue

        prev_header = False
        if campaign is None:
            continue

        row = {"campaign": campaign, "agent": name}
        for m in METRICS:
            row[m] = pd.to_numeric(raw.iat[i, idx[m]], errors="coerce")
        for code in ALL_CODES:
            j = code_cols.get(code)
            row[f"c{code}"] = pd.to_numeric(raw.iat[i, j], errors="coerce") if j is not None else 0
        records.append(row)

    cols = ["campaign", "agent"] + METRICS + [f"c{c}" for c in ALL_CODES]
    df = pd.DataFrame(records, columns=cols)
    num = METRICS + [f"c{c}" for c in ALL_CODES]
    df[num] = df[num].fillna(0)
    return df


MONTHS_ID = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli",
             "Agustus", "September", "Oktober", "November", "Desember"]


def format_periode(picked) -> str:
    """Ubah pilihan tanggal jadi teks, contoh: '1-12 November 2026'."""
    if isinstance(picked, date):
        picked = (picked,)
    picked = tuple(picked)
    if not picked:
        return ""
    a, b = picked[0], picked[-1]
    if a > b:
        a, b = b, a
    if a == b:
        return f"{a.day} {MONTHS_ID[a.month - 1]} {a.year}"
    if (a.year, a.month) == (b.year, b.month):
        return f"{a.day}-{b.day} {MONTHS_ID[b.month - 1]} {b.year}"
    if a.year == b.year:
        return f"{a.day} {MONTHS_ID[a.month - 1]} - {b.day} {MONTHS_ID[b.month - 1]} {b.year}"
    return (f"{a.day} {MONTHS_ID[a.month - 1]} {a.year} - "
            f"{b.day} {MONTHS_ID[b.month - 1]} {b.year}")


def safe_div(a, b):
    return a / b if b else 0.0


def _div(a, b, nan_on_zero=False):
    if pd.isna(a) or pd.isna(b):
        return float("nan")
    if b == 0:
        return float("nan") if nan_on_zero else 0.0
    return a / b


def add_rates(df: pd.DataFrame, nan_on_zero=False) -> pd.DataFrame:
    df = df.copy()
    z = nan_on_zero
    df["connected_rate"] = [_div(a, b, z) for a, b in zip(df["connected"], df["utilized"])]
    df["contacted_rate"] = [_div(a, b, z) for a, b in zip(df["contacted"], df["utilized"])]
    df["business_result_rate"] = [_div(a, b, z) for a, b in zip(df["business_result"], df["contacted"])]
    df["attempt_ratio"] = [_div(a, b, z) for a, b in zip(df["attempted"], df["utilized"])]
    return df


def program_subset(parsed: pd.DataFrame, campaigns: list):
    """Ambil baris milik campaign dalam satu program. Return (sub, campaign_ketemu, campaign_hilang)."""
    wanted = {_norm(c): c for c in campaigns}
    key = parsed["campaign"].map(_norm)
    sub = parsed[key.isin(wanted)]
    found = sorted({wanted[k] for k in key[key.isin(wanted)].unique()})
    missing = [c for c in campaigns if c not in found]
    return sub, found, missing


def build_program_table(sub: pd.DataFrame):
    """Gabungkan semua campaign dalam satu program, per agent, plus baris TOTAL."""
    agg = sub.groupby("agent", sort=False)[METRICS].sum().reset_index()
    total_row = {"agent": "TOTAL", **agg[METRICS].sum().to_dict()}
    agg = pd.concat([agg, pd.DataFrame([total_row])], ignore_index=True)
    agg[METRICS] = agg[METRICS].astype(int)
    return add_rates(agg)


def build_summary(program_tables: dict, periode: str) -> pd.DataFrame:
    rows = []
    for program, table in program_tables.items():
        t = table.iloc[-1]
        rows.append({"program": program, "periode": periode,
                     **{m: int(t[m]) for m in METRICS}})
    summary = pd.DataFrame(rows)
    if len(summary) > 1:
        total = {"program": "TOTAL", "periode": periode,
                 **{m: int(summary[m].sum()) for m in METRICS}}
        summary = pd.concat([summary, pd.DataFrame([total])], ignore_index=True)
    return add_rates(summary)


def parse_campaign_report(raw: pd.DataFrame) -> pd.DataFrame:
    """Baca Campaign Productivity Report: satu baris per campaign, plus jumlah per kode."""
    idx = {k: column_index_from_string(v) - 1 for k, v in CAMPAIGN_COL.items()}
    code_cols = find_code_columns(raw)
    records = []
    for i in range(CAMPAIGN_START_ROW - 1, len(raw)):
        name = raw.iat[i, idx["campaign"]]
        if pd.isna(name):
            continue
        name = str(name).strip()
        if name.casefold().startswith("total"):
            continue
        if pd.isna(pd.to_numeric(raw.iat[i, idx["data_base"]], errors="coerce")):
            continue
        row = {"campaign": name}
        for m in METRICS:
            row[m] = pd.to_numeric(raw.iat[i, idx[m]], errors="coerce")
        for code in ALL_CODES:
            j = code_cols.get(code)
            row[f"c{code}"] = pd.to_numeric(raw.iat[i, j], errors="coerce") if j is not None else 0
        records.append(row)

    cols = ["campaign"] + METRICS + [f"c{c}" for c in ALL_CODES]
    df = pd.DataFrame(records, columns=cols)
    num = METRICS + [f"c{c}" for c in ALL_CODES]
    df[num] = df[num].fillna(0)
    return df


def build_campaign_table(parsed: pd.DataFrame, periode: str):
    """Susun tabel program (sesuai CAMPAIGN_GROUPS). Return (tabel, sub_per_program, hilang, belum_masuk)."""
    key = parsed["campaign"].map(_norm)
    rows, subs, missing, used = [], {}, [], set()
    last_group = None
    for group, name, campaigns in CAMPAIGN_GROUPS:
        if group and group != last_group:
            rows.append({"program": group, "periode": periode, "kind": "group"})
        last_group = group
        wanted = {_norm(c): c for c in campaigns}
        mask = key.isin(wanted)
        sub = parsed[mask]
        found = set(key[mask])
        used |= found
        missing += [c for k, c in wanted.items() if k not in found]
        rows.append({"program": name, "periode": periode, "kind": "row",
                     **{m: int(sub[m].sum()) for m in METRICS}})
        subs[name] = sub

    df = pd.DataFrame(rows)
    data = df[df["kind"] == "row"]
    total = {"program": "TOTAL", "periode": periode, "kind": "total",
             **{m: int(data[m].sum()) for m in METRICS}}
    df = pd.concat([df, pd.DataFrame([total])], ignore_index=True)
    df = add_rates(df, nan_on_zero=True)
    unmapped = sorted(parsed.loc[~key.isin(used), "campaign"].unique())
    return df, subs, missing, unmapped


def category_data(sub: pd.DataFrame) -> pd.DataFrame:
    rows = [(name, int(sum(sub[f"c{c}"].sum() for c in codes)), color)
            for name, codes, color in CATEGORIES]
    df = pd.DataFrame(rows, columns=["kategori", "jumlah", "warna"])
    total = df["jumlah"].sum()
    df["persen"] = [safe_div(v, total) for v in df["jumlah"]]
    df["label"] = [f"{fmt_int(v)}  ({fmt_pct1(p)})" for v, p in zip(df["jumlah"], df["persen"])]
    return df


def code_data(sub: pd.DataFrame, top_n=10) -> pd.DataFrame:
    rows = []
    for name, codes, color in CATEGORIES:
        for c in codes:
            n = int(sub[f"c{c}"].sum())
            if n > 0:
                rows.append((f"{c} · {CODE_NAMES.get(c, 'Kode ' + str(c))}", name, n))
    df = pd.DataFrame(rows, columns=["kode", "kategori", "jumlah"])
    df = df.sort_values("jumlah", ascending=False).head(top_n).reset_index(drop=True)
    df["label"] = df["jumlah"].map(fmt_int)
    return df


# =====================================================================
# FORMAT ANGKA (format Indonesia: 26.880 | 15,94% | 1,8)
# =====================================================================

def fmt_int(x):
    return f"{int(x):,}".replace(",", ".")


def fmt_pct(x):
    return f"{x * 100:.2f}%".replace(".", ",")


def fmt_pct1(x):
    return f"{x * 100:.1f}%".replace(".", ",")


def fmt_ratio(x):
    return f"{x:.1f}".replace(".", ",")


def fmt_dash(x):
    """Angka bulat; 0 jadi '-' (seperti di Excel)."""
    if pd.isna(x):
        return ""
    return "-" if int(x) == 0 else fmt_int(x)


def fmt_pct_c(x):
    return "-" if pd.isna(x) else fmt_pct1(x)


def fmt_ratio_c(x):
    return "-" if pd.isna(x) else fmt_ratio(x)


# =====================================================================
# TEMA (ganti kode warna di sini kalau mau disesuaikan)
# =====================================================================

PRIMARY = "#0B6B3A"
GREEN = "#11A05A"
SOFT = "#E8F5EE"
ACCENT = "#F2B83B"
INK = "#17301F"
MUTED = "#6B8576"

CSS = f"""
<style>
.stApp {{ background:#F2F7F4; color:{INK};
  font-family:"Segoe UI",Roboto,"Helvetica Neue",Arial,sans-serif; }}
.block-container {{ padding-top:1.4rem; padding-bottom:3rem; max-width:1400px; }}
header[data-testid="stHeader"] {{ background:transparent; }}
footer {{ visibility:hidden; }}
section[data-testid="stSidebar"] {{ background:#FFFFFF; border-right:1px solid #DCEBE2; }}

.brand {{ display:flex; align-items:center; gap:.7rem; margin:.2rem 0 1rem; }}
.brand-mark {{ width:44px; height:44px; border-radius:13px; color:#fff; font-weight:800;
  background:linear-gradient(135deg,{PRIMARY},{GREEN}); display:flex; align-items:center;
  justify-content:center; letter-spacing:.5px; }}
.brand-title {{ font-weight:800; line-height:1.1; color:{PRIMARY}; font-size:1.05rem; }}
.brand-sub {{ font-size:.75rem; color:{MUTED}; }}
.side-label {{ font-size:.72rem; letter-spacing:.08em; font-weight:700; color:{MUTED};
  text-transform:uppercase; margin:1rem 0 .3rem; }}

.hero {{ background:linear-gradient(120deg,{PRIMARY} 0%,#0F8A4B 55%,#17B068 100%);
  border-radius:20px; padding:1.6rem 2rem; color:#fff; margin-bottom:1.2rem;
  position:relative; overflow:hidden; box-shadow:0 10px 28px rgba(11,107,58,.2); }}
.hero:after {{ content:""; position:absolute; right:-70px; top:-80px; width:260px; height:260px;
  border-radius:50%; background:rgba(255,255,255,.08); }}
.hero:before {{ content:""; position:absolute; right:110px; bottom:-100px; width:190px; height:190px;
  border-radius:50%; background:rgba(255,255,255,.06); }}
.hero-title {{ font-size:1.8rem; font-weight:800; color:#fff; line-height:1.2; }}
.hero-sub {{ margin-top:.3rem; opacity:.92; font-size:.95rem; color:#fff; }}
.pill {{ display:inline-block; background:rgba(255,255,255,.18); border-radius:999px;
  padding:.22rem .85rem; font-size:.78rem; margin:.8rem .4rem 0 0; color:#fff; }}

.kpi-grid {{ display:grid; grid-template-columns:repeat(auto-fit,minmax(175px,1fr));
  gap:.9rem; margin-bottom:1.2rem; }}
.kpi {{ background:#fff; border-radius:16px; padding:1rem 1.1rem; border:1px solid #DCEBE2;
  box-shadow:0 2px 10px rgba(23,48,31,.05); position:relative; overflow:hidden; }}
.kpi:before {{ content:""; position:absolute; left:0; top:0; bottom:0; width:5px; background:{GREEN}; }}
.kpi.accent:before {{ background:{ACCENT}; }}
.kpi-label {{ font-size:.7rem; letter-spacing:.07em; color:{MUTED}; font-weight:700; text-transform:uppercase; }}
.kpi-value {{ font-size:1.75rem; font-weight:800; color:{PRIMARY}; line-height:1.2; margin-top:.2rem; }}
.kpi-sub {{ font-size:.78rem; color:{MUTED}; margin-top:.1rem; }}

.sec {{ display:flex; align-items:center; gap:.55rem; font-weight:700; font-size:1.05rem;
  color:{INK}; margin:1.1rem 0 .6rem; }}
.sec:before {{ content:""; width:6px; height:20px; border-radius:3px; background:{GREEN}; }}
.sec-note {{ font-size:.8rem; color:{MUTED}; margin:-.3rem 0 .4rem 1.1rem; }}

.tbl-wrap {{ overflow-x:auto; background:#fff; border:1px solid #DCEBE2; border-radius:16px;
  box-shadow:0 2px 10px rgba(23,48,31,.05); margin-bottom:1rem; }}
table.dash {{ width:100%; border-collapse:collapse; font-size:.86rem; }}
table.dash th {{ background:{PRIMARY}; color:#fff; font-weight:700; font-size:.72rem;
  letter-spacing:.04em; padding:.75rem .8rem; text-align:right; white-space:nowrap; }}
table.dash th:first-child, table.dash td:first-child {{ text-align:left; }}
table.dash td {{ padding:.62rem .8rem; border-bottom:1px solid #E6F0EA; text-align:right;
  color:{INK}; white-space:nowrap; }}
table.dash td:first-child {{ font-weight:600; }}
table.dash tbody tr:nth-child(even) td {{ background:#F8FBF9; }}
table.dash tbody tr:hover td {{ background:{SOFT}; }}
table.dash tr.group td {{ background:#E3F1E8 !important; color:{PRIMARY}; font-weight:800; }}
table.dash td:first-child {{ white-space:normal; min-width:200px; }}
table.dash tr.total td {{ background:#D9EFE2 !important; color:{PRIMARY}; font-weight:800;
  border-top:2px solid {PRIMARY}; border-bottom:none; }}

.welcome {{ background:#fff; border:1px dashed #9CCFB4; border-radius:16px; padding:2rem;
  text-align:center; color:{MUTED}; }}
.welcome b {{ color:{PRIMARY}; }}

section[data-testid="stFileUploaderDropzone"], div[data-testid="stFileUploadDropzone"] {{
  background:{SOFT}; border:2px dashed #7CC9A0; border-radius:14px; padding:1.1rem; }}
section[data-testid="stFileUploaderDropzone"] button, div[data-testid="stFileUploadDropzone"] button {{
  background:{PRIMARY}; border:none; border-radius:10px; }}
section[data-testid="stFileUploaderDropzone"] button *, div[data-testid="stFileUploadDropzone"] button * {{
  color:#fff !important; }}
div[data-testid="stDownloadButton"] button {{ background:{PRIMARY}; color:#fff; border:none;
  border-radius:10px; font-weight:700; width:100%; padding:.6rem 1rem; }}
div[data-testid="stDownloadButton"] button:hover {{ background:{GREEN}; color:#fff; }}
span[data-baseweb="tag"] {{ background-color:{PRIMARY} !important; color:#fff !important; }}
div[data-testid="stVerticalBlockBorderWrapper"] {{ background:#fff; border-radius:16px; border-color:#DCEBE2; }}
</style>
"""


# =====================================================================
# KOMPONEN TAMPILAN
# =====================================================================

def hero(title, subtitle, pills, target=None):
    pill_html = "".join(f'<span class="pill">{html.escape(p)}</span>' for p in pills if p)
    (target or st).markdown(
        f'<div class="hero"><div class="hero-title">{html.escape(title)}</div>'
        f'<div class="hero-sub">{html.escape(subtitle)}</div>{pill_html}</div>',
        unsafe_allow_html=True,
    )


def section(title, note=None):
    st.markdown(f'<div class="sec">{html.escape(title)}</div>', unsafe_allow_html=True)
    if note:
        st.markdown(f'<div class="sec-note">{html.escape(note)}</div>', unsafe_allow_html=True)


def kpi_cards(t):
    items = [
        ("Data Base", fmt_int(t["data_base"]), f'{fmt_int(t["utilized"])} utilized', False),
        ("Connected Rate", fmt_pct(t["connected_rate"]), f'{fmt_int(t["connected"])} connected', False),
        ("Contacted Rate", fmt_pct(t["contacted_rate"]), f'{fmt_int(t["contacted"])} contacted', False),
        ("CH Agreed", fmt_int(t["business_result"]), f'{fmt_int(t["interest"])} interest', True),
        ("Business Result Rate", fmt_pct(t["business_result_rate"]), "CH agreed / contacted", True),
        ("Attempt Ratio", fmt_ratio(t["attempt_ratio"]), f'{fmt_int(t["attempted"])} attempted', False),
    ]
    cards = "".join(
        f'<div class="kpi{" accent" if acc else ""}"><div class="kpi-label">{label}</div>'
        f'<div class="kpi-value">{value}</div><div class="kpi-sub">{sub}</div></div>'
        for label, value, sub, acc in items
    )
    st.markdown(f'<div class="kpi-grid">{cards}</div>', unsafe_allow_html=True)


def html_table(df, first_col, first_label, summary=False):
    """Tabel HTML bergaya dashboard."""
    cols, headers = [first_col], [first_label]
    if summary:
        cols.append("periode")
        headers.append("PERIODE")
    for m in METRICS:
        cols.append(m)
        headers.append("CH AGREED" if (summary and m == "business_result") else LABELS[m])
    for c in RATE_COLS:
        cols.append(c)
        headers.append(LABELS[c])
    if not summary:
        cols.append("attempt_ratio")
        headers.append(LABELS["attempt_ratio"])

    is_total = df[first_col].astype(str).str.upper() == "TOTAL"

    parts = ['<div class="tbl-wrap"><table class="dash"><thead><tr>']
    parts += [f"<th>{html.escape(h)}</th>" for h in headers]
    parts.append("</tr></thead><tbody>")

    for (_, r), tot in zip(df.iterrows(), is_total):
        parts.append('<tr class="total">' if tot else "<tr>")
        for c in cols:
            v = r[c]
            style = ""
            if c in METRICS:
                txt = fmt_int(v)
            elif c in RATE_COLS:
                txt = fmt_pct(v)
            elif c == "attempt_ratio":
                txt = fmt_ratio(v)
            else:
                txt = html.escape(str(v))
            parts.append(f"<td{style}>{txt}</td>")
        parts.append("</tr>")
    parts.append("</tbody></table></div>")
    st.markdown("".join(parts), unsafe_allow_html=True)


def html_campaign_table(df):
    """Tabel program Campaign Production Report (angka 0 tampil '-', rate 1 desimal)."""
    headers = ["PROGRAM", "PERIODE", "DATA BASE", "UTILIZED", "CONNECTED", "ATTEMPTED",
               "CONTACTED", "INTEREST", "CH AGREED", "CONNECTED RATE", "CONTACTED RATE",
               "BUSINESS RESULT RATE", "ATTEMPT RATIO"]
    parts = ['<div class="tbl-wrap"><table class="dash"><thead><tr>']
    parts += [f"<th>{h}</th>" for h in headers]
    parts.append("</tr></thead><tbody>")
    for _, r in df.iterrows():
        kind = r["kind"]
        parts.append(f'<tr class="{kind}">' if kind != "row" else "<tr>")
        parts.append(f"<td>{html.escape(str(r['program']))}</td><td>{html.escape(str(r['periode']))}</td>")
        if kind == "group":
            parts.append("<td></td>" * 11)
        else:
            for m in METRICS:
                parts.append(f"<td>{fmt_dash(r[m])}</td>")
            for c in RATE_COLS:
                parts.append(f"<td>{fmt_pct_c(r[c])}</td>")
            parts.append(f"<td>{fmt_ratio_c(r['attempt_ratio'])}</td>")
        parts.append("</tr>")
    parts.append("</tbody></table></div>")
    st.markdown("".join(parts), unsafe_allow_html=True)


def card():
    try:
        return st.container(border=True)
    except TypeError:
        return st.container()


def show_chart(chart):
    try:
        st.altair_chart(chart, width="stretch")
    except TypeError:
        st.altair_chart(chart, use_container_width=True)


def hbar_chart(df, y, color_field, color_domain, color_range, label_field="label", bar=24):
    """Bar horizontal polos: tanpa sumbu angka, angkanya ditulis di ujung bar."""
    xmax = max(float(df["jumlah"].max()), 1.0) * 1.45
    base = alt.Chart(df).mark_bar(
        size=bar, cornerRadiusTopRight=8, cornerRadiusBottomRight=8
    ).encode(
        y=alt.Y(f"{y}:N", sort=None, title=None,
                axis=alt.Axis(domain=False, ticks=False, labelFontSize=12, labelLimit=260, labelColor=INK)),
        x=alt.X("jumlah:Q", axis=None, scale=alt.Scale(domain=[0, xmax])),
        color=alt.Color(f"{color_field}:N", legend=None,
                        scale=alt.Scale(domain=color_domain, range=color_range)),
        tooltip=[alt.Tooltip(f"{y}:N", title=""), alt.Tooltip("jumlah:Q", title="Jumlah", format=",d")],
    )
    text = base.mark_text(align="left", dx=6, fontSize=12, fontWeight="bold", color=INK).encode(
        text=f"{label_field}:N"
    )
    height = 40 * len(df) + 10
    return (base + text).properties(height=height).configure_view(strokeWidth=0)


# =====================================================================
# EXPORT EXCEL
# =====================================================================

HEADER_FILL = PatternFill("solid", fgColor="1F3A5F")
TOTAL_FILL = PatternFill("solid", fgColor="DCE6F1")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def _write_table(ws, start_row, df, first_col, first_label, summary=False):
    cols = [first_col]
    headers = [first_label]
    if summary:
        cols.append("periode")
        headers.append("PERIODE")
    for m in METRICS:
        cols.append(m)
        headers.append("CH AGREED" if (summary and m == "business_result") else LABELS[m])
    for c in RATE_COLS:
        cols.append(c)
        headers.append(LABELS[c])
    if not summary:
        cols.append("attempt_ratio")
        headers.append(LABELS["attempt_ratio"])

    for j, h in enumerate(headers, start=1):
        cell = ws.cell(row=start_row, column=j, value=h)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER

    for i, (_, r) in enumerate(df.iterrows(), start=start_row + 1):
        is_total = str(r[first_col]).upper() == "TOTAL"
        for j, c in enumerate(cols, start=1):
            val = r[c]
            if c in METRICS:
                val = int(val)
            elif c in RATE_COLS or c == "attempt_ratio":
                val = float(val)
            cell = ws.cell(row=i, column=j, value=val)
            cell.border = BORDER
            if c in METRICS:
                cell.number_format = "#,##0"
            elif c in RATE_COLS:
                cell.number_format = "0.00%"
            elif c == "attempt_ratio":
                cell.number_format = "0.0"
            if is_total:
                cell.font = Font(bold=True)
                cell.fill = TOTAL_FILL
    return start_row + len(df) + 1


def open_original(file_bytes: bytes):
    """Buka file yang diupload sebagai workbook (jadi sheet pertama di hasil download)."""
    try:
        return load_workbook(io.BytesIO(file_bytes), data_only=True)
    except Exception:  # xls asli: salin isinya apa adanya (tanpa format)
        raw = read_raw(file_bytes)
        wb = Workbook()
        ws = wb.active
        ws.title = "Sheet1"
        for row in raw.itertuples(index=False):
            ws.append([None if pd.isna(v) else v for v in row])
        return wb


def save_with_summary(wb, ws) -> bytes:
    """Jadikan SUMMARY sheet yang aktif saat file dibuka, lalu simpan."""
    for sheet in wb.worksheets:
        sheet.sheet_view.tabSelected = False
    wb.active = wb.worksheets.index(ws)
    ws.sheet_view.tabSelected = True
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def build_excel(program_tables: dict, summary: pd.DataFrame, original: bytes) -> bytes:
    wb = open_original(original)
    ws = wb.create_sheet("SUMMARY")
    row = 1
    for program, table in program_tables.items():
        row = _write_table(ws, row, table, "agent", program) + 2
    _write_table(ws, row, summary, "program", "PROGRAM", summary=True)

    ws.column_dimensions["A"].width = 30
    for j in range(2, 15):
        ws.column_dimensions[get_column_letter(j)].width = 17
    ws.sheet_view.showGridLines = False
    return save_with_summary(wb, ws)


def build_campaign_excel(df: pd.DataFrame, original: bytes) -> bytes:
    wb = open_original(original)
    ws = wb.create_sheet("SUMMARY")
    headers = ["PROGRAM", "PERIODE", "DATA BASE", "UTILIZED", "CONNECTED", "ATTEMPTED",
               "CONTACTED", "INTEREST", "CH AGREED", "CONNECTED RATE", "CONTACTED RATE",
               "BUSINESS RESULT RATE", "ATTEMPT RATIO"]
    for j, h in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=j, value=h)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER

    int_fmt = '#,##0;-#,##0;"-"'
    for i, (_, r) in enumerate(df.iterrows(), start=2):
        kind = r["kind"]
        values = [r["program"], r["periode"]]
        if kind == "group":
            values += [None] * 11
        else:
            values += [int(r[m]) for m in METRICS]
            values += [None if pd.isna(r[c]) else float(r[c]) for c in RATE_COLS]
            values += [None if pd.isna(r["attempt_ratio"]) else float(r["attempt_ratio"])]
        for j, v in enumerate(values, start=1):
            cell = ws.cell(row=i, column=j, value=v)
            cell.border = BORDER
            if 3 <= j <= 9:
                cell.number_format = int_fmt
            elif 10 <= j <= 12:
                cell.number_format = "0.0%"
                if v is None and kind != "group":
                    cell.value = "-"
                    cell.alignment = Alignment(horizontal="right")
            elif j == 13:
                cell.number_format = "0.0"
                if v is None and kind != "group":
                    cell.value = "-"
                    cell.alignment = Alignment(horizontal="right")
            if kind == "total":
                cell.font = Font(bold=True)
                cell.fill = TOTAL_FILL
            elif kind == "group":
                cell.font = Font(bold=True, color="0B6B3A")
                cell.fill = PatternFill("solid", fgColor="E3F1E8")

    ws.column_dimensions["A"].width = 52
    ws.column_dimensions["B"].width = 20
    for j in range(3, 14):
        ws.column_dimensions[get_column_letter(j)].width = 16
    ws.sheet_view.showGridLines = False
    return save_with_summary(wb, ws)


# =====================================================================
# HALAMAN STREAMLIT
# =====================================================================

def side_label(text):
    st.sidebar.markdown(f'<div class="side-label">{html.escape(text)}</div>', unsafe_allow_html=True)


def upload_panel(file_key: str, hint: str):
    """Kartu upload di tengah halaman: file di kiri, pilih periode di kanan."""
    with card():
        section("Upload report", hint)
        c1, c2 = st.columns([3, 2])
        with c1:
            uploaded = st.file_uploader("File report (.xls / .xlsx)", type=["xls", "xlsx"], key=file_key)
        with c2:
            periode = periode_picker()
    return uploaded, periode


def periode_picker() -> str:
    today = date.today()
    default_range = (today.replace(day=1), today)
    try:  # Streamlit baru: format tanggal DD/MM/YYYY
        picked = st.date_input(
            "Periode", value=default_range, format="DD/MM/YYYY", key="periode_range",
            help="Pilih tanggal awal dan tanggal akhir.",
        )
    except TypeError:  # Streamlit versi lama tidak punya parameter format
        picked = st.date_input(
            "Periode", value=default_range, key="periode_range",
            help="Pilih tanggal awal dan tanggal akhir.",
        )
    return format_periode(picked)


def page_agent_report():
    hero_slot = st.empty()
    uploaded, periode = upload_panel("agent_file", "Pilih file Agent Production Report dari sistem, lalu tentukan periodenya")

    if uploaded is None:
        hero("Agent Production Report", "Rangkuman performa agent per program", [], hero_slot)
        st.markdown(
            '<div class="welcome"><b>Belum ada file.</b><br>Upload file Agent Production Report '
            'di kotak di atas, nanti dashboard-nya muncul otomatis.</div>',
            unsafe_allow_html=True,
        )
        return

    try:
        parsed = parse_report(read_raw(uploaded.getvalue()))
    except Exception as e:
        st.error(f"File gagal dibaca: {e}")
        return

    if parsed.empty:
        st.error("Tidak ada data agent yang terbaca. Cek lagi format file-nya.")
        return

    with st.sidebar.expander("Opsi lain"):
        apply_default = st.checkbox(
            "Pakai pengecualian agent per program", value=True,
            help="Agent yang tidak ada di tabel manual per program (lihat PROGRAMS di app.py) tidak dihitung.",
        )
        excluded = st.multiselect(
            "Kecualikan agent (semua program)",
            sorted(parsed["agent"].unique()),
        )
    if excluded:
        parsed = parsed[~parsed["agent"].isin(excluded)]

    program_tables, program_subs, notes = {}, {}, {}
    for program, cfg in PROGRAMS.items():
        sub, found, missing = program_subset(parsed, cfg["campaigns"])
        if sub.empty:
            st.warning(f"Program **{program}**: tidak ada campaign yang cocok di file ini.")
            continue
        if missing:
            st.warning(f"Program **{program}**: campaign ini tidak ditemukan di file: {', '.join(missing)}")
        if apply_default and cfg["exclude"]:
            skip = {_norm(a) for a in cfg["exclude"]}
            is_skip = sub["agent"].map(_norm).isin(skip)
            if is_skip.any():
                dropped = sub[is_skip].groupby("agent")["data_base"].sum()
                notes[program] = "Tidak dihitung: " + ", ".join(
                    f"{a} ({fmt_int(n)} data base)" for a, n in dropped.items())
                sub = sub[~is_skip]
        if sub.empty:
            continue
        program_tables[program] = build_program_table(sub)
        program_subs[program] = sub

    if not program_tables:
        return

    summary = build_summary(program_tables, periode or "-")

    side_label("Export")
    st.sidebar.download_button(
        "Download Excel",
        data=build_excel(program_tables, summary, uploaded.getvalue()),
        file_name="Agent_Production_Report_Hasil.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

    # ---------- Header & KPI ----------
    hero(
        "Agent Production Report",
        "Rangkuman performa agent per program",
        [f"Periode: {periode}" if periode else "Periode belum diisi",
         f"{len(program_tables)} program"],
        hero_slot,
    )
    kpi_cards(summary.iloc[-1])

    # ---------- Grafik per kategori ----------
    options = list(program_tables.keys())
    if len(options) > 1:
        options = ["Semua program"] + options
    chart_program = st.selectbox("Program untuk grafik", options) if len(options) > 1 else options[0]
    if chart_program == "Semua program":
        sub = pd.concat(program_subs.values())
    else:
        sub = program_subs[chart_program]

    cats = category_data(sub)
    codes = code_data(sub)
    cat_names = [c[0] for c in CATEGORIES]
    cat_colors = [c[2] for c in CATEGORIES]

    g1, g2 = st.columns(2)
    with g1:
        with card():
            section("Hasil per kategori", "Semua data yang dikerjakan, dibagi per kategori hasil call")
            show_chart(hbar_chart(cats, "kategori", "kategori", cat_names, cat_colors))
    with g2:
        with card():
            section("Kode terbanyak", "10 kode hasil call dengan jumlah terbesar")
            if codes.empty:
                st.info("Belum ada data kode hasil call.")
            else:
                show_chart(hbar_chart(codes, "kode", "kategori", cat_names, cat_colors))

    # ---------- Tabel ----------
    for program, table in program_tables.items():
        section(program, notes.get(program))
        html_table(table, "agent", "AGENT")

    section("Rangkuman program")
    html_table(summary, "program", "PROGRAM", summary=True)


def page_campaign_report():
    hero_slot = st.empty()
    uploaded, periode = upload_panel("campaign_file", "Pilih file Campaign Productivity Report dari sistem, lalu tentukan periodenya")

    if uploaded is None:
        hero("Campaign Production Report", "Rangkuman performa per campaign", [], hero_slot)
        st.markdown(
            '<div class="welcome"><b>Belum ada file.</b><br>Upload file Campaign Productivity Report '
            'di kotak di atas, nanti dashboard-nya muncul otomatis.</div>',
            unsafe_allow_html=True,
        )
        return

    try:
        parsed = parse_campaign_report(read_raw(uploaded.getvalue()))
    except Exception as e:
        st.error(f"File gagal dibaca: {e}")
        return

    if parsed.empty:
        st.error("Tidak ada data campaign yang terbaca. Pastikan ini file Campaign Productivity Report.")
        return

    table, subs, missing, unmapped = build_campaign_table(parsed, periode or "-")
    if missing:
        st.warning("Campaign ini ada di pengelompokan tapi tidak ditemukan di file: " + ", ".join(missing))
    if unmapped:
        st.warning("Campaign ini ada di file tapi belum masuk program mana pun: " + ", ".join(unmapped))

    side_label("Export")
    st.sidebar.download_button(
        "Download Excel",
        data=build_campaign_excel(table, uploaded.getvalue()),
        file_name="Campaign_Production_Report_Hasil.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

    hero(
        "Campaign Production Report",
        "Rangkuman performa per campaign",
        [f"Periode: {periode}" if periode else "Periode belum diisi",
         f"{len(subs)} program"],
        hero_slot,
    )
    kpi_cards(table.iloc[-1])

    options = ["Semua program"] + list(subs.keys())
    chart_program = st.selectbox("Program untuk grafik", options)
    sub = pd.concat(subs.values()) if chart_program == "Semua program" else subs[chart_program]

    cats = category_data(sub)
    codes = code_data(sub)
    cat_names = [c[0] for c in CATEGORIES]
    cat_colors = [c[2] for c in CATEGORIES]

    g1, g2 = st.columns(2)
    with g1:
        with card():
            section("Hasil per kategori", "Semua data yang dikerjakan, dibagi per kategori hasil call")
            show_chart(hbar_chart(cats, "kategori", "kategori", cat_names, cat_colors))
    with g2:
        with card():
            section("Kode terbanyak", "10 kode hasil call dengan jumlah terbesar")
            if codes.empty:
                st.info("Belum ada data kode hasil call.")
            else:
                show_chart(hbar_chart(codes, "kode", "kategori", cat_names, cat_colors))

    section("Rangkuman per program")
    html_campaign_table(table)


def main():
    st.set_page_config(page_title="Production Report", page_icon="📊", layout="wide")
    st.markdown(CSS, unsafe_allow_html=True)
    st.sidebar.markdown(
        '<div class="brand"><div class="brand-mark">BSN</div>'
        '<div><div class="brand-title">Production Report</div>'
        '<div class="brand-sub">Dashboard telesales</div></div></div>',
        unsafe_allow_html=True,
    )
    side_label("Menu")
    page = st.sidebar.selectbox(
        "Menu",
        ["Choose Production Report", "Agent Production Report", "Campaign Production Report"],
        label_visibility="collapsed",
    )
    if page == "Agent Production Report":
        page_agent_report()
    elif page == "Campaign Production Report":
        page_campaign_report()
    else:
        hero("Production Report", "Dashboard performa telesales", [])
        st.markdown(
            '<div class="welcome"><b>Pilih jenis report dulu.</b><br>Klik menu <b>Choose Production Report</b> '
            'di sidebar kiri, lalu pilih Agent Production Report atau Campaign Production Report.</div>',
            unsafe_allow_html=True,
        )


if __name__ == "__main__":
    main()