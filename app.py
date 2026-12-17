"""
Magna Merchandise · BI Dashboard (Star Schema)
Sumber : Data_Warehouse_Magna_DW_Ringkas.xlsx  (Google Sheets -> GitHub Raw -> fallback berkas lokal)
Struktur: Config & Theme | Data Loader & Cleaning | Sidebar Filters |
          KPI & Chart Builders | Tabs Layout
"""
from __future__ import annotations

import io
import re
import warnings
from datetime import datetime, timedelta, timezone
from html import escape as esc
from pathlib import Path

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import requests
import streamlit as st
from plotly.subplots import make_subplots

# ══════════════════════════════════════════════════════════════════════════════
# 1. CONFIG & THEME
# ══════════════════════════════════════════════════════════════════════════════
st.set_page_config(page_title="Magna Merchandise · BI Dashboard", page_icon="📊", layout="wide")

BASE_DIR = Path(__file__).parent
FILE_NAME = "Data_Warehouse_Magna_DW_Ringkas.xlsx"
GITHUB_RAW_URL = f"https://raw.githubusercontent.com/salmaalya210/Dashboard-Magna/main/{FILE_NAME}"
GSHEET_ID = "12x9f7EFXI4CmRifwGzbaIdhKctKtOMLD"
SOURCES = [  # urutan prioritas; semua harus mengembalikan berkas .xlsx utuh (semua sheet)
    ("Google Sheets", "gsheet", f"https://docs.google.com/spreadsheets/d/{GSHEET_ID}/export?format=xlsx"),
    ("Google Drive", "gsheet", f"https://drive.google.com/uc?export=download&id={GSHEET_ID}"),
    ("GitHub Raw", "github", GITHUB_RAW_URL),
]
SOURCE_LABEL = {"gsheet": "Google Sheets (live)", "github": "GitHub Raw", "local": "Berkas lokal (offline)"}
SOURCE_BADGE = {"gsheet": "Live Google Sheets Sync", "github": "GitHub Raw Sync", "local": "Berkas Lokal"}
CACHE_TTL = 120  # detik; perubahan di spreadsheet terbaca maksimal ~2 menit, atau langsung lewat tombol Refresh
APP_VERSION = "2026-12-17.1"  # naikkan nilai ini setiap kode pembersihan berubah agar cache lama tidak terpakai
MAIN_START, MAIN_END = pd.Timestamp("2026-09-01"), pd.Timestamp("2026-12-31")

BULAN = {1: "Jan", 2: "Feb", 3: "Mar", 4: "Apr", 5: "Mei", 6: "Jun",
         7: "Jul", 8: "Agu", 9: "Sep", 10: "Okt", 11: "Nov", 12: "Des"}
HARI = ["Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu", "Minggu"]

# palet
BG, SURFACE, LINE, GRID = "#FAF8F5", "#FFFFFF", "#E6E1D6", "#EFEAE0"
INK, MUTED, SAND = "#1E242B", "#6B665C", "#F4EFE6"
TERRA, SLATE, SAGE, CRIMSON, AMBER = "#C85A32", "#1F363D", "#2D6A4F", "#B42318", "#B54708"
FONT = "Plus Jakarta Sans, Inter, system-ui, sans-serif"
CAT_PALETTE = [TERRA, SLATE, SAGE, "#C9A227", "#7A8B99", "#8C5E3C", "#4F7C82", "#A8A294"]

STATUS_ORDER = ["Selesai", "Proses Produksi", "DP / Pembayaran Awal", "Menunggu Konfirmasi", "Dibatalkan"]
STATUS_COLOR = {"Selesai": SAGE, "Proses Produksi": SLATE, "DP / Pembayaran Awal": TERRA,
                "Menunggu Konfirmasi": "#8D8575", "Dibatalkan": CRIMSON, "Status Lain": "#B9B2A3"}
STATUS_ID_FALLBACK = {1: "DP / Pembayaran Awal", 4: "Selesai", 5: "Dibatalkan"}
MODE_VALID, MODE_ALL = "Valid saja (tanpa batal)", "Semua pesanan"

LBL_KOTA_NA, LBL_KOTA_DD = "Kota Belum Tercatat", "Perlu Verifikasi (Double Decker)"
LBL_PEL_NA, LBL_PROD_NA, LBL_SEG_NA, LBL_KAT_NA = ("Pelanggan Tidak Terdata", "Produk Tidak Terdata",
                                                   "Belum Tersegmentasi", "Lainnya")

CSS = f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');
.stApp {{ background:{BG}; color:{INK}; font-family:{FONT}; }}
.block-container {{ padding-top:2.2rem; max-width:1280px; }}
header[data-testid="stHeader"] {{ background:transparent; }}
section[data-testid="stSidebar"] {{ background:{SAND}; border-right:1px solid {LINE}; }}
.side-h {{ font-size:11px; font-weight:700; letter-spacing:.09em; text-transform:uppercase; color:{MUTED}; margin:18px 0 4px; }}
.hero {{ border-bottom:1px solid {LINE}; padding:4px 0 20px; margin-bottom:18px; }}
.eyebrow {{ font-size:12px; font-weight:700; letter-spacing:.14em; color:{TERRA}; }}
.hero-title {{ font-size:34px; font-weight:800; line-height:1.15; letter-spacing:-.02em; margin:6px 0 6px; color:{INK}; }}
.hero-sub {{ color:{MUTED}; font-size:14px; margin:0 0 12px; max-width:720px; }}
.badge {{ display:inline-block; font-size:12px; font-weight:600; color:{SLATE}; background:{SURFACE};
          border:1px solid {LINE}; border-radius:999px; padding:4px 12px; margin-right:6px; }}
.kpi-grid {{ display:grid; gap:12px; margin:6px 0 22px; }}
.kpi-grid.cols5 {{ grid-template-columns:repeat(5,1fr); }}
.kpi-grid.cols3 {{ grid-template-columns:repeat(3,1fr); }}
@media (max-width:1100px) {{ .kpi-grid.cols5 {{ grid-template-columns:repeat(2,1fr); }} }}
@media (max-width:700px) {{ .kpi-grid.cols5, .kpi-grid.cols3 {{ grid-template-columns:1fr; }} }}
.kpi {{ background:{SURFACE}; border:1px solid {LINE}; border-top:3px solid var(--accent); border-radius:6px; padding:14px 16px; }}
.kpi-label {{ font-size:11px; font-weight:700; letter-spacing:.08em; text-transform:uppercase; color:{MUTED}; }}
.kpi-value {{ font-size:clamp(18px,1.7vw,25px); font-weight:800; margin:6px 0 4px; color:{INK};
              font-variant-numeric:tabular-nums; overflow-wrap:anywhere; }}
.kpi-sub {{ font-size:12px; color:{MUTED}; font-variant-numeric:tabular-nums; }}
.callout {{ background:{SAND}; border-left:4px solid {TERRA}; border-radius:4px; padding:12px 18px; margin:6px 0 20px; }}
.callout-title {{ font-size:11px; font-weight:700; letter-spacing:.09em; text-transform:uppercase; color:{TERRA}; margin-bottom:4px; }}
.callout ul {{ margin:0; padding-left:18px; }}
.callout li {{ font-size:14px; line-height:1.55; color:{INK}; margin:2px 0; }}
.sec {{ font-size:16px; font-weight:700; color:{INK}; margin:22px 0 2px; letter-spacing:-.01em; }}
.sec-sub {{ font-size:13px; color:{MUTED}; margin:0 0 8px; }}
.stTabs [data-baseweb="tab-list"] {{ gap:6px; border-bottom:1px solid {LINE}; }}
.stTabs [data-baseweb="tab"] {{ font-weight:600; padding:8px 14px; }}
.stTabs [aria-selected="true"] {{ color:{TERRA}; }}
.stTabs [data-baseweb="tab-highlight"] {{ background-color:{TERRA}; }}
</style>
"""


def theme(fig, h: int = 360):
    """Gaya Plotly seragam: transparan, font & palet konsisten, separator Indonesia."""
    fig.update_layout(
        template="plotly_white", paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family=FONT, color=INK, size=12), height=h, separators=",.",
        margin=dict(l=8, r=8, t=56, b=8),
        title=dict(font=dict(size=14, color=INK), x=0, xanchor="left"),
        legend=dict(orientation="h", yanchor="bottom", y=1.04, xanchor="right", x=1, title_text="",
                    font=dict(size=11)),
        hoverlabel=dict(bgcolor="white", bordercolor=LINE, font=dict(family=FONT, color=INK, size=12)),
    )
    fig.update_xaxes(gridcolor=GRID, linecolor=LINE, zeroline=False, title_text=None)
    fig.update_yaxes(gridcolor=GRID, linecolor=LINE, zeroline=False, title_text=None)
    return fig


# ══════════════════════════════════════════════════════════════════════════════
# 2. DATA LOADER & CLEANING
# ══════════════════════════════════════════════════════════════════════════════
SHEET_ALIASES = {"fakta": ["tabelfakta"], "produk": ["dimensiproduk"], "pelanggan": ["dimensipelanggan"],
                 "status": ["dimensistatus"], "waktu": ["dimensiwaktu"], "load": ["loadpenjualan"]}
NULL_TOKENS = {"", "nan", "none", "null", "-", "n/a", "na"}


def _nk(s) -> str:
    return re.sub(r"[^a-z0-9]", "", str(s).lower())


def _ncol(c) -> str:
    return re.sub(r"[\s\-]+", "_", str(c).strip().lower()).strip("_")


def clean_text(s: pd.Series) -> pd.Series:
    def _c(v):
        if pd.isna(v):
            return np.nan
        v = re.sub(r"\s+", " ", str(v)).strip()
        return np.nan if v.lower() in NULL_TOKENS else v
    return s.map(_c).astype(object)


def to_key(s: pd.Series) -> pd.Series:
    """Samakan tipe kunci join (123, 123.0, '123' -> '123')."""
    def _k(v):
        if pd.isna(v):
            return np.nan
        if isinstance(v, (int, np.integer)):
            return str(int(v))
        if isinstance(v, (float, np.floating)):
            return str(int(v)) if float(v).is_integer() else str(v)
        v = str(v).strip()
        if v.lower() in NULL_TOKENS:
            return np.nan
        try:
            fv = float(v)
            return str(int(fv)) if fv.is_integer() else v
        except ValueError:
            return v
    return s.map(_k).astype(object)


def parse_idr(v) -> float:
    """'2.850.114' / 'Rp 1.234,50' / '1,234' / 1234.5 -> float murni."""
    if v is None or (not isinstance(v, str) and pd.isna(v)):
        return np.nan
    if isinstance(v, (int, float, np.number)):
        return float(v)
    s = re.sub(r"[^\d,.\-]", "", str(v))
    if not s or s in {"-", ".", ","}:
        return np.nan
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".") if s.rfind(",") > s.rfind(".") else s.replace(",", "")
    elif "." in s:
        if re.fullmatch(r"-?\d{1,3}(\.\d{3})+", s):
            s = s.replace(".", "")
    elif "," in s:
        s = s.replace(",", "") if re.fullmatch(r"-?\d{1,3}(,\d{3})+", s) else s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return np.nan


# ---- utilitas tanggal ---------------------------------------------------------
def in_range(ts) -> bool:
    return pd.notna(ts) and MAIN_START <= ts <= MAIN_END


def swap_dm(ts):
    """Tukar hari <-> bulan (koreksi salah parsing dd/mm vs mm/dd)."""
    if pd.isna(ts):
        return pd.NaT
    try:
        return pd.Timestamp(year=ts.year, month=ts.day, day=ts.month)
    except ValueError:
        return pd.NaT


def parse_wid(wid):
    if pd.isna(wid):
        return pd.NaT
    return pd.to_datetime(str(wid), format="%Y%m%d", errors="coerce")


def date_candidates(v) -> list:
    """Kandidat tanggal dari satu nilai (datetime / string dd/mm atau mm/dd / angka yyyymmdd)."""
    if v is None or (not isinstance(v, str) and pd.isna(v)):
        return []
    if isinstance(v, (pd.Timestamp, datetime)):
        return [pd.Timestamp(v).normalize()]
    if isinstance(v, (int, float, np.number)):
        n = int(v)
        t = pd.to_datetime(str(n), format="%Y%m%d", errors="coerce") if 19000101 < n < 21001231 else pd.NaT
        return [t] if pd.notna(t) else []
    out = []
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        for dayfirst in (True, False):
            t = pd.to_datetime(str(v).strip(), dayfirst=dayfirst, errors="coerce")
            if pd.notna(t) and t.normalize() not in out:
                out.append(t.normalize())
    return out


def fix_date(orig, lp_cands):
    """Kembalikan (tanggal_final, metode). Target: rentang Sep–Des 2026."""
    if in_range(orig):
        return orig, "sesuai"
    for c in lp_cands:
        if in_range(c):
            return c, "lp"
    for c in lp_cands:
        s = swap_dm(c)
        if in_range(s):
            return s, "lp"
    s = swap_dm(orig)
    if in_range(s):
        return s, "tukar"
    return orig, "gagal"


# ---- label ----------------------------------------------------------------------
def norm_status(label, sid) -> str:
    t = str(label).lower() if pd.notna(label) else ""
    if t:
        if re.search(r"batal|cancel", t):
            return "Dibatalkan"
        if "selesai" in t or "lunas" in t:
            return "Selesai"
        if re.search(r"proses|produksi|finish", t):
            return "Proses Produksi"
        if re.search(r"\bdp\b|awal", t):
            return "DP / Pembayaran Awal"
        if re.search(r"menunggu|konfirmasi", t):
            return "Menunggu Konfirmasi"
        return str(label).strip()
    return STATUS_ID_FALLBACK.get(sid, "Status Lain")


def norm_kota(v) -> str:
    if pd.isna(v) or str(v).strip().lower() in NULL_TOKENS | {"tidak diketahui"}:
        return LBL_KOTA_NA
    if "double decker" in str(v).lower():
        return LBL_KOTA_DD
    return re.sub(r"\s+", " ", str(v)).strip()


def to_flag(v):
    if pd.isna(v):
        return np.nan
    if isinstance(v, str):
        t = v.strip().lower()
        return 1.0 if t in {"1", "true", "ya", "yes", "valid"} else 0.0 if t in {"0", "false", "tidak", "no"} else np.nan
    return 1.0 if bool(v) else 0.0


# ---- loader ---------------------------------------------------------------------
def _download_xlsx(url: str) -> dict:
    r = requests.get(url, timeout=25, headers={"User-Agent": "Mozilla/5.0"})
    r.raise_for_status()
    if r.content[:2] != b"PK":  # xlsx = zip; halaman login/HTML Google berarti akses ditolak
        raise ValueError("respons bukan berkas Excel (cek akses berbagi: 'Siapa saja yang memiliki link' → Pelihat)")
    return pd.read_excel(io.BytesIO(r.content), sheet_name=None, engine="openpyxl")


def fetch_workbook():
    errs = []
    for label, src, url in SOURCES:
        try:
            raw = _download_xlsx(url)
            return raw, src, (f"{errs[0]}; memakai {label}." if errs else None)
        except Exception as e:  # noqa: BLE001
            errs.append(f"{label} gagal ({str(e)[:90]})")
    local = BASE_DIR / FILE_NAME
    if not local.exists():
        cands = [p for p in BASE_DIR.glob("*.xlsx") if not p.name.startswith("~$")]
        local = next((p for p in cands if "magna" in p.name.lower()), cands[0] if cands else None)
    if local is None:
        raise FileNotFoundError("Semua sumber online gagal dan berkas lokal tidak ditemukan: " + " | ".join(errs))
    return pd.read_excel(local, sheet_name=None, engine="openpyxl"), "local", \
        f"Sumber online tidak dapat diakses ({errs[0]}); memakai berkas lokal {local.name}."


def pick_sheets(raw: dict) -> dict:
    names = {_nk(k): k for k in raw}
    out = {}
    for role, aliases in SHEET_ALIASES.items():
        hit = next((names[a] for a in aliases if a in names), None) or \
            next((o for nk, o in names.items() if any(a in nk for a in aliases)), None)
        if hit is not None:
            d = raw[hit].copy()
            d.columns = [_ncol(c) for c in d.columns]
            out[role] = d
    if "fakta" not in out:
        raise ValueError(f"Sheet Tabel_Fakta tidak ditemukan. Sheet tersedia: {list(raw)}")
    return out


def prep_dim(d, key: str, cols: list[str]) -> pd.DataFrame:
    if d is None:
        return pd.DataFrame({c: pd.Series(dtype=object) for c in [key] + cols})
    d = d.copy()
    for c in [key] + cols:
        if c not in d.columns:
            d[c] = np.nan
    d[key] = to_key(d[key])
    return d[[key] + cols].dropna(subset=[key]).drop_duplicates(key)


def transform(sh: dict, source: str, note: str | None) -> dict:
    rpt: dict = {}
    f = sh["fakta"].dropna(how="all").reset_index(drop=True)
    for c in ["pesanan_id", "produk_id", "pelanggan_id", "waktu_id", "status_id", "qty", "harga_satuan",
              "total_harga", "jumlah_pesanan", "jumlah_pesanan_valid"]:
        if c not in f.columns:
            f[c] = np.nan
    rpt["rows_fakta"] = len(f)
    for k in ["produk_id", "pelanggan_id", "waktu_id", "status_id"]:
        f[k] = to_key(f[k])
    f["pesanan_id"] = to_key(f["pesanan_id"])
    f["pesanan_id"] = [p if pd.notna(p) else f"TANPA-ID-{i}" for i, p in zip(f.index, f["pesanan_id"])]
    f["status_num"] = pd.to_numeric(f["status_id"], errors="coerce")

    # ── angka: normalisasi string bertitik ribuan
    raw_total = f["total_harga"].copy()
    for c in ["qty", "harga_satuan", "total_harga"]:
        f[c] = f[c].map(parse_idr)
    f["total_bertitik"] = raw_total.map(lambda v: isinstance(v, str) and "." in v) & f["total_harga"].notna()
    rpt["total_bertitik"] = int(f["total_bertitik"].sum())
    f["jumlah_pesanan"] = pd.to_numeric(f["jumlah_pesanan"], errors="coerce").fillna(1.0)
    f["jumlah_pesanan_valid"] = pd.to_numeric(f["jumlah_pesanan_valid"], errors="coerce")

    # ── dimensi
    dprod = prep_dim(sh.get("produk"), "produk_id", ["nama_produk", "kategori_produk", "harga_satuan"])
    dprod["harga_satuan"] = dprod["harga_satuan"].map(parse_idr)
    dprod = dprod.rename(columns={"harga_satuan": "harga_master"})
    dpel = sh.get("pelanggan")
    dpel = prep_dim(dpel, "pelanggan_id", ["nama_pelanggan", "kota", "segmen"])
    dst = sh.get("status")
    if dst is not None and "status_pesanan" not in dst.columns:
        alt = next((c for c in ["nama_status", "status"] if c in dst.columns), None)
        if alt:
            dst = dst.rename(columns={alt: "status_pesanan"})
    dst = prep_dim(dst, "status_id", ["status_pesanan", "is_valid"]).rename(columns={"is_valid": "is_valid_dim"})
    dw = prep_dim(sh.get("waktu"), "waktu_id", ["tanggal", "hari", "bulan", "nama_bulan", "kuartal", "tahun"])
    dw["tanggal"] = pd.to_datetime(dw["tanggal"].map(lambda v: (date_candidates(v) or [pd.NaT])[0]))

    # ── koreksi tanggal: dimensi_waktu (asli) -> koreksi via Load_Penjualan / tukar dd-mm
    date_by_wid = dict(zip(dw["waktu_id"], dw["tanggal"]))
    lp_map, lp_info = {}, "Load_Penjualan tidak tersedia"
    lp = sh.get("load")
    if lp is not None:
        id_col = next((c for c in ["id_pesanan", "pesanan_id", "no_pesanan", "kode_pesanan", "order_id"]
                       if c in lp.columns), None)
        dt_col = next((c for c in lp.columns if re.search(r"tanggal|tgl|date", c)), None)
        if id_col and dt_col:
            tmp = lp[[id_col, dt_col]].copy()
            tmp[id_col] = to_key(tmp[id_col])
            tmp = tmp.dropna(subset=[id_col, dt_col]).drop_duplicates(id_col)
            lp_map = dict(zip(tmp[id_col], tmp[dt_col]))
            lp_info = f"Load_Penjualan: {len(lp_map)} pesanan referensi (kolom {id_col}, {dt_col})"
        else:
            lp_info = "Load_Penjualan ada, tetapi kolom id/tanggal tidak terdeteksi"

    origs, fixed, how = [], [], []
    for pid, wid in zip(f["pesanan_id"], f["waktu_id"]):
        o = date_by_wid.get(wid, pd.NaT)
        if pd.isna(o):
            o = parse_wid(wid)
        fx, h = fix_date(o, date_candidates(lp_map.get(pid)))
        origs.append(o)
        fixed.append(fx)
        how.append(h)
    origs = pd.Series(pd.to_datetime(origs), index=f.index)
    f["tanggal"] = pd.Series(pd.to_datetime(fixed), index=f.index)
    f["koreksi_tanggal"] = how
    rpt.update(tgl_januari=int((origs.dt.month == 1).sum()), tgl_sesuai=how.count("sesuai"),
               tgl_lp=how.count("lp"), tgl_tukar=how.count("tukar"), tgl_gagal=how.count("gagal"),
               lp_info=lp_info)

    # relink ke dimensi_waktu memakai waktu_id hasil koreksi
    f["waktu_id_asli"] = f["waktu_id"]
    f["waktu_id"] = f["tanggal"].dt.strftime("%Y%m%d").where(f["tanggal"].notna(), np.nan).astype(object)
    f = f.merge(dw.drop(columns=["tanggal", "bulan", "tahun"]).rename(
        columns={"hari": "hari_dim", "nama_bulan": "nama_bulan_dim", "kuartal": "kuartal_dim"}),
        on="waktu_id", how="left")
    rpt["relink_ok"] = int((f["hari_dim"].notna() | f["nama_bulan_dim"].notna() | f["kuartal_dim"].notna()).sum())
    hari_der = f["tanggal"].dt.dayofweek.map(lambda i: HARI[int(i)] if pd.notna(i) else np.nan)
    f["hari"] = f["hari_dim"].where(f["hari_dim"].notna(), hari_der)
    f["nama_bulan"] = f["nama_bulan_dim"].where(
        f["nama_bulan_dim"].notna(), f["tanggal"].dt.month.map(lambda m: BULAN.get(m, np.nan) if pd.notna(m) else np.nan))
    f["kuartal"] = f["kuartal_dim"].where(
        f["kuartal_dim"].notna(), f["tanggal"].dt.quarter.map(lambda q: f"Q{int(q)}" if pd.notna(q) else np.nan))
    f = f.drop(columns=["hari_dim", "nama_bulan_dim", "kuartal_dim"])
    yr, mo = f["tanggal"].dt.year, f["tanggal"].dt.month
    ok = f["tanggal"].notna()
    f["periode"] = [f"{BULAN[int(m)]} {int(y)}" if o else "Tanggal Tidak Valid" for y, m, o in zip(yr, mo, ok)]
    f["periode_sort"] = (yr * 100 + mo).where(ok, 999999).astype(int)

    # ── star schema join
    f = (f.merge(dprod, on="produk_id", how="left").merge(dpel, on="pelanggan_id", how="left")
          .merge(dst, on="status_id", how="left"))
    rpt["join_produk_gagal"] = int(f["nama_produk"].isna().sum())
    rpt["join_pelanggan_gagal"] = int(f["nama_pelanggan"].isna().sum())
    rpt["join_status_gagal"] = int(f["status_pesanan"].isna().sum())

    f["nama_produk"] = clean_text(f["nama_produk"]).fillna(LBL_PROD_NA)
    f["kategori_produk"] = clean_text(f["kategori_produk"]).fillna(LBL_KAT_NA)
    f["nama_pelanggan"] = clean_text(f["nama_pelanggan"]).fillna(LBL_PEL_NA)
    f["segmen"] = clean_text(f["segmen"]).fillna(LBL_SEG_NA)
    f["kota_label"] = f["kota"].map(norm_kota)
    f["status_label"] = [norm_status(l, s) for l, s in zip(clean_text(f["status_pesanan"]), f["status_num"])]

    # ── total_harga fallback & flag
    f["harga_satuan"] = f["harga_satuan"].fillna(f["harga_master"])
    calc = f["qty"] * f["harga_satuan"]
    f["total_fallback"] = f["total_harga"].isna() & calc.notna()
    f["total_harga"] = f["total_harga"].fillna(calc)
    rpt["total_fallback"] = int(f["total_fallback"].sum())
    rpt["total_nol"] = int(f["total_harga"].isna().sum())
    f["total_harga"] = f["total_harga"].fillna(0.0)
    f["qty"] = f["qty"].fillna(0.0)

    # ── aturan valid vs batal
    f["is_cancel"] = ((f["status_num"] == 5) | (f["status_label"] == "Dibatalkan")).astype(bool)
    dimv = f["is_valid_dim"].map(to_flag)
    jpv = f["jumlah_pesanan_valid"]
    valid = np.where(jpv.notna(), jpv.eq(1), np.where(dimv.notna(), dimv.eq(1), ~f["is_cancel"]))
    f["is_valid"] = (valid.astype(bool)) & ~f["is_cancel"]

    wib = timezone(timedelta(hours=7))
    return {"df": f, "report": rpt, "source": source, "note": note,
            "loaded_at": datetime.now(wib).strftime("%d %b %Y, %H:%M WIB")}


@st.cache_data(ttl=CACHE_TTL, show_spinner="Menyinkronkan data…")
def load_dataset(app_version: str) -> dict:
    raw, source, note = fetch_workbook()
    return transform(pick_sheets(raw), source, note)


# ══════════════════════════════════════════════════════════════════════════════
# 3. SIDEBAR FILTERS
# ══════════════════════════════════════════════════════════════════════════════
def side_heading(txt: str):
    st.sidebar.markdown(f'<div class="side-h">{esc(txt)}</div>', unsafe_allow_html=True)


def sidebar_filters(df: pd.DataFrame, data: dict):
    st.sidebar.markdown('<div class="eyebrow">FILTER</div>', unsafe_allow_html=True)
    per = df[["periode", "periode_sort"]].drop_duplicates().sort_values("periode_sort")["periode"].tolist()
    kat = sorted(df["kategori_produk"].unique())
    stt = [s for s in STATUS_ORDER if s in set(df["status_label"])] + \
        sorted(s for s in df["status_label"].unique() if s not in STATUS_ORDER)

    side_heading("Periode")
    sp_sel = st.sidebar.selectbox("Periode", ["Semua Periode"] + per, label_visibility="collapsed")
    sp = per if sp_sel == "Semua Periode" else [sp_sel]

    side_heading("Mode Perhitungan")
    mode = st.sidebar.radio("Mode Perhitungan", [MODE_VALID, MODE_ALL], label_visibility="collapsed")
    st.sidebar.caption("Mode memengaruhi pendapatan, tren, produk, dan pelanggan. "
                       "Lost revenue selalu dihitung dari pesanan dibatalkan.")

    with st.sidebar.expander("Filter Kategori & Status"):
        sk = st.multiselect("Kategori Produk", kat, default=kat)
        ss = st.multiselect("Status Pesanan", stt, default=stt)

    side_heading("Sinkronisasi Data")
    if st.sidebar.button("Refresh Data", width="stretch"):
        st.cache_data.clear()
        st.rerun()
    src = SOURCE_LABEL.get(data["source"], data["source"])
    st.sidebar.caption(f"Sumber: {src}  \nDimuat: {data['loaded_at']}  \nCache otomatis: {CACHE_TTL // 60} menit")
    if data["note"]:
        st.sidebar.warning(data["note"])

    d = df[df["periode"].isin(sp) & df["kategori_produk"].isin(sk) & df["status_label"].isin(ss)]
    return d, mode == MODE_VALID


# ══════════════════════════════════════════════════════════════════════════════
# 4. KPI & CHART BUILDERS
# ══════════════════════════════════════════════════════════════════════════════
def fmt_num(x) -> str:
    return f"{x:,.0f}".replace(",", ".") if pd.notna(x) else "-"


def fmt_rp(x) -> str:
    return f"Rp {fmt_num(x)}"


def fmt_pct(x) -> str:
    return f"{x:.1f}%".replace(".", ",")


def shorten(text: str, limit: int = 32) -> str:
    s = str(text)
    return s if len(s) <= limit else s[:limit - 2].rstrip() + "…"


def section(title: str, sub: str | None = None):
    st.markdown(f'<div class="sec">{esc(title)}</div>' + (f'<div class="sec-sub">{esc(sub)}</div>' if sub else ""),
                unsafe_allow_html=True)


def kpi_strip(items: list[tuple], cols: int = 5):
    cells = "".join(
        f'<div class="kpi" style="--accent:{a}"><div class="kpi-label">{esc(l)}</div>'
        f'<div class="kpi-value">{esc(v)}</div><div class="kpi-sub">{esc(s)}</div></div>'
        for l, v, s, a in items)
    st.markdown(f'<div class="kpi-grid cols{cols}">{cells}</div>', unsafe_allow_html=True)


def callout(points: list[str], title: str = "Temuan Utama"):
    if not points:
        return
    lis = "".join(f"<li>{p}</li>" for p in points)  # p sudah di-escape oleh pemanggil
    st.markdown(f'<div class="callout"><div class="callout-title">{esc(title)}</div><ul>{lis}</ul></div>',
                unsafe_allow_html=True)


def b(x) -> str:
    return f"<b>{esc(str(x))}</b>"


def show(fig, key: str):
    st.plotly_chart(fig, width="stretch", key=key, config={"displayModeBar": False})


def cat_colors(df: pd.DataFrame) -> dict:
    order = df.groupby("kategori_produk")["total_harga"].sum().sort_values(ascending=False).index
    return {c: CAT_PALETTE[i % len(CAT_PALETTE)] for i, c in enumerate(order)}


def compute_kpis(d: pd.DataFrame, view: pd.DataFrame) -> dict:
    rev, orders = view["total_harga"].sum(), view["jumlah_pesanan"].sum()
    total = d["jumlah_pesanan"].sum()
    valid = d.loc[d["is_valid"], "jumlah_pesanan"].sum()
    cancel_orders = d.loc[d["is_cancel"], "jumlah_pesanan"].sum()
    return dict(rev=rev, orders=orders, total=total, valid=valid, cancel_orders=cancel_orders,
                qty=view["qty"].sum(), aov=rev / orders if orders else 0.0,
                success=valid / total * 100 if total else 0.0,
                lost=d.loc[d["is_cancel"], "total_harga"].sum())


def chart_trend(view: pd.DataFrame):
    m = (view.groupby(["periode_sort", "periode"]).agg(rev=("total_harga", "sum"), orders=("jumlah_pesanan", "sum"))
         .reset_index().sort_values("periode_sort"))
    fig = make_subplots(specs=[[{"secondary_y": True}]])
    fig.add_trace(go.Bar(x=m["periode"], y=m["rev"], name="Pendapatan", marker_color=TERRA,
                         hovertemplate="%{x}<br>Pendapatan: Rp %{y:,.0f}<extra></extra>"), secondary_y=False)
    fig.add_trace(go.Scatter(x=m["periode"], y=m["orders"], name="Jumlah pesanan", mode="lines+markers",
                             line=dict(color=SLATE, width=2.5), marker=dict(size=7),
                             hovertemplate="%{x}<br>Pesanan: %{y:,.0f}<extra></extra>"), secondary_y=True)
    theme(fig, 380)
    fig.update_layout(title_text="Pendapatan & Volume Pesanan per Bulan")
    fig.update_xaxes(categoryorder="array", categoryarray=m["periode"].tolist())
    fig.update_yaxes(tickformat=",.0f", tickprefix="Rp ", secondary_y=False)
    fig.update_yaxes(tickformat=",.0f", showgrid=False, secondary_y=True)
    return
