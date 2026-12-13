"""
Magna Merchandise · BI Dashboard (Star Schema)
Sumber : Data_Warehouse_Magna_DW_Ringkas.xlsx  (GitHub Raw -> fallback berkas lokal)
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
APP_VERSION = "2026-12-13.1"  # naikkan nilai ini setiap kode pembersihan berubah agar cache lama tidak terpakai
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


@st.cache_data(ttl=CACHE_TTL, show_spinner="Menyinkronkan data warehouse…")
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
    sp = st.sidebar.multiselect("Periode", per, default=per, label_visibility="collapsed")
    side_heading("Kategori Produk")
    sk = st.sidebar.multiselect("Kategori Produk", kat, default=kat, label_visibility="collapsed")
    side_heading("Status Pesanan")
    ss = st.sidebar.multiselect("Status Pesanan", stt, default=stt, label_visibility="collapsed")
    side_heading("Mode Perhitungan")
    mode = st.sidebar.radio("Mode Perhitungan", [MODE_VALID, MODE_ALL], label_visibility="collapsed")
    st.sidebar.caption("Mode memengaruhi pendapatan, tren, produk, dan pelanggan. "
                       "Lost revenue selalu dihitung dari pesanan dibatalkan.")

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
    return fig


def chart_category_donut(view: pd.DataFrame, cmap: dict):
    k = view.groupby("kategori_produk")["total_harga"].sum().reset_index()
    fig = px.pie(k, names="kategori_produk", values="total_harga", hole=0.58, color="kategori_produk",
                 color_discrete_map=cmap, title="Komposisi Pendapatan per Kategori")
    fig.update_traces(textinfo="percent", sort=True, marker=dict(line=dict(color="white", width=2)),
                      hovertemplate="%{label}<br>Rp %{value:,.0f} (%{percent})<extra></extra>")
    theme(fig, 380)
    fig.update_layout(legend=dict(orientation="v", x=1.0, y=0.5, xanchor="left", yanchor="middle"))
    return fig


def chart_status(d: pd.DataFrame):
    s = d.groupby("status_label")["jumlah_pesanan"].sum().reset_index()
    order = [x for x in STATUS_ORDER if x in set(s["status_label"])] + \
        [x for x in s["status_label"] if x not in STATUS_ORDER]
    s["status_label"] = pd.Categorical(s["status_label"], categories=order, ordered=True)
    s = s.sort_values("status_label", ascending=False)
    fig = px.bar(s, x="jumlah_pesanan", y="status_label", orientation="h", color="status_label",
                 color_discrete_map=STATUS_COLOR, title="Distribusi Status Pesanan")
    fig.update_traces(hovertemplate="%{y}<br>%{x:,.0f} pesanan<extra></extra>")
    theme(fig, 320).update_layout(showlegend=False)
    fig.update_xaxes(tickformat=",.0f")
    return fig


def hbar(df: pd.DataFrame, x: str, y: str, title: str, color: str, money: bool, unit: str = "", h: int = 400):
    t = df.sort_values(x)
    fig = px.bar(t, x=x, y=y, orientation="h", title=title)
    fig.update_traces(marker_color=color,
                      hovertemplate=("%{y}<br>Rp %{x:,.0f}" if money else f"%{{y}}<br>%{{x:,.0f}} {unit}") + "<extra></extra>")
    theme(fig, h)
    fig.update_xaxes(tickformat=",.0f", tickprefix="Rp " if money else "")
    return fig


def rp_df(d: pd.DataFrame, cols: list[str]) -> pd.DataFrame:
    d = d.copy()
    for c in cols:
        d[c] = d[c].map(fmt_rp)
    return d


# ══════════════════════════════════════════════════════════════════════════════
# 5. TABS LAYOUT
# ══════════════════════════════════════════════════════════════════════════════
def tab_executive(d, view, valid_only):
    k = compute_kpis(d, view)
    lbl = "Valid" if valid_only else "(Semua Pesanan)"
    kpi_strip([
        (f"Total Pendapatan {lbl}", fmt_rp(k["rev"]), "dari transaksi pada filter aktif", SAGE),
        ("Total Pesanan Valid" if valid_only else "Total Pesanan (Semua)",
         fmt_num(k["valid"] if valid_only else k["total"]),
         f"dari {fmt_num(k['total'])} total pesanan" if valid_only
         else f"{fmt_num(k['valid'])} valid · {fmt_num(k['cancel_orders'])} batal", SLATE),
        ("Total Kuantitas Terjual", f"{fmt_num(k['qty'])} pcs", "unit pada basis perhitungan aktif", TERRA),
        ("Rata-rata Nilai Pesanan (AOV)", fmt_rp(k["aov"]), "pendapatan ÷ jumlah pesanan", SLATE),
        ("Tingkat Keberhasilan Pesanan", fmt_pct(k["success"]), f"Lost revenue {fmt_rp(k['lost'])}",
         CRIMSON if k["success"] < 85 else SAGE),
    ])

    pts = []
    if not view.empty and k["rev"] > 0:
        m = view.groupby("periode")["total_harga"].sum()
        pts.append(f"Pendapatan tertinggi pada {b(m.idxmax())} ({fmt_rp(m.max())}, {fmt_pct(m.max() / k['rev'] * 100)} dari total).")
        c = view.groupby("kategori_produk")["total_harga"].sum()
        pts.append(f"Kategori terbesar: {b(c.idxmax())} dengan pangsa {fmt_pct(c.max() / k['rev'] * 100)}.")
    pts.append(f"Dari {fmt_num(k['total'])} pesanan, {fmt_num(k['cancel_orders'])} dibatalkan; potensi pendapatan hilang {b(fmt_rp(k['lost']))}.")
    callout(pts[:3])

    if view.empty:
        st.warning("Tidak ada transaksi pada basis perhitungan ini untuk digambarkan.")
        return
    c1, c2 = st.columns([3, 2])
    with c1:
        show(chart_trend(view), "ex_trend")
    with c2:
        show(chart_category_donut(view, cat_colors(d)), "ex_donut")
    show(chart_status(d), "ex_status")


def tab_products(d, view):
    if view.empty:
        st.warning("Tidak ada data produk pada filter dan mode saat ini.")
        return
    cmap = cat_colors(d)
    p = (view.groupby(["nama_produk", "kategori_produk"])
         .agg(qty=("qty", "sum"), rev=("total_harga", "sum"), orders=("jumlah_pesanan", "sum")).reset_index())
    tot = p["rev"].sum()
    kt = (view.groupby("kategori_produk")
          .agg(orders=("jumlah_pesanan", "sum"), qty=("qty", "sum"), rev=("total_harga", "sum")).reset_index()
          .sort_values("rev", ascending=False))
    kt["share"] = kt["rev"] / tot * 100 if tot else 0.0
    kt["avg_price"] = kt["rev"] / kt["qty"].replace(0, np.nan)

    pts = []
    if tot > 0:
        top = p.nlargest(1, "rev").iloc[0]
        top3 = p.nlargest(3, "rev")["rev"].sum() / tot * 100
        pts.append(f"Produk teratas: {b(top['nama_produk'])} ({fmt_rp(top['rev'])}); tiga produk teratas menyumbang {fmt_pct(top3)} pendapatan.")
        hp = kt.dropna(subset=["avg_price"]).nlargest(1, "avg_price")
        if not hp.empty:
            pts.append(f"Harga rata-rata tertinggi ada di kategori {b(hp.iloc[0]['kategori_produk'])} ({fmt_rp(hp.iloc[0]['avg_price'])} per unit).")
    callout(pts)

    section("Top 10 Produk Terlaris")
    rank = st.radio("Urutkan berdasarkan", ["Pendapatan (Rp)", "Kuantitas (qty)"], horizontal=True, key="rank_by")
    by_rev = rank.startswith("Pendapatan")
    t = p.nlargest(10, "rev" if by_rev else "qty")
    show(hbar(t, "rev" if by_rev else "qty", "nama_produk",
              "Top 10 Produk · " + ("Pendapatan" if by_rev else "Kuantitas"),
              TERRA if by_rev else SLATE, by_rev, "pcs", 420), "top_produk")

    section("Performa Kategori Produk")
    tbl = pd.DataFrame({
        "Kategori": kt["kategori_produk"], "Jumlah Pesanan": kt["orders"].map(fmt_num),
        "Total Qty": kt["qty"].map(fmt_num), "Total Pendapatan": kt["rev"].map(fmt_rp),
        "Pangsa Pendapatan": kt["share"].map(fmt_pct), "Rata-rata Harga Satuan": kt["avg_price"].map(fmt_rp)})
    st.dataframe(tbl, width="stretch", hide_index=True)

    section("Harga Satuan vs Kuantitas Terjual",
            "Ukuran gelembung = pendapatan produk. Skala log membantu membandingkan grosir dan satuan.")
    sc = p[(p["qty"] > 0) & (p["rev"] > 0)].copy()
    sc["avg_price"] = sc["rev"] / sc["qty"]
    if sc.empty:
        st.info("Belum ada produk dengan kuantitas dan pendapatan positif.")
    else:
        use_log = st.checkbox("Skala logaritmik", value=True, key="scatter_log")
        fig = px.scatter(sc, x="avg_price", y="qty", size="rev", color="kategori_produk", hover_name="nama_produk",
                         color_discrete_map=cmap, log_x=use_log, log_y=use_log, size_max=38,
                         title="Peta Karakter Produk")
        fig.update_traces(hovertemplate="<b>%{hovertext}</b><br>Harga rata-rata: Rp %{x:,.0f}<br>Qty: %{y:,.0f} pcs<extra></extra>",
                          marker=dict(line=dict(color="white", width=1), opacity=0.85))
        theme(fig, 440)
        fig.update_xaxes(tickformat=",.0f", tickprefix="Rp ")
        fig.update_yaxes(tickformat=",.0f")
        show(fig, "scatter_produk")


def tab_customers(d, view):
    if view.empty:
        st.warning("Tidak ada data pelanggan pada filter dan mode saat ini.")
        return
    kota = view.groupby("kota_label").agg(rev=("total_harga", "sum"), orders=("jumlah_pesanan", "sum")).reset_index()
    seg = (view.groupby("segmen").agg(rev=("total_harga", "sum"), cust=("nama_pelanggan", "nunique"),
                                      orders=("jumlah_pesanan", "sum")).reset_index().sort_values("rev", ascending=False))
    known = view[view["nama_pelanggan"] != LBL_PEL_NA]
    pel = known.groupby("nama_pelanggan").agg(rev=("total_harga", "sum"), orders=("jumlah_pesanan", "sum")).reset_index()
    tot = kota["rev"].sum()

    pts = []
    if tot > 0:
        kk = kota[~kota["kota_label"].isin([LBL_KOTA_NA, LBL_KOTA_DD])]
        if not kk.empty:
            r = kk.nlargest(1, "rev").iloc[0]
            pts.append(f"Wilayah terkuat: {b(r['kota_label'])} dengan {fmt_pct(r['rev'] / tot * 100)} pendapatan.")
        na = kota.loc[kota["kota_label"].isin([LBL_KOTA_NA, LBL_KOTA_DD]), "rev"].sum()
        if na > 0:
            pts.append(f"{fmt_pct(na / tot * 100)} pendapatan belum punya data kota yang valid; lengkapi dimensi pelanggan agar analisis wilayah akurat.")
    if not pel.empty:
        rep = int((pel["orders"] >= 2).sum())
        pts.append(f"{b(rep)} dari {fmt_num(len(pel))} pelanggan teridentifikasi melakukan pesanan berulang.")
    callout(pts)

    section("Pendapatan & Pesanan per Wilayah")
    c1, c2 = st.columns(2)
    with c1:
        show(hbar(kota.nlargest(12, "rev"), "rev", "kota_label", "Pendapatan per Kota", TERRA, True, h=420), "kota_rev")
    with c2:
        show(hbar(kota.nlargest(12, "orders"), "orders", "kota_label", "Pesanan per Kota", SLATE, False, "pesanan", 420), "kota_ord")

    section("Segmen Pelanggan")
    c1, c2 = st.columns([2, 3])
    with c1:
        fig = px.bar(seg.sort_values("rev"), x="rev", y="segmen", orientation="h", title="Pendapatan per Segmen")
        fig.update_traces(marker_color=SAGE, hovertemplate="%{y}<br>Rp %{x:,.0f}<extra></extra>")
        theme(fig, 320).update_xaxes(tickformat=",.0f", tickprefix="Rp ")
        show(fig, "seg_rev")
    with c2:
        st.dataframe(pd.DataFrame({"Segmen": seg["segmen"], "Pelanggan": seg["cust"].map(fmt_num),
                                   "Pesanan": seg["orders"].map(fmt_num), "Pendapatan": seg["rev"].map(fmt_rp)}),
                     width="stretch", hide_index=True)

    section("Top 10 Pelanggan")
    if pel.empty:
        st.info("Belum ada pelanggan teridentifikasi pada filter ini.")
    else:
        c1, c2 = st.columns(2)
        with c1:
            show(hbar(pel.nlargest(10, "rev"), "rev", "nama_pelanggan", "Berdasarkan Nilai Transaksi", TERRA, True, h=400), "pel_rev")
        with c2:
            show(hbar(pel.nlargest(10, "orders"), "orders", "nama_pelanggan", "Berdasarkan Frekuensi Pesanan", SLATE, False, "pesanan", 400), "pel_ord")


def tab_risk_data(d, full, data):
    section("Audit Pembatalan Pesanan", "Pesanan dengan status_id = 5 (Dibatalkan) pada filter aktif.")
    cn = d[d["is_cancel"]]
    k = compute_kpis(d, d)
    if cn.empty:
        st.success("Tidak ada pesanan dibatalkan pada filter saat ini.")
    else:
        kpi_strip([("Lost Revenue", fmt_rp(k["lost"]), "nilai pesanan dibatalkan", CRIMSON),
                   ("Pesanan Dibatalkan", fmt_num(k["cancel_orders"]), f"dari {fmt_num(k['total'])} total pesanan", AMBER),
                   ("Tingkat Batal", fmt_pct(k["cancel_orders"] / k["total"] * 100 if k["total"] else 0),
                    "porsi pesanan dibatalkan", CRIMSON)], cols=3)
        tp = cn.groupby("nama_produk")["total_harga"].sum().nlargest(1)
        tc = cn[cn["nama_pelanggan"] != LBL_PEL_NA].groupby("nama_pelanggan")["total_harga"].sum().nlargest(1)
        pts = [f"Produk paling terdampak: {b(tp.index[0])} ({fmt_rp(tp.iloc[0])} hilang)."]
        if not tc.empty:
            pts.append(f"Pelanggan paling terdampak: {b(tc.index[0])} ({fmt_rp(tc.iloc[0])}).")
        mm = cn.groupby("periode")["total_harga"].sum()
        if len(mm):
            pts.append(f"Pembatalan terbesar secara nilai terjadi pada {b(mm.idxmax())}.")
        callout(pts, "Temuan Risiko")
        c1, c2 = st.columns(2)
        with c1:
            show(hbar(cn.groupby("nama_produk")["total_harga"].sum().nlargest(8).reset_index(), "total_harga",
                      "nama_produk", "Produk Terdampak (Lost Revenue)", CRIMSON, True, h=340), "cn_prod")
        with c2:
            t = cn[cn["nama_pelanggan"] != LBL_PEL_NA].groupby("nama_pelanggan")["total_harga"].sum().nlargest(8).reset_index()
            if t.empty:
                st.info("Pelanggan pada pesanan batal belum teridentifikasi.")
            else:
                show(hbar(t, "total_harga", "nama_pelanggan", "Pelanggan Terdampak (Lost Revenue)", AMBER, True, h=340), "cn_pel")
        det = cn[["pesanan_id", "tanggal", "nama_pelanggan", "kota_label", "nama_produk", "qty", "total_harga"]] \
            .sort_values("tanggal")
        sh = rp_df(det, ["total_harga"])
        sh["tanggal"] = det["tanggal"].dt.strftime("%d-%m-%Y")
        st.dataframe(sh.rename(columns={"kota_label": "kota"}), width="stretch", hide_index=True)

    section("Kualitas Data & Pembersihan Otomatis", "Dilakukan di memori saat data dimuat; file Excel asli tidak diubah.")
    r = data["report"]
    rows = [
        ("Sumber data", SOURCE_LABEL.get(data["source"], data["source"])),
        ("Baris Tabel_Fakta", fmt_num(r["rows_fakta"])),
        ("total_harga bertitik ribuan → numerik", f"{fmt_num(r['total_bertitik'])} baris"),
        ("total_harga kosong → dihitung qty × harga_satuan", f"{fmt_num(r['total_fallback'])} baris"),
        ("total_harga tetap tidak terhitung (diisi 0)", f"{fmt_num(r['total_nol'])} baris"),
        ("Tanggal awal jatuh di Januari (indikasi salah parse)", f"{fmt_num(r['tgl_januari'])} baris"),
        ("Tanggal sudah sesuai Sep–Des 2026", f"{fmt_num(r['tgl_sesuai'])} baris"),
        ("Dikoreksi via referensi Load_Penjualan", f"{fmt_num(r['tgl_lp'])} baris"),
        ("Dikoreksi via penukaran dd/mm ↔ mm/dd", f"{fmt_num(r['tgl_tukar'])} baris"),
        ("Tanggal belum dapat dikoreksi", f"{fmt_num(r['tgl_gagal'])} baris"),
        ("Referensi tanggal", r["lp_info"]),
        ("Relink ke dimensi_waktu (waktu_id hasil koreksi)", f"{fmt_num(r['relink_ok'])} dari {fmt_num(r['rows_fakta'])} baris cocok"),
        ("Join dimensi_produk gagal", f"{fmt_num(r['join_produk_gagal'])} baris"),
        ("Join dimensi_pelanggan gagal", f"{fmt_num(r['join_pelanggan_gagal'])} baris"),
        ("Join dimensi_status gagal", f"{fmt_num(r['join_status_gagal'])} baris"),
    ]
    st.dataframe(pd.DataFrame(rows, columns=["Langkah / Pemeriksaan", "Hasil"]), width="stretch", hide_index=True)

    section("Eksplorasi Tabel Hasil Join", "Mengikuti filter di sidebar.")
    if d.empty:
        st.warning("Filter saat ini menghasilkan 0 baris.")
        return
    cols = ["pesanan_id", "tanggal", "hari", "nama_bulan", "kuartal", "nama_pelanggan", "kota_label", "segmen",
            "nama_produk", "kategori_produk", "status_label", "qty", "harga_satuan", "total_harga",
            "is_valid", "is_cancel", "total_fallback", "koreksi_tanggal"]
    det = d[cols].sort_values("tanggal")
    q = st.text_input("Cari pesanan, pelanggan, kota, produk, atau status", key="q_explore").strip().lower()
    if q:
        hay = det[["pesanan_id", "nama_pelanggan", "kota_label", "nama_produk", "kategori_produk", "status_label"]] \
            .astype(str).agg(" ".join, axis=1).str.lower()
        det = det[hay.str.contains(re.escape(q), na=False)]
    st.caption(f"{fmt_num(len(det))} baris")
    sh = rp_df(det, ["harga_satuan", "total_harga"])
    sh["tanggal"] = det["tanggal"].dt.strftime("%d-%m-%Y")
    st.dataframe(sh, width="stretch", hide_index=True)
    st.download_button("Unduh CSV", det.to_csv(index=False).encode("utf-8-sig"),
                       file_name="magna_data_join_terfilter.csv", mime="text/csv")


# ══════════════════════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════════════════════
def main():
    st.markdown(CSS, unsafe_allow_html=True)
    try:
        data = load_dataset(APP_VERSION)
    except Exception as e:  # noqa: BLE001
        st.error(f"Data tidak dapat dimuat: {e}")
        st.stop()

    df = data["df"]
    d, valid_only = sidebar_filters(df, data)
    view = d[d["is_valid"]] if valid_only else d

    vd = df.loc[df["tanggal"].notna(), "tanggal"]
    rng = (f"{BULAN[vd.min().month]}–{BULAN[vd.max().month]} {vd.max().year}" if len(vd) else "Periode tidak terdeteksi")
    sync = SOURCE_BADGE.get(data["source"], data["source"])
    st.markdown(
        '<div class="hero"><div class="eyebrow">MAGNA MERCHANDISE · SURAKARTA</div>'
        '<div class="hero-title">Dashboard Business Intelligence</div>'
        '<div class="hero-sub">Pantau pendapatan, produk, pelanggan, dan risiko pembatalan dari data warehouse '
        'produksi merchandise, sablon, dan konveksi custom.</div>'
        f'<span class="badge">{esc(rng)} · {esc(sync)}</span>'
        f'<span class="badge">{fmt_num(len(df))} baris fakta</span></div>',
        unsafe_allow_html=True)

    if d.empty:
        st.warning("Filter saat ini menghasilkan 0 baris. Tambahkan periode, kategori, atau status di sidebar.")

    t1, t2, t3, t4 = st.tabs(["Ringkasan Eksekutif", "Produk & Kategori", "Pelanggan & Wilayah", "Risiko Batal & Data"])
    with t1:
        if not d.empty:
            tab_executive(d, view, valid_only)
    with t2:
        if not d.empty:
            tab_products(d, view)
    with t3:
        if not d.empty:
            tab_customers(d, view)
    with t4:
        tab_risk_data(d, df, data)


main()
