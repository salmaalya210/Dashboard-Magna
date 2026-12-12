"""
BI Dashboard - Magna Merchandise (Fase 1)
Sumber: Data_Warehouse_Magna_DW_Ringkas.xlsx (star schema) di root repo
        salmaalya210/Dashboard-Magna  (lokal -> fallback GitHub Raw).
"""
from __future__ import annotations

import io
import re
from datetime import datetime, timedelta, timezone
from pathlib import Path

import numpy as np
import pandas as pd
import plotly.express as px
import requests
import streamlit as st

st.set_page_config(page_title="BI Dashboard - Magna Merchandise", page_icon="📊", layout="wide")

# ──────────────────────────────────────────────────────────────────────────────
# Konfigurasi
# ──────────────────────────────────────────────────────────────────────────────
BASE_DIR = Path(__file__).parent
GITHUB_RAW_CANDIDATES = [
    "https://raw.githubusercontent.com/salmaalya210/Dashboard-Magna/main/Data_Warehouse_Magna_DW_Ringkas.xlsx",
    "https://raw.githubusercontent.com/salmaalya210/Dashboard-Magna/main/Data_Warehouse_Magna_DW_Ringka.xlsx",
]
CACHE_TTL = 300
MAIN_START, MAIN_END = pd.Timestamp("2026-09-01"), pd.Timestamp("2026-12-31")
BULAN_ID = {1: "Jan", 2: "Feb", 3: "Mar", 4: "Apr", 5: "Mei", 6: "Jun",
            7: "Jul", 8: "Agu", 9: "Sep", 10: "Okt", 11: "Nov", 12: "Des"}
STATUS_ORDER = ["DP", "Proses", "Finish produksi", "Selesai", "Cancel"]
STATUS_ID_NAME = {1: "DP", 4: "Selesai", 5: "Cancel"}  # hanya yang terdefinisi di dokumen BI Fase 1
NULL_TOKENS = {"", "nan", "none", "null", "-", "n/a", "na"}
KOTA_NONSTANDAR = {"tidak diketahui", "double decker"}
UNKNOWN = "Tidak Diketahui"
MODE_AUTO, MODE_GITHUB = "Otomatis (Lokal → GitHub)", "Paksa GitHub Raw"
BASIS_VALID, BASIS_ALL = "Hanya Pesanan Selesai / Valid", "Semua Transaksi (Termasuk Cancel)"

SHEET_ALIASES = {
    "fakta": ["tabelfakta", "fakta"],
    "produk": ["dimensiproduk", "dimproduk"],
    "pelanggan": ["dimensipelanggan", "dimpelanggan"],
    "status": ["dimensistatus", "dimstatus"],
    "waktu": ["dimensiwaktu", "dimwaktu"],
    "load_penjualan": ["loadpenjualan"],
    "load_produk": ["loadproduk"],
    "pivot": ["pivottabel", "pivot"],
}
OPTIONAL_ROLES = {"load_penjualan", "load_produk", "pivot"}
EXPECTED_COLS = {
    "fakta": ["pesanan_id", "produk_id", "pelanggan_id", "waktu_id", "status_id", "qty",
              "harga_satuan", "total_harga", "jumlah_pesanan", "jumlah_pesanan_valid"],
    "produk": ["produk_id", "nama_produk", "kategori_produk", "harga_satuan"],
    "pelanggan": ["pelanggan_id", "nama_pelanggan", "kota"],
    "status": ["status_id", "kode_status", "nama_status", "keterangan"],
    "waktu": ["waktu_id", "tanggal", "tahun", "bulan", "nama_bulan", "kuartal", "hari"],
}
ROLE_LABEL = {"fakta": "Tabel_Fakta", "produk": "dimensi_produk", "pelanggan": "dimensi_pelanggan",
              "status": "dimensi_status", "waktu": "dimensi_waktu", "load_penjualan": "Load_Penjualan",
              "load_produk": "Load_Produk", "pivot": "Pivot_Tabel"}


# ──────────────────────────────────────────────────────────────────────────────
# Util umum
# ──────────────────────────────────────────────────────────────────────────────
def _norm_key(s) -> str:
    return re.sub(r"[^a-z0-9]", "", str(s).lower())


def _norm_col(c) -> str:
    return re.sub(r"[\s\-]+", "_", str(c).strip().lower()).strip("_")


def fmt_num(x) -> str:
    return f"{x:,.0f}".replace(",", ".") if pd.notna(x) else "-"


def fmt_rp(x) -> str:
    return f"Rp {fmt_num(x)}"


def fmt_pct(x) -> str:
    return f"{x:.1f}%".replace(".", ",")


def clean_text(s: pd.Series) -> pd.Series:
    def _c(v):
        if pd.isna(v):
            return np.nan
        v = str(v).strip()
        return np.nan if v.lower() in NULL_TOKENS else v
    return s.map(_c).astype(object)


def to_key(s: pd.Series) -> pd.Series:
    """Samakan tipe kunci join: angka bulat -> '123', selain itu string ter-strip."""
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


def find_local_xlsx() -> Path | None:
    files = [p for p in BASE_DIR.iterdir() if p.is_file() and p.suffix.lower() == ".xlsx" and not p.name.startswith("~$")]
    if not files:
        return None

    def score(p: Path):
        n = _norm_key(p.stem)
        return (2 * ("datawarehouse" in n) + ("magna" in n) + ("dw" in n), p.stat().st_mtime)
    return max(files, key=score)


# ──────────────────────────────────────────────────────────────────────────────
# Load & modelling (di-cache)
# ──────────────────────────────────────────────────────────────────────────────
def map_sheets(raw: dict[str, pd.DataFrame]):
    norm = {_norm_key(k): k for k in raw}
    sheets, schema, used = {}, [], set()
    for role, aliases in SHEET_ALIASES.items():
        hit = next((norm[a] for a in aliases if a in norm and norm[a] not in used), None)
        if hit is None:
            hit = next((orig for nk, orig in norm.items() if orig not in used and any(a in nk for a in aliases)), None)
        if hit is None:
            if role not in OPTIONAL_ROLES:
                schema.append({"Peran": ROLE_LABEL[role], "Sheet Aktual": "— tidak ditemukan —", "Baris": 0,
                               "Kolom": 0, "Kolom Hilang": ", ".join(EXPECTED_COLS.get(role, []))})
            continue
        used.add(hit)
        d = raw[hit].copy()
        d.columns = [_norm_col(c) for c in d.columns]
        sheets[role] = d
        missing = [c for c in EXPECTED_COLS.get(role, []) if c not in d.columns]
        schema.append({"Peran": ROLE_LABEL[role], "Sheet Aktual": hit, "Baris": len(d), "Kolom": d.shape[1],
                       "Kolom Hilang": ", ".join(missing) if missing else "—"})
    extra = [k for k in raw if k not in used]
    return sheets, schema, extra


def prep_dim(df: pd.DataFrame | None, key: str, cols: list[str]) -> pd.DataFrame:
    if df is None:
        return pd.DataFrame({key: pd.Series(dtype=object), **{c: pd.Series(dtype=object) for c in cols}})
    d = df.copy()
    for c in [key] + cols:
        if c not in d.columns:
            d[c] = np.nan
    d[key] = to_key(d[key])
    return d[[key] + cols].dropna(subset=[key]).drop_duplicates(key)


def build_model(s: dict[str, pd.DataFrame]) -> pd.DataFrame:
    f = s["fakta"].dropna(how="all").copy()
    for c in EXPECTED_COLS["fakta"]:
        if c not in f.columns:
            f[c] = np.nan
    f = f.reset_index(drop=True)

    for k in ["pesanan_id", "produk_id", "pelanggan_id", "waktu_id", "status_id"]:
        f[k] = to_key(f[k])
    f["pesanan_id"] = f["pesanan_id"].where(f["pesanan_id"].notna(), pd.Series([f"TANPA-ID-{i}" for i in f.index]))
    f["status_num"] = pd.to_numeric(f["status_id"], errors="coerce")
    for c in ["qty", "harga_satuan", "total_harga", "jumlah_pesanan", "jumlah_pesanan_valid"]:
        f[c] = pd.to_numeric(f[c], errors="coerce")

    # ── join star schema
    dprod = prep_dim(s.get("produk"), "produk_id", ["nama_produk", "kategori_produk", "harga_satuan"])
    dprod["harga_satuan"] = pd.to_numeric(dprod["harga_satuan"], errors="coerce")
    dprod = dprod.rename(columns={"harga_satuan": "harga_master"})
    dpel = prep_dim(s.get("pelanggan"), "pelanggan_id", ["nama_pelanggan", "kota"])
    dstat = prep_dim(s.get("status"), "status_id", ["kode_status", "nama_status", "keterangan"])
    dwkt = prep_dim(s.get("waktu"), "waktu_id", ["tanggal", "tahun", "bulan", "nama_bulan", "kuartal", "hari"])

    f = (f.merge(dprod, on="produk_id", how="left")
          .merge(dpel, on="pelanggan_id", how="left")
          .merge(dstat, on="status_id", how="left")
          .merge(dwkt, on="waktu_id", how="left"))

    f["produk_orphan"] = f["nama_produk"].isna() & f["produk_id"].notna()
    f["pelanggan_orphan"] = f["nama_pelanggan"].isna() & f["pelanggan_id"].notna()

    # ── teks dimensi
    f["nama_produk"] = clean_text(f["nama_produk"])
    kat, kota = clean_text(f["kategori_produk"]), clean_text(f["kota"])
    stat = clean_text(f["nama_status"])
    f["kategori_kosong"], f["kota_kosong"] = kat.isna(), kota.isna()
    f["kota_nonstandar"] = kota.str.lower().isin(KOTA_NONSTANDAR).fillna(False).astype(bool)
    stat = stat.where(stat.notna(), f["status_num"].map(STATUS_ID_NAME))
    f["status_kosong"] = stat.isna()
    canon = {x.lower(): x for x in STATUS_ORDER}
    stat = stat.map(lambda v: canon.get(str(v).lower(), v) if pd.notna(v) else v)

    f["kategori_produk"] = kat.fillna(UNKNOWN)
    f["kota"] = kota.fillna(UNKNOWN)
    f["nama_status"] = stat.fillna(UNKNOWN)
    f["nama_pelanggan"] = clean_text(f["nama_pelanggan"]).fillna(UNKNOWN)
    f["nama_produk"] = f["nama_produk"].fillna(UNKNOWN)

    # ── numerik & fallback total_harga
    f["harga_satuan"] = f["harga_satuan"].fillna(f["harga_master"])
    calc = f["qty"] * f["harga_satuan"]
    f["total_fallback"] = f["total_harga"].isna() & calc.notna()
    f["total_harga"] = f["total_harga"].fillna(calc)
    f["total_tak_terhitung"] = f["total_harga"].isna()
    f["total_harga"] = f["total_harga"].fillna(0.0)
    f["qty"] = f["qty"].fillna(0.0)
    f["jumlah_pesanan"] = f["jumlah_pesanan"].fillna(1.0)

    # ── flag status
    low = f["nama_status"].str.lower()
    f["is_selesai"] = ((f["status_num"] == 4) | (low == "selesai")).astype(bool)
    f["is_dp"] = ((f["status_num"] == 1) | (low == "dp")).astype(bool)
    f["is_cancel"] = ((f["status_num"] == 5) | (low == "cancel")).astype(bool)
    f["jumlah_pesanan_valid"] = f["jumlah_pesanan_valid"].fillna((~f["is_cancel"]).astype(float))
    f["is_valid"] = ((f["jumlah_pesanan_valid"] == 1) | ~f["is_cancel"]).astype(bool)

    # ── waktu
    tgl = pd.to_datetime(f["tanggal"], errors="coerce")
    derived = pd.to_datetime(f["waktu_id"], format="%Y%m%d", errors="coerce")
    f["waktu_orphan"] = tgl.isna() & f["waktu_id"].notna()
    f["tanggal"] = tgl.fillna(derived)
    f["tgl_hari"] = f["tanggal"].dt.normalize()
    yr = f["tanggal"].dt.year.fillna(pd.to_numeric(f["tahun"], errors="coerce"))
    mo = f["tanggal"].dt.month.fillna(pd.to_numeric(f["bulan"], errors="coerce"))
    ok = yr.notna() & mo.between(1, 12)
    f["periode_sort"] = (yr * 100 + mo).where(ok, 999999).astype(int)
    f["periode"] = [f"{BULAN_ID[int(m)]} {int(y)}" if o else "Periode Tidak Valid" for y, m, o in zip(yr, mo, ok)]
    f["luar_periode"] = (f["tanggal"].isna() | (f["tanggal"] < MAIN_START) | (f["tanggal"] > MAIN_END)).astype(bool)
    return f


@st.cache_data(ttl=CACHE_TTL, show_spinner="Memuat data warehouse…")
def load_model(source: str, path: str, mtime: float):
    if source == "local":
        raw = pd.read_excel(path, sheet_name=None, engine="openpyxl")
        origin = f"Lokal Repo ({Path(path).name})"
    else:
        raw, origin, last_err = None, "", None
        for url in GITHUB_RAW_CANDIDATES:
            try:
                r = requests.get(url, timeout=30)
                r.raise_for_status()
                raw = pd.read_excel(io.BytesIO(r.content), sheet_name=None, engine="openpyxl")
                origin = f"GitHub Raw ({url.rsplit('/', 1)[-1]})"
                break
            except Exception as e:  # noqa: BLE001
                last_err = e
        if raw is None:
            raise RuntimeError(f"Gagal mengunduh dari GitHub Raw: {last_err}")

    sheets, schema, extra = map_sheets(raw)
    if "fakta" not in sheets:
        raise ValueError(f"Sheet Tabel_Fakta tidak ditemukan. Sheet tersedia: {list(raw)}")
    df = build_model(sheets)
    wib = timezone(timedelta(hours=7))
    return {"df": df, "schema": schema, "extra": extra, "origin": origin,
            "loaded_at": datetime.now(wib).strftime("%d-%m-%Y %H:%M:%S WIB")}


# ──────────────────────────────────────────────────────────────────────────────
# KPI & agregasi
# ──────────────────────────────────────────────────────────────────────────────
def kpis(d: pd.DataFrame) -> dict:
    total = d["jumlah_pesanan"].sum()
    cancel = d.loc[d["is_cancel"], "jumlah_pesanan"].sum()
    return {
        "omset": d.loc[d["is_selesai"], "total_harga"].sum(),
        "nilai_dp": d.loc[d["is_dp"], "total_harga"].sum(),
        "nilai_cancel": d.loc[d["is_cancel"], "total_harga"].sum(),
        "total_pesanan": total,
        "pesanan_valid": d.loc[d["is_valid"], "jumlah_pesanan"].sum(),
        "pesanan_cancel": cancel,
        "cancel_rate": (cancel / total * 100) if total else 0.0,
        "unit_selesai": d.loc[d["is_selesai"], "qty"].sum(),
        "unit_valid": d.loc[d["is_valid"], "qty"].sum(),
        "unit_all": d["qty"].sum(),
    }


def time_agg(d: pd.DataFrame, by: list[str]) -> pd.DataFrame:
    t = d.assign(_s=d["total_harga"].where(d["is_selesai"], 0.0),
                 _d=d["total_harga"].where(d["is_dp"], 0.0),
                 _c=d["total_harga"].where(d["is_cancel"], 0.0))
    g = (t.groupby(by, observed=True)
          .agg(**{"Omset Selesai": ("_s", "sum"), "Nilai DP": ("_d", "sum"),
                  "Nilai Cancel": ("_c", "sum"), "Pesanan": ("jumlah_pesanan", "sum")})
          .reset_index())
    return g.sort_values(by[0])


# ──────────────────────────────────────────────────────────────────────────────
# Helper visual
# ──────────────────────────────────────────────────────────────────────────────
def style(fig, h: int = 380):
    fig.update_layout(separators=",.", height=h, margin=dict(l=10, r=10, t=50, b=10),
                      legend=dict(orientation="h", yanchor="bottom", y=1.02, x=0, title_text=""))
    return fig


def money_hover(fig, axis: str = "y"):
    multi = len(fig.data) > 1
    cat, val = ("%{x}", "%{y:,.0f}") if axis == "y" else ("%{y}", "%{x:,.0f}")
    for tr in fig.data:
        nm = f"{tr.name}: " if multi and tr.name else ""
        tr.hovertemplate = f"{cat}<br>{nm}Rp {val}<extra></extra>"
    (fig.update_yaxes if axis == "y" else fig.update_xaxes)(tickformat=",.0f", tickprefix="Rp ", title_text=None)
    return fig


def count_hover(fig, axis: str = "y", unit: str = ""):
    cat, val = ("%{x}", "%{y:,.0f}") if axis == "y" else ("%{y}", "%{x:,.0f}")
    for tr in fig.data:
        tr.hovertemplate = f"{cat}<br>{val} {unit}<extra></extra>"
    (fig.update_yaxes if axis == "y" else fig.update_xaxes)(tickformat=",.0f", title_text=None)
    return fig


def show(fig, key: str):
    st.plotly_chart(fig, width="stretch", key=key)


def money_df(d: pd.DataFrame, cols: list[str]) -> pd.DataFrame:
    d = d.copy()
    for c in cols:
        d[c] = d[c].map(fmt_rp)
    return d


# ──────────────────────────────────────────────────────────────────────────────
# Tab 1: Executive Summary
# ──────────────────────────────────────────────────────────────────────────────
def make_insights(f: pd.DataFrame, base: pd.DataFrame, k: dict) -> list[str]:
    out = []
    m = time_agg(f, ["periode_sort", "periode"])
    if not m.empty and m["Omset Selesai"].max() > 0:
        top = m.loc[m["Omset Selesai"].idxmax()]
        out.append(f"**Omset tertinggi** terjadi pada **{top['periode']}** sebesar **{fmt_rp(top['Omset Selesai'])}**.")
    else:
        out.append("Belum ada omset berstatus *Selesai* pada periode terfilter.")
    lvl = "rendah" if k["cancel_rate"] < 5 else "moderat" if k["cancel_rate"] <= 15 else "tinggi"
    out.append(f"**Tingkat cancel {fmt_pct(k['cancel_rate'])}** ({fmt_num(k['pesanan_cancel'])} dari {fmt_num(k['total_pesanan'])} pesanan) "
               f"tergolong *{lvl}* (ambang heuristik 5% / 15%); nilai transaksi cancel {fmt_rp(k['nilai_cancel'])}.")
    if not base.empty:
        p = base.groupby("nama_produk")["qty"].sum().drop(UNKNOWN, errors="ignore")
        if not p.empty and p.max() > 0:
            out.append(f"**Produk terlaris**: **{p.idxmax()}** ({fmt_num(p.max())} unit pada basis analisis aktif).")
    if k["nilai_dp"] > 0:
        out.append(f"Terdapat **{fmt_rp(k['nilai_dp'])}** transaksi berstatus DP yang belum lunas, pipeline penagihan yang perlu dipantau.")
    return out


def tab_exec(f: pd.DataFrame, base: pd.DataFrame):
    k = kpis(f)
    c = st.columns(5)
    c[0].metric("Omset Selesai (Rp)", fmt_rp(k["omset"]))
    c[1].metric("Total Pesanan", fmt_num(k["total_pesanan"]))
    c[2].metric("Pesanan Valid (Non-Cancel)", fmt_num(k["pesanan_valid"]))
    c[3].metric("Total Unit Selesai", fmt_num(k["unit_selesai"]))
    c[4].metric("Tingkat Cancel (%)", fmt_pct(k["cancel_rate"]))
    c = st.columns(4)
    c[0].metric("Nilai Transaksi DP (Rp)", fmt_rp(k["nilai_dp"]))
    c[1].metric("Nilai Transaksi Cancel (Rp)", fmt_rp(k["nilai_cancel"]))
    c[2].metric("Unit Valid", fmt_num(k["unit_valid"]))
    c[3].metric("Unit Seluruh Transaksi", fmt_num(k["unit_all"]))

    st.subheader("💡 Ringkasan Insight Otomatis")
    st.info("\n".join(f"- {t}" for t in make_insights(f, base, k)))

    st.subheader("Tren Bulanan")
    m = time_agg(f, ["periode_sort", "periode"])
    order = m["periode"].tolist()
    c1, c2 = st.columns([3, 2])
    with c1:
        long = m.melt(id_vars=["periode"], value_vars=["Omset Selesai", "Nilai DP", "Nilai Cancel"],
                      var_name="Jenis", value_name="Nilai")
        fig = px.bar(long, x="periode", y="Nilai", color="Jenis", barmode="group",
                     category_orders={"periode": order}, title="Omset Selesai vs Nilai DP / Cancel",
                     color_discrete_map={"Omset Selesai": "#2E8B57", "Nilai DP": "#F2A900", "Nilai Cancel": "#D64545"})
        fig.update_xaxes(title_text=None)
        show(money_hover(style(fig), "y"), "exec_bulanan_nilai")
    with c2:
        fig = px.line(m, x="periode", y="Pesanan", markers=True, category_orders={"periode": order},
                      title="Jumlah Pesanan per Bulan")
        fig.update_xaxes(title_text=None)
        show(count_hover(style(fig), "y", "pesanan"), "exec_bulanan_pesanan")

    st.subheader("Tren Harian")
    fokus = st.checkbox("Fokus ke periode utama (Sep–Des 2026)", value=True, key="fokus_periode")
    dd = f.dropna(subset=["tgl_hari"])
    if fokus:
        n_out = int((dd["tanggal"] < MAIN_START).sum() + (dd["tanggal"] > MAIN_END).sum())
        dd = dd[(dd["tanggal"] >= MAIN_START) & (dd["tanggal"] <= MAIN_END)]
        if n_out:
            st.caption(f"{n_out} baris di luar periode utama disembunyikan dari grafik harian (lihat tab Data Quality).")
    if dd.empty:
        st.info("Tidak ada data harian untuk ditampilkan.")
        return
    dg = time_agg(dd, ["tgl_hari"])
    c1, c2 = st.columns([3, 2])
    with c1:
        long = dg.melt(id_vars=["tgl_hari"], value_vars=["Omset Selesai", "Nilai DP", "Nilai Cancel"],
                       var_name="Jenis", value_name="Nilai")
        fig = px.line(long, x="tgl_hari", y="Nilai", color="Jenis", markers=True, title="Nilai Transaksi Harian",
                      color_discrete_map={"Omset Selesai": "#2E8B57", "Nilai DP": "#F2A900", "Nilai Cancel": "#D64545"})
        fig.update_xaxes(title_text=None)
        show(money_hover(style(fig), "y"), "exec_harian_nilai")
    with c2:
        fig = px.bar(dg, x="tgl_hari", y="Pesanan", title="Pesanan Harian")
        fig.update_xaxes(title_text=None)
        show(count_hover(style(fig), "y", "pesanan"), "exec_harian_pesanan")

    st.info("ℹ️ **Fase 2**: metrik Profit Kotor, Profit Bersih, HPP, dan Status Stok akan diaktifkan setelah sheet "
            "biaya produksi dan stok ditambahkan ke file spreadsheet.")


# ──────────────────────────────────────────────────────────────────────────────
# Tab 2: Sales & Order
# ──────────────────────────────────────────────────────────────────────────────
def tab_sales(f: pd.DataFrame, base: pd.DataFrame):
    st.subheader("Distribusi per Status Pesanan")
    s = (f.groupby("nama_status").agg(Pesanan=("jumlah_pesanan", "sum"), Unit=("qty", "sum"),
                                      Nilai=("total_harga", "sum")).reset_index())
    extra = [x for x in s["nama_status"] if x not in STATUS_ORDER]
    order = [x for x in STATUS_ORDER if x in set(s["nama_status"])] + extra
    s["nama_status"] = pd.Categorical(s["nama_status"], categories=order, ordered=True)
    s = s.sort_values("nama_status")
    c = st.columns(3)
    for col, (y, ttl, hv, key) in zip(c, [("Pesanan", "Jumlah Pesanan", "count", "st_pesanan"),
                                          ("Unit", "Kuantitas (Unit)", "count", "st_unit"),
                                          ("Nilai", "Nilai Transaksi", "money", "st_nilai")]):
        with col:
            fig = px.bar(s, x="nama_status", y=y, title=ttl, color="nama_status",
                         category_orders={"nama_status": order})
            fig.update_layout(showlegend=False)
            fig.update_xaxes(title_text=None)
            show(money_hover(style(fig, 340), "y") if hv == "money" else count_hover(style(fig, 340), "y"), key)

    st.subheader("Produk & Kategori")
    st.caption(f"Basis analisis: **{st.session_state.get('basis', BASIS_VALID)}**")
    if base.empty:
        st.info("Tidak ada data pada basis analisis ini.")
    else:
        pr = base.groupby("nama_produk").agg(qty=("qty", "sum"), nilai=("total_harga", "sum")).reset_index()
        c1, c2 = st.columns(2)
        with c1:
            t = pr.nlargest(10, "qty").sort_values("qty")
            fig = px.bar(t, x="qty", y="nama_produk", orientation="h", title="Top 10 Produk berdasarkan Kuantitas")
            fig.update_yaxes(title_text=None)
            show(count_hover(style(fig, 420), "x", "unit"), "top_qty")
        with c2:
            t = pr.nlargest(10, "nilai").sort_values("nilai")
            fig = px.bar(t, x="nilai", y="nama_produk", orientation="h", title="Top 10 Produk berdasarkan Nilai Transaksi")
            fig.update_yaxes(title_text=None)
            show(money_hover(style(fig, 420), "x"), "top_nilai")

        kt = base.groupby("kategori_produk").agg(qty=("qty", "sum"), nilai=("total_harga", "sum")).reset_index()
        c1, c2 = st.columns(2)
        with c1:
            fig = px.pie(kt, names="kategori_produk", values="nilai", hole=0.45, title="Kontribusi Nilai per Kategori")
            fig.update_traces(hovertemplate="%{label}<br>Rp %{value:,.0f} (%{percent})<extra></extra>")
            show(style(fig), "kat_pie")
        with c2:
            fig = px.bar(kt.sort_values("qty", ascending=False), x="kategori_produk", y="qty",
                         title="Kuantitas per Kategori")
            fig.update_xaxes(title_text=None)
            show(count_hover(style(fig), "y", "unit"), "kat_qty")

    st.subheader("Rincian Pesanan")
    cols = ["pesanan_id", "tanggal", "nama_pelanggan", "kota", "nama_produk", "kategori_produk",
            "nama_status", "qty", "harga_satuan", "total_harga", "total_fallback"]
    det = f[cols].sort_values("tanggal", na_position="last")
    q = st.text_input("🔎 Cari (pesanan, pelanggan, kota, produk, kategori, status)", key="q_detail").strip().lower()
    if q:
        hay = det[["pesanan_id", "nama_pelanggan", "kota", "nama_produk", "kategori_produk", "nama_status"]] \
            .astype(str).agg(" ".join, axis=1).str.lower()
        det = det[hay.str.contains(re.escape(q), na=False)]
    st.caption(f"{fmt_num(len(det))} baris")
    shown = money_df(det, ["harga_satuan", "total_harga"])
    shown["tanggal"] = det["tanggal"].dt.strftime("%d-%m-%Y")
    st.dataframe(shown, width="stretch", hide_index=True)
    st.download_button("⬇️ Download CSV", det.to_csv(index=False).encode("utf-8-sig"),
                       file_name="magna_pesanan_terfilter.csv", mime="text/csv")


# ──────────────────────────────────────────────────────────────────────────────
# Tab 3: Customer & Market
# ──────────────────────────────────────────────────────────────────────────────
def tab_customer(base: pd.DataFrame):
    st.caption(f"Basis analisis: **{st.session_state.get('basis', BASIS_VALID)}**")
    if base.empty:
        st.info("Tidak ada data pada basis analisis ini.")
        return
    st.subheader("Sebaran Pasar")
    kt = base.groupby("kota").agg(Pesanan=("jumlah_pesanan", "sum"), Nilai=("total_harga", "sum")).reset_index()
    pl = base.groupby("nama_pelanggan").agg(Pesanan=("jumlah_pesanan", "sum"), Nilai=("total_harga", "sum")).reset_index()
    c1, c2 = st.columns(2)
    with c1:
        t = kt.nlargest(15, "Nilai").sort_values("Nilai")
        fig = px.bar(t, x="Nilai", y="kota", orientation="h", title="Nilai Transaksi per Kota (Top 15)")
        fig.update_yaxes(title_text=None)
        show(money_hover(style(fig, 420), "x"), "kota_nilai")
    with c2:
        t = kt.nlargest(15, "Pesanan").sort_values("Pesanan")
        fig = px.bar(t, x="Pesanan", y="kota", orientation="h", title="Jumlah Pesanan per Kota (Top 15)")
        fig.update_yaxes(title_text=None)
        show(count_hover(style(fig, 420), "x", "pesanan"), "kota_pesanan")

    c1, c2 = st.columns(2)
    with c1:
        t = pl.nlargest(10, "Nilai").sort_values("Nilai")
        fig = px.bar(t, x="Nilai", y="nama_pelanggan", orientation="h", title="Top 10 Pelanggan berdasarkan Nilai")
        fig.update_yaxes(title_text=None)
        show(money_hover(style(fig, 400), "x"), "pel_nilai")
    with c2:
        t = pl.nlargest(10, "Pesanan").sort_values("Pesanan")
        fig = px.bar(t, x="Pesanan", y="nama_pelanggan", orientation="h", title="Top 10 Pelanggan berdasarkan Pesanan")
        fig.update_yaxes(title_text=None)
        show(count_hover(style(fig, 400), "x", "pesanan"), "pel_pesanan")

    st.subheader("Repeat Order")
    known = base[base["nama_pelanggan"] != UNKNOWN]
    rp = (known.groupby("nama_pelanggan")
               .agg(Jumlah_Pesanan=("pesanan_id", "nunique"), Unit=("qty", "sum"), Nilai=("total_harga", "sum"),
                    Pertama=("tanggal", "min"), Terakhir=("tanggal", "max")).reset_index())
    rep = rp[rp["Jumlah_Pesanan"] >= 2].sort_values(["Jumlah_Pesanan", "Nilai"], ascending=False)
    n_cust = len(rp)
    total_nilai = rp["Nilai"].sum()
    c = st.columns(4)
    c[0].metric("Pelanggan Teridentifikasi", fmt_num(n_cust))
    c[1].metric("Pelanggan Repeat (≥2 pesanan)", fmt_num(len(rep)))
    c[2].metric("% Repeat", fmt_pct(len(rep) / n_cust * 100 if n_cust else 0))
    c[3].metric("Kontribusi Nilai Repeat", fmt_pct(rep["Nilai"].sum() / total_nilai * 100 if total_nilai else 0))
    if rep.empty:
        st.info("Belum ada pelanggan dengan pesanan berulang pada filter ini.")
    else:
        sh = money_df(rep, ["Nilai"])
        for c_ in ["Pertama", "Terakhir"]:
            sh[c_] = rep[c_].dt.strftime("%d-%m-%Y")
        st.dataframe(sh, width="stretch", hide_index=True)

    st.subheader("Konsentrasi Pasar")
    tot = pl["Nilai"].sum()
    if tot > 0:
        city = kt.sort_values("Nilai", ascending=False)
        cust = pl.sort_values("Nilai", ascending=False)
        c = st.columns(3)
        c[0].metric(f"Kota teratas ({city.iloc[0]['kota']})", fmt_pct(city.iloc[0]["Nilai"] / tot * 100))
        c[1].metric("Top 3 Kota", fmt_pct(city.head(3)["Nilai"].sum() / tot * 100))
        c[2].metric("Top 5 Pelanggan", fmt_pct(cust.head(5)["Nilai"].sum() / tot * 100))
        st.caption("Semakin tinggi porsi top kota/pelanggan, semakin besar risiko ketergantungan pasar.")
    else:
        st.info("Nilai transaksi nol pada filter ini.")


# ──────────────────────────────────────────────────────────────────────────────
# Tab 4: Data Quality & Warehouse Monitor
# ──────────────────────────────────────────────────────────────────────────────
CHECKS = [
    ("total_harga memakai fallback qty × harga_satuan", "total_fallback"),
    ("total_harga tetap kosong (tidak dapat dihitung)", "total_tak_terhitung"),
    ("kategori_produk kosong", "kategori_kosong"),
    ("nama_status kosong", "status_kosong"),
    ("kota pelanggan kosong", "kota_kosong"),
    ("kota tidak standar (Tidak Diketahui / Double Decker)", "kota_nonstandar"),
    ("produk_id tidak ditemukan di dimensi_produk", "produk_orphan"),
    ("pelanggan_id tidak ditemukan di dimensi_pelanggan", "pelanggan_orphan"),
    ("waktu_id tidak ditemukan di dimensi_waktu", "waktu_orphan"),
    ("tanggal di luar periode utama (Sep–Des 2026)", "luar_periode"),
]


def tab_quality(df: pd.DataFrame, model: dict):
    st.subheader("Audit Kualitas Data (seluruh data, tanpa filter)")
    n = len(df)
    rows = [{"Pemeriksaan": lbl, "Jumlah Baris": int(df[col].sum()),
             "% dari Total": fmt_pct(df[col].sum() / n * 100 if n else 0),
             "Status": "✅ OK" if df[col].sum() == 0 else "⚠️ Perlu dicek"} for lbl, col in CHECKS]
    st.dataframe(pd.DataFrame(rows), width="stretch", hide_index=True)

    sample_cols = ["pesanan_id", "waktu_id", "tanggal", "nama_pelanggan", "kota", "nama_produk",
                   "kategori_produk", "nama_status", "qty", "harga_satuan", "total_harga"]
    for lbl, col in CHECKS:
        sub = df[df[col]]
        if sub.empty:
            continue
        with st.expander(f"{lbl}  ·  {fmt_num(len(sub))} baris"):
            st.dataframe(sub[sample_cols].head(500), width="stretch", hide_index=True)

    st.subheader("Struktur Star Schema Data Warehouse")
    st.caption(f"Sumber aktif: **{model['origin']}** · dimuat {model['loaded_at']} · cache TTL {CACHE_TTL // 60} menit")
    st.dataframe(pd.DataFrame(model["schema"]), width="stretch", hide_index=True)
    if model["extra"]:
        st.caption("Sheet lain di workbook (tidak dipakai): " + ", ".join(map(str, model["extra"])))
    st.code(
        "dimensi_produk    (produk_id)    ─┐\n"
        "dimensi_pelanggan (pelanggan_id) ─┼─▶ Tabel_Fakta (pesanan_id, qty, harga_satuan,\n"
        "dimensi_status    (status_id)    ─┤               total_harga, jumlah_pesanan, jumlah_pesanan_valid)\n"
        "dimensi_waktu     (waktu_id)     ─┘",
        language="text")


# ──────────────────────────────────────────────────────────────────────────────
# Sidebar & main
# ──────────────────────────────────────────────────────────────────────────────
def reset_filters():
    for k, v in st.session_state.get("_opts", {}).items():
        st.session_state[k] = list(v)
    st.session_state["basis"] = BASIS_VALID


def sidebar_filters(df: pd.DataFrame) -> pd.DataFrame:
    per = df[["periode", "periode_sort"]].drop_duplicates().sort_values("periode_sort")["periode"].tolist()
    stats = df["nama_status"].unique().tolist()
    stats = [x for x in STATUS_ORDER if x in stats] + sorted(x for x in stats if x not in STATUS_ORDER)
    opts = {"f_periode": per, "f_status": stats,
            "f_kategori": sorted(df["kategori_produk"].unique()), "f_kota": sorted(df["kota"].unique())}
    st.session_state["_opts"] = opts
    for k, o in opts.items():  # sanitasi state agar tidak error saat data berubah
        cur = st.session_state.get(k)
        st.session_state[k] = list(o) if cur is None else [v for v in cur if v in o]

    st.sidebar.header("Filter Global")
    sp = st.sidebar.multiselect("Periode / Bulan", opts["f_periode"], key="f_periode")
    ss = st.sidebar.multiselect("Status Pesanan", opts["f_status"], key="f_status")
    sk = st.sidebar.multiselect("Kategori Produk", opts["f_kategori"], key="f_kategori")
    sc = st.sidebar.multiselect("Kota Pelanggan", opts["f_kota"], key="f_kota")
    st.sidebar.radio("Basis Analisis Produk & Pelanggan", [BASIS_VALID, BASIS_ALL], key="basis")
    st.sidebar.button("♻️ Reset Filter", on_click=reset_filters)
    st.sidebar.caption("“Valid” = pesanan non-cancel (`jumlah_pesanan_valid == 1` atau `status_id != 5`).")
    m = (df["periode"].isin(sp) & df["nama_status"].isin(ss)
         & df["kategori_produk"].isin(sk) & df["kota"].isin(sc))
    return df[m]


def main():
    st.title("📊 BI Dashboard - Magna Merchandise")
    st.caption("Produksi merchandise, sablon & konveksi custom · Surakarta · Data Warehouse Fase 1")

    st.sidebar.header("Sumber Data")
    mode = st.sidebar.radio("Mode sinkronisasi", [MODE_AUTO, MODE_GITHUB], key="mode")
    local = find_local_xlsx()
    model, warn = None, None
    if mode == MODE_AUTO and local is not None:
        try:
            model = load_model("local", str(local), local.stat().st_mtime)
        except Exception as e:  # noqa: BLE001
            warn = f"File lokal gagal dibaca ({e}); beralih ke GitHub Raw."
    elif mode == MODE_AUTO:
        warn = "File .xlsx lokal tidak ditemukan di direktori app.py; menggunakan GitHub Raw."
    if model is None:
        try:
            model = load_model("github", "", 0.0)
        except Exception as e:  # noqa: BLE001
            st.error(f"Data tidak dapat dimuat: {e}")
            st.stop()

    if st.sidebar.button("🔄 Sinkronkan / Refresh Data"):
        st.cache_data.clear()
        st.rerun()
    st.sidebar.success(f"Sumber aktif: {model['origin']}")
    st.sidebar.caption(f"Dimuat: {model['loaded_at']}")
    if warn:
        st.sidebar.warning(warn)
    st.sidebar.divider()

    df = model["df"]
    f = sidebar_filters(df)
    base = f[f["is_valid"]] if st.session_state.get("basis", BASIS_VALID) == BASIS_VALID else f

    t1, t2, t3, t4 = st.tabs(["Executive Summary", "Sales & Order Analysis",
                              "Customer & Market Analysis", "Data Quality & Warehouse Monitor"])
    empty_msg = "Filter saat ini menghasilkan 0 baris. Longgarkan filter atau tekan **Reset Filter**."
    with t1:
        st.warning(empty_msg) if f.empty else tab_exec(f, base)
    with t2:
        st.warning(empty_msg) if f.empty else tab_sales(f, base)
    with t3:
        st.warning(empty_msg) if f.empty else tab_customer(base)
    with t4:
        tab_quality(df, model)


if __name__ == "__main__":
    main()
