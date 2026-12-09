
import streamlit as st
import pandas as pd
import plotly.express as px

# ================= KONFIGURASI =================
st.set_page_config(
    page_title="Magna Merchandise BI",
    page_icon="📊",
    layout="wide"
)

st.markdown("""
<style>
.block-container {padding-top: 2rem; padding-bottom: 2rem;}
[data-testid="stMetric"] {
    background: #F4F7FB;
    border: 1px solid #E1E8F0;
    padding: 15px;
    border-radius: 10px;
}
h1, h2, h3 {color: #24476B;}
</style>
""", unsafe_allow_html=True)

st.title("📊 Business Intelligence Dashboard")
st.caption("Magna Merchandise | Monitoring Penjualan dan Pesanan")

FILE = "Data_Warehouse_Magna_DW_Ringkas.xlsx"


# ================= MEMUAT DATA =================
@st.cache_data
def load_data():
    fakta = pd.read_excel(FILE, sheet_name="Tabel_Fakta")
    produk = pd.read_excel(FILE, sheet_name="dimensi_produk")
    pelanggan = pd.read_excel(FILE, sheet_name="dimensi_pelanggan")
    waktu = pd.read_excel(FILE, sheet_name="dimensi_waktu")
    status = pd.read_excel(FILE, sheet_name="dimensi_status")

    # Menyamakan format ID waktu
    for data in [fakta, waktu]:
        data["waktu_id"] = (
            data["waktu_id"].astype(str).str.replace(".0", "", regex=False)
        )

    df = (
        fakta.merge(produk[["produk_id", "nama_produk", "kategori_produk"]],
                    on="produk_id", how="left")
        .merge(pelanggan[["pelanggan_id", "nama_pelanggan", "kota"]],
               on="pelanggan_id", how="left")
        .merge(waktu[["waktu_id", "tanggal", "tahun", "bulan", "nama_bulan"]],
               on="waktu_id", how="left")
        .merge(status[["status_id", "nama_status"]],
               on="status_id", how="left")
    )

    for kolom in ["qty", "harga_satuan", "total_harga",
                  "jumlah_pesanan", "jumlah_pesanan_valid"]:
        df[kolom] = pd.to_numeric(df[kolom], errors="coerce").fillna(0)

    df["tanggal"] = pd.to_datetime(df["tanggal"], errors="coerce")

    # Data usaha mulai September 2026
    df = df[df["tanggal"] >= "2026-09-01"].copy()

    return df


try:
    df = load_data()
except Exception as e:
    st.error(f"Gagal memuat data: {e}")
    st.stop()

if df.empty:
    st.warning("Data tidak ditemukan.")
    st.stop()


# ================= FILTER =================
with st.sidebar:
    st.header("🔎 Filter Data")

    bulan_opsi = ["Semua"] + sorted(
        df["nama_bulan"].dropna().unique().tolist(),
        key=lambda x: df.loc[df["nama_bulan"] == x, "bulan"].iloc[0]
    )

    status_opsi = ["Semua"] + sorted(df["nama_status"].dropna().unique())
    kategori_opsi = ["Semua"] + sorted(df["kategori_produk"].dropna().unique())
    kota_opsi = ["Semua"] + sorted(df["kota"].dropna().unique())

    bulan = st.selectbox("Bulan", bulan_opsi)
    status_pilih = st.selectbox("Status Pesanan", status_opsi)
    kategori = st.selectbox("Kategori Produk", kategori_opsi)
    kota = st.selectbox("Kota Pelanggan", kota_opsi)

data = df.copy()

if bulan != "Semua":
    data = data[data["nama_bulan"] == bulan]
if status_pilih != "Semua":
    data = data[data["nama_status"] == status_pilih]
if kategori != "Semua":
    data = data[data["kategori_produk"] == kategori]
if kota != "Semua":
    data = data[data["kota"] == kota]

if data.empty:
    st.warning("Tidak ada data sesuai filter.")
    st.stop()


# ================= KPI =================
total_pesanan = data["pesanan_id"].nunique()
pesanan_valid = data.loc[
    data["status_id"] != 5, "pesanan_id"
].nunique()

pesanan_selesai = data.loc[
    data["status_id"] == 4, "pesanan_id"
].nunique()

omset = data.loc[
    data["status_id"] == 4, "total_harga"
].sum()

nilai_proses = data.loc[
    data["status_id"].isin([1, 2, 3]), "total_harga"
].sum()

k1, k2, k3, k4 = st.columns(4)

k1.metric("Total Pesanan", f"{total_pesanan:,}")
k2.metric("Pesanan Valid", f"{pesanan_valid:,}")
k3.metric("Omset Selesai", f"Rp {omset:,.0f}")
k4.metric("Nilai Pesanan Proses", f"Rp {nilai_proses:,.0f}")


# ================= HALAMAN DASHBOARD =================
tab1, tab2, tab3 = st.tabs([
    "📈 Ringkasan",
    "📦 Penjualan & Produksi",
    "👥 Pelanggan & Transaksi"
])


# ================= TAB 1 =================
with tab1:
    st.subheader("Tren Omset dan Pesanan")

    tren = data.copy()
    tren["periode"] = tren["tanggal"].dt.to_period("M").astype(str)

    tren = tren.groupby("periode").agg(
        omset=("total_harga", lambda x: x[tren.loc[x.index, "status_id"] == 4].sum()),
        pesanan=("pesanan_id", "nunique")
    ).reset_index()

    c1, c2 = st.columns(2)

    with c1:
        fig = px.bar(
            tren, x="periode", y="omset",
            title="Omset Selesai per Bulan",
            labels={"periode": "Periode", "omset": "Omset (Rp)"},
            color_discrete_sequence=["#2E75B6"]
        )
        st.plotly_chart(fig, use_container_width=True)

    with c2:
        status_data = data.groupby("nama_status")[
            "pesanan_id"
        ].nunique().reset_index(name="jumlah")

        fig = px.pie(
            status_data, names="nama_status", values="jumlah",
            title="Komposisi Status Pesanan", hole=0.45
        )
        st.plotly_chart(fig, use_container_width=True)

    st.info(
        "Profit belum dapat dihitung karena data HPP dan biaya operasional "
        "belum tersedia secara lengkap."
    )


# ================= TAB 2 =================
with tab2:
    st.subheader("Produk Terlaris")

    produk = data[data["status_id"] != 5].groupby(
        "nama_produk", as_index=False
    ).agg(
        total_qty=("qty", "sum"),
        omset=("total_harga", "sum")
    ).sort_values("total_qty", ascending=False).head(10)

    fig = px.bar(
        produk.sort_values("total_qty"),
        x="total_qty", y="nama_produk",
        orientation="h",
        title="10 Produk Berdasarkan Jumlah Terjual",
        labels={"total_qty": "Jumlah Terjual", "nama_produk": "Produk"},
        color_discrete_sequence=["#2E75B6"]
    )
    st.plotly_chart(fig, use_container_width=True)

    st.subheader("Penjualan per Kategori")

    kategori_data = data[data["status_id"] != 5].groupby(
        "kategori_produk", as_index=False
    )["total_harga"].sum()

    fig = px.bar(
        kategori_data, x="kategori_produk", y="total_harga",
        title="Omset Berdasarkan Kategori Produk",
        labels={"kategori_produk": "Kategori", "total_harga": "Nilai Penjualan"},
        color_discrete_sequence=["#4C9A8A"]
    )
    st.plotly_chart(fig, use_container_width=True)

    st.subheader("Pemantauan Status Produksi")
    produksi = data[data["status_id"].isin([1, 2, 3])]

    status_produksi = produksi.groupby(
        "nama_status", as_index=False
    )["pesanan_id"].nunique()

    status_produksi.columns = ["Status", "Jumlah Pesanan"]
    st.dataframe(status_produksi, use_container_width=True, hide_index=True)


# ================= TAB 3 =================
with tab3:
    st.subheader("Sebaran Pelanggan Berdasarkan Kota")

    pelanggan = data[data["status_id"] != 5].groupby(
        "kota", as_index=False
    ).agg(
        jumlah_pesanan=("pesanan_id", "nunique"),
        total_penjualan=("total_harga", "sum")
    ).sort_values("total_penjualan", ascending=False)

    fig = px.bar(
        pelanggan, x="kota", y="total_penjualan",
        title="Penjualan Berdasarkan Kota",
        labels={"kota": "Kota", "total_penjualan": "Nilai Penjualan"},
        color_discrete_sequence=["#4C9A8A"]
    )
    st.plotly_chart(fig, use_container_width=True)

    st.subheader("Detail Transaksi")

    cari = st.text_input("Cari ID pesanan, pelanggan, atau produk")

    tabel = data.copy()

    if cari:
        tabel = tabel[
            tabel["pesanan_id"].astype(str).str.contains(cari, case=False, na=False)
            | tabel["nama_pelanggan"].astype(str).str.contains(cari, case=False, na=False)
            | tabel["nama_produk"].astype(str).str.contains(cari, case=False, na=False)
        ]

    kolom = [
        "pesanan_id", "tanggal", "nama_pelanggan", "kota",
        "nama_produk", "kategori_produk", "qty",
        "harga_satuan", "total_harga", "nama_status"
    ]

    st.dataframe(
        tabel[kolom].sort_values("tanggal", ascending=False),
        use_container_width=True,
        hide_index=True
    )

    st.download_button(
        "⬇️ Unduh Data Transaksi",
        data=tabel[kolom].to_csv(index=False).encode("utf-8-sig"),
        file_name="Data_Transaksi_Magna.csv",
        mime="text/csv"
    )


# ================= KUALITAS DATA =================
with st.expander("ℹ️ Informasi Kualitas dan Ketersediaan Data"):
    st.write(f"Jumlah baris transaksi yang dianalisis: **{len(df)}**")
    st.write(f"Jumlah ID pesanan unik: **{df['pesanan_id'].nunique()}**")
    st.write("Periode data yang dianalisis dimulai September 2026.")
    st.write("Data HPP, biaya operasional, dan stok belum tersedia lengkap.")
