
import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go

# ==================================================
# 1. KONFIGURASI DAN TAMPILAN
# ==================================================
st.set_page_config(
    page_title="Magna Merchandise BI",
    page_icon="📊",
    layout="wide"
)

st.markdown("""
<style>
    .block-container {
        padding-top: 1.5rem;
        padding-bottom: 2rem;
        max-width: 1450px;
    }

    [data-testid="stSidebar"] {
        background-color: #F5F7FB;
        border-right: 1px solid #E5EAF1;
    }

    h1, h2, h3 {
        color: #193653;
    }

    .dashboard-header {
        background: linear-gradient(100deg, #193653, #2F638F);
        padding: 24px 28px;
        border-radius: 14px;
        color: white;
        margin-bottom: 22px;
    }

    .dashboard-header h1 {
        color: white;
        font-size: 28px;
        margin: 0;
    }

    .dashboard-header p {
        color: #E2ECF5;
        margin: 7px 0 0 0;
        font-size: 14px;
    }

    .kpi-card {
        background: white;
        border: 1px solid #E5EAF1;
        border-radius: 12px;
        padding: 17px;
        min-height: 112px;
        box-shadow: 0 2px 7px rgba(20, 50, 80, 0.04);
    }

    .kpi-label {
        color: #718096;
        font-size: 13px;
        margin-bottom: 10px;
    }

    .kpi-value {
        color: #193653;
        font-size: 23px;
        font-weight: 700;
        overflow-wrap: anywhere;
    }

    .section-title {
        color: #193653;
        font-size: 19px;
        font-weight: 700;
        margin: 10px 0 15px 0;
    }

    div[data-testid="stTabs"] button {
        font-weight: 600;
    }

    div[data-testid="stDataFrame"] {
        border: 1px solid #E5EAF1;
        border-radius: 10px;
    }
</style>
""", unsafe_allow_html=True)


# ==================================================
# 2. MEMUAT DATA EXCEL
# ==================================================
FILE = "Data_Warehouse_Magna_DW_Ringkas.xlsx"

@st.cache_data
def load_data():
    fakta = pd.read_excel(FILE, sheet_name="Tabel_Fakta")
    produk = pd.read_excel(FILE, sheet_name="dimensi_produk")
    pelanggan = pd.read_excel(FILE, sheet_name="dimensi_pelanggan")
    waktu = pd.read_excel(FILE, sheet_name="dimensi_waktu")
    status = pd.read_excel(FILE, sheet_name="dimensi_status")

    # Menyamakan format ID
    for tabel in [fakta, waktu]:
        tabel["waktu_id"] = (
            tabel["waktu_id"].astype(str)
            .str.replace(".0", "", regex=False)
        )

    # Menggabungkan tabel fakta dan dimensi
    df = fakta.merge(
        produk[["produk_id", "nama_produk", "kategori_produk"]],
        on="produk_id", how="left"
    )

    df = df.merge(
        pelanggan[["pelanggan_id", "nama_pelanggan", "kota"]],
        on="pelanggan_id", how="left"
    )

    df = df.merge(
        waktu[["waktu_id", "tanggal"]],
        on="waktu_id", how="left"
    )

    df = df.merge(
        status[["status_id", "nama_status"]],
        on="status_id", how="left"
    )

    # Konversi tipe data
    df["tanggal"] = pd.to_datetime(df["tanggal"], errors="coerce")

    for kolom in ["qty", "harga_satuan", "total_harga"]:
        df[kolom] = pd.to_numeric(
            df[kolom], errors="coerce"
        ).fillna(0)

    # Usaha mulai beroperasi September 2026
    df = df[
        df["tanggal"] >= pd.Timestamp("2026-09-01")
    ].copy()

    # Membuat periode bulan dan tahun
    df["periode"] = df["tanggal"].dt.strftime("%Y-%m")

    return df


try:
    df = load_data()
except Exception as e:
    st.error(f"Data gagal dimuat: {e}")
    st.stop()

if df.empty:
    st.warning("Belum ada data transaksi pada periode analisis.")
    st.stop()


# ==================================================
# 3. FUNGSI BANTU
# ==================================================
def rupiah(nilai):
    return "Rp " + f"{nilai:,.0f}".replace(",", ".")


def kartu_kpi(label, nilai):
    st.markdown(f"""
        <div class="kpi-card">
            <div class="kpi-label">{label}</div>
            <div class="kpi-value">{nilai}</div>
        </div>
    """, unsafe_allow_html=True)


def buat_layout(fig, tinggi=330):
    fig.update_layout(
        template="plotly_white",
        height=tinggi,
        margin=dict(l=15, r=15, t=55, b=35),
        font=dict(family="Arial", size=12, color="#425466"),
        title=dict(
            font=dict(size=16, color="#193653"),
            x=0.02
        ),
        paper_bgcolor="white",
        plot_bgcolor="white"
    )
    fig.update_xaxes(showgrid=True, gridcolor="#EDF1F5")
    fig.update_yaxes(showgrid=False)
    return fig


# ==================================================
# 4. FILTER SIDEBAR
# ==================================================
with st.sidebar:
    st.markdown("## 🔎 Filter Dashboard")
    st.caption("Pilih data yang ingin dianalisis")
    st.divider()

    periode_opsi = sorted(df["periode"].dropna().unique())

    nama_bulan = {
        "01": "Jan", "02": "Feb", "03": "Mar",
        "04": "Apr", "05": "Mei", "06": "Jun",
        "07": "Jul", "08": "Agu", "09": "Sep",
        "10": "Okt", "11": "Nov", "12": "Des"
    }

    label_periode = {
        p: f"{nama_bulan[p[5:7]]} {p[:4]}"
        for p in periode_opsi
    }

    pilihan_periode = st.selectbox(
        "Periode",
        ["Semua"] + periode_opsi,
        format_func=lambda x: (
            "Semua Periode" if x == "Semua"
            else label_periode[x]
        )
    )

    status_opsi = sorted(
        df["nama_status"].dropna().astype(str).unique()
    )
    kategori_opsi = sorted(
        df["kategori_produk"].dropna().astype(str).unique()
    )
    kota_opsi = sorted(
        df["kota"].dropna().astype(str).unique()
    )

    pilihan_status = st.selectbox(
        "Status Pesanan",
        ["Semua"] + status_opsi
    )

    pilihan_kategori = st.selectbox(
        "Kategori Produk",
        ["Semua"] + kategori_opsi
    )

    pilihan_kota = st.selectbox(
        "Kota Pelanggan",
        ["Semua"] + kota_opsi
    )

    st.divider()
    st.caption("Magna Merchandise | Data Warehouse")


# Terapkan filter
data = df.copy()

if pilihan_periode != "Semua":
    data = data[data["periode"] == pilihan_periode]

if pilihan_status != "Semua":
    data = data[data["nama_status"] == pilihan_status]

if pilihan_kategori != "Semua":
    data = data[data["kategori_produk"] == pilihan_kategori]

if pilihan_kota != "Semua":
    data = data[data["kota"] == pilihan_kota]

if data.empty:
    st.warning("Tidak ada transaksi yang sesuai dengan filter.")
    st.stop()


# ==================================================
# 5. MENENTUKAN STATUS PESANAN
# ==================================================
status_teks = data["nama_status"].astype(str).str.lower()

pesanan_batal = status_teks.str.contains(
    "batal|cancel", regex=True, na=False
)

pesanan_selesai = status_teks.str.contains(
    "selesai|terkirim|diterima", regex=True, na=False
)

data_valid = data[~pesanan_batal]
data_selesai = data[pesanan_selesai]
data_proses = data[~(pesanan_batal | pesanan_selesai)]

total_pesanan = data["pesanan_id"].nunique()
pesanan_valid = data_valid["pesanan_id"].nunique()
total_produk = data_valid["nama_produk"].nunique()
total_pelanggan = data_valid["pelanggan_id"].nunique()

omset_selesai = data_selesai["total_harga"].sum()
nilai_proses = data_proses["total_harga"].sum()


# ==================================================
# 6. HEADER DASHBOARD
# ==================================================
st.markdown("""
<div class="dashboard-header">
    <h1>📊 Magna Merchandise</h1>
    <p>Business Intelligence Dashboard | Monitoring Penjualan dan Pesanan</p>
</div>
""", unsafe_allow_html=True)


# ==================================================
# 7. KPI UTAMA
# ==================================================
st.markdown("### Ringkasan Kinerja")

k1, k2, k3, k4 = st.columns(4)

with k1:
    kartu_kpi("Total Pesanan", f"{total_pesanan:,}")

with k2:
    kartu_kpi("Pesanan Valid", f"{pesanan_valid:,}")

with k3:
    kartu_kpi("Omset Pesanan Selesai", rupiah(omset_selesai))

with k4:
    kartu_kpi("Nilai Pesanan Berjalan", rupiah(nilai_proses))


st.write("")


# ==================================================
# 8. TAB DASHBOARD
# ==================================================
tab1, tab2, tab3 = st.tabs([
    "📈 Ringkasan",
    "📦 Produk dan Produksi",
    "👥 Pelanggan dan Transaksi"
])


# ==================================================
# TAB 1 - RINGKASAN
# ==================================================
with tab1:

    kiri, kanan = st.columns([1.6, 1])

    with kiri:
        st.markdown(
            '<div class="section-title">Tren Omset Bulanan</div>',
            unsafe_allow_html=True
        )

        tren = data_selesai.groupby(
            "periode", as_index=False
        )["total_harga"].sum()

        tren = tren.sort_values("periode")

        if not tren.empty:
            tren["bulan"] = tren["periode"].map(label_periode)

            fig = px.line(
                tren,
                x="bulan",
                y="total_harga",
                markers=True,
                labels={
                    "bulan": "Periode",
                    "total_harga": "Omset"
                }
            )

            fig.update_traces(
                line=dict(color="#3478B8", width=3),
                marker=dict(size=8)
            )

            fig.update_yaxes(tickprefix="Rp ", tickformat=",.0f")
            st.plotly_chart(
                buat_layout(fig, 340),
                use_container_width=True
            )
        else:
            st.info("Belum ada pesanan selesai pada filter ini.")

    with kanan:
        st.markdown(
            '<div class="section-title">Status Pesanan</div>',
            unsafe_allow_html=True
        )

        status_data = data.groupby(
            "nama_status", as_index=False
        )["pesanan_id"].nunique()

        status_data.columns = ["Status", "Jumlah"]

        fig = px.pie(
            status_data,
            names="Status",
            values="Jumlah",
            hole=0.55
        )

        fig.update_traces(
            textposition="inside",
            textinfo="percent"
        )

        st.plotly_chart(
            buat_layout(fig, 340),
            use_container_width=True
        )

    st.info(
        "Catatan: Profit belum ditampilkan karena data HPP "
        "dan biaya operasional belum tersedia."
    )


# ==================================================
# TAB 2 - PRODUK DAN PRODUKSI
# ==================================================
with tab2:

    st.markdown(
        '<div class="section-title">10 Produk Terlaris</div>',
        unsafe_allow_html=True
    )

    produk = data_valid.groupby(
        "nama_produk", as_index=False
    ).agg(
        jumlah_terjual=("qty", "sum"),
        nilai_penjualan=("total_harga", "sum")
    )

    produk = produk.sort_values(
        "jumlah_terjual", ascending=False
    ).head(10)

    if not produk.empty:
        produk = produk.sort_values("jumlah_terjual")

        fig = px.bar(
            produk,
            x="jumlah_terjual",
            y="nama_produk",
            orientation="h",
            text="jumlah_terjual",
            labels={
                "jumlah_terjual": "Jumlah Terjual",
                "nama_produk": "Nama Produk"
            }
        )

        fig.update_traces(
            marker_color="#3979B5",
            textposition="outside"
        )

        st.plotly_chart(
            buat_layout(fig, 390),
            use_container_width=True
        )

    st.markdown(
        '<div class="section-title">Penjualan Berdasarkan Kategori</div>',
        unsafe_allow_html=True
    )

    kiri, kanan = st.columns(2)

    with kiri:
        kategori_data = data_valid.groupby(
            "kategori_produk", as_index=False
        )["total_harga"].sum()

        fig = px.bar(
            kategori_data,
            x="kategori_produk",
            y="total_harga",
            labels={
                "kategori_produk": "Kategori",
                "total_harga": "Nilai Penjualan"
            }
        )

        fig.update_traces(marker_color="#4B9B88")
        fig.update_yaxes(tickprefix="Rp ", tickformat=",.0f")

        st.plotly_chart(
            buat_layout(fig, 320),
            use_container_width=True
        )

    with kanan:
        st.markdown("**Jumlah Pesanan Berdasarkan Status**")

        status_produksi = data_valid.groupby(
            "nama_status", as_index=False
        )["pesanan_id"].nunique()

        status_produksi.columns = ["Status", "Jumlah Pesanan"]

        fig = px.bar(
            status_produksi,
            x="Status",
            y="Jumlah Pesanan",
            text="Jumlah Pesanan"
        )

        fig.update_traces(
            marker_color="#E6A34A",
            textposition="outside"
        )

        st.plotly_chart(
            buat_layout(fig, 320),
            use_container_width=True
        )

    st.caption(
        "Analisis produksi ditampilkan berdasarkan status pesanan "
        "yang tersedia pada data."
    )


# ==================================================
# TAB 3 - PELANGGAN DAN TRANSAKSI
# ==================================================
with tab3:

    st.markdown(
        '<div class="section-title">Penjualan Berdasarkan Kota</div>',
        unsafe_allow_html=True
    )

    kota_data = data_valid.groupby(
        "kota", as_index=False
    )["total_harga"].sum()

    kota_data = kota_data.sort_values(
        "total_harga", ascending=False
    )

    fig = px.bar(
        kota_data,
        x="kota",
        y="total_harga",
        labels={
            "kota": "Kota Pelanggan",
            "total_harga": "Nilai Penjualan"
        }
    )

    fig.update_traces(marker_color="#3979B5")
    fig.update_yaxes(tickprefix="Rp ", tickformat=",.0f")

    st.plotly_chart(
        buat_layout(fig, 320),
        use_container_width=True
    )

    st.markdown(
        '<div class="section-title">Detail Transaksi</div>',
        unsafe_allow_html=True
    )

    pencarian = st.text_input(
        "Cari ID pesanan, nama pelanggan, atau produk",
        placeholder="Ketik kata kunci..."
    )

    tabel = data.copy()

    if pencarian:
        mask = (
            tabel["pesanan_id"].astype(str).str.contains(
                pencarian, case=False, na=False
            )
            | tabel["nama_pelanggan"].astype(str).str.contains(
                pencarian, case=False, na=False
            )
            | tabel["nama_produk"].astype(str).str.contains(
                pencarian, case=False, na=False
            )
        )

        tabel = tabel[mask]

    kolom_tampil = [
        "pesanan_id",
        "tanggal",
        "nama_pelanggan",
        "kota",
        "nama_produk",
        "kategori_produk",
        "qty",
        "harga_satuan",
        "total_harga",
        "nama_status"
    ]

    tabel_tampil = tabel[kolom_tampil].copy()

    tabel_tampil["tanggal"] = (
        tabel_tampil["tanggal"].dt.strftime("%d-%m-%Y")
    )

    tabel_tampil = tabel_tampil.rename(columns={
        "pesanan_id": "ID Pesanan",
        "tanggal": "Tanggal",
        "nama_pelanggan": "Pelanggan",
        "kota": "Kota",
        "nama_produk": "Produk",
        "kategori_produk": "Kategori",
        "qty": "Jumlah",
        "harga_satuan": "Harga Satuan",
        "total_harga": "Total Harga",
        "nama_status": "Status"
    })

    st.dataframe(
        tabel_tampil,
        use_container_width=True,
        hide_index=True
    )

    st.download_button(
        "⬇️ Unduh Data Transaksi",
        data=tabel_tampil.to_csv(
            index=False
        ).encode("utf-8-sig"),
        file_name="Transaksi_Magna_Merchandise.csv",
        mime="text/csv"
    )


# ==================================================
# 9. INFORMASI DATA
# ==================================================
with st.expander("Informasi Data dan Keterbatasan Analisis"):

    c1, c2, c3 = st.columns(3)

    c1.metric("Baris Data", f"{len(df):,}")
    c2.metric("ID Pesanan Unik", f"{df['pesanan_id'].nunique():,}")
    c3.metric("Produk", f"{df['nama_produk'].nunique():,}")

    st.write(
        "Periode analisis dimulai September 2026 sesuai awal "
        "operasional Magna Merchandise."
    )

    st.write(
        "Profit belum dihitung karena data HPP dan biaya operasional "
        "belum tersedia."
    )

    st.write(
        "Analisis stok dan tingkat cacat produk belum ditampilkan "
        "karena data pendukung belum tersedia."
    )

st.markdown("---")
st.caption("Magna Merchandise | Business Intelligence Dashboard")
