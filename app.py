
import streamlit as st
import pandas as pd
import plotly.express as px

# ================== KONFIGURASI ==================
st.set_page_config(
    page_title="Magna Merchandise",
    page_icon="📊",
    layout="wide"
)

st.markdown("""
<style>
.block-container {
    max-width: 1400px;
    padding: 1.5rem 2rem;
}
[data-testid="stSidebar"] {background:#F3F3ED;}
h1,h2,h3 {color:#35483D;}
.kpi {
    background:#F3F3ED;
    padding:17px;
    border-radius:9px;
    border-bottom:3px solid #81977D;
    min-height:100px;
}
.kpi p {color:#777;margin:0;font-size:13px;}
.kpi h3 {margin:8px 0 0;color:#35483D;font-size:23px;}
.section {
    font-size:19px;
    font-weight:700;
    color:#35483D;
    margin:12px 0;
}
hr {border-color:#E8E7DF;}
</style>
""", unsafe_allow_html=True)


# ================== DATA ==================
FILE = "Data_Warehouse_Magna_DW_Ringkas.xlsx"

@st.cache_data
def load_data():
    f = pd.read_excel(FILE, sheet_name="Tabel_Fakta")
    p = pd.read_excel(FILE, sheet_name="dimensi_produk")
    c = pd.read_excel(FILE, sheet_name="dimensi_pelanggan")
    w = pd.read_excel(FILE, sheet_name="dimensi_waktu")
    s = pd.read_excel(FILE, sheet_name="dimensi_status")

    for t in [f, w]:
        t["waktu_id"] = t["waktu_id"].astype(str).str.replace(
            ".0", "", regex=False
        )

    df = f.merge(
        p[["produk_id","nama_produk","kategori_produk"]],
        on="produk_id", how="left"
    ).merge(
        c[["pelanggan_id","nama_pelanggan","kota"]],
        on="pelanggan_id", how="left"
    ).merge(
        w[["waktu_id","tanggal"]],
        on="waktu_id", how="left"
    ).merge(
        s[["status_id","nama_status"]],
        on="status_id", how="left"
    )

    df["tanggal"] = pd.to_datetime(df["tanggal"], errors="coerce")

    for col in ["qty","harga_satuan","total_harga"]:
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)

    df = df[df["tanggal"] >= "2026-09-01"].copy()
    df["periode"] = df["tanggal"].dt.strftime("%Y-%m")
    return df


try:
    df = load_data()
except Exception as e:
    st.error(f"Data tidak berhasil dimuat: {e}")
    st.stop()

if df.empty:
    st.warning("Data transaksi tidak ditemukan.")
    st.stop()


# ================== FILTER ==================
with st.sidebar:
    st.markdown("## 🔎 Filter Data")
    st.caption("Magna Merchandise")
    st.divider()

    periode = st.selectbox(
        "Periode",
        ["Semua"] + sorted(df["periode"].dropna().unique())
    )
    status = st.selectbox(
        "Status Pesanan",
        ["Semua"] + sorted(df["nama_status"].dropna().unique())
    )
    kategori = st.selectbox(
        "Kategori Produk",
        ["Semua"] + sorted(df["kategori_produk"].dropna().unique())
    )
    kota = st.selectbox(
        "Kota Pelanggan",
        ["Semua"] + sorted(df["kota"].dropna().unique())
    )

data = df.copy()

if periode != "Semua":
    data = data[data["periode"] == periode]
if status != "Semua":
    data = data[data["nama_status"] == status]
if kategori != "Semua":
    data = data[data["kategori_produk"] == kategori]
if kota != "Semua":
    data = data[data["kota"] == kota]

if data.empty:
    st.warning("Tidak ada data sesuai filter.")
    st.stop()


# ================== FUNGSI ==================
def rp(x):
    return "Rp " + f"{x:,.0f}".replace(",", ".")

def grafik(fig, tinggi=320):
    fig.update_layout(
        template="simple_white",
        height=tinggi,
        margin=dict(l=10, r=20, t=55, b=25),
        font=dict(color="#555B52", size=11),
        title=dict(font=dict(size=16, color="#35483D")),
        showlegend=False
    )
    fig.update_xaxes(showgrid=True, gridcolor="#ECEDE7")
    fig.update_yaxes(showgrid=False)
    return fig

def judul(teks):
    st.markdown(f'<div class="section">{teks}</div>',
                unsafe_allow_html=True)


# ================== STATUS PESANAN ==================
status_text = data["nama_status"].astype(str).str.lower()

batal = status_text.str.contains("batal|cancel", na=False)
selesai = status_text.str.contains(
    "selesai|terkirim|diterima", na=False
)

valid = data[~batal]
selesai_data = data[selesai]
proses_data = data[~(batal | selesai)]

total_pesanan = data["pesanan_id"].nunique()
pesanan_valid = valid["pesanan_id"].nunique()
omset = selesai_data["total_harga"].sum()
nilai_proses = proses_data["total_harga"].sum()


# ================== HEADER ==================
st.title("Magna Merchandise")
st.caption("Business Intelligence Dashboard")
st.markdown(
    "Monitoring penjualan, produk, pelanggan, dan status pesanan."
)
st.divider()


# ================== KPI ==================
judul("Ringkasan Kinerja")

k1, k2, k3, k4 = st.columns(4)

with k1:
    st.markdown(f'<div class="kpi"><p>Total Pesanan</p><h3>{total_pesanan:,}</h3></div>',
                unsafe_allow_html=True)
with k2:
    st.markdown(f'<div class="kpi"><p>Pesanan Valid</p><h3>{pesanan_valid:,}</h3></div>',
                unsafe_allow_html=True)
with k3:
    st.markdown(f'<div class="kpi"><p>Omset Selesai</p><h3>{rp(omset)}</h3></div>',
                unsafe_allow_html=True)
with k4:
    st.markdown(f'<div class="kpi"><p>Nilai Pesanan Proses</p><h3>{rp(nilai_proses)}</h3></div>',
                unsafe_allow_html=True)

st.write("")


# ================== TREN DAN STATUS ==================
kiri, kanan = st.columns([1.5, 1])

with kiri:
    judul("Tren Omset Bulanan")
    tren = selesai_data.groupby(
        "periode", as_index=False
    )["total_harga"].sum().sort_values("periode")

    if not tren.empty:
        fig = px.line(
            tren, x="periode", y="total_harga",
            markers=True,
            labels={"periode":"Bulan","total_harga":"Omset"}
        )
        fig.update_traces(
            line_color="#81977D",
            line_width=3,
            marker_size=8
        )
        fig.update_yaxes(tickprefix="Rp ", tickformat=",.0f")
        st.plotly_chart(grafik(fig), use_container_width=True,
                        config={"displayModeBar":False})
    else:
        st.info("Belum ada pesanan selesai.")

with kanan:
    judul("Status Pesanan")
    status_data = data.groupby(
        "nama_status", as_index=False
    )["pesanan_id"].nunique()

    fig = px.bar(
        status_data, x="pesanan_id", y="nama_status",
        orientation="h", text="pesanan_id",
        labels={"pesanan_id":"Jumlah Pesanan",
                "nama_status":"Status"},
        color_discrete_sequence=["#B58A68"]
    )
    fig.update_traces(textposition="outside")
    st.plotly_chart(grafik(fig), use_container_width=True,
                    config={"displayModeBar":False})


st.divider()


# ================== PRODUK DAN KATEGORI ==================
kiri, kanan = st.columns([1.5, 1])

with kiri:
    judul("10 Produk Terlaris")
    produk = valid.groupby(
        "nama_produk", as_index=False
    )["qty"].sum().nlargest(10, "qty")

    produk["label"] = produk["nama_produk"].str.slice(0, 30)
    produk = produk.sort_values("qty")

    fig = px.bar(
        produk, x="qty", y="label",
        orientation="h", text="qty",
        labels={"qty":"Jumlah Terjual","label":"Produk"},
        color_discrete_sequence=["#81977D"]
    )
    fig.update_traces(textposition="outside")
    st.plotly_chart(grafik(fig, 400), use_container_width=True,
                    config={"displayModeBar":False})

with kanan:
    judul("Penjualan per Kategori")
    kat = valid.groupby(
        "kategori_produk", as_index=False
    )["total_harga"].sum().sort_values("total_harga")

    fig = px.bar(
        kat, x="total_harga", y="kategori_produk",
        orientation="h",
        labels={"total_harga":"Penjualan","kategori_produk":"Kategori"},
        color_discrete_sequence=["#A8B69B"]
    )
    fig.update_xaxes(tickprefix="Rp ", tickformat=",.0f")
    st.plotly_chart(grafik(fig, 400), use_container_width=True,
                    config={"displayModeBar":False})


st.divider()


# ================== PELANGGAN ==================
judul("Sebaran Pelanggan")

kiri, kanan = st.columns([1, 1])

with kiri:
    kota_data = valid.groupby(
        "kota", as_index=False
    )["pesanan_id"].nunique().sort_values("pesanan_id")

    fig = px.bar(
        kota_data, x="pesanan_id", y="kota",
        orientation="h", text="pesanan_id",
        labels={"pesanan_id":"Jumlah Pesanan","kota":"Kota"},
        color_discrete_sequence=["#B58A68"]
    )
    fig.update_traces(textposition="outside")
    st.plotly_chart(grafik(fig, 320), use_container_width=True,
                    config={"displayModeBar":False})

with kanan:
    pelanggan = valid.groupby(
        "nama_pelanggan", as_index=False
    ).agg(
        jumlah_pesanan=("pesanan_id","nunique"),
        total_belanja=("total_harga","sum")
    ).sort_values("total_belanja", ascending=False).head(10)

    st.dataframe(
        pelanggan.rename(columns={
            "nama_pelanggan":"Pelanggan",
            "jumlah_pesanan":"Pesanan",
            "total_belanja":"Total Belanja"
        }),
        use_container_width=True,
        hide_index=True
    )


st.divider()


# ================== DETAIL TRANSAKSI ==================
judul("Detail Transaksi")

cari = st.text_input(
    "Cari transaksi",
    placeholder="Masukkan ID pesanan, nama pelanggan, atau produk..."
)

tabel = data.copy()

if cari:
    mask = (
        tabel["pesanan_id"].astype(str).str.contains(cari, case=False, na=False)
        | tabel["nama_pelanggan"].astype(str).str.contains(cari, case=False, na=False)
        | tabel["nama_produk"].astype(str).str.contains(cari, case=False, na=False)
    )
    tabel = tabel[mask]

kolom = [
    "pesanan_id", "tanggal", "nama_pelanggan", "kota",
    "nama_produk", "kategori_produk", "qty",
    "harga_satuan", "total_harga", "nama_status"
]

tampil = tabel[kolom].copy()
tampil["tanggal"] = tampil["tanggal"].dt.strftime("%d-%m-%Y")

tampil.columns = [
    "ID Pesanan", "Tanggal", "Pelanggan", "Kota",
    "Produk", "Kategori", "Jumlah", "Harga Satuan",
    "Total Harga", "Status"
]

st.dataframe(tampil, use_container_width=True, hide_index=True)

st.download_button(
    "⬇ Unduh Data Transaksi",
    tampil.to_csv(index=False).encode("utf-8-sig"),
    "Data_Transaksi_Magna.csv",
    "text/csv"
)


# ================== CATATAN ==================
with st.expander("Keterangan Data"):
    st.write(f"Jumlah baris transaksi: {len(df)}")
    st.write(f"ID pesanan unik: {df['pesanan_id'].nunique()}")
    st.write("Periode analisis dimulai September 2026.")
    st.write("Profit belum dihitung karena data HPP dan biaya operasional belum tersedia.")
    st.write("Analisis stok belum ditampilkan karena data stok belum tersedia.")

st.caption("Magna Merchandise | Business Intelligence")
