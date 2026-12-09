
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st


# ============================================================
# 1. KONFIGURASI HALAMAN
# ============================================================

st.set_page_config(
    page_title="Magna Merchandise | Business Intelligence",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)


# ============================================================
# 2. CUSTOM CSS
# ============================================================

st.markdown(
    """
    <style>

    /* Background utama */
    .stApp {
        background-color: #F4F7FB;
    }

    /* Area konten */
    .block-container {
        padding-top: 1.5rem;
        padding-bottom: 2rem;
        max-width: 1500px;
    }

    /* Header dashboard */
    .header-box {
        background: linear-gradient(120deg, #142D4E, #245B87, #397DA8);
        padding: 28px 32px;
        border-radius: 16px;
        margin-bottom: 24px;
        box-shadow: 0 5px 15px rgba(20, 45, 78, 0.12);
    }

    .header-box h1 {
        color: white;
        font-size: 27px;
        font-weight: 750;
        margin: 0;
    }

    .header-box p {
        color: #DCEAF5;
        font-size: 14px;
        margin-top: 8px;
        margin-bottom: 0;
    }

    /* KPI Cards */
    div[data-testid="stMetric"] {
        background: white;
        border: 1px solid #E2E8F0;
        border-left: 4px solid #2E75B6;
        padding: 17px 18px;
        border-radius: 12px;
        box-shadow: 0 3px 10px rgba(15, 23, 42, 0.04);
        min-height: 112px;
    }

    div[data-testid="stMetricLabel"] {
        color: #64748B;
        font-size: 13px;
        font-weight: 600;
    }

    div[data-testid="stMetricValue"] {
        color: #142D4E;
        font-size: 25px;
        font-weight: 750;
    }

    div[data-testid="stMetricDelta"] {
        font-size: 12px;
    }

    /* Sidebar */
    section[data-testid="stSidebar"] {
        background-color: #FFFFFF;
        border-right: 1px solid #E2E8F0;
    }

    /* Subheader */
    h2, h3 {
        color: #142D4E;
        font-weight: 700;
    }

    /* Tabs */
    button[data-baseweb="tab"] {
        font-weight: 600;
        font-size: 14px;
    }

    /* Divider */
    hr {
        border-color: #E2E8F0;
    }

    /* Informasi kecil */
    .info-text {
        color: #64748B;
        font-size: 12px;
    }

    </style>
    """,
    unsafe_allow_html=True
)


# ============================================================
# 3. HEADER DASHBOARD
# ============================================================

st.markdown(
    """
    <div class="header-box">
        <h1>📊 Magna Merchandise</h1>
        <p>
            BUSINESS INTELLIGENCE DASHBOARD
            <br>
            Monitoring Penjualan, Omzet, Produk Terlaris,
            dan Sebaran Pelanggan
        </p>
    </div>
    """,
    unsafe_allow_html=True
)


# ============================================================
# 4. FUNGSI BANTUAN
# ============================================================

def format_rp(nilai):
    """Mengubah angka menjadi format Rupiah."""

    return f"Rp {nilai:,.0f}".replace(",", ".")


def ringkas_teks(teks, maks=34):
    """Meringkas teks yang terlalu panjang."""

    teks = str(teks).replace("\n", " ").strip()

    if len(teks) <= maks:
        return teks

    return teks[:maks - 3] + "..."


def normalisasi_id(data, kolom, panjang=None):
    """Menyamakan format ID untuk proses penggabungan tabel."""

    hasil = (
        data[kolom]
        .astype("string")
        .str.strip()
        .str.replace(r"\.0$", "", regex=True)
    )

    hasil = hasil.replace("", pd.NA)

    if panjang is not None:
        hasil = hasil.str.zfill(panjang)

    data[kolom] = hasil

    return data


def format_bulan(bulan, tahun):
    """Membuat nama periode dalam bahasa Indonesia."""

    nama_bulan = {
        1: "Januari",
        2: "Februari",
        3: "Maret",
        4: "April",
        5: "Mei",
        6: "Juni",
        7: "Juli",
        8: "Agustus",
        9: "September",
        10: "Oktober",
        11: "November",
        12: "Desember"
    }

    return f"{nama_bulan[int(bulan)]} {int(tahun)}"


# ============================================================
# 5. LOAD DATA DARI EXCEL
# ============================================================

DATA_FILE = "Data_Warehouse_Magna_DW_Ringkas.xlsx"


@st.cache_data
def load_data(file_path):

    # --------------------------------------------------------
    # A. MEMBACA SELURUH TABEL
    # --------------------------------------------------------

    fakta = pd.read_excel(
        file_path,
        sheet_name="Tabel_Fakta"
    )

    d_produk = pd.read_excel(
        file_path,
        sheet_name="dimensi_produk"
    )

    d_pelanggan = pd.read_excel(
        file_path,
        sheet_name="dimensi_pelanggan"
    )

    d_waktu = pd.read_excel(
        file_path,
        sheet_name="dimensi_waktu"
    )

    d_status = pd.read_excel(
        file_path,
        sheet_name="dimensi_status"
    )

    # --------------------------------------------------------
    # B. VALIDASI KOLOM
    # --------------------------------------------------------

    kebutuhan = {
        "Tabel_Fakta": [
            "pesanan_id", "produk_id", "pelanggan_id",
            "waktu_id", "status_id", "qty",
            "harga_satuan", "total_harga",
            "jumlah_pesanan", "jumlah_pesanan_valid"
        ],

        "dimensi_produk": [
            "produk_id", "nama_produk", "kategori_produk"
        ],

        "dimensi_pelanggan": [
            "pelanggan_id", "nama_pelanggan", "kota"
        ],

        "dimensi_waktu": [
            "waktu_id", "tanggal", "tahun", "bulan",
            "nama_bulan", "kuartal", "hari"
        ],

        "dimensi_status": [
            "status_id", "kode_status", "nama_status"
        ]
    }

    tabel = {
        "Tabel_Fakta": fakta,
        "dimensi_produk": d_produk,
        "dimensi_pelanggan": d_pelanggan,
        "dimensi_waktu": d_waktu,
        "dimensi_status": d_status
    }

    for nama, kolom_wajib in kebutuhan.items():

        kolom_hilang = [
            kolom for kolom in kolom_wajib
            if kolom not in tabel[nama].columns
        ]

        if kolom_hilang:
            raise ValueError(
                f"Kolom {kolom_hilang} tidak ditemukan "
                f"pada sheet {nama}."
            )

    # --------------------------------------------------------
    # C. MEMBERSIHKAN TABEL FAKTA
    # --------------------------------------------------------

    fakta = fakta.dropna(
        subset=["pesanan_id"]
    ).copy()

    # Normalisasi ID
    for kolom in [
        "pesanan_id",
        "produk_id",
        "pelanggan_id"
    ]:
        fakta = normalisasi_id(fakta, kolom)

    fakta = normalisasi_id(
        fakta,
        "waktu_id",
        panjang=8
    )

    d_produk = normalisasi_id(
        d_produk,
        "produk_id"
    )

    d_pelanggan = normalisasi_id(
        d_pelanggan,
        "pelanggan_id"
    )

    d_waktu = normalisasi_id(
        d_waktu,
        "waktu_id",
        panjang=8
    )

    # Normalisasi ID status
    fakta["status_id"] = pd.to_numeric(
        fakta["status_id"],
        errors="coerce"
    )

    d_status["status_id"] = pd.to_numeric(
        d_status["status_id"],
        errors="coerce"
    )

    # --------------------------------------------------------
    # D. MELENGKAPI DIMENSI WAKTU DI MEMORI
    # --------------------------------------------------------
    # Excel asli tidak diubah.
    # Tanggal yang tidak ditemukan pada dimensi waktu
    # akan dibentuk sementara berdasarkan waktu_id.

    waktu_tersedia = set(
        d_waktu["waktu_id"].dropna()
    )

    waktu_fakta = set(
        fakta["waktu_id"].dropna()
    )

    waktu_hilang = sorted(
        waktu_fakta - waktu_tersedia
    )

    if waktu_hilang:

        tanggal_baru = pd.to_datetime(
            pd.Series(waktu_hilang),
            format="%Y%m%d",
            errors="coerce"
        )

        if tanggal_baru.isna().any():
            raise ValueError(
                "Terdapat waktu_id yang tidak dapat "
                "dikonversi menjadi tanggal."
            )

        nama_bulan = {
            1: "Januari",
            2: "Februari",
            3: "Maret",
            4: "April",
            5: "Mei",
            6: "Juni",
            7: "Juli",
            8: "Agustus",
            9: "September",
            10: "Oktober",
            11: "November",
            12: "Desember"
        }

        nama_hari = {
            0: "Senin",
            1: "Selasa",
            2: "Rabu",
            3: "Kamis",
            4: "Jumat",
            5: "Sabtu",
            6: "Minggu"
        }

        dimensi_baru = pd.DataFrame({
            "waktu_id": waktu_hilang,
            "tanggal": tanggal_baru,
            "tahun": tanggal_baru.dt.year,
            "bulan": tanggal_baru.dt.month,
            "nama_bulan": tanggal_baru.dt.month.map(
                nama_bulan
            ),
            "kuartal": (
                "Q" + tanggal_baru.dt.quarter.astype(str)
            ),
            "hari": tanggal_baru.dt.dayofweek.map(
                nama_hari
            )
        })

        d_waktu = pd.concat(
            [d_waktu, dimensi_baru],
            ignore_index=True
        )

    # --------------------------------------------------------
    # E. MENYAMAKAN FORMAT TANGGAL
    # --------------------------------------------------------

    d_waktu["tanggal"] = pd.to_datetime(
        d_waktu["tanggal"],
        errors="coerce"
    )

    # --------------------------------------------------------
    # F. MENGGABUNGKAN TABEL FAKTA DAN DIMENSI
    # --------------------------------------------------------

    try:

        df = (
            fakta.merge(
                d_produk[
                    [
                        "produk_id",
                        "nama_produk",
                        "kategori_produk"
                    ]
                ],
                on="produk_id",
                how="left",
                validate="many_to_one"
            )

            .merge(
                d_pelanggan[
                    [
                        "pelanggan_id",
                        "nama_pelanggan",
                        "kota"
                    ]
                ],
                on="pelanggan_id",
                how="left",
                validate="many_to_one"
            )

            .merge(
                d_waktu[
                    [
                        "waktu_id",
                        "tanggal",
                        "tahun",
                        "bulan",
                        "nama_bulan",
                        "kuartal",
                        "hari"
                    ]
                ],
                on="waktu_id",
                how="left",
                validate="many_to_one"
            )

            .merge(
                d_status[
                    [
                        "status_id",
                        "kode_status",
                        "nama_status"
                    ]
                ],
                on="status_id",
                how="left",
                validate="many_to_one"
            )
        )

    except pd.errors.MergeError as e:

        raise ValueError(
            "Terdapat ID duplikat pada tabel dimensi "
            "sehingga penggabungan data tidak aman. "
            f"Detail: {e}"
        )

    # --------------------------------------------------------
    # G. KONVERSI TIPE DATA NUMERIK
    # --------------------------------------------------------

    kolom_numerik = [
        "qty",
        "harga_satuan",
        "total_harga",
        "jumlah_pesanan",
        "jumlah_pesanan_valid",
        "status_id"
    ]

    for kolom in kolom_numerik:

        df[kolom] = pd.to_numeric(
            df[kolom],
            errors="coerce"
        ).fillna(0)

    # --------------------------------------------------------
    # H. MEMBERSIHKAN HASIL PENGGABUNGAN
    # --------------------------------------------------------

    df["tanggal"] = pd.to_datetime(
        df["tanggal"],
        errors="coerce"
    )

    df["nama_produk"] = df["nama_produk"].fillna(
        "Produk Tidak Diketahui"
    )

    df["nama_pelanggan"] = df["nama_pelanggan"].fillna(
        "Pelanggan Tidak Diketahui"
    )

    df["nama_status"] = df["nama_status"].fillna(
        "Status Tidak Diketahui"
    )

    df["kategori_produk"] = df["kategori_produk"].fillna(
        "Lainnya"
    )

    df["kota"] = df["kota"].fillna(
        "Tidak Diketahui"
    )

    df["nama_produk_pendek"] = df[
        "nama_produk"
    ].apply(
        lambda x: ringkas_teks(x, 34)
    )

    # --------------------------------------------------------
    # I. VALIDASI HASIL PENGGABUNGAN
    # --------------------------------------------------------

    if df["tanggal"].isna().any():

        raise ValueError(
            "Masih terdapat transaksi yang tidak memiliki "
            "tanggal setelah penggabungan dimensi waktu."
        )

    if len(df) != len(fakta):

        raise ValueError(
            "Jumlah baris berubah setelah penggabungan tabel. "
            "Periksa kembali ID pada tabel dimensi."
        )

    return df


# ============================================================
# 6. MENJALANKAN LOAD DATA
# ============================================================

try:

    df = load_data(DATA_FILE)

except FileNotFoundError:

    st.error(
        f"File `{DATA_FILE}` tidak ditemukan. "
        "Pastikan Excel berada satu folder dengan app.py."
    )

    st.stop()

except Exception as e:

    st.error(
        f"Terjadi kesalahan saat membaca data: {e}"
    )

    st.stop()


# Membuat identitas periode bulan dan tahun
df["periode_key"] = df["tanggal"].dt.strftime("%Y-%m")

df["periode_label"] = df.apply(
    lambda row: format_bulan(
        row["tanggal"].month,
        row["tanggal"].year
    ),
    axis=1
)


# ============================================================
# 7. SIDEBAR FILTER
# ============================================================

with st.sidebar:

    st.markdown("## 🎛️ Filter Dashboard")

    st.caption(
        "Pilih kategori data untuk menyesuaikan hasil analisis."
    )

    st.divider()

    periode_data = (
        df[["periode_key", "periode_label"]]
        .drop_duplicates()
        .sort_values("periode_key")
    )

    pilihan_periode = {
        row["periode_label"]: row["periode_key"]
        for _, row in periode_data.iterrows()
    }

    periode_opsi = [
        "Semua Periode"
    ] + list(pilihan_periode.keys())

    status_opsi = [
        "Semua"
    ] + sorted(
        df["nama_status"].dropna().unique().tolist()
    )

    kategori_opsi = [
        "Semua"
    ] + sorted(
        df["kategori_produk"].dropna().unique().tolist()
    )

    kota_opsi = [
        "Semua"
    ] + sorted(
        df["kota"].dropna().unique().tolist()
    )

    pilih_bulan = st.selectbox(
        "📅 Periode",
        periode_opsi
    )

    pilih_status = st.selectbox(
        "📌 Status Pesanan",
        status_opsi
    )

    pilih_kategori = st.selectbox(
        "🏷️ Kategori Produk",
        kategori_opsi
    )

    pilih_kota = st.selectbox(
        "🏙️ Kota Pelanggan",
        kota_opsi
    )

    st.divider()

    st.caption(
        f"Total data sumber: {len(df):,} baris"
    )

    st.caption(
        f"ID pesanan unik: {df['pesanan_id'].nunique():,}"
    )

    if st.button(
        "🔄 Reset Cache Data",
        use_container_width=True
    ):

        st.cache_data.clear()
        st.rerun()


# ============================================================
# 8. FILTER DATA
# ============================================================

df_f = df.copy()

if pilih_bulan != "Semua Periode":

    periode_terpilih = pilihan_periode[pilih_bulan]

    df_f = df_f[
        df_f["periode_key"] == periode_terpilih
    ]

if pilih_status != "Semua":

    df_f = df_f[
        df_f["nama_status"] == pilih_status
    ]

if pilih_kategori != "Semua":

    df_f = df_f[
        df_f["kategori_produk"] == pilih_kategori
    ]

if pilih_kota != "Semua":

    df_f = df_f[
        df_f["kota"] == pilih_kota
    ]


# ============================================================
# 9. VALIDASI FILTER
# ============================================================

if df_f.empty:

    st.warning(
        "Tidak ada data yang cocok dengan kombinasi filter."
    )

    st.stop()


# ============================================================
# 10. PERHITUNGAN KPI
# ============================================================

# Menghitung ID pesanan unik
total_pesanan = df_f[
    "pesanan_id"
].nunique()


# Pesanan valid berdasarkan indikator pada Tabel_Fakta
df_valid = df_f[
    df_f["jumlah_pesanan_valid"] == 1
].copy()

pesanan_valid = df_valid[
    "pesanan_id"
].nunique()


# Pesanan selesai
df_selesai = df_f[
    df_f["status_id"] == 4
]

pesanan_selesai = df_selesai[
    "pesanan_id"
].nunique()


# Pesanan cancel
df_cancel = df_f[
    df_f["status_id"] == 5
]

pesanan_cancel = df_cancel[
    "pesanan_id"
].nunique()


# Omzet selesai / lunas
omset_selesai = df_selesai[
    "total_harga"
].sum()


# Nilai pesanan dalam tahap DP, proses, dan finish produksi
df_pipeline = df_f[
    df_f["status_id"].isin([1, 2, 3])
]

nilai_dp_proses = df_pipeline[
    "total_harga"
].sum()


# Tingkat keberhasilan pesanan
tingkat_sukses = (
    pesanan_valid / total_pesanan * 100
    if total_pesanan > 0
    else 0
)


# Persentase cancel
persentase_cancel = (
    pesanan_cancel / total_pesanan * 100
    if total_pesanan > 0
    else 0
)


# ============================================================
# 11. KPI CARDS
# ============================================================

st.markdown("### 📌 Ringkasan Performa Penjualan")

k1, k2, k3, k4 = st.columns(4)

k1.metric(
    "Total Pesanan",
    f"{total_pesanan:,}",
    f"{pesanan_valid:,} pesanan valid"
)

k2.metric(
    "Omzet Selesai",
    format_rp(omset_selesai),
    f"{pesanan_selesai:,} pesanan lunas"
)

k3.metric(
    "Pipeline DP / Proses",
    format_rp(nilai_dp_proses),
    "Nilai pesanan belum lunas"
)

k4.metric(
    "Pesanan Cancel",
    f"{pesanan_cancel:,}",
    f"{persentase_cancel:.1f}% dari total"
)

st.caption(
    f"Tingkat pesanan valid: {tingkat_sukses:.1f}%"
)

st.write("")


# ============================================================
# 12. TABS DASHBOARD
# ============================================================

tab1, tab2, tab3 = st.tabs(
    [
        "📈 Executive Summary",
        "🏆 Produk & Kategori",
        "👥 Pelanggan & Transaksi"
    ]
)


# ============================================================
# TAB 1: EXECUTIVE SUMMARY
# ============================================================

with tab1:

    st.markdown("### 📈 Executive Summary")

    st.caption(
        "Gambaran umum perkembangan penjualan dan status pesanan."
    )

    col_a, col_b = st.columns(
        [1.5, 1]
    )

    # --------------------------------------------------------
    # A. TREN OMZET DAN PESANAN
    # --------------------------------------------------------

    with col_a:

        st.subheader(
            "Tren Omzet dan Volume Pesanan"
        )

        data_tren = df_f.copy()

        data_tren["omzet_selesai"] = (
            data_tren["total_harga"]
            .where(data_tren["status_id"] == 4, 0)
        )

        tren = (
            data_tren.groupby(
                ["periode_key", "periode_label"],
                as_index=False
            )
            .agg(
                total_pesanan=(
                    "pesanan_id",
                    "nunique"
                ),

                omset_selesai=(
                    "omzet_selesai",
                    "sum"
                )
            )
            .sort_values("periode_key")
        )

        fig_tren = go.Figure()

        fig_tren.add_trace(
            go.Bar(
                x=tren["periode_label"],
                y=tren["omset_selesai"],
                name="Omzet Selesai",
                marker_color="#245B87",
                text=[
                    format_rp(v)
                    for v in tren["omset_selesai"]
                ],
                textposition="outside",
                hovertemplate=(
                    "%{x}<br>"
                    "Omzet: Rp %{y:,.0f}"
                    "<extra></extra>"
                )
            )
        )

        fig_tren.add_trace(
            go.Scatter(
                x=tren["periode_label"],
                y=tren["total_pesanan"],
                name="Jumlah Pesanan",
                mode="lines+markers+text",
                text=[
                    f"{int(v)} pesanan"
                    for v in tren["total_pesanan"]
                ],
                textposition="top center",
                line=dict(
                    color="#F59E0B",
                    width=3
                ),
                marker=dict(size=8),
                yaxis="y2"
            )
        )

        fig_tren.update_layout(
            height=400,
            margin=dict(
                l=15,
                r=15,
                t=45,
                b=15
            ),

            plot_bgcolor="white",
            paper_bgcolor="white",

            legend=dict(
                orientation="h",
                yanchor="bottom",
                y=1.02,
                xanchor="right",
                x=1
            ),

            yaxis=dict(
                title="Omzet (Rp)",
                showgrid=True,
                gridcolor="#E8EDF3",
                zeroline=False
            ),

            yaxis2=dict(
                title="Jumlah Pesanan",
                overlaying="y",
                side="right",
                showgrid=False,
                zeroline=False
            ),

            font=dict(
                color="#334155",
                family="Arial"
            )
        )

        st.plotly_chart(
            fig_tren,
            use_container_width=True,
            config={"displayModeBar": False}
        )

    # --------------------------------------------------------
    # B. KOMPOSISI STATUS PESANAN
    # --------------------------------------------------------

    with col_b:

        st.subheader(
            "Komposisi Status Pesanan"
        )

        rekap_status = (
            df_f.groupby(
                "nama_status",
                as_index=False
            )
            .agg(
                jumlah_pesanan=(
                    "pesanan_id",
                    "nunique"
                )
            )
        )

        warna_status = {
            "Selesai": "#10B981",
            "DP": "#F59E0B",
            "Proses": "#3B82F6",
            "Finish produksi": "#6366F1",
            "Cancel": "#EF4444"
        }

        fig_pie = px.pie(
            rekap_status,
            names="nama_status",
            values="jumlah_pesanan",
            hole=0.55,
            color="nama_status",
            color_discrete_map=warna_status
        )

        fig_pie.update_traces(
            textposition="inside",
            textinfo="percent+value",
            marker=dict(
                line=dict(
                    color="white",
                    width=2
                )
            )
        )

        fig_pie.update_layout(
            height=400,
            margin=dict(
                l=10,
                r=10,
                t=45,
                b=25
            ),
            paper_bgcolor="white",
            legend=dict(
                orientation="h",
                yanchor="bottom",
                y=-0.15,
                xanchor="center",
                x=0.5
            ),
            font=dict(
                color="#334155"
            )
        )

        st.plotly_chart(
            fig_pie,
            use_container_width=True,
            config={"displayModeBar": False}
        )

    st.divider()

    # --------------------------------------------------------
    # C. INFORMASI TAMBAHAN
    # --------------------------------------------------------

    st.subheader(
        "📋 Ringkasan Status Pesanan"
    )

    tabel_status = (
        df_f.groupby(
            "nama_status",
            as_index=False
        )
        .agg(
            jumlah_pesanan=(
                "pesanan_id",
                "nunique"
            ),

            total_qty=(
                "qty",
                "sum"
            ),

            total_nilai=(
                "total_harga",
                "sum"
            )
        )
        .sort_values(
            "jumlah_pesanan",
            ascending=False
        )
    )

    tabel_status["total_nilai"] = (
        tabel_status["total_nilai"]
        .apply(format_rp)
    )

    tabel_status.columns = [
        "Status Pesanan",
        "Jumlah Pesanan",
        "Total Unit",
        "Nilai Transaksi"
    ]

    st.dataframe(
        tabel_status,
        use_container_width=True,
        hide_index=True
    )


# ============================================================
# TAB 2: PRODUK DAN KATEGORI
# ============================================================

with tab2:

    st.markdown("### 🏆 Analisis Produk & Kategori")

    st.caption(
        "Menampilkan produk dengan kuantitas penjualan "
        "tertinggi serta kontribusi setiap kategori."
    )

    df_valid_produk = df_f[
        df_f["jumlah_pesanan_valid"] == 1
    ].copy()

    if df_valid_produk.empty:

        st.info(
            "Tidak terdapat pesanan valid pada filter ini."
        )

    else:

        col_c, col_d = st.columns(
            [1.35, 1]
        )

        # ----------------------------------------------------
        # A. TOP 10 PRODUK TERLARIS
        # ----------------------------------------------------

        with col_c:

            st.subheader(
                "Top 10 Produk Terlaris"
            )

            top_produk = (
                df_valid_produk.groupby(
                    [
                        "produk_id",
                        "nama_produk",
                        "nama_produk_pendek"
                    ],
                    as_index=False
                )
                .agg(
                    total_qty=(
                        "qty",
                        "sum"
                    ),

                    omset_valid=(
                        "total_harga",
                        "sum"
                    )
                )

                # Terlaris berdasarkan kuantitas,
                # omzet menjadi urutan kedua.
                .sort_values(
                    [
                        "total_qty",
                        "omset_valid"
                    ],
                    ascending=[
                        False,
                        False
                    ]
                )
                .head(10)
            )

            top_plot = top_produk.sort_values(
                "total_qty",
                ascending=True
            )

            fig_top = px.bar(
                top_plot,
                x="total_qty",
                y="nama_produk_pendek",
                orientation="h",

                hover_data={
                    "nama_produk": True,
                    "total_qty": ":,.0f",
                    "omset_valid": ":,.0f",
                    "nama_produk_pendek": False
                },

                text=[
                    f"{int(v)} unit"
                    for v in top_plot["total_qty"]
                ],

                labels={
                    "total_qty": "Jumlah Terjual (Unit)",
                    "nama_produk_pendek": "",
                    "nama_produk": "Nama Produk",
                    "omset_valid": "Omzet"
                },

                color_discrete_sequence=[
                    "#2E75B6"
                ]
            )

            fig_top.update_traces(
                textposition="outside",
                cliponaxis=False
            )

            fig_top.update_layout(
                height=430,
                margin=dict(
                    l=10,
                    r=60,
                    t=20,
                    b=15
                ),
                plot_bgcolor="white",
                paper_bgcolor="white",
                xaxis=dict(
                    showgrid=True,
                    gridcolor="#E8EDF3",
                    title="Jumlah Terjual (Unit)"
                ),
                font=dict(
                    color="#334155"
                )
            )

            st.plotly_chart(
                fig_top,
                use_container_width=True,
                config={"displayModeBar": False}
            )

        # ----------------------------------------------------
        # B. KONTRIBUSI OMZET PER KATEGORI
        # ----------------------------------------------------

        with col_d:

            st.subheader(
                "Kontribusi Omzet per Kategori"
            )

            rekap_kat = (
                df_valid_produk.groupby(
                    "kategori_produk",
                    as_index=False
                )
                .agg(
                    jumlah_pesanan=(
                        "pesanan_id",
                        "nunique"
                    ),

                    total_qty=(
                        "qty",
                        "sum"
                    ),

                    omset_valid=(
                        "total_harga",
                        "sum"
                    )
                )
                .sort_values(
                    "omset_valid",
                    ascending=False
                )
            )

            fig_kat = px.bar(
                rekap_kat,
                x="kategori_produk",
                y="omset_valid",
                text=[
                    format_rp(v)
                    for v in rekap_kat["omset_valid"]
                ],

                labels={
                    "kategori_produk": "Kategori",
                    "omset_valid": "Omzet Valid (Rp)"
                },

                color="kategori_produk",
                color_discrete_sequence=(
                    px.colors.qualitative.Prism
                )
            )

            fig_kat.update_traces(
                textposition="outside",
                showlegend=False,
                cliponaxis=False
            )

            fig_kat.update_layout(
                height=430,
                margin=dict(
                    l=10,
                    r=15,
                    t=25,
                    b=15
                ),
                plot_bgcolor="white",
                paper_bgcolor="white",
                yaxis=dict(
                    showgrid=True,
                    gridcolor="#E8EDF3"
                ),
                font=dict(
                    color="#334155"
                )
            )

            st.plotly_chart(
                fig_kat,
                use_container_width=True,
                config={"displayModeBar": False}
            )

        # ----------------------------------------------------
        # C. TABEL PRODUK
        # ----------------------------------------------------

        st.divider()

        st.subheader(
            "📦 Detail Performa Produk"
        )

        tabel_produk = top_produk.copy()

        tabel_produk["omset_valid"] = (
            tabel_produk["omset_valid"]
            .apply(format_rp)
        )

        tabel_produk = tabel_produk[
            [
                "produk_id",
                "nama_produk",
                "total_qty",
                "omset_valid"
            ]
        ]

        tabel_produk.columns = [
            "ID Produk",
            "Nama Produk",
            "Total Terjual (Unit)",
            "Omzet Valid"
        ]

        st.dataframe(
            tabel_produk,
            use_container_width=True,
            hide_index=True
        )


# ============================================================
# TAB 3: PELANGGAN DAN DETAIL TRANSAKSI
# ============================================================

with tab3:

    st.markdown(
        "### 👥 Analisis Pelanggan & Transaksi"
    )

    st.caption(
        "Menampilkan sebaran omzet pelanggan berdasarkan kota "
        "dan informasi transaksi penjualan."
    )

    df_valid_pel = df_f[
        df_f["jumlah_pesanan_valid"] == 1
    ].copy()

    col_e, col_f = st.columns(
        [1, 1.2]
    )

    # --------------------------------------------------------
    # A. SEBARAN OMZET PER KOTA
    # --------------------------------------------------------

    with col_e:

        st.subheader(
            "Sebaran Omzet Valid per Kota"
        )

        if df_valid_pel.empty:

            st.info(
                "Tidak ada data pelanggan valid."
            )

        else:

            rekap_kota = (
                df_valid_pel.groupby(
                    "kota",
                    as_index=False
                )
                .agg(
                    pesanan=(
                        "pesanan_id",
                        "nunique"
                    ),

                    omset=(
                        "total_harga",
                        "sum"
                    )
                )
                .sort_values(
                    "omset",
                    ascending=True
                )
            )

            fig_kota = px.bar(
                rekap_kota,
                x="omset",
                y="kota",
                orientation="h",

                text=[
                    format_rp(v)
                    for v in rekap_kota["omset"]
                ],

                labels={
                    "omset": "Omzet Valid (Rp)",
                    "kota": ""
                },

                color_discrete_sequence=[
                    "#10B981"
                ]
            )

            fig_kota.update_traces(
                textposition="outside",
                cliponaxis=False
            )

            fig_kota.update_layout(
                height=350,
                margin=dict(
                    l=10,
                    r=65,
                    t=25,
                    b=15
                ),
                plot_bgcolor="white",
                paper_bgcolor="white",
                xaxis=dict(
                    showgrid=True,
                    gridcolor="#E8EDF3"
                ),
                font=dict(
                    color="#334155"
                )
            )

            st.plotly_chart(
                fig_kota,
                use_container_width=True,
                config={"displayModeBar": False}
            )

    # --------------------------------------------------------
    # B. PELANGGAN TERATAS
    # --------------------------------------------------------

    with col_f:

        st.subheader(
            "Pelanggan Teratas"
        )

        if df_valid_pel.empty:

            st.info(
                "Tidak ada data pelanggan valid."
            )

        else:

            rekap_pel = (
                df_valid_pel.groupby(
                    [
                        "pelanggan_id",
                        "nama_pelanggan",
                        "kota"
                    ],
                    as_index=False
                )
                .agg(
                    total_pesanan=(
                        "pesanan_id",
                        "nunique"
                    ),

                    total_qty=(
                        "qty",
                        "sum"
                    ),

                    omset=(
                        "total_harga",
                        "sum"
                    )
                )
                .sort_values(
                    "omset",
                    ascending=False
                )
            )

            rekap_pel_tampil = rekap_pel.copy()

            rekap_pel_tampil["omset"] = (
                rekap_pel_tampil["omset"]
                .apply(format_rp)
            )

            rekap_pel_tampil.columns = [
                "ID Pelanggan",
                "Nama Pelanggan",
                "Kota",
                "Total Pesanan",
                "Total Unit",
                "Omzet"
            ]

            st.dataframe(
                rekap_pel_tampil,
                use_container_width=True,
                hide_index=True,
                height=350
            )

    # --------------------------------------------------------
    # C. DETAIL TRANSAKSI
    # --------------------------------------------------------

    st.divider()

    st.subheader(
        "📋 Tabel Detail Transaksi"
    )

    cari = st.text_input(
        "🔍 Cari ID Pesanan, Pelanggan, atau Nama Produk",
        placeholder="Masukkan kata kunci pencarian..."
    )

    df_tabel = df_f.copy()

    if cari:

        mask = (
            df_tabel["pesanan_id"]
            .astype(str)
            .str.contains(
                cari,
                case=False,
                na=False
            )

            |

            df_tabel["nama_pelanggan"]
            .astype(str)
            .str.contains(
                cari,
                case=False,
                na=False
            )

            |

            df_tabel["nama_produk"]
            .astype(str)
            .str.contains(
                cari,
                case=False,
                na=False
            )
        )

        df_tabel = df_tabel[mask]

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

    df_tabel = df_tabel[
        kolom_tampil
    ].sort_values(
        "tanggal",
        ascending=False
    )

    st.caption(
        f"Menampilkan {len(df_tabel):,} baris transaksi."
    )

    st.dataframe(
        df_tabel,
        use_container_width=True,
        hide_index=True,
        height=420,

        column_config={

            "tanggal": st.column_config.DateColumn(
                "Tanggal",
                format="DD/MM/YYYY"
            ),

            "harga_satuan": st.column_config.NumberColumn(
                "Harga Satuan",
                format="Rp %.0f"
            ),

            "total_harga": st.column_config.NumberColumn(
                "Total Harga",
                format="Rp %.0f"
            ),

            "qty": st.column_config.NumberColumn(
                "Kuantitas",
                format="%d"
            )
        }
    )

    # --------------------------------------------------------
    # D. DOWNLOAD DATA CSV
    # --------------------------------------------------------

    csv_export = df_tabel.to_csv(
        index=False
    ).encode("utf-8-sig")

    st.download_button(
        label="⬇️ Unduh Data Terfilter (CSV)",
        data=csv_export,
        file_name="laporan_penjualan_magna.csv",
        mime="text/csv",
        use_container_width=True
    )


# ============================================================
# 13. FOOTER
# ============================================================

st.divider()

st.markdown(
    """
    <div style="
        text-align:center;
        color:#64748B;
        font-size:12px;
        padding:10px;
    ">
        <b>MAGNA MERCHANDISE — BUSINESS INTELLIGENCE DASHBOARD</b>
        <br>
        Data Warehouse & Data Visualization
    </div>
    """,
    unsafe_allow_html=True
)
