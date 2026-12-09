import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

# --- KONFIGURASI HALAMAN ---
st.set_page_config(
    page_title="Magna Merchandise — BI Dashboard",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

# --- CUSTOM CSS AGAR TAMPILAN BERSIH & MODERN ---
st.markdown(
    """
    <style>
    .block-container {
        padding-top: 1.5rem;
        padding-bottom: 2rem;
    }
    div[data-testid="stMetric"] {
        background-color: #F8FAFC;
        border: 1px solid #E2E8F0;
        border-left: 4px solid #1F4E78;
        padding: 14px 18px;
        border-radius: 10px;
        box-shadow: 0 1px 3px rgba(0, 0, 0, 0.04);
    }
    div[data-testid="stMetricLabel"] {
        font-size: 0.85rem;
        color: #475569;
        font-weight: 600;
    }
    div[data-testid="stMetricValue"] {
        font-size: 1.55rem;
        color: #0F172A;
        font-weight: 700;
    }
    .header-box {
        background: linear-gradient(90deg, #1F4E78 0%, #2E75B6 100%);
        padding: 1.2rem 1.6rem;
        border-radius: 12px;
        color: white;
        margin-bottom: 1.2rem;
    }
    .header-box h2 {
        margin: 0;
        font-size: 1.5rem;
        font-weight: 700;
        color: white;
    }
    .header-box p {
        margin: 0.25rem 0 0 0;
        font-size: 0.9rem;
        color: #E2E8F0;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# --- HEADER BANNER ---
st.markdown(
    """
    <div class="header-box">
        <h2>📊 Dashboard Business Intelligence — Magna Merchandise</h2>
        <p>Monitoring Omset, Tren Pesanan, Produk Terlaris, dan Sebaran Pelanggan (Star Schema Data Warehouse)</p>
    </div>
    """,
    unsafe_allow_html=True,
)


# --- FUNGSI BANTUAN ---
def format_rp(nilai):
    return f"Rp {nilai:,.0f}".replace(",", ".")


def ringkas_teks(teks, maks=34):
    teks = str(teks).replace("\n", " ").strip()
    return teks if len(teks) <= maks else teks[: maks - 3] + "..."


# --- LOAD DATA STAR SCHEMA ---
@st.cache_data
def load_data(file_source):
    fakta = pd.read_excel(file_source, sheet_name="Tabel_Fakta")
    d_produk = pd.read_excel(file_source, sheet_name="dimensi_produk")
    d_pelanggan = pd.read_excel(file_source, sheet_name="dimensi_pelanggan")
    d_waktu = pd.read_excel(file_source, sheet_name="dimensi_waktu")
    d_status = pd.read_excel(file_source, sheet_name="dimensi_status")

    fakta = fakta.dropna(subset=["pesanan_id"]).copy()
    fakta["waktu_id"] = fakta["waktu_id"].astype(str).str.replace(".0", "", regex=False)
    d_waktu["waktu_id"] = d_waktu["waktu_id"].astype(str).str.replace(".0", "", regex=False)

    df = (
        fakta.merge(
            d_produk[["produk_id", "nama_produk", "kategori_produk"]],
            on="produk_id",
            how="left",
        )
        .merge(
            d_pelanggan[["pelanggan_id", "nama_pelanggan", "kota"]],
            on="pelanggan_id",
            how="left",
        )
        .merge(
            d_waktu[["waktu_id", "tanggal", "tahun", "bulan", "nama_bulan", "kuartal", "hari"]],
            on="waktu_id",
            how="left",
        )
        .merge(
            d_status[["status_id", "kode_status", "nama_status"]],
            on="status_id",
            how="left",
        )
    )

    for col in ["qty", "harga_satuan", "total_harga", "jumlah_pesanan", "jumlah_pesanan_valid", "status_id"]:
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)

    df["tanggal"] = pd.to_datetime(df["tanggal"], errors="coerce")
    df["nama_produk_pendek"] = df["nama_produk"].apply(lambda x: ringkas_teks(x, 34))
    df["kategori_produk"] = df["kategori_produk"].fillna("Lainnya")
    df["kota"] = df["kota"].fillna("Tidak Diketahui")
    return df


# --- SIDEBAR: SUMBER DATA & FILTER ---
with st.sidebar:
    st.header("⚙️ Pengaturan & Filter")
    uploaded_file = st.file_uploader("Upload Excel Data Warehouse (.xlsx)", type=["xlsx"])
    st.caption("Kosongkan jika file `Data_Warehouse_Magna_DW_Ringkas.xlsx` sudah ada di repositori.")
    st.divider()

file_path = uploaded_file if uploaded_file is not None else "Data_Warehouse_Magna_DW_Ringkas.xlsx"

try:
    df = load_data(file_path)
except FileNotFoundError:
    st.info("📂 File `Data_Warehouse_Magna_DW_Ringkas.xlsx` belum ditemukan. Silakan upload file Excel melalui sidebar di sebelah kiri.")
    st.stop()
except Exception as e:
    st.error(f"Terjadi kesalahan saat membaca file: {e}")
    st.stop()

with st.sidebar:
    bulan_opsi = (
        df[["bulan", "nama_bulan"]]
        .dropna()
        .drop_duplicates()
        .sort_values("bulan")["nama_bulan"]
        .tolist()
    )
    status_opsi = sorted(df["nama_status"].dropna().unique().tolist())
    kategori_opsi = sorted(df["kategori_produk"].dropna().unique().tolist())
    kota_opsi = sorted(df["kota"].dropna().unique().tolist())

    pilih_bulan = st.multiselect("📅 Bulan", bulan_opsi, default=bulan_opsi)
    pilih_status = st.multiselect("📌 Status Pesanan", status_opsi, default=status_opsi)
    pilih_kategori = st.multiselect("🏷️ Kategori Produk", kategori_opsi, default=kategori_opsi)
    pilih_kota = st.multiselect("🏙️ Kota Pelanggan", kota_opsi, default=kota_opsi)

df_f = df[
    df["nama_bulan"].isin(pilih_bulan)
    & df["nama_status"].isin(pilih_status)
    & df["kategori_produk"].isin(pilih_kategori)
    & df["kota"].isin(pilih_kota)
].copy()

if df_f.empty:
    st.warning("Tidak ada data yang cocok dengan filter yang dipilih. Silakan perluas pilihan filter di sidebar.")
    st.stop()

# --- KPI CARDS ---
total_pesanan = int(df_f["jumlah_pesanan"].sum())
pesanan_valid = int(df_f["jumlah_pesanan_valid"].sum())
pesanan_selesai = int((df_f["status_id"] == 4).sum())
pesanan_cancel = int((df_f["status_id"] == 5).sum())

omset_selesai = df_f.loc[df_f["status_id"] == 4, "total_harga"].sum()
nilai_dp_proses = df_f.loc[df_f["status_id"].isin([1, 2, 3]), "total_harga"].sum()
tingkat_sukses = (pesanan_valid / total_pesanan * 100) if total_pesanan > 0 else 0

k1, k2, k3, k4 = st.columns(4)
k1.metric("Total Pesanan", f"{total_pesanan:,}", f"{pesanan_valid:,} Valid ({tingkat_sukses:.1f}%)")
k2.metric("Omset Selesai (Lunas)", format_rp(omset_selesai), f"{pesanan_selesai} pesanan lunas")
k3.metric("Pipeline DP / Proses", format_rp(nilai_dp_proses), "Menunggu pelunasan")
k4.metric("Pesanan Cancel", f"{pesanan_cancel:,}", f"{(pesanan_cancel / total_pesanan * 100):.1f}% dari total")

st.write("")

# --- TABS ---
tab1, tab2, tab3 = st.tabs(
    ["📈 Executive Summary", "🏆 Produk & Kategori", "👥 Pelanggan & Detail Transaksi"]
)

# ==========================================
# TAB 1: EXECUTIVE SUMMARY
# ==========================================
with tab1:
    col_a, col_b = st.columns([1.45, 1])

    with col_a:
        st.subheader("Tren Omset Selesai & Volume Pesanan Bulanan")
        tren = (
            df_f.groupby(["bulan", "nama_bulan"], as_index=False)
            .agg(
                total_pesanan=("jumlah_pesanan", "sum"),
                pesanan_valid=("jumlah_pesanan_valid", "sum"),
                omset_selesai=("total_harga", lambda s: s[df_f.loc[s.index, "status_id"] == 4].sum()),
            )
            .sort_values("bulan")
        )

        fig_tren = go.Figure()
        fig_tren.add_trace(
            go.Bar(
                x=tren["nama_bulan"],
                y=tren["omset_selesai"],
                name="Omset Selesai (Rp)",
                marker_color="#1F4E78",
                text=[format_rp(v) for v in tren["omset_selesai"]],
                textposition="outside",
                yaxis="y",
            )
        )
        fig_tren.add_trace(
            go.Scatter(
                x=tren["nama_bulan"],
                y=tren["total_pesanan"],
                name="Total Pesanan",
                mode="lines+markers+text",
                text=[f"{int(v)} psn" for v in tren["total_pesanan"]],
                textposition="top center",
                line=dict(color="#F59E0B", width=3),
                marker=dict(size=8),
                yaxis="y2",
            )
        )
        fig_tren.update_layout(
            height=380,
            margin=dict(l=10, r=10, t=30, b=10),
            plot_bgcolor="rgba(0,0,0,0)",
            legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
            yaxis=dict(title="Omset (Rp)", showgrid=True, gridcolor="#E2E8F0"),
            yaxis2=dict(title="Jumlah Pesanan", overlaying="y", side="right", showgrid=False),
        )
        st.plotly_chart(fig_tren, use_container_width=True)

    with col_b:
        st.subheader("Komposisi Status Pesanan")
        rekap_status = (
            df_f.groupby("nama_status", as_index=False)
            .agg(jumlah_pesanan=("jumlah_pesanan", "sum"), total_nilai=("total_harga", "sum"))
        )
        warna_status = {
            "Selesai": "#10B981",
            "DP": "#F59E0B",
            "Proses": "#3B82F6",
            "Finish produksi": "#6366F1",
            "Cancel": "#EF4444",
        }
        fig_pie = px.pie(
            rekap_status,
            names="nama_status",
            values="jumlah_pesanan",
            hole=0.52,
            color="nama_status",
            color_discrete_map=warna_status,
        )
        fig_pie.update_traces(textposition="inside", textinfo="percent+value")
        fig_pie.update_layout(
            height=380,
            margin=dict(l=10, r=10, t=30, b=10),
            legend=dict(orientation="h", yanchor="bottom", y=-0.15, xanchor="center", x=0.5),
        )
        st.plotly_chart(fig_pie, use_container_width=True)

# ==========================================
# TAB 2: PRODUK & KATEGORI
# ==========================================
with tab2:
    df_valid = df_f[df_f["jumlah_pesanan_valid"] == 1].copy()

    if df_valid.empty:
        st.info("Tidak ada pesanan valid (non-cancel) pada filter saat ini.")
    else:
        col_c, col_d = st.columns([1.3, 1])

        with col_c:
            st.subheader("Top 10 Produk Terlaris (Pesanan Valid)")
            top_produk = (
                df_valid.groupby(["produk_id", "nama_produk", "nama_produk_pendek"], as_index=False)
                .agg(total_qty=("qty", "sum"), omset_valid=("total_harga", "sum"))
                .sort_values("omset_valid", ascending=False)
                .head(10)
            )
            top_plot = top_produk.sort_values("omset_valid", ascending=True)
            fig_top = px.bar(
                top_plot,
                x="omset_valid",
                y="nama_produk_pendek",
                orientation="h",
                hover_data={"nama_produk": True, "total_qty": ":,.0f", "nama_produk_pendek": False},
                text=[format_rp(v) for v in top_plot["omset_valid"]],
                labels={"omset_valid": "Omset Valid (Rp)", "nama_produk_pendek": ""},
                color_discrete_sequence=["#2E75B6"],
            )
            fig_top.update_traces(textposition="outside", cliponaxis=False)
            fig_top.update_layout(
                height=420,
                margin=dict(l=10, r=60, t=20, b=10),
                plot_bgcolor="rgba(0,0,0,0)",
                xaxis=dict(showgrid=True, gridcolor="#E2E8F0"),
            )
            st.plotly_chart(fig_top, use_container_width=True)

        with col_d:
            st.subheader("Kontribusi Omset per Kategori")
            rekap_kat = (
                df_valid.groupby("kategori_produk", as_index=False)
                .agg(
                    jumlah_pesanan=("jumlah_pesanan", "sum"),
                    total_qty=("qty", "sum"),
                    omset_valid=("total_harga", "sum"),
                )
                .sort_values("omset_valid", ascending=False)
            )
            fig_kat = px.bar(
                rekap_kat,
                x="kategori_produk",
                y="omset_valid",
                text=[format_rp(v) for v in rekap_kat["omset_valid"]],
                labels={"kategori_produk": "Kategori", "omset_valid": "Omset Valid (Rp)"},
                color="kategori_produk",
                color_discrete_sequence=px.colors.qualitative.Prism,
            )
            fig_kat.update_traces(textposition="outside", showlegend=False)
            fig_kat.update_layout(
                height=420,
                margin=dict(l=10, r=10, t=20, b=10),
                plot_bgcolor="rgba(0,0,0,0)",
                yaxis=dict(showgrid=True, gridcolor="#E2E8F0"),
            )
            st.plotly_chart(fig_kat, use_container_width=True)

# ==========================================
# TAB 3: PELANGGAN & DETAIL TRANSAKSI
# ==========================================
with tab3:
    col_e, col_f = st.columns([1, 1.2])
    df_valid_pel = df_f[df_f["jumlah_pesanan_valid"] == 1]

    with col_e:
        st.subheader("Sebaran Omset Valid per Kota")
        rekap_kota = (
            df_valid_pel.groupby("kota", as_index=False)
            .agg(pesanan=("jumlah_pesanan", "sum"), omset=("total_harga", "sum"))
            .sort_values("omset", ascending=True)
        )
        fig_kota = px.bar(
            rekap_kota,
            x="omset",
            y="kota",
            orientation="h",
            text=[format_rp(v) for v in rekap_kota["omset"]],
            labels={"omset": "Omset Valid (Rp)", "kota": ""},
            color_discrete_sequence=["#10B981"],
        )
        fig_kota.update_traces(textposition="outside", cliponaxis=False)
        fig_kota.update_layout(
            height=340,
            margin=dict(l=10, r=60, t=20, b=10),
            plot_bgcolor="rgba(0,0,0,0)",
            xaxis=dict(showgrid=True, gridcolor="#E2E8F0"),
        )
        st.plotly_chart(fig_kota, use_container_width=True)

    with col_f:
        st.subheader("Pelanggan Teratas (Pesanan Valid)")
        rekap_pel = (
            df_valid_pel.groupby(["pelanggan_id", "nama_pelanggan", "kota"], as_index=False)
            .agg(total_pesanan=("jumlah_pesanan", "sum"), total_qty=("qty", "sum"), omset=("total_harga", "sum"))
            .sort_values("omset", ascending=False)
        )
        rekap_pel_tampil = rekap_pel.copy()
        rekap_pel_tampil["omset"] = rekap_pel_tampil["omset"].apply(format_rp)
        st.dataframe(rekap_pel_tampil, use_container_width=True, hide_index=True, height=340)

    st.divider()
    st.subheader("📋 Tabel Detail Transaksi")
    cari = st.text_input("🔍 Cari ID Pesanan, Pelanggan, atau Nama Produk", "")
    df_tabel = df_f.copy()
    if cari:
        mask = (
            df_tabel["pesanan_id"].astype(str).str.contains(cari, case=False, na=False)
            | df_tabel["nama_pelanggan"].astype(str).str.contains(cari, case=False, na=False)
            | df_tabel["nama_produk"].astype(str).str.contains(cari, case=False, na=False)
        )
        df_tabel = df_tabel[mask]

    kolom_tampil = [
        "pesanan_id", "tanggal", "nama_pelanggan", "kota",
        "nama_produk", "kategori_produk", "qty", "harga_satuan",
        "total_harga", "nama_status",
    ]
    st.dataframe(
        df_tabel[kolom_tampil].sort_values("tanggal", ascending=False),
        use_container_width=True,
        hide_index=True,
    )

    csv_export = df_tabel[kolom_tampil].to_csv(index=False).encode("utf-8-sig")
    st.download_button(
        label="⬇️ Unduh Data Terfilter (CSV)",
        data=csv_export,
        file_name="laporan_penjualan_magna.csv",
        mime="text/csv",
    )
