# ============================================================
# DASHBOARD STATISTIK SUMATERA BARAT
# BRIGHT BLUE & WHITE EDITION | STREAMLIT
# Berdasarkan notebook dash_skp.ipynb
# ============================================================

import os
import html
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
import streamlit as st

st.set_page_config(
    page_title="Dashboard Statistik Sumatera Barat",
    page_icon="📊",
    layout="wide"
)

FILE_EXCEL = "Excel Stat kebijakan publik new.xlsx"
TAHUN = [2021, 2022, 2023, 2024, 2025]

# ============================================================
# 1. MEMBACA DAN MEMBERSIHKAN DATA EXCEL
# ============================================================

@st.cache_data
def muat_data(file_excel):
    raw = pd.read_excel(
        file_excel,
        sheet_name="Dataset Provinsi SumBar Kab-Kot",
        header=None
    )

    # Data dimulai dari baris indeks 4, sesuai notebook Colab
    df = raw.iloc[4:, :9].copy()
    df.columns = [
        "Nomor", "Kelompok", "Indikator", "Wilayah",
        2021, 2022, 2023, 2024, 2025
    ]

    df["Kelompok"] = df["Kelompok"].ffill()
    df["Indikator"] = df["Indikator"].ffill()

    for kolom in ["Kelompok", "Indikator", "Wilayah"]:
        df[kolom] = (
            df[kolom].astype(str)
            .str.replace(r"\s+", " ", regex=True)
            .str.strip()
        )

    for tahun in TAHUN:
        df[tahun] = pd.to_numeric(
            df[tahun].astype(str).str.replace(",", ".", regex=False),
            errors="coerce"
        )

    df = df[
        df["Wilayah"].notna()
        & (df["Wilayah"] != "nan")
        & (df["Wilayah"] != "")
    ].copy()

    df = df.dropna(subset=TAHUN, how="all")

    nama_indikator = {
        "Indeks Pembangunan Manusia": "Indeks Pembangunan Manusia",
        "Umur Harapan Hidup (Tahun)": "Umur Harapan Hidup",
        "Harapan Lama Sekolah (Tahun)": "Harapan Lama Sekolah",
        "Rata-rata Lama Sekolah (Tahun)": "Rata-rata Lama Sekolah",
        "Pengeluaran Riil per Kapita yang Disesuaikan (Ribu Rupiah/Orang/Tahun)": "Pengeluaran Riil per Kapita yang Disesuaikan",
        "Persentase Penduduk Miskin (Persen)": "Persentase Penduduk Miskin",
        "Jumlah Penduduk Miskin (Ribu Jiwa)": "Jumlah Penduduk Miskin",
        "Garis Kemiskinan (rupiah/kapita/bulan)": "Garis Kemiskinan",
        "Indeks Kedalaman Kemiskinan (P1)": "Indeks Kedalaman Kemiskinan",
        "Indeks Keparahan Kemiskinan (P2)": "Indeks Keparahan Kemiskinan",
        "Laju Pertumbuhan PDRB Atas Dasar Harga Konstan (Persen)": "Laju Pertumbuhan PDRB Atas Dasar Harga Konstan",
        "PDRB per Kapita Atas Dasar Harga Berlaku (Ribu Rupiah": "PDRB per Kapita Atas Dasar Harga Berlaku",
        "Tingkat Pengangguran Terbuka (Persen)": "Tingkat Pengangguran Terbuka",
        "Tingkat Partisipasi Angkatan Kerja (Persen)": "Tingkat Partisipasi Angkatan Kerja"
    }

    nama_map = {k.strip().lower(): v for k, v in nama_indikator.items()}
    df["Nama Indikator"] = df["Indikator"].apply(
        lambda x: nama_map.get(x.strip().lower(), x)
    )

    data = df.melt(
        id_vars=["Kelompok", "Indikator", "Nama Indikator", "Wilayah"],
        value_vars=TAHUN,
        var_name="Tahun",
        value_name="Nilai"
    )
    data["Tahun"] = data["Tahun"].astype(int)
    data = data.dropna(subset=["Nilai"]).copy()
    return data

if not os.path.exists(FILE_EXCEL):
    st.error(
        f"File Excel tidak ditemukan: {FILE_EXCEL}. "
        "Pastikan file Excel diunggah ke repository GitHub yang sama dengan app.py."
    )
    st.stop()

try:
    data_dashboard = muat_data(FILE_EXCEL)
except Exception as e:
    st.error(f"Data Excel gagal dibaca. Detail kesalahan: {e}")
    st.stop()

DAFTAR_INDIKATOR = sorted(data_dashboard["Nama Indikator"].unique().tolist())
DAFTAR_WILAYAH = sorted(data_dashboard["Wilayah"].unique().tolist())
JUMLAH_WILAYAH = len(DAFTAR_WILAYAH)

if not DAFTAR_INDIKATOR:
    st.error("Tidak ada indikator yang berhasil dibaca.")
    st.stop()

# ============================================================
# 2. TEMA BRIGHT BLUE & WHITE
# ============================================================

C = {
    "background": "#EAF4FF",
    "panel": "#FFFFFF",
    "panel2": "#DCEEFF",
    "primary": "#1976D2",
    "secondary": "#42A5F5",
    "light": "#90CAF9",
    "navy": "#164B78",
    "teal": "#159DAD",
    "amber": "#E8A83E",
    "red": "#E16F78",
    "text": "#24445E",
    "muted": "#58738E",
    "grid": "#D0E3F4"
}

st.markdown(f"""
<style>
.stApp {{ background-color: {C['background']}; }}
.block-container {{ padding-top: 2rem; padding-bottom: 2rem; max-width: 1450px; }}
h1, h2, h3, p, label {{ color: {C['navy']}; }}
div[data-testid="stMetric"] {{
    background: #FFFFFF; border: 1px solid #CFE3F5;
    border-left: 5px solid {C['primary']}; border-radius: 12px;
    padding: 14px 16px; box-shadow: 0 3px 10px #164B7810;
}}
div[data-testid="stMetricLabel"] {{ color: {C['muted']}; }}
div[data-testid="stMetricValue"] {{ color: {C['navy']}; }}
section[data-testid="stSidebar"] {{ background: #FFFFFF; }}
div[data-testid="stDataFrame"] {{ background: #FFFFFF; }}
</style>
""", unsafe_allow_html=True)

def format_angka(nilai):
    if pd.isna(nilai):
        return "-"
    return f"{nilai:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

def bagian(judul, keterangan=""):
    st.markdown(
        f"""<div style="background:{C['panel2']};border-left:5px solid {C['primary']};
        border-radius:8px;padding:13px 16px;margin:18px 0 12px 0;">
        <div style="font-size:17px;font-weight:700;color:{C['navy']};">{html.escape(judul)}</div>
        <div style="font-size:12px;color:{C['muted']};margin-top:5px;">{html.escape(keterangan)}</div>
        </div>""",
        unsafe_allow_html=True
    )

# ============================================================
# 3. HEADER DAN FILTER
# ============================================================

st.markdown(
    f"""<div style="background:linear-gradient(120deg,#164B78,#1976D2,#42A5F5);
    border-radius:15px;padding:25px;margin-bottom:16px;color:white;
    box-shadow:0 4px 12px #1976D225;">
    <div style="font-size:12px;letter-spacing:2px;font-weight:bold;color:#D5EEFF;">
    POLICY STATISTICS DASHBOARD</div>
    <div style="font-size:29px;font-weight:bold;margin-top:9px;color:#FFFFFF;">
    SUMATERA BARAT</div>
    <div style="font-size:16px;margin-top:8px;color:#FFFFFF;">
    Analisis Ketimpangan dan Prioritas Pembangunan Wilayah</div>
    <div style="font-size:12px;margin-top:10px;color:#E2F2FF;">
    Analisis Kabupaten/Kota | Periode 2021–2025</div></div>""",
    unsafe_allow_html=True
)

bagian("FILTER DASHBOARD", "Pilih indikator, tahun pengamatan, jenis grafik, dan jumlah wilayah.")

f1, f2, f3, f4 = st.columns(4)
with f1:
    indikator = st.selectbox("Indikator", DAFTAR_INDIKATOR)
with f2:
    tahun = st.selectbox("Tahun", TAHUN, index=4)
with f3:
    jenis_grafik = st.selectbox(
        "Jenis Grafik",
        ["Grafik Batang", "Histogram", "Boxplot", "Tren 2021–2025"]
    )
with f4:
    opsi_jumlah = {"5 Wilayah": 5, "10 Wilayah": 10, "Seluruh Wilayah": JUMLAH_WILAYAH}
    label_jumlah = st.selectbox("Jumlah Wilayah", list(opsi_jumlah.keys()), index=2)
    jumlah = opsi_jumlah[label_jumlah]

# ============================================================
# 4. MENYIAPKAN DATA SESUAI FILTER
# ============================================================

df_indikator = data_dashboard[
    data_dashboard["Nama Indikator"] == indikator
].copy()

df_tahun = df_indikator[df_indikator["Tahun"] == tahun].copy()
df_tahun = df_tahun.sort_values("Nilai", ascending=False)

if df_tahun.empty:
    st.warning("Data tidak tersedia untuk pilihan indikator dan tahun ini.")
    st.stop()

nilai = df_tahun["Nilai"].dropna()
rata_rata = nilai.mean()
median = nilai.median()
standar_deviasi = nilai.std(ddof=0)  # standar deviasi populasi
nilai_tertinggi = nilai.max()
nilai_terendah = nilai.min()
jumlah_wilayah = df_tahun["Wilayah"].nunique()
wilayah_tertinggi = df_tahun.loc[df_tahun["Nilai"].idxmax(), "Wilayah"]
wilayah_terendah = df_tahun.loc[df_tahun["Nilai"].idxmin(), "Wilayah"]
kelompok = df_tahun["Kelompok"].iloc[0]

# ============================================================
# 5. KARTU STATISTIK
# ============================================================

bagian("RINGKASAN INDIKATOR", f"{indikator} | Tahun {tahun}")
kpi = st.columns(6)
kpi_data = [
    ("Rata-rata", format_angka(rata_rata)),
    ("Median", format_angka(median)),
    ("Standar Deviasi", format_angka(standar_deviasi)),
    ("Nilai Tertinggi", format_angka(nilai_tertinggi)),
    ("Nilai Terendah", format_angka(nilai_terendah)),
    ("Jumlah Wilayah", str(jumlah_wilayah))
]
for col, (label, value) in zip(kpi, kpi_data):
    with col:
        st.metric(label, value)

# ============================================================
# 6. INFORMASI INDIKATOR
# ============================================================

bagian("INFORMASI INDIKATOR", "Identitas dan ringkasan indikator yang dianalisis.")
st.markdown(
    f"""<div style="background:#FFFFFF;border:1px solid #CFE3F5;border-radius:11px;
    padding:17px;line-height:1.9;color:{C['text']};">
    <b style="color:{C['primary']};">Kelompok indikator:</b> {html.escape(str(kelompok))}<br>
    <b style="color:{C['primary']};">Nama indikator:</b> {html.escape(str(indikator))}<br>
    <b style="color:{C['primary']};">Tahun pengamatan:</b> {tahun}<br>
    <b style="color:{C['primary']};">Jumlah kabupaten/kota:</b> {jumlah_wilayah}<br>
    <b style="color:{C['teal']};">Wilayah dengan nilai tertinggi:</b> {html.escape(str(wilayah_tertinggi))}<br>
    <b style="color:{C['red']};">Wilayah dengan nilai terendah:</b> {html.escape(str(wilayah_terendah))}
    </div>""",
    unsafe_allow_html=True
)

# ============================================================
# 7. VISUALISASI GRAFIK
# ============================================================

bagian("VISUALISASI DATA", "Grafik berubah mengikuti pilihan indikator, tahun, dan jenis grafik.")

plt.rcParams.update({
    "figure.facecolor": C["panel"],
    "axes.facecolor": C["panel"],
    "axes.edgecolor": C["grid"],
    "axes.labelcolor": C["text"],
    "xtick.color": C["text"],
    "ytick.color": C["text"],
    "text.color": C["text"],
    "grid.color": C["grid"],
    "font.family": "DejaVu Sans"
})

fig, ax = plt.subplots(figsize=(12, 5.8))

if jenis_grafik == "Grafik Batang":
    data_plot = df_tahun.head(jumlah).sort_values("Nilai", ascending=True)
    bars = ax.barh(
        data_plot["Wilayah"], data_plot["Nilai"],
        color=C["secondary"], edgecolor=C["primary"], linewidth=0.8
    )
    for bar in bars:
        ax.text(
            bar.get_width(), bar.get_y() + bar.get_height()/2,
            "  " + format_angka(bar.get_width()),
            va="center", color=C["navy"], fontsize=9
        )
    ax.set_title(
        f"Perbandingan {indikator} Antarwilayah Tahun {tahun}",
        color=C["navy"], fontsize=13, fontweight="bold", pad=15
    )
    ax.set_xlabel("Nilai Indikator")
    ax.set_ylabel("Kabupaten/Kota")

elif jenis_grafik == "Histogram":
    ax.hist(nilai, bins=10, color=C["secondary"], edgecolor=C["navy"], alpha=0.85)
    ax.axvline(rata_rata, color=C["red"], linestyle="--", linewidth=2, label="Rata-rata")
    ax.axvline(median, color=C["teal"], linestyle=":", linewidth=2, label="Median")
    ax.set_title(f"Distribusi {indikator}", color=C["navy"], fontweight="bold")
    ax.set_xlabel("Nilai Indikator")
    ax.set_ylabel("Frekuensi")
    ax.legend()

elif jenis_grafik == "Boxplot":
    ax.boxplot(
        nilai, patch_artist=True,
        boxprops={"facecolor": C["light"], "edgecolor": C["primary"]},
        medianprops={"color": C["red"], "linewidth": 2.5},
        whiskerprops={"color": C["primary"]},
        capprops={"color": C["primary"]},
        flierprops={"markerfacecolor": C["amber"], "marker": "o", "markersize": 7}
    )
    ax.set_title(f"Sebaran {indikator} Antarwilayah", color=C["navy"], fontweight="bold")
    ax.set_ylabel("Nilai Indikator")
    ax.set_xticks([1])
    ax.set_xticklabels(["Sumatera Barat"])

elif jenis_grafik == "Tren 2021–2025":
    data_tren = df_indikator.groupby("Tahun")["Nilai"].mean().reset_index()
    ax.plot(
        data_tren["Tahun"], data_tren["Nilai"],
        marker="o", markersize=9, linewidth=3, color=C["primary"],
        markerfacecolor=C["secondary"], markeredgecolor=C["navy"]
    )
    for _, baris in data_tren.iterrows():
        ax.annotate(
            format_angka(baris["Nilai"]), (baris["Tahun"], baris["Nilai"]),
            xytext=(0, 12), textcoords="offset points", ha="center",
            color=C["navy"], fontsize=9
        )
    ax.set_title(
        f"Tren Rata-rata {indikator} Tahun 2021–2025",
        color=C["navy"], fontweight="bold"
    )
    ax.set_xlabel("Tahun")
    ax.set_ylabel("Rata-rata Nilai")
    ax.set_xticks(TAHUN)

ax.grid(axis="y", alpha=0.45)
ax.set_axisbelow(True)
for spine in ax.spines.values():
    spine.set_color(C["grid"])
plt.tight_layout()
st.pyplot(fig, use_container_width=True)
plt.close(fig)

# ============================================================
# 8. TABEL KABUPATEN/KOTA
# ============================================================

bagian("RINCIAN DATA KABUPATEN/KOTA", "Daftar wilayah diurutkan berdasarkan nilai indikator.")
tabel = df_tahun[["Wilayah", "Tahun", "Nilai"]].copy()
tabel = tabel.rename(columns={
    "Wilayah": "Kabupaten/Kota",
    "Tahun": "Tahun Pengamatan",
    "Nilai": "Nilai Indikator"
})
tabel["Nilai Indikator"] = tabel["Nilai Indikator"].round(2)
tabel = tabel.head(jumlah).reset_index(drop=True)
tabel.index = tabel.index + 1
st.dataframe(
    tabel.style.format({"Nilai Indikator": "{:.2f}"}),
    use_container_width=True
)

# ============================================================
# 9. RINGKASAN STATISTIK DESKRIPTIF
# ============================================================

bagian("RINGKASAN STATISTIK DESKRIPTIF", "Ukuran pemusatan dan penyebaran data.")
ringkasan = pd.DataFrame({
    "Ukuran Statistik": [
        "Rata-rata", "Median", "Standar deviasi populasi",
        "Nilai maksimum", "Nilai minimum", "Rentang"
    ],
    "Nilai": [
        format_angka(rata_rata), format_angka(median),
        format_angka(standar_deviasi), format_angka(nilai_tertinggi),
        format_angka(nilai_terendah),
        format_angka(nilai_tertinggi - nilai_terendah)
    ]
})
st.dataframe(ringkasan, hide_index=True, use_container_width=True)

st.markdown(
    f"""<div style="text-align:center;color:{C['muted']};font-size:12px;padding:22px 0 5px 0;">
    Dashboard Statistik Sumatera Barat | Periode 2021–2025
    </div>""",
    unsafe_allow_html=True
)
