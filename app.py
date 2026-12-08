# ============================================================
# DASHBOARD STATISTIK DAN KEBIJAKAN PUBLIK SUMATERA BARAT
# Streamlit | Dashboard indikator, peta, profil wilayah, Spearman
# ============================================================

import os
import re
import html
import unicodedata
import warnings
import requests
import numpy as np
import pandas as pd
import streamlit as st
import plotly.express as px
import plotly.graph_objects as go
import folium
from streamlit_folium import st_folium
from scipy.stats import spearmanr
from scipy.interpolate import PchipInterpolator
from sklearn.isotonic import IsotonicRegression

warnings.filterwarnings("ignore")

st.set_page_config(
    page_title="Dashboard Statistik Sumatera Barat",
    page_icon="📊",
    layout="wide"
)

FILE_EXCEL = "Excel Stat kebijakan publik NEW FINAL.xlsx"
FILE_SCORING = "DATASET & BERKAS ANALISIS KELOMPOK 7 YEAY.xlsx"
TAHUN = [2021, 2022, 2023, 2024, 2025]

INDIKATOR = {
    "IPM": {"sheet":"IPM","nama":"Indeks Pembangunan Manusia (IPM)","kelompok":"Pembangunan Manusia","satuan":"Indeks"},
    "UHH": {"sheet":"UHH","nama":"Umur Harapan Hidup (UHH)","kelompok":"Pembangunan Manusia","satuan":"Tahun"},
    "HLS": {"sheet":"HLS","nama":"Harapan Lama Sekolah (HLS)","kelompok":"Pembangunan Manusia","satuan":"Tahun"},
    "RLS": {"sheet":"RLS","nama":"Rata-rata Lama Sekolah (RLS)","kelompok":"Pembangunan Manusia","satuan":"Tahun"},
    "PRP": {"sheet":"PRP","nama":"Pengeluaran Riil per Kapita yang Disesuaikan","kelompok":"Pembangunan Manusia","satuan":"Ribu rupiah/orang/tahun"},
    "PK": {"sheet":"PK","nama":"Persentase Penduduk Miskin","kelompok":"Kemiskinan dan Daya Beli","satuan":"Persen (%)"},
    "JK": {"sheet":"JK","nama":"Jumlah Penduduk Miskin","kelompok":"Kemiskinan dan Daya Beli","satuan":"Ribu jiwa"},
    "GK": {"sheet":"GK","nama":"Garis Kemiskinan","kelompok":"Kemiskinan dan Daya Beli","satuan":"Rupiah/kapita/bulan"},
    "P1": {"sheet":"P1","nama":"Indeks Kedalaman Kemiskinan (P1)","kelompok":"Kemiskinan dan Daya Beli","satuan":"Indeks"},
    "P2": {"sheet":"P2","nama":"Indeks Keparahan Kemiskinan (P2)","kelompok":"Kemiskinan dan Daya Beli","satuan":"Indeks"},
    "ADHK": {"sheet":"ADHK","nama":"Laju Pertumbuhan PDRB per Kapita ADHK 2010","kelompok":"Ekonomi dan Ketenagakerjaan","satuan":"Persen (%)"},
    "PDRB": {"sheet":"PDRB","nama":"PDRB per Kapita ADHB","kelompok":"Ekonomi dan Ketenagakerjaan","satuan":"Ribu rupiah/kapita/tahun"},
    "TPT": {"sheet":"TPT","nama":"Tingkat Pengangguran Terbuka (TPT)","kelompok":"Ekonomi dan Ketenagakerjaan","satuan":"Persen (%)"},
    "TPAK": {"sheet":"TPAK","nama":"Tingkat Partisipasi Angkatan Kerja (TPAK)","kelompok":"Ekonomi dan Ketenagakerjaan","satuan":"Persen (%)"},
}

# Palet kontras tinggi agar tetap jelas saat diproyeksikan di ruang kelas/rapat.
C = {
    "navy":"#0B2E59",
    "blue":"#005BBB",
    "sky":"#1687E8",
    "pale":"#B8D4F0",
    "bg":"#EAF3FC",
    "text":"#142F4D",
    "muted":"#405A75",
    "low":"#1687E8",
    "mid":"#E69A00",
    "high":"#123B68",
    "teal":"#008C95",
    "red":"#D9364F"
}
CAT_COLORS = {"Rendah":C["low"],"Sedang":C["mid"],"Tinggi":C["high"],"Tidak tersedia":"#718096"}

st.markdown(f"""
<style>
.stApp {{background:{C['bg']};}}
.block-container {{max-width:1500px;padding-top:1.3rem;padding-bottom:2rem;}}
h1,h2,h3,p,label {{color:{C['navy']};}}
[data-testid="stDataFrame"] {{border:1px solid #AFC6DE;border-radius:8px;}}
[data-testid="stDataFrame"] * {{color:#142F4D;}}
.stCaption, [data-testid="stCaptionContainer"] {{color:#405A75 !important;}}
div[data-testid="stMetric"] {{
 background:#fff;border:1px solid #CFE3F5;border-left:5px solid {C['blue']};
 border-radius:12px;padding:12px 13px;min-width:0;
}}
div[data-testid="stMetricLabel"] {{
 font-size:0.88rem !important;line-height:1.2 !important;
 white-space:normal !important;overflow-wrap:anywhere !important;
}}
div[data-testid="stMetricValue"] {{
 font-size:clamp(1.35rem, 1.8vw, 1.85rem) !important;
 line-height:1.15 !important;white-space:normal !important;
 overflow-wrap:anywhere !important;
}}
div[data-testid="stMetricValue"] > div {{
 font-size:inherit !important;line-height:inherit !important;
 white-space:normal !important;overflow-wrap:anywhere !important;
}}
section[data-testid="stSidebar"] {{background:#fff;}}
</style>
""", unsafe_allow_html=True)

def fmt(x, d=2):
    if x is None or pd.isna(x): return "—"
    return f"{float(x):,.{d}f}".replace(",", "X").replace(".", ",").replace("X", ".")

def section(title, subtitle=""):
    st.markdown(
        f"""<div style="background:{C['pale']};border-left:7px solid {C['blue']};
        border-radius:10px;padding:13px 17px;margin:18px 0 12px;">
        <div style="font-size:18px;font-weight:800;color:{C['navy']}">{html.escape(title)}</div>
        <div style="font-size:13px;font-weight:600;color:#294B70;margin-top:5px">{html.escape(subtitle)}</div>
        </div>""", unsafe_allow_html=True
    )

def normalize_name(s):
    s = unicodedata.normalize("NFKD", str(s)).encode("ascii","ignore").decode().lower()
    s = re.sub(r"[^a-z0-9]+"," ",s).strip()
    s = re.sub(r"^(kabupaten|kab)\s+","",s)
    s = re.sub(r"^kota\s+","",s)
    return s

def read_interval(path, sheet):
    try:
        raw = pd.read_excel(path, sheet_name=sheet, header=2)
        # Dalam workbook, kolom ke-34 memuat label interval dan ke-35 batas angka.
        label_col, value_col = raw.columns[33], raw.columns[34]
        result = {}
        for _, row in raw.iterrows():
            label = str(row[label_col]).strip()
            value = row[value_col]
            m = re.search(r"Interval\s+(Rendah|Sedang|Tinggi)", label, re.I)
            if m and isinstance(value, str):
                nums = re.findall(r"-?\d+(?:[.,]\d+)?", value)
                if len(nums) >= 2:
                    result[m.group(1).capitalize()] = (
                        float(nums[0].replace(",",".")),
                        float(nums[1].replace(",","."))
                    )
        if all(k in result for k in ("Rendah","Sedang","Tinggi")):
            return result
    except Exception:
        pass
    return {}

@st.cache_data(show_spinner="Menyiapkan data...")
def load_data(path, file_mtime):
    if not os.path.exists(path):
        raise FileNotFoundError(f"File tidak ditemukan: {path}")
    xls = pd.ExcelFile(path)
    parts, intervals = [], {}
    for code, meta in INDIKATOR.items():
        sheet = meta["sheet"]
        if sheet not in xls.sheet_names: continue
        raw = pd.read_excel(path, sheet_name=sheet, header=2)
        if "Kabupaten/Kota" not in raw.columns: continue
        years = [y for y in TAHUN if y in raw.columns]
        if not years: continue
        tmp = raw[["Kabupaten/Kota"] + years].copy()
        tmp = tmp[tmp["Kabupaten/Kota"].notna()].copy()
        tmp["Kabupaten/Kota"] = tmp["Kabupaten/Kota"].astype(str).str.strip()
        # Sisakan hanya baris kabupaten/kota; sheet juga memuat baris ringkasan
        # seperti Median, Minimum, dan Maksimum yang bukan wilayah administratif.
        tmp = tmp[
            tmp["Kabupaten/Kota"].ne("")
            & ~tmp["Kabupaten/Kota"].str.lower().isin([
                "kabupaten/kota", "nan", "median", "minimum", "maksimum",
                "rata-rata", "rata rata", "jumlah", "provinsi sumatera barat"
            ])
        ].copy()
        # Pertahankan awalan "Kota" agar Kota Solok tidak tertukar dengan Kabupaten Solok.
        tmp["_nama_key"] = (
            tmp["Kabupaten/Kota"].str.casefold().str.replace(r"\s+", " ", regex=True).str.strip()
        )
        tmp = tmp.drop_duplicates(subset="_nama_key", keep="first")
        tmp = tmp.drop(columns="_nama_key")
        tmp = tmp.rename(columns={"Kabupaten/Kota":"Wilayah"})
        for y in years:
            tmp[y] = pd.to_numeric(tmp[y].astype(str).str.replace(",",".",regex=False), errors="coerce")
        long = tmp.melt(id_vars="Wilayah",value_vars=years,var_name="Tahun",value_name="Nilai")
        long = long.dropna(subset=["Nilai"])
        long["Tahun"] = long["Tahun"].astype(int)
        long["Kode"] = code
        long["Indikator"] = meta["nama"]
        long["Kelompok"] = meta["kelompok"]
        long["Satuan"] = meta["satuan"]
        parts.append(long)
        intervals[code] = read_interval(path,sheet)
    if not parts: raise ValueError("Tidak ada data indikator yang berhasil dibaca.")
    data = pd.concat(parts,ignore_index=True)
    return data, intervals

@st.cache_data(show_spinner="Membaca data agregat Provinsi Sumatera Barat...")
def load_province_data(path, file_mtime):
    """Membaca sheet pertama: Dataset Provinsi Sumatera Barat.
    Data utama berada pada baris 5–18 Excel, kolom indikator dan tahun 2021–2025.
    Statistik diturunkan ulang dari lima nilai tahunan agar transparan dan konsisten.
    """
    raw = pd.read_excel(path, sheet_name=0, header=None)
    rows = raw.iloc[4:18, [1, 2, 3, 4, 5, 6, 7]].copy()
    rows.columns = ["Kelompok", "Indikator", *TAHUN]
    rows = rows.dropna(subset=["Indikator"]).copy()
    rows["Kelompok"] = rows["Kelompok"].ffill()
    rows["Indikator"] = rows["Indikator"].astype(str).str.strip()
    for year in TAHUN:
        rows[year] = pd.to_numeric(
            rows[year].astype(str).str.replace(",", ".", regex=False),
            errors="coerce"
        )
    rows = rows.dropna(subset=TAHUN, how="all")
    if rows.empty:
        raise ValueError("Data agregat Provinsi Sumatera Barat untuk periode 2021–2025 tidak ditemukan pada format yang diharapkan.")
    long = rows.melt(
        id_vars=["Kelompok", "Indikator"], value_vars=TAHUN,
        var_name="Tahun", value_name="Nilai"
    ).dropna(subset=["Nilai"])
    long["Tahun"] = long["Tahun"].astype(int)
    return rows.reset_index(drop=True), long.reset_index(drop=True)

if not os.path.exists(FILE_EXCEL):
    st.error(f"File data **{FILE_EXCEL}** belum ditemukan. Pastikan file tersedia di repository GitHub dalam folder yang sama dengan app.py.")
    st.stop()

try:
    data, INTERVAL = load_data(FILE_EXCEL, os.path.getmtime(FILE_EXCEL))
    PROV_ROWS, PROV_LONG = load_province_data(FILE_EXCEL, os.path.getmtime(FILE_EXCEL))
except Exception as e:
    st.error(f"Data tidak dapat diproses: {e}")
    st.stop()

def category(value, bounds):
    if not bounds: return "Tidak tersedia"
    if value <= bounds["Rendah"][1]: return "Rendah"
    if value <= bounds["Sedang"][1]: return "Sedang"
    return "Tinggi"

data["Kategori"] = data.apply(lambda r: category(r["Nilai"],INTERVAL.get(r["Kode"],{})),axis=1)
CODES = [k for k in INDIKATOR if k in data["Kode"].unique()]
REGIONS = sorted(data["Wilayah"].unique().tolist())

st.markdown(f"""
<div style="background:linear-gradient(115deg,{C['navy']},{C['blue']},{C['sky']});
border-radius:16px;padding:24px 26px;margin-bottom:14px;">
<div style="font-size:12px;letter-spacing:2px;font-weight:bold;color:#DCEEFF;">DASHBOARD STATISTIK DAN KEBIJAKAN PUBLIK</div>
<div style="font-size:30px;font-weight:800;color:white;margin-top:7px;">PEMBANGUNAN WILAYAH SUMATERA BARAT</div>
<div style="font-size:14px;color:white;margin-top:8px;">Analisis agregat provinsi dan indikator kabupaten/kota periode 2021–2025</div>
</div>""",unsafe_allow_html=True)

with st.sidebar:
    st.markdown("## Navigasi Dashboard")
    page = st.radio("Pilih fitur",["Dashboard Indikator","Analisis Provinsi Sumatera Barat","Peta Tematik","Analisis Kabupaten/Kota","Korelasi Spearman","Scoring & Policy Brief"])
    st.markdown("---")
    st.caption("Periode data: 2021–2025")
    st.caption(f"Cakupan: {len(REGIONS)} kabupaten/kota")

def interpret_trend(values, years, unit, indicator_name):
    vals = pd.Series(values, index=years).dropna()
    if len(vals) < 2:
        return "Data belum cukup untuk membaca perubahan antarwaktu."
    first_year, last_year = int(vals.index[0]), int(vals.index[-1])
    first, last = float(vals.iloc[0]), float(vals.iloc[-1])
    change = last - first
    pct = (change / abs(first) * 100) if first != 0 else np.nan
    direction = "meningkat" if change > 0 else "menurun" if change < 0 else "tidak berubah"
    peak_year, low_year = int(vals.idxmax()), int(vals.idxmin())
    pct_text = f" ({fmt(pct)}%)" if pd.notna(pct) else ""
    return (f"Pada {indicator_name}, nilai {last_year} {direction} dari {fmt(first)} {unit} "
            f"pada {first_year} menjadi {fmt(last)} {unit}, berubah {fmt(change)} {unit}{pct_text}. "
            f"Nilai tertinggi dalam periode ini terjadi pada {peak_year} ({fmt(vals.max())} {unit}), "
            f"sedangkan nilai terendah terjadi pada {low_year} ({fmt(vals.min())} {unit}). "
            "Arah naik atau turun perlu ditafsirkan sesuai makna indikator; kenaikan tidak selalu berarti kondisi membaik.")

@st.cache_data(ttl=86400, show_spinner=False)
def fetch_sumbar_geojson():
    """Ambil poligon Sumbar dari BIG; cache hasil sukses selama 24 jam."""
    endpoints = [
        (
            "BIG RBI utama",
            "https://geoservices.big.go.id/rbi/rest/services/"
            "BATASWILAYAH/BATAS_KABKOTA_AR/MapServer/0/query",
            {
                "where": "UPPER(WADMPR) = 'SUMATERA BARAT'",
                "outFields": "WADMKK,WADMPR,NAMOBJ,KDPBPS",
                "returnGeometry": "true", "outSR": "4326", "f": "geojson"
            }
        ),
        (
            "BIG Satu Peta (cadangan)",
            "https://kspservices.big.go.id/satupeta/rest/services/"
            "RBI/Administrasi_AR_KabKota_50K/MapServer/0/query",
            {
                "where": "UPPER(WADMPR) = 'SUMATERA BARAT'",
                "outFields": "WADMKK,WADMPR,NAMOBJ,KDPBPS,KDBBPS",
                "returnGeometry": "true", "outSR": "4326", "f": "geojson"
            }
        )
    ]
    errors = []
    for source_name, endpoint, params in endpoints:
        try:
            response = requests.get(
                endpoint, params=params, timeout=45,
                headers={"User-Agent": "Dashboard-Statistik-Sumbar/1.0"}
            )
            response.raise_for_status()
            result = response.json()
            if result.get("error"):
                raise RuntimeError(str(result["error"]))
            if not result.get("features"):
                raise RuntimeError("Respons tidak berisi fitur GeoJSON.")
            return result, source_name
        except Exception as exc:
            errors.append(f"{source_name}: {exc}")
    raise RuntimeError("Semua sumber peta gagal. " + " | ".join(errors))


def shared_filters(key=""):
    a,b=st.columns([3,1])
    with a:
        code=st.selectbox("Pilih indikator",CODES,format_func=lambda k:INDIKATOR[k]["nama"],key=f"ind_{key}")
    with b:
        year=st.selectbox("Pilih tahun",TAHUN,index=4,key=f"year_{key}")
    return code,year

# ============================================================
# 0. ANALISIS AGREGAT PROVINSI SUMATERA BARAT
# ============================================================
if page == "Analisis Provinsi Sumatera Barat":
    section(
        "ANALISIS PROVINSI SUMATERA BARAT",
        "Gambaran perkembangan 14 indikator Provinsi Sumatera Barat selama 2021–2025."
    )
    st.info("Halaman ini menyajikan perkembangan indikator tingkat Provinsi Sumatera Barat selama lima tahun, dilengkapi grafik, statistik ringkas, dan interpretasi untuk membantu memahami perubahan yang terjadi.")

    group_options = ["Semua kelompok"] + list(dict.fromkeys(PROV_ROWS["Kelompok"].dropna().astype(str).tolist()))
    selected_group = st.selectbox("Kelompok indikator", group_options, key="prov_group")
    prov_view = PROV_ROWS.copy()
    if selected_group != "Semua kelompok":
        prov_view = prov_view[prov_view["Kelompok"] == selected_group].copy()
    indicator_options = prov_view["Indikator"].tolist()
    selected_indicator = st.selectbox("Pilih indikator untuk analisis terperinci", indicator_options, key="prov_indicator")
    selected_row = prov_view.loc[prov_view["Indikator"] == selected_indicator].iloc[0]
    vals = pd.Series({int(y): float(selected_row[y]) for y in TAHUN if pd.notna(selected_row[y])})
    unit_lookup = {
        "Indeks Pembangunan Manusia": "Indeks",
        "Umur Harapan Hidup": "Tahun",
        "Harapan Lama Sekolah": "Tahun",
        "Rata-rata Lama Sekolah": "Tahun",
        "Pengeluaran Riil per Kapita yang Disesuaikan": "Ribu rupiah/orang/tahun",
        "Persentase Penduduk Miskin": "Persen (%)",
        "Jumlah Penduduk Miskin": "Ribu jiwa",
        "Garis Kemiskinan": "Rupiah/kapita/bulan",
        "Indeks Kedalaman Kemiskinan": "Indeks",
        "Indeks Keparahan Kemiskinan": "Indeks",
        "Laju Pertumbuhan PDRB": "Persen (%)",
        "PDRB per Kapita": "Ribu rupiah/kapita/tahun",
        "Tingkat Pengangguran Terbuka": "Persen (%)",
        "Tingkat Partisipasi Angkatan Kerja": "Persen (%)"
    }
    unit = next((u for k, u in unit_lookup.items() if k.lower() in selected_indicator.lower()), "Sesuai satuan indikator")
    first_year, last_year = int(vals.index.min()), int(vals.index.max())
    first_value, last_value = float(vals.iloc[0]), float(vals.iloc[-1])
    change = last_value - first_value
    pct_change = (change / abs(first_value) * 100) if first_value != 0 else np.nan
    avg = vals.mean()
    median = vals.median()
    sd = vals.std(ddof=0)
    cv = sd / abs(avg) * 100 if avg != 0 else np.nan

    section("RINGKASAN UTAMA", f"{selected_indicator} | {first_year}–{last_year} | {unit}")
    k = st.columns(5)
    k[0].metric(f"Nilai {first_year}", fmt(first_value))
    k[1].metric(f"Nilai {last_year}", fmt(last_value))
    k[2].metric("Perubahan absolut", fmt(change), help="Nilai tahun akhir dikurangi nilai tahun awal.")
    k[3].metric("Perubahan relatif", f"{fmt(pct_change)}%" if pd.notna(pct_change) else "—")
    k[4].metric("Rata-rata 5 tahun", fmt(avg))
    st.caption(f"Satuan seluruh nilai: {unit}. Statistik dihitung hanya dari lima observasi tahunan tingkat Provinsi Sumatera Barat.")

    section("GRAFIK TREN DAN PERSENTASE PERUBAHAN 2021–2025", "Grafik garis menampilkan nilai indikator setiap tahun. Label persentase di antara titik menunjukkan perubahan relatif dibandingkan tahun sebelumnya.")
    trend_df = pd.DataFrame({"Tahun": vals.index.astype(int), "Nilai": vals.values})
    trend_fig = go.Figure()
    trend_fig.add_trace(go.Scatter(
        x=trend_df["Tahun"], y=trend_df["Nilai"],
        mode="lines+markers+text", name="Nilai indikator",
        line=dict(color=C["blue"], width=4),
        marker=dict(size=10, color=C["sky"], line=dict(width=1, color="white")),
        text=[fmt(v) for v in trend_df["Nilai"]],
        textposition="top center",
        hovertemplate="Tahun: %{x}<br>Nilai: %{y:,.3f}<extra></extra>"
    ))

    # Persentase perubahan relatif pada setiap interval tahun-ke-tahun.
    for i in range(1, len(trend_df)):
        prev_year = int(trend_df.iloc[i-1]["Tahun"])
        curr_year = int(trend_df.iloc[i]["Tahun"])
        prev_value = float(trend_df.iloc[i-1]["Nilai"])
        curr_value = float(trend_df.iloc[i]["Nilai"])
        pct_interval = ((curr_value - prev_value) / abs(prev_value) * 100) if prev_value != 0 else np.nan
        if pd.notna(pct_interval):
            midpoint_y = (prev_value + curr_value) / 2
            label = f"{pct_interval:+.2f}%".replace(".", ",")
            trend_fig.add_annotation(
                x=(prev_year + curr_year) / 2, y=midpoint_y,
                text=label, showarrow=False,
                font=dict(size=12, color=C["navy"]),
                bgcolor="white", bordercolor=C["pale"], borderwidth=1,
                borderpad=4, yshift=15
            )

    trend_fig.update_layout(
        template="plotly_white", height=470,
        xaxis=dict(tickmode="array", tickvals=TAHUN, ticktext=[str(y) for y in TAHUN], range=[2020.6, 2025.4], dtick=1),
        yaxis_title=f"Nilai ({unit})", xaxis_title="Tahun",
        margin=dict(t=55, b=55, l=55, r=25),
        hovermode="x unified", showlegend=False
    )
    st.plotly_chart(trend_fig, use_container_width=True)
    st.caption("Angka di dekat titik adalah nilai indikator. Persentase di antara titik adalah perubahan relatif: ((nilai tahun sekarang − nilai tahun sebelumnya) ÷ |nilai tahun sebelumnya|) × 100%. Tahun 2021 menjadi tahun dasar sehingga belum memiliki persentase perubahan dari tahun sebelumnya.")
    st.markdown("**Interpretasi grafik:** " + interpret_trend(vals.values, vals.index, unit, selected_indicator))

    if len(trend_df) >= 2:
        annual_changes = []
        for i in range(1, len(trend_df)):
            a = float(trend_df.iloc[i-1]["Nilai"])
            b = float(trend_df.iloc[i]["Nilai"])
            pct = ((b-a) / abs(a) * 100) if a != 0 else np.nan
            annual_changes.append((int(trend_df.iloc[i]["Tahun"]), b-a, pct))
        valid_changes = [x for x in annual_changes if pd.notna(x[2])]
        if valid_changes:
            fastest = max(valid_changes, key=lambda x: x[2])
            slowest = min(valid_changes, key=lambda x: x[2])
            st.markdown(f"**Ringkasan perubahan tahunan:** Persentase kenaikan terbesar terjadi pada interval menuju {fastest[0]} ({fastest[2]:+.2f}%), sedangkan perubahan relatif terendah terjadi pada interval menuju {slowest[0]} ({slowest[2]:+.2f}%). Persentase ini menunjukkan perubahan dari tahun sebelumnya, bukan penyebab perubahan.")

    section("STATISTIK DESKRIPTIF LIMA TAHUN", "Ukuran ringkas dihitung dari lima nilai tahunan pada tingkat provinsi, bukan dari 19 kabupaten/kota.")
    stat_rows = [
        ("Jumlah observasi", len(vals), "tahun"), ("Jumlah nilai", vals.sum(), unit),
        ("Mean", avg, unit), ("Median", median, unit), ("Minimum", vals.min(), unit),
        ("Maksimum", vals.max(), unit), ("Rentang", vals.max()-vals.min(), unit),
        ("Standar deviasi populasi", sd, unit), ("Koefisien variasi", cv, "%")
    ]
    st.dataframe(
        pd.DataFrame([
            {
                "Ukuran": a,
                "Nilai": str(int(b)) if a == "Jumlah observasi" else (b if isinstance(b, str) else fmt(b, 4)),
                "Satuan": c
            }
            for a, b, c in stat_rows
        ]),
        hide_index=True,
        use_container_width=True
    )
    st.caption("Karena seluruh lima tahun yang diminta dianalisis, standar deviasi ditampilkan sebagai ukuran penyebaran populasi dari periode 2021–2025. CV = SD populasi ÷ |mean| × 100%.")
    st.markdown(f"**Interpretasi statistik:** Rata-rata lima tahun sebesar {fmt(avg)} {unit}, dengan median {fmt(median)} {unit}. Rentang antara nilai minimum dan maksimum sebesar {fmt(vals.max()-vals.min())} {unit}; standar deviasi {fmt(sd)} {unit} menggambarkan variasi nilai antar tahun dalam periode pengamatan.")

    section("TABEL DATA PROVINSI 2021–2025", "Nilai setiap indikator tingkat provinsi dari tahun ke tahun.")
    all_table = prov_view[["Kelompok", "Indikator", *TAHUN]].copy()
    for y in TAHUN:
        all_table[y] = all_table[y].map(lambda x: fmt(x) if pd.notna(x) else "—")
    st.dataframe(all_table.rename(columns={"Kelompok":"Kelompok indikator"}), hide_index=True, use_container_width=True)
    st.markdown(f"**Interpretasi tabel:** Saat ini ditampilkan {len(prov_view)} indikator dari kelompok **{selected_group.lower() if selected_group != 'Semua kelompok' else 'pembangunan manusia, kemiskinan dan daya beli, serta ekonomi dan ketenagakerjaan'}**. Nilai disajikan per tahun agar perubahan setiap indikator dapat ditelusuri tanpa mencampur satuan yang berbeda.")

    section("RINGKASAN PERUBAHAN SELURUH INDIKATOR", "Perbandingan nilai awal dan akhir periode untuk setiap indikator.")
    summary_rows = []
    for _, row in prov_view.iterrows():
        a, b = row[2021], row[2025]
        diff = float(b-a) if pd.notna(a) and pd.notna(b) else np.nan
        rel = (diff / abs(float(a)) * 100) if pd.notna(diff) and float(a) != 0 else np.nan
        summary_rows.append({"Kelompok":row["Kelompok"], "Indikator":row["Indikator"], "Nilai 2021":fmt(a), "Nilai 2025":fmt(b), "Perubahan absolut":fmt(diff), "Perubahan relatif":f"{fmt(rel)}%" if pd.notna(rel) else "—"})
    st.dataframe(pd.DataFrame(summary_rows), hide_index=True, use_container_width=True)
    st.caption("Catatan interpretasi: kenaikan indikator seperti IPM, UHH, atau pengeluaran memiliki makna berbeda dari kenaikan garis kemiskinan atau pengangguran. Karena itu perubahan ditampilkan secara deskriptif dan tidak otomatis diberi label baik/buruk.")

# ============================================================
# 1. DASHBOARD INDIKATOR
# ============================================================
elif page=="Dashboard Indikator":
    section("DASHBOARD INDIKATOR","Ringkasan, klasifikasi interval, grafik, peringkat wilayah, dan statistik deskriptif lengkap.")
    code,year=shared_filters("dash")
    chart_type=st.selectbox("Jenis visualisasi",["Grafik Batang","Histogram","Boxplot","Tren 2021–2025"],key="chart_dash")
    meta=INDIKATOR[code]; unit=meta["satuan"]
    all_ind=data[data.Kode==code].copy()
    d=all_ind[all_ind.Tahun==year].sort_values("Nilai",ascending=False).copy()
    v=d.Nilai.dropna()
    if v.empty: st.warning("Data tidak tersedia."); st.stop()
    avg,med,sd=v.mean(),v.median(),v.std(ddof=0)
    section("RINGKASAN INDIKATOR",f"{meta['nama']} | Tahun {year} | Satuan: {unit}")
    cols=st.columns(6)
    for col,(label,val) in zip(cols,[("Rata-rata",fmt(avg)),("Median",fmt(med)),("SD Populasi",fmt(sd)),("Maksimum",fmt(v.max())),("Minimum",fmt(v.min())),("Jumlah wilayah",str(v.count()))]):
        col.metric(label,val)
    hi=d.loc[d.Nilai.idxmax(),"Wilayah"]; lo=d.loc[d.Nilai.idxmin(),"Wilayah"]
    st.info(f"**Kelompok:** {meta['kelompok']}  \n**Nilai tertinggi:** {hi} ({fmt(v.max())} {unit})  \n**Nilai terendah:** {lo} ({fmt(v.min())} {unit})")

    section("KLASIFIKASI INTERVAL","Pengelompokan nilai kabupaten/kota ke dalam kategori rendah, sedang, dan tinggi.")
    bounds=INTERVAL.get(code,{})
    if bounds:
        st.dataframe(pd.DataFrame([{"Kategori":k,"Batas interval":f"{fmt(a)} – {fmt(b)} {unit}"} for k,(a,b) in bounds.items()]),hide_index=True,use_container_width=True)
        counts=d.Kategori.value_counts().reindex(["Rendah","Sedang","Tinggi"],fill_value=0).rename_axis("Kategori").reset_index(name="Jumlah wilayah")
        fcat=px.bar(counts,x="Kategori",y="Jumlah wilayah",color="Kategori",text="Jumlah wilayah",color_discrete_map=CAT_COLORS)
        fcat.update_layout(template="plotly_white",height=320,showlegend=False)
        st.plotly_chart(fcat,use_container_width=True)
        count_map = counts.set_index("Kategori")["Jumlah wilayah"].to_dict()
        dominant = max(count_map, key=count_map.get) if count_map else "Tidak tersedia"
        st.markdown(f"**Interpretasi klasifikasi:** Kategori yang paling banyak ditempati adalah **{dominant}**, yaitu {count_map.get(dominant, 0)} kabupaten/kota. Kategori menunjukkan posisi nilai relatif terhadap rentang indikator. Untuk indikator seperti kemiskinan dan pengangguran, nilai atau kategori yang lebih tinggi tidak selalu menunjukkan kondisi yang lebih baik.")
    else: st.warning("Interval kategori tidak ditemukan pada sheet indikator ini.")

    section("VISUALISASI DATA",f"{meta['nama']} pada {year}; warna menunjukkan kategori interval.")
    if chart_type=="Grafik Batang":
        fig=px.bar(d.sort_values("Nilai"),x="Nilai",y="Wilayah",orientation="h",color="Kategori",text="Nilai",color_discrete_map=CAT_COLORS)
        fig.update_traces(texttemplate="%{text:.2f}",textposition="outside")
        fig.update_layout(template="plotly_white",height=650,xaxis_title=f"Nilai ({unit})",yaxis_title="",xaxis=dict(nticks=8,automargin=True),margin=dict(l=15,r=55,t=30,b=45))
    elif chart_type=="Histogram":
        fig=px.histogram(d,x="Nilai",color="Kategori",nbins=10,color_discrete_map=CAT_COLORS)
        fig.add_vline(x=avg,line_dash="dash",line_color=C["red"],annotation_text="Rata-rata")
        fig.add_vline(x=med,line_dash="dot",line_color=C["teal"],annotation_text="Median")
        fig.update_layout(template="plotly_white",height=430,xaxis_title=f"Nilai ({unit})")
    elif chart_type=="Boxplot":
        fig=px.box(d,y="Nilai",points="all",hover_name="Wilayah",color_discrete_sequence=[C["blue"]])
        fig.update_layout(template="plotly_white",height=430,yaxis_title=f"Nilai ({unit})")
    else:
        trend=all_ind.groupby("Tahun",as_index=False).Nilai.mean()
        fig=px.line(trend,x="Tahun",y="Nilai",markers=True,text="Nilai")
        fig.update_traces(line=dict(color=C["blue"],width=4),marker=dict(size=10,color=C["blue"],line=dict(width=1.5,color="white")),textposition="top center")
        fig.update_layout(template="plotly_white",height=430,xaxis_title="Tahun",yaxis_title=f"Rata-rata ({unit})",xaxis=dict(tickmode="array",tickvals=TAHUN))
    st.plotly_chart(fig,use_container_width=True)
    if chart_type == "Grafik Batang":
        st.markdown(f"**Interpretasi grafik batang:** Grafik membandingkan nilai {meta['nama'].lower()} antar {len(d)} kabupaten/kota pada {year}. Wilayah dengan batang terpanjang adalah **{hi}** ({fmt(v.max())} {unit}), sedangkan terpendek **{lo}** ({fmt(v.min())} {unit}). Jarak keduanya sebesar {fmt(v.max()-v.min())} {unit}.")
    elif chart_type == "Histogram":
        st.markdown(f"**Interpretasi histogram:** Sebagian besar nilai terkonsentrasi pada rentang sekitar {fmt(v.min())}–{fmt(v.max())} {unit}. Garis rata-rata ({fmt(avg)}) dan median ({fmt(med)}) membantu melihat pusat distribusi; jika keduanya berjauhan, distribusi dapat dipengaruhi nilai yang relatif ekstrem.")
    elif chart_type == "Boxplot":
        st.markdown(f"**Interpretasi boxplot:** Median berada pada {fmt(med)} {unit}; 50% nilai tengah berada antara Q1 {fmt(v.quantile(.25))} dan Q3 {fmt(v.quantile(.75))} {unit}. Titik-titik menunjukkan nilai masing-masing kabupaten/kota, sehingga variasi dan kemungkinan nilai ekstrem dapat dibandingkan.")
    else:
        trend_values = all_ind.groupby("Tahun").Nilai.mean().reindex(TAHUN).dropna()
        st.markdown("**Interpretasi tren:** " + interpret_trend(trend_values.values, trend_values.index, unit, meta["nama"]))

    section("PERINGKAT KABUPATEN/KOTA",f"Urutan nilai tertinggi ke terendah | {year} | {unit}")
    rank=d[["Wilayah","Nilai","Kategori"]].copy()
    rank["Peringkat"]=rank["Nilai"].rank(ascending=False,method="average")
    rank=rank.sort_values(["Nilai","Wilayah"],ascending=[False,True])
    rank=rank.rename(columns={"Wilayah":"Kabupaten/Kota","Nilai":f"Nilai ({unit})"})
    rank=rank[["Peringkat","Kabupaten/Kota",f"Nilai ({unit})","Kategori"]]
    st.dataframe(rank,hide_index=True,use_container_width=True)
    top_rank=rank["Peringkat"].min()
    bottom_rank=rank["Peringkat"].max()
    top_names=", ".join(rank.loc[rank["Peringkat"]==top_rank,"Kabupaten/Kota"].astype(str))
    bottom_names=", ".join(rank.loc[rank["Peringkat"]==bottom_rank,"Kabupaten/Kota"].astype(str))
    st.markdown(f"**Interpretasi peringkat:** Peringkat tertinggi ditempati {top_names} (peringkat {fmt(top_rank,1)}) dengan nilai maksimum {fmt(v.max())} {unit}. Peringkat terbawah ditempati {bottom_names} (peringkat {fmt(bottom_rank,1)}) dengan nilai minimum {fmt(v.min())} {unit}. Wilayah dengan nilai sama memperoleh peringkat rata-rata (*average rank*), sehingga peringkat dapat berupa desimal.")

    section("STATISTIK DESKRIPTIF LENGKAP","Perhitungan berdasarkan seluruh kabupaten/kota yang memiliki nilai pada tahun terpilih.")
    mode=v.mode()
    mode_txt=", ".join(fmt(x,4) for x in mode.tolist()) if len(mode) and len(mode)<len(v) else "Tidak ada modus tunggal"
    q1,q2,q3=v.quantile(.25),v.quantile(.50),v.quantile(.75)
    sds=v.std(ddof=1); mean=v.mean()
    cv=(sds/mean*100) if mean!=0 else np.nan
    desc=[
        ("Jumlah observasi (N)",len(v),"wilayah"),("Jumlah nilai (total)",v.sum(),unit),
        ("Rata-rata (mean)",mean,unit),("Median",q2,unit),("Modus",mode_txt,unit),
        ("Minimum",v.min(),unit),("Kuartil 1 (Q1)",q1,unit),("Kuartil 2 (Q2)",q2,unit),
        ("Kuartil 3 (Q3)",q3,unit),("Maksimum",v.max(),unit),("Rentang (range)",v.max()-v.min(),unit),
        ("Interquartile range (IQR)",q3-q1,unit),("Varians sampel",v.var(ddof=1),unit+"²"),
        ("Standar deviasi sampel",sds,unit),("Varians populasi",v.var(ddof=0),unit+"²"),
        ("Standar deviasi populasi",v.std(ddof=0),unit),("Koefisien variasi (CV)",cv,"%"),
        ("Skewness",v.skew(),"tanpa satuan"),("Kurtosis",v.kurt(),"tanpa satuan")
    ]
    st.dataframe(
        pd.DataFrame([
            {
                "Ukuran statistik": a,
                "Nilai": (
                    str(int(b)) if a == "Jumlah observasi (N)"
                    else b if isinstance(b, str)
                    else fmt(b, 4)
                ),
                "Satuan": c
            }
            for a, b, c in desc
        ]),
        hide_index=True,
        use_container_width=True
    )
    st.caption("Varians/SD sampel menggunakan pembagi N−1; populasi menggunakan pembagi N. CV = SD sampel ÷ mean × 100%.")
    st.markdown(f"**Interpretasi statistik:** Sebanyak {len(v)} wilayah dianalisis. Nilai rata-rata {fmt(mean)} dan median {fmt(q2)} {unit}; rentang sebesar {fmt(v.max()-v.min())} {unit} menunjukkan selisih antara nilai tertinggi dan terendah. Koefisien variasi {fmt(cv)}% merangkum penyebaran relatif terhadap rata-rata. Ukuran ini bersifat deskriptif dan perlu dibaca sesuai karakter indikator.")

# ============================================================
# 2. PETA TEMATIK INTERAKTIF - PERBAIKAN BIG
# ============================================================
elif page=="Peta Tematik":

    section(
        "PETA TEMATIK SUMATERA BARAT",
        "Peta interaktif 19 kabupaten/kota berdasarkan indikator dan tahun terpilih."
    )

    code, year = shared_filters("map")
    meta = INDIKATOR[code]
    unit = meta["satuan"]

    d = data[
        (data.Kode == code) &
        (data.Tahun == year)
    ].copy()

    d["Nama_norm"] = d["Wilayah"].map(normalize_name)
    d["Kategori"] = d["Nilai"].map(
        lambda x: category(x, INTERVAL.get(code, {}))
    )

    bounds = INTERVAL.get(code, {})

    if bounds:
        st.caption(
            "Interval kategori: " +
            " | ".join([
                f"{k}: {fmt(a)}–{fmt(b)} {unit}"
                for k, (a, b) in bounds.items()
            ])
        )

    st.markdown("### Peta Kabupaten/Kota Sumatera Barat")

    geojson = None
    error_message = None
    sumber_peta = None

    with st.spinner("Memuat batas administrasi Sumatera Barat..."):
        try:
            geojson, sumber_peta = fetch_sumbar_geojson()
        except Exception as e:
            error_message = str(e)

    if geojson is not None:

        features_cocok = []

        # Mencocokkan nama wilayah BIG dengan nama di Excel
        for feature in geojson.get("features", []):

            props = feature.get("properties", {})

            nama_big = props.get("WADMKK", "")

            if not nama_big:
                nama_big = props.get("NAMOBJ", "")

            nama_normal = normalize_name(nama_big)

            cocok = d[
                d["Nama_norm"] == nama_normal
            ]

            # Pencocokan alternatif jika nama tidak persis sama
            if cocok.empty:
                cocok = d[
                    d["Nama_norm"].apply(
                        lambda x: (
                            x in nama_normal or
                            nama_normal in x
                        )
                    )
                ]

            if cocok.empty:
                continue

            baris = cocok.iloc[0]

            # Menghitung peringkat wilayah
            peringkat = float(
                d["Nilai"].rank(
                    ascending=False,
                    method="average"
                )[cocok.index[0]]
            )

            # Menambahkan informasi indikator ke poligon
            props["nama_wilayah_excel"] = str(baris["Wilayah"])
            props["nilai_indikator"] = float(baris["Nilai"])
            props["kategori_interval"] = str(baris["Kategori"])
            props["peringkat_wilayah"] = peringkat
            props["satuan_indikator"] = unit

            features_cocok.append(feature)

        geojson["features"] = features_cocok

        if features_cocok:

            # Membuat peta
            peta = folium.Map(
                location=[-0.6, 100.6],
                zoom_start=7,
                tiles="CartoDB positron",
                control_scale=True
            )

            # Pewarnaan berdasarkan kategori interval
            def warna_wilayah(feature):

                kategori = feature["properties"].get(
                    "kategori_interval",
                    "Tidak tersedia"
                )

                return {
                    "fillColor": CAT_COLORS.get(
                        kategori,
                        "#AAB7C4"
                    ),
                    "color": "#FFFFFF",
                    "weight": 1.5,
                    "fillOpacity": 0.80
                }

            # Menambahkan poligon dan informasi saat diklik
            folium.GeoJson(
                geojson,
                name="Kategori indikator",

                style_function=warna_wilayah,

                highlight_function=lambda feature: {
                    "weight": 3,
                    "color": "#164B78",
                    "fillOpacity": 0.95
                },

                tooltip=folium.GeoJsonTooltip(
                    fields=[
                        "nama_wilayah_excel",
                        "nilai_indikator",
                        "kategori_interval"
                    ],
                    aliases=[
                        "Kabupaten/Kota:",
                        "Nilai indikator:",
                        "Kategori:"
                    ],
                    localize=True,
                    sticky=True
                ),

                popup=folium.GeoJsonPopup(
                    fields=[
                        "nama_wilayah_excel",
                        "nilai_indikator",
                        "kategori_interval",
                        "peringkat_wilayah",
                        "satuan_indikator"
                    ],
                    aliases=[
                        "Kabupaten/Kota:",
                        "Nilai:",
                        "Kategori:",
                        "Peringkat:",
                        "Satuan:"
                    ],
                    localize=True
                )
            ).add_to(peta)

            folium.LayerControl().add_to(peta)

            # Menampilkan peta di Streamlit
            st_folium(
                peta,
                use_container_width=True,
                height=620,
                returned_objects=[]
            )

            # Legenda peta
            st.markdown("### Legenda Kategori")

            l1, l2, l3 = st.columns(3)

            l1.markdown(
                f"<div style='background:{CAT_COLORS['Rendah']};"
                "padding:12px;border-radius:8px;color:white;"
                "text-align:center;font-weight:bold'>RENDAH</div>",
                unsafe_allow_html=True
            )

            l2.markdown(
                f"<div style='background:{CAT_COLORS['Sedang']};"
                "padding:12px;border-radius:8px;color:white;"
                "text-align:center;font-weight:bold'>SEDANG</div>",
                unsafe_allow_html=True
            )

            l3.markdown(
                f"<div style='background:{CAT_COLORS['Tinggi']};"
                "padding:12px;border-radius:8px;color:white;"
                "text-align:center;font-weight:bold'>TINGGI</div>",
                unsafe_allow_html=True
            )

            # Tabel pendamping
            section(
                "DATA WILAYAH PADA PETA",
                f"{meta['nama']} | Tahun {year}"
            )

            tabel_peta = d[
                ["Wilayah", "Nilai", "Kategori"]
            ].copy()

            tabel_peta["Peringkat"] = (
                tabel_peta["Nilai"]
                 .rank(ascending=False, method="average")
            )

            tabel_peta = tabel_peta.sort_values(
                "Nilai",
                ascending=False
            )

            tabel_peta = tabel_peta.rename(
                columns={
                    "Wilayah": "Kabupaten/Kota",
                    "Nilai": f"Nilai ({unit})"
                }
            )

            st.dataframe(
                tabel_peta,
                hide_index=True,
                use_container_width=True
            )
            top_map = tabel_peta.iloc[0]
            bottom_map = tabel_peta.iloc[-1]
            st.markdown(f"**Interpretasi peta:** Pada {year}, nilai tertinggi terdapat di **{top_map['Kabupaten/Kota']}** ({fmt(top_map[f'Nilai ({unit})'])} {unit}), sedangkan nilai terendah terdapat di **{bottom_map['Kabupaten/Kota']}** ({fmt(bottom_map[f'Nilai ({unit})'])} {unit}). Perbedaan warna memperlihatkan persebaran kategori indikator antarwilayah.")

        else:

            st.warning(
                "Sebagian wilayah belum dapat ditampilkan pada peta. "
                "Rincian nilai setiap wilayah tetap dapat dilihat pada tabel berikut."
            )

            st.dataframe(
                d[["Wilayah", "Nilai", "Kategori"]],
                hide_index=True,
                use_container_width=True
            )

    else:

        st.error(
            "Peta belum dapat ditampilkan. " +
            str(error_message)
        )

        st.info(
            "Dashboard indikator, analisis wilayah, "
            "dan korelasi Spearman tetap dapat digunakan."
        )

        st.dataframe(
            d[["Wilayah", "Nilai", "Kategori"]]
            .sort_values("Nilai", ascending=False),
            hide_index=True,
            use_container_width=True
        )

# ============================================================
# 3. PROFIL / ANALISIS KABUPATEN-KOTA
# ============================================================
elif page=="Analisis Kabupaten/Kota":
    section("ANALISIS KABUPATEN/KOTA","Profil setiap wilayah, perkembangan 2021–2025, perbandingan dengan rata-rata seluruh kabupaten/kota, dan statistik deskriptif.")
    region=st.selectbox("Pilih kabupaten/kota",REGIONS)
    region_data=data[data.Wilayah==region].copy()
    st.markdown(f"### {region}")
    st.caption("Perkembangan indikator ditampilkan untuk periode 2021–2025.")
    a,b=st.columns(2)
    with a:
        indicator=st.selectbox("Pilih indikator untuk melihat tren",CODES,format_func=lambda k:INDIKATOR[k]["nama"],key="profile_ind")
    with b:
        year=st.selectbox("Tahun untuk perbandingan",TAHUN,index=4,key="profile_year")
    meta=INDIKATOR[indicator]
    one=region_data[region_data.Kode==indicator].sort_values("Tahun")
    all_year=data[(data.Kode==indicator)&(data.Tahun==year)]
    chosen=one[one.Tahun==year]
    if chosen.empty: st.warning("Nilai wilayah tidak tersedia pada tahun terpilih.")
    else:
        value=float(chosen.iloc[0].Nilai)
        avg=all_year.Nilai.mean()
        cat=category(value,INTERVAL.get(indicator,{}))
        rank=float(all_year.Nilai.rank(ascending=False,method="average")[all_year.Wilayah==region].iloc[0])
        k=st.columns(4)
        k[0].metric("Nilai wilayah",fmt(value))
        k[0].caption(f"Satuan: {meta['satuan']}")
        k[1].metric("Kategori",cat)
        jumlah_wilayah = all_year["Wilayah"].nunique()
        k[2].metric("Peringkat",f"{fmt(rank,1)} dari {jumlah_wilayah}")
        k[3].metric("Rata-rata 19 wilayah",fmt(avg))
        k[3].caption(f"Satuan: {meta['satuan']}")
        diff=value-avg
        if diff>0: st.success(f"Nilai {region} berada {fmt(abs(diff))} {meta['satuan']} di atas rata-rata kabupaten/kota pada {year}.")
        elif diff<0: st.info(f"Nilai {region} berada {fmt(abs(diff))} {meta['satuan']} di bawah rata-rata kabupaten/kota pada {year}.")
        else: st.info("Nilai wilayah sama dengan rata-rata kabupaten/kota.")
        section("TREN INDIKATOR 2021–2025",meta["nama"])
        fig=px.line(one,x="Tahun",y="Nilai",markers=True,text="Nilai")
        fig.update_traces(line=dict(color=C["blue"],width=4),marker=dict(size=11,color=C["blue"],line=dict(width=1.5,color="white")),textposition="top center")
        fig.update_layout(template="plotly_white",height=400,yaxis_title=f"Nilai ({meta['satuan']})",xaxis=dict(tickmode="array",tickvals=TAHUN))
        st.plotly_chart(fig,use_container_width=True)
        st.markdown("**Interpretasi tren wilayah:** " + interpret_trend(one.sort_values("Tahun").Nilai.values, one.sort_values("Tahun").Tahun.values, meta["satuan"], f"{meta['nama']} di {region}"))
        if len(one)>=2:
            change=float(one.iloc[-1].Nilai-one.iloc[0].Nilai)
            st.metric("Perubahan 2021–2025",fmt(change),meta["satuan"])
    section("RINGKASAN SELURUH INDIKATOR WILAYAH",f"Nilai {region} dibandingkan rata-rata kabupaten/kota pada {year}.")
    rows=[]
    for code in CODES:
        sub=region_data[(region_data.Kode==code)&(region_data.Tahun==year)]
        peer=data[(data.Kode==code)&(data.Tahun==year)]
        if sub.empty: continue
        val=float(sub.iloc[0].Nilai); mean=peer.Nilai.mean()
        rows.append({"Indikator":INDIKATOR[code]["nama"],"Nilai wilayah":fmt(val),"Rata-rata daerah":fmt(mean),"Kategori":category(val,INTERVAL.get(code,{})),"Selisih dari rata-rata":fmt(val-mean),"Satuan":INDIKATOR[code]["satuan"]})
    st.dataframe(pd.DataFrame(rows),hide_index=True,use_container_width=True)
    if rows:
        above = sum(1 for item in rows if float(item["Selisih dari rata-rata"].replace(".", "").replace(",", ".")) > 0)
        below = sum(1 for item in rows if float(item["Selisih dari rata-rata"].replace(".", "").replace(",", ".")) < 0)
        st.markdown(f"**Interpretasi ringkasan wilayah:** Pada {year}, tabel menampilkan {len(rows)} indikator untuk {region}. Perbandingan nilai dengan rata-rata daerah disajikan per indikator dan satuan masing-masing; jumlah indikator di atas rata-rata: {above}, sedangkan di bawah rata-rata: {below}. Perbedaan arah tersebut tidak otomatis berarti kinerja lebih baik atau lebih buruk karena makna indikator berbeda.")
    section("STATISTIK DESKRIPTIF WILAYAH","Statistik dihitung dari seluruh nilai indikator yang tersedia untuk wilayah terpilih, bukan gabungan satuan.")
    # Statistics by indicator across years, not mixing units
    desc_rows=[]
    for code in CODES:
        vals=region_data.loc[region_data.Kode==code,"Nilai"].dropna()
        if vals.empty: continue
        desc_rows.append({"Indikator":INDIKATOR[code]["nama"],"Mean 2021–2025":fmt(vals.mean()),"Median":fmt(vals.median()),"Minimum":fmt(vals.min()),"Maksimum":fmt(vals.max()),"Perubahan awal-akhir":fmt(vals.iloc[-1]-vals.iloc[0]),"Satuan":INDIKATOR[code]["satuan"]})
    st.dataframe(pd.DataFrame(desc_rows),hide_index=True,use_container_width=True)

# ============================================================
# 5. SCORING PRIORITAS WILAYAH & RUJUKAN POLICY BRIEF
# ============================================================
elif page == "Scoring & Policy Brief":
    section(
        "SCORING PRIORITAS PEMBANGUNAN WILAYAH",
        "Pemeringkatan relatif 19 kabupaten/kota berdasarkan 12 indikator selama 2021–2025."
    )

    if not os.path.exists(FILE_SCORING):
        st.error(
            f"File sumber scoring **{FILE_SCORING}** belum ditemukan. "
            "Unggah file tersebut ke repository GitHub pada folder yang sama dengan app.py."
        )
        st.stop()

    try:
        score_df = pd.read_excel(FILE_SCORING, sheet_name="Hasil", header=3)
        score_df.columns = [str(c).strip() for c in score_df.columns]
        score_df = score_df.dropna(subset=["Kabupaten/Kota"]).copy()
        score_df = score_df[score_df["Kabupaten/Kota"].astype(str).str.strip().ne("Kabupaten/Kota")]
        score_df = score_df[score_df["Kabupaten/Kota"].astype(str).str.strip().ne("")]
        numeric_cols = [
            "Skor Pembangunan Manusia", "Skor Kemiskinan",
            "Skor Ekonomi", "Skor Akhir", "Peringkat"
        ]
        for col in numeric_cols:
            score_df[col] = pd.to_numeric(score_df[col], errors="coerce")
        score_df = score_df.dropna(subset=["Skor Akhir", "Peringkat"])
        score_df = score_df.sort_values(["Peringkat", "Kabupaten/Kota"]).reset_index(drop=True)
    except Exception as exc:
        st.error(f"Data scoring tidak dapat dibaca: {exc}")
        st.stop()

    st.info(
        "Skor menunjukkan tingkat prioritas relatif. Semakin tinggi skor akhir, "
        "semakin besar kebutuhan perhatian relatif suatu kabupaten/kota dibandingkan wilayah lain."
    )

    top5 = score_df.nsmallest(5, "Peringkat")
    top1 = top5.iloc[0]
    kpi = st.columns(4)
    kpi[0].metric("Wilayah dianalisis", f"{len(score_df)}")
    kpi[1].metric("Indikator scoring", "12")
    kpi[2].metric("Periode", "2021–2025")
    kpi[3].metric("Skor prioritas tertinggi", f"{top1['Skor Akhir']:.3f}".replace(".", ","), str(top1["Kabupaten/Kota"]))

    section("LIMA WILAYAH DENGAN PRIORITAS TERTINGGI", "Urutan mengikuti skor akhir hasil pengolahan peringkat rata-rata 2021–2025.")
    top_view = top5[[
        "Peringkat", "Kabupaten/Kota", "Skor Pembangunan Manusia",
        "Skor Kemiskinan", "Skor Ekonomi", "Skor Akhir"
    ]].copy()
    top_view.columns = [
        "Peringkat", "Kabupaten/Kota", "Pembangunan manusia",
        "Kemiskinan dan daya beli", "Ekonomi dan ketenagakerjaan", "Skor akhir"
    ]
    st.dataframe(top_view.style.format({
        "Peringkat": "{:.0f}",
        "Pembangunan manusia": "{:.3f}",
        "Kemiskinan dan daya beli": "{:.3f}",
        "Ekonomi dan ketenagakerjaan": "{:.3f}",
        "Skor akhir": "{:.3f}"
    }), hide_index=True, use_container_width=True)

    fig_top = px.bar(
        top5.sort_values("Skor Akhir", ascending=True),
        x="Skor Akhir", y="Kabupaten/Kota", orientation="h",
        text="Skor Akhir",
        color="Skor Akhir",
        color_continuous_scale=["#8DBCE8", "#005BBB", "#0B2E59"],
        labels={"Skor Akhir": "Skor prioritas", "Kabupaten/Kota": ""}
    )
    fig_top.update_traces(texttemplate="%{text:.3f}", textposition="outside")
    fig_top.update_layout(
        template="plotly_white", height=390,
        coloraxis_showscale=False,
        xaxis_title="Skor akhir (semakin tinggi = prioritas relatif semakin tinggi)",
        yaxis_title=""
    )
    st.plotly_chart(fig_top, use_container_width=True)
    st.markdown(
        f"**Interpretasi:** {top1['Kabupaten/Kota']} menempati peringkat pertama "
        f"dengan skor {top1['Skor Akhir']:.3f}. Lima wilayah teratas adalah "
        + ", ".join(top5["Kabupaten/Kota"].astype(str).tolist())
        + ". Urutan ini menunjukkan prioritas relatif berdasarkan indikator dan bobot yang digunakan, "
          "bukan penilaian mutlak atas seluruh aspek kesejahteraan."
    )

    section("PERINGKAT LENGKAP 19 KABUPATEN/KOTA", "Gunakan tabel ini untuk membandingkan skor tiap dimensi dan skor gabungan.")
    all_view = score_df[[
        "Peringkat", "Kabupaten/Kota", "Skor Pembangunan Manusia",
        "Skor Kemiskinan", "Skor Ekonomi", "Skor Akhir"
    ]].copy()
    all_view.columns = [
        "Peringkat", "Kabupaten/Kota", "Pembangunan manusia",
        "Kemiskinan dan daya beli", "Ekonomi dan ketenagakerjaan", "Skor akhir"
    ]
    st.dataframe(all_view.style.format({
        "Peringkat": "{:.1f}",
        "Pembangunan manusia": "{:.3f}",
        "Kemiskinan dan daya beli": "{:.3f}",
        "Ekonomi dan ketenagakerjaan": "{:.3f}",
        "Skor akhir": "{:.3f}"
    }), hide_index=True, use_container_width=True)

    section("METODOLOGI SCORING", "Metode disusun mengikuti lembar perhitungan pada berkas analisis kelompok.")
    st.markdown("""
**Tahap 1 — Menghitung peringkat setiap indikator**

- Data mencakup 19 kabupaten/kota dan lima tahun (2021–2025).
- Setiap indikator diperingkatkan per tahun.
- Peringkat menggunakan metode *average rank*. Jika dua atau lebih wilayah memiliki nilai sama (*ties*), mereka memperoleh rata-rata posisi peringkat yang ditempati.
- Arah peringkat disesuaikan dengan makna indikator agar peringkat lebih tinggi selalu menunjukkan kondisi yang lebih membutuhkan perhatian.

**Tahap 2 — Menghitung rata-rata peringkat 2021–2025**

Peringkat masing-masing kabupaten/kota pada setiap indikator dirata-ratakan selama lima tahun. Dengan demikian, skor tidak hanya bergantung pada kondisi satu tahun.

**Tahap 3 — Menghitung skor dimensi**

Skor dimensi merupakan gabungan berbobot dari indikator di dalam dimensi. Bobot indikator mengikuti lembar `Hasil` pada berkas analisis.
""")

    weights = pd.DataFrame([
        ["Pembangunan manusia", "IPM", "70%"],
        ["Pembangunan manusia", "UHH", "7,5%"],
        ["Pembangunan manusia", "HLS", "7,5%"],
        ["Pembangunan manusia", "RLS", "7,5%"],
        ["Pembangunan manusia", "PRP", "7,5%"],
        ["Kemiskinan dan daya beli", "PK", "70%"],
        ["Kemiskinan dan daya beli", "P1", "15%"],
        ["Kemiskinan dan daya beli", "P2", "15%"],
        ["Ekonomi dan ketenagakerjaan", "Pertumbuhan PDRB ADHK", "35%"],
        ["Ekonomi dan ketenagakerjaan", "TPT", "35%"],
        ["Ekonomi dan ketenagakerjaan", "PDRB per Kapita ADHB", "15%"],
        ["Ekonomi dan ketenagakerjaan", "TPAK", "15%"],
    ], columns=["Dimensi", "Indikator", "Bobot dalam dimensi"])
    st.dataframe(weights, hide_index=True, use_container_width=True)

    st.markdown("""
**Rumus skor dimensi:**

- Pembangunan manusia = (IPM × 70%) + (UHH × 7,5%) + (HLS × 7,5%) + (RLS × 7,5%) + (PRP × 7,5%).
- Kemiskinan dan daya beli = (PK × 70%) + (P1 × 15%) + (P2 × 15%).
- Ekonomi dan ketenagakerjaan = (Pertumbuhan PDRB ADHK × 35%) + (TPT × 35%) + (PDRB per Kapita ADHB × 15%) + (TPAK × 15%).

**Tahap 4 — Menghitung skor akhir**

Skor akhir adalah rata-rata dari tiga skor dimensi:

\\[
\\text{Skor Akhir} = \\frac{\\text{Skor Pembangunan Manusia} + \\text{Skor Kemiskinan} + \\text{Skor Ekonomi}}{3}
\\]

Ketiga dimensi memiliki bobot yang sama pada skor akhir (masing-masing sepertiga). Wilayah diurutkan dari skor akhir tertinggi ke terendah; skor tertinggi menjadi prioritas relatif tertinggi.
""")

    section("ARAH PERINGKAT DAN PENANGANAN TIES", "Arah ranking dibuat konsisten: peringkat lebih besar berarti kondisi relatif lebih perlu diperhatikan.")
    direction_df = pd.DataFrame([
        ["IPM, UHH, HLS, RLS, PRP", "Nilai rendah mendapat peringkat lebih tinggi"],
        ["PK, P1, P2", "Nilai tinggi mendapat peringkat lebih tinggi"],
        ["Pertumbuhan PDRB ADHK, PDRB per Kapita ADHB, TPAK", "Nilai rendah mendapat peringkat lebih tinggi"],
        ["TPT", "Nilai tinggi mendapat peringkat lebih tinggi"],
    ], columns=["Indikator", "Aturan peringkat"])
    st.dataframe(direction_df, hide_index=True, use_container_width=True)
    st.caption(
        "Contoh ties: bila dua wilayah menempati posisi peringkat 2 dan 3 dengan nilai sama, "
        "keduanya memperoleh peringkat 2,5. Peringkat rata-rata dipertahankan dalam perhitungan skor."
    )

    section("ANALISIS PROFIL WILAYAH", "Pilih satu wilayah untuk melihat aspek yang paling membutuhkan perhatian.")
    selected_region = st.selectbox(
        "Pilih kabupaten/kota",
        score_df["Kabupaten/Kota"].astype(str).tolist(),
        index=0,
        key="scoring_region"
    )
    selected = score_df[score_df["Kabupaten/Kota"].astype(str) == selected_region].iloc[0]
    dim_scores = pd.DataFrame({
        "Dimensi": ["Pembangunan manusia", "Kemiskinan dan daya beli", "Ekonomi dan ketenagakerjaan"],
        "Skor": [
            selected["Skor Pembangunan Manusia"],
            selected["Skor Kemiskinan"],
            selected["Skor Ekonomi"]
        ]
    }).sort_values("Skor", ascending=False)
    c1, c2 = st.columns([1, 1.5])
    with c1:
        st.metric("Peringkat prioritas", f"{selected['Peringkat']:.1f} dari {len(score_df)}")
        st.metric("Skor akhir", f"{selected['Skor Akhir']:.3f}".replace(".", ","))
        leading_dimension = dim_scores.iloc[0]["Dimensi"]
        st.markdown(f"**Dimensi dengan skor tertinggi:** {leading_dimension}.")
        st.caption("Skor dimensi yang lebih tinggi menunjukkan aspek relatif yang lebih membutuhkan perhatian.")
    with c2:
        fig_dim = px.bar(
            dim_scores.sort_values("Skor", ascending=True),
            x="Skor", y="Dimensi", orientation="h", text="Skor",
            color="Skor", color_continuous_scale=["#8DBCE8", "#005BBB", "#0B2E59"]
        )
        fig_dim.update_traces(texttemplate="%{text:.3f}", textposition="outside")
        fig_dim.update_layout(
            template="plotly_white", height=300, coloraxis_showscale=False,
            xaxis_title="Skor dimensi", yaxis_title=""
        )
        st.plotly_chart(fig_dim, use_container_width=True)

    profile_notes = {
        "Kepulauan Mentawai": "Fokus utama pada pembangunan manusia dan kemiskinan. Policy brief menyoroti rendahnya RLS, UHH, dan pengeluaran riil per kapita serta tingginya persentase, kedalaman, dan keparahan kemiskinan.",
        "Pasaman Barat": "Skor relatif tinggi pada ketiga dimensi. Wilayah ini memerlukan penanganan lintas sektor yang menggabungkan layanan dasar, pengurangan kemiskinan, serta penguatan ekonomi dan kesempatan kerja.",
        "Pasaman": "Dimensi pembangunan manusia menjadi perhatian utama. Penguatan akses pendidikan dan kesehatan menjadi arah intervensi yang relevan.",
        "Pesisir Selatan": "Kemiskinan dan daya beli menjadi perhatian utama. Kebijakan dapat menggabungkan perlindungan sosial dengan pemberdayaan ekonomi lokal dan akses pasar.",
        "Solok": "Kemiskinan dan daya beli menjadi perhatian utama, disertai kebutuhan memperkuat layanan dasar dan pembangunan manusia.",
        "Padang Pariaman": "Perhatian relatif pada ekonomi dan ketenagakerjaan. Policy brief menyoroti pertumbuhan PDRB per kapita yang rendah dan perlunya penguatan ekonomi lokal serta kesempatan kerja.",
        "Kota Padang": "Perlu perhatian khusus pada pengangguran terbuka. Policy brief mencatat TPT Kota Padang sebagai yang tertinggi, meskipun PDRB per kapitanya tinggi."
    }
    st.info(profile_notes.get(
        selected_region,
        f"Profil skor menunjukkan dimensi yang paling membutuhkan perhatian relatif adalah {leading_dimension}. "
        "Gunakan indikator dasar dan kondisi lokal untuk merancang intervensi yang lebih spesifik."
    ))

    section("RUJUKAN DATA DAN REKOMENDASI KEBIJAKAN", "Data indikator bersumber dari publikasi dan tabel statistik resmi BPS; rekomendasi merupakan hasil interpretasi analitis atas data tersebut.")
    st.markdown("""
**Judul:** *Mengurangi Ketimpangan dan Memperkuat Pemerataan Pembangunan di Provinsi Sumatera Barat*  
**Policy Brief | Desember 2026**  
**Ditujukan kepada:** Pemerintah Provinsi Sumatera Barat, Bappeda, dan perangkat daerah terkait.  
**Basis analisis:** Data BPS, 19 kabupaten/kota, periode 2021–2025.

### Temuan utama yang perlu diperhatikan
- IPM provinsi meningkat dari 74,56 (2021) menjadi 77,27 (2025).
- Persentase penduduk miskin provinsi turun dari 6,63% menjadi 5,35%.
- TPT provinsi turun dari 6,52% menjadi 5,62%.
- Kesenjangan IPM tahun 2025 antara Kota Padang (84,93) dan Kepulauan Mentawai (67,62) mencapai 17,31 poin.
- Persentase penduduk miskin di Kepulauan Mentawai (13,22%) hampir lima kali Kota Sawahlunto (2,72%).
- IPM berkorelasi negatif sangat kuat dengan persentase penduduk miskin (Spearman −0,814). Korelasi menunjukkan keterkaitan statistik, bukan sebab-akibat.

### Empat opsi kebijakan
1. **Penguatan layanan dasar dan pembangunan manusia:** pemerataan akses pendidikan, tenaga pendidik, tenaga kesehatan, dan layanan kesehatan dasar.
2. **Pengentasan kemiskinan berbasis kondisi wilayah:** mempertimbangkan persentase, jumlah, kedalaman, dan keparahan kemiskinan serta menghubungkannya dengan pemberdayaan ekonomi.
3. **Penguatan ekonomi lokal dan kesempatan kerja:** pengembangan potensi ekonomi lokal, pelatihan vokasi, dan kemitraan dengan dunia usaha.
4. **Pemantauan pembangunan berbasis data:** memantau perubahan indikator dan posisi relatif kabupaten/kota secara berkala.

### Rekomendasi pelaksanaan
- **Jangka pendek (0–6 bulan):** pemetaan wilayah dan indikator prioritas, validasi data sasaran, serta penyusunan target program. Pihak terkait: Bappeda, BPS, dan perangkat daerah.
- **Jangka menengah (6–18 bulan):** pelaksanaan layanan dasar, perlindungan sosial, pemberdayaan ekonomi, dan pelatihan kerja oleh pemerintah kabupaten/kota serta perangkat daerah teknis.
- **Evaluasi tahunan:** memantau indikator, mengevaluasi program, dan menyesuaikan kebijakan serta anggaran. Keberhasilan juga dilihat dari menyempitnya kesenjangan antarwilayah.

### Indikator pemantauan
IPM, UHH, HLS, RLS, pengeluaran riil per kapita, persentase penduduk miskin, P1, P2, pertumbuhan ekonomi, PDRB per kapita, TPT, dan TPAK.
""")

    st.warning(
        "Catatan interpretasi: skor prioritas bersifat relatif antarwilayah, bukan ukuran mutlak kesejahteraan. "
        "Bobot merupakan pertimbangan analitis dalam berkas perhitungan, bukan hasil estimasi statistik. "
        "Perubahan indikator atau bobot dapat mengubah urutan. Indikator yang tersedia juga belum mencakup "
        "infrastruktur, akses layanan publik, dan kondisi lingkungan; data agregat kabupaten/kota tidak "
        "menggantikan verifikasi kondisi rumah tangga dan kondisi lokal."
    )
    st.markdown(
        "**Sumber data:** Badan Pusat Statistik (BPS) Provinsi Sumatera Barat. "
        "Data indikator diolah kembali untuk menyusun skor, peringkat prioritas, "
        "visualisasi, dan interpretasi kebijakan. Bobot dan rumus scoring merupakan "
        "metode analisis dashboard, bukan indikator atau peringkat resmi yang diterbitkan BPS."
    )
    st.markdown(
        "**Referensi statistik BPS:** "
        "[Provinsi Sumatera Barat Dalam Angka 2025](https://sumbar.bps.go.id/id/publication/2025/02/28/a757962d2ef9b6ce8943ed73/sumatera-barat-province-in-figures-2025.html) · "
        "[Tabel IPM menurut Kabupaten/Kota](https://sumbar.bps.go.id/id/statistics-table/2/NzM4IzI%3D/-metode-baru--indikator-indeks-pembangunan-manusia--ipm--menurut-kabupaten-kota--uhh-hasil-long-form-sp2020-.html) · "
        "[Persentase Penduduk Miskin menurut Kabupaten/Kota](https://sumbar.bps.go.id/id/statistics-table/2/MzQjMg%3D%3D/persenta) · "
        "[Indeks Kedalaman Kemiskinan (P1)](https://sumbar.bps.go.id/id/statistics-table/2/MjA4IzI%3D/indeks-kedalaman-kemiskinan-p1-menurut-kabupaten-kota-di-sumatera-barat.html) · "
        "[Indeks Keparahan Kemiskinan (P2)](https://sumbar.bps.go.id/id/statistics-table/2/MjA5IzI%3D/indeks-keparahan-kemiskinan-p2-menurut-kabupaten-kota-di-sumatera-barat-.html)."
    )

# ============================================================
# 4. KORELASI SPEARMAN + KURVA MONOTONIK
# ============================================================
else:
    section("ANALISIS KORELASI SPEARMAN","Mengukur arah dan kekuatan hubungan monotonik dua indikator antar kabupaten/kota.")
    c1,c2,c3=st.columns(3)
    with c1: code_x=st.selectbox("Indikator X",CODES,format_func=lambda k:INDIKATOR[k]["nama"],key="spx")
    with c2: code_y=st.selectbox("Indikator Y",CODES,index=1 if len(CODES)>1 else 0,format_func=lambda k:INDIKATOR[k]["nama"],key="spy")
    with c3: year=st.selectbox("Tahun analisis",TAHUN,index=4,key="spyear")
    if code_x==code_y:
        st.warning("Pilih dua indikator yang berbeda.")
    else:
        dx=data[(data.Kode==code_x)&(data.Tahun==year)][["Wilayah","Nilai"]].rename(columns={"Nilai":"X"})
        dy=data[(data.Kode==code_y)&(data.Tahun==year)][["Wilayah","Nilai"]].rename(columns={"Nilai":"Y"})
        pair=dx.merge(dy,on="Wilayah").dropna()
        n=len(pair)
        if n<3:
            st.warning("Jumlah pasangan kurang dari tiga.")
        else:
            rho,p=spearmanr(pair.X,pair.Y)
            absrho=abs(rho)
            strength=("Sangat lemah" if absrho<.20 else "Lemah" if absrho<.40 else "Sedang" if absrho<.60 else "Kuat" if absrho<.80 else "Sangat kuat")
            direction="Positif" if rho>0 else "Negatif" if rho<0 else "Tidak ada arah"
            sig="signifikan" if p<.05 else "tidak signifikan"
            section("HASIL UJI SPEARMAN",f"Tahun {year} | N = {n} kabupaten/kota")
            m=st.columns(5)
            m[0].metric("Koefisien rho",fmt(rho,4))
            m[1].metric("Arah hubungan",direction)
            m[2].metric("Kekuatan",strength)
            m[3].metric("P-value",fmt(p,4))
            m[4].metric("Jumlah pasangan",n)
            mx,my=INDIKATOR[code_x],INDIKATOR[code_y]
            st.info(f"Hubungan antara **{mx['nama']}** dan **{my['nama']}** pada {year} memiliki korelasi Spearman **{fmt(rho,4)}**. Arah hubungan **{direction.lower()}** dengan kekuatan **{strength.lower()}**. Hasil uji pada taraf 5% **{sig}**. Korelasi tidak membuktikan sebab-akibat.")
            section("DIAGRAM PENCAR DAN KURVA TREN MONOTONIK","Kurva menggunakan Isotonic Regression (monotonik nonmenurun/menaik sesuai arah rho), lalu dihaluskan dengan PCHIP. Kurva ini visualisasi pola, bukan garis regresi linear.")
            pair=pair.sort_values("X").reset_index(drop=True)
            fig=go.Figure()
            fig.add_trace(go.Scatter(x=pair.X,y=pair.Y,mode="markers+text",text=pair.Wilayah,textposition="top center",name="Kabupaten/Kota",marker=dict(size=9,color=C["blue"]),hovertemplate="%{text}<br>X=%{x}<br>Y=%{y}<extra></extra>"))
            if pair.X.nunique()>1:
                iso=IsotonicRegression(increasing=(rho>=0),out_of_bounds="clip")
                fitted=iso.fit_transform(pair.X.to_numpy(),pair.Y.to_numpy())
                curve=pd.DataFrame({"X":pair.X.to_numpy(),"Yfit":fitted}).groupby("X",as_index=False).Yfit.mean().sort_values("X")
                if len(curve)>=2:
                    xnew=np.linspace(curve.X.min(),curve.X.max(),250)
                    # PCHIP mempertahankan bentuk dan sifat monotonik dari titik isotonic.
                    ynew=PchipInterpolator(curve.X,curve.Yfit)(xnew)
                    fig.add_trace(go.Scatter(x=xnew,y=ynew,mode="lines",name="Kurva tren monotonik",line=dict(color=C["red"],width=5)))
            fig.update_layout(template="plotly_white",height=600,xaxis_title=f"{mx['nama']} ({mx['satuan']})",yaxis_title=f"{my['nama']} ({my['satuan']})",legend=dict(orientation="h",y=1.08))
            st.plotly_chart(fig,use_container_width=True)
            trend_words = "cenderung meningkat" if rho > 0 else "cenderung menurun" if rho < 0 else "tidak menunjukkan arah monotonik"
            st.markdown(f"**Interpretasi diagram pencar:** Titik-titik mewakili {n} kabupaten/kota. Secara umum, ketika **{mx['nama']}** meningkat, **{my['nama']}** {trend_words} (rho = {fmt(rho,4)}). Pola ini menggambarkan keterkaitan peringkat pada tahun {year}; titik yang menyebar jauh dari pola umum menunjukkan variasi antarwilayah. Hubungan ini tidak membuktikan sebab-akibat.")
            section("DATA PASANGAN DAN PERINGKAT","Peringkat X dan Y dihitung dengan metode average. Nilai yang sama (ties) memperoleh rata-rata dari posisi peringkat yang ditempati.")
            pair["Peringkat X"]=pair.X.rank(ascending=False,method="average")
            pair["Peringkat Y"]=pair.Y.rank(ascending=False,method="average")
            pair["Selisih peringkat"]=pair["Peringkat X"]-pair["Peringkat Y"]
            pair["Kuadrat selisih peringkat"]=pair["Selisih peringkat"]**2
            st.dataframe(pair.rename(columns={"Wilayah":"Kabupaten/Kota"}),hide_index=True,use_container_width=True)
            st.markdown("**Interpretasi tabel peringkat:** Tabel memperlihatkan nilai X dan Y, peringkat masing-masing wilayah, serta selisih peringkat. Selisih kecil menunjukkan posisi relatif yang mirip pada kedua indikator, sedangkan selisih besar menunjukkan perbedaan posisi peringkat. Nilai seri menggunakan peringkat rata-rata (average rank).")
            st.caption("Koefisien dan p-value dihitung menggunakan scipy.stats.spearmanr. Kurva isotonic/PCHIP hanya membantu memvisualisasikan pola monotonik.")

st.markdown("---")
st.markdown(f"""<div style="text-align:center;color:{C['muted']};font-size:12px;padding:12px 0;">
Sumber data indikator: <b>Badan Pusat Statistik Sumatera Barat</b><br>
Sumber batas administrasi: <b>Badan Informasi Geospasial (BIG)</b><br>
Dashboard Statistik dan Kebijakan Publik | Periode 2021–2025
</div>""",unsafe_allow_html=True)
