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

FILE_EXCEL = "Excel Stat kebijakan publik new.xlsx"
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

C = {
    "navy":"#164B78","blue":"#1976D2","sky":"#42A5F5",
    "pale":"#DCEEFF","bg":"#EAF4FF","text":"#24445E",
    "muted":"#58738E","low":"#42A5F5","mid":"#E8A83E",
    "high":"#164B78","teal":"#159DAD","red":"#E16F78"
}
CAT_COLORS = {"Rendah":C["low"],"Sedang":C["mid"],"Tinggi":C["high"],"Tidak tersedia":"#AAB7C4"}

st.markdown(f"""
<style>
.stApp {{background:{C['bg']};}}
.block-container {{max-width:1500px;padding-top:1.3rem;padding-bottom:2rem;}}
h1,h2,h3,p,label {{color:{C['navy']};}}
div[data-testid="stMetric"] {{
 background:#fff;border:1px solid #CFE3F5;border-left:5px solid {C['blue']};
 border-radius:12px;padding:13px 15px;
}}
section[data-testid="stSidebar"] {{background:#fff;}}
</style>
""", unsafe_allow_html=True)

def fmt(x, d=2):
    if x is None or pd.isna(x): return "—"
    return f"{float(x):,.{d}f}".replace(",", "X").replace(".", ",").replace("X", ".")

def section(title, subtitle=""):
    st.markdown(
        f"""<div style="background:{C['pale']};border-left:5px solid {C['blue']};
        border-radius:10px;padding:12px 16px;margin:18px 0 12px;">
        <div style="font-size:18px;font-weight:750;color:{C['navy']}">{html.escape(title)}</div>
        <div style="font-size:12px;color:{C['muted']};margin-top:4px">{html.escape(subtitle)}</div>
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

@st.cache_data(show_spinner="Membaca workbook dan menyiapkan data...")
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

if not os.path.exists(FILE_EXCEL):
    st.error(f"File **{FILE_EXCEL}** belum ditemukan. Unggah file Excel dengan nama persis sama ke repository GitHub, satu folder dengan app.py.")
    st.stop()

try:
    data, INTERVAL = load_data(FILE_EXCEL, os.path.getmtime(FILE_EXCEL))
except Exception as e:
    st.error(f"Workbook gagal dibaca: {e}")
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
<div style="font-size:14px;color:white;margin-top:8px;">Analisis indikator kabupaten/kota periode 2021–2025</div>
</div>""",unsafe_allow_html=True)

with st.sidebar:
    st.markdown("## Navigasi Dashboard")
    page = st.radio("Pilih fitur",["Dashboard Indikator","Peta Tematik","Analisis Kabupaten/Kota","Korelasi Spearman"])
    st.markdown("---")
    st.caption("Periode data: 2021–2025")
    st.caption(f"Cakupan: {len(REGIONS)} kabupaten/kota")

# Shared indicator/year controls
def shared_filters(key=""):
    a,b=st.columns([3,1])
    with a:
        code=st.selectbox("Pilih indikator",CODES,format_func=lambda k:INDIKATOR[k]["nama"],key=f"ind_{key}")
    with b:
        year=st.selectbox("Pilih tahun",TAHUN,index=4,key=f"year_{key}")
    return code,year

# ============================================================
# 1. DASHBOARD INDIKATOR
# ============================================================
if page=="Dashboard Indikator":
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

    section("KLASIFIKASI INTERVAL","Batas Rendah, Sedang, dan Tinggi dibaca dari workbook; tidak dibuat ulang oleh aplikasi.")
    bounds=INTERVAL.get(code,{})
    if bounds:
        st.dataframe(pd.DataFrame([{"Kategori":k,"Batas interval":f"{fmt(a)} – {fmt(b)} {unit}"} for k,(a,b) in bounds.items()]),hide_index=True,use_container_width=True)
        counts=d.Kategori.value_counts().reindex(["Rendah","Sedang","Tinggi"],fill_value=0).rename_axis("Kategori").reset_index(name="Jumlah wilayah")
        fcat=px.bar(counts,x="Kategori",y="Jumlah wilayah",color="Kategori",text="Jumlah wilayah",color_discrete_map=CAT_COLORS)
        fcat.update_layout(template="plotly_white",height=320,showlegend=False)
        st.plotly_chart(fcat,use_container_width=True)
    else: st.warning("Interval kategori tidak ditemukan pada sheet indikator ini.")

    section("VISUALISASI DATA",f"{meta['nama']} pada {year}; warna menunjukkan kategori interval.")
    if chart_type=="Grafik Batang":
        fig=px.bar(d.sort_values("Nilai"),x="Nilai",y="Wilayah",orientation="h",color="Kategori",text="Nilai",color_discrete_map=CAT_COLORS)
        fig.update_traces(texttemplate="%{text:.2f}",textposition="outside")
        fig.update_layout(template="plotly_white",height=650,xaxis_title=f"Nilai ({unit})",yaxis_title="",xaxis=dict(dtick=1))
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
        fig.update_traces(line=dict(color=C["blue"],width=3),marker=dict(size=9,color=C["sky"]),textposition="top center")
        fig.update_layout(template="plotly_white",height=430,xaxis_title="Tahun",yaxis_title=f"Rata-rata ({unit})",xaxis=dict(tickmode="array",tickvals=TAHUN))
    st.plotly_chart(fig,use_container_width=True)

    section("PERINGKAT KABUPATEN/KOTA",f"Urutan nilai tertinggi ke terendah | {year} | {unit}")
    rank=d[["Wilayah","Nilai","Kategori"]].copy().reset_index(drop=True)
    rank.index=rank.index+1
    rank.index.name="Peringkat"
    rank=rank.rename(columns={"Wilayah":"Kabupaten/Kota","Nilai":f"Nilai ({unit})"})
    st.dataframe(rank,use_container_width=True)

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
    st.dataframe(pd.DataFrame([{"Ukuran statistik":a,"Nilai":b if isinstance(b,str) else fmt(b,4),"Satuan":c} for a,b,c in desc]),hide_index=True,use_container_width=True)
    st.caption("Varians/SD sampel menggunakan pembagi N−1; populasi menggunakan pembagi N. CV = SD sampel ÷ mean × 100%.")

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

    # Endpoint layer batas kabupaten/kota BIG
    url = (
        "https://geoservices.big.go.id/rbi/rest/services/"
        "BATASWILAYAH/BATAS_KABKOTA_AR/MapServer/0/query"
    )

    # Hanya meminta wilayah Provinsi Sumatera Barat
    params = {
        "where": "UPPER(WADMPR) = 'SUMATERA BARAT'",
        "outFields": "WADMKK,WADMPR,NAMOBJ,KDPBPS",
        "returnGeometry": "true",
        "outSR": "4326",
        "f": "geojson"
    }

    with st.spinner(
        "Mengambil batas administrasi Sumatera Barat dari BIG..."
    ):
        try:
            response = requests.get(
                url,
                params=params,
                timeout=60,
                headers={"User-Agent": "Dashboard-Statistik-Sumbar"}
            )

            response.raise_for_status()
            result = response.json()

            if result.get("error"):
                error_message = str(result["error"])
            elif result.get("features"):
                geojson = result
            else:
                error_message = (
                    "BIG merespons, tetapi tidak mengirimkan "
                    "fitur batas wilayah Sumatera Barat."
                )

        except requests.exceptions.Timeout:
            error_message = (
                "Koneksi ke BIG mengalami timeout. "
                "Silakan coba kembali beberapa saat lagi."
            )

        except requests.exceptions.RequestException as e:
            error_message = f"Koneksi ke BIG gagal: {e}"

        except Exception as e:
            error_message = f"Terjadi kesalahan: {e}"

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
            peringkat = int(
                d["Nilai"].rank(
                    ascending=False,
                    method="min"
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

            st.success(
                f"Peta berhasil dimuat. "
                f"{len(features_cocok)} dari {len(d)} "
                f"wilayah berhasil dicocokkan."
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
                .rank(ascending=False, method="min")
                .astype(int)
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

        else:

            st.warning(
                "Batas wilayah berhasil diambil dari BIG, "
                "tetapi nama kabupaten/kota belum berhasil "
                "dicocokkan dengan workbook Excel."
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
    st.caption("Profil indikator tersedia pada workbook untuk periode 2021–2025.")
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
        rank=int(all_year.Nilai.rank(ascending=False,method="min")[all_year.Wilayah==region].iloc[0])
        k=st.columns(4)
        k[0].metric("Nilai wilayah",fmt(value))
        k[0].caption(f"Satuan: {meta['satuan']}")
        k[1].metric("Kategori",cat)
        jumlah_wilayah = all_year["Wilayah"].nunique()
        k[2].metric("Peringkat",f"{rank} dari {jumlah_wilayah}")
        k[3].metric("Rata-rata 19 wilayah",fmt(avg))
        k[3].caption(f"Satuan: {meta['satuan']}")
        diff=value-avg
        if diff>0: st.success(f"Nilai {region} berada {fmt(abs(diff))} {meta['satuan']} di atas rata-rata kabupaten/kota pada {year}.")
        elif diff<0: st.info(f"Nilai {region} berada {fmt(abs(diff))} {meta['satuan']} di bawah rata-rata kabupaten/kota pada {year}.")
        else: st.info("Nilai wilayah sama dengan rata-rata kabupaten/kota.")
        section("TREN INDIKATOR 2021–2025",meta["nama"])
        fig=px.line(one,x="Tahun",y="Nilai",markers=True,text="Nilai")
        fig.update_traces(line=dict(color=C["blue"],width=3),marker=dict(size=10,color=C["sky"]),textposition="top center")
        fig.update_layout(template="plotly_white",height=400,yaxis_title=f"Nilai ({meta['satuan']})",xaxis=dict(tickmode="array",tickvals=TAHUN))
        st.plotly_chart(fig,use_container_width=True)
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
    section("STATISTIK DESKRIPTIF WILAYAH","Statistik dihitung dari seluruh nilai indikator yang tersedia untuk wilayah terpilih, bukan gabungan satuan.")
    # Statistics by indicator across years, not mixing units
    desc_rows=[]
    for code in CODES:
        vals=region_data.loc[region_data.Kode==code,"Nilai"].dropna()
        if vals.empty: continue
        desc_rows.append({"Indikator":INDIKATOR[code]["nama"],"Mean 2021–2025":fmt(vals.mean()),"Median":fmt(vals.median()),"Minimum":fmt(vals.min()),"Maksimum":fmt(vals.max()),"Perubahan awal-akhir":fmt(vals.iloc[-1]-vals.iloc[0]),"Satuan":INDIKATOR[code]["satuan"]})
    st.dataframe(pd.DataFrame(desc_rows),hide_index=True,use_container_width=True)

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
                    fig.add_trace(go.Scatter(x=xnew,y=ynew,mode="lines",name="Kurva tren monotonik",line=dict(color=C["red"],width=4)))
            fig.update_layout(template="plotly_white",height=600,xaxis_title=f"{mx['nama']} ({mx['satuan']})",yaxis_title=f"{my['nama']} ({my['satuan']})",legend=dict(orientation="h",y=1.08))
            st.plotly_chart(fig,use_container_width=True)
            section("DATA PASANGAN DAN PERINGKAT","Peringkat dihitung dengan metode average agar nilai yang sama (ties) memperoleh peringkat rata-rata.")
            pair["Peringkat X"]=pair.X.rank(method="average")
            pair["Peringkat Y"]=pair.Y.rank(method="average")
            pair["Selisih peringkat"]=pair["Peringkat X"]-pair["Peringkat Y"]
            pair["Kuadrat selisih peringkat"]=pair["Selisih peringkat"]**2
            st.dataframe(pair.rename(columns={"Wilayah":"Kabupaten/Kota"}),hide_index=True,use_container_width=True)
            st.caption("Koefisien dan p-value dihitung menggunakan scipy.stats.spearmanr. Kurva isotonic/PCHIP hanya membantu memvisualisasikan pola monotonik.")

st.markdown("---")
st.markdown(f"""<div style="text-align:center;color:{C['muted']};font-size:12px;padding:12px 0;">
Sumber data indikator: <b>Badan Pusat Statistik Sumatera Barat</b><br>
Sumber batas administrasi: <b>Badan Informasi Geospasial (BIG)</b><br>
Dashboard Statistik dan Kebijakan Publik | Periode 2021–2025
</div>""",unsafe_allow_html=True)
