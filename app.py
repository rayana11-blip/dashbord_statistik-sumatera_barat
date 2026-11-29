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
