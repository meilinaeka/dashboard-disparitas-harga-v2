import streamlit as st
import pandas as pd
import numpy as np
import re
import plotly.graph_objects as go
from scipy.stats import spearmanr

# ==========================================
# 1. KONFIGURASI HALAMAN
# ==========================================
st.set_page_config(
    page_title="Dashboard Analisis Disparitas Harga e-Katalog vs Marketplace",
    layout="wide",
)

st.title("Dashboard Analisis Disparitas Harga: e-Katalog vs Marketplace B2C")
st.caption(
    "Kerangka *Measure–Explain–Control* | Sumber Data: "
    "Template_Mapping_Produk_Disparitas_Harga_v8.xlsx (Sheet: Pengumpulan_Harga)"
)

# ==========================================
# 2. PEMUATAN, PEMBERSIHAN & NORMALISASI DATA
# ==========================================
GROUP_LABELS = {
    "A": "A. Komputer & TIK",
    "B": "B. Periferal & cetak",
    "C": "C. Penyimpanan & jaringan",
    "D": "D. Elektronik & AV",
    "E": "E. Habis pakai TIK",
}

CATEGORY_ORDER = [
    "Wajar (≤ marketplace)",
    "Wajar dengan catatan",
    "Perlu negosiasi",
    "Flag – evaluasi harga tayang",
]

CATEGORY_COLORS = {
    "Wajar (≤ marketplace)": "#C6DCF7",
    "Wajar dengan catatan": "#89B7EE",
    "Perlu negosiasi": "#438EE2",
    "Flag – evaluasi harga tayang": "#185AA9",
}

def bersihkan_nama_produk(teks):
    teks = re.sub(r"\s+", " ", str(teks)).strip()
    teks = re.sub(r"^(\b\w+\b)\s+\1\b", r"\1", teks, flags=re.IGNORECASE)
    return teks

def klasifikasi_kewajaran(pdr):
    if pd.isna(pdr):
        return "Tidak ada data"
    elif pdr <= 1.00:
        return "Wajar (≤ marketplace)"
    elif pdr <= 1.10:
        return "Wajar dengan catatan"
    elif pdr <= 1.25:
        return "Perlu negosiasi"
    else:
        return "Flag – evaluasi harga tayang"

def format_rp(val):
    if pd.isna(val):
        return "-"
    return f"Rp{val:,.0f}".replace(",", ".")

def format_koma(val, desimal=2):
    if pd.isna(val):
        return "-"
    return f"{val:.{desimal}f}".replace(".", ",")

@st.cache_data
def load_and_clean_data(file_source):
    df_raw = pd.read_excel(file_source, sheet_name="Pengumpulan_Harga", header=3)
    df = df_raw.dropna(subset=["ID produk", "PDR vs median"]).drop_duplicates(subset=["ID produk"]).copy()

    # Bersihkan nama produk (hapus duplikasi merek di awal)
    df["Nama_Produk_Bersih"] = df["Nama produk (otomatis)"].apply(bersihkan_nama_produk)

    # Konversi kolom numerik
    num_cols = [
        "Harga e-Katalog (Rp)",
        "Median marketplace",
        "PDR vs median",
        "PDR vs Official Store",
        "Selisih % vs median",
        "Jumlah penyedia produk ini di e-Katalog",
    ]
    for col in num_cols:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")

    # Hitung ulang PDR & kategori kewajaran agar konsisten
    df["PDR_Hitung_Ulang"] = df["Harga e-Katalog (Rp)"] / df["Median marketplace"]
    df["PDR vs median"] = df["PDR vs median"].fillna(df["PDR_Hitung_Ulang"])

    # Standardisasi Status TKDN & Jenis Merek
    tkdn_map = {
        "ya": "Ber-TKDN",
        "ada": "Ber-TKDN",
        "tidak": "Non-TKDN",
        "tidak tercantum": "Tidak Tercantum",
    }
    df["Status_TKDN_Bersih"] = (
        df["Status TKDN"].astype(str).str.strip().str.lower().map(tkdn_map).fillna("Tidak Tercantum")
    )
    df["Jenis_Merek_Bersih"] = df["Jenis merek"].astype(str).str.strip().str.title()

    # Pemetaan Kelompok Produk (A - E)
    df["Kode_Kelompok"] = df["Kode subkategori (otomatis)"].astype(str).str.strip().str[0].str.upper()
    df["Kelompok"] = df["Kode_Kelompok"].map(GROUP_LABELS).fillna("Lainnya")

    return df

# ==========================================
# 3. SIDEBAR FILTER INTERAKTIF
# ==========================================
st.sidebar.header("Filter Analisis")

DEFAULT_PATH = "Template_Mapping_Produk_Disparitas_Harga_v8.xlsx"

if "uploaded_file_state" not in st.session_state:
    st.session_state.uploaded_file_state = None

try:
    df_raw = load_and_clean_data(DEFAULT_PATH)
except Exception as e:
    df_raw = None
    load_error = e

uploaded_file = None

if df_raw is None:
    st.sidebar.warning("File default tidak ditemukan. Silakan unggah file Excel di bawah.")
    with st.sidebar.expander("Perbarui Data (Admin)", expanded=True):
        uploaded_file = st.file_uploader(
            "Unggah file Excel baru (.xlsx)",
            type=["xlsx"],
            help="Unggah file Template_Mapping_Produk_Disparitas_Harga_v8.xlsx",
        )
    if uploaded_file is not None:
        df_raw = load_and_clean_data(uploaded_file)
    else:
        st.error(f"Gagal memuat file Excel default: {load_error}")
        st.stop()

selected_groups = st.sidebar.multiselect(
    "Kelompok Produk",
    options=list(GROUP_LABELS.values()),
    default=list(GROUP_LABELS.values()),
)

tkdn_options = sorted(df_raw["Status_TKDN_Bersih"].unique().tolist())
selected_tkdn = st.sidebar.multiselect("Status TKDN", options=tkdn_options, default=tkdn_options)

merek_options = sorted(df_raw["Jenis_Merek_Bersih"].unique().tolist())
selected_merek = st.sidebar.multiselect("Jenis Merek", options=merek_options, default=merek_options)

st.sidebar.divider()
with st.sidebar.expander("Perbarui Data (Admin)", expanded=False):
    new_upload = st.file_uploader(
        "Unggah file Excel baru (.xlsx)",
        type=["xlsx"],
        help="Kosongkan untuk tetap membaca file bawaan dari repository.",
        key="admin_uploader",
    )
    if new_upload is not None:
        df_raw = load_and_clean_data(new_upload)
        st.success("Data berhasil diperbarui dari file unggahan.")

# ==========================================
# 4. METODOLOGI, RUMUS & TOGGLE PEMBANDING
# ==========================================
with st.expander("Cara Membaca Angka, Rumus PDR & Perhitungan Persentase", expanded=False):
    st.markdown(
        """
**Dashboard ini digunakan oleh 3 peran utama:** **Auditor/APIP** (prioritas *risk-based audit*), **PPK** (panduan sebelum *e-purchasing*), dan **LKPP** (evaluasi kompetisi pasar & kurasi katalog).

**Penjelasan Rumus & Perhitungan Persentase:**
1. **Rasio Disparitas Harga (PDR):** `PDR = Harga e-Katalog Terendah ÷ Harga Pembanding`  
   * *Cara baca persen selisih harga:* **`(PDR − 1) × 100%`**  
   * *Contoh:* Median PDR = **1,15** artinya `(1,15 − 1) × 100% = +15%` (harga e-Katalog 15% lebih mahal dari median marketplace). Jika PDR = **0,95**, artinya `−5%` (5% lebih murah).
2. **Persentase Proporsi Sampel (`n / N`):** Jumlah produk yang masuk kategori tertentu dibagi **total seluruh produk terfilter (`N`)**. Contoh: `32,5% Flag (41/126 produk)`.
3. **Persentase per Kelompok Produk:** Jumlah produk di kelas kewajaran tersebut dibagi **jumlah produk dalam kelompok itu sendiri (`n_kelompok`)**, bukan 126, agar kelompok kecil (C, `n=5`) dapat dibandingkan adil dengan kelompok besar (B, `n=50`).
4. **Catatan Interpretasi:** Angka selisih harga adalah **indikator untuk verifikasi dan negosiasi**, bukan bukti kemahalan atau kerugian negara.
        """
    )

# Toggle Pembanding: Median Semua Toko vs Official Store
has_os_col = "PDR vs Official Store" in df_raw.columns and df_raw["PDR vs Official Store"].notna().any()
col_toggle, col_info = st.columns([2, 3])
with col_toggle:
    pembanding = st.radio(
        "Pilih Acuan Pembanding Harga:",
        options=["Median Semua Toko Marketplace", "Khusus Official Store"],
        horizontal=True,
        disabled=not has_os_col,
    )

use_os = (pembanding == "Khusus Official Store") and has_os_col
active_pdr_col = "PDR vs Official Store" if use_os else "PDR vs median"
label_pembanding = "Official Store" if use_os else "median marketplace"

with col_info:
    if use_os:
        st.info("Menampilkan produk yang memiliki pembanding **Official Store** merek resmi.")
    else:
        st.caption("Saat ini membandingkan harga aktif terendah e-Katalog terhadap **median seluruh penjual** di marketplace.")

# Terapkan filter
df_filtered = df_raw[
    (df_raw["Kelompok"].isin(selected_groups))
    & (df_raw["Status_TKDN_Bersih"].isin(selected_tkdn))
    & (df_raw["Jenis_Merek_Bersih"].isin(selected_merek))
].copy()

if use_os:
    df_filtered = df_filtered.dropna(subset=["PDR vs Official Store"]).copy()

df_filtered["PDR_Aktif"] = df_filtered[active_pdr_col]
df_filtered["Selisih_Persen"] = (df_filtered["PDR_Aktif"] - 1.0) * 100.0
df_filtered["Kategori kewajaran"] = df_filtered["PDR_Aktif"].apply(klasifikasi_kewajaran)

if df_filtered.empty:
    st.warning("Tidak ada data yang sesuai dengan kombinasi filter dan pembanding saat ini.")
    st.stop()

# ==========================================
# 5. FUNGSI PEMBUAT GRAFIK (PLOTLY)
# ==========================================
active_groups = [g for g in GROUP_LABELS.values() if g in df_filtered["Kelompok"].unique()]
n_total = len(df_filtered)
median_pdr = df_filtered["PDR_Aktif"].median()
selisih_med_pct = (median_pdr - 1.0) * 100.0

def build_fig1(df_in):
    n_in = len(df_in)
    med_in = df_in["PDR_Aktif"].median()
    fig = go.Figure()
    fig.add_trace(
        go.Histogram(
            x=df_in["PDR_Aktif"],
            xbins=dict(start=0.4, end=3.1, size=0.1),
            marker_color="#1D70D5",
            marker_line_color="white",
            marker_line_width=1.5,
            name="Produk",
            hovertemplate="Rentang PDR: %{x}<br>Jumlah Produk: %{y}<extra></extra>",
        )
    )
    fig.add_vline(
        x=1.00, line_width=1.8, line_color="#4A4A4A",
        annotation_text="1,00 = setara", annotation_position="top left"
    )
    fig.add_vline(
        x=1.10, line_width=1.5, line_dash="dash", line_color="#666666",
        annotation_text="1,10", annotation_position="top right"
    )
    fig.add_vline(x=med_in, line_width=2.5, line_color="#111111")
    fig.add_annotation(
        x=med_in,
        y=0.62,
        yref="paper",
        text=f"<b>median {format_koma(med_in)}</b>",
        showarrow=False,
        xanchor="left",
        xshift=6,
        bgcolor="rgba(255, 255, 255, 0.85)",
        font=dict(color="#111111", size=12),
    )
    fig.add_vline(
        x=1.25, line_width=1.5, line_dash="dash", line_color="#666666",
        annotation_text="1,25", annotation_position="top right"
    )
    fig.update_layout(
        title=f"Gambar 1. Sebaran rasio harga vs {label_pembanding} (n = {n_in} produk)",
        xaxis_title=f"PDR = harga e-Katalog ÷ {label_pembanding}",
        yaxis_title="Jumlah produk",
        plot_bgcolor="white",
        bargap=0.05,
        height=430,
        margin=dict(t=60, b=50, l=50, r=30),
    )
    fig.update_yaxes(showgrid=True, gridcolor="#EEEEEE")
    return fig

def build_fig2(df_in):
    fig = go.Figure()
    fig.add_hline(y=1.0, line_width=1.5, line_color="#4A4A4A")
    y_max_val = max(df_in["PDR_Aktif"].max() * 1.08, 3.15)
    for grp in active_groups:
        sub = df_in[df_in["Kelompok"] == grp]
        n_grp = len(sub)
        med_grp = sub["PDR_Aktif"].median()
        fig.add_trace(
            go.Box(
                y=sub["PDR_Aktif"],
                name=grp,
                boxpoints="all",
                jitter=0.35,
                pointpos=0,
                marker=dict(color="#4C8EE6", size=6, opacity=0.85),
                line=dict(color="#1D70D5", width=1.8),
                fillcolor="rgba(198, 220, 247, 0.55)",
                text=sub["Nama_Produk_Bersih"],
                hovertemplate=(
                    "<b>%{text}</b><br>Kelompok: " + grp
                    + "<br>PDR: %{y:.2f}<extra></extra>"
                ),
                showlegend=False,
            )
        )
        fig.add_annotation(
            x=grp,
            y=y_max_val,
            text=f"n={n_grp}<br>med {format_koma(med_grp)}",
            showarrow=False,
            font=dict(size=11, color="#444444"),
        )
    fig.update_layout(
        title="Gambar 2. Rasio harga per kelompok produk",
        yaxis_title="PDR",
        xaxis_title="",
        plot_bgcolor="white",
        height=430,
        margin=dict(t=60, b=50, l=50, r=30),
        yaxis=dict(range=[0.4, max(df_in["PDR_Aktif"].max() * 1.18, 3.35)]),
    )
    fig.update_yaxes(showgrid=True, gridcolor="#EEEEEE")
    return fig

def build_fig3(df_in):
    ct = pd.crosstab(df_in["Kelompok"], df_in["Kategori kewajaran"])
    for cat in CATEGORY_ORDER:
        if cat not in ct.columns:
            ct[cat] = 0
    ct = ct[CATEGORY_ORDER]
    total_row = pd.DataFrame([ct.sum()], index=["Semua produk"])
    ordered_idx = ["Semua produk"] + list(reversed(active_groups))
    ct_all = pd.concat([ct, total_row]).reindex(ordered_idx).dropna(how="all")
    totals = ct_all.sum(axis=1)
    ct_pct = ct_all.div(totals, axis=0) * 100

    y_labels = [f"{idx} (n={int(totals[idx])})" for idx in ct_pct.index]

    fig = go.Figure()
    for cat in CATEGORY_ORDER:
        vals = ct_pct[cat]
        counts = ct_all[cat]
        custom = np.stack([counts.values, totals.values], axis=-1)
        text_labels = [f"{v:.0f}%" if v >= 12 else "" for v in vals]
        fig.add_trace(
            go.Bar(
                y=y_labels,
                x=vals,
                name=cat,
                orientation="h",
                marker=dict(color=CATEGORY_COLORS[cat], line=dict(color="white", width=1.5)),
                text=text_labels,
                textposition="inside",
                insidetextanchor="middle",
                textfont=dict(
                    color="white"
                    if cat in ["Perlu negosiasi", "Flag – evaluasi harga tayang"]
                    else "#111111"
                ),
                customdata=custom,
                hovertemplate=(
                    "<b>%{y}</b><br>"
                    + cat
                    + ": %{x:.1f}% (%{customdata[0]}/%{customdata[1]} produk)<extra></extra>"
                ),
            )
        )
    fig.update_layout(
        title="Gambar 3. Kategori kewajaran harga per kelompok",
        barmode="stack",
        xaxis=dict(range=[0, 100], ticksuffix="%", title="Proporsi dalam masing-masing kelompok (%)"),
        yaxis=dict(title=""),
        plot_bgcolor="white",
        height=440,
        legend=dict(orientation="h", yanchor="top", y=-0.16, xanchor="center", x=0.5),
        margin=dict(t=60, b=90, l=200, r=30),
    )
    return fig

def build_fig4(df_in):
    scatter_df = df_in.dropna(subset=["Jumlah penyedia produk ini di e-Katalog", "PDR_Aktif"]).copy()
    x_val = scatter_df["Jumlah penyedia produk ini di e-Katalog"]
    y_val = scatter_df["PDR_Aktif"]

    fig = go.Figure()
    fig.add_vrect(
        x0=0, x1=5,
        fillcolor="rgba(215, 25, 32, 0.07)",
        layer="below",
        line_width=0,
    )
    fig.add_vline(
        x=5,
        line_width=1.6,
        line_dash="dash",
        line_color="#B81D24",
    )
    thin_df = scatter_df[x_val <= 5]
    if len(thin_df) > 0:
        thin_flag_pct = (thin_df["Kategori kewajaran"] == "Flag – evaluasi harga tayang").mean() * 100
        fig.add_annotation(
            x=5,
            y=0.96,
            yref="paper",
            text=f"<b>Pasar Tipis (≤ 5 penyedia)</b><br>{format_koma(thin_flag_pct, 1)}% Flag",
            showarrow=False,
            xanchor="left",
            xshift=6,
            align="left",
            bgcolor="rgba(255, 245, 245, 0.9)",
            bordercolor="#B81D24",
            borderwidth=1,
            font=dict(size=10.5, color="#B81D24"),
        )

    fig.add_hline(y=1.0, line_width=1.5, line_color="#4A4A4A")

    fig.add_trace(
        go.Scatter(
            x=x_val,
            y=y_val,
            mode="markers",
            marker=dict(color="#4C8EE6", size=8, line=dict(color="white", width=0.8)),
            text=scatter_df["Nama_Produk_Bersih"],
            customdata=scatter_df["Kelompok"],
            hovertemplate=(
                "<b>%{text}</b><br>Kelompok: %{customdata}"
                "<br>Jumlah penyedia: %{x}<br>PDR: %{y:.2f}<extra></extra>"
            ),
            name="Produk",
            showlegend=False,
        )
    )

    if len(scatter_df) >= 3 and x_val.nunique() > 1:
        slope, intercept = np.polyfit(x_val, y_val, 1)
        x_line = np.linspace(x_val.min(), x_val.max(), 100)
        y_line = slope * x_line + intercept
        fig.add_trace(
            go.Scatter(
                x=x_line,
                y=y_line,
                mode="lines",
                line=dict(color="#111111", width=2.2),
                name="Garis Tren",
                showlegend=False,
            )
        )
        rho, pval = spearmanr(x_val, y_val)
        p_text = "p < 0,001" if pval < 0.001 else f"p = {pval:.3f}".replace(".", ",")
        stat_label = f"Spearman ρ = {rho:.2f}; {p_text}".replace(".", ",")
        fig.add_annotation(
            xref="paper", yref="paper", x=0.98, y=0.96,
            text=stat_label, showarrow=False, font=dict(size=12, color="#444444"),
        )

    fig.update_layout(
        title="Gambar 4. Makin banyak penyedia, makin kecil selisih harga",
        xaxis_title="Jumlah penyedia produk yang sama di e-Katalog (60 = 60 atau lebih)",
        yaxis_title="PDR",
        plot_bgcolor="white",
        height=440,
        margin=dict(t=60, b=50, l=50, r=30),
    )
    fig.update_xaxes(showgrid=True, gridcolor="#EEEEEE")
    fig.update_yaxes(showgrid=True, gridcolor="#EEEEEE")
    return fig

def render_action_table(df_in, key_prefix, default_filter="Semua"):
    filter_options = ["Semua", "Hanya Flag (>1,25)", "Perlu Negosiasi & Flag (>1,10)", "Pasar Tipis (≤ 5 Penyedia)"]
    pilihan = st.radio(
        "Filter cepat prioritas tindak lanjut:",
        options=filter_options,
        index=filter_options.index(default_filter),
        horizontal=True,
        key=f"{key_prefix}_quick_filter",
    )

    df_t = df_in.copy()
    if pilihan == "Hanya Flag (>1,25)":
        df_t = df_t[df_t["Kategori kewajaran"] == "Flag – evaluasi harga tayang"]
    elif pilihan == "Perlu Negosiasi & Flag (>1,10)":
        df_t = df_t[df_t["Kategori kewajaran"].isin(["Perlu negosiasi", "Flag – evaluasi harga tayang"])]
    elif pilihan == "Pasar Tipis (≤ 5 Penyedia)":
        df_t = df_t[df_t["Jumlah penyedia produk ini di e-Katalog"] <= 5]

    df_t = df_t.sort_values(by="PDR_Aktif", ascending=False)

    display_df = pd.DataFrame({
        "ID Produk": df_t["ID produk"],
        "Nama Produk": df_t["Nama_Produk_Bersih"],
        "Kelompok": df_t["Kelompok"],
        "Harga e-Katalog": df_t["Harga e-Katalog (Rp)"].apply(format_rp),
        "Median Marketplace": df_t["Median marketplace"].apply(format_rp),
        "PDR": df_t["PDR_Aktif"].apply(lambda x: format_koma(x, 2)),
        "Selisih (%)": df_t["Selisih_Persen"].apply(lambda x: f"{x:+.1f}%".replace(".", ",") if pd.notna(x) else "-"),
        "Kategori Kewajaran": df_t["Kategori kewajaran"],
        "Jml Penyedia": df_t["Jumlah penyedia produk ini di e-Katalog"].fillna(0).astype(int),
        "Status TKDN": df_t["Status_TKDN_Bersih"],
        "Asal Merek": df_t["Jenis_Merek_Bersih"],
    })

    st.caption(f"Menampilkan **{len(display_df)}** dari **{len(df_in)}** produk terfilter.")
    st.dataframe(display_df, use_container_width=True, hide_index=True)

    csv_bytes = df_t[[
        "ID produk", "Nama_Produk_Bersih", "Kelompok", "Harga e-Katalog (Rp)",
        "Median marketplace", "PDR_Aktif", "Selisih_Persen", "Kategori kewajaran",
        "Jumlah penyedia produk ini di e-Katalog", "Status_TKDN_Bersih", "Jenis_Merek_Bersih"
    ]].to_csv(index=False).encode("utf-8-sig")

    st.download_button(
        label="Unduh Daftar Prioritas (CSV)",
        data=csv_bytes,
        file_name=f"prioritas_tindak_lanjut_{key_prefix}.csv",
        mime="text/csv",
        key=f"{key_prefix}_download_csv",
    )

# ==========================================
# 6. HITUNG KPI UTAMA (DENGAN ANGKA ABSOLUT n/N)
# ==========================================
n_wajar = int(
    df_filtered["Kategori kewajaran"]
    .isin(["Wajar (≤ marketplace)", "Wajar dengan catatan"])
    .sum()
)
pct_wajar = (n_wajar / n_total) * 100

n_negosiasi = int((df_filtered["Kategori kewajaran"] == "Perlu negosiasi").sum())
pct_negosiasi = (n_negosiasi / n_total) * 100

n_flag = int((df_filtered["Kategori kewajaran"] == "Flag – evaluasi harga tayang").sum())
pct_flag = (n_flag / n_total) * 100

n_thin = int((df_filtered["Jumlah penyedia produk ini di e-Katalog"] <= 5).sum())
pct_thin = (n_thin / n_total) * 100
thin_flag_n = int(
    (
        (df_filtered["Jumlah penyedia produk ini di e-Katalog"] <= 5)
        & (df_filtered["Kategori kewajaran"] == "Flag – evaluasi harga tayang")
    ).sum()
)
pct_thin_flag = (thin_flag_n / n_thin * 100) if n_thin > 0 else 0

# ==========================================
# 7. TAMPILAN BERDASARKAN PERAN (3 TAB)
# ==========================================
tab_auditor, tab_ppk, tab_lkpp = st.tabs([
    "Ringkasan & Auditor (APIP)",
    "Panduan Beli (PPK)",
    "Evaluasi Pasar (LKPP)",
])

# --- TAB 1: AUDITOR / APIP ---
with tab_auditor:
    st.markdown(
        "Fokus **Risk-Based Audit**: memetakan profil risiko populasi secara keseluruhan "
        "(**Gambar 1**) dan memprioritaskan verifikasi pada produk ekstrem/*outlier* (**Gambar 2**)."
    )
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Jumlah Sampel Produk (n)", f"{n_total} produk", help="Total pasangan produk yang memenuhi filter.")
    c2.metric(
        f"Median PDR (vs {label_pembanding})",
        format_koma(median_pdr, 2),
        f"{selisih_med_pct:+.1f}% vs pasar".replace(".", ","),
        delta_color="inverse",
    )
    c3.metric("Wajar / Dengan Catatan", f"{format_koma(pct_wajar, 1)}%", f"{n_wajar} / {n_total} produk", delta_color="off")
    c4.metric("Flag Evaluasi (>1,25)", f"{format_koma(pct_flag, 1)}%", f"{n_flag} / {n_total} produk", delta_color="off")

    st.divider()
    g1, g2 = st.columns(2)
    with g1:
        st.plotly_chart(build_fig1(df_filtered), use_container_width=True, key="fig1_auditor")
    with g2:
        st.plotly_chart(build_fig2(df_filtered), use_container_width=True, key="fig2_auditor")

    st.divider()
    st.subheader("Daftar Prioritas Verifikasi (Audit)")
    render_action_table(df_filtered, key_prefix="auditor", default_filter="Hanya Flag (>1,25)")

# --- TAB 2: PPK (PEMBELI INSTANSI) ---
with tab_ppk:
    st.markdown(
        "Fokus **Panduan Pra-*e-Purchasing***: membantu PPK langsung mengenali kategori produk "
        "yang cenderung wajar vs. kategori yang wajib dicek harga pasar dan dinegosiasikan (**Gambar 3**)."
    )
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Produk Aman (≤ 1,10)", f"{format_koma(pct_wajar, 1)}%", f"{n_wajar} / {n_total} produk", delta_color="off")
    c2.metric("Perlu Negosiasi (1,10–1,25)", f"{format_koma(pct_negosiasi, 1)}%", f"{n_negosiasi} / {n_total} produk", delta_color="off")
    c3.metric("Flag – Wajib Cek (>1,25)", f"{format_koma(pct_flag, 1)}%", f"{n_flag} / {n_total} produk", delta_color="off")
    c4.metric(
        "Median Selisih vs Pasar",
        f"{selisih_med_pct:+.1f}%".replace(".", ","),
        f"Median PDR {format_koma(median_pdr, 2)}",
        delta_color="off",
    )

    st.divider()
    st.plotly_chart(build_fig3(df_filtered), use_container_width=True, key="fig3_ppk")

    st.divider()
    st.subheader("Daftar Produk Perlu Negosiasi & Cek Harga Pasar")
    render_action_table(df_filtered, key_prefix="ppk", default_filter="Perlu Negosiasi & Flag (>1,10)")

# --- TAB 3: LKPP (PENGELOLA KATALOG & KEBIJAKAN) ---
with tab_lkpp:
    st.markdown(
        "Fokus **Evaluasi Struktur Pasar & Kurasi Katalog**: mengidentifikasi pasar tipis (≤ 5 penyedia) "
        "yang memicu disparitas tinggi (**Gambar 4**) serta kategori yang paling mendesak untuk perbaikan "
        "kualitas data/spesifikasi (**Gambar 2**)."
    )
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Produk Pasar Tipis (≤ 5 penyedia)", f"{format_koma(pct_thin, 1)}%", f"{n_thin} / {n_total} produk", delta_color="off")
    c2.metric(
        "Proporsi Flag di Pasar Tipis",
        f"{format_koma(pct_thin_flag, 1)}%",
        f"{thin_flag_n} / {n_thin} produk" if n_thin > 0 else "0 / 0 produk",
        delta_color="off",
    )
    c3.metric("Total Produk Flag (>1,25)", f"{format_koma(pct_flag, 1)}%", f"{n_flag} / {n_total} produk", delta_color="off")
    c4.metric("Cakupan Sampel", f"{n_total} produk", f"{len(active_groups)} kelompok aktif", delta_color="off")

    st.divider()
    g4, g2 = st.columns(2)
    with g4:
        st.plotly_chart(build_fig4(df_filtered), use_container_width=True, key="fig4_lkpp")
    with g2:
        st.plotly_chart(build_fig2(df_filtered), use_container_width=True, key="fig2_lkpp")

    st.divider()
    st.subheader("Daftar Prioritas Kurasi & Penambahan Penyedia (Pasar Tipis)")
    render_action_table(df_filtered, key_prefix="lkpp", default_filter="Pasar Tipis (≤ 5 Penyedia)")
