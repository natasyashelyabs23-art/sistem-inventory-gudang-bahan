"""
Dashboard Inventori Gudang Bahan
Auto2000 - TSO Pasteur

Cara menjalankan:
  1. Letakkan file ini SATU FOLDER dengan file Excel:
     Sistem_Inventori_Gudang_Bahan_Auto2000_RAPIH.xlsx
  2. Buka terminal, masuk ke folder tersebut
  3. Jalankan: streamlit run dashboard_auto2000.py
"""

import os
import sys
import base64
import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go


EXCEL_FILE = "Sistem_Inventori_Gudang_Bahan_Auto2000 RAPIH.xlsx"


LOGO_FILE  = "auto2000.png"


st.set_page_config(
    page_title="Inventory — Auto2000 TSO Pasteur",
    page_icon="🔧",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ─────────────────────────────────────────────────────────────────────────────
# CSS
# ─────────────────────────────────────────────────────────────────────────────
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Syne:wght@600;700;800&family=Plus+Jakarta+Sans:wght@300;400;500;600&display=swap');

* { box-sizing: border-box; }
html, body, [class*="css"] {
    font-family: 'Plus Jakarta Sans', sans-serif;
}
.stApp {
    background: #0D0D0D;
    color: #F0EDE8;
}
#MainMenu, footer, header { visibility: hidden; }

/* Sidebar */
section[data-testid="stSidebar"] {
    background: #0D0D0D;
    border-right: 1px solid rgba(232,0,29,0.2);
}

/* Metric cards */
div[data-testid="metric-container"] {
    background: #1A0A0A;
    border-radius: 16px;
    padding: 20px 22px !important;
    border: 1px solid rgba(232,0,29,0.25);
    border-top: 3px solid #E8001D;
    box-shadow: 0 8px 32px rgba(232,0,29,0.15), 0 2px 8px rgba(0,0,0,0.4);
}
div[data-testid="metric-container"] label {
    color: #888880 !important;
    font-size: 11.5px !important;
    font-weight: 600 !important;
    text-transform: uppercase;
    letter-spacing: 0.7px;
}
div[data-testid="metric-container"] div[data-testid="stMetricValue"] {
    color: #F0EDE8 !important;
    font-family: 'Syne', sans-serif !important;
    font-size: 30px !important;
    font-weight: 800 !important;
    letter-spacing: -0.5px;
}
div[data-testid="metric-container"] div[data-testid="stMetricDelta"] {
    font-size: 12px !important;
    color: #888880 !important;
}

/* Dataframe */
div[data-testid="stDataFrame"] {
    border-radius: 12px;
    overflow: hidden;
    border: 1px solid rgba(232,0,29,0.15);
}

/* Plotly charts */
.js-plotly-plot {
    border-radius: 12px;
}

/* Divider */
hr { border-color: rgba(232,0,29,0.15) !important; }

/* Scrollbar */
::-webkit-scrollbar { width: 5px; height: 5px; }
::-webkit-scrollbar-track { background: #0D0D0D; }
::-webkit-scrollbar-thumb { background: #E8001D; border-radius: 3px; opacity: 0.5; }
</style>
""", unsafe_allow_html=True)

# ─────────────────────────────────────────────────────────────────────────────
# WARNA & KONSTANTA
# ─────────────────────────────────────────────────────────────────────────────
RED    = "#E8001D"
ORANGE = "#F97316"
GREEN  = "#22C55E"
BLUE   = "#60A5FA"
PURPLE = "#A78BFA"
DARK   = "#F0EDE8"
GRAY   = "#888880"

AVATAR_COLORS = [RED, BLUE, GREEN, ORANGE, PURPLE, "#0EA5E9", "#EC4899"]

PLOTLY_CFG = dict(
    paper_bgcolor="#140808",
    plot_bgcolor="#140808",
    font=dict(family="Plus Jakarta Sans", color="#F0EDE8", size=12),
)

# ─────────────────────────────────────────────────────────────────────────────
# LOGO LOADER
# ─────────────────────────────────────────────────────────────────────────────
def get_logo_html(size=52, radius=12):
    """
    Cari file logo di folder yang sama dengan script.
    Mendukung: PNG, JPG, JPEG, SVG, WEBP
    Jika tidak ditemukan -> tampil kotak merah A2K sebagai fallback.
    """
    logo_extensions = [".png", ".jpg", ".jpeg", ".svg", ".webp"]
    candidates = [LOGO_FILE]
    for base in ["logo", "logo_auto2000", "auto2000", "logo_a2k", "brand"]:
        for ext in logo_extensions:
            candidates.append(base + ext)

    found_path = None
    for candidate in candidates:
        path = os.path.join(script_dir, candidate)
        if os.path.exists(path):
            found_path = path
            break

    if found_path:
        ext = os.path.splitext(found_path)[1].lower()
        if ext == ".svg":
            import re
            with open(found_path, "r", encoding="utf-8") as f:
                svg = f.read()
            svg = re.sub(r'width="[^"]*"', f'width="{size}"', svg, count=1)
            svg = re.sub(r'height="[^"]*"', f'height="{size}"', svg, count=1)
            return (f'<div style="width:{size}px;height:{size}px;border-radius:{radius}px;'
                    f'overflow:hidden;flex-shrink:0;box-shadow:0 4px 20px rgba(232,0,29,0.4)">' 
                    + svg + '</div>')
        else:
            mime_map = {".jpg": "image/jpeg", ".jpeg": "image/jpeg",
                        ".png": "image/png", ".webp": "image/webp"}
            mime = mime_map.get(ext, "image/png")
            with open(found_path, "rb") as f:
                b64 = base64.b64encode(f.read()).decode()
            return (f'<div style="width:{size}px;height:{size}px;border-radius:{radius}px;' 
                    f'overflow:hidden;flex-shrink:0;background:#1A0A0A;padding:4px;' 
                    f'box-shadow:0 4px 20px rgba(232,0,29,0.4);">' 
                    f'<img src="data:{mime};base64,{b64}" ' 
                    f'style="width:100%;height:100%;object-fit:contain"/></div>')
    else:
        fs = int(size * 0.33)
        return (f'<div style="width:{size}px;height:{size}px;background:{RED};' 
                f'border-radius:{radius}px;display:flex;align-items:center;' 
                f'justify-content:center;flex-shrink:0;font-family:Syne,sans-serif;' 
                f'font-weight:800;font-size:{fs}px;color:white;' 
                f'box-shadow:0 4px 20px rgba(232,0,29,0.4)">A2K</div>')

# ─────────────────────────────────────────────────────────────────────────────
# CEK & CARI FILE OTOMATIS
# ─────────────────────────────────────────────────────────────────────────────
script_dir = os.path.dirname(os.path.abspath(__file__))
file_path  = os.path.join(script_dir, EXCEL_FILE)

# Jika nama persis tidak ditemukan, otomatis cari file xlsx di folder yang sama
if not os.path.exists(file_path):
    xlsx_files = [f for f in os.listdir(script_dir) if f.lower().endswith(".xlsx")]
    keywords   = ["auto2000", "inventori", "inventory", "gudang", "rapih"]
    match      = None
    for kw in keywords:
        match = next((f for f in xlsx_files if kw.lower() in f.lower()), None)
        if match:
            break
    if not match and xlsx_files:
        match = xlsx_files[0]
    if match:
        file_path  = os.path.join(script_dir, match)
        EXCEL_FILE = match
    else:
        found_list = "\n".join([f"• {f}" for f in xlsx_files]) if xlsx_files else "*(tidak ada file .xlsx)*"
        st.error(
            f"❌ **File Excel tidak ditemukan di:** `{script_dir}`\n\n"
            f"File .xlsx yang ada di folder:\n{found_list}\n\n"
            f"Letakkan file Excel inventory di folder yang sama dengan `dashboard_auto2000.py`."
        )
        st.stop()

# ─────────────────────────────────────────────────────────────────────────────
# LOAD DATA
# ─────────────────────────────────────────────────────────────────────────────
@st.cache_data
def load_data(path):
    xl = pd.read_excel(path, sheet_name=None, header=None)

    def parse(sheet_name, hrow=4):
        df = xl[sheet_name].copy()
        df.columns = [str(c).strip() for c in df.iloc[hrow].tolist()]
        df = df.iloc[hrow + 1:].reset_index(drop=True)
        df = df.dropna(how="all")
        return df

    # Data Barang
    barang = parse("Data Barang")
    for c in ["Qty", "Harga Beli", "Harga Jual PPN"]:
        if c in barang.columns:
            barang[c] = pd.to_numeric(barang[c], errors="coerce")
    barang = barang.dropna(subset=["Kode Barang"])

    # Barang Masuk
    masuk = parse("Barang Masuk")
    masuk["Jumlah Masuk"] = pd.to_numeric(masuk["Jumlah Masuk"], errors="coerce").fillna(0)

    # Data Mekanik
    mekanik = parse("Data Mekanik")
    mekanik["ID Mekanik"] = mekanik["ID Mekanik"].astype(str).str.replace(".0", "", regex=False).str.strip()

    # Rekap Stok
    rekap = parse("Rekap Stok")
    for c in ["Stok Awal", "Total Masuk", "Total Keluar", "Stok Akhir"]:
        if c in rekap.columns:
            rekap[c] = pd.to_numeric(rekap[c], errors="coerce").fillna(0).astype(int)
    rekap = rekap.dropna(subset=["Kode Barang"])

    # Rekap Mekanik
    rekap_mek = parse("Rekap Mekanik")
    rekap_mek["Total Transaksi"] = pd.to_numeric(rekap_mek["Total Transaksi"], errors="coerce").fillna(0).astype(int)
    rekap_mek["ID Mekanik"] = rekap_mek["ID Mekanik"].astype(str).str.replace(".0", "", regex=False).str.strip()
    rekap_mek = rekap_mek.dropna(subset=["Nama Mekanik"])

    return barang, masuk, mekanik, rekap, rekap_mek


try:
    df_barang, df_masuk, df_mekanik, df_rekap, df_rekap_mek = load_data(file_path)
except Exception as e:
    st.error(f"❌ Gagal membaca file Excel: `{e}`")
    st.stop()

# ─────────────────────────────────────────────────────────────────────────────
# HITUNG NILAI TAMBAHAN
# ─────────────────────────────────────────────────────────────────────────────
def label_stok(qty):
    if qty <= 5:   return "🔴 Rendah"
    if qty <= 20:  return "🟡 Sedang"
    return "🟢 Cukup"

df_rekap["Status"] = df_rekap["Stok Akhir"].apply(label_stok)

total_items       = len(df_rekap)
total_masuk       = int(df_masuk["Jumlah Masuk"].sum())
total_mekanik     = len(df_mekanik)
stok_rendah_count = len(df_rekap[df_rekap["Status"] == "🔴 Rendah"])
total_trx_mek     = int(df_rekap_mek["Total Transaksi"].sum())

# ─────────────────────────────────────────────────────────────────────────────
# SIDEBAR DENGAN LOGO
# ─────────────────────────────────────────────────────────────────────────────
with st.sidebar:
    sidebar_logo = get_logo_html(size=80, radius=16)
    st.markdown(f"""
    <div style="display:flex; flex-direction:column; align-items:center;
                padding:24px 16px 20px; text-align:center">
        {sidebar_logo}
        <div style="margin-top:14px">
            <div style="font-family:'Syne',sans-serif; font-weight:800; font-size:16px;
                         color:#F0EDE8; letter-spacing:-0.3px">Auto2000</div>
            <div style="font-size:11px; color:#888880; margin-top:2px">TSO Pasteur</div>
        </div>
    </div>
    <hr style="border-color:rgba(232,0,29,0.2); margin:0 0 16px">
    """, unsafe_allow_html=True)
    st.markdown(f"""
    <div style="padding:0 4px">
        <div style="font-size:10.5px; color:#888880; text-transform:uppercase;
                     letter-spacing:0.8px; font-weight:600; margin-bottom:8px">Info</div>
        <div style="font-size:12px; color:#F0EDE8; line-height:1.8">
            📁 <span style="color:#888880">File:</span><br>
            <code style="font-size:10px; color:#E8001D; word-break:break-all">{EXCEL_FILE}</code>
        </div>
        <div style="margin-top:14px; font-size:12px; color:#F0EDE8; line-height:1.8">
            🖼️ <span style="color:#888880">Logo:</span><br>
            <code style="font-size:10px; color:#E8001D">{LOGO_FILE}</code>
        </div>
    </div>
    """, unsafe_allow_html=True)

# ─────────────────────────────────────────────────────────────────────────────
# HEADER
# ─────────────────────────────────────────────────────────────────────────────
col_logo, col_info = st.columns([3, 1])

with col_logo:
    logo_html = get_logo_html(size=52, radius=12)
    st.markdown(f"""
    <div style="display:flex; align-items:center; gap:16px; padding: 8px 0 4px">
        {logo_html}
        <div>
            <div style="font-family:'Syne',sans-serif; font-size:22px; font-weight:800;
                         color:{DARK}; letter-spacing:-0.5px; line-height:1.1">
                SISTEM INVENTORY GUDANG BAHAN
            </div>
            <div style="font-size:13px; color:{GRAY}; margin-top:2px">
                Auto2000 — TSO Pasteur &nbsp;|&nbsp; Slok 3900
            </div>
        </div>
    </div>
    """, unsafe_allow_html=True)

with col_info:
    st.markdown(f"""
    <div style="text-align:right; padding-top:10px">
        <div style="font-size:12px; color:{GRAY}">{pd.Timestamp.now().strftime('%A, %d %B %Y')}</div>
        <div style="display:inline-flex; align-items:center; gap:6px; margin-top:6px;
                    background:rgba(34,197,94,0.15); color:#4ADE80; font-size:11.5px; font-weight:600;
                    padding:4px 12px; border-radius:20px">
            <span style="width:6px;height:6px;background:#22C55E;border-radius:50%;
                         display:inline-block;animation:pulse 2s infinite"></span>
            Data Aktif
        </div>
    </div>
    <style>@keyframes pulse {{0%,100%{{opacity:1}}50%{{opacity:.3}}}}</style>
    """, unsafe_allow_html=True)

st.markdown("<hr style='margin:16px 0 20px'>", unsafe_allow_html=True)

# ─────────────────────────────────────────────────────────────────────────────
# KPI CARDS
# ─────────────────────────────────────────────────────────────────────────────
c1, c2, c3, c4, c5 = st.columns(5)
c1.metric("📦 Jenis Barang",      f"{total_items}",                          "item terdaftar")
c2.metric("📥 Unit Barang Masuk", f"{total_masuk:,}".replace(",", "."),      "unit diterima")
c3.metric("👷 Total Mekanik",     f"{total_mekanik}",                        "mekanik aktif")
c4.metric("⚠️ Stok Rendah",      f"{stok_rendah_count}",                    "perlu restok")
c5.metric("🔁 Total Transaksi",   f"{total_trx_mek}",                        "aktivitas mekanik")

st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)

# ─────────────────────────────────────────────────────────────────────────────
# HELPER: card wrapper
# ─────────────────────────────────────────────────────────────────────────────
def card_title(title, emoji=""):
    st.markdown(f"""
    <div style="display:flex; align-items:center; gap:8px; margin-bottom:14px;
                padding-bottom:10px; border-bottom:1px solid rgba(232,0,29,0.2)">
        <div style="width:4px; height:18px; background:{RED}; border-radius:2px"></div>
        <span style="font-family:'Syne',sans-serif; font-size:14px; font-weight:700;
                      color:{DARK}">{emoji} {title}</span>
    </div>
    """, unsafe_allow_html=True)

def card_open():
    st.markdown("""
    <div style="background:#1A0A0A; border-radius:16px; padding:20px 22px;
                border:1px solid rgba(232,0,29,0.2);
                box-shadow:0 8px 40px rgba(232,0,29,0.12), 0 4px 16px rgba(0,0,0,0.5);
                margin-bottom:20px">
    """, unsafe_allow_html=True)

def card_close():
    st.markdown("</div>", unsafe_allow_html=True)

# ─────────────────────────────────────────────────────────────────────────────
# ROW 1 — Rekap Stok + Distribusi + Barang Masuk
# ─────────────────────────────────────────────────────────────────────────────
col_tbl, col_side = st.columns([1.55, 1])

with col_tbl:
    card_open()
    card_title("Rekap Stok Barang", "📋")

    # Filter
    status_opts = ["🟢 Cukup", "🟡 Sedang", "🔴 Rendah"]
    sel = st.multiselect("Filter Status:", status_opts, default=status_opts, label_visibility="collapsed")
    df_show = df_rekap[df_rekap["Status"].isin(sel)] if sel else df_rekap

    # Tampil tabel
    cols_display = ["Kode Barang", "Nama Barang", "Stok Awal", "Total Masuk", "Total Keluar", "Stok Akhir", "Status"]
    cols_display = [c for c in cols_display if c in df_show.columns]

    def highlight_status(val):
        mapping = {
            "🔴 Rendah": "background-color:rgba(232,0,29,0.2); color:#FCA5A5; font-weight:600",
            "🟡 Sedang": "background-color:rgba(249,115,22,0.2); color:#FCD34D; font-weight:600",
            "🟢 Cukup":  "background-color:rgba(34,197,94,0.15); color:#86EFAC; font-weight:600",
        }
        return mapping.get(val, "")

    styled = (df_show[cols_display]
              .style
              .applymap(highlight_status, subset=["Status"])
              .set_properties(**{"font-size": "12.5px"}))
    st.dataframe(styled, use_container_width=True, height=430, hide_index=True)
    card_close()

with col_side:
    # Donut chart
    card_open()
    card_title("Status Stok", "🟢")
    status_counts = df_rekap["Status"].value_counts().reset_index()
    status_counts.columns = ["Status", "Jumlah"]
    color_map = {"🟢 Cukup": GREEN, "🟡 Sedang": ORANGE, "🔴 Rendah": RED}

    fig_donut = px.pie(
        status_counts, names="Status", values="Jumlah",
        hole=0.62, color="Status", color_discrete_map=color_map
    )
    fig_donut.update_traces(
        textinfo="label+percent",
        textfont=dict(size=11.5),
        marker=dict(line=dict(color="#0D0D0D", width=3))
    )
    fig_donut.update_layout(
        **PLOTLY_CFG,
        height=220,
        showlegend=False,
        margin=dict(t=0, b=0, l=0, r=0),
        annotations=[dict(
            text=f"<b>{total_items}</b><br><span style='font-size:10px;color:{GRAY}'>Item</span>",
            x=0.5, y=0.5, showarrow=False, font=dict(size=18, color=DARK)
        )]
    )
    st.plotly_chart(fig_donut, use_container_width=True)
    card_close()

    # Bar barang masuk
    card_open()
    card_title("Penerimaan Barang Masuk", "📥")
    df_bm_chart = df_masuk[["Nama Barang", "Jumlah Masuk"]].dropna().sort_values("Jumlah Masuk", ascending=True)
    fig_bm = px.bar(
        df_bm_chart, x="Jumlah Masuk", y="Nama Barang", orientation="h",
        color="Jumlah Masuk",
        color_continuous_scale=[[0, RED], [0.3, ORANGE], [1, GREEN]],
        labels={"Jumlah Masuk": "Unit", "Nama Barang": ""},
        text="Jumlah Masuk",
    )
    fig_bm.update_traces(textposition="outside", textfont=dict(size=10, color=DARK), marker_line_width=0)
    fig_bm.update_layout(
        **PLOTLY_CFG,
        height=270, coloraxis_showscale=False,
        margin=dict(t=0, b=0, l=0, r=40),
        xaxis=dict(gridcolor="rgba(232,0,29,0.1)"),
        yaxis=dict(tickfont=dict(size=10.5)),
    )
    st.plotly_chart(fig_bm, use_container_width=True)
    card_close()

# ─────────────────────────────────────────────────────────────────────────────
# ROW 2 — Stok Awal vs Akhir + Daftar Mekanik
# ─────────────────────────────────────────────────────────────────────────────
col_bar, col_mek = st.columns([1.55, 1])

with col_bar:
    card_open()
    card_title("Perbandingan Stok Awal vs Stok Akhir", "📊")
    df_compare = df_rekap.sort_values("Stok Awal", ascending=True).tail(20)
    fig_cmp = go.Figure()
    fig_cmp.add_trace(go.Bar(
        y=df_compare["Nama Barang"], x=df_compare["Stok Awal"],
        name="Stok Awal", orientation="h",
        marker=dict(color=BLUE, opacity=0.4), hovertemplate="%{x} unit<extra>Stok Awal</extra>"
    ))
    fig_cmp.add_trace(go.Bar(
        y=df_compare["Nama Barang"], x=df_compare["Stok Akhir"],
        name="Stok Akhir", orientation="h",
        marker=dict(color=RED), hovertemplate="%{x} unit<extra>Stok Akhir</extra>"
    ))
    fig_cmp.update_layout(
        **PLOTLY_CFG,
        barmode="overlay", height=400,
        margin=dict(t=10, b=10, l=0, r=20),
        legend=dict(orientation="h", y=1.08, x=1, xanchor="right",
                    font=dict(size=12), bgcolor="rgba(0,0,0,0)"),
        xaxis=dict(gridcolor="rgba(232,0,29,0.1)", title="Jumlah Unit"),
        yaxis=dict(tickfont=dict(size=10.5)),
    )
    st.plotly_chart(fig_cmp, use_container_width=True)
    card_close()

with col_mek:
    card_open()
    card_title("Daftar Mekanik Aktif", "👷")
    rows = ""
    for i, row in df_mekanik.iterrows():
        nama     = str(row["Nama Mekanik"]).strip()
        uid      = str(row["ID Mekanik"]).strip()
        initials = "".join([w[0] for w in nama.split()[:2]]).upper()
        color    = AVATAR_COLORS[i % len(AVATAR_COLORS)]
        rows += f"""
        <div style="display:flex; align-items:center; gap:12px; padding:9px 12px;
                     margin-bottom:6px; background:rgba(232,0,29,0.05); border:1px solid rgba(232,0,29,0.15);
                     border-radius:10px">
            <div style="width:34px; height:34px; border-radius:9px; background:{color};
                         flex-shrink:0; display:flex; align-items:center; justify-content:center;
                         font-family:'Syne',sans-serif; font-weight:700; font-size:12px; color:white">
                {initials}</div>
            <div style="flex:1; min-width:0">
                <div style="font-size:12.5px; font-weight:500; color:{DARK};
                             white-space:nowrap; overflow:hidden; text-overflow:ellipsis">{nama}</div>
                <div style="font-size:11px; color:{GRAY}">ID: {uid}</div>
            </div>
        </div>"""
    st.markdown(f"<div style='max-height:400px; overflow-y:auto; padding-right:2px'>{rows}</div>",
                unsafe_allow_html=True)
    card_close()

# ─────────────────────────────────────────────────────────────────────────────
# ROW 3 — Data Barang & Harga
# ─────────────────────────────────────────────────────────────────────────────
card_open()
card_title("Data Barang & Harga", "💰")

cols_b = [c for c in ["Kode Barang","Nama Barang","Qty","Harga Beli","Harga Jual PPN"] if c in df_barang.columns]
df_b_show = df_barang[cols_b].copy()
fmt_dict = {}
for c in ["Harga Beli", "Harga Jual PPN"]:
    if c in df_b_show.columns:
        fmt_dict[c] = "Rp {:,.0f}"
for c in ["Qty"]:
    if c in df_b_show.columns:
        fmt_dict[c] = "{:,.0f}"

styled_b = (df_b_show.style
            .format(fmt_dict, na_rep="—")
            .set_properties(**{"font-size":"12.5px"}))
st.dataframe(styled_b, use_container_width=True, height=360, hide_index=True)
card_close()

# ─────────────────────────────────────────────────────────────────────────────
# ROW 4 — Rekap Mekanik
# ─────────────────────────────────────────────────────────────────────────────
card_open()
card_title("Rekapitulasi Aktivitas Mekanik", "🔁")

col_rm_tbl, col_rm_bar = st.columns([1, 1.4])

with col_rm_tbl:
    # Tabel rekap mekanik
    cols_rm = [c for c in ["ID Mekanik","Nama Mekanik","Total Transaksi"] if c in df_rekap_mek.columns]
    df_rm_show = df_rekap_mek[cols_rm].copy()

    def style_trx(val):
        if isinstance(val, (int, float)):
            if val == 0: return f"color:{GRAY}"
            return "color:#86EFAC; background:rgba(34,197,94,0.15); font-weight:600"
        return ""

    styled_rm = (df_rm_show.style
                 .applymap(style_trx, subset=["Total Transaksi"])
                 .set_properties(**{"font-size":"12.5px"}))
    st.dataframe(styled_rm, use_container_width=True, height=440, hide_index=True)

with col_rm_bar:
    # Bar chart mekanik
    df_rm_chart = df_rekap_mek.copy().sort_values("Total Transaksi", ascending=True)
    df_rm_chart["Nama Pendek"] = df_rm_chart["Nama Mekanik"].apply(
        lambda x: " ".join(str(x).strip().split()[:2])
    )
    bar_cols = [GREEN if t > 0 else "#E5E7EB" for t in df_rm_chart["Total Transaksi"]]

    fig_rm = go.Figure(go.Bar(
        x=df_rm_chart["Total Transaksi"],
        y=df_rm_chart["Nama Pendek"],
        orientation="h",
        marker=dict(color=bar_cols, line=dict(width=0)),
        text=df_rm_chart["Total Transaksi"],
        textposition="outside",
        textfont=dict(color=DARK, size=11),
        hovertext=df_rm_chart["Nama Mekanik"],
        hovertemplate="%{hovertext}<br>Transaksi: %{x}<extra></extra>",
    ))
    fig_rm.update_layout(
        **PLOTLY_CFG,
        height=440,
        margin=dict(t=10, b=10, l=0, r=50),
        xaxis=dict(gridcolor="rgba(232,0,29,0.1)", title="Total Transaksi",
                   tickfont=dict(size=11)),
        yaxis=dict(tickfont=dict(size=11)),
    )
    st.plotly_chart(fig_rm, use_container_width=True)

# Summary KPI mekanik
st.markdown("<hr style='margin:16px 0 14px; border-color:rgba(232,0,29,0.15)'>", unsafe_allow_html=True)
aktif   = int((df_rekap_mek["Total Transaksi"] > 0).sum())
nonaktif = len(df_rekap_mek) - aktif

km1, km2, km3, km4 = st.columns(4)
km1.metric("🔁 Total Transaksi",         f"{total_trx_mek}", "semua mekanik")
km2.metric("✅ Mekanik Ada Transaksi",    f"{aktif}",         f"dari {len(df_rekap_mek)} mekanik")
km3.metric("💤 Belum Ada Transaksi",      f"{nonaktif}",      "mekanik")

if total_trx_mek > 0:
    top_idx  = df_rekap_mek["Total Transaksi"].idxmax()
    top_nama = str(df_rekap_mek.loc[top_idx, "Nama Mekanik"]).strip()
    top_trx  = int(df_rekap_mek.loc[top_idx, "Total Transaksi"])
    km4.metric("🏆 Tertinggi", top_nama[:20], f"{top_trx} transaksi")
else:
    km4.metric("🏆 Tertinggi", "—", "Belum ada transaksi")

card_close()

# ─────────────────────────────────────────────────────────────────────────────
# FOOTER
# ─────────────────────────────────────────────────────────────────────────────
st.markdown(f"""
<hr style='margin:28px 0 16px'>
<div style='text-align:center; font-size:12px; color:{GRAY}; padding-bottom:20px'>
    Dashboard Inventori Gudang Bahan &nbsp;—&nbsp;
    <strong style='color:{DARK}'>Auto2000 TSO Pasteur</strong>
    &nbsp;|&nbsp; Slok 3900 &nbsp;|&nbsp;
    File: <code style='background:#2a0a0a; color:#E8001D; padding:2px 6px; border-radius:4px'>{EXCEL_FILE}</code>
</div>
""", unsafe_allow_html=True)