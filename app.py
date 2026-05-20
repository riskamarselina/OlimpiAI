import streamlit as st
import pandas as pd
import numpy as np
import joblib
import io
from openpyxl import Workbook
from openpyxl.styles import (
    PatternFill, Font, Alignment, Border, Side, GradientFill
)
from openpyxl.utils import get_column_letter
import plotly.graph_objects as go
import plotly.express as px
from datetime import datetime

# ── Page config ──────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="OlimpiAI · Seleksi Olimpiade Matematika",
    page_icon="🏆",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ── Custom CSS ────────────────────────────────────────────────────────────────
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@300;400;500;600;700;800&family=Sora:wght@400;600;700&display=swap');

html, body, [class*="css"] {
    font-family: 'Plus Jakarta Sans', sans-serif;
}

/* Background */
.stApp {
    background: linear-gradient(135deg, #0f0c29 0%, #302b63 50%, #24243e 100%);
    min-height: 100vh;
}

/* Sidebar */
[data-testid="stSidebar"] {
    background: rgba(255,255,255,0.04) !important;
    backdrop-filter: blur(20px);
    border-right: 1px solid rgba(255,255,255,0.08);
}
[data-testid="stSidebar"] * { color: #e2e8f0 !important; }

/* Header hero */
.hero-container {
    background: linear-gradient(135deg, rgba(99,102,241,0.3) 0%, rgba(168,85,247,0.3) 100%);
    border: 1px solid rgba(255,255,255,0.12);
    border-radius: 24px;
    padding: 48px 40px;
    text-align: center;
    margin-bottom: 32px;
    backdrop-filter: blur(10px);
    position: relative;
    overflow: hidden;
}
.hero-container::before {
    content: '';
    position: absolute;
    top: -50%; left: -50%;
    width: 200%; height: 200%;
    background: radial-gradient(circle, rgba(99,102,241,0.15) 0%, transparent 60%);
    animation: pulse 4s ease-in-out infinite;
}
@keyframes pulse {
    0%, 100% { transform: scale(1); opacity: 0.5; }
    50% { transform: scale(1.1); opacity: 1; }
}
.hero-title {
    font-family: 'Sora', sans-serif;
    font-size: 3rem;
    font-weight: 700;
    background: linear-gradient(135deg, #a78bfa, #60a5fa, #f472b6);
    -webkit-background-clip: text;
    -webkit-text-fill-color: transparent;
    background-clip: text;
    margin: 0;
    position: relative;
    z-index: 1;
}
.hero-subtitle {
    color: rgba(226,232,240,0.75);
    font-size: 1.1rem;
    margin-top: 12px;
    position: relative;
    z-index: 1;
}

/* Cards */
.glass-card {
    background: rgba(255,255,255,0.05);
    border: 1px solid rgba(255,255,255,0.1);
    border-radius: 16px;
    padding: 28px;
    backdrop-filter: blur(10px);
    margin-bottom: 20px;
}
.section-title {
    font-family: 'Sora', sans-serif;
    font-size: 1.3rem;
    font-weight: 600;
    color: #a78bfa;
    margin-bottom: 16px;
    display: flex;
    align-items: center;
    gap: 8px;
}

/* Status badges */
.status-siap {
    background: linear-gradient(135deg, #059669, #10b981);
    color: white;
    padding: 12px 24px;
    border-radius: 50px;
    font-weight: 700;
    font-size: 1.1rem;
    display: inline-block;
    box-shadow: 0 4px 20px rgba(16,185,129,0.4);
    font-family: 'Sora', sans-serif;
}
.status-potensial {
    background: linear-gradient(135deg, #d97706, #f59e0b);
    color: white;
    padding: 12px 24px;
    border-radius: 50px;
    font-weight: 700;
    font-size: 1.1rem;
    display: inline-block;
    box-shadow: 0 4px 20px rgba(245,158,11,0.4);
    font-family: 'Sora', sans-serif;
}
.status-tidak {
    background: linear-gradient(135deg, #dc2626, #ef4444);
    color: white;
    padding: 12px 24px;
    border-radius: 50px;
    font-weight: 700;
    font-size: 1.1rem;
    display: inline-block;
    box-shadow: 0 4px 20px rgba(239,68,68,0.4);
    font-family: 'Sora', sans-serif;
}

/* Score input cards */
.metric-card {
    background: rgba(99,102,241,0.1);
    border: 1px solid rgba(99,102,241,0.3);
    border-radius: 12px;
    padding: 16px;
    text-align: center;
}

/* Tabs */
.stTabs [data-baseweb="tab-list"] {
    background: rgba(255,255,255,0.05) !important;
    border-radius: 12px;
    padding: 4px;
    gap: 4px;
}
.stTabs [data-baseweb="tab"] {
    background: transparent !important;
    color: rgba(226,232,240,0.6) !important;
    border-radius: 8px !important;
    font-weight: 500;
}
.stTabs [aria-selected="true"] {
    background: rgba(99,102,241,0.5) !important;
    color: white !important;
}

/* Inputs */
.stSlider > div > div > div > div { background: #6366f1 !important; }
.stNumberInput input { 
    background: rgba(255,255,255,0.08) !important; 
    color: white !important; 
    border: 1px solid rgba(99,102,241,0.4) !important;
    border-radius: 8px !important;
}
.stButton > button {
    background: linear-gradient(135deg, #6366f1, #8b5cf6) !important;
    color: white !important;
    border: none !important;
    border-radius: 12px !important;
    font-weight: 600 !important;
    font-size: 1rem !important;
    padding: 12px 32px !important;
    transition: all 0.3s ease !important;
    box-shadow: 0 4px 20px rgba(99,102,241,0.4) !important;
}
.stButton > button:hover {
    transform: translateY(-2px) !important;
    box-shadow: 0 8px 30px rgba(99,102,241,0.6) !important;
}

/* Download button */
.stDownloadButton > button {
    background: linear-gradient(135deg, #059669, #10b981) !important;
    color: white !important;
    border: none !important;
    border-radius: 12px !important;
    font-weight: 600 !important;
    padding: 12px 32px !important;
    box-shadow: 0 4px 20px rgba(16,185,129,0.4) !important;
}

/* File uploader */
[data-testid="stFileUploader"] {
    background: rgba(255,255,255,0.04) !important;
    border: 2px dashed rgba(99,102,241,0.5) !important;
    border-radius: 16px !important;
    padding: 16px !important;
}

/* Info boxes */
.rec-box {
    border-left: 4px solid;
    border-radius: 0 12px 12px 0;
    padding: 16px 20px;
    margin: 10px 0;
    backdrop-filter: blur(5px);
}
.rec-review { border-color: #60a5fa; background: rgba(96,165,250,0.08); }
.rec-saran  { border-color: #a78bfa; background: rgba(167,139,250,0.08); }
.rec-rekom  { border-color: #34d399; background: rgba(52,211,153,0.08); }
.rec-box p  { color: #e2e8f0; margin: 0; line-height: 1.7; font-size: 0.95rem; }
.rec-label  { font-weight: 700; font-size: 0.75rem; letter-spacing: 0.08em; 
               text-transform: uppercase; margin-bottom: 8px; }

/* Table styling */
.dataframe { background: transparent !important; }
[data-testid="stDataFrame"] { border-radius: 12px; overflow: hidden; }

/* All text */
h1,h2,h3,h4,h5,h6,p,label,span { color: #e2e8f0 !important; }
.stMarkdown p { color: #cbd5e1 !important; }

/* Scrollbar */
::-webkit-scrollbar { width: 6px; }
::-webkit-scrollbar-track { background: rgba(255,255,255,0.05); }
::-webkit-scrollbar-thumb { background: rgba(99,102,241,0.5); border-radius: 3px; }
</style>
""", unsafe_allow_html=True)


# ── Load model ────────────────────────────────────────────────────────────────
@st.cache_resource
def load_model():
    import os
    model  = joblib.load(os.path.join(os.path.dirname(__file__), "model_olimpiade.pkl"))
    scaler = joblib.load(os.path.join(os.path.dirname(__file__), "scaler_olimpiade.pkl"))
    return model, scaler

model, scaler = load_model()
FEATURES = ['NUM_ALJ', 'NUM_GEO', 'NUM_BIL', 'NUM_DAT', 'NUM_L3', 'LIT']
LABEL_MAP = {0: "Tidak Siap", 1: "Potensial", 2: "Siap Olimpiade"}
COLOR_MAP  = {0: "#ef4444",    1: "#f59e0b",   2: "#10b981"}

# ── Helper functions ──────────────────────────────────────────────────────────
def predict_single(scores: dict) -> dict:
    arr = np.array([[scores[f] for f in FEATURES]])
    arr_scaled = scaler.transform(arr)
    label = int(model.predict(arr_scaled)[0])
    proba = model.predict_proba(arr_scaled)[0]
    return {"label": label, "label_text": LABEL_MAP[label], "proba": proba}

def generate_review(scores: dict, label: int) -> str:
    avg = np.mean(list(scores.values()))
    min_k = min(scores, key=scores.get)
    max_k = max(scores, key=scores.get)
    nama_map = {
        "NUM_ALJ": "Numerasi Aljabar", "NUM_GEO": "Numerasi Geometri",
        "NUM_BIL": "Numerasi Bilangan", "NUM_DAT": "Data & Ketidakpastian",
        "NUM_L3":  "Kemampuan Menalar", "LIT": "Literasi Matematika",
    }
    if label == 2:
        return (f"Siswa menunjukkan performa luar biasa dengan rata-rata skor {avg:.1f}/100. "
                f"Kekuatan terbesar berada pada {nama_map[max_k]} ({scores[max_k]:.1f}). "
                "Profil kemampuan yang komprehensif dan seimbang ini menjadikan siswa kandidat kuat untuk olimpiade.")
    elif label == 1:
        return (f"Siswa memiliki rata-rata skor {avg:.1f}/100 yang menunjukkan potensi yang baik. "
                f"Aspek {nama_map[max_k]} ({scores[max_k]:.1f}) adalah keunggulan utama, "
                f"namun perlu perhatian pada {nama_map[min_k]} ({scores[min_k]:.1f}) "
                "untuk memenuhi standar olimpiade.")
    else:
        return (f"Siswa masih perlu pengembangan lebih lanjut dengan rata-rata skor {avg:.1f}/100. "
                f"Fokus utama perlu diberikan pada {nama_map[min_k]} ({scores[min_k]:.1f}) "
                "sebagai titik lemah yang paling membutuhkan perhatian segera.")

def generate_saran(scores: dict, label: int) -> str:
    avg = np.mean(list(scores.values()))
    if label == 2:
        return ("Pertahankan rutinitas belajar dan mulai latihan soal olimpiade tingkat lanjut (OSK/OSP). "
                "Ikuti try-out olimpiade daerah, perkuat kemampuan pembuktian matematis, "
                "dan mulai studi mandiri topik olimpiade seperti teori bilangan dan kombinatorika.")
    elif label == 1:
        return ("Intensifkan latihan pada materi yang masih di bawah 65. "
                f"Lakukan sesi latihan terfokus 2–3 jam/minggu khusus bidang lemah. "
                "Ikuti bimbingan olimpiade reguler dan evaluasi progress setiap 4 minggu.")
    else:
        return ("Perkuat fondasi konsep dasar matematika terlebih dahulu sebelum masuk soal olimpiade. "
                "Disarankan mengikuti program remedial pada bidang-bidang di bawah 50, "
                "dan buat jadwal belajar terstruktur dengan target peningkatan 5–10 poin per bulan.")

def generate_rekomendasi(scores: dict, label: int) -> str:
    weak = [k for k, v in scores.items() if v < 60]
    nama_map = {
        "NUM_ALJ": "Aljabar", "NUM_GEO": "Geometri",
        "NUM_BIL": "Bilangan", "NUM_DAT": "Data & Statistika",
        "NUM_L3":  "Penalaran", "LIT": "Literasi",
    }
    if label == 2:
        return ("✦ Daftarkan ke seleksi OSK (Olimpiade Sains Kabupaten) \n"
                "✦ Ikuti pelatihan olimpiade tingkat lanjut \n"
                "✦ Bergabung dengan komunitas matematika kompetitif \n"
                "✦ Kerjakan soal IMO/AMC untuk pemanasan")
    elif label == 1:
        weak_str = ", ".join([nama_map.get(w, w) for w in weak]) if weak else "semua bidang"
        return (f"✦ Fokus peningkatan pada: {weak_str} \n"
                "✦ Ikuti bimbingan olimpiade mingguan \n"
                "✦ Kerjakan bank soal olimpiade tingkat kabupaten \n"
                "✦ Evaluasi ulang dalam 2 bulan ke depan")
    else:
        weak_str = ", ".join([nama_map.get(w, w) for w in weak]) if weak else "semua bidang"
        return (f"✦ Prioritaskan penguatan materi dasar: {weak_str} \n"
                "✦ Ikuti program remedial dan les tambahan \n"
                "✦ Bangun kebiasaan belajar matematika harian minimal 30 menit \n"
                "✦ Gunakan modul latihan soal tingkat SMP/SMA sesuai jenjang")

def make_radar_chart(scores: dict) -> go.Figure:
    labels_map = {
        "NUM_ALJ": "Aljabar", "NUM_GEO": "Geometri",
        "NUM_BIL": "Bilangan", "NUM_DAT": "Data & KT",
        "NUM_L3": "Menalar", "LIT": "Literasi",
    }
    categories = [labels_map[f] for f in FEATURES]
    values = [scores[f] for f in FEATURES]
    values_closed = values + [values[0]]
    categories_closed = categories + [categories[0]]

    fig = go.Figure()
    fig.add_trace(go.Scatterpolar(
        r=values_closed, theta=categories_closed, fill='toself',
        fillcolor='rgba(99,102,241,0.2)', line=dict(color='#6366f1', width=2.5),
        name='Skor Siswa',
        hovertemplate='%{theta}: %{r:.1f}<extra></extra>'
    ))
    # Reference line 70
    ref_values = [70] * len(categories_closed)
    fig.add_trace(go.Scatterpolar(
        r=ref_values, theta=categories_closed, mode='lines',
        line=dict(color='rgba(245,158,11,0.6)', width=1.5, dash='dot'),
        name='Target Olimpiade (70)'
    ))
    fig.update_layout(
        polar=dict(
            radialaxis=dict(visible=True, range=[0, 100], gridcolor='rgba(255,255,255,0.1)',
                            tickfont=dict(color='rgba(226,232,240,0.7)', size=11),
                            tickvals=[20,40,60,80,100]),
            angularaxis=dict(gridcolor='rgba(255,255,255,0.1)',
                             tickfont=dict(color='#e2e8f0', size=12, family='Plus Jakarta Sans')),
            bgcolor='rgba(0,0,0,0)',
        ),
        paper_bgcolor='rgba(0,0,0,0)', plot_bgcolor='rgba(0,0,0,0)',
        legend=dict(font=dict(color='#e2e8f0'), bgcolor='rgba(0,0,0,0)'),
        margin=dict(l=40, r=40, t=20, b=20),
        height=380,
    )
    return fig

def make_gauge(proba_label: float, label: int) -> go.Figure:
    colors = {0: "#ef4444", 1: "#f59e0b", 2: "#10b981"}
    fig = go.Figure(go.Indicator(
        mode="gauge+number",
        value=round(proba_label * 100, 1),
        number={'suffix': '%', 'font': {'size': 40, 'color': '#e2e8f0', 'family': 'Sora'}},
        gauge={
            'axis': {'range': [0, 100], 'tickcolor': 'rgba(255,255,255,0.3)',
                     'tickfont': {'color': 'rgba(255,255,255,0.5)'}},
            'bar': {'color': colors[label], 'thickness': 0.25},
            'bgcolor': 'rgba(255,255,255,0.05)',
            'bordercolor': 'rgba(255,255,255,0.1)',
            'steps': [
                {'range': [0, 40], 'color': 'rgba(239,68,68,0.15)'},
                {'range': [40, 70], 'color': 'rgba(245,158,11,0.15)'},
                {'range': [70, 100], 'color': 'rgba(16,185,129,0.15)'},
            ],
            'threshold': {'line': {'color': colors[label], 'width': 3}, 'value': proba_label * 100}
        },
    ))
    fig.update_layout(
        paper_bgcolor='rgba(0,0,0,0)', plot_bgcolor='rgba(0,0,0,0)',
        height=220, margin=dict(l=20, r=20, t=20, b=20),
    )
    return fig

def export_to_excel(df_result: pd.DataFrame) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Hasil Seleksi Olimpiade"

    # ── Color palette ──
    clr_purple   = "7C3AED"
    clr_bg       = "0F0C29"
    clr_header   = "1E1B4B"
    clr_siap     = "065F46"
    clr_potensial= "78350F"
    clr_tidak    = "7F1D1D"
    clr_siap_txt     = "10B981"
    clr_potensial_txt= "F59E0B"
    clr_tidak_txt    = "EF4444"
    clr_white    = "FFFFFF"
    clr_light    = "E2E8F0"

    thin = Side(border_style="thin", color="3B3270")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # ── Title block ──
    ws.merge_cells("A1:L2")
    title_cell = ws["A1"]
    title_cell.value = "🏆  OlimpiAI — Laporan Seleksi Tahap Awal Calon Peserta Olimpiade Matematika"
    title_cell.font = Font(name="Calibri", size=16, bold=True, color=clr_white)
    title_cell.fill = PatternFill("solid", fgColor=clr_purple)
    title_cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 20
    ws.row_dimensions[2].height = 20

    ws.merge_cells("A3:L3")
    date_cell = ws["A3"]
    date_cell.value = f"Tanggal Cetak: {datetime.now().strftime('%d %B %Y, %H:%M WIB')}    |    Total Siswa: {len(df_result)}"
    date_cell.font = Font(name="Calibri", size=11, color="A5B4FC")
    date_cell.fill = PatternFill("solid", fgColor=clr_header)
    date_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[3].height = 18

    # ── Summary row ──
    from collections import Counter
    ctr = Counter(df_result["Status Kesiapan"])
    ws.merge_cells("A4:D4"); ws["A4"].value = f"✅  Siap Olimpiade: {ctr.get('Siap Olimpiade', 0)} siswa"
    ws.merge_cells("E4:H4"); ws["E4"].value = f"⭐  Potensial: {ctr.get('Potensial', 0)} siswa"
    ws.merge_cells("I4:L4"); ws["I4"].value = f"❌  Tidak Siap: {ctr.get('Tidak Siap', 0)} siswa"
    for cell_ref, clr_bg_sum, clr_txt in [("A4", "064E3B", clr_siap_txt),
                                             ("E4", "451A03", clr_potensial_txt),
                                             ("I4", "450A0A", clr_tidak_txt)]:
        c = ws[cell_ref]
        c.fill = PatternFill("solid", fgColor=clr_bg_sum)
        c.font = Font(name="Calibri", size=11, bold=True, color=clr_txt)
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[4].height = 22

    # ── Header row ──
    headers = ["No", "Nama/ID Siswa", "Aljabar", "Geometri", "Bilangan",
               "Data & KT", "Menalar", "Literasi", "Rata-Rata",
               "Status Kesiapan", "Rekomendasi Utama", "Saran Tindak Lanjut"]
    header_row = 5
    for col_i, h in enumerate(headers, 1):
        c = ws.cell(row=header_row, column=col_i, value=h)
        c.font = Font(name="Calibri", size=11, bold=True, color=clr_white)
        c.fill = PatternFill("solid", fgColor="312E81")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border
    ws.row_dimensions[header_row].height = 28

    # ── Data rows ──
    col_map_feat = {
        "NUM_ALJ": "Aljabar", "NUM_GEO": "Geometri", "NUM_BIL": "Bilangan",
        "NUM_DAT": "Data & KT", "NUM_L3": "Menalar", "LIT": "Literasi"
    }
    feat_cols = list(col_map_feat.keys())

    for row_i, (_, row) in enumerate(df_result.iterrows(), 1):
        r = header_row + row_i
        status = row.get("Status Kesiapan", "")
        if status == "Siap Olimpiade":
            row_bg = "0D2B1D"; txt_status_clr = clr_siap_txt; status_bg = "065F46"
        elif status == "Potensial":
            row_bg = "2D1B06"; txt_status_clr = clr_potensial_txt; status_bg = "78350F"
        else:
            row_bg = "2D0909"; txt_status_clr = clr_tidak_txt; status_bg = "7F1D1D"

        even_bg = "1A1744" if row_i % 2 == 0 else "13103B"

        scores_row = [row.get(f, 0) for f in feat_cols]
        avg_row = np.mean(scores_row)

        rec_short = row.get("Rekomendasi", "")
        saran_short = row.get("Saran", "")
        # Shorten for cell
        rec_cell = rec_short.replace("✦ ", "• ").replace("\n", " | ")[:200] if rec_short else ""
        saran_cell = saran_short[:200] if saran_short else ""

        row_data = [
            row_i,
            row.get("Nama/ID Siswa", f"Siswa-{row_i}"),
            *scores_row,
            round(avg_row, 2),
            status,
            rec_cell,
            saran_cell,
        ]

        for col_i, val in enumerate(row_data, 1):
            c = ws.cell(row=r, column=col_i, value=val)
            # Status column (col 10) gets special bg
            if col_i == 10:
                c.fill = PatternFill("solid", fgColor=status_bg)
                c.font = Font(name="Calibri", size=10, bold=True, color=txt_status_clr)
            else:
                c.fill = PatternFill("solid", fgColor=even_bg)
                c.font = Font(name="Calibri", size=10, color=clr_light)
            c.alignment = Alignment(horizontal="center" if col_i not in [2, 11, 12] else "left",
                                    vertical="center", wrap_text=True)
            c.border = border
            # Score coloring (cols 3–8)
            if 3 <= col_i <= 8 and isinstance(val, (int, float)):
                if val >= 75: c.font = Font(name="Calibri", size=10, bold=True, color=clr_siap_txt)
                elif val >= 55: c.font = Font(name="Calibri", size=10, color="FCD34D")
                else: c.font = Font(name="Calibri", size=10, color=clr_tidak_txt)
            # Rata-rata (col 9)
            if col_i == 9 and isinstance(val, (int, float)):
                if val >= 75: c.font = Font(name="Calibri", size=10, bold=True, color=clr_siap_txt)
                elif val >= 55: c.font = Font(name="Calibri", size=10, bold=True, color="FCD34D")
                else: c.font = Font(name="Calibri", size=10, bold=True, color=clr_tidak_txt)

        ws.row_dimensions[r].height = 50

    # ── Column widths ──
    col_widths = [5, 22, 11, 11, 11, 12, 11, 11, 11, 17, 45, 45]
    for col_i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(col_i)].width = w

    # ── Legend sheet ──
    ws2 = wb.create_sheet("Keterangan & Legenda")
    legends = [
        ("STATUS", "KRITERIA", "WARNA"),
        ("Siap Olimpiade", "Rata-rata ≥75, semua skor ≥60, Aljabar ≥70", "Hijau — Sangat Layak"),
        ("Potensial", "Rata-rata ≥55, skor minimum ≥40", "Kuning — Perlu Pembinaan"),
        ("Tidak Siap", "Di bawah ambang batas potensial", "Merah — Perlu Penguatan Dasar"),
        ("", "", ""),
        ("KOLOM SKOR", "NAMA LENGKAP", "RENTANG"),
        ("Aljabar", "Numerasi Aljabar", "0 – 100"),
        ("Geometri", "Numerasi Geometri", "0 – 100"),
        ("Bilangan", "Numerasi Bilangan", "0 – 100"),
        ("Data & KT", "Data dan Ketidakpastian", "0 – 100"),
        ("Menalar", "Kemampuan Menalar (L3)", "0 – 100"),
        ("Literasi", "Literasi Matematika", "0 – 100"),
    ]
    for ri, leg in enumerate(legends, 1):
        for ci, val in enumerate(leg, 1):
            c = ws2.cell(row=ri, column=ci, value=val)
            c.font = Font(name="Calibri", size=11, bold=(ri in [1, 6]), color=clr_white if ri in [1, 6] else clr_light)
            c.fill = PatternFill("solid", fgColor="312E81" if ri in [1, 6] else "1A1744")
            c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            c.border = border
        ws2.row_dimensions[ri].height = 20
    for ci, w in zip([1, 2, 3], [18, 45, 30]):
        ws2.column_dimensions[get_column_letter(ci)].width = w

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


# ══════════════════════════════════════════════════════════════════════════════
#  LAYOUT
# ══════════════════════════════════════════════════════════════════════════════
st.markdown("""
<div class="hero-container">
  <div class="hero-title">🏆 OlimpiAI</div>
  <div class="hero-subtitle">Sistem Cerdas Seleksi Tahap Awal Calon Peserta Olimpiade Matematika<br>
  Berbasis Machine Learning · Random Forest Classifier · Akurasi 99%</div>
</div>
""", unsafe_allow_html=True)

# ── Sidebar ────────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("### 📌 Tentang Sistem")
    st.markdown("""
    **OlimpiAI** menggunakan model **Random Forest** yang dilatih pada data 30.000 siswa 
    untuk memprediksi kesiapan olimpiade matematika.

    ---
    **6 Dimensi Penilaian:**
    - 🔢 Numerasi Aljabar
    - 📐 Numerasi Geometri  
    - 🔣 Numerasi Bilangan
    - 📊 Data & Ketidakpastian
    - 🧠 Kemampuan Menalar
    - 📚 Literasi Matematika

    ---
    **Status Keluaran:**
    - 🟢 **Siap Olimpiade** — Siap seleksi
    - 🟡 **Potensial** — Perlu pembinaan
    - 🔴 **Tidak Siap** — Perlu penguatan
    
    ---
    **Akurasi Model:** 99%  
    **Metode:** Random Forest (200 trees)  
    **Data Training:** 29.559 siswa
    """)

# ── Tabs ──────────────────────────────────────────────────────────────────────
tab1, tab2 = st.tabs(["👤  Input Satu Siswa", "📁  Upload File Excel"])

# ═══════════════════════ TAB 1: SINGLE STUDENT ═══════════════════════════════
with tab1:
    st.markdown('<div class="glass-card">', unsafe_allow_html=True)
    st.markdown('<div class="section-title">✏️ Masukkan Data Siswa</div>', unsafe_allow_html=True)

    nama_siswa = st.text_input("Nama / ID Siswa", placeholder="Contoh: Ahmad Fauzi / S-001", key="nama")

    col1, col2, col3 = st.columns(3)
    with col1:
        num_alj = st.number_input("🔢 Numerasi Aljabar", 0.0, 100.0, 65.0, 0.1, key="alj")
        num_geo = st.number_input("📐 Numerasi Geometri", 0.0, 100.0, 65.0, 0.1, key="geo")
    with col2:
        num_bil = st.number_input("🔣 Numerasi Bilangan", 0.0, 100.0, 65.0, 0.1, key="bil")
        num_dat = st.number_input("📊 Data & Ketidakpastian", 0.0, 100.0, 65.0, 0.1, key="dat")
    with col3:
        num_l3  = st.number_input("🧠 Kemampuan Menalar", 0.0, 100.0, 65.0, 0.1, key="l3")
        lit     = st.number_input("📚 Literasi Matematika", 0.0, 100.0, 65.0, 0.1, key="lit")

    st.markdown('</div>', unsafe_allow_html=True)

    if st.button("🔍  Analisis Kesiapan Olimpiade", use_container_width=True, key="btn_single"):
        scores = {"NUM_ALJ": num_alj, "NUM_GEO": num_geo, "NUM_BIL": num_bil,
                  "NUM_DAT": num_dat, "NUM_L3": num_l3, "LIT": lit}
        result = predict_single(scores)
        label  = result["label"]
        label_text = result["label_text"]
        proba  = result["proba"]

        st.markdown("---")

        # ── Result card ──
        css_cls = {2: "status-siap", 1: "status-potensial", 0: "status-tidak"}[label]
        emoji   = {2: "🥇", 1: "⭐", 0: "📈"}[label]
        st.markdown(f"""
        <div class="glass-card" style="text-align:center; padding:40px;">
          <p style="color:rgba(226,232,240,0.6); font-size:0.9rem; margin-bottom:12px;">
            Hasil Analisis untuk <strong style="color:#a78bfa">{nama_siswa or 'Siswa'}</strong>
          </p>
          <span class="{css_cls}">{emoji} {label_text}</span>
          <p style="color:rgba(226,232,240,0.5); font-size:0.85rem; margin-top:16px;">
            Confidence: {proba[label]*100:.1f}%
          </p>
        </div>
        """, unsafe_allow_html=True)

        # ── Charts row ──
        c1, c2 = st.columns([3, 2])
        with c1:
            st.markdown('<div class="glass-card">', unsafe_allow_html=True)
            st.markdown('<div class="section-title">📊 Profil Kemampuan Radar</div>', unsafe_allow_html=True)
            st.plotly_chart(make_radar_chart(scores), use_container_width=True, config={"displayModeBar": False})
            st.markdown('</div>', unsafe_allow_html=True)

        with c2:
            st.markdown('<div class="glass-card">', unsafe_allow_html=True)
            st.markdown('<div class="section-title">🎯 Confidence Score</div>', unsafe_allow_html=True)
            st.plotly_chart(make_gauge(proba[label], label), use_container_width=True, config={"displayModeBar": False})

            # Prob breakdown
            st.markdown("**Distribusi Probabilitas:**")
            for lbl_i, lbl_txt in LABEL_MAP.items():
                pct = proba[lbl_i] * 100
                bar_clr = {0:"#ef4444", 1:"#f59e0b", 2:"#10b981"}[lbl_i]
                st.markdown(f"""
                <div style="margin:6px 0;">
                  <div style="display:flex; justify-content:space-between; margin-bottom:3px;">
                    <span style="font-size:0.8rem; color:#cbd5e1">{lbl_txt}</span>
                    <span style="font-size:0.8rem; color:{bar_clr}; font-weight:600">{pct:.1f}%</span>
                  </div>
                  <div style="background:rgba(255,255,255,0.08); border-radius:4px; height:6px;">
                    <div style="background:{bar_clr}; width:{pct}%; height:100%; border-radius:4px;"></div>
                  </div>
                </div>""", unsafe_allow_html=True)
            st.markdown('</div>', unsafe_allow_html=True)

        # ── Review / Saran / Rekomendasi ──
        review  = generate_review(scores, label)
        saran   = generate_saran(scores, label)
        rekomen = generate_rekomendasi(scores, label)

        st.markdown(f"""
        <div class="glass-card">
          <div class="section-title">📋 Analisis Mendalam</div>
          <div class="rec-box rec-review">
            <div class="rec-label" style="color:#60a5fa">📝 Review Performa</div>
            <p>{review}</p>
          </div>
          <div class="rec-box rec-rekom">
            <div class="rec-label" style="color:#34d399">🎯 Rekomendasi</div>
            <p style="white-space:pre-line">{rekomen}</p>
          </div>
          <div class="rec-box rec-saran">
            <div class="rec-label" style="color:#a78bfa">💡 Saran Tindak Lanjut</div>
            <p>{saran}</p>
          </div>
        </div>
        """, unsafe_allow_html=True)

        # ── Score bar chart ──
        st.markdown('<div class="glass-card">', unsafe_allow_html=True)
        st.markdown('<div class="section-title">📈 Skor per Bidang</div>', unsafe_allow_html=True)
        labels_nice = ["Aljabar", "Geometri", "Bilangan", "Data & KT", "Menalar", "Literasi"]
        values_list = [scores[f] for f in FEATURES]
        bar_colors  = ["#10b981" if v >= 75 else "#f59e0b" if v >= 55 else "#ef4444" for v in values_list]
        fig_bar = go.Figure(go.Bar(
            x=labels_nice, y=values_list,
            marker_color=bar_colors,
            text=[f"{v:.1f}" for v in values_list], textposition='outside',
            textfont=dict(color='#e2e8f0', size=12),
        ))
        fig_bar.add_hline(y=70, line_dash="dot", line_color="rgba(245,158,11,0.7)",
                          annotation_text="Target Olimpiade (70)", annotation_font_color="#f59e0b")
        fig_bar.update_layout(
            paper_bgcolor='rgba(0,0,0,0)', plot_bgcolor='rgba(0,0,0,0)',
            xaxis=dict(tickfont=dict(color='#e2e8f0'), gridcolor='rgba(255,255,255,0.05)'),
            yaxis=dict(range=[0, 115], tickfont=dict(color='#e2e8f0'), gridcolor='rgba(255,255,255,0.05)'),
            height=320, margin=dict(l=0, r=0, t=20, b=0),
        )
        st.plotly_chart(fig_bar, use_container_width=True, config={"displayModeBar": False})
        st.markdown('</div>', unsafe_allow_html=True)


# ═══════════════════════ TAB 2: BATCH UPLOAD ═════════════════════════════════
with tab2:
    st.markdown('<div class="glass-card">', unsafe_allow_html=True)
    st.markdown('<div class="section-title">📁 Upload File Excel Siswa</div>', unsafe_allow_html=True)
    st.markdown("""
    Upload file **Excel (.xlsx)** yang berisi data skor siswa. Kolom yang diperlukan:

    | NUM_ALJ | NUM_GEO | NUM_BIL | NUM_DAT | NUM_L3 | LIT |
    |---------|---------|---------|---------|--------|-----|
    | Aljabar | Geometri | Bilangan | Data & KT | Menalar | Literasi |

    Kolom opsional: **Nama** atau **Nama/ID Siswa**
    """)
    st.markdown('</div>', unsafe_allow_html=True)

    uploaded = st.file_uploader("Pilih file Excel", type=["xlsx", "xls"], key="upload_batch")

    if uploaded:
        try:
            df_up = pd.read_excel(uploaded)
            # Normalize columns
            df_up.columns = [c.strip().upper().replace(" ", "_") for c in df_up.columns]

            # Check required columns
            missing_cols = [f for f in FEATURES if f not in df_up.columns]
            if missing_cols:
                st.error(f"❌ Kolom tidak ditemukan: {', '.join(missing_cols)}")
                st.info("Pastikan file memiliki kolom: NUM_ALJ, NUM_GEO, NUM_BIL, NUM_DAT, NUM_L3, LIT")
                st.stop()

            st.success(f"✅ File berhasil dimuat — {len(df_up)} baris data")

            # Optional name column
            name_col = None
            for possible in ["NAMA", "NAMA/ID_SISWA", "NAMA_SISWA", "NAME", "ID", "SISWA", "ID_SISWA"]:
                if possible in df_up.columns:
                    name_col = possible
                    break

            # Fill NA
            df_up[FEATURES] = df_up[FEATURES].fillna(df_up[FEATURES].mean())
            df_up[FEATURES] = df_up[FEATURES].clip(0, 100)

            # Preview
            st.markdown("**Preview Data (5 baris pertama):**")
            preview_cols = ([name_col] if name_col else []) + FEATURES
            st.dataframe(df_up[preview_cols].head(), use_container_width=True)

            if st.button("🚀  Analisis Semua Siswa", use_container_width=True, key="btn_batch"):
                with st.spinner("Menganalisis data..."):
                    X_arr = df_up[FEATURES].values
                    X_scaled = scaler.transform(X_arr)
                    predictions = model.predict(X_scaled)
                    probas = model.predict_proba(X_scaled)

                    results_list = []
                    for i, (_, row) in enumerate(df_up.iterrows()):
                        scores = {f: row[f] for f in FEATURES}
                        lbl = int(predictions[i])
                        proba_row = probas[i]
                        rec = generate_rekomendasi(scores, lbl)
                        saran = generate_saran(scores, lbl)
                        rev = generate_review(scores, lbl)
                        results_list.append({
                            "No": i + 1,
                            "Nama/ID Siswa": row[name_col] if name_col else f"Siswa-{i+1}",
                            "NUM_ALJ": round(row["NUM_ALJ"], 2),
                            "NUM_GEO": round(row["NUM_GEO"], 2),
                            "NUM_BIL": round(row["NUM_BIL"], 2),
                            "NUM_DAT": round(row["NUM_DAT"], 2),
                            "NUM_L3":  round(row["NUM_L3"], 2),
                            "LIT":     round(row["LIT"], 2),
                            "Rata-Rata": round(np.mean([row[f] for f in FEATURES]), 2),
                            "Status Kesiapan": LABEL_MAP[lbl],
                            "Confidence (%)": round(proba_row[lbl] * 100, 1),
                            "Review": rev,
                            "Rekomendasi": rec,
                            "Saran": saran,
                        })

                    df_result = pd.DataFrame(results_list)

                # ── Summary metrics ──
                from collections import Counter
                ctr = Counter(df_result["Status Kesiapan"])
                total = len(df_result)

                m1, m2, m3, m4 = st.columns(4)
                with m1:
                    st.metric("Total Siswa", total)
                with m2:
                    n_siap = ctr.get("Siap Olimpiade", 0)
                    st.metric("🟢 Siap Olimpiade", n_siap, f"{n_siap/total*100:.1f}%")
                with m3:
                    n_pot = ctr.get("Potensial", 0)
                    st.metric("🟡 Potensial", n_pot, f"{n_pot/total*100:.1f}%")
                with m4:
                    n_tidak = ctr.get("Tidak Siap", 0)
                    st.metric("🔴 Tidak Siap", n_tidak, f"{n_tidak/total*100:.1f}%")

                # ── Pie chart ──
                st.markdown('<div class="glass-card">', unsafe_allow_html=True)
                cc1, cc2 = st.columns(2)
                with cc1:
                    fig_pie = go.Figure(go.Pie(
                        labels=list(ctr.keys()), values=list(ctr.values()),
                        marker_colors=["#10b981" if k == "Siap Olimpiade" else "#f59e0b" if k == "Potensial" else "#ef4444" for k in ctr.keys()],
                        hole=0.5, textfont=dict(color='white', size=12),
                    ))
                    fig_pie.update_layout(
                        paper_bgcolor='rgba(0,0,0,0)', plot_bgcolor='rgba(0,0,0,0)',
                        legend=dict(font=dict(color='#e2e8f0'), bgcolor='rgba(0,0,0,0)'),
                        height=280, margin=dict(l=0, r=0, t=0, b=0),
                        title=dict(text="Distribusi Status", font=dict(color='#a78bfa', size=14)),
                    )
                    st.plotly_chart(fig_pie, use_container_width=True, config={"displayModeBar": False})
                with cc2:
                    avg_per_feat = {f: df_result[f].mean() for f in ["NUM_ALJ","NUM_GEO","NUM_BIL","NUM_DAT","NUM_L3","LIT"]}
                    feat_nice = ["Aljabar","Geometri","Bilangan","Data & KT","Menalar","Literasi"]
                    feat_vals = list(avg_per_feat.values())
                    fig_feat = go.Figure(go.Bar(
                        x=feat_nice, y=[round(v,1) for v in feat_vals],
                        marker_color=["#10b981" if v>=70 else "#f59e0b" if v>=55 else "#ef4444" for v in feat_vals],
                        text=[f"{v:.1f}" for v in feat_vals], textposition='outside',
                        textfont=dict(color='#e2e8f0'),
                    ))
                    fig_feat.add_hline(y=70, line_dash="dot", line_color="rgba(245,158,11,0.6)")
                    fig_feat.update_layout(
                        paper_bgcolor='rgba(0,0,0,0)', plot_bgcolor='rgba(0,0,0,0)',
                        xaxis=dict(tickfont=dict(color='#e2e8f0'), gridcolor='rgba(255,255,255,0.05)'),
                        yaxis=dict(range=[0,115], tickfont=dict(color='#e2e8f0'), gridcolor='rgba(255,255,255,0.05)'),
                        height=280, margin=dict(l=0, r=0, t=0, b=0),
                        title=dict(text="Rata-Rata Skor per Bidang", font=dict(color='#a78bfa', size=14)),
                    )
                    st.plotly_chart(fig_feat, use_container_width=True, config={"displayModeBar": False})
                st.markdown('</div>', unsafe_allow_html=True)

                # ── Table ──
                st.markdown("**Tabel Hasil Lengkap:**")
                display_cols = ["No","Nama/ID Siswa","NUM_ALJ","NUM_GEO","NUM_BIL","NUM_DAT","NUM_L3","LIT","Rata-Rata","Status Kesiapan","Confidence (%)"]
                st.dataframe(df_result[display_cols], use_container_width=True, height=400)

                # ── Download ──
                st.markdown("---")
                st.markdown("### 📥 Unduh Hasil")
                xlsx_bytes = export_to_excel(df_result)
                filename = f"Hasil_Seleksi_Olimpiade_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
                st.download_button(
                    label="⬇️  Download Laporan Excel (Lengkap & Berformat)",
                    data=xlsx_bytes,
                    file_name=filename,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )

        except Exception as e:
            st.error(f"❌ Terjadi kesalahan saat memproses file: {e}")
            st.info("Pastikan format file Excel benar dan kolom sesuai template.")

# ── Footer ────────────────────────────────────────────────────────────────────
st.markdown("""
<div style="text-align:center; padding:40px 0 20px; color:rgba(226,232,240,0.3); font-size:0.8rem;">
  OlimpiAI · Sistem Seleksi Olimpiade Matematika · Pendidikan Matematika · 2024<br>
  Powered by Random Forest · Scikit-learn · Streamlit
</div>
""", unsafe_allow_html=True)
