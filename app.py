import streamlit as st
import pandas as pd
import os
import base64
from io import StringIO

# ─── Page Config ────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="متوسطة الشهيد بوضريسة محمد الأمين",
    page_icon="🏫",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ─── Constants ───────────────────────────────────────────────────────────────
DATA_DIR = os.path.join(os.path.dirname(__file__), "data")

SUBJECTS = [
    "اللغة العربية",
    "اللغة اﻷمازيغية",
    "اللغة الفرنسية",
    "اللغة الإنجليزية",
    "التربية الإسلامية",
    "التربية المدنية",
    "التاريخ والجغرافيا",
    "الرياضيات",
    "ع الطبيعة و الحياة",
    "ع الفيزيائية والتكنولوجيا",
    "المعلوماتية",
    "التربية التشكيلية",
    "التربية الموسيقية",
    "ت البدنية و الرياضية",
]

TRIMESTER_COL_NAMES = {
    s: [f"{s} ف 1", f"{s} ف 2", f"{s} ف 3"] for s in SUBJECTS
}

AVERAGE_COLS = ["معدل الفصل 1", "معدل الفصل 2", "معدل الفصل 3"]

SUBJECT_AR = {
    "اللغة العربية": "اللغة العربية",
    "اللغة اﻷمازيغية": "اللغة الأمازيغية",
    "اللغة الفرنسية": "اللغة الفرنسية",
    "اللغة الإنجليزية": "اللغة الإنجليزية",
    "التربية الإسلامية": "التربية الإسلامية",
    "التربية المدنية": "التربية المدنية",
    "التاريخ والجغرافيا": "التاريخ والجغرافيا",
    "الرياضيات": "الرياضيات",
    "ع الطبيعة و الحياة": "علوم الطبيعة والحياة",
    "ع الفيزيائية والتكنولوجيا": "العلوم الفيزيائية والتكنولوجيا",
    "المعلوماتية": "المعلوماتية",
    "التربية التشكيلية": "التربية التشكيلية",
    "التربية الموسيقية": "التربية الموسيقية",
    "ت البدنية و الرياضية": "التربية البدنية والرياضية",
}

# ─── Global CSS ──────────────────────────────────────────────────────────────
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Tajawal:wght@300;400;500;700;800&display=swap');

html, body, [class*="css"] {
    font-family: 'Tajawal', sans-serif !important;
    direction: rtl;
}

/* Hide Streamlit branding */
#MainMenu {visibility: hidden;}
footer {visibility: hidden;}
header {visibility: hidden;}

/* Sidebar */
[data-testid="stSidebar"] {
    background: linear-gradient(180deg, #0d2137 0%, #1a3a5c 100%);
    border-left: 3px solid #2ecc71;
}
[data-testid="stSidebar"] * {
    color: #ecf0f1 !important;
    font-family: 'Tajawal', sans-serif !important;
    direction: rtl;
}
[data-testid="stSidebar"] .stSelectbox label,
[data-testid="stSidebar"] .stTextInput label,
[data-testid="stSidebar"] .stRadio label,
[data-testid="stSidebar"] h2, h3 {
    color: #2ecc71 !important;
    font-weight: 700 !important;
}
[data-testid="stSidebar"] .stSelectbox > div > div {
    background: rgba(255,255,255,0.1);
    border: 1px solid rgba(46,204,113,0.4);
    color: white !important;
    border-radius: 8px;
}
[data-testid="stSidebar"] .stTextInput > div > div > input {
    background: rgba(255,255,255,0.1);
    border: 1px solid rgba(46,204,113,0.4);
    color: white !important;
    border-radius: 8px;
    direction: rtl;
}

/* Main area */
.main .block-container {
    padding-top: 1rem;
    padding-bottom: 2rem;
    max-width: 100%;
}

/* Metrics */
[data-testid="stMetric"] {
    background: white;
    border-radius: 12px;
    padding: 1rem;
    box-shadow: 0 2px 8px rgba(0,0,0,0.08);
    border-right: 4px solid #1a3a5c;
    text-align: center;
}
[data-testid="stMetricLabel"] { color: #555 !important; font-size: 0.85rem !important; }
[data-testid="stMetricValue"] { color: #1a3a5c !important; font-weight: 800 !important; }

/* Buttons */
.stButton > button {
    font-family: 'Tajawal', sans-serif !important;
    background: linear-gradient(135deg, #1a3a5c, #2ecc71);
    color: white !important;
    border: none;
    border-radius: 8px;
    padding: 0.5rem 1.5rem;
    font-weight: 600;
    font-size: 0.95rem;
    cursor: pointer;
    transition: all 0.2s;
    width: 100%;
}
.stButton > button:hover {
    transform: translateY(-1px);
    box-shadow: 0 4px 15px rgba(26,58,92,0.3);
}

/* Scrollbar */
::-webkit-scrollbar { width: 6px; height: 6px; }
::-webkit-scrollbar-track { background: #f1f5f9; }
::-webkit-scrollbar-thumb { background: #1a3a5c; border-radius: 3px; }
</style>
""", unsafe_allow_html=True)


# ─── Data Loading ─────────────────────────────────────────────────────────────
@st.cache_data
def load_all_data():
    all_data = {}
    for fname in sorted(os.listdir(DATA_DIR)):
        if not fname.endswith(".xlsx"):
            continue
        fpath = os.path.join(DATA_DIR, fname)
        xl = pd.ExcelFile(fpath)
        for sheet in xl.sheet_names:
            df = pd.read_excel(fpath, sheet_name=sheet, header=0)
            df.columns = [str(c).strip() for c in df.columns]
            # Drop fully empty rows
            df = df.dropna(how="all")
            # Ensure numeric marks
            mark_cols = [c for c in df.columns if " ف " in c or c.startswith("معدل")]
            for col in mark_cols:
                df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)
            all_data[sheet] = df
    return all_data


def get_grade(avg):
    if avg >= 18:   return ("ممتاز", "#27ae60")
    if avg >= 15:   return ("جيد جداً", "#2980b9")
    if avg >= 12:   return ("جيد", "#8e44ad")
    if avg >= 10:   return ("مقبول", "#e67e22")
    return ("ضعيف", "#e74c3c")


def mark_color(val):
    if val == 0:    return "#bdc3c7"
    if val >= 16:   return "#27ae60"
    if val >= 12:   return "#2980b9"
    if val >= 10:   return "#e67e22"
    return "#e74c3c"


# ─── Components ───────────────────────────────────────────────────────────────
def render_header():
    st.markdown("""
    <div style="
        background: linear-gradient(135deg, #0d2137 0%, #1a3a5c 50%, #0d6e3d 100%);
        border-radius: 16px;
        padding: 2rem 2.5rem;
        margin-bottom: 1.5rem;
        box-shadow: 0 8px 32px rgba(13,33,55,0.3);
        display: flex;
        align-items: center;
        justify-content: space-between;
        direction: rtl;
    ">
        <div style="display:flex; align-items:center; gap:1.2rem;">
            <div style="font-size:3.5rem; filter: drop-shadow(0 2px 4px rgba(0,0,0,0.3));">🏫</div>
            <div>
                <div style="color:#2ecc71; font-size:0.85rem; font-weight:600; letter-spacing:1px; margin-bottom:0.3rem;">
                    الجمهورية الجزائرية الديمقراطية الشعبية
                </div>
                <div style="color:white; font-size:1.7rem; font-weight:800; line-height:1.2; text-shadow: 0 2px 4px rgba(0,0,0,0.2);">
                    متوسطة الشهيد بوضريسة محمد الأمين
                </div>
                <div style="color:#a8d8ea; font-size:0.95rem; margin-top:0.4rem; font-weight:500;">
                    منصة عرض نتائج الامتحانات — السنة الدراسية 2025 / 2026
                </div>
            </div>
        </div>
        <div style="text-align:center; background:rgba(255,255,255,0.08); border-radius:12px; padding:1rem 1.5rem; border:1px solid rgba(46,204,113,0.3);">
            <div style="color:#2ecc71; font-size:2rem;">📊</div>
            <div style="color:white; font-size:0.8rem; font-weight:600; margin-top:0.3rem;">لوحة النتائج</div>
        </div>
    </div>
    """, unsafe_allow_html=True)


def render_stats(df, class_name):
    total = len(df)
    males = (df["الجنس"] == "ذكر").sum()
    females = (df["الجنس"] == "أنثى").sum()
    repeaters = (df["الإعادة"] == "نعم").sum()

    avg_col_present = [c for c in AVERAGE_COLS if c in df.columns]
    if avg_col_present:
        overall_avg = df[avg_col_present].replace(0, float("nan")).mean(axis=1).mean()
    else:
        overall_avg = 0

    passed = 0
    if avg_col_present:
        row_avgs = df[avg_col_present].replace(0, float("nan")).mean(axis=1)
        passed = (row_avgs >= 10).sum()

    col1, col2, col3, col4, col5, col6 = st.columns(6)
    with col1:
        st.metric("👥 إجمالي التلاميذ", total)
    with col2:
        st.metric("👦 ذكور", males)
    with col3:
        st.metric("👧 إناث", females)
    with col4:
        st.metric("🔄 المعيدون", repeaters)
    with col5:
        st.metric("✅ ناجحون (≥10)", passed)
    with col6:
        st.metric("📈 المعدل العام", f"{overall_avg:.2f}" if overall_avg else "—")


def build_table_html(df):
    display_cols = ["الرقم", "اللقب و الاسم", "الجنس", "الإعادة"] + AVERAGE_COLS
    display_cols = [c for c in display_cols if c in df.columns]
    table_df = df[display_cols].copy()

    rows_html = ""
    for i, (_, row) in enumerate(table_df.iterrows()):
        row_bg = "#f8fafc" if i % 2 == 0 else "#ffffff"
        avgs = [row.get(c, 0) for c in AVERAGE_COLS if c in table_df.columns]
        avgs_clean = [a for a in avgs if a > 0]
        overall = sum(avgs_clean) / len(avgs_clean) if avgs_clean else 0
        grade_label, grade_color = get_grade(overall)

        row_html = f"<tr style='background:{row_bg};'>"
        for col in display_cols:
            val = row.get(col, "")
            if col == "اللقب و الاسم":
                cell = f"<td style='font-weight:600; color:#1a3a5c; padding:10px 14px; text-align:right; border-bottom:1px solid #e2e8f0;'>{val}</td>"
            elif col in AVERAGE_COLS:
                v = float(val) if val else 0
                color = mark_color(v)
                cell = f"<td style='text-align:center; padding:10px 14px; border-bottom:1px solid #e2e8f0;'><span style='background:{color}; color:white; padding:3px 10px; border-radius:20px; font-weight:700; font-size:0.9rem;'>{v:.2f}</span></td>"
            elif col == "الإعادة":
                color = "#e74c3c" if str(val) == "نعم" else "#27ae60"
                cell = f"<td style='text-align:center; padding:10px 14px; border-bottom:1px solid #e2e8f0; color:{color}; font-weight:700;'>{val}</td>"
            elif col == "الجنس":
                icon = "👦" if str(val) == "ذكر" else "👧"
                cell = f"<td style='text-align:center; padding:10px 14px; border-bottom:1px solid #e2e8f0;'>{icon} {val}</td>"
            else:
                cell = f"<td style='text-align:center; padding:10px 14px; border-bottom:1px solid #e2e8f0; color:#555;'>{val}</td>"
        row_html += cell
        # Append grade badge
        row_html += f"<td style='text-align:center; padding:10px 14px; border-bottom:1px solid #e2e8f0;'><span style='background:{grade_color}; color:white; padding:3px 10px; border-radius:20px; font-size:0.85rem; font-weight:600;'>{grade_label}</span></td>"
        row_html += "</tr>"
        rows_html += row_html

    avg_headers = "".join([f"<th>{c}</th>" for c in AVERAGE_COLS if c in table_df.columns])
    headers = "".join([
        f"<th style='padding:12px 14px; text-align:{'right' if c == 'اللقب و الاسم' else 'center'}; white-space:nowrap;'>{c}</th>"
        for c in display_cols
    ]) + "<th style='padding:12px 14px; text-align:center;'>التقدير</th>"

    html = f"""
    <div style="overflow-x:auto; border-radius:12px; box-shadow:0 4px 20px rgba(0,0,0,0.08); margin-top:1rem;">
    <table dir="rtl" style="
        width:100%; border-collapse:collapse;
        font-family:'Tajawal',sans-serif;
        font-size:0.92rem;
        background:white;
    ">
        <thead>
            <tr style="background:linear-gradient(135deg,#0d2137,#1a3a5c); color:white;">
                {headers}
            </tr>
        </thead>
        <tbody>{rows_html}</tbody>
    </table>
    </div>
    """
    return html


def render_report_card(student_row, class_name):
    name = student_row.get("اللقب و الاسم", "—")
    dob = student_row.get("تاريخ الميلاد", "—")
    gender = student_row.get("الجنس", "—")
    repeat = student_row.get("الإعادة", "—")

    avgs = [student_row.get(c, 0) for c in AVERAGE_COLS]
    avgs_clean = [a for a in avgs if a > 0]
    overall = sum(avgs_clean) / len(avgs_clean) if avgs_clean else 0
    grade_label, grade_color = get_grade(overall)

    subject_rows = ""
    for subj in SUBJECTS:
        cols = TRIMESTER_COL_NAMES[subj]
        t1 = student_row.get(cols[0], 0)
        t2 = student_row.get(cols[1], 0)
        t3 = student_row.get(cols[2], 0)

        def badge(v):
            c = mark_color(v)
            if v == 0:
                return f"<span style='color:#aaa; font-size:0.85rem;'>—</span>"
            return f"<span style='background:{c};color:white;padding:2px 10px;border-radius:12px;font-weight:700;font-size:0.9rem;'>{v:.2f}</span>"

        subject_rows += f"""
        <tr style="border-bottom:1px solid #e2e8f0;">
            <td style="padding:9px 16px; font-weight:600; color:#1a3a5c; text-align:right;">{SUBJECT_AR.get(subj, subj)}</td>
            <td style="padding:9px 16px; text-align:center;">{badge(t1)}</td>
            <td style="padding:9px 16px; text-align:center;">{badge(t2)}</td>
            <td style="padding:9px 16px; text-align:center;">{badge(t3)}</td>
        </tr>
        """

    avg_badges = ""
    labels = ["ف 1", "ف 2", "ف 3"]
    for i, av in enumerate(avgs):
        c = mark_color(av)
        av_str = f"{av:.2f}" if av > 0 else "—"
        color = c if av > 0 else "#aaa"
        avg_badges += f"""
        <div style="text-align:center; background:white; border-radius:12px; padding:1rem; box-shadow:0 2px 8px rgba(0,0,0,0.08); border-top:4px solid {color};">
            <div style="font-size:1.8rem; font-weight:800; color:{color};">{av_str}</div>
            <div style="font-size:0.85rem; color:#666; margin-top:0.3rem;">معدل {labels[i]}</div>
        </div>
        """

    html = f"""
    <div dir="rtl" style="font-family:'Tajawal',sans-serif; max-width:900px; margin:0 auto;">

        <!-- Header -->
        <div style="background:linear-gradient(135deg,#0d2137,#1a3a5c); border-radius:16px 16px 0 0; padding:1.5rem 2rem; color:white; display:flex; justify-content:space-between; align-items:center;">
            <div>
                <div style="font-size:0.8rem; color:#2ecc71; font-weight:600; margin-bottom:0.3rem;">كشف النقاط الفردي</div>
                <div style="font-size:1.4rem; font-weight:800;">{name}</div>
                <div style="font-size:0.85rem; color:#a8d8ea; margin-top:0.3rem;">القسم: {class_name} &nbsp;|&nbsp; تاريخ الميلاد: {dob} &nbsp;|&nbsp; الجنس: {gender} &nbsp;|&nbsp; الإعادة: {repeat}</div>
            </div>
            <div style="background:rgba(255,255,255,0.1); border-radius:12px; padding:0.8rem 1.5rem; text-align:center; border:1px solid rgba(46,204,113,0.4);">
                <div style="font-size:2rem; font-weight:800; color:#2ecc71;">{overall:.2f}</div>
                <div style="font-size:0.8rem; color:#aaa;">المعدل الإجمالي</div>
                <div style="margin-top:0.3rem; background:{grade_color}; color:white; padding:2px 12px; border-radius:20px; font-size:0.85rem; font-weight:700; display:inline-block;">{grade_label}</div>
            </div>
        </div>

        <!-- Averages Row -->
        <div style="display:grid; grid-template-columns:1fr 1fr 1fr; gap:1rem; padding:1.2rem 2rem; background:#f8fafc; border-left:1px solid #e2e8f0; border-right:1px solid #e2e8f0;">
            {avg_badges}
        </div>

        <!-- Marks Table -->
        <div style="overflow-x:auto; border:1px solid #e2e8f0; border-top:none; border-radius:0 0 16px 16px;">
            <table style="width:100%; border-collapse:collapse; font-size:0.92rem;">
                <thead>
                    <tr style="background:#f1f5f9;">
                        <th style="padding:10px 16px; text-align:right; color:#1a3a5c; font-weight:700; border-bottom:2px solid #e2e8f0;">المادة</th>
                        <th style="padding:10px 16px; text-align:center; color:#1a3a5c; font-weight:700; border-bottom:2px solid #e2e8f0;">الفصل الأول</th>
                        <th style="padding:10px 16px; text-align:center; color:#1a3a5c; font-weight:700; border-bottom:2px solid #e2e8f0;">الفصل الثاني</th>
                        <th style="padding:10px 16px; text-align:center; color:#1a3a5c; font-weight:700; border-bottom:2px solid #e2e8f0;">الفصل الثالث</th>
                    </tr>
                </thead>
                <tbody>
                    {subject_rows}
                </tbody>
            </table>
        </div>

        <!-- Footer -->
        <div style="text-align:center; margin-top:1rem; color:#aaa; font-size:0.8rem; padding-bottom:1rem;">
            متوسطة الشهيد بوضريسة محمد الأمين — السنة الدراسية 2025 / 2026
        </div>
    </div>
    """
    return html


def generate_export_html(df, class_name, table_html):
    return f"""<!DOCTYPE html>
<html dir="rtl" lang="ar">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>نتائج {class_name} — متوسطة الشهيد بوضريسة محمد الأمين</title>
<link href="https://fonts.googleapis.com/css2?family=Tajawal:wght@400;600;700;800&display=swap" rel="stylesheet">
<style>
  body {{ font-family:'Tajawal',sans-serif; direction:rtl; margin:0; padding:20px; background:#f8fafc; color:#333; }}
  .header {{ background:linear-gradient(135deg,#0d2137,#1a3a5c); color:white; border-radius:12px; padding:1.5rem 2rem; margin-bottom:1.5rem; }}
  .header h1 {{ margin:0; font-size:1.6rem; }}
  .header p {{ margin:0.3rem 0 0; color:#a8d8ea; font-size:0.9rem; }}
  table {{ width:100%; border-collapse:collapse; background:white; border-radius:12px; overflow:hidden; box-shadow:0 2px 12px rgba(0,0,0,0.08); }}
  thead tr {{ background:linear-gradient(135deg,#0d2137,#1a3a5c); color:white; }}
  th {{ padding:12px 14px; font-weight:700; }}
  td {{ padding:10px 14px; border-bottom:1px solid #e2e8f0; }}
  tr:nth-child(even) {{ background:#f8fafc; }}
  @media print {{ body {{ padding:0; }} }}
</style>
</head>
<body>
<div class="header">
  <h1>متوسطة الشهيد بوضريسة محمد الأمين</h1>
  <p>نتائج القسم: {class_name} — السنة الدراسية 2025 / 2026</p>
</div>
{table_html}
<p style="text-align:center;color:#aaa;font-size:0.8rem;margin-top:2rem;">تم التصدير بواسطة منصة نتائج المتوسطة</p>
</body>
</html>"""


# ─── Main App ─────────────────────────────────────────────────────────────────
def main():
    all_data = load_all_data()
    class_list = sorted(all_data.keys(), key=lambda x: (x[0], x))

    render_header()

    # ─── Sidebar ──────────────────────────────────────────────────────────────
    with st.sidebar:
        st.markdown("## 🏫 لوحة التحكم")
        st.markdown("---")

        selected_class = st.selectbox(
            "📚 اختر القسم",
            class_list,
            format_func=lambda x: f"القسم: {x}",
        )

        st.markdown("---")
        st.markdown("### 🔍 بحث وتصفية")

        search_query = st.text_input("🔎 ابحث عن تلميذ", placeholder="أدخل اسم التلميذ...")

        gender_filter = st.radio(
            "⚥ الجنس",
            ["الكل", "ذكر", "أنثى"],
            horizontal=True,
        )

        repeat_filter = st.radio(
            "🔄 الإعادة",
            ["الكل", "نعم", "لا"],
            horizontal=True,
        )

        st.markdown("---")
        view_mode = st.radio(
            "📋 طريقة العرض",
            ["جدول النتائج", "كشف نقاط فردي"],
        )

        st.markdown("---")
        st.markdown("""
        <div style="font-size:0.75rem; color:rgba(255,255,255,0.5); text-align:center; padding-top:0.5rem;">
            السنة الدراسية 2025 / 2026<br>جميع الحقوق محفوظة
        </div>
        """, unsafe_allow_html=True)

    # ─── Data Filtering ───────────────────────────────────────────────────────
    df = all_data[selected_class].copy()

    if search_query:
        df = df[df["اللقب و الاسم"].astype(str).str.contains(search_query, na=False)]

    if gender_filter != "الكل":
        df = df[df["الجنس"] == gender_filter]

    if repeat_filter != "الكل":
        df = df[df["الإعادة"] == repeat_filter]

    # ─── Stats Bar ────────────────────────────────────────────────────────────
    render_stats(df, selected_class)
    st.markdown("---")

    if df.empty:
        st.warning("⚠️ لا توجد نتائج تطابق معايير البحث.")
        return

    # ─── View Mode ────────────────────────────────────────────────────────────
    if view_mode == "جدول النتائج":
        st.markdown(f"### 📋 نتائج القسم: {selected_class} ({len(df)} تلميذ)")

        table_html = build_table_html(df)
        st.markdown(table_html, unsafe_allow_html=True)

        # Export button
        st.markdown("---")
        col_exp1, col_exp2, col_exp3 = st.columns([1, 2, 1])
        with col_exp2:
            export_html = generate_export_html(df, selected_class, table_html)
            b64 = base64.b64encode(export_html.encode("utf-8")).decode()
            st.markdown(
                f'<a href="data:text/html;base64,{b64}" download="نتائج_{selected_class}.html">'
                f'<button style="width:100%;padding:0.7rem 1.5rem;background:linear-gradient(135deg,#1a3a5c,#2ecc71);'
                f'color:white;border:none;border-radius:8px;font-family:Tajawal,sans-serif;font-size:1rem;'
                f'font-weight:700;cursor:pointer;box-shadow:0 4px 12px rgba(0,0,0,0.2);">'
                f'⬇️ تصدير الجدول كملف HTML</button></a>',
                unsafe_allow_html=True,
            )

    else:  # Individual report card
        student_names = df["اللقب و الاسم"].tolist()
        if not student_names:
            st.warning("لا توجد نتائج.")
            return

        st.markdown("### 📄 كشف النقاط الفردي")
        selected_student = st.selectbox(
            "اختر تلميذاً",
            student_names,
            format_func=lambda x: f"👤 {x}",
        )

        student_row = df[df["اللقب و الاسم"] == selected_student].iloc[0]
        card_html = render_report_card(student_row, selected_class)
        st.markdown(card_html, unsafe_allow_html=True)

        # Export individual card
        st.markdown("---")
        col1, col2, col3 = st.columns([1, 2, 1])
        with col2:
            full_card_html = f"""<!DOCTYPE html>
<html dir="rtl" lang="ar">
<head>
<meta charset="UTF-8">
<link href="https://fonts.googleapis.com/css2?family=Tajawal:wght@400;600;700;800&display=swap" rel="stylesheet">
<style>body{{font-family:'Tajawal',sans-serif;margin:20px;background:#f8fafc;}}</style>
</head><body>{card_html}</body></html>"""
            b64 = base64.b64encode(full_card_html.encode("utf-8")).decode()
            safe_name = selected_student.replace(" ", "_")
            st.markdown(
                f'<a href="data:text/html;base64,{b64}" download="كشف_نقاط_{safe_name}.html">'
                f'<button style="width:100%;padding:0.7rem 1.5rem;background:linear-gradient(135deg,#1a3a5c,#2ecc71);'
                f'color:white;border:none;border-radius:8px;font-family:Tajawal,sans-serif;font-size:1rem;'
                f'font-weight:700;cursor:pointer;box-shadow:0 4px 12px rgba(0,0,0,0.2);">'
                f'⬇️ تصدير كشف النقاط كملف HTML</button></a>',
                unsafe_allow_html=True,
            )


if __name__ == "__main__":
    main()
