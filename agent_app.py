import os
import re
import io
import json
import uuid
import html
import time
import base64
import hashlib
import sqlite3
from datetime import datetime, timezone, timedelta
from pathlib import Path

import numpy as np
import pandas as pd
import streamlit as st
import plotly.express as px

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.font_manager import FontProperties

try:
    import google.generativeai as genai
    HAS_GENAI = True
except Exception:
    HAS_GENAI = False

try:
    from docx import Document
    from docx.shared import Pt, Inches, RGBColor
    from docx.oxml import OxmlElement, parse_xml
    from docx.oxml.ns import qn, nsdecls
    HAS_DOCX = True
except Exception:
    HAS_DOCX = False

try:
    from fpdf import FPDF
    HAS_FPDF = True
except Exception:
    HAS_FPDF = False

# ==============================================================================
# ---------- CẤU HÌNH TRANG & LOGO ĐỘI TUYỂN TÂY BAN NHA (2 NGÔI SAO) ----------
# ==============================================================================
st.set_page_config(
    page_title="La Roha Agent — La Roja Company",
    page_icon="🇪🇸",
    layout="wide",
    initial_sidebar_state="expanded"
)

SPAIN_LOGO_SVG = """
<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 220 240" width="220" height="240">
  <defs>
    <linearGradient id="spRed" x1="0" y1="0" x2="1" y2="1">
      <stop offset="0%" stop-color="#E11D48"/>
      <stop offset="55%" stop-color="#C8102E"/>
      <stop offset="100%" stop-color="#881337"/>
    </linearGradient>
    <linearGradient id="spGold" x1="0" y1="0" x2="0" y2="1">
      <stop offset="0%" stop-color="#FDE047"/>
      <stop offset="50%" stop-color="#FACC15"/>
      <stop offset="100%" stop-color="#CA8A04"/>
    </linearGradient>
    <linearGradient id="spBlue" x1="0" y1="0" x2="1" y2="1">
      <stop offset="0%" stop-color="#2563EB"/>
      <stop offset="100%" stop-color="#1E3A8A"/>
    </linearGradient>
  </defs>

  <!-- 2 NGÔI SAO VÀNG TRÊN ĐẦU -->
  <polygon points="82,6 86.2,15.5 96.5,16.5 88.7,23.4 91,33.5 82,28.1 73,33.5 75.3,23.4 67.5,16.5 77.8,15.5"
           fill="url(#spGold)" stroke="#92400E" stroke-width="1.3"/>
  <polygon points="138,6 142.2,15.5 152.5,16.5 144.7,23.4 147,33.5 138,28.1 129,33.5 131.3,23.4 123.5,16.5 133.8,15.5"
           fill="url(#spGold)" stroke="#92400E" stroke-width="1.3"/>

  <!-- VƯƠNG MIỆN HOÀNG GIA TÂY BAN NHA -->
  <path d="M74,66 L68,47 L88,56 L110,41 L132,56 L152,47 L146,66 Z"
        fill="url(#spGold)" stroke="#92400E" stroke-width="2" stroke-linejoin="round"/>
  <circle cx="68" cy="45" r="3.5" fill="#FDE047" stroke="#92400E" stroke-width="1.2"/>
  <circle cx="110" cy="39" r="4" fill="#FDE047" stroke="#92400E" stroke-width="1.2"/>
  <circle cx="152" cy="45" r="3.5" fill="#FDE047" stroke="#92400E" stroke-width="1.2"/>
  <rect x="73" y="65" width="74" height="8" rx="3" fill="url(#spRed)" stroke="#92400E" stroke-width="1.5"/>
  <circle cx="92" cy="69" r="2" fill="#FDE047"/>
  <circle cx="110" cy="69" r="2.3" fill="#FDE047"/>
  <circle cx="128" cy="69" r="2" fill="#FDE047"/>

  <!-- HAI CỘT TRỤ HERCULES HAI BÊN -->
  <rect x="33" y="92" width="12" height="92" rx="3" fill="#F8FAFC" stroke="#92400E" stroke-width="1.8"/>
  <rect x="29" y="87" width="20" height="6" rx="2" fill="url(#spGold)" stroke="#92400E" stroke-width="1.4"/>
  <rect x="29" y="182" width="20" height="7" rx="2" fill="url(#spGold)" stroke="#92400E" stroke-width="1.4"/>
  <path d="M25,118 Q39,112 52,124 L52,134 Q39,122 25,128 Z" fill="url(#spRed)" stroke="#92400E" stroke-width="1.1"/>
  <path d="M25,148 Q39,142 52,154 L52,164 Q39,152 25,158 Z" fill="url(#spRed)" stroke="#92400E" stroke-width="1.1"/>

  <rect x="175" y="92" width="12" height="92" rx="3" fill="#F8FAFC" stroke="#92400E" stroke-width="1.8"/>
  <rect x="171" y="87" width="20" height="6" rx="2" fill="url(#spGold)" stroke="#92400E" stroke-width="1.4"/>
  <rect x="171" y="182" width="20" height="7" rx="2" fill="url(#spGold)" stroke="#92400E" stroke-width="1.4"/>
  <path d="M195,118 Q181,112 168,124 L168,134 Q181,122 195,128 Z" fill="url(#spRed)" stroke="#92400E" stroke-width="1.1"/>
  <path d="M195,148 Q181,142 168,154 L168,164 Q181,152 195,158 Z" fill="url(#spRed)" stroke="#92400E" stroke-width="1.1"/>

  <!-- KHIÊN CHÍNH LA ROJA -->
  <path d="M56,77 L164,77 L164,148 C164,186 138,211 110,223 C82,211 56,186 56,148 Z"
        fill="url(#spGold)" stroke="#78350F" stroke-width="3.5"/>

  <!-- NỬA TRÊN TRÁI (ĐỎ) -->
  <path d="M61,82 L110,82 L110,142 L61,142 Z" fill="url(#spRed)"/>
  <!-- THÁP LÂU ĐÀI CASTILE VÀNG -->
  <rect x="76" y="102" width="20" height="26" fill="url(#spGold)" stroke="#78350F" stroke-width="1.2"/>
  <rect x="74" y="96" width="5" height="7" fill="url(#spGold)"/>
  <rect x="83.5" y="96" width="5" height="7" fill="url(#spGold)"/>
  <rect x="93" y="96" width="5" height="7" fill="url(#spGold)"/>
  <rect x="83" y="116" width="6" height="12" rx="3" fill="#1E3A8A"/>

  <!-- NỬA TRÊN PHẢI (TRẮNG BẠC + SƯ TỬ ĐỎ) -->
  <path d="M110,82 L159,82 L159,142 L110,142 Z" fill="#FFFBEB"/>
  <circle cx="135" cy="112" r="14" fill="url(#spRed)" opacity="0.9"/>
  <circle cx="135" cy="112" r="7" fill="url(#spGold)"/>

  <!-- NỬA DƯỚI (SỌC ĐỎ VÀNG ARAGON & NAVARRA) -->
  <path d="M61,142 L159,142 L159,148 C159,182 135,205 110,217 C85,205 61,182 61,148 Z" fill="url(#spGold)"/>
  <rect x="73" y="142" width="9" height="53" fill="url(#spRed)"/>
  <rect x="92" y="142" width="9" height="66" fill="url(#spRed)"/>
  <rect x="119" y="142" width="9" height="66" fill="url(#spRed)"/>
  <rect x="138" y="142" width="9" height="53" fill="url(#spRed)"/>

  <!-- KHUNG CHIA CHỮ THẬP KHIÊN -->
  <line x1="110" y1="82" x2="110" y2="217" stroke="#78350F" stroke-width="2.2"/>
  <line x1="61" y1="142" x2="159" y2="142" stroke="#78350F" stroke-width="2.2"/>

  <!-- HUY HIỆU TRUNG TÂM BOURBON -->
  <ellipse cx="110" cy="142" rx="16" ry="20" fill="url(#spBlue)" stroke="url(#spRed)" stroke-width="3"/>
  <circle cx="105" cy="136" r="3" fill="#FDE047"/>
  <circle cx="115" cy="136" r="3" fill="#FDE047"/>
  <circle cx="110" cy="149" r="3.2" fill="#FDE047"/>

  <!-- DẢI RUY BĂNG DƯỚI -->
  <path d="M68,214 Q110,232 152,214 L147,225 Q110,240 73,225 Z"
        fill="url(#spRed)" stroke="#FACC15" stroke-width="1.5"/>
</svg>
""".strip()

SPAIN_LOGO_B64 = base64.b64encode(SPAIN_LOGO_SVG.encode("utf-8")).decode("utf-8")
SPAIN_LOGO_URI = f"data:image/svg+xml;base64,{SPAIN_LOGO_B64}"


# ==============================================================================
# ---------- THỜI GIAN CHUẨN VIỆT NAM & BẢNG MÀU ĐỘNG --------------------------
# ==============================================================================
def get_vn_now() -> datetime:
    return datetime.now(timezone(timedelta(hours=7)))


def compute_theme_palette(hex_color: str) -> dict:
    clean = str(hex_color or "#C8102E").strip().lstrip("#")
    if len(clean) != 6:
        clean = "C8102E"
    try:
        r = int(clean[0:2], 16)
        g = int(clean[2:4], 16)
        b = int(clean[4:6], 16)
    except Exception:
        r, g, b = 200, 16, 46

    dr, dg, db = max(0, int(r * 0.72)), max(0, int(g * 0.72)), max(0, int(b * 0.72))
    lr = min(255, int(r + (255 - r) * 0.88))
    lg = min(255, int(g + (255 - g) * 0.88))
    lb = min(255, int(b + (255 - b) * 0.88))

    return {
        "primary": f"#{r:02X}{g:02X}{b:02X}",
        "dark": f"#{dr:02X}{dg:02X}{db:02X}",
        "light": f"#{lr:02X}{lg:02X}{lb:02X}",
        "primary_rgb": (r, g, b),
        "dark_rgb": (dr, dg, db),
        "light_rgb": (lr, lg, lb),
    }


if "theme_primary_hex" not in st.session_state:
    st.session_state["theme_primary_hex"] = "#C8102E"

PALETTE = compute_theme_palette(st.session_state["theme_primary_hex"])


def inject_global_css():
    p = PALETTE
    st.markdown(
        f"""
        <style>
        /* Ẩn vòng xoay mặc định trên file_uploader để ưu tiên màn hình chờ CH Play */
        [data-testid="stFileUploader"] [data-testid="stSpinner"],
        [data-testid="stFileUploaderStatus"] {{
            display: none !important;
        }}

        /* Giữ nút Chat mới ở Sidebar luôn nổi bật màu đỏ */
        section[data-testid="stSidebar"] button[kind="primary"] {{
            background-color: #DC2626 !important;
            border-color: #B91C1C !important;
            color: #FFFFFF !important;
            font-weight: 700 !important;
        }}
        section[data-testid="stSidebar"] button[kind="primary"]:hover {{
            background-color: #B91C1C !important;
            border-color: #991B1B !important;
        }}

        /* Header thương hiệu La Roha Agent */
        .laroha-header-wrap {{
            display: flex;
            align-items: center;
            gap: 14px;
            padding: 6px 0 4px 0;
        }}
        .laroha-header-logo {{
            width: 58px;
            height: 64px;
            object-fit: contain;
            filter: drop-shadow(0 3px 6px rgba(0,0,0,0.16));
        }}
        .laroha-header-title {{
            font-size: 2.05rem;
            font-weight: 800;
            color: {p['dark']};
            line-height: 1.15;
            margin: 0;
        }}
        .laroha-header-sub {{
            font-size: 0.92rem;
            font-weight: 600;
            color: #475569;
            margin-top: 2px;
        }}

        /* Banner phân khu */
        .section-banner {{
            background: linear-gradient(90deg, {p['primary']} 0%, {p['dark']} 100%);
            color: #FFFFFF;
            padding: 10px 16px;
            border-radius: 10px;
            font-weight: 700;
            font-size: 1.02rem;
            margin-bottom: 12px;
            box-shadow: 0 2px 8px rgba(15, 23, 42, 0.08);
        }}

        /* KPI Cards */
        .pbi-kpi-card {{
            background: {p['light']};
            border-left: 5px solid {p['primary']};
            border-top: 1px solid #E2E8F0;
            border-right: 1px solid #E2E8F0;
            border-bottom: 1px solid #E2E8F0;
            border-radius: 10px;
            padding: 12px 14px;
            box-shadow: 0 2px 6px rgba(15, 23, 42, 0.04);
        }}
        .pbi-kpi-title {{
            font-size: 0.80rem;
            font-weight: 700;
            color: #475569;
            margin-bottom: 4px;
        }}
        .pbi-kpi-value {{
            font-size: 1.38rem;
            font-weight: 800;
            color: {p['dark']};
            line-height: 1.2;
        }}
        .pbi-kpi-sub {{
            font-size: 0.76rem;
            color: #64748B;
            margin-top: 4px;
        }}

        /* Issue Cards */
        .issue-card {{
            border-radius: 10px;
            padding: 12px 14px;
            margin-bottom: 10px;
            border: 1px solid #E2E8F0;
        }}
        .issue-critical {{
            background-color: #FEF2F2;
            border-left: 5px solid #DC2626;
        }}
        .issue-high {{
            background-color: #FFF7ED;
            border-left: 5px solid #EA580C;
        }}
        .issue-medium {{
            background-color: #FEFCE8;
            border-left: 5px solid #CA8A04;
        }}

        /* Màn hình chờ kiểu CH Play với Logo Tây Ban Nha trong khung tròn */
        .chplay-overlay {{
            position: fixed;
            inset: 0;
            background: rgba(255, 255, 255, 0.90);
            backdrop-filter: blur(6px);
            z-index: 999999;
            display: flex;
            flex-direction: column;
            align-items: center;
            justify-content: center;
        }}
        .chplay-loader-box {{
            position: relative;
            width: 146px;
            height: 146px;
            display: flex;
            align-items: center;
            justify-content: center;
        }}
        .chplay-circle-inner {{
            width: 104px;
            height: 104px;
            border-radius: 50%;
            background: #FFFFFF;
            box-shadow: 0 6px 22px rgba(15, 23, 42, 0.14);
            display: flex;
            align-items: center;
            justify-content: center;
            z-index: 2;
            overflow: hidden;
        }}
        .chplay-circle-inner img {{
            width: 74px;
            height: 82px;
            object-fit: contain;
        }}
        .chplay-ring-svg {{
            position: absolute;
            top: 0;
            left: 0;
            width: 146px;
            height: 146px;
            animation: chplaySpin 1.6s linear infinite;
            z-index: 3;
        }}
        .chplay-ring-track {{
            fill: none;
            stroke: #E2E8F0;
            stroke-width: 5.5;
        }}
        .chplay-ring-arc-green {{
            fill: none;
            stroke: #01875F;
            stroke-width: 6;
            stroke-linecap: round;
            stroke-dasharray: 290;
            stroke-dashoffset: 75;
            transform-origin: 73px 73px;
            animation: chplayDash 1.4s ease-in-out infinite;
        }}
        .chplay-ring-arc-cyan {{
            fill: none;
            stroke: #0EA5E9;
            stroke-width: 6;
            stroke-linecap: round;
            stroke-dasharray: 120 300;
            stroke-dashoffset: -140;
            transform-origin: 73px 73px;
            animation: chplayDash2 1.4s ease-in-out infinite;
        }}
        @keyframes chplaySpin {{
            0% {{ transform: rotate(0deg); }}
            100% {{ transform: rotate(360deg); }}
        }}
        @keyframes chplayDash {{
            0% {{ stroke-dasharray: 35, 380; stroke-dashoffset: 0; }}
            50% {{ stroke-dasharray: 240, 380; stroke-dashoffset: -95; }}
            100% {{ stroke-dasharray: 35, 380; stroke-dashoffset: -360; }}
        }}
        @keyframes chplayDash2 {{
            0% {{ stroke-dasharray: 20, 380; stroke-dashoffset: -180; }}
            50% {{ stroke-dasharray: 110, 380; stroke-dashoffset: -250; }}
            100% {{ stroke-dasharray: 20, 380; stroke-dashoffset: -420; }}
        }}
        .chplay-label {{
            margin-top: 18px;
            font-size: 1.05rem;
            font-weight: 700;
            color: #0F172A;
            letter-spacing: 0.2px;
        }}
        .chplay-sublabel {{
            margin-top: 4px;
            font-size: 0.85rem;
            color: #01875F;
            font-weight: 600;
        }}
        </style>
        """,
        unsafe_allow_html=True
    )


inject_global_css()


def render_chplay_loader(placeholder, title_text: str = "Đang tải & xử lý dữ liệu...", sub_text: str = "La Roha • La Roja Company"):
    placeholder.markdown(
        f"""
        <div class="chplay-overlay">
            <div class="chplay-loader-box">
                <svg class="chplay-ring-svg" viewBox="0 0 146 146">
                    <circle class="chplay-ring-track" cx="73" cy="73" r="64"/>
                    <circle class="chplay-ring-arc-green" cx="73" cy="73" r="64"/>
                    <circle class="chplay-ring-arc-cyan" cx="73" cy="73" r="64"/>
                </svg>
                <div class="chplay-circle-inner">
                    <img src="{SPAIN_LOGO_URI}" alt="La Roha Logo"/>
                </div>
            </div>
            <div class="chplay-label">{html.escape(title_text)}</div>
            <div class="chplay-sublabel">{html.escape(sub_text)}</div>
        </div>
        """,
        unsafe_allow_html=True
    )


# ==============================================================================
# ---------- MÀN HÌNH ĐĂNG NHẬP MẬT KHẨU ("La Roha" + NÚT KÍNH LÚP 🔍) ----------
# ==============================================================================
def check_app_authentication() -> bool:
    if st.session_state.get("is_authenticated"):
        return True

    expected_pwd = None
    try:
        expected_pwd = st.secrets.get("APP_PASSWORD") or st.secrets.get("PASSWORD")
    except Exception:
        expected_pwd = None

    st.markdown("<br><br>", unsafe_allow_html=True)
    _, col_mid, _ = st.columns([1.2, 1.4, 1.2])
    with col_mid:
        with st.container(border=True):
            st.markdown(
                f"""
                <div style="text-align:center; padding: 8px 0 10px 0;">
                    <img src="{SPAIN_LOGO_URI}" style="width:78px; height:86px; object-fit:contain; margin-bottom:8px;" alt="La Roha"/>
                    <div style="font-size:1.75rem; font-weight:800; color:{PALETTE['dark']}; line-height:1.2;">La Roha</div>
                    <div style="font-size:0.88rem; font-weight:600; color:#64748B; margin-top:3px;">La Roja Company</div>
                </div>
                """,
                unsafe_allow_html=True
            )

            c_pwd, c_search = st.columns([4.6, 1.0])
            with c_pwd:
                pwd_val = st.text_input(
                    "Mật khẩu truy cập",
                    type="password",
                    placeholder="Nhập mật khẩu truy cập...",
                    label_visibility="collapsed",
                    key="laroha_pwd_input"
                )
            with c_search:
                clicked_search = st.button(
                    "🔍",
                    key="laroha_pwd_submit_btn",
                    help="Xác nhận đăng nhập",
                    use_container_width=True
                )

            if clicked_search or pwd_val:
                entered = str(pwd_val or "").strip()
                if entered:
                    valid = False
                    if expected_pwd is not None:
                        valid = (entered == str(expected_pwd).strip())
                    else:
                        valid = (entered in {"laroha", "LaRoha", "123456", "admin"})

                    if valid:
                        st.session_state["is_authenticated"] = True
                        st.rerun()
                    elif clicked_search:
                        st.error("Mật khẩu chưa chính xác. Vui lòng thử lại!")

    return False


if not check_app_authentication():
    st.stop()


# ==============================================================================
# ---------- SYSTEM PROMPTS CHUYÊN GIA -----------------------------------------
# ==============================================================================
SENIOR_ANALYST_INSTRUCTIONS = """
Bạn là Senior Data Analyst & BI Consultant của La Roja Company.
Hãy phân tích dữ liệu chính xác, bám sát con số thực tế, trình bày 100% tiếng Việt có dấu chuẩn xác, ngắn gọn, súc tích và đi thẳng vào bản chất nghiệp vụ.
"""

PRINCIPAL_INSIGHTS_INSTRUCTIONS = """
Bạn là Principal Customer Insights Strategist & UX Researcher.
Hãy tư duy theo Quy trình 4 tầng từ các Issues định lượng đã quét được:
Tầng 1: Nhận diện mẫu hành vi & điểm ma sát (Functional / Cognitive / Emotional / Value Gap).
Tầng 2: Giải mã động lực sâu xa & Jobs-To-Be-Done (JTBD) của khách hàng.
Tầng 3: Lượng hóa hệ quả hành vi (rời bỏ, giảm giá trị đơn hàng, phàn nàn, tập trung rủi ro).
Tầng 4: Đề xuất giải pháp Quick-win (0-30 ngày) và Long-term (1-6 tháng) kèm mức Độ tự tin (Confidence).
"""

COO_FEASIBILITY_INSTRUCTIONS = """
Bạn là Chief Operating Officer (COO) & Portfolio Governance Advisor.
Hãy đánh giá từng sáng kiến gắn liền với Customer Insight qua 5 trụ cột khả thi (thang điểm 1 đến 5):
1. Technical (Kỹ thuật & Dữ liệu)
2. Financial (Tài chính & ROI)
3. Operational (Vận hành & Quy trình)
4. Organizational (Nhân sự & Năng lực thực thi)
5. Market / Legal (Thị trường, Khách hàng & Pháp lý)
Đưa ra phán quyết rõ ràng: GO - Triển khai ngay | MODIFY / PILOT - Điều chỉnh hoặc Thí điểm | DEFER - Tạm hoãn | DROP - Loại bỏ.
"""


# ==============================================================================
# ---------- ĐỌC & XỬ LÝ DỮ LIỆU EXCEL / CSV / SQLITE --------------------------
# ==============================================================================
def _clean_dataframe_columns(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    raw_cols = [str(c).strip() if str(c).strip() else f"Col_{i+1}" for i, c in enumerate(df.columns)]
    seen = {}
    unique_cols = []
    for c in raw_cols:
        if c in seen:
            seen[c] += 1
            unique_cols.append(f"{c}_{seen[c]}")
        else:
            seen[c] = 1
            unique_cols.append(c)
    df.columns = unique_cols
    df = df.dropna(how="all").reset_index(drop=True)
    return df


@st.cache_data(show_spinner=False)
def parse_uploaded_file(file_bytes: bytes, filename: str) -> dict:
    ext = Path(filename).suffix.lower()
    tables = {}
    if ext == ".csv":
        df_csv = None
        for enc in ["utf-8-sig", "utf-8", "cp1258", "latin1"]:
            try:
                df_csv = pd.read_csv(io.BytesIO(file_bytes), encoding=enc, sep=None, engine="python")
                break
            except Exception:
                continue
        if df_csv is None:
            df_csv = pd.read_csv(io.BytesIO(file_bytes), errors="ignore")
        tbl_name = Path(filename).stem[:32] or "Data_CSV"
        tables[tbl_name] = _clean_dataframe_columns(df_csv)
    else:
        xls = pd.ExcelFile(io.BytesIO(file_bytes))
        for sheet in xls.sheet_names:
            df_sh = xls.parse(sheet)
            cleaned = _clean_dataframe_columns(df_sh)
            if not cleaned.empty:
                tables[str(sheet).strip()[:32]] = cleaned
    return tables


@st.cache_data(show_spinner=False)
def load_default_sqlite_tables() -> dict:
    tables = {}
    for db_file in sorted(Path(".").glob("*.db")) + sorted(Path(".").glob("*.sqlite")):
        try:
            conn = sqlite3.connect(str(db_file))
            cur = conn.cursor()
            cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%';")
            for (tname,) in cur.fetchall():
                df_t = pd.read_sql_query(f'SELECT * FROM "{tname}"', conn)
                if not df_t.empty:
                    tables[tname] = _clean_dataframe_columns(df_t)
            conn.close()
            if tables:
                return tables
        except Exception:
            continue
    return tables


def _is_id_like(col_name: str) -> bool:
    low = str(col_name).lower().strip()
    return any(tok in low for tok in ["id", "mã", "ma_", "code", "stt", "index", "phone", "sđt", "sdt", "zip"])


def classify_table_columns(df: pd.DataFrame) -> dict:
    metrics, categories, dates, ids = [], [], [], []
    for col in df.columns:
        low = str(col).lower()
        if any(k in low for k in ["date", "ngày", "ngay", "tháng", "thang", "month", "year", "năm", "quarter", "quý", "time"]):
            dates.append(col)
        elif pd.api.types.is_numeric_dtype(df[col]):
            if _is_id_like(col):
                ids.append(col)
            else:
                metrics.append(col)
        else:
            if _is_id_like(col) and df[col].nunique() > max(15, int(len(df) * 0.7)):
                ids.append(col)
            else:
                categories.append(col)
    return {"metrics": metrics, "categories": categories, "dates": dates, "ids": ids}


def analyze_preliminary_data(tables: dict, dataset_label: str) -> dict:
    total_rows = 0
    total_cols = 0
    tables_info = []
    narrative = []

    for tname, df in tables.items():
        r_cnt, c_cnt = df.shape
        total_rows += r_cnt
        total_cols += c_cnt
        missing_cnt = int(df.isna().sum().sum())
        cls = classify_table_columns(df)

        date_range = "Không có cột thời gian"
        if cls["dates"]:
            d_col = cls["dates"][0]
            s_nonnull = df[d_col].dropna().astype(str)
            if not s_nonnull.empty:
                date_range = f"{s_nonnull.min()} → {s_nonnull.max()}"

        col_details = []
        for col in df.columns:
            role = (
                "Chỉ số đo lường (Metric)" if col in cls["metrics"]
                else "Thời gian (Date/Time)" if col in cls["dates"]
                else "Định danh (ID/Code)" if col in cls["ids"]
                else "Phân nhóm (Dimension)"
            )
            col_details.append({
                "Tên cột": col,
                "Vai trò": role,
                "Kiểu dữ liệu": str(df[col].dtype),
                "Giá trị duy nhất": int(df[col].nunique(dropna=True)),
                "Ô trống": int(df[col].isna().sum())
            })

        tables_info.append({
            "name": tname,
            "rows": r_cnt,
            "cols": c_cnt,
            "missing": missing_cnt,
            "date_range": date_range,
            "col_details": col_details
        })

        narrative.append(
            f"Bảng **{tname}** có **{r_cnt:,} dòng × {c_cnt} cột** "
            f"({len(cls['metrics'])} cột số đo lường, {len(cls['categories'])} cột phân loại, {len(cls['dates'])} cột thời gian; "
            f"{missing_cnt:,} ô trống)."
        )

    overview = (
        f"Nguồn dữ liệu **{dataset_label}** bao gồm **{len(tables)} bảng** với tổng cộng "
        f"**{total_rows:,} bản ghi** và **{total_cols} trường thuộc tính**."
    )
    return {
        "overview": overview,
        "total_rows": total_rows,
        "total_cols": total_cols,
        "tables_info": tables_info,
        "narrative": narrative
    }


def suggest_pivot_configurations(df: pd.DataFrame) -> list:
    cls = classify_table_columns(df)
    dims = cls["categories"] + cls["dates"]
    metrics = cls["metrics"]
    suggestions = []
    if not dims:
        return suggestions

    val_col = metrics[0] if metrics else df.columns[0]
    agg_type = "Tổng (Sum)" if metrics else "Đếm (Count)"

    suggestions.append({
        "label": f"📊 {val_col} theo {dims[0]}",
        "rows": [dims[0]],
        "cols": [],
        "val": val_col,
        "agg": agg_type
    })
    if len(dims) >= 2:
        suggestions.append({
            "label": f"🔀 Ma trận {dims[0]} × {dims[1]}",
            "rows": [dims[0]],
            "cols": [dims[1]],
            "val": val_col,
            "agg": agg_type
        })
    if len(metrics) >= 2:
        suggestions.append({
            "label": f"📈 {metrics[1]} theo {dims[0]}",
            "rows": [dims[0]],
            "cols": [],
            "val": metrics[1],
            "agg": "Tổng (Sum)"
        })
    return suggestions[:3]


def generate_instant_pivots(tables: dict) -> list:
    pivots = []
    idx = 1
    for tname, df in tables.items():
        if df.empty:
            continue
        cls = classify_table_columns(df)
        dims = cls["categories"] + cls["dates"]
        metrics = cls["metrics"]
        if not dims:
            continue

        d1 = dims[0]
        if metrics:
            m1 = metrics[0]
            grp = df.groupby(d1, as_index=False, dropna=False)[m1].sum().sort_values(m1, ascending=False).head(15).round(2)
            pivots.append({
                "id": f"PV{idx}",
                "title": f"[{tname}] Tổng {m1} theo {d1}",
                "records": grp.to_dict(orient="records"),
                "columns": grp.columns.tolist()
            })
            idx += 1
        else:
            grp = df[d1].value_counts(dropna=False).reset_index().head(15)
            grp.columns = [d1, "Số lượng"]
            pivots.append({
                "id": f"PV{idx}",
                "title": f"[{tname}] Phân bổ số lượng theo {d1}",
                "records": grp.to_dict(orient="records"),
                "columns": grp.columns.tolist()
            })
            idx += 1

        if len(dims) >= 2 and metrics:
            d2 = dims[1]
            m1 = metrics[0]
            try:
                pv_cross = pd.pivot_table(
                    df, index=d1, columns=d2, values=m1, aggfunc="sum", fill_value=0
                ).reset_index().head(15).round(2)
                pivots.append({
                    "id": f"PV{idx}",
                    "title": f"[{tname}] Ma trận {m1}: {d1} × {d2}",
                    "records": pv_cross.to_dict(orient="records"),
                    "columns": pv_cross.columns.tolist()
                })
                idx += 1
            except Exception:
                pass
    return pivots[:6]


def build_schema_description(tables: dict) -> str:
    lines = []
    for tname, df in tables.items():
        cols_desc = ", ".join(f'"{c}" ({df[c].dtype})' for c in df.columns)
        sample_rows = df.head(3).to_dict(orient="records")
        lines.append(f'- Table "{tname}" ({len(df)} rows): Columns = [{cols_desc}]\n  Sample: {sample_rows}')
    return "\n".join(lines)


def execute_query(sql: str, tables: dict):
    sql_clean = sql.strip().rstrip(";")
    if not re.match(r"^(SELECT|WITH)\b", sql_clean, flags=re.I):
        return pd.DataFrame(), {"status": "BLOCKED", "messages": ["Chỉ cho phép câu lệnh SELECT hoặc WITH."]}
    if re.search(r"\b(DROP|DELETE|UPDATE|INSERT|ALTER|ATTACH|DETACH|PRAGMA)\b", sql_clean, flags=re.I):
        return pd.DataFrame(), {"status": "BLOCKED", "messages": ["Phát hiện từ khóa bị cấm."]}

    conn = sqlite3.connect(":memory:")
    try:
        for tname, df in tables.items():
            df.to_sql(tname, conn, index=False, if_exists="replace")
        res_df = pd.read_sql_query(sql_clean, conn)
        return res_df, {"status": "SAFE", "messages": ["OK"]}
    except Exception as e:
        return pd.DataFrame(), {"status": "ERROR", "messages": [str(e)]}
    finally:
        conn.close()


# ==============================================================================
# ---------- KẾT NỐI GEMINI AI & XỬ LÝ LỖI -------------------------------------
# ==============================================================================
def has_any_api_key() -> bool:
    for k in ["api_key_query", "api_key_insight", "api_key_strategy"]:
        if str(st.session_state.get(k, "")).strip():
            return True
    try:
        if st.secrets.get("GEMINI_API_KEY") or st.secrets.get("GOOGLE_API_KEY"):
            return True
    except Exception:
        pass
    return False


def _get_ordered_keys(role: str = "query") -> list:
    role_map = {
        "query": ["api_key_query", "api_key_insight", "api_key_strategy"],
        "insight": ["api_key_insight", "api_key_query", "api_key_strategy"],
        "strategy": ["api_key_strategy", "api_key_insight", "api_key_query"],
    }
    ordered = []
    for k_name in role_map.get(role, role_map["query"]):
        val = str(st.session_state.get(k_name, "")).strip()
        if val and val not in [x[1] for x in ordered]:
            ordered.append((k_name, val))
    try:
        sec_key = st.secrets.get("GEMINI_API_KEY") or st.secrets.get("GOOGLE_API_KEY")
        if sec_key and str(sec_key).strip() not in [x[1] for x in ordered]:
            ordered.append(("Secrets Key", str(sec_key).strip()))
    except Exception:
        pass
    return ordered


def friendly_error(err: Exception, stage: str = "Xử lý AI") -> str:
    msg = str(err)
    if "429" in msg or "quota" in msg.lower():
        return f"⚠️ {stage}: API Key tạm hết hạn mức (429 Quota). Hãy thử Key khác hoặc dùng chế độ Python thuần."
    if "503" in msg or "overloaded" in msg.lower():
        return f"⚠️ {stage}: Máy chủ Gemini AI đang quá tải (503). Vui lòng thử lại sau giây lát."
    if "API_KEY_INVALID" in msg or "400" in msg:
        return f"⚠️ {stage}: Google AI Studio API Key không hợp lệ. Vui lòng kiểm tra lại Key."
    return f"⚠️ {stage}: {msg[:220]}"


def ask_llm(prompt: str, role: str = "query"):
    if not HAS_GENAI:
        raise RuntimeError("Thiếu thư viện google-generativeai trong requirements.txt")
    keys = _get_ordered_keys(role)
    if not keys:
        raise RuntimeError("Chưa cấu hình Google AI Studio API Key.")

    last_err = None
    models_to_try = ["gemini-2.5-flash", "gemini-2.0-flash", "gemini-1.5-flash"]
    for label, api_key in keys:
        genai.configure(api_key=api_key)
        for m_name in models_to_try:
            try:
                model = genai.GenerativeModel(m_name)
                resp = model.generate_content(prompt)
                txt = getattr(resp, "text", "") or ""
                if txt.strip():
                    return txt.strip(), f"{label} ({m_name})"
            except Exception as e:
                last_err = e
                continue
    raise last_err or RuntimeError("Không thể nhận phản hồi từ Gemini AI.")


def ask_vision(question: str, img_b64: str):
    if not HAS_GENAI:
        raise RuntimeError("Thiếu thư viện google-generativeai trong requirements.txt")
    keys = _get_ordered_keys("insight")
    if not keys:
        raise RuntimeError("Chưa cấu hình Google AI Studio API Key.")

    img_bytes = base64.b64decode(img_b64)
    prompt = f"""
{SENIOR_ANALYST_INSTRUCTIONS}
Hãy phân tích hình ảnh biểu đồ này và trả lời yêu cầu sau của người dùng bằng tiếng Việt có dấu chuẩn xác:
{question}
"""
    last_err = None
    for label, api_key in keys:
        genai.configure(api_key=api_key)
        for m_name in ["gemini-2.5-flash", "gemini-2.0-flash"]:
            try:
                model = genai.GenerativeModel(m_name)
                resp = model.generate_content([
                    prompt,
                    {"mime_type": "image/png", "data": img_bytes}
                ])
                txt = getattr(resp, "text", "") or ""
                if txt.strip():
                    return txt.strip(), f"{label} ({m_name})"
            except Exception as e:
                last_err = e
                continue
    raise last_err or RuntimeError("Không thể phân tích hình ảnh biểu đồ.")


def _clean_json_payload(raw_txt: str) -> dict:
    txt = str(raw_txt or "").strip()
    txt = re.sub(r"^`{3}(?:json)?\s*", "", txt, flags=re.I)
    txt = re.sub(r"\s*`{3}$", "", txt)
    start = txt.find("{")
    end = txt.rfind("}")
    if start != -1 and end != -1 and end > start:
        txt = txt[start:end + 1]
    return json.loads(txt)


# ==============================================================================
# ---------- TAB 4: CHẨN ĐOÁN ISSUES TỪ BIỂU ĐỒ (PYTHON THUẦN 0 API) ----------
# ==============================================================================
def detect_issues_from_graphs_python(selected_charts: list) -> dict:
    all_issues = []
    per_chart = {}
    summary_pairs = []

    for idx_c, c_spec in enumerate(selected_charts):
        c_issues = []
        records = c_spec.get("records") or []
        x_col = c_spec.get("x_col", "")
        y_col = c_spec.get("y_col", "")
        c_type = c_spec.get("chart_type", "Bar")
        title = c_spec.get("title", f"Biểu đồ #{idx_c + 1}")

        if not records or not x_col or not y_col:
            per_chart[idx_c] = []
            continue

        df = pd.DataFrame(records).copy()
        if x_col not in df.columns or y_col not in df.columns:
            per_chart[idx_c] = []
            continue

        df = df[df[x_col].astype(str).str.strip().str.lower() != "tổng cộng"].copy()
        df[y_col] = pd.to_numeric(df[y_col], errors="coerce")
        df = df.dropna(subset=[y_col]).reset_index(drop=True)

        if len(df) < 2:
            per_chart[idx_c] = []
            continue

        vals = df[y_col].astype(float).tolist()
        labels = df[x_col].astype(str).tolist()
        total_v = sum(abs(v) for v in vals)
        mean_v = float(np.mean(vals))
        std_v = float(np.std(vals))
        max_v = max(vals)
        min_v = min(vals)
        max_lbl = labels[vals.index(max_v)]
        min_lbl = labels[vals.index(min_v)]

        summary_pairs.append((title, x_col, y_col, max_lbl, max_v, min_lbl, min_v, mean_v))

        # 1. Kiểm tra giá trị âm / bằng 0 (Outliers / Critical)
        neg_rows = df[df[y_col] < 0]
        if not neg_rows.empty:
            worst_row = neg_rows.sort_values(y_col).iloc[0]
            iss = {
                "chart_title": title,
                "severity": "Critical",
                "title": f"Phát hiện {len(neg_rows)} nhóm có giá trị {y_col} âm",
                "pattern": "Outliers & Negative Value Anomaly",
                "evidence": f"Thấp nhất tại '{worst_row[x_col]}' với {y_col} = {worst_row[y_col]:,.2f}."
            }
            c_issues.append(iss)
            all_issues.append(iss)

        # 2. Kiểm tra tập trung rủi ro (Bottleneck / Pareto Concentration)
        if total_v > 0 and max_v > 0:
            top1_share = (max_v / total_v) * 100.0
            if top1_share >= 48.0 and len(vals) >= 3:
                iss = {
                    "chart_title": title,
                    "severity": "High",
                    "title": f"Rủi ro phụ thuộc cao vào '{max_lbl}' ({top1_share:.1f}%)",
                    "pattern": "Concentration Bottleneck (Pareto Skew)",
                    "evidence": f"'{max_lbl}' chiếm {top1_share:.1f}% tổng {y_col} ({max_v:,.2f}/{total_v:,.2f}), tạo điểm nghẽn nếu biến động."
                }
                c_issues.append(iss)
                all_issues.append(iss)

        # 3. Kiểm tra chênh lệch cực đại - cực tiểu (Spikes & Drops)
        if min_v > 0 and (max_v / min_v) >= 4.0:
            ratio = max_v / min_v
            iss = {
                "chart_title": title,
                "severity": "High",
                "title": f"Chênh lệch {ratio:.1f}x giữa nhóm cao nhất và thấp nhất",
                "pattern": "Extreme Spikes & Drops",
                "evidence": f"'{max_lbl}' đạt {max_v:,.2f} trong khi '{min_lbl}' chỉ đạt {min_v:,.2f} (TB toàn biểu đồ: {mean_v:,.2f})."
            }
            c_issues.append(iss)
            all_issues.append(iss)

        # 4. Kiểm tra xói mòn xu hướng (Trend Erosion)
        if c_type in {"Line", "Area"} or any(k in x_col.lower() for k in ["date", "ngày", "tháng", "month", "năm", "quý"]):
            if len(vals) >= 3 and vals[-1] < vals[0] * 0.85:
                drop_pct = ((vals[0] - vals[-1]) / abs(vals[0])) * 100.0 if vals[0] != 0 else 0
                iss = {
                    "chart_title": title,
                    "severity": "Critical" if drop_pct >= 30 else "High",
                    "title": f"Xu hướng {y_col} suy giảm -{drop_pct:.1f}% ở cuối kỳ",
                    "pattern": "Trend Erosion (Suy giảm cuối chu kỳ)",
                    "evidence": f"Từ mốc '{labels[0]}' ({vals[0]:,.2f}) giảm xuống '{labels[-1]}' ({vals[-1]:,.2f})."
                }
                c_issues.append(iss)
                all_issues.append(iss)

        # 5. Kiểm tra cỡ mẫu nhỏ hoặc biến động nhẹ
        if len(vals) < 4:
            iss = {
                "chart_title": title,
                "severity": "Medium",
                "title": f"Cỡ mẫu biểu đồ ít nhóm quan sát ({len(vals)} điểm)",
                "pattern": "Small Sample Sensitivity",
                "evidence": f"Biểu đồ chỉ có {len(vals)} điểm dữ liệu trên trục '{x_col}', cần đối chiếu thêm chiều phân tích khác."
            }
            c_issues.append(iss)
            all_issues.append(iss)
        elif std_v > abs(mean_v) * 0.65 and not c_issues:
            iss = {
                "chart_title": title,
                "severity": "Medium",
                "title": f"Độ phân tán {y_col} cao giữa các nhóm (Std = {std_v:,.2f})",
                "pattern": "High Variance Dispersion",
                "evidence": f"Giá trị dao động từ {min_v:,.2f} ('{min_lbl}') đến {max_v:,.2f} ('{max_lbl}')."
            }
            c_issues.append(iss)
            all_issues.append(iss)

        per_chart[idx_c] = c_issues

    divergence_issues = []
    if len(summary_pairs) >= 2:
        p1, p2 = summary_pairs[0], summary_pairs[1]
        if p1[1] == p2[1] and p1[3] != p2[3]:
            div = {
                "chart_title": f"{p1[0]} vs {p2[0]}",
                "severity": "High",
                "title": f"Phân kỳ giữa {p1[2]} và {p2[2]} trên cùng trục '{p1[1]}'",
                "pattern": "Cross-Graph Divergence (Nghịch lý chỉ số)",
                "evidence": f"'{p1[3]}' dẫn đầu về {p1[2]} ({p1[4]:,.2f}), nhưng '{p2[3]}' mới dẫn đầu về {p2[2]} ({p2[6]:,.2f})."
            }
            divergence_issues.append(div)
            all_issues.append(div)

    return {
        "all_issues": all_issues,
        "per_chart": per_chart,
        "divergence_issues": divergence_issues
    }


# ==============================================================================
# ---------- TAB 5: CUSTOMER INSIGHTS (API ƯU TIÊN + PYTHON FALLBACK) ----------
# ==============================================================================
def generate_customer_insights_python_fallback(
    selected_charts: list,
    python_issues_result: dict,
    dataset_label: str,
    fallback_reason: str = ""
) -> dict:
    all_issues = python_issues_result.get("all_issues") or []
    insights = []

    if not all_issues:
        insights.append({
            "id": "Insight #1",
            "title": "Trạng thái vận hành ổn định nhưng thiếu động lực bứt phá phân khúc",
            "priority": "P2 - Trung bình",
            "friction_type": "Value / Expectation Gap",
            "evidence": [f"Đã quét {len(selected_charts)} biểu đồ từ bộ dữ liệu {dataset_label}, không ghi nhận sụt giảm đột biến."],
            "statement": "Khi tương tác với danh mục sản phẩm/dịch vụ hiện tại, khách hàng muốn nhận thấy giá trị khác biệt rõ rệt, nhưng họ cảm thấy trải nghiệm còn đồng đều bởi vì chưa có gói ưu đãi cá nhân hóa theo hành vi.",
            "behavioral_consequence": "Khách hàng duy trì mức tiêu dùng cơ bản nhưng khó tăng tần suất mua lặp lại hoặc nâng cấp giá trị đơn hàng.",
            "quick_win": "Triển khai chương trình gợi ý combo/ưu đãi cho nhóm khách hàng trung thành trong 14 ngày.",
            "long_term": "Xây dựng hệ thống phân tầng khách hàng tự động (RFM) để cá nhân hóa ưu đãi.",
            "confidence": "Trung bình (78%) — Dựa trên dữ liệu định lượng ổn định từ các biểu đồ đã chọn."
        })
    else:
        for idx, iss in enumerate(all_issues[:4], 1):
            sev = iss.get("severity", "Medium")
            prio = "P0 - Khẩn cấp" if sev == "Critical" else ("P1 - Cao" if sev == "High" else "P2 - Trung bình")
            pat = iss.get("pattern", "")
            f_type = (
                "Value / Expectation Gap" if "Negative" in pat or "Erosion" in pat
                else "Functional Friction" if "Bottleneck" in pat or "Spikes" in pat
                else "Cognitive Friction"
            )
            insights.append({
                "id": f"Insight #{idx}",
                "title": f"Giải mã tâm lý đằng sau: {iss.get('title', '')}",
                "priority": prio,
                "friction_type": f_type,
                "evidence": [
                    f"Biểu đồ: {iss.get('chart_title', '')}",
                    f"Bằng chứng: {iss.get('evidence', '')}"
                ],
                "statement": f"Khi đứng trước lựa chọn liên quan đến '{iss.get('chart_title', '')}', khách hàng muốn tối ưu hiệu quả và sự an tâm, nhưng họ cảm thấy chần chừ hoặc dồn vào một lựa chọn quen thuộc bởi vì {iss.get('evidence', '').lower()}",
                "behavioral_consequence": "Làm mất cân bằng danh mục doanh thu/hiệu suất và tăng nguy cơ rời bỏ ở các nhóm yếu thế.",
                "quick_win": "Rà soát ngay nhóm đứng cuối/suy giảm để tung gói kích cầu hoặc tháo gỡ rào cản tiếp cận trong 2 tuần đầu.",
                "long_term": "Tái cân bằng phân bổ nguồn lực, chuẩn hóa trải nghiệm giữa các nhóm và thiết lập cảnh báo sớm tự động.",
                "confidence": "Cao (86%) — Neo trực tiếp trên bằng chứng số liệu thực tế từ biểu đồ."
            })

    exec_syn = (
        f"Phân tích {len(selected_charts)} biểu đồ trọng tâm của **{dataset_label}** cho thấy **{len(all_issues)} điểm nghẽn định lượng**. "
        f"Tâm lý khách hàng đang tập trung mạnh vào một số nhóm dẫn đầu trong khi các nhóm còn lại gặp rào cản về kỳ vọng giá trị hoặc điểm chạm trải nghiệm."
    )
    blind_spots = [
        "Thiếu dữ liệu phản hồi định tính (lý do hủy đơn / khảo sát mức độ hài lòng CSAT) để xác thực nguyên nhân gốc.",
        "Cần bổ sung chiều phân tích theo nhóm khách hàng mới vs. khách hàng quay lại (Cohort Retention)."
    ]
    mode_note = (
        f"Python thuần 4-Layer Engine (0 API Call — {fallback_reason})"
        if fallback_reason else "Python thuần 4-Layer Engine (0 API Call)"
    )

    return {
        "mode_used": mode_note,
        "is_fallback": True,
        "analyzed_chart_titles": [c.get("title", "") for c in selected_charts],
        "executive_synthesis": exec_syn,
        "insights": insights,
        "blind_spots": blind_spots,
        "generated_at": get_vn_now().strftime("%d/%m/%Y %H:%M:%S (GMT+7)")
    }


def run_customer_insights_pipeline(
    kpi_cards: list,
    selected_charts: list,
    python_issues_result: dict,
    dataset_label: str
) -> dict:
    if not has_any_api_key():
        return generate_customer_insights_python_fallback(
            selected_charts, python_issues_result, dataset_label,
            fallback_reason="Chưa nhập API Key"
        )

    all_issues = python_issues_result.get("all_issues") or []
    chart_digest = [
        {
            "title": c.get("title", ""),
            "section": c.get("section", ""),
            "chart_type": c.get("chart_type", ""),
            "x_col": c.get("x_col", ""),
            "y_col": c.get("y_col", ""),
            "sample_rows": (c.get("records") or [])[:10]
        }
        for c in selected_charts
    ]

    prompt = f"""
{PRINCIPAL_INSIGHTS_INSTRUCTIONS}

---
# DỮ LIỆU ĐẦU VÀO TỪ BỘ DỮ LIỆU "{dataset_label}"
- KPI Tổng quát: {kpi_cards}
- Các biểu đồ được chọn: {chart_digest}
- Danh sách Issues định lượng đã quét được: {all_issues}

Hãy phân tích theo đúng Quy trình tư duy 4 tầng và trả về DUY NHẤT một đối tượng JSON hợp lệ (100% tiếng Việt có dấu chuẩn xác, không thêm văn bản ngoài JSON) theo cấu trúc sau:
{{
  "executive_synthesis": "Tóm tắt 2-3 câu về bức tranh toàn cảnh trạng thái tâm lý khách hàng và nút thắt lớn nhất",
  "insights": [
    {{
      "id": "Insight #1",
      "title": "Tên Insight mang tính khái quát, đánh trúng tâm lý",
      "priority": "P0 - Khẩn cấp | P1 - Cao | P2 - Trung bình",
      "friction_type": "Functional Friction | Cognitive Friction | Emotional Friction | Value / Expectation Gap",
      "evidence": ["Bằng chứng số liệu 1", "Bằng chứng số liệu 2"],
      "statement": "Khi [Bối cảnh], khách hàng muốn [Mục tiêu/JTBD], nhưng họ cảm thấy [Cảm xúc/Rào cản] bởi vì [Sự thật ngầm hiểu/Nguyên nhân sâu xa].",
      "behavioral_consequence": "Hệ quả hành vi nếu không giải quyết",
      "quick_win": "Hướng giải quyết ngắn hạn (Xoa dịu/Truyền thông)",
      "long_term": "Hướng giải quyết dài hạn (Sản phẩm/Quy trình)",
      "confidence": "Cao (90%) / Trung bình (75%) — Lý do đánh giá độ tự tin dựa trên bằng chứng"
    }}
  ],
  "blind_spots": [
    "Điểm mù 1 & dữ liệu cần đào sâu",
    "Điểm mù 2 & dữ liệu cần đào sâu"
  ]
}}
"""
    try:
        raw_txt, used_key = ask_llm(prompt, role="insight")
        parsed = _clean_json_payload(raw_txt)
        ins_items = parsed.get("insights") or []
        if not ins_items:
            raise ValueError("AI trả về danh sách insight trống.")
        for i, item in enumerate(ins_items, 1):
            item.setdefault("id", f"Insight #{i}")
            item.setdefault("confidence", "Cao (85%) — Neo trên dữ liệu định lượng và phân tích ngữ cảnh.")
        return {
            "mode_used": f"Gemini AI ({used_key})",
            "is_fallback": False,
            "analyzed_chart_titles": [c.get("title", "") for c in selected_charts],
            "executive_synthesis": parsed.get("executive_synthesis", ""),
            "insights": ins_items,
            "blind_spots": parsed.get("blind_spots") or [],
            "generated_at": get_vn_now().strftime("%d/%m/%Y %H:%M:%S (GMT+7)")
        }
    except Exception as e:
        return generate_customer_insights_python_fallback(
            selected_charts, python_issues_result, dataset_label,
            fallback_reason=f"API tạm gián đoạn ({type(e).__name__})"
        )


# ==============================================================================
# ---------- TAB 6: CHIẾN LƯỢC GẮN INSIGHT + ĐỘ TỰ TIN + THẨM ĐỊNH COO -------
# ==============================================================================
def generate_coo_strategy_python_fallback(
    insights_result: dict,
    selected_charts: list,
    dataset_label: str,
    fallback_reason: str = ""
) -> dict:
    insights_list = insights_result.get("insights") or []
    paired_strategies = []

    for idx_s, ins in enumerate(insights_list, 1):
        ins_id = ins.get("id", f"Insight #{idx_s}")
        ins_title = ins.get("title", "")
        ins_prio = ins.get("priority", "P1 - Cao")
        f_type = ins.get("friction_type", "Functional Friction")
        conf_txt = ins.get("confidence", "Trung bình (75%) — Dựa trên dữ liệu định lượng hiện có.")

        if "P0" in ins_prio:
            tech, fin, ops, org, mkt = 4, 4, 4, 4, 5
            impact_lvl = "High Impact"
            effort_lvl = "Low/Medium Effort"
            quadrant = "Sweet Spot (Ưu tiên tối đa)"
            blocker = "Áp lực thời gian phản ứng nhanh và phối hợp liên phòng ban trong 7 ngày đầu."
            prereq = "Chốt dữ liệu danh sách điểm nghẽn và phân công đầu mối chịu trách nhiệm (DRI) ngay."
            derisk = "Triển khai bản vá quy trình nóng (Hotfix) trên nhóm chịu ảnh hưởng lớn nhất trước khi mở rộng toàn hệ thống."
        elif "Functional" in f_type or "Cognitive" in f_type:
            tech, fin, ops, org, mkt = 4, 4, 3, 4, 4
            impact_lvl = "High Impact"
            effort_lvl = "Medium Effort"
            quadrant = "Sweet Spot / Pilot"
            blocker = "Quy trình vận hành hiện tại cần điều chỉnh luồng xử lý (Operational = 3/5)."
            prereq = "Chuẩn hóa tài liệu hướng dẫn vận hành (SOP) và kiểm thử luồng mới trên nhóm mẫu nhỏ."
            derisk = "Chạy thử nghiệm A/B Pilot trong 2 tuần với 20% lưu lượng để đo lường mức giảm điểm nghẽn."
        else:
            tech, fin, ops, org, mkt = 3, 3, 4, 3, 4
            impact_lvl = "High Impact"
            effort_lvl = "High Effort"
            quadrant = "Strategic Bet (Cược chiến lược)"
            blocker = "Cần nguồn lực nâng cấp công cụ/năng lực đội ngũ và ngân sách đầu tư trung-dài hạn (Kỹ thuật/Tài chính/Nhân sự = 3/5)."
            prereq = "Hoàn thiện dữ liệu theo dõi hành vi khách hàng và phê duyệt khung ngân sách thí điểm."
            derisk = "Chia nhỏ thành MVP tinh gọn (Scope-down) tập trung vào 1 phân khúc trọng điểm trong 30 ngày đầu."

        avg_score = round((tech + fin + ops + org + mkt) / 5.0, 1)
        min_pillar = min(tech, fin, ops, org, mkt)

        if avg_score >= 4.0 and min_pillar >= 3:
            verdict = "GO - Triển khai ngay"
        elif avg_score >= 2.5:
            verdict = "MODIFY / PILOT - Điều chỉnh hoặc Thí điểm"
        else:
            verdict = "DEFER - Tạm hoãn"

        paired_strategies.append({
            "insight_id": ins_id,
            "insight_title": ins_title,
            "insight_priority": ins_prio,
            "insight_statement": ins.get("statement", ""),
            "confidence": conf_txt,
            "initiative_name": f"Sáng kiến #{idx_s}: Giải quyết '{ins_title}'",
            "horizon": "Ngắn hạn (0–30 ngày) & Trung/Dài hạn (1–6 tháng)",
            "short_term_action": ins.get("quick_win", "Xử lý ngay điểm nghẽn định lượng tại nhóm suy giảm mạnh nhất."),
            "long_term_action": ins.get("long_term", "Tái cấu trúc quy trình và hệ thống theo dõi trải nghiệm tự động."),
            "kpi_target": "Cải thiện tối thiểu +15%–25% chỉ số hiệu suất tại nhóm/mốc bị ảnh hưởng.",
            "scores": {
                "technical": tech,
                "financial": fin,
                "operational": ops,
                "organizational": org,
                "market_legal": mkt,
                "average": avg_score
            },
            "impact_effort": f"{impact_lvl} – {effort_lvl} ({quadrant})",
            "verdict": verdict,
            "blocker": blocker,
            "prerequisites": prereq,
            "derisking_plan": derisk,
            "assumption_note": "Giả định theo chuẩn ngành: đội ngũ đã có sẵn công cụ BI/CRM cơ bản và ngân sách cải tiến vận hành mức trung bình."
        })

    go_cnt = sum(1 for x in paired_strategies if x["verdict"].startswith("GO"))
    mod_cnt = sum(1 for x in paired_strategies if "MODIFY" in x["verdict"])
    readiness_summary = (
        f"Trong tổng số **{len(paired_strategies)} sáng kiến chiến lược** gắn với các Customer Insights của **{dataset_label}**, "
        f"có **{go_cnt} sáng kiến đạt chuẩn [GO - Triển khai ngay]** và **{mod_cnt} sáng kiến xếp loại [MODIFY / PILOT]** cần thí điểm tinh gọn trước khi nhân rộng. "
        f"Nút thắt nguồn lực chính nằm ở khâu chuẩn hóa dữ liệu hành vi và băng thông vận hành khi triển khai đồng thời."
    )

    sorted_top3 = sorted(paired_strategies, key=lambda x: x["scores"]["average"], reverse=True)[:3]
    top3_priority = [
        f"**Ưu tiên #{i} — {item['initiative_name']}** (Gắn với {item['insight_id']} | Điểm COO: {item['scores']['average']}/5.0 | {item['verdict']}): {item['short_term_action']}"
        for i, item in enumerate(sorted_top3, 1)
    ]

    note_mode = (
        f"Python thuần COO Engine (0 API Call — tự động kích hoạt do: {fallback_reason})"
        if fallback_reason else "Python thuần COO Engine (0 API Call)"
    )

    return {
        "mode_used": note_mode,
        "is_fallback": True,
        "readiness_summary": readiness_summary,
        "paired_strategies": paired_strategies,
        "top3_priority": top3_priority,
        "generated_at": get_vn_now().strftime("%d/%m/%Y %H:%M:%S (GMT+7)")
    }


def run_coo_strategy_pipeline(
    insights_result: dict,
    selected_charts: list,
    dataset_label: str
) -> dict:
    if not has_any_api_key():
        return generate_coo_strategy_python_fallback(
            insights_result, selected_charts, dataset_label,
            fallback_reason="Chưa nhập API Key"
        )

    insights_payload = insights_result.get("insights") or []
    prompt = f"""
{COO_FEASIBILITY_INSTRUCTIONS}

---
# DỮ LIỆU ĐẦU VÀO: DANH SÁCH CUSTOMER INSIGHTS TỪ BỘ DỮ LIỆU "{dataset_label}"
{insights_payload}

NHIỆM VỤ BẮT BUỘC:
Với MỖI Customer Insight ở trên, hãy đề xuất **Chiến lược giải quyết đi kèm (Ngắn hạn Quick-win & Trung/Dài hạn)**, đánh giá **Độ tự tin (Confidence)** gắn liền với Insight đó, và thực hiện **Thẩm định Khả thi 5 Trụ cột của COO (thang 1-5)**.
Trả về DUY NHẤT một đối tượng JSON hợp lệ (100% tiếng Việt có dấu chuẩn xác, không thêm văn bản ngoài JSON):
{{
  "readiness_summary": "Tóm tắt tổng quan mức độ sẵn sàng danh mục chiến lược (bao nhiêu GO, bao nhiêu MODIFY/PILOT, nút thắt nguồn lực lớn nhất)",
  "paired_strategies": [
    {{
      "insight_id": "Insight #1",
      "insight_title": "Tên Insight tương ứng",
      "insight_priority": "P0 - Khẩn cấp",
      "insight_statement": "Phát biểu Insight gốc",
      "confidence": "Cao (90%) / Trung bình (75%) — Lý do độ tự tin gắn với bằng chứng của Insight",
      "initiative_name": "Tên Sáng kiến chiến lược giải quyết trực tiếp Insight này",
      "horizon": "Ngắn hạn & Trung/Dài hạn",
      "short_term_action": "Hành động ngắn hạn (Quick-win 0-30 ngày)",
      "long_term_action": "Hành động trung/dài hạn (1-6 tháng)",
      "kpi_target": "Chỉ số KPI đo lường thành công",
      "scores": {{
        "technical": 4,
        "financial": 4,
        "operational": 3,
        "organizational": 4,
        "market_legal": 4,
        "average": 3.8
      }},
      "impact_effort": "High Impact – Medium Effort (Sweet Spot / Strategic Bet)",
      "verdict": "GO - Triển khai ngay | MODIFY / PILOT - Điều chỉnh hoặc Thí điểm | DEFER - Tạm hoãn | DROP - Loại bỏ",
      "blocker": "Nút thắt chính nếu có trụ cột <= 3",
      "prerequisites": "Điều kiện tiên quyết bắt buộc trước khi chạy",
      "derisking_plan": "Phương án thu nhỏ phạm vi (MVP/Pilot) để giảm rủi ro",
      "assumption_note": "Giả định chuẩn ngành khi thiếu dữ liệu nội bộ"
    }}
  ],
  "top3_priority": [
    "Ưu tiên #1: ...",
    "Ưu tiên #2: ...",
    "Ưu tiên #3: ..."
  ]
}}
"""
    try:
        raw_txt, used_key = ask_llm(prompt, role="strategy")
        parsed = _clean_json_payload(raw_txt)
        items = parsed.get("paired_strategies") or []
        if not items:
            raise ValueError("AI trả về danh sách chiến lược trống.")
        for item in items:
            sc = item.setdefault("scores", {})
            t = float(sc.get("technical", 3))
            f = float(sc.get("financial", 3))
            o = float(sc.get("operational", 3))
            g = float(sc.get("organizational", 3))
            m = float(sc.get("market_legal", 3))
            sc["average"] = round((t + f + o + g + m) / 5.0, 1)
        return {
            "mode_used": f"Gemini AI COO Advisor ({used_key})",
            "is_fallback": False,
            "readiness_summary": parsed.get("readiness_summary", ""),
            "paired_strategies": items,
            "top3_priority": parsed.get("top3_priority") or [],
            "generated_at": get_vn_now().strftime("%d/%m/%Y %H:%M:%S (GMT+7)")
        }
    except Exception as e:
        return generate_coo_strategy_python_fallback(
            insights_result, selected_charts, dataset_label,
            fallback_reason=f"API tạm gián đoạn ({type(e).__name__})"
        )


# ==============================================================================
# ---------- CHAT AGENT HELPERS (TAB 8) ----------------------------------------
# ==============================================================================
INSIGHT_KEYWORDS = [
    "insight", "insights", "nghịch lý", "nghich ly", "paradox", "issue", "vấn đề",
    "bất thường", "bat thuong", "tại sao", "nguyên nhân", "phân tích sâu", "phan tich sau"
]
STRATEGY_KEYWORDS = [
    "chiến lược", "chien luoc", "strategy", "dự báo", "du bao",
    "forecast", "outlook", "triển vọng", "đề xuất", "de xuat", "giải pháp", "giai phap", "khuyến nghị"
]


def detect_requested_modes(question: str, force_deep: bool = False):
    q = question.lower()
    want_strategy = force_deep or any(kw in q for kw in STRATEGY_KEYWORDS)
    want_insight = force_deep or want_strategy or any(kw in q for kw in INSIGHT_KEYWORDS)
    return want_insight, want_strategy


def sql_blocks(text):
    blocks = re.findall(r"`{3}sql\s*(.*?)`{3}", text, flags=re.S | re.I)
    if not blocks:
        blocks = re.findall(r"`{3}\s*((?:SELECT|WITH)\b.*?)`{3}", text, flags=re.S | re.I)
    return [x.strip() for x in blocks if x.strip()]


def parse_plan(text, prefix, limit):
    blocks = sql_blocks(text)
    heads = re.findall(rf"^#{{2,4}}\s*({prefix}\d+)\s*\|\s*(.+?)\s*$", text, flags=re.M | re.I)
    out = []
    for i, sql in enumerate(blocks[:limit], 1):
        ident, title = heads[i - 1] if i <= len(heads) else (f"{prefix}{i}", f"Pivot Table {i}")
        out.append({"id": ident.upper(), "title": title.strip(), "sql": sql})
    return out


def analyst_plan(question, history_text, schema_text, max_queries=2):
    fence = "`" * 3
    prompt = f"""
You are the BI PIVOT & TOP-N ANALYST stage.
USER QUESTION: {question}
RECENT CONTEXT: {history_text}
AVAILABLE TABLES & COLUMNS:
{schema_text}

Create 1 to {max_queries} PIVOT-STYLE or TOP-N analytical queries that directly answer the user's request.
RULES:
- Use SQLite SELECT/WITH syntax only.
- Wrap column names with spaces, accents, or special characters in double quotes, e.g. "Doanh thu".
- Use ONLY tables and columns that literally exist above.

Return ONLY markdown blocks in this exact format:
## A1 | short pivot table title
{fence}sql
SELECT ...
{fence}
"""
    raw, used_key = ask_llm(prompt, role="query")
    return parse_plan(raw, "A", max_queries), used_key


def repair_failed_plan(stage_name, question, results, schema_text, role="query"):
    failed = [
        {"id": x["id"], "title": x["title"], "sql": x["sql"], "errors": x["messages"]}
        for x in results if x["status"] in {"BLOCKED", "ERROR"}
    ]
    if not failed:
        return {}
    fence = "`" * 3
    prompt = f"""
Repair these failed SQLite queries for {stage_name}.
USER QUESTION: {question}
FAILED QUERIES: {failed}
ACTUAL SCHEMA: {schema_text}
Rules: SQLite SELECT/WITH only, wrap column names in double quotes, keep SAME ID.
Return ONLY markdown blocks:
## A1 | corrected title
{fence}sql
SELECT ...
{fence}
"""
    raw, _ = ask_llm(prompt, role=role)
    prefix = "A" if stage_name.lower().startswith("analyst") else "T"
    repaired = parse_plan(raw, prefix, len(failed))
    return {item["id"]: item for item in repaired}


def execute_plan(plan, tables):
    out = []
    for item in plan:
        df, check = execute_query(item["sql"], tables)
        out.append({
            **item,
            "status": check["status"],
            "messages": check["messages"],
            "records": df.to_dict(orient="records"),
            "columns": df.columns.tolist()
        })
    return out


def repair_results_once(stage_name, question, results, tables, schema_text, role="query"):
    if not any(x["status"] in {"BLOCKED", "ERROR"} for x in results):
        return results
    try:
        repaired_map = repair_failed_plan(stage_name, question, results, schema_text, role=role)
    except Exception:
        return results
    if not repaired_map:
        return results
    new_results = []
    for old_item in results:
        replacement = repaired_map.get(old_item["id"])
        if old_item["status"] in {"BLOCKED", "ERROR"} and replacement:
            new_results.append(execute_plan([replacement], tables)[0])
        else:
            new_results.append(old_item)
    return new_results


def _build_fast_pivot_summary(usable_pivots: list) -> str:
    lines = [f"Đã tổng hợp thành công **{len(usable_pivots)} bảng kết quả** theo yêu cầu:"]
    for item in usable_pivots:
        df = pd.DataFrame(item["records"])
        row_cnt = len(df)
        first_col = df.columns[0]
        num_cols = df.select_dtypes(include="number").columns.tolist()
        if num_cols and not df.empty:
            top_metric = num_cols[0]
            top_row = df.sort_values(top_metric, ascending=False).iloc[0]
            lines.append(
                f"- **{item['id']} ({item['title']})**: {row_cnt} dòng; đứng đầu theo `{top_metric}` là **{top_row[first_col]}** ({top_row[top_metric]:,.2f})."
            )
        else:
            lines.append(f"- **{item['id']} ({item['title']})**: {row_cnt} dòng dữ liệu tổng hợp.")
    return "\n".join(lines)


def ask_agent(question, history, tables, force_deep=False):
    want_insight, want_strategy = detect_requested_modes(question, force_deep=force_deep)
    schema_text = build_schema_description(tables)
    hist = "\n".join(f"{m['role']}: {m.get('content', '')}" for m in history[-4:])

    try:
        plan, key1_label = analyst_plan(question, hist, schema_text, max_queries=3 if want_insight else 2)
    except Exception as e:
        return {"answer": friendly_error(e, "Truy vấn dữ liệu"), "error": True, "is_vision": False, "primary_analyses": []}

    if not plan:
        return {"answer": "Chưa tạo được bảng truy vấn phù hợp. Hãy nêu rõ tên cột hoặc yêu cầu Top N cụ thể.", "error": True, "is_vision": False, "primary_analyses": []}

    primary = execute_plan(plan, tables)
    primary = repair_results_once("Analyst", question, primary, tables, schema_text, role="query")
    usable = [x for x in primary if x["status"] == "SAFE" and x["records"]]

    if not usable:
        return {"answer": "Không trích xuất được dữ liệu hợp lệ cho yêu cầu này.", "error": True, "is_vision": False, "primary_analyses": primary}

    summary_text = _build_fast_pivot_summary(usable)
    deep_markdown = ""
    if want_insight or want_strategy:
        p_digest = [{"id": x["id"], "title": x["title"], "rows": x["records"][:12]} for x in usable]
        prompt_deep = f"""
{PRINCIPAL_INSIGHTS_INSTRUCTIONS}

{COO_FEASIBILITY_INSTRUCTIONS}

CÂU HỎI NGƯỜI DÙNG: {question}
DỮ LIỆU TRUY VẤN ĐƯỢC: {p_digest}

Hãy phân tích ngắn gọn, sắc bén bằng tiếng Việt có dấu đầy đủ:
1. Các Issues & Customer Insights (kèm Độ tự tin)
2. Đề xuất chiến lược tương ứng với từng Insight & Đánh giá tính khả thi (GO / MODIFY / DEFER).
"""
        try:
            deep_markdown, _ = ask_llm(prompt_deep, role="insight")
        except Exception as e:
            deep_markdown = f"*(Chế độ tổng hợp nhanh — {friendly_error(e, 'Phân tích sâu')})*"

    return {
        "answer": summary_text,
        "deep_markdown": deep_markdown,
        "primary_analyses": primary,
        "error": False,
        "is_vision": False,
        "used_key": key1_label
    }


# ==============================================================================
# ---------- VẼ BIỂU ĐỒ PNG & FONT UNICODE TIẾNG VIỆT CÓ DẤU -------------------
# ==============================================================================
def _find_unicode_fonts():
    mpl_ttf_dir = Path(matplotlib.get_data_path()) / "fonts" / "ttf"
    mpl_reg = mpl_ttf_dir / "DejaVuSans.ttf"
    mpl_bold = mpl_ttf_dir / "DejaVuSans-Bold.ttf"

    regular_candidates = [
        Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"),
        Path("/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf"),
        Path("/usr/share/fonts/truetype/noto/NotoSans-Regular.ttf"),
        Path("C:/Windows/Fonts/arial.ttf"),
        Path("C:/Windows/Fonts/segoeui.ttf"),
        Path("C:/Windows/Fonts/tahoma.ttf"),
        Path("/System/Library/Fonts/Supplemental/Arial.ttf"),
        mpl_reg,
    ]
    bold_candidates = [
        Path("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
        Path("/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf"),
        Path("/usr/share/fonts/truetype/noto/NotoSans-Bold.ttf"),
        Path("C:/Windows/Fonts/arialbd.ttf"),
        Path("C:/Windows/Fonts/segoeuib.ttf"),
        Path("C:/Windows/Fonts/tahomabd.ttf"),
        Path("/System/Library/Fonts/Supplemental/Arial Bold.ttf"),
        mpl_bold,
    ]
    reg = next((str(p) for p in regular_candidates if p.exists()), None)
    bold = next((str(p) for p in bold_candidates if p.exists()), reg)
    return reg, bold


@st.cache_data(show_spinner=False)
def build_chart_png(records: list, chart_type: str, x_col: str, y_col: str, color_col: str, title: str, primary_hex: str = "#C8102E") -> bytes:
    if not records:
        return b""

    df = pd.DataFrame(records).copy()
    if x_col not in df.columns or y_col not in df.columns:
        return b""

    df[y_col] = pd.to_numeric(df[y_col], errors="coerce")
    df = df.dropna(subset=[y_col])
    if df.empty:
        return b""

    df_clean = df[df[x_col].astype(str).str.strip().str.lower() != "tổng cộng"].copy()
    if not df_clean.empty:
        df = df_clean

    df = df.head(20)

    reg_font, bold_font = _find_unicode_fonts()
    fp_reg = FontProperties(fname=reg_font, size=9) if reg_font else FontProperties(size=9)
    fp_title = FontProperties(fname=bold_font, size=11) if bold_font else FontProperties(size=11, weight="bold")

    fig, ax = plt.subplots(figsize=(7.6, 3.8), dpi=150)
    palette = [primary_hex, "#0ea5e9", "#10b981", "#f59e0b", "#ef4444", "#8b5cf6", "#ec4899", "#14b8a6"]

    c_type = (chart_type or "Bar").strip()
    x_labels = df[x_col].astype(str).tolist()
    y_vals = df[y_col].tolist()

    try:
        if c_type == "Pie / Donut":
            df_pie = df.head(10)
            p_labels = [s[:24] for s in df_pie[x_col].astype(str).tolist()]
            p_vals = [max(0.0, float(v)) for v in df_pie[y_col].tolist()]
            if sum(p_vals) > 0:
                wedges, texts, autotexts = ax.pie(
                    p_vals,
                    labels=p_labels,
                    autopct="%1.1f%%",
                    startangle=90,
                    colors=palette,
                    wedgeprops=dict(width=0.55, edgecolor="white"),
                    textprops={"fontproperties": fp_reg}
                )
                for at in autotexts:
                    at.set_fontsize(8)
                    at.set_color("#0f172a")
            ax.axis("equal")

        elif c_type == "Line":
            if color_col and color_col in df.columns:
                for idx_g, (grp_name, grp_df) in enumerate(df.groupby(color_col)):
                    ax.plot(
                        grp_df[x_col].astype(str),
                        grp_df[y_col],
                        marker="o",
                        linewidth=2,
                        color=palette[idx_g % len(palette)],
                        label=str(grp_name)[:20]
                    )
                ax.legend(prop=fp_reg, frameon=True)
            else:
                ax.plot(x_labels, y_vals, marker="o", linewidth=2.2, color=primary_hex)
            ax.grid(True, linestyle="--", alpha=0.35)

        elif c_type == "Area":
            ax.fill_between(range(len(x_labels)), y_vals, color=primary_hex, alpha=0.28)
            ax.plot(range(len(x_labels)), y_vals, marker="o", linewidth=2, color=primary_hex)
            ax.set_xticks(range(len(x_labels)))
            ax.set_xticklabels(x_labels, fontproperties=fp_reg)
            ax.grid(True, linestyle="--", alpha=0.35)

        elif c_type == "Scatter":
            if color_col and color_col in df.columns:
                for idx_g, (grp_name, grp_df) in enumerate(df.groupby(color_col)):
                    ax.scatter(
                        grp_df[x_col].astype(str),
                        grp_df[y_col],
                        s=55,
                        color=palette[idx_g % len(palette)],
                        label=str(grp_name)[:20]
                    )
                ax.legend(prop=fp_reg, frameon=True)
            else:
                ax.scatter(x_labels, y_vals, s=55, color=primary_hex)
            ax.grid(True, linestyle="--", alpha=0.35)

        else:
            if color_col and color_col in df.columns and df[color_col].nunique() <= 8:
                piv_bar = df.pivot_table(index=x_col, columns=color_col, values=y_col, aggfunc="sum", fill_value=0)
                x_pos = range(len(piv_bar.index))
                n_bars = max(1, len(piv_bar.columns))
                bar_w = 0.78 / n_bars
                for idx_c, col_c in enumerate(piv_bar.columns):
                    offsets = [p + (idx_c - (n_bars - 1) / 2) * bar_w for p in x_pos]
                    ax.bar(offsets, piv_bar[col_c].tolist(), width=bar_w, color=palette[idx_c % len(palette)], label=str(col_c)[:20])
                ax.set_xticks(list(x_pos))
                ax.set_xticklabels([str(i)[:22] for i in piv_bar.index], fontproperties=fp_reg)
                ax.legend(prop=fp_reg, frameon=True)
            else:
                bars = ax.bar(range(len(x_labels)), y_vals, color=primary_hex, width=0.62)
                ax.set_xticks(range(len(x_labels)))
                ax.set_xticklabels([s[:22] for s in x_labels], fontproperties=fp_reg)
                if len(bars) <= 14:
                    for b in bars:
                        h_val = b.get_height()
                        ax.annotate(
                            f"{h_val:,.0f}" if abs(h_val) >= 10 else f"{h_val:,.2f}",
                            xy=(b.get_x() + b.get_width() / 2, h_val),
                            xytext=(0, 3),
                            textcoords="offset points",
                            ha="center",
                            va="bottom",
                            fontsize=7.5,
                            color="#1e293b"
                        )
            ax.grid(axis="y", linestyle="--", alpha=0.35)

        ax.set_title(str(title)[:75], fontproperties=fp_title, pad=12, color="#0f172a")
        if c_type != "Pie / Donut":
            ax.set_xlabel(str(x_col), fontproperties=fp_reg, color="#334155")
            ax.set_ylabel(str(y_col), fontproperties=fp_reg, color="#334155")
            plt.setp(ax.get_xticklabels(), rotation=28, ha="right", fontproperties=fp_reg)
            plt.setp(ax.get_yticklabels(), fontproperties=fp_reg)
            ax.spines["top"].set_visible(False)
            ax.spines["right"].set_visible(False)

        plt.tight_layout()
        buf = io.BytesIO()
        fig.savefig(buf, format="png", dpi=150, bbox_inches="tight")
        plt.close(fig)
        return buf.getvalue()
    except Exception:
        plt.close(fig)
        return b""


def build_chart_spec_from_df(df: pd.DataFrame, title: str, section: str = "Pivot Table") -> dict:
    if df is None or df.empty or len(df.columns) < 2:
        return {}
    num_cols = df.select_dtypes(include="number").columns.tolist()
    if not num_cols:
        return {}
    non_num = [c for c in df.columns if c not in num_cols]
    x_col = non_num[0] if non_num else df.columns[0]
    y_col = num_cols[0]
    c_type = "Line" if any(k in x_col.lower() for k in ["tháng", "month", "date", "ngày", "năm", "quarter", "quý"]) else "Bar"
    return {
        "title": title,
        "section": section,
        "chart_type": c_type,
        "x_col": x_col,
        "y_col": y_col,
        "color_col": None,
        "records": df.head(25).to_dict(orient="records")
    }


# ==============================================================================
# ---------- XUẤT BÁO CÁO WORD & PDF -------------------------------------------
# ==============================================================================
def _clean_md(text: str) -> str:
    cleaned = re.sub(r"\*\*(.*?)\*\*", r"\1", str(text))
    cleaned = re.sub(r"`(.*?)`", r"\1", cleaned)
    cleaned = re.sub(r"[\r\t]+", " ", cleaned)
    return cleaned.strip()


def _soft_wrap_long_tokens(text: str, max_len: int = 45) -> str:
    words = text.split(" ")
    wrapped = []
    for w in words:
        if len(w) > max_len:
            wrapped.append(" ".join(w[i:i + max_len] for i in range(0, len(w), max_len)))
        else:
            wrapped.append(w)
    return " ".join(wrapped)


def _docx_set_cell_shading(cell, fill_hex: str):
    clean_hex = fill_hex.lstrip("#").upper()
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{clean_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def _docx_set_cell_margins(cell, top=120, bottom=120, left=180, right=180):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def _docx_set_box_borders(cell, border_hex: str, left_thick: bool = True):
    clean_hex = border_hex.lstrip("#").upper()
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = OxmlElement("w:tcBorders")
    sides = {
        "top": ("single", "6"),
        "bottom": ("single", "6"),
        "left": ("single", "28" if left_thick else "6"),
        "right": ("single", "6"),
    }
    for side, (val, sz) in sides.items():
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), val)
        el.set(qn("w:sz"), sz)
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), clean_hex)
        tcBorders.append(el)
    tcPr.append(tcBorders)


def _add_docx_section_banner(doc, title: str, palette: dict):
    doc.add_paragraph("")
    tbl = doc.add_table(rows=1, cols=1)
    cell = tbl.rows[0].cells[0]
    _docx_set_cell_shading(cell, palette["primary"])
    _docx_set_box_borders(cell, palette["dark"], left_thick=False)
    _docx_set_cell_margins(cell, top=110, bottom=110, left=180, right=180)
    p = cell.paragraphs[0]
    run = p.add_run(_clean_md(title))
    run.bold = True
    run.font.size = Pt(12)
    run.font.color.rgb = RGBColor(255, 255, 255)
    doc.add_paragraph("")


def _add_docx_colored_box(doc, title: str, lines: list, bg_hex: str, border_hex: str, title_rgb: tuple):
    clean_lines = [_clean_md(x) for x in (lines or []) if _clean_md(x)]
    if not clean_lines:
        return
    tbl = doc.add_table(rows=1, cols=1)
    cell = tbl.rows[0].cells[0]
    _docx_set_cell_shading(cell, bg_hex)
    _docx_set_box_borders(cell, border_hex, left_thick=True)
    _docx_set_cell_margins(cell, top=120, bottom=120, left=200, right=180)

    p0 = cell.paragraphs[0]
    r0 = p0.add_run(_clean_md(title))
    r0.bold = True
    r0.font.size = Pt(11)
    r0.font.color.rgb = RGBColor(*title_rgb)

    for line in clean_lines:
        p = cell.add_paragraph(style="List Bullet")
        r = p.add_run(line)
        r.font.size = Pt(10.2)
        r.font.color.rgb = RGBColor(15, 23, 42)
    doc.add_paragraph("")


def build_docx_report(question: str, r: dict) -> bytes:
    if not HAS_DOCX:
        raise RuntimeError("Thiếu thư viện python-docx trong requirements.txt")

    palette = compute_theme_palette(r.get("theme_hex") or st.session_state.get("theme_primary_hex", "#C8102E"))
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Arial"
    style.font.size = Pt(10.5)

    title_text = r.get("report_title") or "BÁO CÁO PHÂN TÍCH DỮ LIỆU — LA ROHA AGENT (LA ROJA COMPANY)"
    now_str = get_vn_now().strftime("%d/%m/%Y %H:%M:%S (GMT+7)")
    exporter = str(r.get("exporter_name") or "").strip() or "Chưa nhập tên"
    header_lines = [
        "Đơn vị phát triển: La Roja Company — Hệ thống La Roha Agent",
        f"Người xuất báo cáo: {exporter}",
        f"Thời gian xuất báo cáo: {now_str}",
    ]
    if question:
        header_lines.append(f"Nguồn / Phạm vi báo cáo: {_clean_md(question)}")

    _add_docx_colored_box(
        doc,
        title_text,
        header_lines,
        bg_hex=palette["light"],
        border_hex=palette["primary"],
        title_rgb=palette["dark_rgb"]
    )

    if r.get("is_vision"):
        _add_docx_section_banner(doc, "KẾT QUẢ PHÂN TÍCH BIỂU ĐỒ (LA ROHA AGENT)", palette)
        for line in str(r.get("answer", "")).splitlines():
            if line.strip():
                doc.add_paragraph(_clean_md(line))
        buf = io.BytesIO()
        doc.save(buf)
        return buf.getvalue()

    sec_num = 1

    prelim = r.get("preliminary_data")
    if prelim and prelim.get("tables_info"):
        _add_docx_section_banner(doc, f"{sec_num}. ĐỌC DỮ LIỆU & PHÂN TÍCH SƠ BỘ", palette)
        sec_num += 1
        _add_docx_colored_box(
            doc,
            "Tổng quan cấu trúc nguồn dữ liệu",
            [prelim.get("overview", "")] + prelim.get("narrative", []),
            bg_hex=palette["light"],
            border_hex=palette["primary"],
            title_rgb=palette["dark_rgb"]
        )
        if r.get("ai_prelim_summary"):
            _add_docx_colored_box(
                doc,
                "Nhận định sơ bộ ý nghĩa nghiệp vụ",
                [line for line in str(r["ai_prelim_summary"]).splitlines() if line.strip()],
                bg_hex="#F8FAFC",
                border_hex="#475569",
                title_rgb=(30, 41, 59)
            )

        tbl_meta = doc.add_table(rows=1, cols=5)
        tbl_meta.style = "Table Grid"
        headers = ["Tên bảng", "Số hàng", "Số cột", "Ô trống", "Phạm vi thời gian"]
        for idx, h in enumerate(headers):
            c = tbl_meta.rows[0].cells[idx]
            _docx_set_cell_shading(c, palette["primary"])
            run_h = c.paragraphs[0].add_run(h)
            run_h.bold = True
            run_h.font.color.rgb = RGBColor(255, 255, 255)
        for t_info in prelim["tables_info"]:
            rc = tbl_meta.add_row().cells
            rc[0].text = str(t_info["name"])
            rc[1].text = f"{t_info['rows']:,}"
            rc[2].text = str(t_info["cols"])
            rc[3].text = f"{t_info['missing']:,}"
            rc[4].text = str(t_info["date_range"])

    kpi_cards = r.get("kpi_cards") or []
    if kpi_cards:
        _add_docx_section_banner(doc, f"{sec_num}. CHỈ SỐ TỔNG QUÁT POWER BI (KPI CARDS)", palette)
        sec_num += 1
        tbl_kpi = doc.add_table(rows=1, cols=3)
        tbl_kpi.style = "Table Grid"
        for idx, h in enumerate(["Chỉ số KPI", "Giá trị tổng quát", "Ghi chú chi tiết"]):
            c = tbl_kpi.rows[0].cells[idx]
            _docx_set_cell_shading(c, palette["primary"])
            run_h = c.paragraphs[0].add_run(h)
            run_h.bold = True
            run_h.font.color.rgb = RGBColor(255, 255, 255)
        for card in kpi_cards:
            rc = tbl_kpi.add_row().cells
            rc[0].text = _clean_md(card.get("title", ""))
            rc[1].text = _clean_md(card.get("value", ""))
            rc[2].text = _clean_md(card.get("sub", ""))

    chart_specs = [c for c in (r.get("chart_specs") or []) if c and c.get("records")]
    per_chart_issues = r.get("per_chart_issues") or {}
    if chart_specs:
        _add_docx_section_banner(doc, f"{sec_num}. BIỂU ĐỒ ĐƯỢC CHỌN & CHẨN ĐOÁN ISSUES TRỰC TIẾP ({len(chart_specs)} BIỂU ĐỒ)", palette)
        sec_num += 1
        for idx_c, c_spec in enumerate(chart_specs):
            disp_num = idx_c + 1
            png_bytes = build_chart_png(
                c_spec.get("records", []),
                c_spec.get("chart_type", "Bar"),
                c_spec.get("x_col", ""),
                c_spec.get("y_col", ""),
                c_spec.get("color_col"),
                c_spec.get("title", f"Biểu đồ {disp_num}"),
                primary_hex=palette["primary"]
            )
            if png_bytes:
                p_ch = doc.add_paragraph()
                r_ch = p_ch.add_run(f"Biểu đồ {disp_num} [{c_spec.get('section', 'Power BI')}]: {c_spec.get('title', '')}")
                r_ch.bold = True
                r_ch.font.size = Pt(11)
                r_ch.font.color.rgb = RGBColor(*palette["dark_rgb"])
                doc.add_picture(io.BytesIO(png_bytes), width=Inches(6.2))

                c_issues = per_chart_issues.get(idx_c) or []
                if c_issues:
                    iss_lines = [
                        f"[{iss['severity']}] {iss['title']} ({iss['pattern']}): {iss['evidence']}"
                        for iss in c_issues
                    ]
                    has_crit = any(iss["severity"] == "Critical" for iss in c_issues)
                    _add_docx_colored_box(
                        doc,
                        f"Issues phát hiện ngay từ Biểu đồ {disp_num} ({len(c_issues)} cảnh báo)",
                        iss_lines,
                        bg_hex="#FEF2F2" if has_crit else "#FFF7ED",
                        border_hex="#DC2626" if has_crit else "#EA580C",
                        title_rgb=(153, 27, 27) if has_crit else (154, 52, 18)
                    )
                else:
                    _add_docx_colored_box(
                        doc,
                        f"Đánh giá Biểu đồ {disp_num}",
                        ["Không phát hiện đột biến sụt giảm hay rủi ro tập trung bất thường vượt ngưỡng cảnh báo."],
                        bg_hex="#ECFDF5",
                        border_hex="#059669",
                        title_rgb=(6, 95, 70)
                    )

    valid_pivots = [x for x in r.get("primary_analyses", []) if x.get("records")]
    if valid_pivots:
        _add_docx_section_banner(doc, f"{sec_num}. BẢNG SỐ LIỆU PIVOT TABLE ĐƯỢC CHỌN ({len(valid_pivots)} BẢNG)", palette)
        sec_num += 1
        for item in valid_pivots:
            p_pv = doc.add_paragraph()
            r_pv = p_pv.add_run(f"{item['id']} — {item['title']}")
            r_pv.bold = True
            r_pv.font.color.rgb = RGBColor(*palette["dark_rgb"])

            df_p = pd.DataFrame(item["records"]).head(35)
            tbl = doc.add_table(rows=1, cols=len(df_p.columns))
            tbl.style = "Table Grid"
            for c_idx, col_name in enumerate(df_p.columns):
                c = tbl.rows[0].cells[c_idx]
                _docx_set_cell_shading(c, palette["primary"])
                run_c = c.paragraphs[0].add_run(str(col_name))
                run_c.bold = True
                run_c.font.color.rgb = RGBColor(255, 255, 255)
            for _, row_vals in df_p.iterrows():
                row_cells = tbl.add_row().cells
                for c_idx, val in enumerate(row_vals):
                    row_cells[c_idx].text = "" if pd.isna(val) else str(val)

    insights_data = r.get("insights_data")
    coo_data = r.get("coo_data")

    if insights_data or coo_data:
        _add_docx_section_banner(doc, f"{sec_num}. CUSTOMER INSIGHTS, CHIẾN LƯỢC TƯƠNG ỨNG & ĐỘ TỰ TIN", palette)
        sec_num += 1

        if insights_data and insights_data.get("executive_synthesis"):
            _add_docx_colored_box(
                doc,
                "1. Bức tranh toàn cảnh (Executive Synthesis)",
                [insights_data["executive_synthesis"]],
                bg_hex=palette["light"],
                border_hex=palette["primary"],
                title_rgb=palette["dark_rgb"]
            )

        if coo_data and coo_data.get("readiness_summary"):
            _add_docx_colored_box(
                doc,
                "2. Tổng quan Mức độ Sẵn sàng Danh mục Chiến lược (COO Readiness Summary)",
                [coo_data["readiness_summary"]],
                bg_hex="#F8FAFC",
                border_hex="#475569",
                title_rgb=(30, 41, 59)
            )

        paired_list = (coo_data.get("paired_strategies") if coo_data else None) or []
        raw_insights = (insights_data.get("insights") if insights_data else None) or []

        if paired_list:
            for ps in paired_list:
                box_lines = [
                    f"Phát biểu Customer Insight: {ps.get('insight_statement', '')}",
                    f"Độ tự tin (Confidence Level): {ps.get('confidence', '')}",
                    f"Chiến lược Ngắn hạn (Quick-win): {ps.get('short_term_action', '')}",
                    f"Chiến lược Trung / Dài hạn (Long-term): {ps.get('long_term_action', '')}",
                    f"KPI đo lường: {ps.get('kpi_target', '')}",
                    f"Thẩm định Khả thi COO ({ps.get('scores', {}).get('average', 0)}/5.0 — {ps.get('verdict', '')}): {ps.get('impact_effort', '')}",
                    f"Nút thắt & Điều kiện tiên quyết: {ps.get('blocker', '')} | Cần chuẩn bị: {ps.get('prerequisites', '')}",
                    f"Phương án giảm thiểu rủi ro (De-risking / MVP): {ps.get('derisking_plan', '')}"
                ]
                _add_docx_colored_box(
                    doc,
                    f"{ps.get('insight_id', 'Insight')}: {ps.get('insight_title', '')} [{ps.get('insight_priority', '')}] → {ps.get('initiative_name', '')}",
                    box_lines,
                    bg_hex="#F8FAFC",
                    border_hex=palette["primary"],
                    title_rgb=palette["dark_rgb"]
                )
        elif raw_insights:
            for ins in raw_insights:
                box_lines = [
                    f"Loại ma sát: {ins.get('friction_type', '')} | Độ tự tin: {ins.get('confidence', '')}",
                    f"Phát biểu Insight: {ins.get('statement', '')}",
                    f"Hệ quả hành vi: {ins.get('behavioral_consequence', '')}",
                    f"Chiến lược Quick-win (Ngắn hạn): {ins.get('quick_win', '')}",
                    f"Chiến lược Long-term (Dài hạn): {ins.get('long_term', '')}"
                ]
                _add_docx_colored_box(
                    doc,
                    f"{ins.get('id', 'Insight')}: {ins.get('title', '')} [{ins.get('priority', '')}]",
                    box_lines,
                    bg_hex="#F8FAFC",
                    border_hex=palette["primary"],
                    title_rgb=palette["dark_rgb"]
                )

        if paired_list:
            p_sc = doc.add_paragraph()
            r_sc = p_sc.add_run("Bảng Điểm Thẩm định Khả thi 5 Trụ cột (COO Feasibility Scorecard)")
            r_sc.bold = True
            r_sc.font.size = Pt(11)
            r_sc.font.color.rgb = RGBColor(*palette["dark_rgb"])

            tbl_sc = doc.add_table(rows=1, cols=8)
            tbl_sc.style = "Table Grid"
            sc_headers = ["Insight & Sáng kiến", "Kỹ thuật", "Tài chính", "Vận hành", "Nhân sự", "Pháp lý/TT", "Điểm TB", "Phán quyết COO"]
            for idx, h in enumerate(sc_headers):
                c = tbl_sc.rows[0].cells[idx]
                _docx_set_cell_shading(c, palette["primary"])
                run_h = c.paragraphs[0].add_run(h)
                run_h.bold = True
                run_h.font.size = Pt(9)
                run_h.font.color.rgb = RGBColor(255, 255, 255)
            for ps in paired_list:
                sc = ps.get("scores", {})
                rc = tbl_sc.add_row().cells
                rc[0].text = f"{ps.get('insight_id', '')}: {ps.get('initiative_name', '')}"
                rc[1].text = str(sc.get("technical", "-"))
                rc[2].text = str(sc.get("financial", "-"))
                rc[3].text = str(sc.get("operational", "-"))
                rc[4].text = str(sc.get("organizational", "-"))
                rc[5].text = str(sc.get("market_legal", "-"))
                rc[6].text = f"{sc.get('average', '-')}/5"
                rc[7].text = str(ps.get("verdict", ""))

            doc.add_paragraph("")

        if coo_data and coo_data.get("top3_priority"):
            _add_docx_colored_box(
                doc,
                "Khuyến nghị Tái sắp xếp Lộ trình Thực thi (Top 3 Ưu tiên)",
                coo_data["top3_priority"],
                bg_hex="#ECFDF5",
                border_hex="#059669",
                title_rgb=(6, 95, 70)
            )

        if insights_data and insights_data.get("blind_spots"):
            _add_docx_colored_box(
                doc,
                "Điểm mù & Dữ liệu cần đào sâu (Blind Spots & Next Steps)",
                insights_data["blind_spots"],
                bg_hex="#FAF5FF",
                border_hex="#7C3AED",
                title_rgb=(91, 33, 182)
            )

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def build_pdf_report(question: str, r: dict) -> bytes:
    if not HAS_FPDF:
        raise RuntimeError("Thiếu thư viện fpdf2 trong requirements.txt")

    palette = compute_theme_palette(r.get("theme_hex") or st.session_state.get("theme_primary_hex", "#C8102E"))
    pdf = FPDF()
    pdf.set_margins(left=14, top=14, right=14)
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()

    effective_w = pdf.w - pdf.l_margin - pdf.r_margin

    reg_font, bold_font = _find_unicode_fonts()
    if not reg_font:
        raise RuntimeError("Không tìm thấy font Unicode tiếng Việt trên hệ thống.")
    pdf.add_font("UniFont", "", reg_font)
    pdf.add_font("UniFont", "B", bold_font)
    font_family = "UniFont"

    def prepare_txt(text: str) -> str:
        return _soft_wrap_long_tokens(_clean_md(text), max_len=45).strip()

    def write_section_banner(text: str):
        txt = prepare_txt(text)
        if not txt:
            return
        if pdf.get_y() + 14 > pdf.page_break_trigger:
            pdf.add_page()
        pdf.ln(3)
        pdf.set_x(pdf.l_margin)
        pdf.set_fill_color(*palette["primary_rgb"])
        pdf.set_text_color(255, 255, 255)
        pdf.set_font(font_family, "B", 11)
        pdf.multi_cell(effective_w, 8, f"  {txt}", fill=True)
        pdf.set_text_color(15, 23, 42)
        pdf.ln(2)
        pdf.set_x(pdf.l_margin)

    def write_colored_box(title: str, lines: list, fill_rgb: tuple, border_rgb: tuple, title_rgb: tuple):
        clean_lines = [prepare_txt(x) for x in (lines or []) if prepare_txt(x)]
        if not clean_lines:
            return

        est_lines = 2 + sum(max(1, len(ln) // 78 + 1) for ln in clean_lines)
        est_h = est_lines * 5.6 + 8
        if pdf.get_y() + min(est_h, 65) > pdf.page_break_trigger:
            pdf.add_page()

        start_y = pdf.get_y()
        pdf.set_fill_color(*fill_rgb)
        pdf.set_draw_color(*border_rgb)
        pdf.set_line_width(0.4)

        inner_x = pdf.l_margin + 4
        inner_w = effective_w - 7

        pdf.set_xy(inner_x, start_y + 3)
        pdf.set_font(font_family, "B", 10.2)
        pdf.set_text_color(*title_rgb)
        pdf.multi_cell(inner_w, 5.8, prepare_txt(title))

        pdf.set_font(font_family, "", 9.4)
        pdf.set_text_color(15, 23, 42)
        for ln in clean_lines:
            pdf.set_x(inner_x)
            pdf.multi_cell(inner_w, 5.3, f"• {ln}")

        end_y = pdf.get_y() + 3
        box_h = max(10, end_y - start_y)

        pdf.rect(pdf.l_margin, start_y, effective_w, box_h, style="D")
        pdf.set_fill_color(*border_rgb)
        pdf.rect(pdf.l_margin, start_y, 2.2, box_h, style="F")

        pdf.set_y(end_y + 3)
        pdf.set_x(pdf.l_margin)

    def write_body(text, bullet=False):
        txt = prepare_txt(text)
        if not txt:
            return
        pdf.set_x(pdf.l_margin)
        pdf.set_text_color(15, 23, 42)
        pdf.set_font(font_family, "", 9.6)
        prefix = "• " if bullet else ""
        pdf.multi_cell(effective_w, 5.5, prefix + txt)
        pdf.set_x(pdf.l_margin)

    def write_pivot_table(df_p: pd.DataFrame):
        max_cols = min(8, len(df_p.columns))
        df_show = df_p.head(25).iloc[:, :max_cols].copy()
        if len(df_p.columns) > max_cols:
            write_body(f"(Hiển thị {max_cols}/{len(df_p.columns)} cột đầu; tải file Word/Excel để xem đủ toàn bộ cột)")

        cols = [str(c) for c in df_show.columns]
        col_w = effective_w / max(1, len(cols))
        max_chars = max(8, int(col_w / 2.2))

        pdf.set_x(pdf.l_margin)
        pdf.set_font(font_family, "B", 7.8)
        pdf.set_fill_color(*palette["primary_rgb"])
        pdf.set_text_color(255, 255, 255)
        for c in cols:
            label = prepare_txt(c)[:max_chars]
            pdf.cell(col_w, 6.8, label, border=1, fill=True)
        pdf.ln()
        pdf.set_x(pdf.l_margin)

        pdf.set_font(font_family, "", 7.8)
        pdf.set_text_color(15, 23, 42)
        for idx_r, (_, row) in enumerate(df_show.iterrows()):
            pdf.set_x(pdf.l_margin)
            if idx_r % 2 == 1:
                pdf.set_fill_color(*palette["light_rgb"])
                fill_row = True
            else:
                fill_row = False
            for c in df_show.columns:
                val = "" if pd.isna(row[c]) else str(row[c])
                cell_txt = prepare_txt(val)[:max_chars]
                pdf.cell(col_w, 6, cell_txt, border=1, fill=fill_row)
            pdf.ln()
        pdf.ln(2)
        pdf.set_x(pdf.l_margin)

    title_text = r.get("report_title") or "BÁO CÁO PHÂN TÍCH DỮ LIỆU — LA ROHA AGENT (LA ROJA COMPANY)"
    now_str = get_vn_now().strftime("%d/%m/%Y %H:%M:%S (GMT+7)")
    exporter = str(r.get("exporter_name") or "").strip() or "Chưa nhập tên"
    header_lines = [
        "Đơn vị phát triển: La Roja Company — Hệ thống La Roha Agent",
        f"Người xuất báo cáo: {exporter}",
        f"Thời gian xuất báo cáo: {now_str}",
    ]
    if question:
        header_lines.append(f"Nguồn / Phạm vi báo cáo: {question}")

    write_colored_box(
        title_text,
        header_lines,
        fill_rgb=palette["light_rgb"],
        border_rgb=palette["primary_rgb"],
        title_rgb=palette["dark_rgb"]
    )

    if r.get("is_vision"):
        write_section_banner("KẾT QUẢ PHÂN TÍCH BIỂU ĐỒ (LA ROHA AGENT)")
        for line in str(r.get("answer", "")).splitlines():
            if line.strip():
                write_body(line)
        return bytes(pdf.output())

    sec_num = 1

    prelim = r.get("preliminary_data")
    if prelim and prelim.get("tables_info"):
        write_section_banner(f"{sec_num}. ĐỌC DỮ LIỆU & PHÂN TÍCH SƠ BỘ")
        sec_num += 1
        write_colored_box(
            "Tổng quan cấu trúc nguồn dữ liệu",
            [prelim.get("overview", "")] + prelim.get("narrative", []),
            fill_rgb=palette["light_rgb"],
            border_rgb=palette["primary_rgb"],
            title_rgb=palette["dark_rgb"]
        )
        if r.get("ai_prelim_summary"):
            write_colored_box(
                "Nhận định sơ bộ ý nghĩa nghiệp vụ",
                [line for line in str(r["ai_prelim_summary"]).splitlines() if line.strip()],
                fill_rgb=(248, 250, 252),
                border_rgb=(71, 85, 105),
                title_rgb=(30, 41, 59)
            )

    kpi_cards = r.get("kpi_cards") or []
    if kpi_cards:
        write_section_banner(f"{sec_num}. CHỈ SỐ TỔNG QUÁT POWER BI (KPI CARDS)")
        sec_num += 1
        kpi_lines = [
            f"{card.get('title', '')}: {card.get('value', '')}" + (f" ({card.get('sub')})" if card.get("sub") else "")
            for card in kpi_cards
        ]
        write_colored_box(
            "Các chỉ số đo lường chính (KPIs)",
            kpi_lines,
            fill_rgb=palette["light_rgb"],
            border_rgb=palette["primary_rgb"],
            title_rgb=palette["dark_rgb"]
        )

    chart_specs = [c for c in (r.get("chart_specs") or []) if c and c.get("records")]
    per_chart_issues = r.get("per_chart_issues") or {}
    if chart_specs:
        write_section_banner(f"{sec_num}. BIỂU ĐỒ ĐƯỢC CHỌN & CHẨN ĐOÁN ISSUES TRỰC TIẾP ({len(chart_specs)} BIỂU ĐỒ)")
        sec_num += 1
        for idx_c, c_spec in enumerate(chart_specs):
            disp_num = idx_c + 1
            png_bytes = build_chart_png(
                c_spec.get("records", []),
                c_spec.get("chart_type", "Bar"),
                c_spec.get("x_col", ""),
                c_spec.get("y_col", ""),
                c_spec.get("color_col"),
                c_spec.get("title", f"Biểu đồ {disp_num}"),
                primary_hex=palette["primary"]
            )
            if png_bytes:
                img_w = effective_w
                img_h = img_w * 0.50
                if pdf.get_y() + img_h + 14 > pdf.page_break_trigger:
                    pdf.add_page()
                pdf.set_x(pdf.l_margin)
                pdf.set_font(font_family, "B", 10.2)
                pdf.set_text_color(*palette["dark_rgb"])
                pdf.multi_cell(effective_w, 6, prepare_txt(f"Biểu đồ {disp_num} [{c_spec.get('section', 'Power BI')}]: {c_spec.get('title', '')}"))
                pdf.image(io.BytesIO(png_bytes), x=pdf.l_margin, y=pdf.get_y(), w=img_w)
                pdf.set_y(pdf.get_y() + img_h + 3)
                pdf.set_x(pdf.l_margin)

                c_issues = per_chart_issues.get(idx_c) or []
                if c_issues:
                    iss_lines = [
                        f"[{iss['severity']}] {iss['title']} ({iss['pattern']}): {iss['evidence']}"
                        for iss in c_issues
                    ]
                    has_crit = any(iss["severity"] == "Critical" for iss in c_issues)
                    write_colored_box(
                        f"Issues phát hiện ngay từ Biểu đồ {disp_num} ({len(c_issues)} cảnh báo)",
                        iss_lines,
                        fill_rgb=(254, 242, 242) if has_crit else (255, 247, 237),
                        border_rgb=(220, 38, 38) if has_crit else (234, 88, 12),
                        title_rgb=(153, 27, 27) if has_crit else (154, 52, 18)
                    )
                else:
                    write_colored_box(
                        f"Đánh giá Biểu đồ {disp_num}",
                        ["Không phát hiện đột biến sụt giảm hay rủi ro tập trung bất thường vượt ngưỡng cảnh báo."],
                        fill_rgb=(236, 253, 245),
                        border_rgb=(5, 150, 105),
                        title_rgb=(6, 95, 70)
                    )

    valid_pivots = [x for x in r.get("primary_analyses", []) if x.get("records")]
    if valid_pivots:
        write_section_banner(f"{sec_num}. BẢNG SỐ LIỆU PIVOT TABLE ĐƯỢC CHỌN ({len(valid_pivots)} BẢNG)")
        sec_num += 1
        for item in valid_pivots:
            pdf.set_x(pdf.l_margin)
            pdf.set_font(font_family, "B", 10)
            pdf.set_text_color(*palette["dark_rgb"])
            pdf.multi_cell(effective_w, 6, prepare_txt(f"{item['id']} — {item['title']}"))
            write_pivot_table(pd.DataFrame(item["records"]))

    insights_data = r.get("insights_data")
    coo_data = r.get("coo_data")
    if insights_data or coo_data:
        write_section_banner(f"{sec_num}. CUSTOMER INSIGHTS, CHIẾN LƯỢC TƯƠNG ỨNG & ĐỘ TỰ TIN")
        sec_num += 1

        if insights_data and insights_data.get("executive_synthesis"):
            write_colored_box(
                "1. Bức tranh toàn cảnh (Executive Synthesis)",
                [insights_data["executive_synthesis"]],
                fill_rgb=palette["light_rgb"],
                border_rgb=palette["primary_rgb"],
                title_rgb=palette["dark_rgb"]
            )

        if coo_data and coo_data.get("readiness_summary"):
            write_colored_box(
                "2. Tổng quan Mức độ Sẵn sàng Danh mục Chiến lược (COO Readiness)",
                [coo_data["readiness_summary"]],
                fill_rgb=(248, 250, 252),
                border_rgb=(71, 85, 105),
                title_rgb=(30, 41, 59)
            )

        paired_list = (coo_data.get("paired_strategies") if coo_data else None) or []
        raw_insights = (insights_data.get("insights") if insights_data else None) or []

        if paired_list:
            for ps in paired_list:
                box_lines = [
                    f"Phát biểu Customer Insight: {ps.get('insight_statement', '')}",
                    f"Độ tự tin (Confidence Level): {ps.get('confidence', '')}",
                    f"Chiến lược Ngắn hạn (Quick-win): {ps.get('short_term_action', '')}",
                    f"Chiến lược Trung / Dài hạn (Long-term): {ps.get('long_term_action', '')}",
                    f"KPI đo lường: {ps.get('kpi_target', '')}",
                    f"Thẩm định Khả thi COO ({ps.get('scores', {}).get('average', 0)}/5.0 — {ps.get('verdict', '')}): {ps.get('impact_effort', '')}",
                    f"Nút thắt & Điều kiện tiên quyết: {ps.get('blocker', '')} | Cần chuẩn bị: {ps.get('prerequisites', '')}",
                    f"Phương án giảm thiểu rủi ro (De-risking / MVP): {ps.get('derisking_plan', '')}"
                ]
                write_colored_box(
                    f"{ps.get('insight_id', 'Insight')}: {ps.get('insight_title', '')} [{ps.get('insight_priority', '')}] -> {ps.get('initiative_name', '')}",
                    box_lines,
                    fill_rgb=(248, 250, 252),
                    border_rgb=palette["primary_rgb"],
                    title_rgb=palette["dark_rgb"]
                )

            sc_rows = []
            for ps in paired_list:
                sc = ps.get("scores", {})
                sc_rows.append({
                    "Insight/Sáng kiến": f"{ps.get('insight_id', '')}: {ps.get('initiative_name', '')[:28]}",
                    "KT": sc.get("technical", "-"),
                    "TC": sc.get("financial", "-"),
                    "VH": sc.get("operational", "-"),
                    "NS": sc.get("organizational", "-"),
                    "PL": sc.get("market_legal", "-"),
                    "TB": f"{sc.get('average', '-')}/5",
                    "Phán quyết": str(ps.get("verdict", ""))[:18]
                })
            write_body("Bảng Điểm Thẩm định Khả thi 5 Trụ cột (KT: Kỹ thuật | TC: Tài chính | VH: Vận hành | NS: Nhân sự | PL: Pháp lý/Thị trường):")
            write_pivot_table(pd.DataFrame(sc_rows))

        elif raw_insights:
            for ins in raw_insights:
                box_lines = [
                    f"Loại ma sát: {ins.get('friction_type', '')} | Độ tự tin: {ins.get('confidence', '')}",
                    f"Phát biểu Insight: {ins.get('statement', '')}",
                    f"Hệ quả hành vi: {ins.get('behavioral_consequence', '')}",
                    f"Chiến lược Quick-win (Ngắn hạn): {ins.get('quick_win', '')}",
                    f"Chiến lược Long-term (Dài hạn): {ins.get('long_term', '')}"
                ]
                write_colored_box(
                    f"{ins.get('id', 'Insight')}: {ins.get('title', '')} [{ins.get('priority', '')}]",
                    box_lines,
                    fill_rgb=(248, 250, 252),
                    border_rgb=palette["primary_rgb"],
                    title_rgb=palette["dark_rgb"]
                )

        if coo_data and coo_data.get("top3_priority"):
            write_colored_box(
                "Khuyến nghị Tái sắp xếp Lộ trình Thực thi (Top 3 Ưu tiên)",
                coo_data["top3_priority"],
                fill_rgb=(236, 253, 245),
                border_rgb=(5, 150, 105),
                title_rgb=(6, 95, 70)
            )

        if insights_data and insights_data.get("blind_spots"):
            write_colored_box(
                "Điểm mù & Dữ liệu cần đào sâu (Blind Spots & Next Steps)",
                insights_data["blind_spots"],
                fill_rgb=(250, 245, 255),
                border_rgb=(124, 58, 237),
                title_rgb=(91, 33, 182)
            )

    return bytes(pdf.output())


def build_pivot_excel_bytes(sheets_dict: dict) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for s_name, df in sheets_dict.items():
            safe_name = re.sub(r"[\[\]\:\*\?\/\\]", "_", str(s_name))[:31] or "Pivot"
            df.to_excel(writer, sheet_name=safe_name, index=False)
    return output.getvalue()


# ==============================================================================
# ---------- QUẢN LÝ PHIÊN CHAT ------------------------------------------------
# ==============================================================================
def create_chat():
    cid = str(uuid.uuid4())
    st.session_state.chats[cid] = {"title": "New chat", "messages": []}
    st.session_state.current_chat_id = cid


def delete_chat(cid):
    if cid in st.session_state.chats:
        del st.session_state.chats[cid]
    if not st.session_state.chats:
        create_chat()
    elif st.session_state.current_chat_id == cid:
        st.session_state.current_chat_id = next(reversed(st.session_state.chats))


if "chats" not in st.session_state:
    st.session_state.chats = {}
if "current_chat_id" not in st.session_state or st.session_state.current_chat_id not in st.session_state.chats:
    create_chat()
for k_name in ["api_key_query", "api_key_insight", "api_key_strategy"]:
    if k_name not in st.session_state:
        st.session_state[k_name] = ""


# ==============================================================================
# ---------- SIDEBAR: LA ROJA COMPANY + 2 NÚT NGANG (MÀU TÙY CHỈNH & CHAT MỚI) --
# ==============================================================================
with st.sidebar:
    st.markdown(
        f"""
        <div style="display:flex; align-items:center; gap:10px; padding-bottom:4px;">
            <img src="{SPAIN_LOGO_URI}" style="width:34px; height:38px; object-fit:contain;" alt="La Roja"/>
            <span style="font-size:1.18rem; font-weight:800; color:{PALETTE['dark']};">La Roja Company</span>
        </div>
        """,
        unsafe_allow_html=True
    )
    st.markdown("---")

    # 2 NÚT NẰM NGANG NHAU: TRÁI = CHỌN MÃ MÀU TÙY CHỈNH | PHẢI = CHAT MỚI (MÀU ĐỎ)
    col_sb_color, col_sb_new = st.columns([1.0, 1.15])
    with col_sb_color:
        picked_hex = st.color_picker(
            "🎨 Chọn màu",
            value=st.session_state["theme_primary_hex"],
            key="sidebar_color_picker",
            help="Chọn mã màu tùy chỉnh cho giao diện & báo cáo"
        )
        if picked_hex.lower() != st.session_state["theme_primary_hex"].lower():
            st.session_state["theme_primary_hex"] = picked_hex
            st.rerun()

    with col_sb_new:
        st.markdown("<div style='height: 27px;'></div>", unsafe_allow_html=True)
        if st.button("➕ Chat mới", type="primary", use_container_width=True):
            create_chat()
            st.rerun()

    st.markdown("---")
    st.markdown("💬 **Chats**")
    for cid, chat in reversed(list(st.session_state.chats.items())):
        a, b = st.columns([0.82, 0.18])
        current_chat = (cid == st.session_state.current_chat_id)
        with a:
            if st.button(("● " if current_chat else "") + chat["title"], key=f"open_{cid}", use_container_width=True):
                st.session_state.current_chat_id = cid
                st.rerun()
        with b:
            if st.button("🗑️", key=f"del_{cid}", use_container_width=True):
                delete_chat(cid)
                st.rerun()

current = st.session_state.chats[st.session_state.current_chat_id]
history = current["messages"]


# ==============================================================================
# ---------- UI HELPERS (KPI CARDS + ISSUE CARDS + INSIGHT/COO CARDS) ----------
# ==============================================================================
def _fmt_kpi_num(val) -> str:
    try:
        v = float(val)
        if abs(v) >= 1_000_000_000:
            return f"{v / 1_000_000_000:,.2f}B"
        if abs(v) >= 1_000_000:
            return f"{v / 1_000_000:,.2f}M"
        if v.is_integer():
            return f"{int(v):,}"
        return f"{v:,.2f}"
    except Exception:
        return str(val)


def compute_powerbi_kpi_cards(df: pd.DataFrame, primary_num_col: str = None, cat_col: str = None) -> list:
    if df is None or df.empty:
        return []

    num_cols = [c for c in df.select_dtypes(include="number").columns if not _is_id_like(c)]
    if not num_cols:
        num_cols = df.select_dtypes(include="number").columns.tolist()

    metric_col = primary_num_col if (primary_num_col in num_cols) else (num_cols[0] if num_cols else None)
    cards = [
        {
            "title": "📦 Tổng số dòng (Records)",
            "value": f"{len(df):,}",
            "sub": f"{len(df.columns)} trường dữ liệu"
        }
    ]

    if metric_col:
        s_valid = pd.to_numeric(df[metric_col], errors="coerce").dropna()
        total_val = s_valid.sum() if not s_valid.empty else 0
        avg_val = s_valid.mean() if not s_valid.empty else 0
        max_val = s_valid.max() if not s_valid.empty else 0

        cards.append({
            "title": f"💰 Tổng {metric_col}",
            "value": _fmt_kpi_num(total_val),
            "sub": f"Chính xác: {total_val:,.2f}"
        })
        cards.append({
            "title": f"📊 Trung bình {metric_col}",
            "value": _fmt_kpi_num(avg_val),
            "sub": f"Cao nhất: {_fmt_kpi_num(max_val)}"
        })
        if cat_col and cat_col in df.columns and not df[cat_col].dropna().empty:
            top_grp = df.groupby(cat_col)[metric_col].sum().sort_values(ascending=False)
            top_name = str(top_grp.index[0])
            cards.append({
                "title": f"🏆 Nhóm dẫn đầu ({cat_col})",
                "value": top_name,
                "sub": f"Đạt: {_fmt_kpi_num(top_grp.iloc[0])}"
            })
        else:
            cards.append({
                "title": f"🚀 Giá trị cao nhất ({metric_col})",
                "value": _fmt_kpi_num(max_val),
                "sub": f"Số mẫu hợp lệ: {len(s_valid):,}"
            })
    else:
        non_num = df.columns.tolist()
        first_c = non_num[0]
        top_mode = df[first_c].mode().iloc[0] if not df[first_c].mode().empty else "N/A"
        cards.append({
            "title": "📋 Tổng số cột dữ liệu",
            "value": f"{len(non_num)}",
            "sub": "Dữ liệu phân loại / văn bản"
        })
        cards.append({
            "title": f"🏷️ Số nhóm ({first_c})",
            "value": f"{df[first_c].nunique():,}",
            "sub": "Giá trị phân biệt"
        })
        cards.append({
            "title": f"🏆 Phổ biến nhất ({first_c})",
            "value": str(top_mode),
            "sub": "Xuất hiện nhiều nhất"
        })

    return cards


def render_powerbi_kpi_cards(cards: list):
    if not cards:
        return
    cols = st.columns(len(cards))
    for col_box, card in zip(cols, cards):
        t_safe = html.escape(str(card.get("title", "")))
        v_safe = html.escape(str(card.get("value", "")))
        s_safe = html.escape(str(card.get("sub", "")))
        sub_html = f"<div class='pbi-kpi-sub'>{s_safe}</div>" if s_safe else ""
        with col_box:
            st.markdown(
                f"""
                <div class="pbi-kpi-card">
                    <div class="pbi-kpi-title">{t_safe}</div>
                    <div class="pbi-kpi-value">{v_safe}</div>
                    {sub_html}
                </div>
                """,
                unsafe_allow_html=True
            )


def render_issue_cards_ui(issues_list: list):
    if not issues_list:
        st.success("✅ Không phát hiện bất thường nghiêm trọng vượt ngưỡng định lượng trên biểu đồ này.")
        return
    for iss in issues_list:
        sev = iss.get("severity", "Medium")
        css_cls = "issue-critical" if sev == "Critical" else ("issue-high" if sev == "High" else "issue-medium")
        badge = "🔴 CRITICAL" if sev == "Critical" else ("🟠 HIGH" if sev == "High" else "🟡 MEDIUM")
        t_safe = html.escape(str(iss.get("title", "")))
        p_safe = html.escape(str(iss.get("pattern", "")))
        e_safe = html.escape(str(iss.get("evidence", "")))
        st.markdown(
            f"""
            <div class="issue-card {css_cls}">
                <div style="font-weight:700; font-size:0.96rem; color:#0f172a; margin-bottom:4px;">
                    {badge} — {t_safe}
                </div>
                <div style="font-size:0.82rem; font-weight:600; color:#475569; margin-bottom:4px;">
                    Dấu hiệu: {p_safe}
                </div>
                <div style="font-size:0.90rem; color:#1e293b;">
                    <strong>Bằng chứng dữ liệu (Fact):</strong> {e_safe}
                </div>
            </div>
            """,
            unsafe_allow_html=True
        )


def render_customer_insights_ui(insights_res: dict):
    if not insights_res:
        return
    st.info(f"**⚙️ Phương thức xử lý:** {insights_res.get('mode_used', '')} | **🕒 Thời gian:** {insights_res.get('generated_at', '')}")
    st.markdown("#### 1️⃣ Bức tranh toàn cảnh (Executive Synthesis)")
    st.success(insights_res.get("executive_synthesis", ""))

    st.markdown("#### 2️⃣ Phân tích Chuyên sâu từng Cụm Customer Insight")
    for ins in insights_res.get("insights") or []:
        with st.container(border=True):
            st.markdown(f"### 💡 {ins.get('id', 'Insight')}: {ins.get('title', '')}")
            st.markdown(
                f"**Mức độ ưu tiên:** `{ins.get('priority', '')}` | "
                f"**Loại ma sát:** `{ins.get('friction_type', '')}` | "
                f"**Độ tự tin:** `{ins.get('confidence', '')}`"
            )
            st.markdown("**📌 Các Issues đại diện (Evidence):**")
            for ev in ins.get("evidence") or []:
                st.markdown(f"- {ev}")
            st.markdown(f"> **Phát biểu Insight (Insight Statement):** *\"{ins.get('statement', '')}\"*")
            st.markdown(f"- **Hệ quả hành vi (Behavioral Consequence):** {ins.get('behavioral_consequence', '')}")
            c_q, c_l = st.columns(2)
            with c_q:
                st.markdown(f"- **⚡ Quick-win (Ngắn hạn):** {ins.get('quick_win', '')}")
            with c_l:
                st.markdown(f"- **🏗️ Long-term (Dài hạn):** {ins.get('long_term', '')}")

    st.markdown("#### 3️⃣ Điểm mù & Dữ liệu cần đào sâu (Blind Spots & Next Steps)")
    for bs in insights_res.get("blind_spots") or []:
        st.markdown(f"- {bs}")


def render_coo_strategy_ui(coo_res: dict):
    if not coo_res:
        return
    st.info(f"**⚙️ Phương thức xử lý:** {coo_res.get('mode_used', '')} | **🕒 Thời gian:** {coo_res.get('generated_at', '')}")
    st.markdown("#### 1️⃣ Tổng quan Mức độ Sẵn sàng (Portfolio Readiness Summary)")
    st.success(coo_res.get("readiness_summary", ""))

    paired_list = coo_res.get("paired_strategies") or []
    st.markdown("#### 2️⃣ Chiến lược & Độ tự tin đi kèm từng Customer Insight tương ứng")
    for ps in paired_list:
        sc = ps.get("scores", {})
        verdict = ps.get("verdict", "")
        with st.container(border=True):
            st.markdown(f"### 🎯 {ps.get('insight_id', '')}: {ps.get('insight_title', '')} `{ps.get('insight_priority', '')}`")
            st.caption(f"Phát biểu Insight gốc: \"{ps.get('insight_statement', '')}\"")
            st.markdown(f"**🔒 Độ tự tin (Confidence Level):** {ps.get('confidence', '')}")
            st.markdown("---")
            st.markdown(f"#### 🚀 {ps.get('initiative_name', '')} — Phán quyết COO: **`{verdict}`** (Điểm TB: **{sc.get('average', 0)}/5.0**)")
            st.markdown(f"**Ma trận Tác động – Nỗ lực:** `{ps.get('impact_effort', '')}` | **KPI Mục tiêu:** {ps.get('kpi_target', '')}")
            c_st, c_lt = st.columns(2)
            with c_st:
                st.markdown(f"- **⚡ Chiến lược Ngắn hạn (Quick-win):** {ps.get('short_term_action', '')}")
            with c_lt:
                st.markdown(f"- **🏗️ Chiến lược Trung / Dài hạn (Long-term):** {ps.get('long_term_action', '')}")

            st.markdown(
                f"- **Điểm 5 trụ cột:** Kỹ thuật `{sc.get('technical', '-')}/5` | Tài chính `{sc.get('financial', '-')}/5` | "
                f"Vận hành `{sc.get('operational', '-')}/5` | Nhân sự `{sc.get('organizational', '-')}/5` | Pháp lý/TT `{sc.get('market_legal', '-')}/5`"
            )
            st.markdown(f"- **🚧 Nút thắt chính (Blocker):** {ps.get('blocker', '')}")
            st.markdown(f"- **✅ Điều kiện tiên quyết (Prerequisites):** {ps.get('prerequisites', '')}")
            st.markdown(f"- **🛡️ Phương án giảm thiểu rủi ro (De-risking / MVP):** {ps.get('derisking_plan', '')}")
            st.caption(f"*{ps.get('assumption_note', '')}*")

    if paired_list:
        st.markdown("#### 3️⃣ Bảng Điểm Thẩm định Khả thi 5 Trụ cột (COO Feasibility Scorecard)")
        sc_table_rows = []
        for ps in paired_list:
            sc = ps.get("scores", {})
            sc_table_rows.append({
                "Insight Gốc": f"{ps.get('insight_id', '')} ({ps.get('insight_priority', '')})",
                "Tên Sáng kiến": ps.get("initiative_name", ""),
                "Độ tự tin": ps.get("confidence", "").split("—")[0].strip(),
                "Kỹ thuật": sc.get("technical", "-"),
                "Tài chính": sc.get("financial", "-"),
                "Vận hành": sc.get("operational", "-"),
                "Nhân sự": sc.get("organizational", "-"),
                "Pháp lý/TT": sc.get("market_legal", "-"),
                "Điểm TB (/5)": sc.get("average", "-"),
                "Phán quyết (Verdict)": ps.get("verdict", "")
            })
        st.dataframe(pd.DataFrame(sc_table_rows), use_container_width=True, hide_index=True)

    st.markdown("#### 4️⃣ Khuyến nghị Tái sắp xếp Lộ trình Thực thi (Top 3 Ưu tiên)")
    for item_p in coo_res.get("top3_priority") or []:
        st.markdown(f"- {item_p}")


def render_export_buttons(question, r, key_prefix):
    col_doc, col_pdf, col_xlsx, _ = st.columns([1.25, 1.25, 1.25, 1.25])
    ts_tag = get_vn_now().strftime("%Y%m%d_%H%M")
    with col_doc:
        if HAS_DOCX:
            try:
                docx_bytes = build_docx_report(question, r)
                st.download_button(
                    label="📄 Xuất Word (.docx)",
                    data=docx_bytes,
                    file_name=f"LaRoha_BaoCao_{ts_tag}.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    key=f"{key_prefix}_dl_docx",
                    use_container_width=True
                )
            except Exception as e:
                st.caption(f"Lỗi tạo Word: {e}")
        else:
            st.caption("⚠️ Thêm `python-docx` vào `requirements.txt`.")

    with col_pdf:
        if HAS_FPDF:
            try:
                pdf_bytes = build_pdf_report(question, r)
                st.download_button(
                    label="📕 Xuất PDF (.pdf)",
                    data=pdf_bytes,
                    file_name=f"LaRoha_BaoCao_{ts_tag}.pdf",
                    mime="application/pdf",
                    key=f"{key_prefix}_dl_pdf",
                    use_container_width=True
                )
            except Exception as e:
                st.caption(f"Lỗi tạo PDF: {e}")
        else:
            st.caption("⚠️ Thêm `fpdf2` vào `requirements.txt`.")

    with col_xlsx:
        valid_pivots = {
            f"{x['id']}_{x['title'][:20]}": pd.DataFrame(x["records"])
            for x in r.get("primary_analyses", []) if x.get("records")
        }
        if valid_pivots:
            st.download_button(
                label="📊 Xuất Excel (.xlsx)",
                data=build_pivot_excel_bytes(valid_pivots),
                file_name=f"LaRoha_Pivot_{ts_tag}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=f"{key_prefix}_dl_xlsx",
                use_container_width=True
            )


def render_chat_report(r, key_prefix, question=""):
    if r.get("error"):
        st.error(r["answer"])
        return

    if r.get("is_vision"):
        st.success("👁️ La Roha Agent đã hoàn tất phân tích biểu đồ.")
        render_export_buttons(question, r, key_prefix)
        st.markdown(r["answer"])
        return

    st.success(f"⚡ Hoàn tất truy vấn ({r.get('used_key', 'AI')}).")
    st.markdown(r["answer"])
    for item in r.get("primary_analyses", []):
        df_item = pd.DataFrame(item.get("records", []))
        if not df_item.empty:
            st.markdown(f"**{item['id']} — {item['title']}**")
            st.dataframe(df_item, use_container_width=True, hide_index=True)
    if r.get("deep_markdown"):
        st.markdown("---")
        st.markdown(r["deep_markdown"])


def render_message(m, msg_index, prev_question=""):
    with st.chat_message(m["role"]):
        if m["role"] == "user":
            if m.get("image"):
                try:
                    img_bytes = base64.b64decode(m["image"])
                    st.image(img_bytes, width=400)
                except Exception:
                    pass
            st.markdown(m["content"])
        elif m.get("result"):
            render_chat_report(m["result"], key_prefix=f"msg_{msg_index}", question=prev_question)
        else:
            st.markdown(m.get("content", ""))


# ==============================================================================
# ---------- THANH TIÊU ĐỀ "LA ROHA AGENT" + ICON TẢI FILE & BACKUP JSON -------
# ==============================================================================
col_brand, col_icon_data, col_icon_json = st.columns([4.8, 0.7, 0.7])

with col_brand:
    st.markdown(
        f"""
        <div class="laroha-header-wrap">
            <img class="laroha-header-logo" src="{SPAIN_LOGO_URI}" alt="La Roha 2 Stars"/>
            <div>
                <h1 class="laroha-header-title">La Roha Agent</h1>
                <div class="laroha-header-sub">Phát triển bởi: <strong>La Roja Company</strong></div>
            </div>
        </div>
        """,
        unsafe_allow_html=True
    )

with col_icon_data:
    st.markdown("<div style='height: 12px;'></div>", unsafe_allow_html=True)
    if hasattr(st, "popover"):
        with st.popover("📂", help="Tải lên file dữ liệu Excel / CSV", use_container_width=True):
            st.markdown("📂 **Tải lên dữ liệu (Excel / CSV)**")
            uploaded_dataset = st.file_uploader(
                "Chọn file Excel (.xlsx, .xls) hoặc CSV:",
                type=["xlsx", "xls", "csv"],
                key="top_icon_dataset_uploader"
            )
    else:
        with st.expander("📂"):
            uploaded_dataset = st.file_uploader(
                "Chọn file Excel (.xlsx, .xls) hoặc CSV:",
                type=["xlsx", "xls", "csv"],
                key="top_icon_dataset_uploader"
            )

with col_icon_json:
    st.markdown("<div style='height: 12px;'></div>", unsafe_allow_html=True)
    if hasattr(st, "popover"):
        with st.popover("💾", help="Sao lưu & Khôi phục lịch sử Chat JSON", use_container_width=True):
            st.markdown("💾 **Sao lưu & Khôi phục Chat JSON**")
            export_json = json.dumps(st.session_state.chats, ensure_ascii=False, indent=2, default=str)
            st.download_button(
                label="📥 Tải file Backup JSON",
                data=export_json,
                file_name="laroha_chat_backup.json",
                mime="application/json",
                use_container_width=True
            )
            uploaded_backup = st.file_uploader("📂 Khôi phục từ file JSON:", type=["json"], key="top_icon_json_restore")
            if uploaded_backup is not None:
                try:
                    loaded_data = json.load(uploaded_backup)
                    if loaded_data and isinstance(loaded_data, dict):
                        if st.session_state.chats != loaded_data:
                            st.session_state.chats = loaded_data
                            st.session_state.current_chat_id = list(loaded_data.keys())[-1]
                            st.success("✅ Đã khôi phục lịch sử chat!")
                            st.rerun()
                except Exception as e:
                    st.error(f"File backup không hợp lệ: {e}")
    else:
        with st.expander("💾"):
            export_json = json.dumps(st.session_state.chats, ensure_ascii=False, indent=2, default=str)
            st.download_button(
                label="📥 Tải file Backup JSON",
                data=export_json,
                file_name="laroha_chat_backup.json",
                mime="application/json",
                use_container_width=True
            )

# Xử lý dữ liệu tải lên kèm màn hình chờ kiểu CH Play
loader_slot = st.empty()

if uploaded_dataset is not None:
    raw_file_bytes = uploaded_dataset.getvalue()
    dataset_sig = hashlib.sha256(raw_file_bytes).hexdigest()[:16]
    dataset_label = uploaded_dataset.name

    is_new_upload = (st.session_state.get("last_loaded_sig") != dataset_sig)
    if is_new_upload:
        render_chplay_loader(
            loader_slot,
            title_text=f"Đang tải & phân tích: {dataset_label}",
            sub_text="Đang khởi tạo mô hình dữ liệu La Roha..."
        )
    active_tables = parse_uploaded_file(raw_file_bytes, dataset_label)
    if is_new_upload:
        time.sleep(0.85)
        st.session_state["last_loaded_sig"] = dataset_sig
        loader_slot.empty()
    st.caption(f"📊 Nguồn dữ liệu đang mở: **{dataset_label}** ({len(active_tables)} bảng) — Bấm biểu tượng **📂** góc trên phải để đổi file.")
else:
    active_tables = load_default_sqlite_tables()
    dataset_label = "Database mặc định"
    dataset_sig = "default_sqlite_db"
    if active_tables:
        st.caption(f"🗄️ Nguồn dữ liệu mặc định ({len(active_tables)} bảng) — Bấm biểu tượng **📂** góc trên phải để tải file Excel/CSV.")

st.markdown(
    "Quy trình 8 bước độc lập: **1. Sơ bộ** $\\rightarrow$ **2. Power BI** $\\rightarrow$ **3. Pivot Table** $\\rightarrow$ "
    "**4. Issues (0 API)** $\\rightarrow$ **5. Customer Insights** $\\rightarrow$ **6. Chiến lược & Thẩm định COO** $\\rightarrow$ "
    "**7. Xuất Word/PDF** $\\rightarrow$ **8. Chat AI**"
)

if not active_tables:
    st.info("⬆️ Hãy bấm vào biểu tượng **📂** ở góc trên bên phải giao diện để tải lên file **Excel (.xlsx, .xls)** hoặc **CSV**.")
    st.stop()

charts_store_key = f"saved_charts_{dataset_sig}"
pivots_store_key = f"saved_pivots_{dataset_sig}"
if charts_store_key not in st.session_state:
    st.session_state[charts_store_key] = {}
if pivots_store_key not in st.session_state:
    st.session_state[pivots_store_key] = {}

prelim_info = analyze_preliminary_data(active_tables, dataset_label)
instant_pivots = generate_instant_pivots(active_tables)
insights_state_key = f"insights_res_{dataset_sig}"
coo_state_key = f"coo_res_{dataset_sig}"
primary_color = PALETTE["primary"]

tab1, tab2, tab3, tab4, tab5, tab6, tab7, tab8 = st.tabs([
    "📋 1. Dữ liệu & Sơ bộ",
    "📊 2. Power BI Visuals",
    "🧮 3. Pivot Table",
    "⚠️ 4. Issues (Python 0 API)",
    "🧠 5. Customer Insights",
    "🎯 6. Chiến lược & COO",
    "📄 7. Xuất Word / PDF",
    "🤖 8. Trợ lý AI Chat"
])

# ==============================================================================
# TAB 1: ĐỌC DỮ LIỆU & PHÂN TÍCH SƠ BỘ
# ==============================================================================
with tab1:
    st.subheader("📋 Đọc dữ liệu & Phân tích sơ bộ cấu trúc")
    st.info(prelim_info["overview"])

    file_overview_cards = [
        {"title": "📁 Tên nguồn dữ liệu", "value": dataset_label, "sub": f"{len(active_tables)} bảng / sheet"},
        {"title": "📏 Tổng số hàng (Rows)", "value": f"{prelim_info['total_rows']:,}", "sub": "Tổng số bản ghi dữ liệu"},
        {"title": "📐 Tổng số cột (Columns)", "value": f"{prelim_info['total_cols']}", "sub": "Tổng số trường thuộc tính"},
        {"title": "🧮 Khả năng xoay Pivot", "value": f"{len(instant_pivots)} bảng gợi ý", "sub": "Sẵn sàng ở Tab 3"}
    ]
    render_powerbi_kpi_cards(file_overview_cards)
    st.markdown("")

    st.markdown("### 📝 Dữ liệu này cho biết điều gì?")
    for line in prelim_info["narrative"]:
        st.markdown(f"- {line}")

    ai_prelim_key = f"ai_prelim_{dataset_sig}"
    if st.session_state.get(ai_prelim_key):
        st.success(f"**🧠 Nhận định ngữ cảnh dữ liệu:**\n\n{st.session_state[ai_prelim_key]}")
    else:
        if st.button("✨ Tóm tắt ý nghĩa nghiệp vụ của bộ dữ liệu này", key=f"btn_{ai_prelim_key}"):
            if not has_any_api_key():
                st.session_state[ai_prelim_key] = (
                    f"Bộ dữ liệu **{dataset_label}** gồm {len(active_tables)} bảng với {prelim_info['total_rows']:,} bản ghi. "
                    "Bạn có thể chuyển ngay sang Tab 2 (Power BI) và Tab 3 (Pivot Table) để dựng biểu đồ và quét Issues tự động."
                )
                st.rerun()
            else:
                with st.spinner("Đang đọc cấu trúc dữ liệu..."):
                    try:
                        schema_txt = build_schema_description(active_tables)
                        prompt_prelim = (
                            f"{SENIOR_ANALYST_INSTRUCTIONS}\n\n"
                            "Dựa trên cấu trúc các bảng và dòng mẫu sau, hãy tóm tắt ngắn gọn trong 4-5 gạch đầu dòng tiếng Việt có dấu đầy đủ: "
                            "bộ dữ liệu này thuộc lĩnh vực gì, cho biết những thông tin gì quan trọng, và gợi ý 3 góc nhìn phân tích rủi ro/giá trị nhất.\n\n"
                            f"{schema_txt}"
                        )
                        summary_txt, _ = ask_llm(prompt_prelim, role="query")
                        st.session_state[ai_prelim_key] = summary_txt
                        st.rerun()
                    except Exception:
                        st.session_state[ai_prelim_key] = (
                            f"Bộ dữ liệu **{dataset_label}** gồm {len(active_tables)} bảng với {prelim_info['total_rows']:,} bản ghi, "
                            "sẵn sàng trực quan hóa Power BI và phân tích chuyên sâu."
                        )
                        st.rerun()

    st.markdown("---")
    st.markdown("### 🔍 Chi tiết từng bảng & Cấu trúc các cột")
    for t_info in prelim_info["tables_info"]:
        with st.expander(f"Bảng `{t_info['name']}` — {t_info['rows']:,} hàng × {t_info['cols']} cột", expanded=True):
            c_left, c_right = st.columns([1.1, 1.4])
            with c_left:
                st.markdown("**Phân loại vai trò các cột:**")
                st.dataframe(pd.DataFrame(t_info["col_details"]), use_container_width=True, hide_index=True)
            with c_right:
                st.markdown("**Xem trước 20 dòng dữ liệu đầu tiên:**")
                st.dataframe(active_tables[t_info["name"]].head(20), use_container_width=True, hide_index=True)

# ==============================================================================
# TAB 2: POWER BI VISUALS (ĐÃ SỬA LỖI TRÙNG CỘT X/Y)
# ==============================================================================
with tab2:
    st.markdown('<div class="section-banner">📊 POWER BI VISUALS & KPI CARDS (TÁCH RIÊNG)</div>', unsafe_allow_html=True)
    st.caption("Mỗi khi bạn đổi Trục X, Trục Y, Phân màu hoặc Loại biểu đồ, hệ thống sẽ tạo một khung tick chọn riêng biệt để bạn lưu nhiều biểu đồ khác nhau vào báo cáo mà không bị ghi đè.")

    raw_sources = {tbl_name: df_raw for tbl_name, df_raw in active_tables.items() if not df_raw.empty}
    top_bar_c1, top_bar_c2 = st.columns([2, 1])
    with top_bar_c1:
        pbi_tbl_name = st.selectbox("Nguồn dữ liệu cho Power BI:", list(raw_sources.keys()), key=f"pbi_tbl_{dataset_sig}")
    with top_bar_c2:
        num_pbi_charts = st.selectbox("Số khung thiết kế biểu đồ hiển thị cùng lúc:", [1, 2, 3, 4], index=1, key=f"pbi_cnt_{dataset_sig}")

    df_pbi_base = raw_sources[pbi_tbl_name].loc[:, ~raw_sources[pbi_tbl_name].columns.duplicated()].copy()
    kpi_cards_now = compute_powerbi_kpi_cards(df_pbi_base)
    st.session_state["latest_kpi_cards"] = kpi_cards_now
    render_powerbi_kpi_cards(kpi_cards_now)
    st.markdown("")

    num_cols = df_pbi_base.select_dtypes(include="number").columns.tolist()
    all_cols = df_pbi_base.columns.tolist()
    cat_cols = [c for c in all_cols if c not in num_cols]

    for c_idx in range(int(num_pbi_charts)):
        with st.container(border=True):
            st.markdown(f"#### 📈 Khung thiết kế Biểu đồ Power BI #{c_idx + 1}")
            if not num_cols:
                st.warning("Bảng này không có cột số để vẽ biểu đồ Power BI.")
                continue

            col_g, col_ctrl = st.columns([3, 1.15])
            with col_ctrl:
                default_x_idx = (c_idx % len(cat_cols)) if cat_cols else 0
                default_x_col = cat_cols[default_x_idx] if cat_cols else all_cols[0]
                default_y_idx = c_idx % len(num_cols)

                chart_type = st.selectbox(
                    "Loại biểu đồ",
                    ["Bar", "Line", "Area", "Pie / Donut", "Scatter"],
                    index=0 if c_idx == 0 else (1 if any(k in default_x_col.lower() for k in ["date", "month", "ngay", "thang"]) else 0),
                    key=f"pbi_type_{dataset_sig}_{c_idx}"
                )
                x_col = st.selectbox(
                    "Trục X / Nhóm",
                    all_cols,
                    index=all_cols.index(default_x_col),
                    key=f"pbi_x_{dataset_sig}_{c_idx}"
                )
                y_col = st.selectbox(
                    "Trục Y / Giá trị",
                    num_cols,
                    index=default_y_idx,
                    key=f"pbi_y_{dataset_sig}_{c_idx}"
                )
                color_opts = ["(Không chia màu)"] + [c for c in cat_cols if c != x_col]
                color_choice = st.selectbox("Phân màu (Legend)", color_opts, key=f"pbi_col_{dataset_sig}_{c_idx}")
                color_col = None if color_choice == "(Không chia màu)" else color_choice

                top_n = st.number_input(
                    "Top N",
                    min_value=3,
                    max_value=max(3, min(100, len(df_pbi_base))),
                    value=min(12, max(3, len(df_pbi_base))),
                    step=1,
                    key=f"pbi_topn_{dataset_sig}_{c_idx}"
                )
                sort_mode = st.selectbox(
                    "Sắp xếp",
                    ["Cao → thấp", "Thấp → cao", "Không sắp xếp"],
                    key=f"pbi_sort_{dataset_sig}_{c_idx}"
                )

            work_df = df_pbi_base.loc[:, ~df_pbi_base.columns.duplicated()].copy()
            if x_col == y_col:
                cols_take = list(dict.fromkeys([x_col] + ([color_col] if color_col else [])))
                agg_df = work_df[cols_take].dropna().copy()
            elif x_col in cat_cols:
                group_keys = list(dict.fromkeys([x_col] + ([color_col] if color_col else [])))
                agg_df = work_df.groupby(group_keys, as_index=False, dropna=False)[y_col].sum()
            else:
                cols_take = list(dict.fromkeys([x_col, y_col] + ([color_col] if color_col else [])))
                agg_df = work_df[cols_take].dropna().copy()

            agg_df = agg_df.loc[:, ~agg_df.columns.duplicated()]
            if sort_mode == "Cao → thấp":
                agg_df = agg_df.sort_values(y_col, ascending=False)
            elif sort_mode == "Thấp → cao":
                agg_df = agg_df.sort_values(y_col, ascending=True)

            plot_df = agg_df.head(int(top_n)).round(2)
            chart_title = f"[{pbi_tbl_name}] {y_col} theo {x_col}" + (f" (chia theo {color_col})" if color_col else "") + f" [{chart_type}]"

            cfg_raw = f"PBI|{pbi_tbl_name}|{chart_type}|{x_col}|{y_col}|{color_col}|{top_n}|{sort_mode}"
            cfg_sig = hashlib.md5(cfg_raw.encode("utf-8")).hexdigest()[:10]
            chart_uid = f"pbi_{cfg_sig}"

            with col_g:
                if plot_df.empty:
                    st.warning("Không có dữ liệu hợp lệ để vẽ biểu đồ này.")
                else:
                    color_seq = [primary_color, "#0ea5e9", "#10b981", "#f59e0b", "#ef4444", "#8b5cf6"]
                    if chart_type == "Bar":
                        fig = px.bar(plot_df, x=x_col, y=y_col, color=color_col, barmode="group", title=chart_title, color_discrete_sequence=color_seq)
                    elif chart_type == "Line":
                        fig = px.line(plot_df, x=x_col, y=y_col, color=color_col, markers=True, title=chart_title, color_discrete_sequence=color_seq)
                    elif chart_type == "Scatter":
                        fig = px.scatter(plot_df, x=x_col, y=y_col, color=color_col, title=chart_title, color_discrete_sequence=color_seq)
                    elif chart_type == "Area":
                        fig = px.area(plot_df, x=x_col, y=y_col, color=color_col, title=chart_title, color_discrete_sequence=color_seq)
                    else:
                        fig = px.pie(plot_df, names=x_col, values=y_col, hole=0.35, title=chart_title, color_discrete_sequence=color_seq)

                    fig.update_layout(hovermode="closest", margin=dict(l=20, r=20, t=50, b=20))
                    st.plotly_chart(fig, use_container_width=True, config={"displaylogo": False, "scrollZoom": True})

            if not plot_df.empty:
                st.markdown(f"**🔖 Tùy chọn lưu cấu hình hiện tại (`{x_col}` × `{y_col}` — `{chart_type}`):**")
                is_already_saved = chart_uid in st.session_state[charts_store_key]
                tick_val = st.checkbox(
                    f"📌 Tick đưa biểu đồ [{chart_title}] vào báo cáo & quét Issue (Mã cấu hình: {cfg_sig})",
                    value=is_already_saved,
                    key=f"chk_pbi_{dataset_sig}_{c_idx}_{cfg_sig}"
                )
                if tick_val:
                    st.session_state[charts_store_key][chart_uid] = {
                        "uid": chart_uid,
                        "title": chart_title,
                        "section": "Power BI",
                        "chart_type": chart_type,
                        "x_col": x_col,
                        "y_col": y_col,
                        "color_col": color_col,
                        "records": plot_df.to_dict(orient="records")
                    }
                else:
                    st.session_state[charts_store_key].pop(chart_uid, None)

    saved_charts_all = list(st.session_state[charts_store_key].values())
    st.markdown("---")
    st.markdown(f"### 📌 Danh sách Biểu đồ đã tick chọn đưa vào báo cáo ({len(saved_charts_all)} biểu đồ)")
    if not saved_charts_all:
        st.info("Chưa có biểu đồ nào được tick lưu. Hãy tick vào ô chọn ngay dưới biểu đồ bạn muốn đưa vào báo cáo!")
    else:
        for idx_sv, sv_c in enumerate(saved_charts_all, 1):
            col_sv1, col_sv2 = st.columns([4, 1])
            with col_sv1:
                st.markdown(f"- **Biểu đồ #{idx_sv} [{sv_c.get('section')}]:** {sv_c.get('title')}")
            with col_sv2:
                if st.button("🗑️ Bỏ chọn", key=f"rm_chart_{sv_c['uid']}", use_container_width=True):
                    st.session_state[charts_store_key].pop(sv_c["uid"], None)
                    st.rerun()

# ==============================================================================
# TAB 3: INTERACTIVE PIVOT TABLE
# ==============================================================================
with tab3:
    st.markdown('<div class="section-banner">🧮 INTERACTIVE PIVOT TABLE & BIỂU ĐỒ TỪ PIVOT (TÁCH RIÊNG)</div>', unsafe_allow_html=True)
    st.caption("Mỗi khi bạn thay đổi Hàng (Rows), Cột (Columns), Giá trị (Values) hoặc Phép tính, hệ thống tự động tạo khung tick chọn độc lập để lưu từng bảng/biểu đồ Pivot vào báo cáo.")

    with st.container(border=True):
        st.markdown("#### 🎛️ Xoay Pivot Table tùy chỉnh")
        p_col_left, p_col_right = st.columns([2.8, 1.2])

        with p_col_right:
            p_src_name = st.selectbox("Chọn bảng xoay Pivot:", list(raw_sources.keys()), key=f"pv_src_{dataset_sig}")
            df_pv = raw_sources[p_src_name].copy()
            all_pv_cols = df_pv.columns.tolist()
            col_cls = classify_table_columns(df_pv)
            num_pv_cols = col_cls["metrics"]
            cat_pv_cols = col_cls["categories"]
            date_pv_cols = col_cls["dates"]

            pivot_suggestions = suggest_pivot_configurations(df_pv)
            if pivot_suggestions:
                st.markdown("💡 **Đề xuất xoay Pivot nhanh:**")
                for idx_s, sug in enumerate(pivot_suggestions):
                    if st.button(sug["label"], key=f"pv_sug_{dataset_sig}_{idx_s}", use_container_width=True):
                        st.session_state[f"pv_rows_{dataset_sig}"] = [c for c in sug["rows"] if c in all_pv_cols]
                        st.session_state[f"pv_cols_{dataset_sig}"] = [c for c in sug["cols"] if c in all_pv_cols and c not in sug["rows"]]
                        if sug["val"] in all_pv_cols:
                            st.session_state[f"pv_val_{dataset_sig}"] = sug["val"]
                        st.session_state[f"pv_agg_{dataset_sig}"] = sug["agg"]
                        st.rerun()

            default_rows = [cat_pv_cols[0]] if cat_pv_cols else ([all_pv_cols[0]] if all_pv_cols else [])
            row_fields = st.multiselect("Hàng (Rows)", all_pv_cols, default=default_rows, key=f"pv_rows_{dataset_sig}")
            col_candidates = [c for c in all_pv_cols if c not in row_fields]
            col_fields = st.multiselect("Cột (Columns - Tùy chọn)", col_candidates, default=[], key=f"pv_cols_{dataset_sig}")
            val_candidates = num_pv_cols if num_pv_cols else all_pv_cols
            val_field = st.selectbox("Giá trị (Values)", val_candidates, key=f"pv_val_{dataset_sig}")

            agg_options = {
                "Tổng (Sum)": "sum",
                "Đếm (Count)": "count",
                "Trung bình (Average)": "mean",
                "Lớn nhất (Max)": "max",
                "Nhỏ nhất (Min)": "min"
            }
            if val_field not in num_pv_cols:
                agg_label = "Đếm (Count)"
            else:
                agg_label = st.selectbox("Phép tính", list(agg_options.keys()), key=f"pv_agg_{dataset_sig}")
            agg_func = agg_options[agg_label]
            show_margins = st.checkbox("Hiện dòng Tổng cộng", value=True, key=f"pv_margins_{dataset_sig}")

        with p_col_left:
            pivotable_dims = cat_pv_cols + date_pv_cols
            dims_str = ", ".join(f"`{c}`" for c in pivotable_dims[:8]) if pivotable_dims else "Chưa có cột phân nhóm"
            vals_str = ", ".join(f"`{c}`" for c in num_pv_cols[:8]) if num_pv_cols else "Chỉ đếm số dòng"
            st.info(f"**Gợi ý trường Pivot (`{p_src_name}`):** Nhóm: {dims_str} | Giá trị: {vals_str}")

            if not row_fields:
                st.warning("👈 Hãy chọn ít nhất 1 trường ở mục **Hàng (Rows)** bên phải.")
            else:
                try:
                    pv_result = pd.pivot_table(
                        df_pv,
                        index=row_fields,
                        columns=col_fields if col_fields else None,
                        values=val_field,
                        aggfunc=agg_func,
                        fill_value=0,
                        margins=show_margins,
                        margins_name="Tổng cộng"
                    )
                    if isinstance(pv_result.columns, pd.MultiIndex):
                        pv_result.columns = [" | ".join(str(c) for c in col if str(c) != "") for col in pv_result.columns]
                    pv_display = pv_result.reset_index().round(2)
                    pv_title_desc = f"[{p_src_name}] Pivot {agg_label} của {val_field} theo {', '.join(row_fields)}" + (f" x {', '.join(col_fields)}" if col_fields else "")

                    pv_raw_sig = f"PV|{p_src_name}|{row_fields}|{col_fields}|{val_field}|{agg_func}|{show_margins}"
                    pv_sig = hashlib.md5(pv_raw_sig.encode("utf-8")).hexdigest()[:10]
                    pv_uid = f"pv_tbl_{pv_sig}"
                    pv_chart_uid = f"pv_chart_{pv_sig}"

                    st.markdown(f"**📋 Bảng kết quả: {pv_title_desc}**")
                    inc_custom_pv_tbl = st.checkbox(
                        f"📌 Tick đưa bảng Pivot [{pv_title_desc}] vào báo cáo (Mã cấu hình: {pv_sig})",
                        value=(pv_uid in st.session_state[pivots_store_key]),
                        key=f"chk_pv_tbl_{dataset_sig}_{pv_sig}"
                    )
                    if inc_custom_pv_tbl:
                        st.session_state[pivots_store_key][pv_uid] = {
                            "uid": pv_uid,
                            "id": f"PV_{pv_sig[:4].upper()}",
                            "title": pv_title_desc,
                            "records": pv_display.to_dict(orient="records"),
                            "columns": pv_display.columns.tolist()
                        }
                    else:
                        st.session_state[pivots_store_key].pop(pv_uid, None)

                    st.dataframe(pv_display, use_container_width=True, hide_index=True)

                    pv_chart_spec = build_chart_spec_from_df(pv_display, f"Biểu đồ từ {pv_title_desc}", section="Pivot Chart")
                    if pv_chart_spec:
                        st.markdown("---")
                        st.markdown("**📊 Biểu đồ đề nghị vẽ từ bảng Pivot trên:**")
                        inc_pv_chart = st.checkbox(
                            f"📌 Tick đưa biểu đồ Pivot [{pv_chart_spec['title']}] vào báo cáo & quét Issue (Mã: {pv_sig})",
                            value=(pv_chart_uid in st.session_state[charts_store_key]),
                            key=f"chk_pv_chart_{dataset_sig}_{pv_sig}"
                        )
                        if inc_pv_chart:
                            st.session_state[charts_store_key][pv_chart_uid] = {
                                **pv_chart_spec,
                                "uid": pv_chart_uid
                            }
                        else:
                            st.session_state[charts_store_key].pop(pv_chart_uid, None)

                        df_pv_plot = pd.DataFrame(pv_chart_spec["records"])
                        df_pv_plot = df_pv_plot[df_pv_plot[pv_chart_spec["x_col"]].astype(str).str.lower() != "tổng cộng"]
                        if not df_pv_plot.empty:
                            fig_pv = px.bar(
                                df_pv_plot,
                                x=pv_chart_spec["x_col"],
                                y=pv_chart_spec["y_col"],
                                title=pv_chart_spec["title"],
                                color_discrete_sequence=[primary_color]
                            )
                            fig_pv.update_layout(margin=dict(l=20, r=20, t=45, b=20))
                            st.plotly_chart(fig_pv, use_container_width=True, config={"displaylogo": False})

                except Exception as e:
                    st.warning(f"Không thể xoay Pivot với tổ hợp cột hiện tại: {e}")

    if instant_pivots:
        st.markdown("#### 💡 Các góc nhìn Pivot gợi ý nhanh (Tick chọn độc lập từng bảng/biểu đồ)")
        for idx_ip, ip_item in enumerate(instant_pivots):
            ip_tbl_uid = f"ip_tbl_{ip_item['id']}"
            ip_chart_uid = f"ip_chart_{ip_item['id']}"
            with st.expander(f"📌 {ip_item['id']} — {ip_item['title']}", expanded=(idx_ip == 0)):
                df_ip = pd.DataFrame(ip_item.get("records", []))
                if df_ip.empty:
                    continue
                c_opt1, c_opt2 = st.columns(2)
                with c_opt1:
                    inc_ip_tbl = st.checkbox(
                        f"📋 Đưa bảng {ip_item['id']} vào báo cáo",
                        value=(ip_tbl_uid in st.session_state[pivots_store_key]),
                        key=f"chk_{dataset_sig}_{ip_tbl_uid}"
                    )
                    if inc_ip_tbl:
                        st.session_state[pivots_store_key][ip_tbl_uid] = {**ip_item, "uid": ip_tbl_uid}
                    else:
                        st.session_state[pivots_store_key].pop(ip_tbl_uid, None)

                ip_spec = build_chart_spec_from_df(df_ip, f"{ip_item['id']} — {ip_item['title']}", section="Pivot Gợi Ý")
                with c_opt2:
                    if ip_spec:
                        inc_ip_chart = st.checkbox(
                            f"📊 Đưa biểu đồ {ip_item['id']} vào báo cáo & quét Issue",
                            value=(ip_chart_uid in st.session_state[charts_store_key]),
                            key=f"chk_{dataset_sig}_{ip_chart_uid}"
                        )
                        if inc_ip_chart:
                            st.session_state[charts_store_key][ip_chart_uid] = {**ip_spec, "uid": ip_chart_uid}
                        else:
                            st.session_state[charts_store_key].pop(ip_chart_uid, None)

                col_t, col_g_ip = st.columns([1.15, 1.35])
                with col_t:
                    st.dataframe(df_ip, use_container_width=True, hide_index=True)
                with col_g_ip:
                    if ip_spec:
                        df_ip_clean = df_ip[df_ip[ip_spec["x_col"]].astype(str).str.lower() != "tổng cộng"]
                        if not df_ip_clean.empty:
                            fig_ip = px.bar(
                                df_ip_clean,
                                x=ip_spec["x_col"],
                                y=ip_spec["y_col"],
                                title=ip_spec["title"],
                                color_discrete_sequence=[primary_color]
                            )
                            fig_ip.update_layout(height=310, margin=dict(l=15, r=15, t=40, b=15))
                            st.plotly_chart(fig_ip, use_container_width=True, config={"displaylogo": False})

    saved_pivots_all = list(st.session_state[pivots_store_key].values())
    st.markdown("---")
    st.markdown(f"### 📋 Danh sách Bảng Pivot đã tick chọn đưa vào báo cáo ({len(saved_pivots_all)} bảng)")
    if not saved_pivots_all:
        st.info("Chưa có bảng Pivot nào được tick lưu.")
    else:
        for idx_sp, sp_item in enumerate(saved_pivots_all, 1):
            col_sp1, col_sp2 = st.columns([4, 1])
            with col_sp1:
                st.markdown(f"- **Bảng #{idx_sp} ({sp_item['id']}):** {sp_item['title']}")
            with col_sp2:
                if st.button("🗑️ Bỏ chọn", key=f"rm_pv_{sp_item['uid']}", use_container_width=True):
                    st.session_state[pivots_store_key].pop(sp_item["uid"], None)
                    st.rerun()

# ==============================================================================
# TAB 4: CHẨN ĐOÁN ISSUES TỪ GRAPH (PYTHON THUẦN — 0 API CALL)
# ==============================================================================
selected_charts_final = list(st.session_state[charts_store_key].values())
selected_pivots_final = list(st.session_state[pivots_store_key].values())
python_issues_final = detect_issues_from_graphs_python(selected_charts_final)

with tab4:
    st.markdown('<div class="section-banner">⚠️ CHẨN ĐOÁN ISSUES TỪ CÁC BIỂU ĐỒ ĐÃ TICK (PYTHON THUẦN — 0 API CALL)</div>', unsafe_allow_html=True)
    st.caption("Tự động quét 5 dấu hiệu bất thường (Đột biến Spikes/Drops, Điểm nghẽn Bottlenecks, Phân kỳ Divergence, Nhóm cá biệt Outliers, Xói mòn Trend Erosion) trực tiếp từ các biểu đồ bạn đã tick chọn ở Tab 2 & Tab 3.")

    if not selected_charts_final:
        st.warning("⚠️ Bạn chưa tick chọn biểu đồ nào ở Tab 2 hoặc Tab 3. Hãy tick chọn ít nhất 1 biểu đồ để hệ thống quét Issues.")
    else:
        all_iss_list = python_issues_final.get("all_issues") or []
        crit_cnt = sum(1 for x in all_iss_list if x["severity"] == "Critical")
        high_cnt = sum(1 for x in all_iss_list if x["severity"] == "High")
        med_cnt = sum(1 for x in all_iss_list if x["severity"] == "Medium")

        issue_kpi_cards = [
            {"title": "📊 Biểu đồ đã tick chọn", "value": f"{len(selected_charts_final)}", "sub": "Từ Tab 2 & Tab 3"},
            {"title": "🔴 Mức độ Critical", "value": f"{crit_cnt}", "sub": "Rủi ro nghiêm trọng / Giá trị âm"},
            {"title": "🟠 Mức độ High", "value": f"{high_cnt}", "sub": "Sụt giảm mạnh / Tập trung cao"},
            {"title": "🟡 Mức độ Medium", "value": f"{med_cnt}", "sub": "Cỡ mẫu nhỏ / Biến động nhẹ"},
        ]
        render_powerbi_kpi_cards(issue_kpi_cards)
        st.markdown("")

        per_chart_map = python_issues_final.get("per_chart") or {}
        for idx_c, c_spec in enumerate(selected_charts_final):
            with st.container(border=True):
                st.markdown(f"#### 📈 Biểu đồ #{idx_c + 1} [{c_spec.get('section', 'Power BI')}]: {c_spec.get('title', '')}")
                render_issue_cards_ui(per_chart_map.get(idx_c) or [])

        div_iss = python_issues_final.get("divergence_issues") or []
        if div_iss:
            st.markdown("#### 🔀 Cảnh báo Phân kỳ chéo giữa các biểu đồ (Cross-Graph Divergence)")
            render_issue_cards_ui(div_iss)

# ==============================================================================
# TAB 5: CUSTOMER INSIGHTS
# ==============================================================================
with tab5:
    st.markdown('<div class="section-banner">🧠 CUSTOMER INSIGHTS (PRINCIPAL INSIGHTS STRATEGIST & UX RESEARCHER)</div>', unsafe_allow_html=True)
    st.caption("Ưu tiên phân tích bằng Gemini API theo Quy trình tư duy 4 tầng; nếu chưa nhập API Key ở Tab 8 hoặc hết lượt gọi/nghẽn 503, Agent tự động áp dụng quy trình 4 tầng bằng Python thuần.")

    if not selected_charts_final:
        st.warning("⚠️ Hãy tick chọn ít nhất 1 biểu đồ ở Tab 2 hoặc Tab 3 trước khi phân tích Customer Insights.")
    else:
        btn_ins_label = (
            "🔄 Cập nhật lại Customer Insights từ các Issues hiện tại"
            if st.session_state.get(insights_state_key)
            else "🧠 Phân tích Customer Insights từ các Issues đã quét"
        )
        if st.button(btn_ins_label, type="primary", key=f"btn_run_insights_{dataset_sig}"):
            with st.spinner("Principal Customer Insights Strategist đang giải mã hành vi & động lực khách hàng..."):
                res_ins = run_customer_insights_pipeline(
                    st.session_state.get("latest_kpi_cards") or [],
                    selected_charts_final,
                    python_issues_final,
                    dataset_label
                )
                st.session_state[insights_state_key] = res_ins
                st.rerun()

        if st.session_state.get(insights_state_key):
            render_customer_insights_ui(st.session_state[insights_state_key])

# ==============================================================================
# TAB 6: HOẠCH ĐỊNH CHIẾN LƯỢC GẮN INSIGHT + ĐỘ TỰ TIN + THẨM ĐỊNH COO
# ==============================================================================
with tab6:
    st.markdown('<div class="section-banner">🎯 HOẠCH ĐỊNH CHIẾN LƯỢC GẮN INSIGHT, ĐỘ TỰ TIN & THẨM ĐỊNH COO</div>', unsafe_allow_html=True)
    st.caption("Mỗi chiến lược và mức Độ tự tin (Confidence) đi liền trực tiếp với từng Customer Insight tương ứng, kèm Bảng điểm Thẩm định Khả thi 5 trụ cột của COO.")

    if not selected_charts_final:
        st.warning("⚠️ Hãy tick chọn ít nhất 1 biểu đồ ở Tab 2 hoặc Tab 3 trước.")
    else:
        btn_coo_label = (
            "🔄 Cập nhật lại Chiến lược & Bảng thẩm định COO"
            if st.session_state.get(coo_state_key)
            else "🎯 Hoạch định Chiến lược gắn Insight & Thẩm định Khả thi COO"
        )
        if st.button(btn_coo_label, type="primary", key=f"btn_run_coo_{dataset_sig}"):
            with st.spinner("COO & Portfolio Governance Advisor đang lập chiến lược theo từng Insight & chấm điểm 5 trụ cột..."):
                ins_data_now = st.session_state.get(insights_state_key)
                if not ins_data_now:
                    ins_data_now = run_customer_insights_pipeline(
                        st.session_state.get("latest_kpi_cards") or [],
                        selected_charts_final,
                        python_issues_final,
                        dataset_label
                    )
                    st.session_state[insights_state_key] = ins_data_now

                res_coo = run_coo_strategy_pipeline(
                    ins_data_now,
                    selected_charts_final,
                    dataset_label
                )
                st.session_state[coo_state_key] = res_coo
                st.rerun()

        if st.session_state.get(coo_state_key):
            render_coo_strategy_ui(st.session_state[coo_state_key])

# ==============================================================================
# TAB 7: XUẤT BÁO CÁO WORD / PDF
# ==============================================================================
with tab7:
    st.subheader("📄 Xuất báo cáo tổng hợp Word (.docx) & PDF (.pdf)")
    st.markdown(
        "Báo cáo xuất ra đảm bảo **100% tiếng Việt có dấu**, **giờ chuẩn Việt Nam (GMT+7)**, "
        "**Issues xuất ngay dưới từng biểu đồ được chọn**, và **Chiến lược + Độ tự tin đi liền với từng Customer Insight tương ứng**."
    )

    col_exp1, col_exp2 = st.columns([1.5, 1.5])
    with col_exp1:
        exporter_name_val = st.text_input(
            "👤 Tên người xuất báo cáo (in trực tiếp lên trang đầu báo cáo):",
            value=st.session_state.get("exporter_name", ""),
            placeholder="Nhập họ và tên người xuất báo cáo...",
            key="input_exporter_name_tab7"
        )
        st.session_state["exporter_name"] = exporter_name_val
    with col_exp2:
        st.text_input(
            "🕒 Thời gian xuất báo cáo (Tự động cập nhật giờ Việt Nam):",
            value=get_vn_now().strftime("%d/%m/%Y %H:%M:%S (GMT+7)"),
            disabled=True
        )

    ins_saved_tab7 = st.session_state.get(insights_state_key)
    coo_saved_tab7 = st.session_state.get(coo_state_key)

    if selected_charts_final and (not ins_saved_tab7 or not coo_saved_tab7):
        st.info("💡 Bấm nút dưới để tự động hoàn thiện đồng bộ **Customer Insights + Chiến lược gắn Insight & Thẩm định COO** trước khi tải báo cáo:")
        if st.button("⚡ Tự động tổng hợp đầy đủ Insights & Chiến lược COO vào báo cáo", key=f"btn_sync_tab7_{dataset_sig}"):
            with st.spinner("Đang tổng hợp Customer Insights & Chiến lược COO..."):
                if not ins_saved_tab7:
                    ins_saved_tab7 = run_customer_insights_pipeline(
                        st.session_state.get("latest_kpi_cards") or [],
                        selected_charts_final,
                        python_issues_final,
                        dataset_label
                    )
                    st.session_state[insights_state_key] = ins_saved_tab7
                if not coo_saved_tab7:
                    coo_saved_tab7 = run_coo_strategy_pipeline(
                        ins_saved_tab7,
                        selected_charts_final,
                        dataset_label
                    )
                    st.session_state[coo_state_key] = coo_saved_tab7
                st.rerun()

    full_report_payload = {
        "report_title": f"BÁO CÁO PHÂN TÍCH DỮ LIỆU — LA ROHA AGENT ({dataset_label})",
        "theme_hex": st.session_state.get("theme_primary_hex", "#C8102E"),
        "exporter_name": exporter_name_val,
        "preliminary_data": prelim_info,
        "ai_prelim_summary": st.session_state.get(f"ai_prelim_{dataset_sig}", ""),
        "kpi_cards": st.session_state.get("latest_kpi_cards") or [],
        "chart_specs": selected_charts_final,
        "per_chart_issues": python_issues_final.get("per_chart") or {},
        "primary_analyses": selected_pivots_final,
        "insights_data": ins_saved_tab7,
        "coo_data": coo_saved_tab7,
        "is_vision": False
    }

    render_export_buttons(f"Nguồn dữ liệu: {dataset_label}", full_report_payload, key_prefix=f"full_export_{dataset_sig}")

    st.markdown("---")
    with st.expander("👀 Xem trước nội dung báo cáo sẽ xuất ra Word / PDF", expanded=True):
        st.markdown(f"**👤 Người xuất báo cáo:** {exporter_name_val or 'Chưa nhập tên'} | **🕒 Thời gian:** {get_vn_now().strftime('%d/%m/%Y %H:%M:%S (GMT+7)')}")
        st.markdown(f"**1. Phân tích sơ bộ:** {prelim_info['overview']}")
        st.markdown("**2. Các thẻ KPI tổng quát Power BI:**")
        render_powerbi_kpi_cards(full_report_payload["kpi_cards"])

        st.markdown(f"**3. Biểu đồ được chọn & Issues đi kèm ngay bên dưới từng biểu đồ ({len(selected_charts_final)} biểu đồ):**")
        if not selected_charts_final:
            st.warning("Chưa có biểu đồ nào được tick chọn ở Tab 2 hoặc Tab 3.")
        per_chart_map_prev = python_issues_final.get("per_chart") or {}
        for idx_c, c_spec in enumerate(selected_charts_final):
            st.markdown(f"##### Biểu đồ {idx_c + 1} [{c_spec.get('section', 'Power BI')}]: {c_spec['title']}")
            png_preview = build_chart_png(
                c_spec.get("records", []),
                c_spec.get("chart_type", "Bar"),
                c_spec.get("x_col", ""),
                c_spec.get("y_col", ""),
                c_spec.get("color_col"),
                c_spec.get("title", ""),
                primary_hex=PALETTE["primary"]
            )
            if png_preview:
                st.image(png_preview, width=650)
            render_issue_cards_ui(per_chart_map_prev.get(idx_c) or [])

        st.markdown(f"**4. Bảng Pivot Table được chọn ({len(selected_pivots_final)} bảng):**")
        for pv in selected_pivots_final:
            st.markdown(f"- **{pv['id']}**: {pv['title']} ({len(pv.get('records', []))} dòng)")

        if coo_saved_tab7:
            st.markdown("**5. Customer Insights, Chiến lược tương ứng & Độ tự tin (COO Verified):**")
            render_coo_strategy_ui(coo_saved_tab7)
        elif ins_saved_tab7:
            st.markdown("**5. Customer Insights:**")
            render_customer_insights_ui(ins_saved_tab7)

# ==============================================================================
# TAB 8: TRỢ LÝ AI CHAT + CẤU HÌNH GOOGLE AI STUDIO API KEY
# ==============================================================================
with tab8:
    st.subheader("🤖 Trợ lý AI Phân tích Chuyên sâu & Đọc ảnh Biểu đồ")
    st.caption("Hỏi Top N, lọc số liệu nhanh hoặc kéo thả ảnh biểu đồ (png/jpg) để La Roha Agent chẩn đoán.")

    # KHUNG CẤU HÌNH GOOGLE AI STUDIO API KEY ĐƯỢC CHUYỂN SANG TAB 8
    with st.expander("🔑 Cấu hình Google AI Studio API Key", expanded=(not has_any_api_key())):
        col_k1, col_k2, col_k3 = st.columns(3)
        with col_k1:
            k1_in = st.text_input(
                "API Key chính (Truy vấn & Tổng hợp):",
                value=st.session_state["api_key_query"],
                type="password",
                placeholder="AIzaSy..."
            )
        with col_k2:
            k2_in = st.text_input(
                "Key 2 (Customer Insights - Tùy chọn):",
                value=st.session_state["api_key_insight"],
                type="password",
                placeholder="AIzaSy..."
            )
        with col_k3:
            k3_in = st.text_input(
                "Key 3 (Chiến lược COO - Tùy chọn):",
                value=st.session_state["api_key_strategy"],
                type="password",
                placeholder="AIzaSy..."
            )

        c_save_btn, c_key_status = st.columns([1.2, 2.8])
        with c_save_btn:
            if st.button("✅ Lưu API Key", use_container_width=True, key="save_api_keys_tab8"):
                st.session_state["api_key_query"] = k1_in.strip()
                st.session_state["api_key_insight"] = k2_in.strip()
                st.session_state["api_key_strategy"] = k3_in.strip()
                st.rerun()
        with c_key_status:
            if has_any_api_key():
                st.success("🟢 Đã kích hoạt Google AI Studio API Key (dùng cho Chat AI, Tab 5 & Tab 6).")
            else:
                st.info("🟡 Chưa nhập Key: Tab 1 → Tab 7 vẫn chạy mượt bằng Python thuần!")

    st.markdown("---")

    for i, m in enumerate(history):
        prev_q = history[i - 1].get("content", "") if i > 0 and history[i - 1].get("role") == "user" else ""
        render_message(m, i, prev_question=prev_q)

    col_up, col_opt = st.columns([2, 1])
    with col_up:
        uploaded_chart = st.file_uploader(
            "🖼️ Kéo thả ảnh biểu đồ vào đây để AI phân tích:",
            type=["png", "jpg", "jpeg"]
        )
    with col_opt:
        st.markdown("<br>", unsafe_allow_html=True)
        force_deep_mode = st.checkbox(
            "🧠 Phân tích sâu cả Insights & Chiến lược",
            value=False
        )

    question = st.chat_input("VD: Top 3 sản phẩm doanh thu cao nhất? | Tìm insight & chiến lược...")

    if question:
        if not has_any_api_key():
            st.info("💡 Chế độ Chat AI cần Google AI Studio API Key ở khung cấu hình phía trên. Nếu không dùng Key, bạn vẫn có thể sử dụng đầy đủ Tab 1 → Tab 7 bằng Python thuần!")
            st.stop()

        with st.chat_message("user"):
            img_b64 = None
            if uploaded_chart:
                img_bytes = uploaded_chart.getvalue()
                img_b64 = base64.b64encode(img_bytes).decode("utf-8")
                st.image(img_bytes, width=400)
            st.markdown(question)

        with st.spinner("La Roha Agent đang phân tích dữ liệu..."):
            if img_b64:
                try:
                    vision_text, _ = ask_vision(question, img_b64)
                    result = {"answer": vision_text, "error": False, "is_vision": True}
                except Exception as e:
                    result = {"answer": friendly_error(e, "Đọc ảnh biểu đồ"), "error": True, "is_vision": True}
            else:
                result = ask_agent(question, history, active_tables, force_deep=force_deep_mode)

        history.append({"role": "user", "content": question, "image": img_b64})
        history.append({"role": "assistant", "content": result["answer"], "result": result})

        if current["title"] == "New chat":
            title = " ".join(question.split())
            current["title"] = title[:34] + ("..." if len(title) > 34 else "")

        st.rerun()
