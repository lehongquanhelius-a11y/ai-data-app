import io
import re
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
import streamlit.components.v1 as components
import plotly.express as px

try:
    import google.generativeai as genai
    HAS_GENAI = True
except Exception:
    HAS_GENAI = False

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
# ---------- BẢNG MÀU ĐỘNG & CSS TOÀN CỤC --------------------------------------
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
        /* Ẩn vòng xoay mặc định của file_uploader để ưu tiên màn hình chờ CH Play */
        [data-testid="stFileUploader"] [data-testid="stSpinner"],
        [data-testid="stFileUploaderStatus"] {{
            display: none !important;
        }}

        /* MỤC 8: Làm đẹp & làm đầy thanh bên trái (Sidebar) */
        section[data-testid="stSidebar"] > div {{
            background: linear-gradient(180deg, #FFFDFD 0%, #F8FAFC 65%, #F1F5F9 100%);
            border-right: 1px solid #E2E8F0;
        }}

        /* Thẻ Brand Header ở Sidebar */
        .sb-brand-card {{
            background: linear-gradient(135deg, {p['light']} 0%, #FFFBEB 100%);
            border: 1.5px solid #FDE68A;
            border-left: 5px solid {p['primary']};
            border-radius: 14px;
            padding: 12px 12px;
            display: flex;
            align-items: center;
            gap: 11px;
            box-shadow: 0 4px 12px rgba(15, 23, 42, 0.06);
            margin-bottom: 10px;
        }}
        .sb-brand-card img {{
            width: 42px;
            height: 46px;
            object-fit: contain;
            filter: drop-shadow(0 2px 4px rgba(0,0,0,0.14));
        }}
        .sb-brand-name {{
            font-size: 1.12rem;
            font-weight: 900;
            color: {p['dark']};
            line-height: 1.15;
        }}
        .sb-brand-sub {{
            font-size: 0.76rem;
            font-weight: 700;
            color: #92400E;
            margin-top: 2px;
        }}
        .sb-status-pill {{
            display: inline-block;
            margin-top: 4px;
            font-size: 0.68rem;
            font-weight: 700;
            color: #065F46;
            background: #D1FAE5;
            border: 1px solid #6EE7B7;
            padding: 1px 8px;
            border-radius: 999px;
        }}

        /* Thẻ Workspace Pulse ở Sidebar */
        .sb-pulse-card {{
            background: #FFFFFF;
            border: 1px solid #E2E8F0;
            border-radius: 12px;
            padding: 10px 12px;
            margin: 8px 0 10px 0;
            box-shadow: 0 2px 6px rgba(15, 23, 42, 0.03);
        }}
        .sb-pulse-row {{
            display: flex;
            justify-content: space-between;
            align-items: center;
            font-size: 0.78rem;
            color: #334155;
            padding: 3px 0;
        }}
        .sb-pulse-badge {{
            font-weight: 700;
            color: {p['dark']};
            background: {p['light']};
            padding: 1px 7px;
            border-radius: 6px;
            font-size: 0.73rem;
        }}

        /* Footer cố định thẩm mỹ cuối Sidebar */
        .sb-footer-card {{
            margin-top: 18px;
            background: linear-gradient(90deg, {p['dark']} 0%, {p['primary']} 100%);
            color: #FFFFFF;
            border-radius: 10px;
            padding: 9px 12px;
            text-align: center;
            font-size: 0.75rem;
            font-weight: 700;
            letter-spacing: 0.3px;
            box-shadow: 0 3px 10px rgba(15, 23, 42, 0.12);
        }}

        /* MỤC 4: Nút Chat mới (trái) ở Sidebar luôn nổi bật màu đỏ */
        section[data-testid="stSidebar"] button[kind="primary"] {{
            background: linear-gradient(135deg, #EF4444 0%, #DC2626 55%, #B91C1C 100%) !important;
            border: 1px solid #991B1B !important;
            color: #FFFFFF !important;
            font-weight: 700 !important;
            box-shadow: 0 3px 10px rgba(220, 38, 38, 0.25) !important;
            transition: all 0.2s ease !important;
        }}
        section[data-testid="stSidebar"] button[kind="primary"]:hover {{
            background: linear-gradient(135deg, #DC2626 0%, #B91C1C 100%) !important;
            transform: translateY(-1px);
            box-shadow: 0 5px 14px rgba(185, 28, 28, 0.35) !important;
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

        /* MỤC 11: Thẻ Pháp y Dữ liệu & Issues (Visual Data Forensics UI) */
        .forensic-audit-bar {{
            background: #F8FAFC;
            border: 1px solid #CBD5E1;
            border-left: 5px solid #0284C7;
            border-radius: 9px;
            padding: 9px 13px;
            margin-bottom: 10px;
            font-size: 0.86rem;
            color: #1E293B;
        }}
        .forensic-issue-box {{
            border-radius: 10px;
            padding: 12px 14px;
            margin-bottom: 10px;
            border: 1px solid #E2E8F0;
            box-shadow: 0 2px 6px rgba(15, 23, 42, 0.03);
        }}
        .forensic-critical {{
            background: linear-gradient(180deg, #FEF2F2 0%, #FFFBFB 100%);
            border-left: 5px solid #DC2626;
        }}
        .forensic-high {{
            background: linear-gradient(180deg, #FFF7ED 0%, #FFFDFB 100%);
            border-left: 5px solid #EA580C;
        }}
        .forensic-medium {{
            background: linear-gradient(180deg, #FEFCE8 0%, #FEFDF8 100%);
            border-left: 5px solid #CA8A04;
        }}
        .forensic-fp-box {{
            background: #F5F3FF;
            border: 1px dashed #8B5CF6;
            border-left: 5px solid #7C3AED;
            border-radius: 9px;
            padding: 10px 13px;
            margin-top: 8px;
            font-size: 0.86rem;
            color: #3B0764;
        }}
        .forensic-takeaway-box {{
            background: #ECFDF5;
            border: 1px solid #6EE7B7;
            border-left: 5px solid #059669;
            border-radius: 9px;
            padding: 10px 13px;
            margin-top: 8px;
            font-size: 0.88rem;
            color: #064E3B;
        }}

        /* MỤC 3: Màn hình chờ kiểu CH Play với Logo Tây Ban Nha trong khung tròn */
        .chplay-overlay {{
            position: fixed;
            inset: 0;
            background: rgba(255, 255, 255, 0.92);
            backdrop-filter: blur(8px);
            -webkit-backdrop-filter: blur(8px);
            z-index: 999999;
            display: flex;
            flex-direction: column;
            align-items: center;
            justify-content: center;
        }}
        .chplay-loader-box {{
            position: relative;
            width: 152px;
            height: 152px;
            display: flex;
            align-items: center;
            justify-content: center;
        }}
        .chplay-circle-inner {{
            width: 108px;
            height: 108px;
            border-radius: 50%;
            background: #FFFFFF;
            box-shadow: 0 8px 26px rgba(15, 23, 42, 0.16);
            display: flex;
            align-items: center;
            justify-content: center;
            z-index: 2;
            overflow: hidden;
            border: 2px solid #F1F5F9;
        }}
        .chplay-circle-inner img {{
            width: 76px;
            height: 84px;
            object-fit: contain;
        }}
        .chplay-ring-svg {{
            position: absolute;
            top: 0;
            left: 0;
            width: 152px;
            height: 152px;
            animation: chplaySpin 1.45s linear infinite;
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
            stroke-width: 6.5;
            stroke-linecap: round;
            stroke-dasharray: 290;
            stroke-dashoffset: 75;
            transform-origin: 76px 76px;
            animation: chplayDash 1.35s ease-in-out infinite;
        }}
        .chplay-ring-arc-cyan {{
            fill: none;
            stroke: #10B981;
            stroke-width: 6.5;
            stroke-linecap: round;
            stroke-dasharray: 120 300;
            stroke-dashoffset: -140;
            transform-origin: 76px 76px;
            animation: chplayDash2 1.35s ease-in-out infinite;
        }}
        @keyframes chplaySpin {{
            0% {{ transform: rotate(0deg); }}
            100% {{ transform: rotate(360deg); }}
        }}
        @keyframes chplayDash {{
            0% {{ stroke-dasharray: 35, 390; stroke-dashoffset: 0; }}
            50% {{ stroke-dasharray: 250, 390; stroke-dashoffset: -100; }}
            100% {{ stroke-dasharray: 35, 390; stroke-dashoffset: -375; }}
        }}
        @keyframes chplayDash2 {{
            0% {{ stroke-dasharray: 20, 390; stroke-dashoffset: -185; }}
            50% {{ stroke-dasharray: 115, 390; stroke-dashoffset: -260; }}
            100% {{ stroke-dasharray: 20, 390; stroke-dashoffset: -435; }}
        }}
        .chplay-label {{
            margin-top: 20px;
            font-size: 1.08rem;
            font-weight: 800;
            color: #0F172A;
            letter-spacing: 0.2px;
        }}
        .chplay-sublabel {{
            margin-top: 5px;
            font-size: 0.86rem;
            color: #01875F;
            font-weight: 700;
        }}
        </style>
        """,
        unsafe_allow_html=True
    )


inject_global_css()


# ==============================================================================
# ---------- MỤC 1 & MỤC 2: ĐĂNG NHẬP 1 MẬT KHẨU ("lamineyamal") + UI CAO CẤP -
# ==============================================================================
STRICT_SINGLE_PASSWORD = "lamineyamal"


def check_app_authentication() -> bool:
    if st.session_state.get("is_authenticated"):
        return True

    st.markdown(
        """
        <style>
        [data-testid="stAppViewContainer"] {
            background:
                radial-gradient(circle at 18% 20%, rgba(250, 204, 21, 0.22) 0%, transparent 42%),
                radial-gradient(circle at 82% 80%, rgba(225, 29, 72, 0.30) 0%, transparent 48%),
                linear-gradient(135deg, #2A050B 0%, #6B0F1A 45%, #881337 78%, #450A0A 100%) !important;
        }
        [data-testid="stHeader"] {
            background: transparent !important;
        }
        [data-testid="stSidebar"] {
            display: none !important;
        }
        div[data-testid="stVerticalBlockBorderWrapper"] {
            background: rgba(255, 255, 255, 0.94) !important;
            backdrop-filter: blur(18px) !important;
            -webkit-backdrop-filter: blur(18px) !important;
            border: 1.5px solid rgba(250, 204, 21, 0.75) !important;
            border-radius: 22px !important;
            box-shadow:
                0 24px 60px rgba(0, 0, 0, 0.45),
                0 0 32px rgba(250, 204, 21, 0.22) !important;
            padding: 18px 22px 22px 22px !important;
        }
        .laroha-login-crest-ring {
            width: 112px;
            height: 112px;
            margin: 0 auto 12px auto;
            border-radius: 50%;
            background: radial-gradient(circle, #FFFBEB 0%, #FEF3C7 70%, #FDE68A 100%);
            border: 2.5px solid #F59E0B;
            box-shadow:
                0 0 0 5px rgba(250, 204, 21, 0.22),
                0 10px 24px rgba(180, 83, 9, 0.28);
            display: flex;
            align-items: center;
            justify-content: center;
        }
        .laroha-login-crest-ring img {
            width: 78px;
            height: 86px;
            object-fit: contain;
        }
        .laroha-login-title {
            font-size: 2.15rem;
            font-weight: 900;
            letter-spacing: 0.6px;
            background: linear-gradient(90deg, #991B1B 0%, #C8102E 55%, #B45309 100%);
            -webkit-background-clip: text;
            -webkit-text-fill-color: transparent;
            line-height: 1.15;
            margin-bottom: 4px;
        }
        .laroha-login-company {
            display: inline-block;
            font-size: 0.82rem;
            font-weight: 700;
            letter-spacing: 1.4px;
            text-transform: uppercase;
            color: #92400E;
            background: #FEF3C7;
            border: 1px solid #FCD34D;
            padding: 3px 12px;
            border-radius: 999px;
            margin-bottom: 14px;
        }
        div[data-testid="stTextInput"] input {
            border-radius: 12px !important;
            border: 1.5px solid #CBD5E1 !important;
            background-color: #F8FAFC !important;
            padding: 10px 14px !important;
            font-size: 0.98rem !important;
            transition: all 0.2s ease !important;
        }
        div[data-testid="stTextInput"] input:focus {
            border-color: #C8102E !important;
            background-color: #FFFFFF !important;
            box-shadow: 0 0 0 3px rgba(200, 16, 46, 0.16) !important;
        }
        div[data-testid="stButton"] button {
            border-radius: 12px !important;
            background: linear-gradient(135deg, #C8102E 0%, #991B1B 100%) !important;
            border: 1px solid #FACC15 !important;
            color: #FFFFFF !important;
            font-size: 1.08rem !important;
            height: 42px !important;
            box-shadow: 0 4px 12px rgba(200, 16, 46, 0.28) !important;
            transition: all 0.2s ease !important;
        }
        div[data-testid="stButton"] button:hover {
            background: linear-gradient(135deg, #E11D48 0%, #B91C1C 100%) !important;
            transform: translateY(-1px);
            box-shadow: 0 6px 16px rgba(200, 16, 46, 0.38) !important;
        }
        </style>
        """,
        unsafe_allow_html=True
    )

    st.markdown("<br><br><br>", unsafe_allow_html=True)
    _, col_mid, _ = st.columns([1.15, 1.35, 1.15])
    with col_mid:
        with st.container(border=True):
            st.markdown(
                f"""
                <div style="text-align:center; padding-top: 4px;">
                    <div class="laroha-login-crest-ring">
                        <img src="{SPAIN_LOGO_URI}" alt="La Roha 2 Stars"/>
                    </div>
                    <div class="laroha-login-title">La Roha</div>
                    <div class="laroha-login-company">La Roja Company</div>
                </div>
                """,
                unsafe_allow_html=True
            )

            c_pwd, c_search = st.columns([4.4, 1.0], gap="small")
            with c_pwd:
                pwd_val = st.text_input(
                    "Mật khẩu truy cập",
                    type="password",
                    placeholder="Nhập mật khẩu truy cập...",
                    label_visibility="collapsed",
                    key="laroha_strict_pwd_input"
                )
            with c_search:
                clicked_search = st.button(
                    "🔍",
                    key="laroha_pwd_search_btn",
                    help="Bấm kính lúp để xác nhận đăng nhập",
                    use_container_width=True
                )

            if clicked_search or pwd_val:
                entered = str(pwd_val or "").strip()
                if entered == STRICT_SINGLE_PASSWORD:
                    st.session_state["is_authenticated"] = True
                    st.rerun()
                elif clicked_search:
                    st.error("Mật khẩu không chính xác. Vui lòng nhập đúng mật khẩu hệ thống!")

            st.markdown(
                """
                <div style="text-align:center; font-size:0.78rem; color:#64748B; margin-top:10px;">
                    🔒 Hệ thống Phân tích Dữ liệu Nội bộ • Bấm <strong>🔍</strong> hoặc nhấn <strong>Enter</strong>
                </div>
                """,
                unsafe_allow_html=True
            )

    return False


if not check_app_authentication():
    st.stop()


# ==============================================================================
# ---------- MỤC 3: MÀN HÌNH CHỜ KIỂU CH PLAY TỨC THÌ KHI CHỌN / THẢ FILE ------
# ==============================================================================
def install_instant_chplay_upload_trigger():
    js_code = f"""
    <script>
    (function() {{
        const parentDoc = window.parent.document;

        const existingOverlay = parentDoc.getElementById("laroha-instant-chplay-overlay");
        if (existingOverlay) {{
            existingOverlay.remove();
        }}

        if (!parentDoc.getElementById("laroha-instant-chplay-style")) {{
            const styleEl = parentDoc.createElement("style");
            styleEl.id = "laroha-instant-chplay-style";
            styleEl.innerHTML = `
                #laroha-instant-chplay-overlay {{
                    position: fixed;
                    inset: 0;
                    background: rgba(255, 255, 255, 0.92);
                    backdrop-filter: blur(8px);
                    -webkit-backdrop-filter: blur(8px);
                    z-index: 2147483647;
                    display: flex;
                    flex-direction: column;
                    align-items: center;
                    justify-content: center;
                    font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
                }}
                .lr-chplay-box {{
                    position: relative;
                    width: 152px;
                    height: 152px;
                    display: flex;
                    align-items: center;
                    justify-content: center;
                }}
                .lr-chplay-circle {{
                    width: 108px;
                    height: 108px;
                    border-radius: 50%;
                    background: #FFFFFF;
                    box-shadow: 0 8px 26px rgba(15, 23, 42, 0.16);
                    border: 2px solid #F1F5F9;
                    display: flex;
                    align-items: center;
                    justify-content: center;
                    z-index: 2;
                    overflow: hidden;
                }}
                .lr-chplay-circle img {{
                    width: 76px;
                    height: 84px;
                    object-fit: contain;
                }}
                .lr-chplay-svg {{
                    position: absolute;
                    top: 0;
                    left: 0;
                    width: 152px;
                    height: 152px;
                    animation: lrChplaySpin 1.45s linear infinite;
                    z-index: 3;
                }}
                .lr-chplay-track {{
                    fill: none;
                    stroke: #E2E8F0;
                    stroke-width: 5.5;
                }}
                .lr-chplay-arc1 {{
                    fill: none;
                    stroke: #01875F;
                    stroke-width: 6.5;
                    stroke-linecap: round;
                    transform-origin: 76px 76px;
                    animation: lrChplayDash1 1.35s ease-in-out infinite;
                }}
                .lr-chplay-arc2 {{
                    fill: none;
                    stroke: #10B981;
                    stroke-width: 6.5;
                    stroke-linecap: round;
                    transform-origin: 76px 76px;
                    animation: lrChplayDash2 1.35s ease-in-out infinite;
                }}
                @keyframes lrChplaySpin {{
                    0% {{ transform: rotate(0deg); }}
                    100% {{ transform: rotate(360deg); }}
                }}
                @keyframes lrChplayDash1 {{
                    0% {{ stroke-dasharray: 35, 390; stroke-dashoffset: 0; }}
                    50% {{ stroke-dasharray: 250, 390; stroke-dashoffset: -100; }}
                    100% {{ stroke-dasharray: 35, 390; stroke-dashoffset: -375; }}
                }}
                @keyframes lrChplayDash2 {{
                    0% {{ stroke-dasharray: 20, 390; stroke-dashoffset: -185; }}
                    50% {{ stroke-dasharray: 115, 390; stroke-dashoffset: -260; }}
                    100% {{ stroke-dasharray: 20, 390; stroke-dashoffset: -435; }}
                }}
                .lr-chplay-title {{
                    margin-top: 20px;
                    font-size: 1.08rem;
                    font-weight: 800;
                    color: #0F172A;
                }}
                .lr-chplay-sub {{
                    margin-top: 5px;
                    font-size: 0.86rem;
                    font-weight: 700;
                    color: #01875F;
                }}
            `;
            parentDoc.head.appendChild(styleEl);
        }}

        function showInstantOverlay(fileName) {{
            if (parentDoc.getElementById("laroha-instant-chplay-overlay")) return;
            const ov = parentDoc.createElement("div");
            ov.id = "laroha-instant-chplay-overlay";
            ov.innerHTML = `
                <div class="lr-chplay-box">
                    <svg class="lr-chplay-svg" viewBox="0 0 152 152">
                        <circle class="lr-chplay-track" cx="76" cy="76" r="66"/>
                        <circle class="lr-chplay-arc1" cx="76" cy="76" r="66"/>
                        <circle class="lr-chplay-arc2" cx="76" cy="76" r="66"/>
                    </svg>
                    <div class="lr-chplay-circle">
                        <img src="{SPAIN_LOGO_URI}" alt="La Roha Logo"/>
                    </div>
                </div>
                <div class="lr-chplay-title">Đang tải lên: ${{fileName || "Tệp dữ liệu"}}...</div>
                <div class="lr-chplay-sub">La Roha Agent • Đang đồng bộ dữ liệu</div>
            `;
            parentDoc.body.appendChild(ov);
        }}

        if (!window.parent.__larohaUploadHookInstalled) {{
            window.parent.__larohaUploadHookInstalled = true;

            parentDoc.addEventListener("change", function(e) {{
                const target = e.target;
                if (target && target.type === "file" && target.files && target.files.length > 0) {{
                    const fname = target.files[0].name || "";
                    if (/\\.(xlsx|xls|csv)$/i.test(fname)) {{
                        showInstantOverlay(fname);
                    }}
                }}
            }}, true);

            parentDoc.addEventListener("drop", function(e) {{
                if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files.length > 0) {{
                    const fname = e.dataTransfer.files[0].name || "";
                    if (/\\.(xlsx|xls|csv)$/i.test(fname)) {{
                        showInstantOverlay(fname);
                    }}
                }}
            }}, true);
        }}
    }})();
    </script>
    """
    components.html(js_code, height=0, width=0)


def render_chplay_loader(placeholder, title_text: str = "Đang đọc & phân tích cấu trúc dữ liệu...", sub_text: str = "La Roha • La Roja Company"):
    placeholder.markdown(
        f"""
        <div class="chplay-overlay">
            <div class="chplay-loader-box">
                <svg class="chplay-ring-svg" viewBox="0 0 152 152">
                    <circle class="chplay-ring-track" cx="76" cy="76" r="66"/>
                    <circle class="chplay-ring-arc-green" cx="76" cy="76" r="66"/>
                    <circle class="chplay-ring-arc-cyan" cx="76" cy="76" r="66"/>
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


install_instant_chplay_upload_trigger()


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
    return pivots[:6]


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
# ---------- MỤC 9: ĐỘNG CƠ "DATA DETECTIVE" PYTHON THUẦN (0 API CALL) -----------
# ==============================================================================
DOMAIN_PROFILES = [
    {
        "industry": "Khách sạn, Lưu trú & Nền tảng Đặt phòng (Hospitality / OTA)",
        "keywords": [
            "hotel", "adr", "lead_time", "arrival", "check_in", "check_out", "stays_in_weekend",
            "stays_in_week", "adults", "children", "babies", "meal", "room_type", "reserved_room",
            "assigned_room", "booking", "reservation", "guest", "deposit_type", "market_segment",
            "khách sạn", "đặt phòng", "lưu trú", "loại phòng"
        ],
        "system_single": "Hệ thống Quản lý Khách sạn nội bộ (PMS — Property Management System)",
        "system_multi": "Nền tảng Đặt phòng Trực tuyến (OTA) hoặc Hệ thống Quản lý Chuỗi Khách sạn Đa chi nhánh (Central Reservation System)",
        "event_desc": "một lượt đặt phòng (booking/reservation) của khách lưu trú, từ thời điểm tạo đơn đặt trước đến khi nhận phòng, sử dụng dịch vụ hoặc hủy phòng"
    },
    {
        "industry": "Thương mại Điện tử & Bán lẻ Đa kênh (E-commerce / Retail)",
        "keywords": [
            "gmv", "sku", "cart", "shipping", "order", "product", "category", "sub_category",
            "quantity", "qty", "discount", "voucher", "unit_price", "sales", "revenue", "profit",
            "store", "pos", "invoice", "item", "brand", "đơn hàng", "sản phẩm", "doanh thu", "lợi nhuận", "chiết khấu"
        ],
        "system_single": "Hệ thống Bán hàng tại quầy / Quản lý Bán lẻ (POS / Retail ERP)",
        "system_multi": "Sàn Thương mại Điện tử (E-commerce Marketplace) hoặc Hệ thống Bán lẻ Đa chi nhánh (Omnichannel OMS)",
        "event_desc": "một giao dịch mua hàng hoặc dòng chi tiết đơn hàng (order line-item) ghi nhận sản phẩm, số lượng, giá bán, chiết khấu và kết quả doanh thu/lợi nhuận"
    },
    {
        "industry": "Phần mềm SaaS & Dịch vụ Viễn thông Thuê bao (SaaS / Telecom Subscription)",
        "keywords": [
            "arpu", "tenure", "contract", "churn", "subscription", "plan", "mrr", "arr",
            "monthly_charges", "total_charges", "internet_service", "tech_support", "streaming",
            "paperless_billing", "gói cước", "thuê bao", "rời bỏ"
        ],
        "system_single": "Hệ thống Quản lý Thuê bao & Chăm sóc Khách hàng (Subscription Billing & CRM)",
        "system_multi": "Nền tảng Dịch vụ Số / Viễn thông Đa gói cước (Telco / SaaS CRM)",
        "event_desc": "hồ sơ vòng đời sử dụng dịch vụ của một thuê bao/tài khoản, theo dõi thời gian gắn bó (tenure), gói cước sử dụng và trạng thái duy trì hay rời bỏ (churn)"
    },
    {
        "industry": "Tài chính, Ngân hàng & Tín dụng (Banking / FinTech / Credit Risk)",
        "keywords": [
            "credit_score", "default", "loan", "balance", "interest", "transaction", "fraud",
            "income", "debt", "card", "payment", "principal", "limit", "account",
            "tín dụng", "khoản vay", "giao dịch", "số dư", "gian lận", "lãi suất"
        ],
        "system_single": "Hệ thống Ngân hàng Lõi / Quản trị Rủi ro Tín dụng (Core Banking / Credit Engine)",
        "system_multi": "Nền tảng Tài chính Số / Ví Điện tử Đa đối tác (FinTech Payment Gateway)",
        "event_desc": "một hồ sơ tín dụng hoặc giao dịch tài chính ghi nhận năng lực trả nợ, hạn mức, lịch sử thanh toán và tín hiệu rủi ro nợ xấu/gian lận"
    },
    {
        "industry": "Quản trị Nhân sự & Hiệu suất Tổ chức (HR Analytics / Workforce)",
        "keywords": [
            "employee", "emp_id", "salary", "department", "attrition", "overtime", "performance",
            "hire_date", "job_role", "satisfaction", "promotion", "nhân viên", "lương", "phòng ban", "nghỉ việc"
        ],
        "system_single": "Hệ thống Quản trị Nguồn nhân lực (HRIS / HCM)",
        "system_multi": "Hệ thống Nhân sự Tập đoàn Đa đơn vị (Enterprise HCM)",
        "event_desc": "hồ sơ nhân sự và đánh giá hiệu suất của một nhân viên theo phòng ban, chế độ đãi ngộ, giờ làm thêm và biến động nghỉ việc (attrition)"
    },
    {
        "industry": "Logistics, Kho vận & Chuỗi Cung ứng (Supply Chain & Delivery)",
        "keywords": [
            "warehouse", "delivery", "carrier", "freight", "shipment", "inventory", "stock",
            "route", "delay", "lead_time", "supplier", "vận chuyển", "kho", "tồn kho", "giao hàng"
        ],
        "system_single": "Hệ thống Quản lý Kho & Vận tải (WMS / TMS)",
        "system_multi": "Nền tảng Điều phối Logistics & Chuỗi Cung ứng Đa đối tác (3PL / Supply Chain Control Tower)",
        "event_desc": "một lô hàng hoặc bản ghi điều phối kho vận theo dõi tuyến giao nhận, thời gian vận chuyển, trạng thái trễ hẹn và chi phí logistics"
    },
    {
        "industry": "Y tế, Bệnh viện & Chăm sóc Sức khỏe (Healthcare & Clinical Operations)",
        "keywords": [
            "patient", "diagnosis", "admission", "discharge", "lab", "medication", "hospital",
            "doctor", "clinic", "symptom", "bệnh nhân", "chẩn đoán", "nhập viện", "xuất viện", "xét nghiệm"
        ],
        "system_single": "Hệ thống Quản lý Bệnh viện (HIS / EHR)",
        "system_multi": "Hệ thống Liên thông Y tế Đa cơ sở (Healthcare Information Exchange)",
        "event_desc": "một lượt khám, nhập viện hoặc hồ sơ lâm sàng ghi nhận thông tin bệnh nhân, chẩn đoán, chỉ định điều trị và kết quả đầu ra"
    }
]


def run_data_detective_python(tables: dict, dataset_label: str) -> dict:
    """
    Mục 9: Động cơ Suy luận Nghiệp vụ Data Detective (Python thuần - 0 API Call)
    Thực hiện tuần tự 4 bước:
    1. Variable Fingerprinting (Core Entities, Domain Jargons, Outcome Signals)
    2. Business Model & Source Deduction
    3. Collection Purpose & Use Cases
    4. Business Narrative Synthesis (4 phần chuẩn)
    """
    all_cols_with_table = []
    total_rows = 0
    total_cols = 0
    missing_total = 0

    for tname, df in tables.items():
        total_rows += len(df)
        total_cols += len(df.columns)
        missing_total += int(df.isna().sum().sum())
        for c in df.columns:
            all_cols_with_table.append((tname, c, df[c]))

    # Bước 1: Quét dấu vân tay biến số (Variable Fingerprinting)
    core_entities = []
    outcome_signals = []
    time_vars = []
    price_value_vars = []
    channel_segment_vars = []
    branch_provider_vars = []

    for tname, col, series in all_cols_with_table:
        low = str(col).lower().strip()
        nunique = int(series.nunique(dropna=True))

        # Core Entities
        if any(k in low for k in ["id", "mã", "ma_", "code", "sku", "policy", "account", "booking", "order", "patient", "emp"]):
            core_entities.append((tname, col, nunique))

        # Outcome / Target Signals
        if any(k in low for k in [
            "cancel", "churn", "fraud", "status", "rating", "profit", "return", "refund",
            "attrition", "default", "target", "label", "delay", "hủy", "trạng thái", "lợi nhuận", "hoàn"
        ]):
            outcome_signals.append((tname, col, series))

        # Time & Lead-time variables
        if any(k in low for k in [
            "date", "time", "month", "year", "week", "day", "quarter", "lead_time", "arrival",
            "tenure", "ngày", "tháng", "năm", "quý", "thời gian"
        ]):
            time_vars.append((tname, col))

        # Price / Revenue / Discount variables
        if any(k in low for k in [
            "price", "adr", "revenue", "sales", "amount", "cost", "fee", "discount", "voucher",
            "charge", "salary", "balance", "loan", "gmv", "giá", "doanh thu", "chi phí", "chiết khấu", "lương"
        ]):
            price_value_vars.append((tname, col))

        # Channel / Segment / Geography variables
        if any(k in low for k in [
            "segment", "channel", "country", "region", "city", "market", "source", "category",
            "type", "tier", "plan", "department", "gender", "kênh", "phân khúc", "khu vực", "thành phố", "loại"
        ]):
            channel_segment_vars.append((tname, col))

        # Branch / Multi-provider indicator
        if any(k in low for k in [
            "hotel", "branch", "store", "warehouse", "hospital", "clinic", "vendor", "seller",
            "merchant", "provider", "chi nhánh", "cửa hàng", "kho", "nhà cung cấp"
        ]):
            if 2 <= nunique <= 500:
                branch_provider_vars.append((tname, col, nunique))

    # So khớp ngành nghề từ Domain Jargons
    best_profile = None
    best_score = 0
    matched_jargons = []

    for prof in DOMAIN_PROFILES:
        hits = []
        for tname, col, _ in all_cols_with_table:
            low = str(col).lower()
            for kw in prof["keywords"]:
                if kw in low:
                    hits.append(col)
                    break
        unique_hits = list(dict.fromkeys(hits))
        if len(unique_hits) > best_score:
            best_score = len(unique_hits)
            best_profile = prof
            matched_jargons = unique_hits

    if best_profile and best_score >= 2:
        industry_name = best_profile["industry"]
        confidence_label = f"Cao ({min(96, 72 + best_score * 4)}% — khớp {best_score} biến đặc thù ngành)"
        is_multi = len(branch_provider_vars) > 0
        source_system = best_profile["system_multi"] if is_multi else best_profile["system_single"]
        if is_multi:
            b_col = branch_provider_vars[0]
            owner_model = (
                f"Đơn vị vận hành đa điểm / nền tảng trung gian (phát hiện cột `{b_col[1]}` có **{b_col[2]}** đơn vị/chi nhánh phân biệt), "
                f"trích xuất từ **{source_system}**."
            )
        else:
            owner_model = (
                f"Đơn vị cung cấp dịch vụ / vận hành trực tiếp (dữ liệu tập trung vào một hệ thống vận hành thống nhất, "
                f"không tách nhiều nhà cung cấp độc lập), trích xuất từ **{source_system}**."
            )
        event_nature = f"Mỗi dòng dữ liệu đại diện cho {best_profile['event_desc']}."
    else:
        industry_name = "Vận hành Kinh doanh & Giao dịch Tổng hợp (General Business Operations)"
        confidence_label = "Trung bình (74% — suy luận từ cấu trúc định danh, thời gian và chỉ số đo lường)"
        is_multi = len(branch_provider_vars) > 0
        source_system = "Hệ thống Quản trị Doanh nghiệp (ERP / CRM / BI Data Warehouse)"
        owner_model = (
            f"Doanh nghiệp vận hành {'đa chi nhánh/đơn vị' if is_multi else 'trực tiếp'} sử dụng **{source_system}** để lưu vết hoạt động."
        )
        event_nature = "Mỗi dòng dữ liệu ghi nhận một giao dịch nghiệp vụ, hồ sơ đối tượng hoặc trạng thái vận hành tại một mốc thời gian."

    # Phần 2: Manh mối từ các cụm biến đặc trưng (3–5 nhóm biến)
    variable_clues = []
    if matched_jargons:
        sample_j = ", ".join(f"`{c}`" for c in matched_jargons[:6])
        variable_clues.append(
            f"**Nhóm biến đặc thù ngành ({sample_j}):** Đây là 'dấu vân tay' trực tiếp xác nhận lĩnh vực **{industry_name}**, "
            f"phản ánh các tham số lõi trong quy trình tác nghiệp thực tế."
        )
    if core_entities:
        ent_str = ", ".join(f"`{c[1]}` ({c[2]:,} giá trị)" for c in core_entities[:4])
        variable_clues.append(
            f"**Nhóm biến định danh thực thể ({ent_str}):** Đóng vai trò khóa theo dõi vòng đời từng đối tượng/giao dịch, "
            f"cho phép truy vết lịch sử lặp lại và ghép nối dữ liệu giữa các bộ phận."
        )
    if outcome_signals:
        out_str = ", ".join(f"`{c[1]}`" for c in outcome_signals[:4])
        first_out_col, first_out_s = outcome_signals[0][1], outcome_signals[0][2]
        top_vals = first_out_s.dropna().astype(str).value_counts().head(3).to_dict()
        top_vals_txt = ", ".join(f"'{k}' ({v:,} dòng)" for k, v in top_vals.items())
        variable_clues.append(
            f"**Nhóm biến kết quả / cờ hiệu rủi ro ({out_str}):** Tiết lộ bài toán trọng tâm mà doanh nghiệp muốn kiểm soát. "
            f"Ví dụ biến `{first_out_col}` ghi nhận phân bổ: {top_vals_txt}."
        )
    if time_vars:
        t_str = ", ".join(f"`{c[1]}`" for c in time_vars[:4])
        variable_clues.append(
            f"**Nhóm biến thời gian & độ trễ ({t_str}):** Ghi lại nhịp độ vận hành từ lúc khởi tạo đến khi hoàn tất sự kiện, "
            f"giúp đo lường tính mùa vụ và thời gian chờ xử lý."
        )
    if price_value_vars:
        p_str = ", ".join(f"`{c[1]}`" for c in price_value_vars[:4])
        variable_clues.append(
            f"**Nhóm biến giá trị tài chính ({p_str}):** Đo lường quy mô dòng tiền, đơn giá, mức chiết khấu hoặc hiệu quả sinh lời trên từng bản ghi."
        )

    # Phần 3: Mục đích thu thập dữ liệu (Why)
    collection_purposes = []
    if outcome_signals:
        out_cols = ", ".join(f"`{c[1]}`" for c in outcome_signals[:3])
        collection_purposes.append(
            f"**Kiểm soát rủi ro, hủy đơn & thất thoát vận hành:** Dựa trên sự xuất hiện của các biến kết quả {out_cols}, "
            f"doanh nghiệp lưu trữ dữ liệu này để phát hiện sớm nguyên nhân gây hỏng/hủy giao dịch và xây dựng ngưỡng cảnh báo."
        )
    if price_value_vars:
        p_cols = ", ".join(f"`{c[1]}`" for c in price_value_vars[:3])
        collection_purposes.append(
            f"**Tối ưu doanh thu, đơn giá & biên lợi nhuận:** Thông qua các biến tài chính {p_cols}, "
            f"bộ phận kinh doanh theo dõi sức mua, đánh giá tác động của chính sách giá/khuyến mãi lên tổng doanh thu."
        )
    if channel_segment_vars:
        ch_cols = ", ".join(f"`{c[1]}`" for c in channel_segment_vars[:3])
        collection_purposes.append(
            f"**Phân khúc khách hàng & đo lường hiệu quả kênh bán:** Các biến phân loại {ch_cols} giúp doanh nghiệp nhận diện "
            f"nhóm khách hàng mang lại giá trị cao nhất và tối ưu ngân sách phân bổ theo từng kênh/khu vực."
        )
    if time_vars:
        tm_cols = ", ".join(f"`{c[1]}`" for c in time_vars[:3])
        collection_purposes.append(
            f"**Dự báo nhu cầu theo mùa vụ & hoạch định nguồn lực:** Chuỗi biến thời gian {tm_cols} phục vụ việc dự báo "
            f"cao điểm – thấp điểm để chủ động điều phối hàng hóa, công suất và nhân sự."
        )
    if not collection_purposes:
        collection_purposes.append(
            "**Lưu trữ & chuẩn hóa báo cáo quản trị định kỳ:** Tổng hợp toàn bộ nhật ký hoạt động thành một nguồn dữ liệu tập trung phục vụ theo dõi KPI."
        )

    # Phần 4: Giả định cần xác nhận (Ambiguities & Verification)
    ambiguities = []
    if price_value_vars:
        ambiguities.append(
            f"**Đơn vị tiền tệ & cách ghi nhận thuế/phí:** Các cột giá trị như `{price_value_vars[0][1]}` chưa nêu rõ đơn vị tính (VND, USD hay nghìn đồng) "
            f"và đã bao gồm VAT/chiết khấu hay chưa — *Bạn vui lòng xác nhận đơn vị tiền tệ chuẩn của bảng này?*"
        )
    if not branch_provider_vars:
        ambiguities.append(
            "**Phạm vi tổ chức (1 cơ sở hay chuỗi nhiều chi nhánh):** Dữ liệu không có cột phân tách mã chi nhánh/cửa hàng độc lập. "
            "*Đây là dữ liệu của một đơn vị duy nhất hay đã gộp chung toàn hệ thống?*"
        )
    else:
        b_col = branch_provider_vars[0]
        ambiguities.append(
            f"**Quy chuẩn định danh đơn vị (`{b_col[1]}`):** Cột `{b_col[1]}` có {b_col[2]} giá trị khác nhau — "
            f"*Đây là các chi nhánh nội bộ trực thuộc cùng một công ty hay các đối tác độc lập trên nền tảng?*"
        )

    return {
        "total_rows": total_rows,
        "total_cols": total_cols,
        "missing_total": missing_total,
        "industry": industry_name,
        "confidence": confidence_label,
        "owner_model": owner_model,
        "event_nature": event_nature,
        "variable_clues": variable_clues[:5],
        "collection_purposes": collection_purposes[:4],
        "ambiguities": ambiguities[:2]
    }


def render_data_detective_ui(detective: dict, dataset_label: str):
    with st.container(border=True):
        st.markdown(f"### 🕵️ Hồ sơ Giải mã Nghiệp vụ (Data Detective — Python Thuần 0 API)")
        st.caption(f"Suy luận tự động từ cấu trúc cột và mẫu giá trị thực tế của tệp **{dataset_label}**")

        st.markdown("#### 1. Chân dung Nghiệp vụ & Mô hình Hoạt động (Business Identity Deduction)")
        st.markdown(f"- **Ngành nghề / Lĩnh vực:** **{detective['industry']}** *(Mức độ tự tin: {detective['confidence']})*")
        st.markdown(f"- **Đơn vị sở hữu giả định & Mô hình vận hành:** {detective['owner_model']}")
        st.markdown(f"- **Bản chất dữ liệu:** {detective['event_nature']}")

        st.markdown("#### 2. Manh mối từ Các Cụm Biến Đặc trưng (Evidence from Variables)")
        for clue in detective["variable_clues"]:
            st.markdown(f"- {clue}")

        st.markdown("#### 3. Mục đích Thu thập Dữ liệu (Why This Data Was Collected)")
        for idx_p, purp in enumerate(detective["collection_purposes"], 1):
            st.markdown(f"{idx_p}. {purp}")

        st.markdown("#### 4. Giả định Cần Xác nhận (Ambiguities & Verification)")
        for amb in detective["ambiguities"]:
            st.markdown(f"- {amb}")


# ==============================================================================
# ---------- MỤC 11: VISUAL DATA FORENSICS & ISSUE DETECTION (PYTHON 0 API) -----
# ==============================================================================
def detect_issues_forensic_python(selected_charts: list) -> dict:
    """
    Mục 11: Quy trình Đọc Biểu đồ & Tìm Issue 5 Bước (Python thuần - 0 API Call)
    Trả về cấu trúc 4 phần cho từng biểu đồ + phân tích phân kỳ chéo:
    1. chart_audit (Giải phẫu biểu đồ & Bẫy hiển thị)
    2. issues (6 dạng Issue đặc trưng + Fact + Hypothesis + Cách kiểm chứng)
    3. false_positives (False-Positive Watchlist)
    4. top_takeaway (Tóm tắt ưu tiên xử lý)
    """
    all_issues = []
    per_chart_forensics = {}
    summary_pairs = []
    total_fp_count = 0

    for idx_c, c_spec in enumerate(selected_charts):
        records = c_spec.get("records") or []
        x_col = str(c_spec.get("x_col", ""))
        y_col = str(c_spec.get("y_col", ""))
        c_type = str(c_spec.get("chart_type", "Bar"))
        title = str(c_spec.get("title", f"Biểu đồ #{idx_c + 1}"))

        if not records or not x_col or not y_col:
            per_chart_forensics[idx_c] = {
                "chart_audit": "Thiếu dữ liệu đầu vào để giải phẫu trục X/Y.",
                "caveats": [],
                "issues": [],
                "false_positives": [],
                "top_takeaway": "Chưa đủ dữ liệu trên biểu đồ này."
            }
            continue

        df = pd.DataFrame(records).copy()
        if x_col not in df.columns or y_col not in df.columns:
            per_chart_forensics[idx_c] = {
                "chart_audit": "Không khớp tên cột trục X/Y.",
                "caveats": [],
                "issues": [],
                "false_positives": [],
                "top_takeaway": "Kiểm tra lại cấu hình cột của biểu đồ."
            }
            continue

        df = df[df[x_col].astype(str).str.strip().str.lower() != "tổng cộng"].copy()
        df[y_col] = pd.to_numeric(df[y_col], errors="coerce")
        df = df.dropna(subset=[y_col]).reset_index(drop=True)

        if len(df) < 2:
            per_chart_forensics[idx_c] = {
                "chart_audit": f"Loại biểu đồ: {c_type} | Trục X: `{x_col}` | Trục Y: `{y_col}` (chỉ có {len(df)} điểm).",
                "caveats": ["Cỡ mẫu quá nhỏ (< 2 điểm) nên không đủ cơ sở đo xu hướng."],
                "issues": [],
                "false_positives": ["Biến động trên biểu đồ dưới 2 điểm dữ liệu không mang ý nghĩa thống kê."],
                "top_takeaway": "Cần mở rộng bộ lọc hoặc chọn chiều phân tích có nhiều nhóm hơn."
            }
            continue

        vals = df[y_col].astype(float).tolist()
        labels = df[x_col].astype(str).tolist()
        n_pts = len(vals)
        total_v = sum(abs(v) for v in vals)
        mean_v = float(np.mean(vals))
        median_v = float(np.median(vals))
        std_v = float(np.std(vals))
        max_v = max(vals)
        min_v = min(vals)
        max_idx = vals.index(max_v)
        min_idx = vals.index(min_v)
        max_lbl = labels[max_idx]
        min_lbl = labels[min_idx]
        step_est = (max_v - min_v) / 4.0 if max_v != min_v else 0.0

        summary_pairs.append((title, x_col, y_col, max_lbl, max_v, min_lbl, min_v, mean_v))

        # Bước 1 & 2: Giải phẫu biểu đồ & Kiểm tra bẫy trực quan
        is_time_axis = (
            c_type in {"Line", "Area"}
            or any(k in x_col.lower() for k in ["date", "ngày", "ngay", "tháng", "month", "năm", "year", "quý", "quarter", "week", "tuần"])
        )
        caveats = []
        false_positives = []

        # Bẫy 1: Trục tung cắt cụt (Truncated / Non-zero baseline)
        if min_v > 0 and max_v > 0 and (min_v / max_v) >= 0.78:
            spread_pct = ((max_v - min_v) / max_v) * 100.0
            caveats.append(
                f"Cảnh báo thang đo hẹp (Truncated Scale Risk): Giá trị dao động trong khoảng hẹp từ {min_v:,.2f} đến {max_v:,.2f} "
                f"(chênh lệch thực chất chỉ {spread_pct:.1f}%), tránh nhầm lẫn độ dốc hình ảnh là biến động sốc."
            )
            false_positives.append(
                f"Chênh lệch giữa '{max_lbl}' ({max_v:,.2f}) và '{min_lbl}' ({min_v:,.2f}) chỉ là {spread_pct:.1f}% trên nền giá trị cao — "
                f"dễ gây ảo giác sụt giảm mạnh nếu biểu đồ tự động cắt gốc trục tung."
            )

        # Bẫy 2: Điểm cuối chu kỳ thời gian có dấu hiệu chưa khép kín
        trailing_incomplete = False
        if is_time_axis and n_pts >= 4 and vals[-2] > 0:
            last_drop_pct = ((vals[-2] - vals[-1]) / abs(vals[-2])) * 100.0
            if last_drop_pct >= 55.0:
                trailing_incomplete = True
                caveats.append(
                    f"Lưu ý điểm cuối chuỗi thời gian ('{labels[-1]}'): Giảm -{last_drop_pct:.1f}% so với kỳ liền trước ('{labels[-2]}'), "
                    f"cần kiểm tra xem kỳ '{labels[-1]}' đã chốt đủ ngày dữ liệu hay chưa."
                )
                false_positives.append(
                    f"Cú rơi tại mốc cuối '{labels[-1]}' ({vals[-1]:,.2f} so với {vals[-2]:,.2f} ở '{labels[-2]}') có thể là báo động giả "
                    f"nếu tệp dữ liệu được xuất giữa kỳ chưa khóa sổ."
                )

        # Bẫy 3: Cỡ mẫu ít nhóm
        if n_pts < 4:
            caveats.append(f"Biểu đồ chỉ có {n_pts} nhóm trên trục `{x_col}`, độ nhạy cao khi so sánh tỷ trọng.")
            false_positives.append(f"Với {n_pts} điểm dữ liệu, tỷ trọng % mỗi nhóm tự nhiên đã cao, cần đối chiếu thêm cỡ mẫu tuyệt đối.")

        chart_audit_text = (
            f"**Loại biểu đồ:** `{c_type}` | **Trục hoành (X):** `{x_col}` ({n_pts} mốc/nhóm) | "
            f"**Trục tung (Y):** `{y_col}` (Min: `{min_v:,.2f}`, Max: `{max_v:,.2f}`, Bước chia lưới ~`{step_est:,.2f}`)."
        )
        if not caveats:
            caveats.append("Biểu đồ rõ ràng, thang đo nhất quán, đủ cơ sở đọc số liệu chính xác.")

        # Bước 3: Quét 6 Dạng Issue Đặc trưng
        c_issues = []

        # Dạng 1: Sharp Spike / Sudden Drop (Đột biến tăng/giảm sốc)
        if n_pts >= 3 and median_v != 0:
            if max_v >= median_v * 2.3 and max_v > 0:
                spike_mult = max_v / abs(median_v)
                prev_ctx = f"trước đó '{labels[max_idx - 1]}' = {vals[max_idx - 1]:,.2f}" if max_idx > 0 else "đầu chuỗi"
                next_ctx = f"sau đó '{labels[max_idx + 1]}' = {vals[max_idx + 1]:,.2f}" if max_idx < n_pts - 1 else "cuối chuỗi"
                iss = {
                    "chart_title": title,
                    "severity": "High",
                    "pattern": "Sharp Spike / Sudden Drop",
                    "title": f"Đột biến tăng vọt tại '{max_lbl}' (gấp {spike_mult:.1f}x trung vị)",
                    "exact_evidence": (
                        f"Tại '{max_lbl}', `{y_col}` đạt **{max_v:,.2f}** (so với mức trung vị toàn biểu đồ là {median_v:,.2f}; "
                        f"bối cảnh lân cận: {prev_ctx}, {next_ctx})."
                    ),
                    "why_issue": "Tạo áp lực quá tải cục bộ lên năng lực phục vụ/tồn kho hoặc làm sai lệch kế hoạch dự báo trung bình.",
                    "hypothesis": "Có thể do chiến dịch khuyến mãi ngắn hạn, sự kiện mùa vụ đột xuất hoặc ghi nhận gộp giao dịch lô lớn.",
                    "verification_step": f"Tách lớp (breakdown) riêng mốc '{max_lbl}' theo kênh bán, loại sản phẩm hoặc mã giao dịch để xác nhận nguồn gốc."
                }
                c_issues.append(iss)

            if min_v < 0:
                iss = {
                    "chart_title": title,
                    "severity": "Critical",
                    "pattern": "Sharp Spike / Sudden Drop",
                    "title": f"Phát hiện giá trị âm bất thường tại '{min_lbl}' ({min_v:,.2f})",
                    "exact_evidence": f"Nhóm/mốc '{min_lbl}' ghi nhận `{y_col}` = **{min_v:,.2f}** (âm sâu dưới ngưỡng 0; trung bình biểu đồ: {mean_v:,.2f}).",
                    "why_issue": "Gây thất thoát trực tiếp (lỗ ròng, hoàn hủy vượt doanh thu) hoặc phản ánh lỗi nhập liệu/hạch toán.",
                    "hypothesis": "Có thể do chiết khấu vượt biên lợi nhuận, tỷ lệ hoàn trả hàng tăng đột biến hoặc bản ghi điều chỉnh âm.",
                    "verification_step": f"Truy xuất toàn bộ bản ghi gốc thuộc nhóm '{min_lbl}' có `{y_col}` nhỏ hơn 0 để kiểm toán từng dòng."
                }
                c_issues.append(iss)

        # Dạng 2: Steep Step-Down / Funnel Drop-off (Sụt giảm bậc thang / Đứt gãy hành trình)
        if n_pts >= 3:
            biggest_drop_pct = 0.0
            drop_pair = None
            for i_step in range(1, n_pts):
                prev_v, curr_v = vals[i_step - 1], vals[i_step]
                if prev_v > 0 and curr_v < prev_v:
                    d_pct = ((prev_v - curr_v) / prev_v) * 100.0
                    # Bỏ qua nếu là điểm cuối nghi chưa chốt kỳ
                    if i_step == n_pts - 1 and trailing_incomplete:
                        continue
                    if d_pct > biggest_drop_pct:
                        biggest_drop_pct = d_pct
                        drop_pair = (labels[i_step - 1], prev_v, labels[i_step], curr_v)
            if drop_pair and biggest_drop_pct >= 40.0:
                iss = {
                    "chart_title": title,
                    "severity": "Critical" if biggest_drop_pct >= 60.0 else "High",
                    "pattern": "Steep Step-Down / Funnel Drop-off",
                    "title": f"Đứt gãy mạnh -{biggest_drop_pct:.1f}% từ '{drop_pair[0]}' sang '{drop_pair[2]}'",
                    "exact_evidence": (
                        f"`{y_col}` rơi thẳng từ **{drop_pair[1]:,.2f}** tại '{drop_pair[0]}' xuống còn **{drop_pair[3]:,.2f}** "
                        f"tại '{drop_pair[2]}' (mất {drop_pair[1] - drop_pair[3]:,.2f} đơn vị, tương đương -{biggest_drop_pct:.1f}%)."
                    ),
                    "why_issue": "Cho thấy điểm nghẽn nghiêm trọng trong chuyển đổi giữa hai giai đoạn hoặc sự sụt giảm mặt bằng hiệu suất.",
                    "hypothesis": "Có thể xuất phát từ rào cản trải nghiệm ở bước chuyển tiếp, hết hàng/nghẽn vận hành hoặc thay đổi chính sách tại thời điểm đó.",
                    "verification_step": f"So sánh tỷ lệ chuyển đổi và phân bổ lý do thất bại giữa '{drop_pair[0]}' và '{drop_pair[2]}'."
                }
                c_issues.append(iss)

        # Dạng 4: Persistent Underperformance / Outlier Segment (Nhóm kém hẳn phần còn lại / Tập trung Pareto)
        if total_v > 0 and max_v > 0 and n_pts >= 3:
            top1_share = (max_v / total_v) * 100.0
            if top1_share >= 48.0:
                iss = {
                    "chart_title": title,
                    "severity": "High",
                    "pattern": "Persistent Underperformance / Outlier Segment",
                    "title": f"Mất cân bằng cấu trúc: '{max_lbl}' chiếm {top1_share:.1f}%, các nhóm còn lại lép vế",
                    "exact_evidence": (
                        f"'{max_lbl}' đạt **{max_v:,.2f}/{total_v:,.2f}** ({top1_share:.1f}%), trong khi nhóm thấp nhất '{min_lbl}' "
                        f"chỉ đạt **{min_v:,.2f}** ({(min_v / total_v) * 100.0:.1f}%)."
                    ),
                    "why_issue": "Rủi ro phụ thuộc quá lớn vào một trụ cột duy nhất, đồng thời bỏ lỡ dư địa tăng trưởng ở các nhóm còn lại.",
                    "hypothesis": "Nguồn lực marketing/vận hành đang dồn lệch về '{max_lbl}' hoặc sản phẩm/dịch vụ ở các nhóm khác chưa khớp nhu cầu.",
                    "verification_step": "Kiểm tra biên lợi nhuận và tỷ lệ giữ chân khách hàng của từng nhóm để đánh giá hiệu quả thực chất."
                }
                c_issues.append(iss)

        # Dạng 5: Sustained Erosion (Xói mòn xu hướng qua nhiều kỳ liên tiếp)
        if is_time_axis and n_pts >= 4:
            eff_vals = vals[:-1] if trailing_incomplete else vals
            eff_labels = labels[:-1] if trailing_incomplete else labels
            if len(eff_vals) >= 3:
                consecutive_drops = sum(1 for k in range(1, len(eff_vals)) if eff_vals[k] < eff_vals[k - 1])
                if consecutive_drops >= max(2, len(eff_vals) - 2) and eff_vals[-1] < eff_vals[0] * 0.85:
                    erosion_pct = ((eff_vals[0] - eff_vals[-1]) / abs(eff_vals[0])) * 100.0 if eff_vals[0] != 0 else 0
                    iss = {
                        "chart_title": title,
                        "severity": "Critical" if erosion_pct >= 30.0 else "High",
                        "pattern": "Sustained Erosion",
                        "title": f"Xói mòn xu hướng liên tục -{erosion_pct:.1f}% từ '{eff_labels[0]}' đến '{eff_labels[-1]}'",
                        "exact_evidence": (
                            f"`{y_col}` suy giảm qua {consecutive_drops}/{len(eff_vals) - 1} nhịp liên tiếp: từ **{eff_vals[0]:,.2f}** "
                            f"('{eff_labels[0]}') xuống **{eff_vals[-1]:,.2f}** ('{eff_labels[-1]}')."
                        ),
                        "why_issue": "Suy giảm âm ỉ nhưng kéo dài làm bào mòn nền tảng doanh thu/hiệu suất nếu không can thiệp kịp thời.",
                        "hypothesis": "Có thể do sức hút sản phẩm giảm dần, đối thủ cạnh tranh gia tăng hoặc trải nghiệm khách hàng xuống cấp theo thời gian.",
                        "verification_step": "Phân tách khách hàng mới (Acquisition) và khách hàng quay lại (Retention) qua từng kỳ để tìm nguồn xói mòn."
                    }
                    c_issues.append(iss)

        # Dạng 6: Volatility / Instability Spike (Biến động giật cục bất thường)
        if n_pts >= 4 and mean_v != 0:
            cv = std_v / abs(mean_v)
            if cv >= 0.65 and not c_issues:
                iss = {
                    "chart_title": title,
                    "severity": "Medium",
                    "pattern": "Volatility / Instability Spike",
                    "title": f"Biến động giật cục cao (Hệ số biến thiên CV = {cv:.2f})",
                    "exact_evidence": (
                        f"Độ lệch chuẩn đạt **{std_v:,.2f}** so với trung bình **{mean_v:,.2f}**; "
                        f"biên độ dao động từ {min_v:,.2f} ('{min_lbl}') đến {max_v:,.2f} ('{max_lbl}')."
                    ),
                    "why_issue": "Hiệu suất thiếu ổn định gây khó khăn cho việc dự báo ngân sách, tồn kho và cam kết chất lượng dịch vụ.",
                    "hypothesis": "Hoạt động vận hành đang chịu tác động mạnh bởi các yếu tố thời điểm hoặc thiếu quy trình chuẩn hóa đồng đều.",
                    "verification_step": "Đối chiếu các đỉnh/đáy dao động với lịch chạy chương trình hoặc biến động nhân sự/nguồn cung."
                }
                c_issues.append(iss)

        # Sắp xếp mức độ nghiêm trọng Critical -> High -> Medium
        sev_rank = {"Critical": 0, "High": 1, "Medium": 2}
        c_issues.sort(key=lambda x: sev_rank.get(x["severity"], 3))
        all_issues.extend(c_issues)
        total_fp_count += len(false_positives)

        if c_issues:
            top_iss = c_issues[0]
            takeaway_txt = (
                f"Ưu tiên xử lý ngay **{top_iss['title']}** ({top_iss['pattern']}). "
                f"Cần thực hiện ngay bước kiểm chứng: {top_iss['verification_step']}"
            )
        else:
            takeaway_txt = (
                f"Biểu đồ `{title}` chưa ghi nhận Issue vượt ngưỡng cảnh báo nghiêm trọng; "
                f"duy trì theo dõi định kỳ và đối chiếu thêm chiều phân tích phụ."
            )

        per_chart_forensics[idx_c] = {
            "chart_audit": chart_audit_text,
            "caveats": caveats,
            "issues": c_issues,
            "false_positives": false_positives,
            "top_takeaway": takeaway_txt
        }

    # Dạng 3: Negative Divergence (Phân kỳ bất lợi chéo giữa 2 biểu đồ)
    divergence_issues = []
    if len(summary_pairs) >= 2:
        for i_p in range(len(summary_pairs)):
            for j_p in range(i_p + 1, len(summary_pairs)):
                p1, p2 = summary_pairs[i_p], summary_pairs[j_p]
                if p1[1] == p2[1] and p1[2] != p2[2] and p1[3] != p2[3]:
                    div = {
                        "chart_title": f"{p1[0]}  ⇄  {p2[0]}",
                        "severity": "High",
                        "pattern": "Negative Divergence",
                        "title": f"Phân kỳ bất lợi giữa `{p1[2]}` và `{p2[2]}` trên cùng trục `{p1[1]}`",
                        "exact_evidence": (
                            f"Trên biểu đồ 1, '{p1[3]}' dẫn đầu về `{p1[2]}` ({p1[4]:,.2f}), nhưng trên biểu đồ 2, "
                            f"'{p2[3]}' mới là nhóm cao nhất về `{p2[2]}` ({p2[6]:,.2f})."
                        ),
                        "why_issue": "Khối lượng/quy mô tăng nhưng không chuyển hóa tương ứng sang chỉ số hiệu quả/chất lượng còn lại.",
                        "hypothesis": "Nhóm dẫn đầu về quy mô có thể đang bị bào mòn biên lợi nhuận do giảm giá sâu hoặc phát sinh chi phí/tỷ lệ hủy cao.",
                        "verification_step": f"Ghép chung `{p1[2]}` và `{p2[2]}` trên cùng một bảng Pivot theo `{p1[1]}` để tính tỷ suất hiệu quả."
                    }
                    divergence_issues.append(div)
                    all_issues.append(div)
                    break
            if divergence_issues:
                break

    return {
        "all_issues": all_issues,
        "per_chart": per_chart_forensics,
        "divergence_issues": divergence_issues,
        "total_fp_count": total_fp_count
    }


def render_forensic_issue_cards_ui(issues_list: list):
    if not issues_list:
        st.success("✅ **Chart Audit sạch:** Không phát hiện dấu hiệu bất thường vượt ngưỡng pháp y định lượng trên biểu đồ này.")
        return

    for iss in issues_list:
        sev = iss.get("severity", "Medium")
        css_cls = "forensic-critical" if sev == "Critical" else ("forensic-high" if sev == "High" else "forensic-medium")
        badge = "🔴 CRITICAL" if sev == "Critical" else ("🟠 HIGH" if sev == "High" else "🟡 MEDIUM")
        t_safe = html.escape(str(iss.get("title", "")))
        p_safe = html.escape(str(iss.get("pattern", "")))

        st.markdown(
            f"""
            <div class="forensic-issue-box {css_cls}">
                <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:6px; margin-bottom:6px;">
                    <span style="font-weight:800; font-size:0.98rem; color:#0F172A;">{badge} — {t_safe}</span>
                    <span style="font-size:0.75rem; font-weight:700; background:#FFFFFF; border:1px solid #CBD5E1; padding:2px 9px; border-radius:999px; color:#334155;">
                        Dạng: {p_safe}
                    </span>
                </div>
            </div>
            """,
            unsafe_allow_html=True
        )
        c_fact, c_hyp = st.columns(2, gap="medium")
        with c_fact:
            st.markdown(f"- **📌 Bằng chứng trên biểu đồ (Exact Graph Evidence):** {iss.get('exact_evidence', '')}")
            st.markdown(f"- **⚠️ Vì sao đây là Issue:** {iss.get('why_issue', '')}")
        with c_hyp:
            st.markdown(f"- **💡 Giả thuyết nguyên nhân (Hypothesis):** *{iss.get('hypothesis', '')}*")
            st.markdown(f"- **🔎 Cách kiểm chứng tiếp theo:** {iss.get('verification_step', '')}")


# ==============================================================================
# ---------- MỤC 6 & MỤC 7: TRÍ NHỚ 2 ĐOẠN CHAT GẦN NHẤT + CHAT AGENT TAB 8 ---
# ==============================================================================
SENIOR_ANALYST_INSTRUCTIONS = """
Bạn là Senior Data Analyst & BI Consultant của La Roja Company.
Hãy phân tích dữ liệu chính xác, bám sát con số thực tế, trình bày 100% tiếng Việt có dấu chuẩn xác, ngắn gọn, súc tích và đi thẳng vào bản chất nghiệp vụ.
"""


def build_cross_chat_memory_context(chats: dict, current_cid: str, max_prev_chats: int = 2) -> tuple:
    """
    Mục 6: Trích xuất ngữ cảnh từ tối đa 2 đoạn chat gần nhất trước đoạn chat hiện tại.
    Trả về (context_text, list_of_remembered_titles)
    """
    other_chats = [
        (cid, cdata) for cid, cdata in chats.items()
        if cid != current_cid and (cdata.get("messages") or [])
    ]
    recent_two = other_chats[-max_prev_chats:]
    if not recent_two:
        return "", []

    blocks = []
    titles = []
    for idx_m, (_, cdata) in enumerate(recent_two, 1):
        c_title = cdata.get("title", f"Đoạn chat #{idx_m}")
        titles.append(c_title)
        msgs = cdata.get("messages") or []
        tail_msgs = msgs[-4:]
        lines = [f"[Đoạn chat trước #{idx_m}: {c_title}]"]
        for m in tail_msgs:
            role_lbl = "Người dùng" if m.get("role") == "user" else "La Roha Agent"
            snippet = str(m.get("content", "")).strip().replace("\n", " ")[:240]
            lines.append(f"  - {role_lbl}: {snippet}")
        blocks.append("\n".join(lines))

    return "\n\n".join(blocks), titles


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


def _get_ordered_keys() -> list:
    ordered = []
    for k_name in ["api_key_query", "api_key_insight", "api_key_strategy"]:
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
        return f"⚠️ {stage}: API Key tạm hết hạn mức (429 Quota). Hãy thử Key khác."
    if "503" in msg or "overloaded" in msg.lower():
        return f"⚠️ {stage}: Máy chủ Gemini AI đang quá tải (503). Vui lòng thử lại sau giây lát."
    if "API_KEY_INVALID" in msg or "400" in msg:
        return f"⚠️ {stage}: Google AI Studio API Key không hợp lệ. Vui lòng kiểm tra lại Key."
    return f"⚠️ {stage}: {msg[:220]}"


def ask_llm(prompt: str):
    if not HAS_GENAI:
        raise RuntimeError("Thiếu thư viện google-generativeai trong requirements.txt")
    keys = _get_ordered_keys()
    if not keys:
        raise RuntimeError("Chưa cấu hình Google AI Studio API Key.")

    last_err = None
    for label, api_key in keys:
        genai.configure(api_key=api_key)
        for m_name in ["gemini-2.5-flash", "gemini-2.0-flash", "gemini-1.5-flash"]:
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


def ask_vision(question: str, img_b64: str, current_history: list, cross_chat_ctx: str):
    if not HAS_GENAI:
        raise RuntimeError("Thiếu thư viện google-generativeai trong requirements.txt")
    keys = _get_ordered_keys()
    if not keys:
        raise RuntimeError("Chưa cấu hình Google AI Studio API Key.")

    img_bytes = base64.b64decode(img_b64)
    curr_hist_txt = "\n".join(f"{m['role']}: {str(m.get('content', ''))[:260]}" for m in current_history[-6:])
    prompt = f"""
{SENIOR_ANALYST_INSTRUCTIONS}
NGỮ CẢNH ĐOẠN CHAT HIỆN TẠI:
{curr_hist_txt or "(Chưa có tin nhắn trước)"}

TRÍ NHỚ 2 ĐOẠN CHAT GẦN NHẤT:
{cross_chat_ctx or "(Không có)"}

Hãy phân tích hình ảnh biểu đồ này và trả lời yêu cầu sau của người dùng bằng tiếng Việt có dấu chuẩn xác:
{question}
"""
    last_err = None
    for label, api_key in keys:
        genai.configure(api_key=api_key)
        for m_name in ["gemini-2.5-flash", "gemini-2.0-flash"]:
            try:
                model = genai.GenerativeModel(m_name)
                resp = model.generate_content([prompt, {"mime_type": "image/png", "data": img_bytes}])
                txt = getattr(resp, "text", "") or ""
                if txt.strip():
                    return txt.strip(), f"{label} ({m_name})"
            except Exception as e:
                last_err = e
                continue
    raise last_err or RuntimeError("Không thể phân tích hình ảnh biểu đồ.")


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


def _sql_blocks(text):
    blocks = re.findall(r"`{3}sql\s*(.*?)`{3}", text, flags=re.S | re.I)
    if not blocks:
        blocks = re.findall(r"`{3}\s*((?:SELECT|WITH)\b.*?)`{3}", text, flags=re.S | re.I)
    return [x.strip() for x in blocks if x.strip()]


def _parse_plan(text, prefix="A", limit=2):
    blocks = _sql_blocks(text)
    heads = re.findall(rf"^#{{2,4}}\s*({prefix}\d+)\s*\|\s*(.+?)\s*$", text, flags=re.M | re.I)
    out = []
    for i, sql in enumerate(blocks[:limit], 1):
        ident, title = heads[i - 1] if i <= len(heads) else (f"{prefix}{i}", f"Bảng phân tích {i}")
        out.append({"id": ident.upper(), "title": title.strip(), "sql": sql})
    return out


def ask_agent_with_memory(question: str, current_history: list, cross_chat_ctx: str, tables: dict, force_deep: bool = False):
    schema_text = build_schema_description(tables)
    curr_hist = "\n".join(f"{m['role']}: {str(m.get('content', ''))[:320]}" for m in current_history[-8:])
    fence = "`" * 3

    prompt_sql = f"""
You are the BI PIVOT & ANALYST stage of La Roha Agent.
USER QUESTION: {question}

CURRENT CHAT CONTEXT (including restored Backup JSON history if any):
{curr_hist or "(Empty)"}

MEMORY FROM LAST 2 CHATS:
{cross_chat_ctx or "(None)"}

AVAILABLE TABLES & COLUMNS:
{schema_text}

Create 1 to 2 SQLite SELECT/WITH queries that directly answer the user's request (taking into account follow-up references from current chat or the last 2 chats).
Wrap column names with spaces, accents, or special characters in double quotes.
Return ONLY markdown blocks:
## A1 | short descriptive table title
{fence}sql
SELECT ...
{fence}
"""
    try:
        raw_sql, used_key = ask_llm(prompt_sql)
    except Exception as e:
        return {"answer": friendly_error(e, "Truy vấn dữ liệu"), "error": True, "is_vision": False, "primary_analyses": []}

    plan = _parse_plan(raw_sql, "A", 2)
    results = []
    for item in plan:
        df_q, chk = execute_query(item["sql"], tables)
        results.append({
            **item,
            "status": chk["status"],
            "messages": chk["messages"],
            "records": df_q.to_dict(orient="records"),
            "columns": df_q.columns.tolist()
        })

    usable = [x for x in results if x["status"] == "SAFE" and x["records"]]
    usable_digest = [{"id": x["id"], "title": x["title"], "rows": x["records"][:15]} for x in usable]

    prompt_reply = f"""
{SENIOR_ANALYST_INSTRUCTIONS}

CÂU HỎI HIỆN TẠI: {question}
NGỮ CẢNH ĐOẠN CHAT HIỆN TẠI:
{curr_hist or "(Mới bắt đầu)"}

TRÍ NHỚ 2 ĐOẠN CHAT GẦN NHẤT:
{cross_chat_ctx or "(Không có)"}

KẾT QUẢ SỐ LIỆU TRUY VẤN ĐƯỢC:
{usable_digest}

Hãy trả lời trực tiếp, mạch lạc, kế thừa tự nhiên ngữ cảnh từ đoạn chat hiện tại (kể cả lịch sử vừa khôi phục từ file JSON) và 2 đoạn chat gần nhất nếu có liên quan.
"""
    try:
        final_ans, _ = ask_llm(prompt_reply)
    except Exception:
        if usable:
            final_ans = f"Đã trích xuất thành công **{len(usable)} bảng dữ liệu** theo yêu cầu của bạn."
        else:
            final_ans = "Chưa trích xuất được bảng số liệu phù hợp. Bạn hãy nêu rõ tên cột cần phân tích nhé."

    return {
        "answer": final_ans,
        "primary_analyses": usable,
        "error": False,
        "is_vision": False,
        "used_key": used_key
    }


# ==============================================================================
# ---------- QUẢN LÝ PHIÊN CHAT & ĐỔI TÊN ĐOẠN CHAT (MỤC 5, 6, 7) --------------
# ==============================================================================
def create_chat():
    cid = str(uuid.uuid4())
    idx = len(st.session_state.get("chats", {})) + 1
    st.session_state.chats[cid] = {
        "title": f"Đoạn chat #{idx}",
        "messages": [],
        "updated_at": get_vn_now().strftime("%H:%M %d/%m")
    }
    st.session_state.current_chat_id = cid


def delete_chat(cid: str):
    if cid in st.session_state.chats:
        del st.session_state.chats[cid]
    if st.session_state.get("renaming_chat_id") == cid:
        st.session_state["renaming_chat_id"] = None
    if not st.session_state.chats:
        create_chat()
    elif st.session_state.current_chat_id == cid:
        st.session_state.current_chat_id = next(reversed(st.session_state.chats))


if "chats" not in st.session_state:
    st.session_state.chats = {}
if "current_chat_id" not in st.session_state or st.session_state.current_chat_id not in st.session_state.chats:
    create_chat()
if "renaming_chat_id" not in st.session_state:
    st.session_state["renaming_chat_id"] = None
if "show_sidebar_color_box" not in st.session_state:
    st.session_state["show_sidebar_color_box"] = False
for k_name in ["api_key_query", "api_key_insight", "api_key_strategy"]:
    if k_name not in st.session_state:
        st.session_state[k_name] = ""


# ==============================================================================
# ---------- UI HELPER: KPI CARDS ----------------------------------------------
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


def compute_powerbi_kpi_cards(df: pd.DataFrame) -> list:
    if df is None or df.empty:
        return []
    num_cols = [c for c in df.select_dtypes(include="number").columns if not _is_id_like(c)]
    if not num_cols:
        num_cols = df.select_dtypes(include="number").columns.tolist()

    metric_col = num_cols[0] if num_cols else None
    cards = [
        {"title": "📦 Tổng số dòng (Records)", "value": f"{len(df):,}", "sub": f"{len(df.columns)} trường dữ liệu"}
    ]
    if metric_col:
        s_valid = pd.to_numeric(df[metric_col], errors="coerce").dropna()
        total_val = s_valid.sum() if not s_valid.empty else 0
        avg_val = s_valid.mean() if not s_valid.empty else 0
        max_val = s_valid.max() if not s_valid.empty else 0
        cards.append({"title": f"💰 Tổng {metric_col}", "value": _fmt_kpi_num(total_val), "sub": f"Chính xác: {total_val:,.2f}"})
        cards.append({"title": f"📊 Trung bình {metric_col}", "value": _fmt_kpi_num(avg_val), "sub": f"Cao nhất: {_fmt_kpi_num(max_val)}"})
        cards.append({"title": f"🚀 Giá trị cao nhất ({metric_col})", "value": _fmt_kpi_num(max_val), "sub": f"Số mẫu: {len(s_valid):,}"})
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
                "Chọn hoặc kéo thả file Excel (.xlsx, .xls) hoặc CSV:",
                type=["xlsx", "xls", "csv"],
                key="top_icon_dataset_uploader"
            )
    else:
        with st.expander("📂"):
            uploaded_dataset = st.file_uploader(
                "Chọn hoặc kéo thả file Excel (.xlsx, .xls) hoặc CSV:",
                type=["xlsx", "xls", "csv"],
                key="top_icon_dataset_uploader"
            )

# MỤC 7: KHÔI PHỤC FILE BACKUP JSON (UPSON) KHÔNG GHI ĐÈ & NỐI TIẾP NGỮ CẢNH TAB 8
def _handle_json_backup_restore(uploaded_json_file):
    if uploaded_json_file is None:
        return
    try:
        raw_json_bytes = uploaded_json_file.getvalue()
        json_sig = hashlib.sha256(raw_json_bytes).hexdigest()[:16]
        if st.session_state.get("last_restored_json_sig") == json_sig:
            return
        loaded_data = json.loads(raw_json_bytes.decode("utf-8"))
        if loaded_data and isinstance(loaded_data, dict):
            normalized_chats = {}
            for k_cid, v_chat in loaded_data.items():
                if isinstance(v_chat, dict):
                    normalized_chats[str(k_cid)] = {
                        "title": str(v_chat.get("title") or "Đoạn chat khôi phục"),
                        "messages": list(v_chat.get("messages") or []),
                        "updated_at": str(v_chat.get("updated_at") or get_vn_now().strftime("%H:%M %d/%m"))
                    }
            if normalized_chats:
                st.session_state.chats = normalized_chats
                st.session_state.current_chat_id = list(normalized_chats.keys())[-1]
                st.session_state["last_restored_json_sig"] = json_sig
                st.session_state["just_restored_notice"] = True
                st.rerun()
    except Exception as e:
        st.error(f"File backup JSON không hợp lệ: {e}")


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
            _handle_json_backup_restore(uploaded_backup)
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
            uploaded_backup = st.file_uploader("📂 Khôi phục từ file JSON:", type=["json"], key="top_icon_json_restore_fb")
            _handle_json_backup_restore(uploaded_backup)


# ==============================================================================
# ---------- NẠP DỮ LIỆU KÈM MÀN HÌNH CHỜ CH PLAY ------------------------------
# ==============================================================================
loader_slot = st.empty()

if uploaded_dataset is not None:
    raw_file_bytes = uploaded_dataset.getvalue()
    dataset_sig = hashlib.sha256(raw_file_bytes).hexdigest()[:16]
    dataset_label = uploaded_dataset.name

    is_new_upload = (st.session_state.get("last_loaded_sig") != dataset_sig)
    if is_new_upload:
        render_chplay_loader(
            loader_slot,
            title_text=f"Đang phân tích cấu trúc: {dataset_label}",
            sub_text="La Roha • Đang khởi tạo bảng dữ liệu..."
        )
    active_tables = parse_uploaded_file(raw_file_bytes, dataset_label)
    if is_new_upload:
        time.sleep(0.55)
        st.session_state["last_loaded_sig"] = dataset_sig
        loader_slot.empty()
    st.caption(f"📊 Nguồn dữ liệu đang mở: **{dataset_label}** ({len(active_tables)} bảng) — Bấm biểu tượng **📂** góc trên phải để đổi file.")
else:
    active_tables = load_default_sqlite_tables()
    dataset_label = "Database mặc định"
    dataset_sig = "default_sqlite_db"
    if active_tables:
        st.caption(f"🗄️ Nguồn dữ liệu mặc định ({len(active_tables)} bảng) — Bấm biểu tượng **📂** góc trên phải để tải file Excel/CSV.")


# ==============================================================================
# ---------- MỤC 8: SIDEBAR THIẾT KẾ ĐẦY ĐẶN, SANG TRỌNG & HẾT TRỐNG TRẢI ------
# ==============================================================================
cross_chat_ctx_str, remembered_chat_titles = build_cross_chat_memory_context(
    st.session_state.chats,
    st.session_state.current_chat_id,
    max_prev_chats=2
)

with st.sidebar:
    # 1. Thẻ thương hiệu La Roja Company
    st.markdown(
        f"""
        <div class="sb-brand-card">
            <img src="{SPAIN_LOGO_URI}" alt="La Roja 2 Stars"/>
            <div>
                <div class="sb-brand-name">La Roja Company</div>
                <div class="sb-brand-sub">La Roha Analytics Suite</div>
                <span class="sb-status-pill">● Hệ thống sẵn sàng</span>
            </div>
        </div>
        """,
        unsafe_allow_html=True
    )

    # 2. Cụm 2 nút ngang: Trái = "Chat mới" (Đỏ) | Phải = "Giao diện" (Chọn màu)
    col_btn_new, col_btn_theme = st.columns([1.08, 1.0], gap="small")
    with col_btn_new:
        if st.button("➕ Chat mới", type="primary", use_container_width=True, key="sb_btn_new_chat"):
            create_chat()
            st.rerun()

    with col_btn_theme:
        if hasattr(st, "popover"):
            with st.popover("🎨 Giao diện", use_container_width=True):
                st.markdown("🎨 **Tùy chỉnh màu giao diện**")
                picked_hex = st.color_picker(
                    "Chọn mã màu chủ đạo:",
                    value=st.session_state["theme_primary_hex"],
                    key="sb_color_picker_popover"
                )
                if picked_hex.lower() != st.session_state["theme_primary_hex"].lower():
                    st.session_state["theme_primary_hex"] = picked_hex
                    st.rerun()
        else:
            if st.button("🎨 Giao diện", use_container_width=True, key="sb_btn_toggle_theme"):
                st.session_state["show_sidebar_color_box"] = not st.session_state["show_sidebar_color_box"]
                st.rerun()

    if not hasattr(st, "popover") and st.session_state.get("show_sidebar_color_box"):
        picked_hex = st.color_picker(
            "Chọn mã màu tùy chỉnh:",
            value=st.session_state["theme_primary_hex"],
            key="sb_color_picker_fallback"
        )
        if picked_hex.lower() != st.session_state["theme_primary_hex"].lower():
            st.session_state["theme_primary_hex"] = picked_hex
            st.rerun()

    # 3. Thẻ trạng thái phiên làm việc & Bộ nhớ AI (Workspace Pulse Card)
    tbl_cnt_sb = len(active_tables) if active_tables else 0
    row_cnt_sb = sum(len(df) for df in active_tables.values()) if active_tables else 0
    mem_cnt_sb = len(remembered_chat_titles)
    safe_ds_lbl = html.escape(dataset_label[:22] + ("..." if len(dataset_label) > 22 else ""))

    st.markdown(
        f"""
        <div class="sb-pulse-card">
            <div style="font-size:0.75rem; font-weight:800; color:#475569; text-transform:uppercase; letter-spacing:0.5px; margin-bottom:5px;">
                📌 Trạng thái phiên làm việc
            </div>
            <div class="sb-pulse-row">
                <span>📂 Dữ liệu:</span>
                <span class="sb-pulse-badge">{safe_ds_lbl}</span>
            </div>
            <div class="sb-pulse-row">
                <span>📊 Quy mô:</span>
                <span class="sb-pulse-badge">{tbl_cnt_sb} bảng • {row_cnt_sb:,} dòng</span>
            </div>
            <div class="sb-pulse-row">
                <span>🧠 Trí nhớ chéo:</span>
                <span class="sb-pulse-badge">{mem_cnt_sb}/2 chat gần nhất</span>
            </div>
        </div>
        """,
        unsafe_allow_html=True
    )

    # 4. Danh sách Chats kèm Đổi tên (✏️) và Xóa (🗑️)
    st.markdown("💬 **Lịch sử & Phiên trò chuyện**")
    for cid, chat in reversed(list(st.session_state.chats.items())):
        is_current = (cid == st.session_state.current_chat_id)
        is_renaming = (st.session_state.get("renaming_chat_id") == cid)
        msg_count = len(chat.get("messages") or [])

        if is_renaming:
            c_in, c_ok, c_cancel = st.columns([0.68, 0.16, 0.16], gap="small")
            with c_in:
                new_title_val = st.text_input(
                    "Tên đoạn chat",
                    value=chat["title"],
                    label_visibility="collapsed",
                    key=f"rename_input_{cid}"
                )
            with c_ok:
                if st.button("✅", key=f"save_rename_{cid}", help="Lưu tên mới", use_container_width=True):
                    cleaned_t = str(new_title_val or "").strip()
                    if cleaned_t:
                        st.session_state.chats[cid]["title"] = cleaned_t
                    st.session_state["renaming_chat_id"] = None
                    st.rerun()
            with c_cancel:
                if st.button("✖️", key=f"cancel_rename_{cid}", help="Hủy đổi tên", use_container_width=True):
                    st.session_state["renaming_chat_id"] = None
                    st.rerun()
        else:
            c_open, c_edit, c_del = st.columns([0.68, 0.16, 0.16], gap="small")
            with c_open:
                prefix = "🔴 " if is_current else "💬 "
                badge_txt = f" ({msg_count})" if msg_count > 0 else ""
                if st.button(
                    f"{prefix}{chat['title']}{badge_txt}",
                    key=f"open_chat_{cid}",
                    use_container_width=True
                ):
                    st.session_state.current_chat_id = cid
                    st.rerun()
            with c_edit:
                if st.button("✏️", key=f"edit_chat_{cid}", help="Đổi tên đoạn chat", use_container_width=True):
                    st.session_state["renaming_chat_id"] = cid
                    st.rerun()
            with c_del:
                if st.button("🗑️", key=f"del_chat_{cid}", help="Xóa đoạn chat", use_container_width=True):
                    delete_chat(cid)
                    st.rerun()

    # 5. Chân trang Sidebar (Footer Badge)
    st.markdown(
        f"""
        <div class="sb-footer-card">
            🇪🇸 La Roja Company • La Roha Agent<br>
            <span style="font-weight:500; font-size:0.69rem; opacity:0.9;">
                Giờ hệ thống: {get_vn_now().strftime("%H:%M • %d/%m/%Y (GMT+7)")}
            </span>
        </div>
        """,
        unsafe_allow_html=True
    )

current_chat = st.session_state.chats[st.session_state.current_chat_id]
history = current_chat["messages"]

if not active_tables:
    st.info("⬆️ Hãy bấm vào biểu tượng **📂** ở góc trên bên phải giao diện để tải lên file **Excel (.xlsx, .xls)** hoặc **CSV**.")
    st.stop()

charts_store_key = f"saved_charts_{dataset_sig}"
pivots_store_key = f"saved_pivots_{dataset_sig}"
if charts_store_key not in st.session_state:
    st.session_state[charts_store_key] = {}
if pivots_store_key not in st.session_state:
    st.session_state[pivots_store_key] = {}

detective_report = run_data_detective_python(active_tables, dataset_label)
instant_pivots = generate_instant_pivots(active_tables)
primary_color = PALETTE["primary"]

# ==============================================================================
# ---------- 8 TABS NGHIỆP VỤ --------------------------------------------------
# ==============================================================================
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
# TAB 1: ĐỌC DỮ LIỆU & SUY LUẬN DATA DETECTIVE (MỤC 9 — PYTHON THUẦN 0 API)
# ==============================================================================
with tab1:
    st.markdown('<div class="section-banner">📋 ĐỌC DỮ LIỆU & SUY LUẬN NGHIỆP VỤ (DATA DETECTIVE — 0 API)</div>', unsafe_allow_html=True)

    file_overview_cards = [
        {"title": "📁 Tên nguồn dữ liệu", "value": dataset_label, "sub": f"{len(active_tables)} bảng / sheet"},
        {"title": "📏 Tổng số hàng (Rows)", "value": f"{detective_report['total_rows']:,}", "sub": "Tổng số bản ghi dữ liệu"},
        {"title": "📐 Tổng số cột (Columns)", "value": f"{detective_report['total_cols']}", "sub": f"{detective_report['missing_total']:,} ô trống"},
        {"title": "🕵️ Ngành suy luận", "value": detective_report["industry"].split("(")[0].strip()[:24], "sub": detective_report["confidence"]}
    ]
    render_powerbi_kpi_cards(file_overview_cards)
    st.markdown("")

    # Hiển thị báo cáo 4 phần Data Detective
    render_data_detective_ui(detective_report, dataset_label)

    st.markdown("---")
    st.markdown("### 🔍 Chi tiết từng bảng & Cấu trúc các cột")
    for tname, df_t in active_tables.items():
        cls_t = classify_table_columns(df_t)
        col_rows = []
        for col in df_t.columns:
            role = (
                "Chỉ số đo lường (Metric)" if col in cls_t["metrics"]
                else "Thời gian (Date/Time)" if col in cls_t["dates"]
                else "Định danh (ID/Code)" if col in cls_t["ids"]
                else "Phân nhóm (Dimension)"
            )
            col_rows.append({
                "Tên cột": col,
                "Vai trò": role,
                "Kiểu dữ liệu": str(df_t[col].dtype),
                "Giá trị duy nhất": int(df_t[col].nunique(dropna=True)),
                "Ô trống": int(df_t[col].isna().sum())
            })
        with st.expander(f"Bảng `{tname}` — {len(df_t):,} hàng × {len(df_t.columns)} cột", expanded=False):
            c_left, c_right = st.columns([1.1, 1.4])
            with c_left:
                st.dataframe(pd.DataFrame(col_rows), use_container_width=True, hide_index=True)
            with c_right:
                st.dataframe(df_t.head(20), use_container_width=True, hide_index=True)

# ==============================================================================
# TAB 2: POWER BI VISUALS (ĐÃ FIX LỖI TRÙNG CỘT X/Y)
# ==============================================================================
with tab2:
    st.markdown('<div class="section-banner">📊 POWER BI VISUALS & KPI CARDS (TÁCH RIÊNG)</div>', unsafe_allow_html=True)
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
                is_already_saved = chart_uid in st.session_state[charts_store_key]
                tick_val = st.checkbox(
                    f"📌 Tick đưa biểu đồ [{chart_title}] vào báo cáo & quét Issue (Mã: {cfg_sig})",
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

# ==============================================================================
# TAB 3: INTERACTIVE PIVOT TABLE + BỘ LỌC DỮ LIỆU CHUẨN EXCEL (MỤC 10)
# ==============================================================================
with tab3:
    st.markdown('<div class="section-banner">🧮 INTERACTIVE PIVOT TABLE & BỘ LỌC SLICERS CHUẨN EXCEL</div>', unsafe_allow_html=True)

    with st.container(border=True):
        st.markdown("#### 🎛️ Cấu hình Xoay Pivot & Bộ lọc dữ liệu (Filters)")
        p_col_left, p_col_right = st.columns([2.7, 1.3])

        with p_col_right:
            p_src_name = st.selectbox("Chọn bảng xoay Pivot:", list(raw_sources.keys()), key=f"pv_src_{dataset_sig}")
            df_pv_orig = raw_sources[p_src_name].copy()
            all_pv_cols = df_pv_orig.columns.tolist()
            col_cls = classify_table_columns(df_pv_orig)
            num_pv_cols = col_cls["metrics"]
            cat_pv_cols = col_cls["categories"]
            date_pv_cols = col_cls["dates"]

            # MỤC 10: BỘ LỌC DỮ LIỆU (FILTERS / SLICERS)
            st.markdown("🔍 **1. Bộ lọc dữ liệu (Filters):**")
            filter_fields = st.multiselect(
                "Chọn cột muốn lọc trước khi xoay:",
                all_pv_cols,
                default=[],
                key=f"pv_filter_cols_{dataset_sig}",
                help="Hoạt động như vùng Filters trong Pivot Table của Excel"
            )

            df_pv = df_pv_orig.copy()
            active_filter_notes = []

            for f_col in filter_fields:
                if pd.api.types.is_numeric_dtype(df_pv[f_col]) and df_pv[f_col].nunique(dropna=True) > 25:
                    s_num = pd.to_numeric(df_pv[f_col], errors="coerce").dropna()
                    if not s_num.empty and float(s_num.min()) < float(s_num.max()):
                        min_f, max_f = float(s_num.min()), float(s_num.max())
                        rng = st.slider(
                            f"Khoảng giá trị `{f_col}`:",
                            min_value=min_f,
                            max_value=max_f,
                            value=(min_f, max_f),
                            key=f"pv_fslider_{dataset_sig}_{p_src_name}_{f_col}"
                        )
                        df_pv = df_pv[(df_pv[f_col] >= rng[0]) & (df_pv[f_col] <= rng[1])]
                        if rng != (min_f, max_f):
                            active_filter_notes.append(f"{f_col}: {rng[0]:,.1f}→{rng[1]:,.1f}")
                else:
                    uniq_vals = df_pv[f_col].dropna().astype(str).unique().tolist()
                    if len(uniq_vals) > 200:
                        kw_f = st.text_input(
                            f"Lọc từ khóa trong `{f_col}`:",
                            value="",
                            key=f"pv_ftext_{dataset_sig}_{p_src_name}_{f_col}"
                        )
                        if kw_f.strip():
                            df_pv = df_pv[df_pv[f_col].astype(str).str.contains(kw_f.strip(), case=False, na=False)]
                            active_filter_notes.append(f"{f_col}~'{kw_f.strip()}'")
                    else:
                        chosen_vals = st.multiselect(
                            f"Giá trị giữ lại `{f_col}`:",
                            uniq_vals,
                            default=uniq_vals,
                            key=f"pv_fmulti_{dataset_sig}_{p_src_name}_{f_col}"
                        )
                        df_pv = df_pv[df_pv[f_col].astype(str).isin(chosen_vals)]
                        if len(chosen_vals) < len(uniq_vals):
                            active_filter_notes.append(f"{f_col}({len(chosen_vals)}/{len(uniq_vals)})")

            st.markdown("---")
            st.markdown("📐 **2. Chiều xoay & Phép tính:**")
            pivot_suggestions = suggest_pivot_configurations(df_pv_orig)
            if pivot_suggestions:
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
            agg_label = "Đếm (Count)" if val_field not in num_pv_cols else st.selectbox("Phép tính", list(agg_options.keys()), key=f"pv_agg_{dataset_sig}")
            agg_func = agg_options[agg_label]
            show_margins = st.checkbox("Hiện dòng Tổng cộng", value=True, key=f"pv_margins_{dataset_sig}")

        with p_col_left:
            filter_badge = f" | 🔍 Đang lọc: {', '.join(active_filter_notes)}" if active_filter_notes else " | 🔍 Bộ lọc: Tất cả dữ liệu"
            st.info(
                f"**Dữ liệu Pivot (`{p_src_name}`):** Hiển thị **{len(df_pv):,} / {len(df_pv_orig):,} dòng**{filter_badge}"
            )

            if df_pv.empty:
                st.warning("⚠️ Bộ lọc hiện tại không khớp dòng dữ liệu nào. Hãy nới rộng điều kiện lọc bên phải!")
            elif not row_fields:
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

                    filter_suffix = f" [Lọc: {', '.join(active_filter_notes)}]" if active_filter_notes else ""
                    pv_title_desc = (
                        f"[{p_src_name}] Pivot {agg_label} của {val_field} theo {', '.join(row_fields)}"
                        + (f" x {', '.join(col_fields)}" if col_fields else "")
                        + filter_suffix
                    )

                    pv_raw_sig = f"PV|{p_src_name}|{row_fields}|{col_fields}|{val_field}|{agg_func}|{show_margins}|{active_filter_notes}"
                    pv_sig = hashlib.md5(pv_raw_sig.encode("utf-8")).hexdigest()[:10]
                    pv_uid = f"pv_tbl_{pv_sig}"
                    pv_chart_uid = f"pv_chart_{pv_sig}"

                    st.markdown(f"**📋 Bảng kết quả: {pv_title_desc}**")
                    inc_custom_pv_tbl = st.checkbox(
                        f"📌 Tick đưa bảng Pivot [{pv_title_desc}] vào báo cáo (Mã: {pv_sig})",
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
                        inc_pv_chart = st.checkbox(
                            f"📌 Tick đưa biểu đồ Pivot [{pv_chart_spec['title']}] vào báo cáo & quét Issue (Mã: {pv_sig})",
                            value=(pv_chart_uid in st.session_state[charts_store_key]),
                            key=f"chk_pv_chart_{dataset_sig}_{pv_sig}"
                        )
                        if inc_pv_chart:
                            st.session_state[charts_store_key][pv_chart_uid] = {**pv_chart_spec, "uid": pv_chart_uid}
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

# ==============================================================================
# TAB 4: VISUAL DATA FORENSICS & ISSUE DETECTION (MỤC 11 — PYTHON THUẦN 0 API)
# ==============================================================================
selected_charts_final = list(st.session_state[charts_store_key].values())
forensic_result = detect_issues_forensic_python(selected_charts_final)

with tab4:
    st.markdown('<div class="section-banner">⚠️ VISUAL DATA FORENSICS & ISSUE DETECTION (PYTHON THUẦN — 0 API CALL)</div>', unsafe_allow_html=True)
    st.caption(
        "Quy trình pháp y dữ liệu 5 bước: (1) Giải phẫu thang đo → (2) Bẫy trực quan & False-Positive → "
        "(3) Quét 6 dạng Issue đặc trưng → (4) Khóa bằng chứng Fact vs Hypothesis → (5) Xếp hạng & Kiểm chứng."
    )

    if not selected_charts_final:
        st.warning("⚠️ Bạn chưa tick chọn biểu đồ nào ở Tab 2 hoặc Tab 3. Hãy tick chọn ít nhất 1 biểu đồ để hệ thống quét Issues.")
    else:
        all_iss_list = forensic_result.get("all_issues") or []
        crit_cnt = sum(1 for x in all_iss_list if x["severity"] == "Critical")
        high_cnt = sum(1 for x in all_iss_list if x["severity"] == "High")
        med_cnt = sum(1 for x in all_iss_list if x["severity"] == "Medium")
        fp_cnt = forensic_result.get("total_fp_count", 0)

        issue_kpi_cards = [
            {"title": "📊 Biểu đồ đang kiểm toán", "value": f"{len(selected_charts_final)}", "sub": "Từ Tab 2 & Tab 3"},
            {"title": "🔴 Mức độ Critical", "value": f"{crit_cnt}", "sub": "Rủi ro nghiêm trọng / Âm sâu"},
            {"title": "🟠 Mức độ High", "value": f"{high_cnt}", "sub": "Đột biến / Đứt gãy / Phân kỳ"},
            {"title": "🟡 Mức độ Medium", "value": f"{med_cnt}", "sub": "Dao động giật cục / Biến thiên"},
            {"title": "🛡️ False-Positive Watchlist", "value": f"{fp_cnt}", "sub": "Cảnh báo bẫy trực quan"}
        ]
        render_powerbi_kpi_cards(issue_kpi_cards)
        st.markdown("")

        per_chart_map = forensic_result.get("per_chart") or {}
        for idx_c, c_spec in enumerate(selected_charts_final):
            f_data = per_chart_map.get(idx_c) or {}
            with st.container(border=True):
                st.markdown(f"#### 🔬 Hồ sơ Pháp y Biểu đồ #{idx_c + 1} [{c_spec.get('section', 'Power BI')}]: {c_spec.get('title', '')}")

                # 1. Xác thực biểu đồ & Cảnh báo hiển thị (Chart Audit & Visual Caveats)
                caveats_html = "".join(f"<li>{html.escape(cv)}</li>" for cv in (f_data.get("caveats") or []))
                st.markdown(
                    f"""
                    <div class="forensic-audit-bar">
                        <strong>1️⃣ Xác thực Biểu đồ & Cảnh báo Hiển thị (Chart Audit):</strong><br>
                        {f_data.get('chart_audit', '')}
                        <ul style="margin: 5px 0 0 18px; padding: 0;">{caveats_html}</ul>
                    </div>
                    """,
                    unsafe_allow_html=True
                )

                # 2. Danh sách Issue phát hiện được (Detected Issues)
                st.markdown("**2️⃣ Danh sách Issue Phát hiện được (Detected Issues):**")
                render_forensic_issue_cards_ui(f_data.get("issues") or [])

                # 3. False-Positive Watchlist
                fp_list = f_data.get("false_positives") or []
                if fp_list:
                    fp_items_html = "".join(f"<li>{html.escape(fp)}</li>" for fp in fp_list)
                    st.markdown(
                        f"""
                        <div class="forensic-fp-box">
                            <strong>3️⃣ Những Điểm Nhìn Có Vẻ Bất Thường Nhưng Cần Thận Trọng (False-Positive Watchlist):</strong>
                            <ul style="margin: 5px 0 0 18px; padding: 0;">{fp_items_html}</ul>
                        </div>
                        """,
                        unsafe_allow_html=True
                    )

                # 4. Tóm tắt ưu tiên xử lý (Top Priority Takeaway)
                st.markdown(
                    f"""
                    <div class="forensic-takeaway-box">
                        <strong>4️⃣ Tóm tắt Ưu tiên Xử lý (Top Priority Takeaway):</strong> {html.escape(f_data.get('top_takeaway', ''))}
                    </div>
                    """,
                    unsafe_allow_html=True
                )

        # Cảnh báo phân kỳ chéo (Negative Divergence)
        div_iss = forensic_result.get("divergence_issues") or []
        if div_iss:
            st.markdown("### 🔀 Cảnh báo Phân kỳ Bất lợi Chéo giữa các Biểu đồ (Cross-Graph Negative Divergence)")
            render_forensic_issue_cards_ui(div_iss)

# ==============================================================================
# TAB 5, TAB 6, TAB 7 (ĐIỂM NỐI CHO MỤC 12 & MỤC 13 Ở LƯỢT TIẾP THEO)
# ==============================================================================
with tab5:
    st.info("🧠 Khung Visual Customer Insights & Công cụ Tự động Khoanh Đỏ Biểu đồ — Sẵn sàng tích hợp ở **Mục 12**.")
    # === HOOK MỤC 12 ===

with tab6:
    st.info("🎯 Khung Hoạch định Chiến lược gắn Insight & Thẩm định COO — Sẵn sàng đồng bộ với Tab 5.")

with tab7:
    st.info("📄 Khung Xuất Báo cáo Word/PDF + Thanh công cụ định dạng Phông/Cỡ chữ & In chìm Logo — Sẵn sàng tích hợp ở **Mục 13**.")
    # === HOOK MỤC 13 ===

# ==============================================================================
# TAB 8: TRỢ LÝ AI CHAT (GHI NHỚ 2 ĐOẠN CHAT GẦN NHẤT + TIẾP TỤC BACKUP JSON)
# ==============================================================================
with tab8:
    st.subheader(f"🤖 Trợ lý AI Chat — Phiên: {current_chat['title']}")

    if st.session_state.pop("just_restored_notice", False):
        st.success(f"✅ Đã khôi phục nguyên vẹn lịch sử **{current_chat['title']}** ({len(history)} tin nhắn) từ file Backup JSON. Bạn có thể nhập câu hỏi tiếp nối ngay bên dưới!")

    if remembered_chat_titles:
        mem_badges = "  |  ".join(f"`{t}`" for t in remembered_chat_titles)
        st.info(f"🧠 **Trí nhớ xuyên phiên đang bật:** Agent đang ghi nhớ ngữ cảnh từ 2 đoạn chat gần nhất: {mem_badges}")

    with st.expander("🔑 Cấu hình Google AI Studio API Key", expanded=(not has_any_api_key())):
        col_k1, col_k2, col_k3 = st.columns(3)
        with col_k1:
            k1_in = st.text_input("API Key chính:", value=st.session_state["api_key_query"], type="password", placeholder="AIzaSy...")
        with col_k2:
            k2_in = st.text_input("Key 2 (Insights):", value=st.session_state["api_key_insight"], type="password", placeholder="AIzaSy...")
        with col_k3:
            k3_in = st.text_input("Key 3 (Chiến lược):", value=st.session_state["api_key_strategy"], type="password", placeholder="AIzaSy...")

        c_save, c_stat = st.columns([1.2, 2.8])
        with c_save:
            if st.button("✅ Lưu API Key", use_container_width=True, key="save_keys_tab8"):
                st.session_state["api_key_query"] = k1_in.strip()
                st.session_state["api_key_insight"] = k2_in.strip()
                st.session_state["api_key_strategy"] = k3_in.strip()
                st.rerun()
        with c_stat:
            if has_any_api_key():
                st.success("🟢 Đã kích hoạt Google AI Studio API Key.")
            else:
                st.info("🟡 Chưa nhập Key: Tab 1, 2, 3, 4 vẫn chạy 100% bằng Python thuần!")

    st.markdown("---")

    for m in history:
        with st.chat_message(m["role"]):
            if m.get("image"):
                try:
                    st.image(base64.b64decode(m["image"]), width=380)
                except Exception:
                    pass
            st.markdown(m.get("content", ""))
            res_obj = m.get("result")
            if isinstance(res_obj, dict):
                for item in res_obj.get("primary_analyses") or []:
                    df_item = pd.DataFrame(item.get("records") or [])
                    if not df_item.empty:
                        st.markdown(f"**{item.get('id', '')} — {item.get('title', '')}**")
                        st.dataframe(df_item, use_container_width=True, hide_index=True)

    uploaded_chart_img = st.file_uploader("🖼️ Kéo thả ảnh biểu đồ vào đây để AI phân tích:", type=["png", "jpg", "jpeg"], key="tab8_chart_img")
    question = st.chat_input("Nhập câu hỏi tiếp nối đoạn chat hiện tại hoặc liên hệ 2 đoạn chat trước...")

    if question:
        if not has_any_api_key():
            st.warning("🔑 Vui lòng nhập Google AI Studio API Key ở khung cấu hình phía trên để chat với AI.")
            st.stop()

        with st.chat_message("user"):
            img_b64 = None
            if uploaded_chart_img is not None:
                img_bytes = uploaded_chart_img.getvalue()
                img_b64 = base64.b64encode(img_bytes).decode("utf-8")
                st.image(img_bytes, width=380)
            st.markdown(question)

        with st.spinner("La Roha Agent đang tổng hợp ngữ cảnh & phân tích..."):
            if img_b64:
                try:
                    vis_ans, used_k = ask_vision(question, img_b64, history, cross_chat_ctx_str)
                    result = {"answer": vis_ans, "error": False, "is_vision": True, "used_key": used_k}
                except Exception as e:
                    result = {"answer": friendly_error(e, "Đọc ảnh biểu đồ"), "error": True, "is_vision": True}
            else:
                result = ask_agent_with_memory(question, history, cross_chat_ctx_str, active_tables)

        history.append({"role": "user", "content": question, "image": img_b64})
        history.append({"role": "assistant", "content": result["answer"], "result": result})
        current_chat["updated_at"] = get_vn_now().strftime("%H:%M %d/%m")

        if current_chat["title"].startswith("Đoạn chat #"):
            clean_q = " ".join(question.split())
            current_chat["title"] = clean_q[:30] + ("..." if len(clean_q) > 30 else "")

        st.rerun()
