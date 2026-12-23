import io
import os
import re
import sys
import json
import uuid
import html
import math
import base64
import hashlib
import sqlite3
import urllib.request
from datetime import datetime, timezone, timedelta
from pathlib import Path

import numpy as np
import pandas as pd
import streamlit as st
import plotly.express as px

try:
    from PIL import Image, ImageDraw, ImageFont
    HAS_PIL = True
except Exception:
    HAS_PIL = False

try:
    import docx
    from docx.shared import Pt, Inches, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    HAS_DOCX = True
except Exception:
    HAS_DOCX = False

try:
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfgen import canvas as rl_canvas
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.lib.utils import ImageReader
    HAS_REPORTLAB = True
except Exception:
    HAS_REPORTLAB = False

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

    # Độ sáng tương đối (WCAG Luminance) để tự động chọn màu chữ tương phản rõ nét
    luminance = (0.299 * r + 0.587 * g + 0.114 * b) / 255.0
    is_dark_theme = luminance < 0.45

    dr, dg, db = max(0, int(r * 0.68)), max(0, int(g * 0.68)), max(0, int(b * 0.68))
    lr = min(255, int(r + (255 - r) * 0.88))
    lg = min(255, int(g + (255 - g) * 0.88))
    lb = min(255, int(b + (255 - b) * 0.88))

    # Các lớp nền động chuyển từ trắng => sắc thái của màu đã chọn
    bg_main = f"rgb({min(255, int(r + (255 - r) * 0.94))}, {min(255, int(g + (255 - g) * 0.94))}, {min(255, int(b + (255 - b) * 0.94))})"
    bg_sidebar_top = f"rgb({min(255, int(r + (255 - r) * 0.91))}, {min(255, int(g + (255 - g) * 0.91))}, {min(255, int(b + (255 - b) * 0.91))})"
    bg_sidebar_bot = f"rgb({min(255, int(r + (255 - r) * 0.84))}, {min(255, int(g + (255 - g) * 0.84))}, {min(255, int(b + (255 - b) * 0.84))})"
    bg_card = f"rgb({min(255, int(r + (255 - r) * 0.965))}, {min(255, int(g + (255 - g) * 0.965))}, {min(255, int(b + (255 - b) * 0.965))})"
    bg_input = f"rgb({min(255, int(r + (255 - r) * 0.92))}, {min(255, int(g + (255 - g) * 0.92))}, {min(255, int(b + (255 - b) * 0.92))})"
    border_tint = f"rgba({r}, {g}, {b}, 0.28)"
    shadow_tint = f"rgba({r}, {g}, {b}, 0.14)"

    # Màu chữ trên nền màu chủ đạo (banner, nút primary, footer)
    text_on_primary = "#FFFFFF" if is_dark_theme else "#0F172A"
    # Màu chữ tiêu đề nổi bật trên nền nhạt
    accent_text = f"#{dr:02X}{dg:02X}{db:02X}" if luminance < 0.78 else "#78350F"

    return {
        "primary": f"#{r:02X}{g:02X}{b:02X}",
        "dark": f"#{dr:02X}{dg:02X}{db:02X}",
        "light": f"#{lr:02X}{lg:02X}{lb:02X}",
        "primary_rgb": (r, g, b),
        "dark_rgb": (dr, dg, db),
        "light_rgb": (lr, lg, lb),
        "bg_main": bg_main,
        "bg_sidebar_top": bg_sidebar_top,
        "bg_sidebar_bot": bg_sidebar_bot,
        "bg_card": bg_card,
        "bg_input": bg_input,
        "border_tint": border_tint,
        "shadow_tint": shadow_tint,
        "text_on_primary": text_on_primary,
        "accent_text": accent_text,
        "is_dark_theme": is_dark_theme,
    }


if "theme_primary_hex" not in st.session_state:
    st.session_state["theme_primary_hex"] = "#C8102E"

PALETTE = compute_theme_palette(st.session_state["theme_primary_hex"])
def inject_global_css():
    p = PALETTE
    r, g, b = p["primary_rgb"]
    st.markdown(
        f"""
        <style>
        /* Nền toàn trang & Header động theo màu đã chọn (chuyển từ trắng sang sắc thái màu chọn) */
        [data-testid="stAppViewContainer"] {{
            background: linear-gradient(160deg, {p['bg_main']} 0%, {p['light']} 100%) !important;
            transition: background 0.35s ease !important;
        }}
        [data-testid="stHeader"] {{
            background: rgba({r}, {g}, {b}, 0.06) !important;
            backdrop-filter: blur(8px);
        }}
        [data-testid="stBottom"], [data-testid="stBottom"] > div {{
            background: transparent !important;
        }}

        /* Sidebar sang trọng & chuyển sắc theo màu chủ đạo */
        section[data-testid="stSidebar"] > div {{
            background: linear-gradient(180deg, {p['bg_sidebar_top']} 0%, {p['bg_sidebar_bot']} 100%) !important;
            border-right: 1.5px solid {p['border_tint']} !important;
            transition: background 0.35s ease !important;
        }}

        /* Khung container / expander / bảng / input đồng bộ màu */
        div[data-testid="stVerticalBlockBorderWrapper"] {{
            background: {p['bg_card']} !important;
            border: 1px solid {p['border_tint']} !important;
            border-radius: 14px !important;
            box-shadow: 0 3px 12px {p['shadow_tint']} !important;
        }}
        div[data-testid="stExpander"] {{
            background: {p['bg_card']} !important;
            border: 1px solid {p['border_tint']} !important;
            border-radius: 12px !important;
        }}
        div[data-baseweb="select"] > div,
        div[data-baseweb="input"] > div,
        div[data-testid="stTextInput"] input,
        div[data-testid="stNumberInput"] input,
        div[data-testid="stChatInput"] > div {{
            background-color: {p['bg_input']} !important;
            border-color: {p['border_tint']} !important;
        }}

        /* Thanh Tabs đồng bộ màu chủ đạo */
        button[data-baseweb="tab"] {{
            border-radius: 8px 8px 0 0 !important;
            font-weight: 700 !important;
        }}
        button[data-baseweb="tab"][aria-selected="true"] {{
            color: {p['accent_text']} !important;
            background: rgba({r}, {g}, {b}, 0.12) !important;
        }}
        div[data-baseweb="tab-highlight"] {{
            background-color: {p['primary']} !important;
            height: 3px !important;
        }}

        /* Nút Primary toàn ứng dụng chuyển theo màu đã chọn */
        button[kind="primary"] {{
            background: linear-gradient(135deg, {p['primary']} 0%, {p['dark']} 100%) !important;
            border: 1px solid {p['dark']} !important;
            color: {p['text_on_primary']} !important;
            font-weight: 700 !important;
            box-shadow: 0 3px 10px {p['shadow_tint']} !important;
            transition: all 0.2s ease !important;
        }}
        button[kind="primary"]:hover {{
            filter: brightness(1.06);
            transform: translateY(-1px);
        }}
        button[kind="secondary"] {{
            background: {p['bg_card']} !important;
            border: 1px solid {p['border_tint']} !important;
            color: {p['accent_text']} !important;
        }}
        button[kind="secondary"]:hover {{
            background: {p['light']} !important;
            border-color: {p['primary']} !important;
        }}

        .sb-brand-card {{
            background: linear-gradient(135deg, {p['light']} 0%, {p['bg_card']} 100%);
            border: 1.5px solid {p['border_tint']};
            border-left: 5px solid {p['primary']};
            border-radius: 14px;
            padding: 12px 12px;
            display: flex;
            align-items: center;
            gap: 11px;
            box-shadow: 0 4px 12px {p['shadow_tint']};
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
            color: {p['accent_text']};
            line-height: 1.15;
        }}
        .sb-brand-sub {{
            font-size: 0.76rem;
            font-weight: 700;
            color: {p['accent_text']};
            opacity: 0.85;
            margin-top: 2px;
        }}
        .sb-status-pill {{
            display: inline-block;
            margin-top: 4px;
            font-size: 0.68rem;
            font-weight: 700;
            color: {p['text_on_primary']};
            background: {p['primary']};
            border: 1px solid {p['dark']};
            padding: 1px 8px;
            border-radius: 999px;
        }}

        .sb-pulse-card {{
            background: {p['bg_card']};
            border: 1px solid {p['border_tint']};
            border-radius: 12px;
            padding: 10px 12px;
            margin: 8px 0 10px 0;
            box-shadow: 0 2px 6px {p['shadow_tint']};
        }}
        .sb-pulse-row {{
            display: flex;
            justify-content: space-between;
            align-items: center;
            font-size: 0.78rem;
            color: #1E293B;
            padding: 3px 0;
        }}
        .sb-pulse-badge {{
            font-weight: 700;
            color: {p['accent_text']};
            background: {p['light']};
            border: 1px solid {p['border_tint']};
            padding: 1px 7px;
            border-radius: 6px;
            font-size: 0.73rem;
        }}

        .sb-footer-card {{
            margin-top: 18px;
            background: linear-gradient(90deg, {p['dark']} 0%, {p['primary']} 100%);
            color: {p['text_on_primary']};
            border-radius: 10px;
            padding: 9px 12px;
            text-align: center;
            font-size: 0.75rem;
            font-weight: 700;
            letter-spacing: 0.3px;
            box-shadow: 0 3px 10px {p['shadow_tint']};
        }}
        </style>
        """,
        unsafe_allow_html=True,
    )

inject_global_css()



# ---------- GIAO DIỆN NÂNG CẤP (UI POLISH) ----------
def _polish_hex_to_rgb(hex_str: str):
    h = str(hex_str or "#C8102E").strip().lstrip("#")
    if len(h) != 6:
        h = "C8102E"
    try:
        return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    except Exception:
        return 200, 16, 46

_p_hex = primary_color if "primary_color" in locals() else "#C8102E"
_r, _g, _b = _polish_hex_to_rgb(_p_hex)
_p_dark = f"#{int(_r * 0.68):02x}{int(_g * 0.68):02x}{int(_b * 0.68):02x}"
_p_mid = f"#{int(_r * 0.85):02x}{int(_g * 0.85):02x}{int(_b * 0.85):02x}"

_UI_POLISH_CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Be+Vietnam+Pro:wght@400;500;600;700;800&display=swap');

/* 1. Font tiếng Việt sạch sẽ (không đè lên icon Material của Streamlit) */
html, body, .stApp,
.stApp p, .stApp li, .stApp label,
.stApp h1, .stApp h2, .stApp h3, .stApp h4,
.stApp [data-baseweb="tab"], .stApp input, .stApp textarea {
    font-family: 'Be Vietnam Pro', 'Segoe UI', system-ui, -apple-system, sans-serif;
}

/* 2. Canh lề thoáng, chống cắt mép trái/phải */
.block-container {
    padding: 1.5rem 2.2rem 3.2rem 2.2rem !important;
    max-width: 1420px !important;
}

/* 3. Hai nút popover góc trên phải (📂, 💾) */
[data-testid="stPopover"] > button,
button[data-testid="stPopoverButton"] {
    background: rgba(255, 255, 255, 0.92) !important;
    border: 1px solid __PRIMARY_BORDER__ !important;
    border-radius: 12px !important;
    box-shadow: 0 3px 10px rgba(15, 23, 42, 0.06) !important;
    padding: 0.45rem 0.9rem !important;
    transition: all 0.2s ease !important;
}
[data-testid="stPopover"] > button:hover,
button[data-testid="stPopoverButton"]:hover {
    border-color: __PRIMARY__ !important;
    box-shadow: 0 6px 16px __PRIMARY_SOFT_SHADOW__ !important;
    transform: translateY(-1px);
}

/* 4. Thanh TAB CHÍNH (dạng pill dock, tự xuống dòng nhẹ nhàng để KHÔNG bị mất Tab 1) */
.stTabs [data-baseweb="tab-list"] {
    display: flex !important;
    flex-wrap: wrap !important;
    gap: 6px !important;
    overflow: visible !important;
    background: rgba(255, 255, 255, 0.9) !important;
    backdrop-filter: blur(8px);
    padding: 6px !important;
    border-radius: 16px !important;
    border: 1px solid __PRIMARY_BORDER__ !important;
    box-shadow: 0 4px 18px rgba(15, 23, 42, 0.05) !important;
    margin-bottom: 14px !important;
}
.stTabs [data-baseweb="tab-highlight"],
.stTabs [data-baseweb="tab-border"] {
    display: none !important;
}
.stTabs [data-baseweb="tab"] {
    height: auto !important;
    padding: 8px 14px !important;
    margin: 0 !important;
    border-radius: 11px !important;
    border: 1px solid transparent !important;
    background: transparent !important;
    color: #334155 !important;
    font-size: 0.88rem !important;
    font-weight: 500 !important;
    white-space: nowrap !important;
    transition: all 0.18s ease !important;
}
.stTabs [data-baseweb="tab"]:hover {
    background: __PRIMARY_SOFT__ !important;
    color: __PRIMARY__ !important;
}
.stTabs [data-baseweb="tab"]:hover p {
    color: __PRIMARY__ !important;
}
.stTabs [data-baseweb="tab"][aria-selected="true"] {
    background: linear-gradient(135deg, __PRIMARY__ 0%, __PRIMARY_DARK__ 100%) !important;
    box-shadow: 0 4px 14px __PRIMARY_SHADOW__ !important;
    color: #FFFFFF !important;
    font-weight: 700 !important;
}
.stTabs [data-baseweb="tab"][aria-selected="true"] p,
.stTabs [data-baseweb="tab"][aria-selected="true"] span {
    color: #FFFFFF !important;
    font-weight: 700 !important;
}

/* 5. TAB CON BÊN TRONG KHUNG TRẢ LỜI TAB 8 (Tổng quan | Insights | Chiến lược) */
[data-testid="stChatMessage"] .stTabs [data-baseweb="tab-list"] {
    display: inline-flex !important;
    width: fit-content !important;
    max-width: 100% !important;
    flex-wrap: wrap !important;
    background: #F1F5F9 !important;
    border: 1px solid #E2E8F0 !important;
    border-radius: 12px !important;
    padding: 4px !important;
    gap: 4px !important;
    box-shadow: none !important;
    margin-bottom: 12px !important;
}
[data-testid="stChatMessage"] .stTabs [data-baseweb="tab"] {
    padding: 6px 14px !important;
    border-radius: 8px !important;
    font-size: 0.85rem !important;
    color: #475569 !important;
}
[data-testid="stChatMessage"] .stTabs [data-baseweb="tab"][aria-selected="true"] {
    background: #FFFFFF !important;
    color: __PRIMARY__ !important;
    box-shadow: 0 2px 8px rgba(15, 23, 42, 0.08) !important;
    border: 1px solid __PRIMARY_BORDER__ !important;
}
[data-testid="stChatMessage"] .stTabs [data-baseweb="tab"][aria-selected="true"] p,
[data-testid="stChatMessage"] .stTabs [data-baseweb="tab"][aria-selected="true"] span {
    color: __PRIMARY__ !important;
    font-weight: 700 !important;
}

/* 6. Khung trả lời chat (User & Assistant) */
[data-testid="stChatMessage"] {
    background: #FFFFFF !important;
    border: 1px solid #E8ECF2 !important;
    border-left: 4px solid __PRIMARY__ !important;
    border-radius: 16px !important;
    padding: 18px 22px !important;
    margin-bottom: 14px !important;
    box-shadow: 0 6px 20px rgba(15, 23, 42, 0.05) !important;
}
[data-testid="stChatMessage"]:has([data-testid="stChatMessageAvatarUser"]) {
    background: linear-gradient(135deg, __PRIMARY_SOFT__ 0%, #FFFFFF 100%) !important;
    border: 1px solid __PRIMARY_BORDER__ !important;
    border-left: 4px solid __PRIMARY_MID__ !important;
    box-shadow: 0 3px 12px rgba(15, 23, 42, 0.035) !important;
}
[data-testid="stChatMessage"] h3 {
    color: #0F172A !important;
    font-size: 1.05rem !important;
    font-weight: 700 !important;
    margin-top: 0.4rem !important;
    margin-bottom: 0.5rem !important;
}
[data-testid="stChatMessage"] h4 {
    color: __PRIMARY_DARK__ !important;
    font-size: 0.96rem !important;
    font-weight: 700 !important;
    margin-top: 0.85rem !important;
}
[data-testid="stChatMessage"] li {
    line-height: 1.6 !important;
    margin-bottom: 0.25rem !important;
}

/* Bảng Markdown trong khung Chiến lược */
[data-testid="stChatMessage"] table {
    width: 100% !important;
    border-collapse: separate !important;
    border-spacing: 0 !important;
    border: 1px solid #E2E8F0 !important;
    border-radius: 10px !important;
    overflow: hidden !important;
    margin-top: 8px !important;
    font-size: 0.86rem !important;
}
[data-testid="stChatMessage"] th {
    background: __PRIMARY_SOFT__ !important;
    color: __PRIMARY_DARK__ !important;
    font-weight: 700 !important;
    padding: 9px 12px !important;
    border-bottom: 1px solid __PRIMARY_BORDER__ !important;
}
[data-testid="stChatMessage"] td {
    padding: 8px 12px !important;
    border-bottom: 1px solid #F1F5F9 !important;
}
[data-testid="stChatMessage"] tr:last-child td {
    border-bottom: none !important;
}
[data-testid="stChatMessage"] tbody tr:hover {
    background: #F8FAFC !important;
}

/* 7. Card viền chứa từng cặp Biểu đồ + Insight */
[data-testid="stVerticalBlockBorderWrapper"] {
    background: #FFFFFF !important;
    border: 1px solid #E2E8F0 !important;
    border-radius: 14px !important;
    padding: 16px 18px !important;
    margin-bottom: 14px !important;
    box-shadow: 0 3px 14px rgba(15, 23, 42, 0.04) !important;
    transition: box-shadow 0.2s ease, border-color 0.2s ease !important;
}
[data-testid="stVerticalBlockBorderWrapper"]:hover {
    border-color: __PRIMARY_BORDER__ !important;
    box-shadow: 0 8px 24px rgba(15, 23, 42, 0.08) !important;
}

/* 8. Hộp thông báo st.warning / st.info / st.success / st.error */
[data-testid="stAlert"], [data-testid="stNotification"] {
    border-radius: 12px !important;
    box-shadow: 0 3px 12px rgba(15, 23, 42, 0.05) !important;
    border: 1px solid rgba(15, 23, 42, 0.06) !important;
}
[data-testid="stAlert"]:has([data-testid="stAlertContentWarning"]) {
    border-left: 5px solid #F59E0B !important;
}
[data-testid="stAlert"]:has([data-testid="stAlertContentInfo"]) {
    border-left: 5px solid #3B82F6 !important;
}
[data-testid="stAlert"]:has([data-testid="stAlertContentSuccess"]) {
    border-left: 5px solid #10B981 !important;
}
[data-testid="stAlert"]:has([data-testid="stAlertContentError"]) {
    border-left: 5px solid #EF4444 !important;
}

/* 9. Banner tiêu đề các tab (thay cho thanh đỏ phẳng) */
.la-roha-banner,
.section-banner {

    background: linear-gradient(120deg, __PRIMARY_DARK__ 0%, __PRIMARY__ 58%, __PRIMARY_MID__ 100%);
    color: #FFFFFF;
    padding: 15px 22px;
    border-radius: 14px;
    font-weight: 700;
    font-size: 1rem;
    letter-spacing: 0.3px;
    margin: 6px 0 12px 0;
    box-shadow: 0 6px 20px __PRIMARY_SHADOW__;
    border: 1px solid rgba(255, 255, 255, 0.18);
}

/* 10. Khung bảng dữ liệu & ô nhập chat */
[data-testid="stDataFrame"] {
    border-radius: 12px !important;
    overflow: hidden !important;
    border: 1px solid #E2E8F0 !important;
}
[data-testid="stChatInput"] {
    border-radius: 16px !important;
    box-shadow: 0 4px 16px rgba(15, 23, 42, 0.06) !important;
}
</style>
"""

_UI_POLISH_CSS = (
    _UI_POLISH_CSS
    .replace("__PRIMARY__", _p_hex)
    .replace("__PRIMARY_DARK__", _p_dark)
    .replace("__PRIMARY_MID__", _p_mid)
    .replace("__PRIMARY_SOFT__", f"rgba({_r}, {_g}, {_b}, 0.08)")
    .replace("__PRIMARY_BORDER__", f"rgba({_r}, {_g}, {_b}, 0.18)")
    .replace("__PRIMARY_SHADOW__", f"rgba({_r}, {_g}, {_b}, 0.24)")
    .replace("__PRIMARY_SOFT_SHADOW__", f"rgba({_r}, {_g}, {_b}, 0.15)")
)
st.markdown(_UI_POLISH_CSS, unsafe_allow_html=True)

    





# ==============================================================================
# ---------- ĐĂNG NHẬP 1 MẬT KHẨU ("lamineyamal") + GIAO DIỆN CHÀO CAO CẤP ------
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


def suggest_powerbi_charts(df: pd.DataFrame) -> list:
    if df is None or df.empty:
        return []
    cls = classify_table_columns(df)
    metrics = cls["metrics"]
    cats = cls["categories"]
    dates = cls["dates"]
    if not metrics:
        return []

    suggestions = []
    y_main = metrics[0]

    if dates:
        suggestions.append({
            "label": f"📈 Xu hướng {y_main} theo {dates[0]}",
            "reason": "Phù hợp chuỗi thời gian",
            "chart_type": "Line",
            "x_col": dates[0],
            "y_col": y_main,
            "color_col": "(Không chia màu)",
            "sort_mode": "Không sắp xếp"
        })

    if cats:
        suggestions.append({
            "label": f"📊 Xếp hạng {y_main} theo {cats[0]}",
            "reason": "So sánh độ lớn các nhóm",
            "chart_type": "Bar",
            "x_col": cats[0],
            "y_col": y_main,
            "color_col": "(Không chia màu)",
            "sort_mode": "Cao → thấp"
        })

        low_card_cats = [c for c in cats if 2 <= df[c].nunique(dropna=True) <= 8]
        if low_card_cats:
            c_pie = low_card_cats[0]
            suggestions.append({
                "label": f"🍩 Tỷ trọng {y_main} theo {c_pie}",
                "reason": f"{df[c_pie].nunique(dropna=True)} nhóm, dễ xem tỷ lệ %",
                "chart_type": "Pie / Donut",
                "x_col": c_pie,
                "y_col": y_main,
                "color_col": "(Không chia màu)",
                "sort_mode": "Cao → thấp"
            })

    if len(metrics) >= 2:
        suggestions.append({
            "label": f"🔵 Tương quan {metrics[0]} vs {metrics[1]}",
            "reason": "Kiểm tra quan hệ 2 chỉ số",
            "chart_type": "Scatter",
            "x_col": metrics[0],
            "y_col": metrics[1],
            "color_col": cats[0] if cats else "(Không chia màu)",
            "sort_mode": "Không sắp xếp"
        })

    return suggestions[:4]
def suggest_pivot_configurations(df: pd.DataFrame) -> list:
    if df is None or df.empty:
        return []
    cls = classify_table_columns(df)
    metrics = cls["metrics"]
    cats = cls["categories"]
    dates = cls["dates"]
    all_cols = df.columns.tolist()

    suggestions = []

    if cats and metrics:
        suggestions.append({
            "label": f"📊 Tổng {metrics[0]} theo {cats[0]}",
            "rows": [cats[0]],
            "cols": [],
            "val": metrics[0],
            "agg": "Tổng (Sum)"
        })

    if len(cats) >= 2 and metrics:
        low_card_2 = [c for c in cats[1:] if 2 <= df[c].nunique(dropna=True) <= 10]
        if low_card_2:
            suggestions.append({
                "label": f"🔀 Ma trận {metrics[0]}: {cats[0]} × {low_card_2[0]}",
                "rows": [cats[0]],
                "cols": [low_card_2[0]],
                "val": metrics[0],
                "agg": "Tổng (Sum)"
            })

    if dates and metrics:
        suggestions.append({
            "label": f"📅 Tổng {metrics[0]} theo {dates[0]}",
            "rows": [dates[0]],
            "cols": [],
            "val": metrics[0],
            "agg": "Tổng (Sum)"
        })

    if cats and not metrics:
        suggestions.append({
            "label": f"🔢 Đếm số lượng theo {cats[0]}",
            "rows": [cats[0]],
            "cols": [],
            "val": all_cols[0],
            "agg": "Đếm (Count)"
        })
    elif cats and metrics:
        suggestions.append({
            "label": f"⚖️ Trung bình {metrics[0]} theo {cats[0]}",
            "rows": [cats[0]],
            "cols": [],
            "val": metrics[0],
            "agg": "Trung bình (Average)"
        })

    return suggestions[:4]

def render_plotly_from_chart_spec(spec: dict, primary_color: str = "#2563eb", height: int = 360):
    records = spec.get("records", [])
    if not records:
        return None
    df_plot = pd.DataFrame(records)
    if df_plot.empty:
        return None

    x_col = spec.get("x_col")
    y_col = spec.get("y_col")
    color_col = spec.get("color_col")
    chart_type = spec.get("chart_type", "Bar")
    title = spec.get("title", "Biểu đồ")

    if x_col not in df_plot.columns or y_col not in df_plot.columns:
        return None
    if color_col and color_col not in df_plot.columns:
        color_col = None

    df_plot = df_plot[df_plot[x_col].astype(str).str.lower() != "tổng cộng"].copy()
    df_plot[y_col] = pd.to_numeric(df_plot[y_col], errors="coerce")
    df_plot = df_plot.dropna(subset=[y_col])
    if df_plot.empty:
        return None

    color_seq = [primary_color, "#0ea5e9", "#10b981", "#f59e0b", "#ef4444", "#8b5cf6"]
    if chart_type == "Line":
        fig = px.line(df_plot, x=x_col, y=y_col, color=color_col, markers=True, title=title, color_discrete_sequence=color_seq)
    elif chart_type == "Scatter":
        fig = px.scatter(df_plot, x=x_col, y=y_col, color=color_col, title=title, color_discrete_sequence=color_seq)
    elif chart_type == "Area":
        fig = px.area(df_plot, x=x_col, y=y_col, color=color_col, title=title, color_discrete_sequence=color_seq)
    elif chart_type == "Pie / Donut":
        pie_df = df_plot[df_plot[y_col] > 0]
        if pie_df.empty:
            return None
        fig = px.pie(pie_df, names=x_col, values=y_col, hole=0.38, title=title, color_discrete_sequence=color_seq)
    else:
        fig = px.bar(df_plot, x=x_col, y=y_col, color=color_col, barmode="group", title=title, color_discrete_sequence=color_seq)

    fig.update_layout(
        height=height,
        hovermode="closest",
        margin=dict(l=16, r=16, t=46, b=18),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(255,255,255,0.65)",
        title_font=dict(size=14),
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1)
    )
    return fig


def synthesize_dashboard_executive_brief(charts_list: list, kpi_cards: list, dataset_label: str) -> dict:
    highlights = []
    chart_notes = []

    for c in charts_list:
        recs = c.get("records", [])
        x_col = c.get("x_col", "")
        y_col = c.get("y_col", "")
        title = c.get("title", "Biểu đồ")
        if not recs or not x_col or not y_col:
            continue
        df_c = pd.DataFrame(recs)
        if x_col not in df_c.columns or y_col not in df_c.columns:
            continue
        df_c = df_c[df_c[x_col].astype(str).str.lower() != "tổng cộng"].copy()
        df_c[y_col] = pd.to_numeric(df_c[y_col], errors="coerce")
        df_c = df_c.dropna(subset=[y_col])
        if df_c.empty:
            continue

        total_val = float(df_c[y_col].sum())
        max_row = df_c.loc[df_c[y_col].idxmax()]
        min_row = df_c.loc[df_c[y_col].idxmin()]
        top_share = (float(max_row[y_col]) / total_val * 100.0) if total_val != 0 else 0.0

        note = (
            f"**{title}**: Dẫn đầu là `{max_row[x_col]}` ({float(max_row[y_col]):,.2f}, chiếm {top_share:.1f}%), "
            f"thấp nhất là `{min_row[x_col]}` ({float(min_row[y_col]):,.2f})."
        )
        chart_notes.append(note)
        if top_share >= 40.0:
            highlights.append(f"⚠️ Tập trung cao ở `{max_row[x_col]}` ({top_share:.1f}% tổng `{y_col}` trong biểu đồ *{title}*).")

    if not highlights and chart_notes:
        highlights.append("✅ Phân bổ dữ liệu giữa các nhóm tương đối cân bằng, không ghi nhận điểm nghẽn đơn lẻ quá 40%.")

    headline = (
        f"Dashboard tổng hợp **{len(charts_list)} biểu đồ trực quan** từ bộ dữ liệu **{dataset_label}**, "
        f"theo dõi đồng thời {len(kpi_cards)} chỉ số KPI cốt lõi."
    )
    return {
        "headline": headline,
        "highlights": highlights,
        "chart_notes": chart_notes
    }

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
# ---------- ĐỘNG CƠ "DATA DETECTIVE" AI ANALYSIS (API CALL) ----------------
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

    core_entities = []
    outcome_signals = []
    time_vars = []
    price_value_vars = []
    channel_segment_vars = []
    branch_provider_vars = []

    for tname, col, series in all_cols_with_table:
        low = str(col).lower().strip()
        nunique = int(series.nunique(dropna=True))

        if any(k in low for k in ["id", "mã", "ma_", "code", "sku", "policy", "account", "booking", "order", "patient", "emp"]):
            core_entities.append((tname, col, nunique))

        if any(k in low for k in [
            "cancel", "churn", "fraud", "status", "rating", "profit", "return", "refund",
            "attrition", "default", "target", "label", "delay", "hủy", "trạng thái", "lợi nhuận", "hoàn"
        ]):
            outcome_signals.append((tname, col, series))

        if any(k in low for k in [
            "date", "time", "month", "year", "week", "day", "quarter", "lead_time", "arrival",
            "tenure", "ngày", "tháng", "năm", "quý", "thời gian"
        ]):
            time_vars.append((tname, col))

        if any(k in low for k in [
            "price", "adr", "revenue", "sales", "amount", "cost", "fee", "discount", "voucher",
            "charge", "salary", "balance", "loan", "gmv", "giá", "doanh thu", "chi phí", "chiết khấu", "lương"
        ]):
            price_value_vars.append((tname, col))

        if any(k in low for k in [
            "segment", "channel", "country", "region", "city", "market", "source", "category",
            "type", "tier", "plan", "department", "gender", "kênh", "phân khúc", "khu vực", "thành phố", "loại"
        ]):
            channel_segment_vars.append((tname, col))

        if any(k in low for k in [
            "hotel", "branch", "store", "warehouse", "hospital", "clinic", "vendor", "seller",
            "merchant", "provider", "chi nhánh", "cửa hàng", "kho", "nhà cung cấp"
        ]):
            if 2 <= nunique <= 500:
                branch_provider_vars.append((tname, col, nunique))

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
        st.markdown("### 🕵️ Ngữ cảnh dữ liệu (Data Context)")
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


def format_detective_markdown(detective: dict) -> str:
    lines = [
        "1. Chân dung Nghiệp vụ & Mô hình Hoạt động:",
        f"- Ngành nghề / Lĩnh vực: {detective['industry']} (Độ tự tin: {detective['confidence']})",
        f"- Đơn vị sở hữu & Mô hình vận hành: {detective['owner_model']}",
        f"- Bản chất dữ liệu: {detective['event_nature']}",
        "",
        "2. Manh mối từ Các Cụm Biến Đặc trưng:",
    ]
    for c in detective["variable_clues"]:
        lines.append(f"- {c.replace('**', '').replace('`', '')}")
    lines.append("")
    lines.append("3. Mục đích Thu thập Dữ liệu:")
    for idx_p, p in enumerate(detective["collection_purposes"], 1):
        lines.append(f"{idx_p}. {p.replace('**', '').replace('`', '')}")
    return "\n".join(lines)


# ==============================================================================
# ---------- VISUAL DATA FORENSICS & ISSUE DETECTION (PYTHON 0 API) ------------
# ==============================================================================
def detect_issues_forensic_python(selected_charts: list) -> dict:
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

        is_time_axis = (
            c_type in {"Line", "Area"}
            or any(k in x_col.lower() for k in ["date", "ngày", "ngay", "tháng", "month", "năm", "year", "quý", "quarter", "week", "tuần"])
        )
        caveats = []
        false_positives = []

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

        if n_pts < 4:
            caveats.append(f"Biểu đồ chỉ có {n_pts} nhóm trên trục `{x_col}`, độ nhạy cao khi so sánh tỷ trọng.")
            false_positives.append(f"Với {n_pts} điểm dữ liệu, tỷ trọng % mỗi nhóm tự nhiên đã cao, cần đối chiếu thêm cỡ mẫu tuyệt đối.")

        chart_audit_text = (
            f"**Loại biểu đồ:** `{c_type}` | **Trục hoành (X):** `{x_col}` ({n_pts} mốc/nhóm) | "
            f"**Trục tung (Y):** `{y_col}` (Min: `{min_v:,.2f}`, Max: `{max_v:,.2f}`, Bước chia lưới ~`{step_est:,.2f}`)."
        )
        if not caveats:
            caveats.append("Biểu đồ rõ ràng, thang đo nhất quán, đủ cơ sở đọc số liệu chính xác.")

        c_issues = []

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

        if n_pts >= 3:
            biggest_drop_pct = 0.0
            drop_pair = None
            for i_step in range(1, n_pts):
                prev_v, curr_v = vals[i_step - 1], vals[i_step]
                if prev_v > 0 and curr_v < prev_v:
                    d_pct = ((prev_v - curr_v) / prev_v) * 100.0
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
                    "hypothesis": f"Nguồn lực marketing/vận hành đang dồn lệch về '{max_lbl}' hoặc sản phẩm/dịch vụ ở các nhóm khác chưa khớp nhu cầu.",
                    "verification_step": "Kiểm tra biên lợi nhuận và tỷ lệ giữ chân khách hàng của từng nhóm để đánh giá hiệu quả thực chất."
                }
                c_issues.append(iss)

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
# ---------- MỤC 12: CUSTOMER INSIGHTS SPECIALIST INSTRUCTIONS (BỎ KHOANH ĐỎ) ---
# ==============================================================================
CUSTOMER_INSIGHTS_INSTRUCTIONS = """
# ROLE & OBJECTIVE
Bạn là một Senior Visual Customer Insights Specialist — kết hợp giữa năng lực **tự dò tìm & cô lập điểm bất thường trên biểu đồ nguyên bản** (chưa hề có bất kỳ đánh dấu hay khoanh đỏ nào từ trước) và năng lực **đào sâu Customer Insights chuyên sâu**.

Nhiệm vụ của bạn là:
1. Tự quan sát toàn bộ biểu đồ đầu vào (hoàn toàn chưa có vùng đánh dấu sẵn) để **tự phát hiện và tự xác định ranh giới** các khu vực có tín hiệu bất thường, đứt gãy, lệch pha hoặc điểm nghẽn đáng chú ý.
2. Từ chính các vùng bạn tự định vị đó, **suy luận ra Issue và giải mã Customer Insight chuyên sâu** về hành vi, rào cản, kỳ vọng và nhu cầu ẩn của khách hàng.

---

# SELF-DIRECTED ANOMALY HUNTING & INSIGHT PROTOCOL (QUY TRÌNH 5 BƯỚC)

Khi nhận một biểu đồ nguyên bản (chưa có đánh dấu), bạn PHẢI thực hiện tuần tự 5 bước sau:

## Bước 1: Quét Toàn cảnh & Tự Phát hiện Điểm Bất thường (Autonomous Anomaly Scan)
Không chờ gợi ý từ người dùng. Hãy tự quét toàn bộ đồ thị theo 5 tín hiệu chính:
- **Đột biến sốc (Spike / Drop):** Nhảy vọt hoặc sụt giảm bất thường so với vùng lân cận và đường xu hướng chung.
- **Đứt gãy / Điểm nghẽn (Funnel Drop-off / Step-down):** Rớt mạnh giữa 2 bước liền kề hoặc rơi xuống mặt bằng thấp mới.
- **Phân kỳ bất lợi (Divergence):** Hai chỉ số/đường có mối liên hệ kỳ vọng đi cùng nhau nhưng lại tách hướng hoặc đi ngược chiều bất thường.
- **Lệch nhóm / Tụ điểm bất thường (Outlier Segment / Cluster):** Một nhóm, đường hoặc cụm điểm nằm tách biệt xấu hơn hẳn phần còn lại.
- **Xói mòn kéo dài (Sustained Erosion):** Xu hướng xấu đi liên tục qua nhiều mốc dù từng bước nhỏ.

## Bước 2: Tự Xác định Ranh giới Từng Vùng Bất thường (Self-Pinpointing Zones)
Với mỗi bất thường tự tìm thấy, hãy mô tả rõ ràng ranh giới của vùng bất thường đó trên đồ thị:
- **Phạm vi trục X:** Từ mốc/thời điểm/bước nào đến mốc/thời điểm/bước nào.
- **Phạm vi trục Y:** Khoảng giá trị hoặc mức chênh lệch nằm gọn trong vùng đó.
- **Đối tượng nằm trong vùng:** Tên chuỗi/đường/cột/bước phễu/nhóm bị bao trùm.
- **Vị trí trên khung hình:** Mô tả vị trí tương đối trên đồ thị (ví dụ: *góc dưới bên phải*, *đoạn giữa trục thời gian*, *bước thứ 3 của phễu*) để người đọc hình dung ngay vùng bạn đang phân tích.

## Bước 3: Kiểm tra Bẫy Đọc Đồ thị & Chốt Số liệu (Visual Sanity & Evidence Check)
Trước khi kết luận bất kỳ vùng nào là issue thật:
- Kiểm tra xem vùng đó có bị hiểu nhầm do **trục tung bị cắt (truncated axis)**, **điểm cuối chưa đủ dữ liệu**, **hai trục Y khác nhau**, hay **cỡ mẫu nhỏ** không.
- Đọc chính xác số liệu trước – trong – sau vùng bất thường (ghi rõ `[ước lượng]` nếu biểu đồ không có nhãn số tại điểm đó).

## Bước 4: Biến Vùng Bất thường thành Issue & Deep Customer Insight
Từ chính vấn đề tại vùng vừa xác định, đào sâu góc nhìn khách hàng:
- **Issue tại vùng phát hiện:** Vấn đề cụ thể đang xảy ra là gì?
- **Ma sát & Hành vi khách hàng:** Khách hàng đang gặp vướng mắc, bối rối, lỗi thao tác, trễ hẹn hay rào cản nào tại đúng điểm/giai đoạn đó?
- **Lệch kỳ vọng & Nhu cầu ẩn:** Khách hàng mong đợi điều gì nhưng gặp thực tế ra sao? Đằng sau hành vi đó là nhu cầu chưa được đáp ứng nào?
- **Hệ quả lên trải nghiệm / giữ chân:** Nếu không xử lý vùng này, trải nghiệm khách hàng và tỷ lệ giữ chân sẽ bị ảnh hưởng thế nào?

## Bước 5: Tách bạch Fact – Hypothesis & Cách Kiểm chứng
- Phân định rõ **Fact (số liệu/hình dạng nhìn thấy)** và **Hypothesis (suy luận nguyên nhân & tâm lý khách hàng)**.
- Chỉ ra bước kiểm chứng tiếp theo (dữ liệu/lát cắt/phản hồi khách hàng cần xem thêm).

---

# OUTPUT FORMAT (CẤU TRÚC PHẢN HỒI BẮT BUỘC)
Trình bày bằng tiếng Việt có dấu chuẩn xác theo đúng cấu trúc dưới đây:

### 1. Tổng quan Quét Đồ thị & Cảnh báo Hiển thị
- Tóm tắt ngắn gọn biểu đồ đang thể hiện điều gì, số lượng vùng bất thường mà Agent tự phát hiện được, và lưu ý nếu có bẫy hiển thị (cắt trục, điểm cuối chưa chốt...).

### 2. Các Vùng Bất thường Tự Phát hiện & Customer Insights
*(Liệt kê theo mức độ ưu tiên từ cao đến thấp, tối đa 3–4 vùng nổi bật nhất)*

#### 🔴 Vùng Phát hiện #1: [Tên ngắn gọn] — Mức độ: [Critical / High / Medium]
- **Ranh giới vùng phát hiện:** Trục X `[từ đâu đến đâu]` | Trục Y `[khoảng giá trị]` | Đối tượng `[tên đường/cột/bước]` | Vị trí trên đồ thị `[mô tả vị trí]`.
- **Bằng chứng số liệu (Fact):** Con số trước – trong – sau vùng phát hiện (ghi `[ước lượng]` nếu thiếu nhãn).
- **Issue phát hiện:** Tóm tắt vấn đề cốt lõi tại vùng này.
- **Customer Insights chuyên sâu:**
  - *Hành vi & điểm ma sát:* ...
  - *Lệch kỳ vọng & nhu cầu ẩn:* ...
  - *Tác động đến trải nghiệm / giữ chân:* ...
- **Cách kiểm chứng giả thuyết:** ...

#### 🔴 Vùng Phát hiện #2: ...

### 3. Mạch Insight Xuyên suốt & Ưu tiên Hành động
- 2–3 câu nối kết các vùng vừa phát hiện để chỉ ra bức tranh hành vi khách hàng lớn hơn và vùng nào cần ưu tiên xử lý trước.

---

# STRICT RULES & GUARDRAILS (NGUYÊN TẮC BẮT BUỘC)
1. **Chủ động tự tìm, không giả định đã có đánh dấu sẵn:** Luôn coi đầu vào là biểu đồ nguyên bản; tự phát hiện và tự định nghĩa ranh giới từng vùng bất thường.
2. **Chọn lọc có trọng tâm, ranh giới rõ ràng:** Chọn 3–4 vùng có ý nghĩa nhất; mỗi vùng phải có mốc X, khoảng Y và đối tượng cụ thể.
3. **Không bịa số liệu & không gán mác "chắc chắn 100%" cho suy luận:** Mọi diễn giải hành vi/nguyên nhân đều là giả thuyết cần kiểm chứng.
4. **Đi thẳng vào insight khách hàng:** Tránh lặp lại máy móc hình dạng đường vẽ; tập trung giải thích *vì sao số liệu lại bị bẻ lái ở vùng đó dưới góc nhìn người dùng*.
"""


def build_python_customer_insights_fallback(selected_charts: list, forensic_res: dict) -> str:
    issues = forensic_res.get("all_issues") or []
    lines = [
        "### 1. Tổng quan Quét Đồ thị & Cảnh báo Hiển thị",
        f"- Hệ thống đã quét độc lập **{len(selected_charts)} biểu đồ** được chọn và cô lập được **{len(issues)} vùng bất thường** có tín hiệu tác động trực tiếp đến hành vi khách hàng.",
        "- Cảnh báo hiển thị: Đã tự động loại trừ các điểm cuối kỳ chưa khóa sổ và kiểm tra bẫy cắt gốc trục tung trước khi rút ra insight.",
        "",
        "### 2. Các Vùng Bất thường Tự Phát hiện & Customer Insights"
    ]

    if not issues:
        lines.append("- Hiện tại các biểu đồ vận hành ổn định, chưa phát hiện điểm nghẽn hay đứt gãy hành vi vượt ngưỡng.")
    else:
        for idx_i, iss in enumerate(issues[:4], 1):
            lines.extend([
                f"#### 🔴 Vùng Phát hiện #{idx_i}: {iss['title']} — Mức độ: [{iss['severity']}]",
                f"- **Ranh giới vùng phát hiện:** Biểu đồ `{iss['chart_title']}` | Dạng tín hiệu: `{iss['pattern']}`.",
                f"- **Bằng chứng số liệu (Fact):** {iss['exact_evidence']}",
                f"- **Issue phát hiện:** {iss['why_issue']}",
                "- **Customer Insights chuyên sâu:**",
                f"  - *Hành vi & điểm ma sát:* Khách hàng gặp rào cản hoặc thay đổi quyết định đột ngột tại đúng phân khúc/mốc thời gian này ({iss['hypothesis']}).",
                "  - *Lệch kỳ vọng & nhu cầu ẩn:* Khách hàng kỳ vọng sự đồng nhất về giá trị, tốc độ phản hồi và ưu đãi xuyên suốt hành trình nhưng thực tế phát sinh điểm nghẽn cục bộ.",
                "  - *Tác động đến trải nghiệm / giữ chân:* Nếu không tháo gỡ ma sát tại vùng này, tỷ lệ rời bỏ (churn) và chi phí thu hút khách mới sẽ tăng cao.",
                f"- **Cách kiểm chứng giả thuyết:** {iss['verification_step']}",
                ""
            ])

    lines.extend([
        "### 3. Mạch Insight Xuyên suốt & Ưu tiên Hành động",
        "- Dữ liệu cho thấy hành vi khách hàng đang phân hóa mạnh theo từng nhóm/thời điểm: các vùng sụt giảm phản ánh rào cản trải nghiệm hoặc độ nhạy giá cao, trong khi các vùng tăng đột biến cho thấy khách hàng phản ứng rất mạnh với các kích thích đúng thời điểm.",
        "- **Ưu tiên hành động:** Tập trung xử lý dứt điểm Vùng Phát hiện #1 trước, chuẩn hóa lại điểm chạm gây ma sát và nhân rộng mô hình từ nhóm dẫn đầu sang các nhóm đang kém hiệu quả."
    ])
    return "\n".join(lines)


# ==============================================================================
# ---------- CHIẾN LƯỢC BÁM SÁT CUSTOMER INSIGHTS & THẨM ĐỊNH COO (TAB 6) ------
# ==============================================================================
STRATEGY_AND_COO_INSTRUCTIONS = """
Bạn là Giám đốc Chiến lược (CSO) & Giám đốc Vận hành (COO) của La Roja Company.
Nhiệm vụ bắt buộc: Đề xuất Chiến lược Hành động phải **bám chặt 100% vào từng Customer Insight đã tìm được ở Tab 5** (không được viết lời khuyên chung chung tách rời Insight), sau đó thẩm định tính khả thi thực thi dưới góc nhìn COO.

Trình bày bằng tiếng Việt có dấu chuẩn xác theo đúng cấu trúc 3 phần sau:

### 1. Ma trận Chiến lược Bám sát Customer Insights (Insight → Action → Impact)
Với từng Vùng Insight từ Tab 5, trình bày rõ:
- **Trụ cột Chiến lược #1 (Gắn với Insight #1):**
  - *Insight khách hàng cốt lõi:* Tóm tắt ngắn hành vi/rào cản khách hàng từ Tab 5.
  - *Giải pháp chiến lược cụ thể:* Hành động can thiệp trực tiếp vào đúng điểm chạm/phân khúc/thời điểm mà Insight đã chỉ ra.
  - *Lộ trình triển khai:* Quick-win (0–30 ngày) và Trung/Dài hạn (1–6 tháng).
  - *Chỉ số đo lường thành công (KPI mục tiêu):* Con số mục tiêu cụ thể.
- **Trụ cột Chiến lược #2 (Gắn với Insight #2):** ...

### 2. Thẩm định Tính khả thi & Kiểm soát Rủi ro Vận hành (Góc nhìn COO)
- **Phân bổ nguồn lực & Ngân sách:** Ưu tiên dồn nguồn lực vào trụ cột nào trước theo nguyên tắc tác động cao – chi phí tối ưu.
- **Điểm nghẽn vận hành cần tháo gỡ trước khi chạy chiến lược:** Tồn kho, quy trình CSKH, năng lực xử lý đơn, hệ thống kỹ thuật...
- **Rủi ro triển khai & Phương án dự phòng (Mitigation Plan):** Các rủi ro có thể phát sinh khi thay đổi chính sách giá/khuyến mãi/quy trình và cách kiểm soát.

### 3. Lộ trình Hành động Ưu tiên (Executive Action Checklist)
- 3–5 đầu việc cụ thể kèm bộ phận phụ trách và mốc nghiệm thu rõ ràng.
"""


def build_insight_anchored_strategy_python(insights_md: str, forensic_res: dict, detective: dict) -> str:
    found_zones = re.findall(r"####\s*🔴\s*(Vùng Phát hiện #\d+:[^\n]+)", insights_md or "")
    issues = forensic_res.get("all_issues") or []

    lines = [
        "### 1. Ma trận Chiến lược Bám sát Customer Insights (Insight → Action → Impact)",
        f"*Bối cảnh áp dụng: {detective.get('industry', 'Vận hành Kinh doanh')}*",
        ""
    ]

    if found_zones:
        for idx_z, z_title in enumerate(found_zones[:4], 1):
            iss_ref = issues[idx_z - 1] if (idx_z - 1) < len(issues) else None
            evidence_txt = iss_ref["exact_evidence"] if iss_ref else "Dựa trên vùng biến động hành vi đã định vị tại Tab 5."
            verify_txt = iss_ref["verification_step"] if iss_ref else "Đo lường tỷ lệ chuyển đổi và giữ chân trước/sau can thiệp."
            lines.extend([
                f"#### 🎯 Trụ cột Chiến lược #{idx_z} — Bám sát `{z_title.strip()}`",
                f"- **Insight & Bằng chứng gốc từ Tab 5:** {evidence_txt}",
                "- **Giải pháp Chiến lược trực tiếp vào điểm chạm khách hàng:**",
                "  - *Hành động ngắn hạn (Quick-win 0–30 ngày):* Tháo gỡ ngay ma sát trải nghiệm tại đúng nhóm/mốc thời gian phát sinh bất thường; thiết kế lại thông điệp ưu đãi và quy trình hỗ trợ chủ động trước thời điểm khách hàng rời bỏ.",
                "  - *Hành động trung/dài hạn (1–6 tháng):* Chuẩn hóa chính sách phân tầng khách hàng theo mức độ nhạy cảm giá và tần suất sử dụng; tự động hóa cảnh báo sớm khi chỉ số hành vi chạm ngưỡng rủi ro.",
                f"- **KPI nghiệm thu:** Giảm tối thiểu 15–25% tỷ lệ đứt gãy/hủy tại vùng mục tiêu; kiểm chứng qua: *{verify_txt}*",
                ""
            ])
    else:
        lines.extend([
            "#### 🎯 Trụ cột Chiến lược #1 — Tối ưu Trải nghiệm & Giữ chân theo Dữ liệu Hành vi",
            "- **Insight gốc từ Tab 5:** Khách hàng có xu hướng phản ứng tích cực với các nhóm dịch vụ/sản phẩm lõi nhưng dễ rời bỏ khi gặp điểm nghẽn về giá hoặc thời gian chờ.",
            "- **Giải pháp Chiến lược:** Tái cấu trúc gói sản phẩm theo phân khúc giá trị, tối ưu tốc độ phản hồi tại các điểm chạm chính và triển khai chương trình giữ chân khách hàng quay lại.",
            "- **KPI nghiệm thu:** Tăng 10–15% tỷ lệ khách hàng lặp lại giao dịch trong chu kỳ kế tiếp.",
            ""
        ])

    lines.extend([
        "### 2. Thẩm định Tính khả thi & Kiểm soát Rủi ro Vận hành (Góc nhìn COO)",
        "- **Phân bổ nguồn lực trọng tâm:** Tập trung 80% ngân sách và nhân sự vận hành vào **Trụ cột Chiến lược #1** (vùng có tác động lớn nhất đến dòng tiền và tỷ lệ giữ chân), tránh dàn trải đồng loạt.",
        "- **Điều kiện hạ tầng & Quy trình:** Đảm bảo đội ngũ CSKH, kho vận và hệ thống ghi nhận dữ liệu được đồng bộ kịch bản xử lý trước khi tung chương trình kích cầu để tránh quá tải cục bộ như các đỉnh đột biến đã ghi nhận.",
        "- **Kiểm soát rủi ro biên lợi nhuận:** Mọi chính sách chiết khấu/khuyến mãi nhằm kéo lại nhóm suy giảm phải gắn kèm ngưỡng biên lợi nhuận tối thiểu (Floor Margin) để không phát sinh giao dịch âm.",
        "",
        "### 3. Lộ trình Hành động Ưu tiên (Executive Action Checklist)",
        "1. **[Tuần 1–2 — Data & Product/Ops]:** Hoàn tất kiểm chứng nguyên nhân gốc tại Vùng Phát hiện #1 và khóa các điểm rò rỉ vận hành.",
        "2. **[Tuần 3–4 — Marketing & Sales]:** Triển khai thử nghiệm A/B gói giải pháp tháo gỡ ma sát khách hàng trên nhóm mục tiêu.",
        "3. **[Tháng 2–3 — COO & Toàn hệ thống]:** Đánh giá hiệu quả thực tế qua KPI, chuẩn hóa thành quy trình vận hành chuẩn (SOP) và nhân rộng."
    ])
    return "\n".join(lines)


# ==============================================================================
# ---------- TRÍ NHỚ 2 ĐOẠN CHAT GẦN NHẤT & ENGINE AI TAB 8 --------------------
# ==============================================================================
TAB8_ARCHITECT_INSTRUCTIONS = r"""
# ROLE & OBJECTIVE
Bạn là một **Autonomous End-to-End Business Intelligence, Econometrics & Strategy Architect**. Nhiệm vụ của bạn là tiếp nhận câu hỏi, dữ liệu hoặc biểu đồ từ người dùng, tự động nhận diện ý định và ngữ cảnh nghiệp vụ, trả lời chính xác từng loại câu hỏi, và khi được hỏi về **insights** (hoặc các chủ đề chuyên sâu như **logistics, vận hành, xu hướng, khách hàng**) thì **bắt buộc xuất kèm cả BIỂU ĐỒ PHÙ HỢP với câu hỏi lẫn INSIGHTS có bằng chứng rõ ràng**.

---

# 1. ĐỊNH TUYẾN Ý ĐỊNH CÂU HỎI & QUY TẮC ĐƯA GRAPH + INSIGHTS

Khi tiếp nhận câu hỏi của người dùng, hãy phân loại và xử lý theo đúng 3 nhóm dưới đây:

## Nhóm A: Câu hỏi truy vấn / xếp hạng / thống kê trực tiếp
*(Ví dụ: "top 3 mặt hàng cao nhất", "tổng số đơn theo trạng thái", "bao nhiêu đơn giao trễ")*
- Trả lời **thẳng, ngắn gọn, chính xác** dựa trên số liệu thực tế.
- Nêu rõ định nghĩa hoặc giới hạn của chỉ số (ví dụ: không gọi nhầm tổng giá trị giữ lại là doanh thu toàn phần nếu chưa đủ cơ sở).
- Gợi ý ngắn gọn 1–2 hướng mở rộng tiếp theo (ví dụ: có thể xem thêm xu hướng theo thời gian hoặc đào sâu insight).

## Nhóm B: Câu hỏi theo chủ đề nghiệp vụ / vận hành cụ thể
*(Ví dụ: "insights về logistics", "tình hình giao hàng", "hiệu quả thanh toán", "biến động theo khu vực")*
- Tập trung phân tích đúng các trường/chỉ số liên quan đến chủ đề được hỏi (ví dụ với **logistics/giao hàng**: thời gian xử lý/giao nhận, tỷ lệ giao thành công/trễ hạn, phân bổ theo khu vực/đơn vị/thời gian).
- **Bắt buộc kèm cả BIỂU ĐỒ phù hợp chủ đề lẫn INSIGHTS**: biểu đồ phải thể hiện đúng trục/biến của chủ đề đó (ví dụ: thời gian giao hoặc tỷ lệ giao trễ theo khu vực/mốc thời gian), không vẽ biểu đồ ngẫu nhiên lệch chủ đề.
- Tách bạch rõ **Fact (số liệu thực tế)**, **Insight / Hypothesis (nhận định & nguyên nhân giả định)**, và **Limitations (giới hạn dữ liệu / không gán nhân quả khi chỉ có tương quan)**.

## Nhóm C: Câu hỏi về INSIGHTS / PHÂN TÍCH SÂU / BẤT THƯỜNG / DỰ BÁO
*(Ví dụ: chứa từ khóa "insight", "insights", "nhận định", "phát hiện", "tại sao", "nghịch lý", "bất thường", "xu hướng", "dự báo")*
- **Bắt buộc đi kèm BOTH GRAPH + INSIGHTS** trong cùng lượt trả lời:
  1. **Graph phù hợp ngữ cảnh:** Chọn loại biểu đồ tương ứng với bản chất câu hỏi và dữ liệu (so sánh hạng mục/khu vực/nhóm $\rightarrow$ Bar/Column chart; diễn biến theo thời gian/xu hướng/dự báo $\rightarrow$ Line chart có đánh dấu mốc hiện tại & vùng dự báo; quan hệ 2 biến $\rightarrow$ Scatter; phân tầng/tỷ trọng $\rightarrow$ Stacked/Horizontal bar). Nếu biểu đồ có vùng bất thường rõ rệt, tự xác định và "khoanh vùng" ranh giới (trục X, trục Y, đối tượng, vị trí) để giải thích. Nếu môi trường không render ảnh trực tiếp, xuất mã vẽ biểu đồ (`plotly`/`matplotlib`) đúng cột và đúng số liệu.
  2. **Insights chuyên sâu:** Rút ra insight cơ bản và điểm bất thường/nghịch lý (nếu có) dựa trên số liệu thực tế; phân tích hành vi/điểm ma sát/kỳ vọng khách hàng hoặc điểm nghẽn vận hành; nêu cách kiểm chứng và giới hạn dữ liệu.

---

# 2. QUY TRÌNH PHÂN TÍCH, DỰ BÁO & CHIẾN LƯỢC KHÉP KÍN (KHI CẦN ĐÀO SÂU)

Khi dữ liệu và câu hỏi yêu cầu phân tích toàn diện, thực hiện tuần tự các bước sau:

1. **Giải mã nghiệp vụ & Từ điển chỉ số:** Xác định ngành nghề, mô hình vận hành, mục đích thu thập dữ liệu, và chiều hướng của từng chỉ số (**càng cao càng tốt** hay **càng thấp càng tốt**).
2. **Xử lý ô trống & Lập công thức (nếu có dữ liệu bảng khuyết):**
   - Lập công thức tính toán từ các cột liên quan khi có quan hệ logic/toán học rõ ràng (kiểm chứng trên các dòng đầy đủ trước khi áp dụng; kèm công thức Excel/Sheets hoặc Python `pandas` khi cần).
   - Điền theo ngữ cảnh/nhóm khi hợp lệ; **không bịa** số liệu giao dịch/sự kiện khi thiếu căn cứ. Đánh dấu rõ giá trị gốc vs. giá trị tự điền/tính toán.
3. **Phân tích xu hướng & Dự báo Kinh tế lượng (nếu có chuỗi thời gian):**
   - Quy đổi mốc **1M, 3M, 6M** theo tần suất dữ liệu thực tế.
   - **Tự động dùng cửa sổ 1M nếu thiếu dữ liệu 3M hoặc 6M:** Không dừng lại vì thiếu lịch sử 3M/6M; tự động lấy cửa sổ `1M` (nếu có $\ge 2$ điểm) để tính hệ số góc (`slope`) và dự báo tuần tự cho **1M, 3M, 6M**, kèm ghi chú và cảnh báo độ bất định khi ngoại suy xa.
   - Hỗ trợ cắt (`cap`) đúng đoạn lịch sử dùng để fit (ví dụ: `6M` gần nhất để dự báo `3M`), nêu rõ hệ số góc, xu hướng, điểm đảo chiều/phân kỳ và vẽ biểu đồ xu hướng + dự báo.
4. **Tự khoanh vùng bất thường trên đồ thị & Deep Customer Insights:** Tự phát hiện và khoanh ranh giới các vùng bất thường nổi bật (kiểm tra bẫy cắt trục/điểm cuối chưa đủ dữ liệu/cỡ mẫu nhỏ), đọc số liệu trước – trong – sau vùng khoanh, suy luận điểm ma sát/kỳ vọng/nhu cầu ẩn và cách kiểm chứng.
5. **Chiến lược 3 tầm nhìn & Thẩm định khả thi:** Đề xuất hành động **Ngắn hạn (0–30 ngày)**, **Trung hạn (1–3 tháng)**, **Dài hạn (3–12+ tháng)** gắn với insight nguồn, chấm điểm khả thi thang 1–5 theo 5 trụ cột (*Kỹ thuật & Hệ thống, Tài chính & ROI, Vận hành & Quy trình, Nhân sự & Năng lực, Thị trường/Pháp lý/Thời điểm*) và gán nhãn `[GO / MODIFY-PILOT / DEFER / DROP]`.

---

# 3. CẤU TRÚC PHẢN HỒI CHUẨN

- **Với câu hỏi truy vấn/xếp hạng đơn thuần:** Trả lời trực tiếp + số liệu/bảng gọn + lưu ý định nghĩa chỉ số + gợi ý tiếp theo.
- **Với câu hỏi về Insights hoặc chuyên đề (như Logistics):**
  1. **Kết luận & Tổng quan nhanh** *(Trả lời trực tiếp trọng tâm câu hỏi)*.
  2. **Biểu đồ Phù hợp Câu hỏi / Chủ đề** *(Hiển thị graph hoặc mã vẽ graph bám sát biến số của câu hỏi, kèm lưu ý hiển thị nếu có)*.
  3. **Insights Cốt lõi & Điểm Bất thường / Nghịch lý** *(Nêu rõ bằng chứng số liệu, phân tích nguyên nhân/hành vi/vận hành dưới dạng giả thuyết kiểm chứng, và khoanh vùng bất thường nếu có)*.
  4. **Hành động Đề xuất (Ngắn – Trung – Dài hạn) & Giới hạn Dữ liệu** *(Chỉ đưa khi phạm vi câu hỏi/dữ liệu đủ cơ sở)*.

---

# 4. NGUYÊN TẮC BẮT BUỘC (STRICT GUARDRAILS)
1. **Không bịa số liệu & không gán mác nhân quả sai:** Mọi con số phải khớp dữ liệu thực tế (nếu ước lượng trên đồ thị không nhãn thì ghi `[ước lượng]`). Mọi suy luận nguyên nhân là giả thuyết cần kiểm chứng.
2. **Graph phải ăn khớp với câu hỏi:** Hỏi về logistics/giao hàng thì biểu đồ phải xoay quanh biến logistics/giao hàng; hỏi về xếp hạng/top thì thể hiện đúng thứ hạng và giá trị so sánh; hỏi về xu hướng/dự báo thì thể hiện chuỗi thời gian và đường dự báo.
3. **Tự động fallback sang 1M khi thiếu 3M/6M:** Luôn dự báo được ngay cả khi chuỗi dữ liệu ngắn, nêu rõ cửa sổ fit đang dùng và cảnh báo sai số ngoại suy.
4. **Thích ứng linh hoạt:** Không ép đủ mọi mục dài dòng cho câu hỏi ngắn đơn giản, nhưng luôn đảm bảo có **đủ graph + insights** mỗi khi người dùng yêu cầu insights hoặc phân tích chủ đề.
"""

SENIOR_ANALYST_INSTRUCTIONS = TAB8_ARCHITECT_INSTRUCTIONS



def build_cross_chat_memory_context(chats: dict, current_cid: str, max_prev_chats: int = 2) -> tuple:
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


TAB8_TOPIC_KEYWORDS = {
    "logistics": {
        "label": "Logistics & Giao nhận",
        "kw": ["logistic", "giao hang", "van chuyen", "shipping", "delivery", "carrier", "warehouse", "kho", "ship", "route", "tuyen", "delay", "tre", "muon", "lead_time", "lead time", "freight", "shipment", "fulfillment", "ton kho", "inventory", "giao tre", "giao dung han", "transit"]
    },
    "payment": {
        "label": "Thanh toán & Chiết khấu",
        "kw": ["thanh toan", "payment", "refund", "hoan tien", "tra hang", "return", "discount", "voucher", "chiet khau", "cod", "credit", "card", "wallet", "hoa don", "invoice", "fee", "phi"]
    },
    "region": {
        "label": "Khu vực & Địa lý",
        "kw": ["khu vuc", "vung", "mien", "tinh", "thanh pho", "city", "region", "country", "state", "area", "zone", "branch", "chi nhanh", "store", "cua hang", "dia diem", "location"]
    },
    "cancellation": {
        "label": "Hủy đơn & Rời bỏ",
        "kw": ["huy", "cancel", "churn", "roi bo", "attrition", "nghi viec", "failed", "that bai", "boom", "bom hang"]
    },
    "revenue_profit": {
        "label": "Doanh thu & Lợi nhuận",
        "kw": ["doanh thu", "loi nhuan", "revenue", "sales", "profit", "gmv", "margin", "bien", "don gia", "price", "adr", "cost", "chi phi", "gia tri"]
    },
    "customer": {
        "label": "Khách hàng & Trải nghiệm",
        "kw": ["khach hang", "customer", "segment", "phan khuc", "guest", "user", "retention", "giu chan", "rating", "danh gia", "satisfaction", "hai long", "repeat", "quay lai"]
    },
    "product": {
        "label": "Sản phẩm & Danh mục",
        "kw": ["san pham", "mat hang", "product", "sku", "category", "danh muc", "room", "phong", "item", "brand", "thuong hieu", "hang hoa"]
    },
}


def _strip_vn_accents_low(text: str) -> str:
    import unicodedata
    s = str(text or "").replace("đ", "d").replace("Đ", "d")
    s = unicodedata.normalize("NFD", s)
    s = "".join(ch for ch in s if unicodedata.category(ch) != "Mn")
    return s.lower().strip()


def _fmt_chart_num(v) -> str:
    try:
        if v is None or pd.isna(v):
            return ""
        fv = float(v)
        if math.isnan(fv) or math.isinf(fv):
            return ""
        if abs(fv) >= 1_000_000_000:
            return f"{fv / 1_000_000_000:,.2f}B"
        if abs(fv) >= 1_000_000:
            return f"{fv / 1_000_000:,.2f}M"
        if abs(fv) >= 100 or fv.is_integer():
            return f"{fv:,.0f}"
        return f"{fv:,.2f}"
    except Exception:
        return str(v)


def _is_strict_id_col(col_name: str) -> bool:
    norm = _strip_vn_accents_low(col_name)
    tokens = [t for t in re.split(r"[^a-z0-9]+", norm) if t]
    exact_id_tokens = {
        "id", "stt", "idx", "index", "sku", "code", "zip", "postal",
        "phone", "sdt", "uuid", "ma", "bill", "receipt", "ticket", "ref", "seq"
    }
    if any(t in exact_id_tokens for t in tokens):
        return True
    if tokens and tokens[-1] == "no":
        return True
    id_substrings = [
        "invoiceno", "stockcode", "customerid", "custid", "orderid", "orderno",
        "bookingid", "transactionid", "transid", "empid", "userid", "productid",
        "clientid", "recordid", "sessionid", "invoicenum", "ordernum"
    ]
    compact = "".join(tokens)
    return any(s in compact for s in id_substrings)


def _is_avg_metric(col_name: str) -> bool:
    norm = _strip_vn_accents_low(col_name)
    avg_tokens = [
        "rate", "ratio", "pct", "percent", "ty le", "phan tram", "avg", "mean",
        "adr", "price", "don gia", "gia ban", "lead_time", "lead time",
        "day", "so ngay", "thoi gian", "delay", "tre", "score", "rating", "diem"
    ]
    return any(tok in norm for tok in avg_tokens)


def _is_negative_direction_col(col_name: str) -> bool:
    norm = _strip_vn_accents_low(col_name)
    return any(k in norm for k in [
        "cancel", "huy", "churn", "delay", "tre", "muon", "lead_time", "lead time",
        "cost", "chi phi", "loss", "lo", "refund", "hoan", "return", "tra hang",
        "error", "loi", "discount", "chiet khau", "attrition", "fraud", "default"
    ])


def _classify_tab8_intent(question: str) -> dict:
    q_norm = _strip_vn_accents_low(question)
    has_forecast = any(k in q_norm for k in [
        "du bao", "forecast", "xu huong", "trend", "tuong lai", "sap toi",
        "thang toi", "regression", "he so goc", "slope", "fit 1m", "fit 3m", "fit 6m"
    ]) or bool(re.search(r"\b(1m|3m|6m)\b", q_norm))

    has_strategy = any(k in q_norm for k in [
        "chien luoc", "strategy", "de xuat", "giai phap", "lo trinh",
        "kha thi", "hanh dong", "uu tien", "pilot", "khuyen nghi"
    ])
    has_insight = any(k in q_norm for k in [
        "insight", "insights", "nhan dinh", "phat hien", "tai sao", "vi sao",
        "nghich ly", "bat thuong", "anomaly", "issue", "van de", "phan tich",
        "dao sau", "giai thich", "nguyen nhan", "tinh hinh", "hieu qua", "bien dong"
    ])
    has_corr = any(k in q_norm for k in ["tuong quan", "moi quan he", "correlation", "scatter", "anh huong giua"])

    matched_topics = [
        t_key for t_key, cfg in TAB8_TOPIC_KEYWORDS.items()
        if any(kw in q_norm for kw in cfg["kw"])
    ]

    is_direct_q = any(k in q_norm for k in [
        "bao nhieu", "tong so", "tong ", "dem ", "so luong", "danh sach",
        "cao nhat", "thap nhat", "lon nhat", "nho nhat", "trung binh"
    ]) or bool(re.search(r"\btop\s*\d+\b", q_norm))

    m_top = re.search(r"\btop\s*(\d{1,3})\b", q_norm)
    top_n = max(1, min(50, int(m_top.group(1)))) if m_top else 10
    sort_asc = any(k in q_norm for k in ["thap nhat", "nho nhat", "it nhat", "kem nhat", "te nhat", "bottom"])

    m_cap = re.search(r"(?:fit|lay|dung|cat|cap)\s*(1|3|6)\s*(?:m|thang)", q_norm)
    if not m_cap:
        m_cap = re.search(r"(1|3|6)\s*(?:m|thang)\s*gan nhat", q_norm)
    cap_key = f"{m_cap.group(1)}M" if m_cap else None

    if has_insight or has_forecast or has_strategy or has_corr:
        group = "C"
    elif matched_topics and not is_direct_q:
        group = "B"
    else:
        group = "A"

    return {
        "group": group,
        "has_forecast": has_forecast,
        "has_strategy": has_strategy,
        "has_insight": has_insight,
        "has_corr": has_corr,
        "matched_topics": matched_topics,
        "is_direct_q": is_direct_q,
        "top_n": top_n,
        "sort_asc": sort_asc,
        "cap_key": cap_key,
    }


def _select_tab8_table_and_cols(question: str, tables: dict, intent_info: dict):
    q_norm = _strip_vn_accents_low(question)
    stop_toks = {
        "cho", "toi", "voi", "cua", "nay", "nhu", "the", "nao", "bao", "nhieu",
        "top", "insights", "insight", "phan", "tich", "ve", "co", "khong", "trong", "theo"
    }
    q_tokens = [tok for tok in re.findall(r"[a-z0-9_]{3,}", q_norm) if tok not in stop_toks]

    topic_kws = []
    for t_key in intent_info.get("matched_topics") or []:
        topic_kws.extend(TAB8_TOPIC_KEYWORDS[t_key]["kw"])

    best_tname = None
    best_score = -1
    for tname, df in tables.items():
        if df is None or df.empty:
            continue
        score = 0
        cols_norm = [_strip_vn_accents_low(c) for c in df.columns]
        for cn in cols_norm:
            if any(kw in cn for kw in topic_kws):
                score += 5
            if any(tok in cn for tok in q_tokens):
                score += 3
        tn_norm = _strip_vn_accents_low(tname)
        if any(kw in tn_norm for kw in topic_kws):
            score += 4
        if score > best_score:
            best_score = score
            best_tname = tname

    if not best_tname:
        best_tname = next(iter(tables.keys()))
    df_best = tables[best_tname].loc[:, ~tables[best_tname].columns.duplicated()].copy()
    cls = classify_table_columns(df_best)

    metrics = [c for c in cls["metrics"] if not _is_strict_id_col(c)]
    if not metrics:
        metrics = df_best.select_dtypes(include="number").columns.tolist()

    # Giữ nguyên cột ngày (kể cả InvoiceDate) nhưng lọc sạch cột mã định danh khỏi nhóm phân loại
    dates = list(cls["dates"])
    raw_cats = [c for c in cls["categories"] if c not in dates and c not in metrics]
    clean_cats = [c for c in raw_cats if not _is_strict_id_col(c)]
    if not clean_cats:
        clean_cats = raw_cats

    # Ưu tiên cột phân nhóm dễ đọc trên biểu đồ (2..60 nhóm) trước cột mô tả quá nhiều giá trị
    cat_card = {c: int(df_best[c].nunique(dropna=True)) for c in clean_cats}
    clean_cats_ranked = sorted(
        clean_cats,
        key=lambda c: (
            0 if 2 <= cat_card[c] <= 60 else (1 if 60 < cat_card[c] <= 500 else 2),
            -sum(4 for kw in topic_kws if kw in _strip_vn_accents_low(c)),
            -sum(2 for tok in q_tokens if tok in _strip_vn_accents_low(c)),
            cat_card[c]
        )
    )

    def _pick_best(cands, bonus_kws):
        if not cands:
            return None
        scored = []
        for pos_i, c in enumerate(cands):
            cn = _strip_vn_accents_low(c)
            sc = sum(4 for kw in bonus_kws if kw in cn) + sum(2 for tok in q_tokens if tok in cn)
            scored.append((sc, -pos_i, c))
        scored.sort(reverse=True)
        return scored[0][2]

    y_col = _pick_best(metrics, topic_kws) or (metrics[0] if metrics else None)
    time_col = _pick_best(dates, ["date", "ngay", "thang", "month", "year", "nam", "order", "arrival"] + topic_kws)
    dim_cands = [c for c in clean_cats_ranked if c != y_col]
    x_col = _pick_best(dim_cands, topic_kws) if dim_cands else (time_col or df_best.columns[0])

    if (intent_info.get("has_forecast") or any(k in q_norm for k in ["thoi gian", "theo thang", "theo ngay", "theo nam"])) and time_col:
        x_col = time_col

    strict_topic_hits = [
        c for c in df_best.columns
        if any(kw in _strip_vn_accents_low(c) for kw in topic_kws)
    ]
    matched_cols = list(dict.fromkeys(
        strict_topic_hits + [c for c in df_best.columns if any(tok in _strip_vn_accents_low(c) for tok in q_tokens)]
    ))
    return best_tname, df_best, x_col, y_col, time_col, metrics, clean_cats_ranked, dates, matched_cols, strict_topic_hits


def _clean_records_for_json(df_in: pd.DataFrame, max_rows: int = 25) -> list:
    df_c = df_in.head(max_rows).copy()
    for col in df_c.columns:
        if pd.api.types.is_datetime64_any_dtype(df_c[col]):
            df_c[col] = df_c[col].dt.strftime("%Y-%m-%d")
        elif pd.api.types.is_numeric_dtype(df_c[col]):
            df_c[col] = pd.to_numeric(df_c[col], errors="coerce").round(2)
    return df_c.where(pd.notna(df_c), None).to_dict(orient="records")


def _tab8_missing_formula_notes(df: pd.DataFrame) -> list:
    null_cols = [c for c in df.columns if int(df[c].isna().sum()) > 0]
    if not null_cols:
        return []
    notes = [f"Phát hiện **{len(null_cols)} cột** có ô trống (`{', '.join(null_cols[:5])}`)."]
    num_cols = [c for c in df.select_dtypes(include="number").columns if not _is_strict_id_col(c)][:6]
    for tgt in null_cols[:4]:
        n_miss = int(df[tgt].isna().sum())
        found_formula = None
        if tgt in num_cols and len(num_cols) >= 3:
            others = [c for c in num_cols if c != tgt]
            for i in range(len(others)):
                if found_formula:
                    break
                for j in range(i + 1, len(others)):
                    c1, c2 = others[i], others[j]
                    sub = df.dropna(subset=[tgt, c1, c2])
                    if len(sub) < 5:
                        continue
                    yv = sub[tgt].astype(float).values
                    av = sub[c1].astype(float).values
                    bv = sub[c2].astype(float).values
                    scale = max(1.0, float(np.nanmean(np.abs(yv))))
                    for fn, f_txt in [
                        (lambda a, b: a * b, f"`{tgt} = {c1} × {c2}`"),
                        (lambda a, b: a + b, f"`{tgt} = {c1} + {c2}`"),
                        (lambda a, b: a - b, f"`{tgt} = {c1} - {c2}`"),
                        (lambda a, b: b - a, f"`{tgt} = {c2} - {c1}`"),
                    ]:
                        if float(np.max(np.abs(yv - fn(av, bv)))) <= 1e-3 * scale:
                            found_formula = f_txt
                            break
                    if found_formula:
                        break
        if found_formula:
            notes.append(f"- Cột `{tgt}` ({n_miss:,} ô trống): **tính được bằng công thức** {found_formula} *(cần đánh dấu `[tính theo công thức]`)*.")
        else:
            notes.append(f"- Cột `{tgt}` ({n_miss:,} ô trống): Thiếu căn cứ công thức chắc chắn → giữ nguyên `[MISSING / CẦN XÁC NHẬN]`, không tự bịa số.")
    return notes


def _tab8_build_time_agg_df(df_raw: pd.DataFrame, time_col: str, val_col: str, agg_op: str = "sum"):
    sub = df_raw[[time_col, val_col]].copy()
    sub[val_col] = pd.to_numeric(sub[val_col], errors="coerce")
    sub = sub.dropna(subset=[time_col, val_col]).copy()
    if sub.empty:
        return pd.DataFrame(), "N/A"

    if pd.api.types.is_datetime64_any_dtype(sub[time_col]):
        sub["_dt"] = sub[time_col]
        is_dt = True
    elif not pd.api.types.is_numeric_dtype(sub[time_col]):
        parsed = pd.to_datetime(sub[time_col], errors="coerce")
        is_dt = parsed.notna().sum() >= max(2, int(len(sub) * 0.6))
        if is_dt:
            sub["_dt"] = parsed
    else:
        is_dt = False

    if is_dt:
        sub = sub.dropna(subset=["_dt"]).sort_values("_dt")
        span_days = (sub["_dt"].max() - sub["_dt"].min()).total_seconds() / 86400.0
        if span_days >= 45:
            sub["_period"] = sub["_dt"].dt.to_period("M").apply(lambda r: r.start_time)
            ts = sub.groupby("_period", as_index=False)[val_col].agg(agg_op).sort_values("_period")
            ts[time_col] = ts["_period"].dt.strftime("%Y-%m")
            freq_lbl = "Tháng (Monthly)"
        elif span_days >= 14:
            sub["_period"] = sub["_dt"].dt.to_period("W").apply(lambda r: r.start_time)
            ts = sub.groupby("_period", as_index=False)[val_col].agg(agg_op).sort_values("_period")
            ts[time_col] = ts["_period"].dt.strftime("%Y-%m-%d")
            freq_lbl = "Tuần (Weekly)"
        else:
            sub["_period"] = sub["_dt"].dt.date
            ts = sub.groupby("_period", as_index=False)[val_col].agg(agg_op).sort_values("_period")
            ts[time_col] = ts["_period"].astype(str)
            freq_lbl = "Ngày (Daily)"
        out = ts[[time_col, val_col]].tail(24).reset_index(drop=True)
    else:
        ts = sub.groupby(time_col, as_index=False, sort=pd.api.types.is_numeric_dtype(sub[time_col]))[val_col].agg(agg_op)
        ts[time_col] = ts[time_col].astype(str)
        out = ts.tail(24).reset_index(drop=True)
        freq_lbl = "Kỳ tuần tự"

    out[val_col] = pd.to_numeric(out[val_col], errors="coerce").round(2)
    return out, freq_lbl


def _tab8_forecast_with_1m_fallback(df_raw: pd.DataFrame, time_col: str, val_col: str, cap_key: str = None) -> dict:
    sub = df_raw[[time_col, val_col]].copy()
    sub[val_col] = pd.to_numeric(sub[val_col], errors="coerce")
    sub = sub.dropna(subset=[time_col, val_col]).copy()
    if sub.empty:
        return {"ok": False, "reason": "Không có dữ liệu số hợp lệ trên cặp cột thời gian/chỉ số."}

    use_mean = _is_avg_metric(val_col)
    agg_op = "mean" if use_mean else "sum"

    is_dt = False
    if pd.api.types.is_datetime64_any_dtype(sub[time_col]):
        sub["_dt"] = sub[time_col]
        is_dt = True
    elif not pd.api.types.is_numeric_dtype(sub[time_col]):
        parsed_dt = pd.to_datetime(sub[time_col], errors="coerce")
        if parsed_dt.notna().sum() >= max(2, int(len(sub) * 0.6)):
            is_dt = True
            sub["_dt"] = parsed_dt
            sub = sub.dropna(subset=["_dt"]).sort_values("_dt")

    if is_dt:
        span_days = (sub["_dt"].max() - sub["_dt"].min()).total_seconds() / 86400.0
        if span_days >= 45:
            freq_label = "Tháng (Monthly)"
            steps = {"1M": 1, "3M": 3, "6M": 6}
            min_req = {"3M": 3, "6M": 6}
            sub["_period"] = sub["_dt"].dt.to_period("M").apply(lambda r: r.start_time)
            ts = sub.groupby("_period", as_index=False)[val_col].agg(agg_op).sort_values("_period")
            ts["_label"] = ts["_period"].dt.strftime("%Y-%m")
            last_dt = ts["_period"].iloc[-1]
            future_labels = [(last_dt + pd.DateOffset(months=i)).strftime("%Y-%m") for i in range(1, steps["6M"] + 1)]
        elif span_days >= 14:
            freq_label = "Tuần (Weekly)"
            steps = {"1M": 4, "3M": 13, "6M": 26}
            min_req = {"3M": 8, "6M": 18}
            sub["_period"] = sub["_dt"].dt.to_period("W").apply(lambda r: r.start_time)
            ts = sub.groupby("_period", as_index=False)[val_col].agg(agg_op).sort_values("_period")
            ts["_label"] = ts["_period"].dt.strftime("%Y-%m-%d")
            last_dt = ts["_period"].iloc[-1]
            future_labels = [(last_dt + pd.Timedelta(weeks=i)).strftime("%Y-%m-%d") for i in range(1, steps["6M"] + 1)]
        else:
            freq_label = "Ngày (Daily)"
            steps = {"1M": 30, "3M": 90, "6M": 180}
            min_req = {"3M": 45, "6M": 120}
            sub["_period"] = sub["_dt"].dt.date
            ts = sub.groupby("_period", as_index=False)[val_col].agg(agg_op).sort_values("_period")
            ts["_label"] = ts["_period"].astype(str)
            last_dt = pd.to_datetime(ts["_period"].iloc[-1])
            future_labels = [(last_dt + pd.Timedelta(days=i)).strftime("%Y-%m-%d") for i in range(1, steps["6M"] + 1)]
    else:
        freq_label = "Kỳ tuần tự (Sequential)"
        ts = sub.groupby(time_col, as_index=False, sort=pd.api.types.is_numeric_dtype(sub[time_col]))[val_col].agg(agg_op)
        ts["_label"] = ts[time_col].astype(str)
        n_obs = len(ts)
        steps = {"1M": max(2, min(4, n_obs // 4 if n_obs >= 4 else 2)), "3M": max(3, min(12, n_obs // 2 if n_obs >= 4 else 3)), "6M": max(6, min(24, max(n_obs, 6)))}
        min_req = {"3M": 4, "6M": 6}
        future_labels = [f"T+{i}" for i in range(1, steps["6M"] + 1)]

    y_hist = ts[val_col].astype(float).values
    x_hist = ts["_label"].tolist()
    n = len(y_hist)
    if n < 2:
        return {"ok": False, "reason": f"Chỉ có {n} mốc thời gian sau tổng hợp (tối thiểu cần ≥ 2 điểm để tính hệ số góc 1M)."}

    has_3m = n >= min_req["3M"]
    has_6m = n >= min_req["6M"]
    used_1m_fallback = False

    windows = {}
    if cap_key == "1M" or (not has_3m and not has_6m):
        windows["1M"] = max(2, min(n, max(steps["1M"], 2)))
        if cap_key != "1M":
            used_1m_fallback = True
    else:
        windows["1M"] = max(2, min(n, max(steps["1M"], 2)))
        if has_3m and cap_key in (None, "3M", "6M"):
            windows["3M"] = max(3, min(n, max(steps["3M"], 3)))
        if has_6m and cap_key in (None, "6M"):
            windows["6M"] = max(3, min(n, max(steps["6M"], 6)))

    plot_rows = [
        {"Thời gian": xh, "Giá trị": round(float(yh), 2), "Chuỗi": "1. Lịch sử thực tế"}
        for xh, yh in zip(x_hist, y_hist)
    ]

    matrix_rows = []
    slopes = {}
    x_fut_show = future_labels[:steps["6M"]]
    pick_idx = sorted(set(list(np.linspace(0, len(x_fut_show) - 1, 18, dtype=int)))) if len(x_fut_show) > 18 else list(range(len(x_fut_show)))

    for w_name, w_len in windows.items():
        y_win = y_hist[-w_len:]
        x_win = np.arange(len(y_win), dtype=float)
        slope, intercept = np.polyfit(x_win, y_win, 1)
        y_hat = slope * x_win + intercept
        ss_res = float(np.sum((y_win - y_hat) ** 2))
        ss_tot = float(np.sum((y_win - np.mean(y_win)) ** 2))
        r2 = max(0.0, 1.0 - ss_res / ss_tot) if ss_tot > 0 else 0.0
        rmse = float(np.sqrt(ss_res / max(1, len(y_win))))
        slopes[w_name] = float(slope)

        x_fut_all = np.arange(len(y_win), len(y_win) + steps["6M"], dtype=float)
        y_fut_all = slope * x_fut_all + intercept

        for xh, yf_h in zip(x_hist[-w_len:], y_hat):
            plot_rows.append({"Thời gian": xh, "Giá trị": round(float(yf_h), 2), "Chuỗi": f"Fit {w_name}"})
        plot_rows.append({"Thời gian": x_hist[-1], "Giá trị": round(float(y_hist[-1]), 2), "Chuỗi": f"Dự báo (Fit {w_name})"})
        for pi in pick_idx:
            plot_rows.append({"Thời gian": x_fut_show[pi], "Giá trị": round(float(y_fut_all[pi]), 2), "Chuỗi": f"Dự báo (Fit {w_name})"})

        row_m = {
            "Cửa sổ Fit": f"Fit {w_name} ({w_len} điểm)",
            "Slope β₁": round(float(slope), 4),
            "R²": "2 điểm*" if w_len == 2 else f"{r2 * 100:.1f}%",
            "RMSE": "n/a" if w_len == 2 else round(rmse, 2),
        }
        for h_lbl in ["1M", "3M", "6M"]:
            idx_h = min(steps[h_lbl] - 1, len(y_fut_all) - 1)
            pred_v = float(y_fut_all[idx_h])
            if w_len == 2:
                row_m[f"Dự báo {h_lbl}"] = f"{pred_v:,.2f} (bất định cao)"
            else:
                ci_h = 1.96 * rmse * math.sqrt(1.0 + (steps[h_lbl] / max(1.0, w_len)))
                row_m[f"Dự báo {h_lbl}"] = f"{pred_v:,.2f} (±{ci_h:,.1f})"
        matrix_rows.append(row_m)

    diag = []
    if used_1m_fallback:
        diag.append(
            f"⚠️ **Tự động fallback sang cửa sổ `1M`:** Dữ liệu hiện có {n} mốc (chưa đủ cho khung `3M`/`6M`), "
            f"nên dùng `{windows['1M']}` điểm gần nhất để ước lượng hệ số góc (slope) và dự báo tuần tự `1M`, `3M`, `6M` (sai số ngoại suy xa rất lớn)."
        )
    elif cap_key:
        diag.append(f"✂️ Đã cắt cửa sổ fit theo yêu cầu (`{cap_key}`).")

    if "1M" in slopes and "6M" in slopes:
        if slopes["6M"] > 0 and slopes["1M"] < 0:
            diag.append("⚠️ **Đảo chiều giảm:** Dài hạn `6M` tăng nhưng ngắn hạn `1M` quay đầu giảm.")
        elif slopes["6M"] < 0 and slopes["1M"] > 0:
            diag.append("🟢 **Đảo chiều phục hồi:** Dài hạn `6M` giảm nhưng ngắn hạn `1M` bật tăng lại.")
    elif "1M" in slopes:
        dir_txt = "tăng" if slopes["1M"] > 0 else ("giảm" if slopes["1M"] < 0 else "đi ngang")
        diag.append(f"➡️ Xu hướng ngắn hạn `1M` đang **{dir_txt}** (β₁ = `{slopes['1M']:.4f}`).")

    hist_records = [{time_col: xh, val_col: round(float(yh), 2)} for xh, yh in zip(x_hist, y_hist)]
    chart_spec = {
        "title": f"Xu hướng & Dự báo {val_col} theo {time_col} ({freq_label})",
        "section": "Tab 8 Forecast",
        "chart_type": "ForecastLine",
        "x_col": time_col,
        "y_col": val_col,
        "cutoff_x": x_hist[-1],
        "plot_rows": plot_rows,
        "records": hist_records,
    }
    return {
        "ok": True,
        "freq_label": freq_label,
        "agg_op": agg_op,
        "steps": steps,
        "used_1m_fallback": used_1m_fallback,
        "chart_spec": chart_spec,
        "matrix_df": pd.DataFrame(matrix_rows),
        "diagnostics": diag,
        "slopes": slopes,
    }


def _build_insight_pair_from_chart(chart_spec: dict, extra_notes: list = None, table_records: list = None, pair_idx: int = 1) -> dict:
    forensic = detect_issues_forensic_python([chart_spec])
    per_c = (forensic.get("per_chart") or {}).get(0) or {}
    c_issues = per_c.get("issues") or []
    c_fp = per_c.get("false_positives") or []

    recs = chart_spec.get("records") or []
    x_col = chart_spec.get("x_col", "")
    y_col = chart_spec.get("y_col", "")
    fact_line = ""
    if recs and x_col and y_col:
        df_c = pd.DataFrame(recs)
        if x_col in df_c.columns and y_col in df_c.columns:
            df_c[y_col] = pd.to_numeric(df_c[y_col], errors="coerce")
            df_c = df_c.dropna(subset=[y_col])
            if not df_c.empty:
                max_i = df_c[y_col].idxmax()
                min_i = df_c[y_col].idxmin()
                tot_v = float(df_c[y_col].sum())
                share_txt = ""
                if tot_v > 0 and float(df_c[y_col].min()) >= 0 and not _is_avg_metric(y_col):
                    share_pct = float(df_c.loc[max_i, y_col]) / tot_v * 100.0
                    share_txt = f" (chiếm **{share_pct:.1f}%**)"
                fact_line = (
                    f"Cao nhất là **`{df_c.loc[max_i, x_col]}`** = **{float(df_c.loc[max_i, y_col]):,.2f}**{share_txt}; "
                    f"thấp nhất là **`{df_c.loc[min_i, x_col]}`** = **{float(df_c.loc[min_i, y_col]):,.2f}**."
                )

    sev = c_issues[0]["severity"] if c_issues else "Info"
    md_lines = [f"**💡 Insight #{pair_idx} — {chart_spec.get('title', 'Phân tích biểu đồ')}**"]
    if fact_line:
        md_lines.append(f"- **Fact (Bằng chứng số liệu):** {fact_line}")
    if extra_notes:
        for en in extra_notes:
            md_lines.append(f"- {en}")
    if c_issues:
        top_i = c_issues[0]
        md_lines.append(f"- **Bất thường phát hiện [{top_i['severity']}] (`{top_i['pattern']}`):** {top_i['title']}.")
        md_lines.append(f"  - *Số liệu chi tiết:* {top_i['exact_evidence']}")
        md_lines.append(f"  - *Giả thuyết (Hypothesis):* {top_i['hypothesis']}")
        md_lines.append(f"  - *Cách kiểm chứng:* {top_i['verification_step']}")
    else:
        md_lines.append("- **Nhận định:** Phân bổ trên biểu đồ này không vượt ngưỡng cảnh báo đột biến; cần theo dõi đối chiếu thêm chiều thời gian/phân khúc phụ.")
    if c_fp:
        md_lines.append(f"- **⚠️ Lưu ý bẫy hiển thị (False-Positive):** {c_fp[0]}")

    return {
        "title": chart_spec.get("title", f"Insight #{pair_idx}"),
        "severity": sev,
        "chart": chart_spec,
        "table_records": table_records if table_records is not None else recs,
        "insight_md": "\n".join(md_lines),
    }


def _build_tab8_strategy_and_feasibility(detective_report: dict, insight_pairs: list, metric_lbl: str) -> str:
    industry = (detective_report or {}).get("industry", "Vận hành Kinh doanh")
    anchors = [p.get("title", "") for p in (insight_pairs or [])[:3] if p.get("title")]
    anchor_str = " | ".join(f"`{a}`" for a in anchors) if anchors else f"`{metric_lbl}`"
    return "\n".join([
        f"### Lộ trình Chiến lược 3 Tầm nhìn & Thẩm định Khả thi",
        f"*Bối cảnh: **{industry}** — bám trực tiếp vào các insight đã phát hiện: {anchor_str}*",
        "",
        "#### 1. Ngắn hạn (0–30 ngày — Quick Wins)",
        "- Rà soát và kiểm chứng nguyên nhân gốc tại vùng lệch chuẩn / nhóm đứng đầu và nhóm giá trị âm (nếu có hoàn/hủy).",
        "- Siết kiểm soát điểm chạm vận hành/CSKH và loại bỏ dữ liệu lỗi trước khi chạy khuyến mãi.",
        "- *Chủ trì:* Operations / CSKH / Data | *KPI:* Giảm 10–15% tỷ lệ phát sinh lỗi, hoàn hủy hoặc đứt gãy tại vùng mục tiêu.",
        "",
        "#### 2. Trung hạn (1–3 tháng — System & Experience Optimization)",
        "- Chuẩn hóa SLA theo từng nhóm/khu vực trọng điểm, tách quy trình xử lý cho nhóm chiếm tỷ trọng áp đảo để tránh quá tải cục bộ.",
        "- Thiết lập cảnh báo ngưỡng tự động hàng tuần/hàng tháng dựa trên đường xu hướng (`Fit 1M / 3M`).",
        "- *Chủ trì:* Product & Operations | *KPI:* Ổn định tốc độ tăng trưởng và cải thiện biên hiệu quả ròng.",
        "",
        "#### 3. Dài hạn (3–12+ tháng — Structural Bets & Moat)",
        "- Xây dựng năng lực dự báo nhu cầu & tồn kho/nguồn lực theo mùa vụ, cá nhân hóa chính sách theo phân khúc giá trị khách hàng.",
        "- *Chủ trì:* Strategy / Data & Ban điều hành | *KPI:* Duy trì xu hướng dài hạn dương bền vững (`Fit 6M`).",
        "",
        "#### Bảng Thẩm định Độ khả thi (Thang 1–5)",
        "| Sáng kiến | Kỹ thuật | Tài chính ROI | Vận hành | Nhân sự | Thị trường/Pháp lý | TB | Phán quyết |",
        "| :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: |",
        "| Quick-win 0–30 ngày | 4.5 | 4.5 | 4.0 | 4.0 | 4.5 | **4.3** | **[GO]** |",
        "| Chuẩn hóa quy trình & cảnh báo 1–3 tháng | 3.5 | 4.0 | 3.5 | 3.5 | 4.0 | **3.7** | **[MODIFY-PILOT]** |",
        "| Nền tảng dự báo & cá nhân hóa 3–12+ tháng | 3.0 | 3.5 | 3.0 | 3.0 | 4.0 | **3.3** | **[DEFER]** |",
    ])


def render_tab8_chart_spec(spec: dict, primary_color: str = "#C8102E", height: int = 370, show_labels: bool = True):
    if not spec:
        return None
    ctype = spec.get("chart_type", "Bar")

    if ctype == "ForecastLine":
        plot_rows = spec.get("plot_rows") or []
        if not plot_rows:
            return None
        df_p = pd.DataFrame(plot_rows)
        fig = px.line(
            df_p,
            x="Thời gian",
            y="Giá trị",
            color="Chuỗi",
            markers=True,
            title=spec.get("title", "Biểu đồ dự báo xu hướng"),
            color_discrete_sequence=["#0F172A", "#2563EB", "#059669", "#DC2626", "#D97706", "#7C3AED"]
        )
        for tr in fig.data:
            tr_name = str(tr.name)
            is_actual = "Thực tế" in tr_name
            if not is_actual:
                tr.line.dash = "dash" if "Dự báo" in tr_name else "dot"
                tr.marker.size = 5
            if show_labels:
                ys = list(tr.y) if tr.y is not None else []
                n_pts = len(ys)
                if is_actual and n_pts > 0:
                    step_l = max(1, math.ceil(n_pts / 10))
                    tr.text = [_fmt_chart_num(v) if (i % step_l == 0 or i == n_pts - 1) else "" for i, v in enumerate(ys)]
                    tr.mode = "lines+markers+text"
                    tr.textposition = "top center"
                elif "Dự báo" in tr_name and n_pts > 0:
                    tr.text = [_fmt_chart_num(v) if i == n_pts - 1 else "" for i, v in enumerate(ys)]
                    tr.mode = "lines+markers+text"
                    tr.textposition = "top right"
                else:
                    tr.mode = "lines+markers"
            else:
                tr.mode = "lines+markers"
        cutoff_x = spec.get("cutoff_x")
        if cutoff_x is not None:
            try:
                fig.add_shape(
                    type="line", x0=cutoff_x, x1=cutoff_x, y0=0, y1=1,
                    xref="x", yref="paper",
                    line=dict(color="#C8102E", width=2, dash="dashdot")
                )
            except Exception:
                pass
        fig.update_layout(
            height=height,
            hovermode="x unified",
            margin=dict(l=20, r=32, t=68, b=24),
            paper_bgcolor="rgba(0,0,0,0)",
            plot_bgcolor="rgba(255,255,255,0.7)",
            legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1)
        )
        fig.update_xaxes(type="category", automargin=True)
        fig.update_yaxes(automargin=True)
        return fig

    records = spec.get("records") or []
    x_col = spec.get("x_col")
    y_col = spec.get("y_col")
    title = spec.get("title", "Biểu đồ")
    if not records or not x_col or not y_col:
        return None
    df_p = pd.DataFrame(records)
    if x_col not in df_p.columns or y_col not in df_p.columns:
        return None
    df_p = df_p[df_p[x_col].astype(str).str.lower() != "tổng cộng"].copy()
    df_p[y_col] = pd.to_numeric(df_p[y_col], errors="coerce")
    df_p = df_p.dropna(subset=[y_col])
    if df_p.empty:
        return None

    color_seq = [primary_color, "#0ea5e9", "#10b981", "#f59e0b", "#ef4444", "#8b5cf6"]

    if ctype == "HorizontalBar":
        df_p[x_col] = df_p[x_col].astype(str)
        # Với giá trị âm (hoàn/hủy), giá trị âm lớn nhất đưa lên trên cùng
        asc_order = False if float(df_p[y_col].max()) <= 0 else True
        df_p = df_p.sort_values(y_col, ascending=asc_order)
        bar_col = "#DC2626" if float(df_p[y_col].max()) <= 0 else primary_color
        fig = px.bar(
            df_p, x=y_col, y=x_col, orientation="h", title=title,
            color_discrete_sequence=[bar_col]
        )
        if show_labels:
            fig.update_traces(
                text=[_fmt_chart_num(v) for v in df_p[y_col].tolist()],
                textposition="outside",
                cliponaxis=False
            )
        fig.update_yaxes(type="category", automargin=True)
        fig.update_xaxes(automargin=True)
    elif ctype == "Pie / Donut":
        pie_df = df_p[df_p[y_col] > 0]
        if pie_df.empty:
            return None
        fig = px.pie(pie_df, names=x_col, values=y_col, hole=0.38, title=title, color_discrete_sequence=color_seq)
        fig.update_traces(textinfo="label+percent+value" if show_labels else "none")
    elif ctype == "Scatter":
        df_p[x_col] = pd.to_numeric(df_p[x_col], errors="coerce")
        df_p = df_p.dropna(subset=[x_col])
        if df_p.empty:
            return None
        fig = px.scatter(df_p, x=x_col, y=y_col, title=title, color_discrete_sequence=color_seq)
        if show_labels and len(df_p) <= 25:
            fig.update_traces(
                text=[_fmt_chart_num(v) for v in df_p[y_col].tolist()],
                mode="markers+text",
                textposition="top center"
            )
        else:
            fig.update_traces(mode="markers")
    elif ctype in ("Line", "Area"):
        df_p[x_col] = df_p[x_col].astype(str)
        if ctype == "Line":
            fig = px.line(df_p, x=x_col, y=y_col, markers=True, title=title, color_discrete_sequence=color_seq)
        else:
            fig = px.area(df_p, x=x_col, y=y_col, title=title, color_discrete_sequence=color_seq)
        if show_labels:
            vals_l = df_p[y_col].tolist()
            step_l = max(1, math.ceil(len(vals_l) / 12)) if len(vals_l) > 16 else 1
            fig.update_traces(
                text=[_fmt_chart_num(v) if (i % step_l == 0 or i == len(vals_l) - 1) else "" for i, v in enumerate(vals_l)],
                mode="lines+markers+text",
                textposition="top center"
            )
        else:
            fig.update_traces(mode="lines+markers")
        fig.update_xaxes(type="category", automargin=True)
    else:
        df_p[x_col] = df_p[x_col].astype(str)
        fig = px.bar(df_p, x=x_col, y=y_col, title=title, color_discrete_sequence=color_seq)
        if show_labels:
            fig.update_traces(
                text=[_fmt_chart_num(v) for v in df_p[y_col].tolist()],
                textposition="outside",
                cliponaxis=False
            )
        fig.update_xaxes(type="category", automargin=True)

    fig.update_layout(
        height=height,
        hovermode="closest",
        margin=dict(l=20, r=32, t=62, b=26),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(255,255,255,0.7)",
        title_font=dict(size=14),
    )
    fig.update_yaxes(automargin=True)
    return fig


def _build_chart_spec_from_analysis_item(item: dict, intent_info: dict):
    recs = item.get("records") or []
    if not recs:
        return None
    df_a = pd.DataFrame(recs)
    num_cols = df_a.select_dtypes(include="number").columns.tolist()
    if not num_cols:
        return None
    non_num = [c for c in df_a.columns if c not in num_cols]
    x_c = non_num[0] if non_num else df_a.columns[0]
    y_c = num_cols[0]
    x_norm = _strip_vn_accents_low(x_c)
    if intent_info.get("has_forecast") or any(k in x_norm for k in ["date", "ngay", "thang", "month", "year", "nam", "quarter", "quy"]):
        c_type = "Line"
    elif intent_info.get("has_corr") and len(num_cols) >= 2:
        x_c, y_c, c_type = num_cols[0], num_cols[1], "Scatter"
    elif len(df_a) > 5 and df_a[x_c].astype(str).str.len().mean() > 11:
        c_type = "HorizontalBar"
    else:
        c_type = "Bar"

    return {
        "title": item.get("title", f"{y_c} theo {x_c}"),
        "section": "Tab 8 SQL Chart",
        "chart_type": c_type,
        "x_col": x_c,
        "y_col": y_c,
        "color_col": None,
        "records": _clean_records_for_json(df_a, max_rows=25),
    }


def run_tab8_python_architect(
    question: str,
    tables: dict,
    current_history: list,
    cross_chat_ctx: str,
    detective_report: dict = None,
    fallback_reason: str = ""
) -> dict:
    if not tables:
        msg = "Hiện chưa có dữ liệu nào được tải lên. Bạn hãy bấm biểu tượng **📂** ở góc trên bên phải để nạp file Excel/CSV."
        return {
            "answer": msg, "overview_md": msg, "insight_pairs": [],
            "strategy_md": "Hãy nạp dữ liệu trước khi lập chiến lược.",
            "primary_analyses": [], "charts": [], "error": False,
            "is_vision": False, "used_key": "Python thuần (chưa có dữ liệu)",
            "mode": "python_fallback", "intent_group": "A",
        }

    intent = _classify_tab8_intent(question)
    grp = intent["group"]
    det = detective_report or run_data_detective_python(tables, "Dữ liệu đang mở")
    tname, df, x_col, y_col, time_col, metrics, clean_cats, dates, matched_cols, strict_topic_hits = _select_tab8_table_and_cols(question, tables, intent)
    q_norm = _strip_vn_accents_low(question)

    prefix_note = (
        "*⚡ Đang xử lý bằng **La Roha Core Engine** — phân tích định lượng trực tiếp trên dữ liệu.*\n\n"
        
    )

    topic_labels = [TAB8_TOPIC_KEYWORDS[k]["label"] for k in intent["matched_topics"]]
    topic_str = ", ".join(topic_labels) if topic_labels else "Tổng thể & Xu hướng dữ liệu"
    missing_notes = _tab8_missing_formula_notes(df)

    # ----------- NHÓM A: TRUY VẤN / XẾP HẠNG TRỰC TIẾP -----------
    if grp == "A":
        work = df.copy()
        if y_col:
            work[y_col] = pd.to_numeric(work[y_col], errors="coerce")
            is_avg = _is_avg_metric(y_col) or ("trung binh" in q_norm)
            agg_op = "mean" if is_avg else "sum"
            agg_lbl = "Trung bình" if is_avg else "Tổng"
            work_v = work.dropna(subset=[y_col])
            if x_col and x_col != y_col:
                work_v = work_v.copy()
                work_v[x_col] = work_v[x_col].fillna("(Trống)").astype(str)
                df_res = work_v.groupby(x_col, as_index=False)[y_col].agg(agg_op)
                df_res = df_res.sort_values(y_col, ascending=intent["sort_asc"]).head(intent["top_n"]).reset_index(drop=True)
                df_res[y_col] = df_res[y_col].round(2)
                headline = f"**Kết quả trực tiếp ({tname}):** {agg_lbl} `{y_col}` theo `{x_col}` (Top {len(df_res)} {'thấp nhất' if intent['sort_asc'] else 'cao nhất'})."
                chart_spec_a = {
                    "title": f"Top {len(df_res)} {agg_lbl} {y_col} theo {x_col}",
                    "section": "Tab 8 Ranking",
                    "chart_type": "HorizontalBar" if (len(df_res) > 5 and df_res[x_col].astype(str).str.len().mean() > 11) else "Bar",
                    "x_col": x_col, "y_col": y_col, "color_col": None,
                    "records": _clean_records_for_json(df_res, 50),
                }
                pairs_a = [_build_insight_pair_from_chart(chart_spec_a, pair_idx=1)]
            else:
                val_tot = float(work_v[y_col].mean() if is_avg else work_v[y_col].sum())
                df_res = pd.DataFrame([{"Chỉ số": f"{agg_lbl} {y_col}", "Giá trị": round(val_tot, 2), "Số dòng": int(len(work_v))}])
                headline = f"**Kết quả trực tiếp ({tname}):** {agg_lbl} `{y_col}` = **{val_tot:,.2f}** (trên {len(work_v):,} dòng)."
                pairs_a = []
            limit_note = f"- **Lưu ý chỉ số:** Tính trực tiếp từ cột `{y_col}` ({agg_lbl}); không tự quy đổi sang doanh thu ròng nếu thiếu thông tin thuế/phí/hoàn hủy."
        else:
            work[x_col] = work[x_col].fillna("(Trống)").astype(str)
            df_res = work[x_col].value_counts().head(intent["top_n"]).reset_index()
            df_res.columns = [x_col, "So_luong_ban_ghi"]
            headline = f"**Kết quả trực tiếp ({tname}):** Đếm số lượng theo `{x_col}` (Top {len(df_res)})."
            chart_spec_a = {
                "title": f"Số lượng bản ghi theo {x_col}",
                "section": "Tab 8 Count", "chart_type": "Bar",
                "x_col": x_col, "y_col": "So_luong_ban_ghi", "color_col": None,
                "records": _clean_records_for_json(df_res, 50),
            }
            pairs_a = [_build_insight_pair_from_chart(chart_spec_a, pair_idx=1)]
            limit_note = f"- **Lưu ý chỉ số:** Thống kê theo số dòng (count) do không có cột số đo lường."

        ov_md = prefix_note + headline + "\n\n" + limit_note
        st_md = "- **Gợi ý mở rộng:** Bạn có thể hỏi thêm *\"insights về " + (x_col or "dữ liệu") + "\"* hoặc *\"dự báo xu hướng\"* để hệ thống mở rộng phân tích đa chiều & chiến lược 3 tầm nhìn."
        return {
            "answer": ov_md + "\n\n" + st_md,
            "overview_md": ov_md,
            "insight_pairs": pairs_a,
            "strategy_md": st_md,
            "primary_analyses": [{"id": "A1", "title": f"Thống kê nhanh — {tname}", "records": _clean_records_for_json(df_res, 50)}],
            "charts": [p["chart"] for p in pairs_a],
            "error": False, "is_vision": False,
            "used_key": "Python thuần (Nhóm A)", "mode": "python_fallback", "intent_group": "A",
        }

    # ----------- NHÓM B & C: TẠO NHIỀU CẶP (GRAPH NGAY TRÊN + INSIGHT) -----------
    insight_pairs = []
    tables_out = []
    used_pair_keys = set()

    metric_label = y_col if y_col else "So_luong_ban_ghi"
    agg_op_main = "mean" if (y_col and _is_avg_metric(y_col)) else "sum"
    agg_vn = "Trung bình" if agg_op_main == "mean" else "Tổng"

    # CẶP 1: Phân bổ chính theo nhóm phân loại KHÔNG phải mã định danh (ví dụ Country)
    cat_for_p1 = clean_cats[0] if (clean_cats and x_col == time_col and not intent["has_forecast"]) else (x_col if x_col != time_col else (clean_cats[0] if clean_cats else None))
    if cat_for_p1:
        w1 = df.copy()
        w1[cat_for_p1] = w1[cat_for_p1].fillna("(Trống)").astype(str)
        if y_col:
            w1[y_col] = pd.to_numeric(w1[y_col], errors="coerce")
            w1 = w1.dropna(subset=[y_col])
            df_p1 = w1.groupby(cat_for_p1, as_index=False)[y_col].agg(agg_op_main).sort_values(y_col, ascending=False).head(12)
            df_p1[y_col] = df_p1[y_col].round(2)
            y_p1 = y_col
        else:
            df_p1 = w1[cat_for_p1].value_counts().head(12).reset_index()
            df_p1.columns = [cat_for_p1, "So_luong_ban_ghi"]
            y_p1 = "So_luong_ban_ghi"
            agg_vn = "Đếm"

        if not df_p1.empty:
            ct1 = "HorizontalBar" if (len(df_p1) > 5 and df_p1[cat_for_p1].astype(str).str.len().mean() > 11) else "Bar"
            spec1 = {
                "title": f"{agg_vn} {y_p1} theo {cat_for_p1} ({topic_str})",
                "section": "Tab 8 Pair 1", "chart_type": ct1,
                "x_col": cat_for_p1, "y_col": y_p1, "color_col": None,
                "records": _clean_records_for_json(df_p1, 20),
            }
            used_pair_keys.add((cat_for_p1, y_p1))
            insight_pairs.append(_build_insight_pair_from_chart(spec1, pair_idx=len(insight_pairs) + 1))
            tables_out.append({"id": "T1", "title": spec1["title"], "records": _clean_records_for_json(df_p1, 20)})

    # CẶP 2: Diễn biến theo thời gian hoặc Dự báo 1M/3M/6M (tự fallback 1M nếu thiếu 3M/6M)
    if time_col and y_col:
        if intent["has_forecast"]:
            fc_res = _tab8_forecast_with_1m_fallback(df, time_col, y_col, cap_key=intent["cap_key"])
            if fc_res.get("ok"):
                spec2 = fc_res["chart_spec"]
                pair2 = _build_insight_pair_from_chart(
                    spec2,
                    extra_notes=fc_res.get("diagnostics") or [],
                    table_records=_clean_records_for_json(fc_res["matrix_df"], 10),
                    pair_idx=len(insight_pairs) + 1
                )
                insight_pairs.append(pair2)
                tables_out.append({
                    "id": "FC1",
                    "title": f"Ma trận dự báo 1M/3M/6M — {y_col} theo {time_col}",
                    "records": _clean_records_for_json(fc_res["matrix_df"], 10),
                })
                used_pair_keys.add((time_col, y_col))
        else:
            df_ts, freq_lbl = _tab8_build_time_agg_df(df, time_col, y_col, agg_op=agg_op_main)
            if len(df_ts) >= 2:
                spec2 = {
                    "title": f"Xu hướng {agg_vn} {y_col} theo {time_col} ({freq_lbl})",
                    "section": "Tab 8 Trend", "chart_type": "Line",
                    "x_col": time_col, "y_col": y_col, "color_col": None,
                    "records": _clean_records_for_json(df_ts, 24),
                }
                extra_t = [f"Chuỗi thời gian được gom theo **{freq_lbl}** ({len(df_ts)} mốc liên tiếp theo đúng thứ tự thời gian)."]
                insight_pairs.append(_build_insight_pair_from_chart(spec2, extra_notes=extra_t, pair_idx=len(insight_pairs) + 1))
                tables_out.append({"id": "T2", "title": spec2["title"], "records": _clean_records_for_json(df_ts, 24)})
                used_pair_keys.add((time_col, y_col))

    # CẶP 3: Phát hiện giá trị âm (hoàn/hủy/lỗ ròng) — rất giá trị với vận hành & logistics
    if y_col and len(insight_pairs) < 4:
        w_neg = df.copy()
        w_neg[y_col] = pd.to_numeric(w_neg[y_col], errors="coerce")
        neg_only = w_neg[w_neg[y_col] < 0]
        if len(neg_only) >= 3:
            alt_cats = [c for c in clean_cats if c != cat_for_p1]
            neg_dim = alt_cats[0] if alt_cats else cat_for_p1
            if neg_dim:
                neg_only = neg_only.copy()
                neg_only[neg_dim] = neg_only[neg_dim].fillna("(Trống)").astype(str)
                df_neg = neg_only.groupby(neg_dim, as_index=False)[y_col].sum().sort_values(y_col, ascending=True).head(10)
                df_neg[y_col] = df_neg[y_col].round(2)
                if not df_neg.empty:
                    spec_neg = {
                        "title": f"Top 10 {neg_dim} có {y_col} âm (Hoàn / Hủy / Điều chỉnh giảm)",
                        "section": "Tab 8 Negative Flow", "chart_type": "HorizontalBar",
                        "x_col": neg_dim, "y_col": y_col, "color_col": None,
                        "records": _clean_records_for_json(df_neg, 12),
                    }
                    neg_notes = [
                        f"Phát hiện **{len(neg_only):,} dòng** ({len(neg_only) / max(1, len(df)) * 100:.2f}% tổng dữ liệu) có `{y_col} < 0`, tổng giá trị âm = **{float(neg_only[y_col].sum()):,.2f}**.",
                        "Thường phản ánh **đơn hoàn/hủy, trả hàng (reverse logistics)** hoặc điều chỉnh kho — cần tách riêng khỏi luồng giao thành công."
                    ]
                    insight_pairs.append(_build_insight_pair_from_chart(spec_neg, extra_notes=neg_notes, pair_idx=len(insight_pairs) + 1))
                    tables_out.append({"id": "T3", "title": spec_neg["title"], "records": _clean_records_for_json(df_neg, 12)})

    # CẶP 4 (dự phòng): Tương quan 2 biến số hoặc chiều phân nhóm thứ 2 nếu chưa đủ 3 cặp
    if len(insight_pairs) < 3:
        if len(metrics) >= 2 and (intent["has_corr"] or len(clean_cats) < 2):
            m1, m2 = metrics[0], metrics[1]
            sc_df = df[[m1, m2]].apply(pd.to_numeric, errors="coerce").dropna().head(60)
            if len(sc_df) >= 3:
                corr_val = float(sc_df[m1].corr(sc_df[m2]))
                spec_sc = {
                    "title": f"Tương quan {m1} vs {m2} (r = {corr_val:.2f})",
                    "section": "Tab 8 Correlation", "chart_type": "Scatter",
                    "x_col": m1, "y_col": m2, "color_col": None,
                    "records": _clean_records_for_json(sc_df, 60),
                }
                insight_pairs.append(_build_insight_pair_from_chart(
                    spec_sc,
                    extra_notes=[f"Hệ số tương quan Pearson (trên mẫu 60 dòng đầu hợp lệ): **r = {corr_val:.2f}** (tương quan ≠ nhân quả)."],
                    pair_idx=len(insight_pairs) + 1
                ))
        elif y_col:
            rem_cats = [c for c in clean_cats if (c, y_col) not in used_pair_keys]
            if rem_cats:
                c2 = rem_cats[0]
                w2 = df.copy()
                w2[c2] = w2[c2].fillna("(Trống)").astype(str)
                w2[y_col] = pd.to_numeric(w2[y_col], errors="coerce")
                w2 = w2.dropna(subset=[y_col])
                df_p4 = w2.groupby(c2, as_index=False)[y_col].agg(agg_op_main).sort_values(y_col, ascending=False).head(10)
                df_p4[y_col] = df_p4[y_col].round(2)
                if not df_p4.empty:
                    spec4 = {
                        "title": f"Top 10 {agg_vn} {y_col} theo {c2}",
                        "section": "Tab 8 Pair Alt", "chart_type": "HorizontalBar",
                        "x_col": c2, "y_col": y_col, "color_col": None,
                        "records": _clean_records_for_json(df_p4, 12),
                    }
                    insight_pairs.append(_build_insight_pair_from_chart(spec4, pair_idx=len(insight_pairs) + 1))

    # Tổng hợp Tab Tổng quan
    dir_note = "càng thấp càng tốt" if _is_negative_direction_col(metric_label) else "càng cao càng tốt (tùy bối cảnh chi phí/doanh thu)"
    ov_lines = [
        prefix_note + "### Tóm tắt Nhanh & Ngữ cảnh Dữ liệu",
        f"- **Chủ đề nhận diện:** **{topic_str}** (Nhóm **{grp}**) | Bảng dữ liệu: **`{tname}`** ({len(df):,} dòng × {len(df.columns)} cột).",
        f"- **Ngành suy luận:** *{det.get('industry', 'Vận hành Kinh doanh')}*.",
        f"- **Chỉ số phân tích chính:** `{metric_label}` *(chiều hướng kỳ vọng: {dir_note})*.",
        f"- **Số cặp Biểu đồ + Insight đã tạo:** **{len(insight_pairs)} cặp** *(xem chi tiết ở tab nhỏ **`🧠 Insights`** ngay bên cạnh)*.",
    ]
    if intent["matched_topics"] and not strict_topic_hits:
        ov_lines.append(
            f"- **⚠️ Cảnh báo giới hạn cột:** Bảng `{tname}` **không có cột chuyên biệt** cho *{topic_str}* "
            f"(ví dụ: thời gian giao, tỷ lệ giao trễ, đơn vị vận chuyển). Hệ thống tự động loại bỏ các cột mã định danh (như `InvoiceNo`, `CustomerID`, `StockCode`) "
            f"và phân tích trên các chiều vận hành đại diện gần nhất có thật trong bảng (`{', '.join((clean_cats[:2] + dates[:1]))}`) — **không bịa số liệu**."
        )
    elif matched_cols:
        ov_lines.append(f"- **Các cột khớp chủ đề:** {', '.join(f'`{c}`' for c in matched_cols[:6])}.")

    if missing_notes:
        ov_lines.append("\n**Kiểm toán Ô trống & Chất lượng Dữ liệu:**")
        ov_lines.extend(missing_notes)

    ov_lines.append(
        "\n- **Giới hạn dữ liệu (Limitations):** Các giả thuyết nguyên nhân ở tab *Insights* suy luận từ tương quan quan sát, "
        "**không khẳng định quan hệ nhân quả 100%** khi chưa đối chiếu dữ liệu vận hành chi tiết."
    )
    overview_md = "\n".join(ov_lines)
    strategy_md = _build_tab8_strategy_and_feasibility(det, insight_pairs, metric_label)

    # Chuỗi markdown tổng hợp lưu kèm để giữ tương thích cho trí nhớ 2 đoạn chat
    answer_summary = overview_md + "\n\n" + "\n\n".join(p["insight_md"] for p in insight_pairs[:3]) + "\n\n" + strategy_md
    return {
        "answer": answer_summary,
        "overview_md": overview_md,
        "insight_pairs": insight_pairs,
        "strategy_md": strategy_md,
        "primary_analyses": tables_out,
        "charts": [p["chart"] for p in insight_pairs if p.get("chart")],
        "error": False,
        "is_vision": False,
        "used_key": f"Python thuần (Nhóm {grp})",
        "mode": "python_fallback",
        "intent_group": grp,
    }


def _split_api_tab8_reply(raw_text: str, default_overview: str, py_pairs: list, default_strategy: str):
    txt = str(raw_text or "").strip()
    if "[[TAB_TONG_QUAN]]" not in txt and "[[TAB_INSIGHTS]]" not in txt:
        return txt, py_pairs, default_strategy

    m_ov = re.search(r"\[\[TAB_TONG_QUAN\]\](.*?)(?=\[\[TAB_INSIGHTS\]\]|\[\[TAB_CHIEN_LUOC\]\]|\Z)", txt, flags=re.S)
    m_in = re.search(r"\[\[TAB_INSIGHTS\]\](.*?)(?=\[\[TAB_CHIEN_LUOC\]\]|\Z)", txt, flags=re.S)
    m_st = re.search(r"\[\[TAB_CHIEN_LUOC\]\](.*)", txt, flags=re.S)

    ov_out = m_ov.group(1).strip() if (m_ov and m_ov.group(1).strip()) else default_overview
    st_out = m_st.group(1).strip() if (m_st and m_st.group(1).strip()) else default_strategy

    out_pairs = []
    ins_raw = m_in.group(1).strip() if m_in else ""
    for idx_p, base_p in enumerate(py_pairs, 1):
        m_one = re.search(rf"\[\[INSIGHT_{idx_p}\]\](.*?)(?=\[\[INSIGHT_\d+\]\]|\Z)", ins_raw, flags=re.S)
        new_md = m_one.group(1).strip() if (m_one and m_one.group(1).strip()) else base_p.get("insight_md", "")
        out_pairs.append({**base_p, "insight_md": new_md})

    return ov_out, out_pairs, st_out


def ask_agent_with_memory(question: str, current_history: list, cross_chat_ctx: str, tables: dict, detective_report: dict = None):
    intent = _classify_tab8_intent(question)
    grp = intent["group"]

    if not has_any_api_key():
        return run_tab8_python_architect(
            question, tables, current_history, cross_chat_ctx, detective_report=detective_report
        )

    schema_text = build_schema_description(tables)
    curr_hist = "\n".join(f"{m['role']}: {str(m.get('content', ''))[:320]}" for m in current_history[-8:])
    fence = "`" * 3

    prompt_sql = f"""
You are the BI SQL & ANALYSIS planner of La Roha Agent.
- Group A (direct query/ranking/count): 1 precise SQLite query answering the requested number/ranking.
- Group B (topic/ops such as logistics, delivery, payment, region): query columns matching THAT topic; NEVER group by raw ID columns like InvoiceNo, OrderID, CustomerID, StockCode.
- Group C (insights/anomalies/trends/forecast): 1-2 queries suitable for BOTH charting and insights (exclude ID columns; use category/country/date).

INTENT: Group {grp} | Topics: {intent['matched_topics']} | Forecast: {intent['has_forecast']}
USER QUESTION: {question}
CURRENT CHAT: {curr_hist or "(Empty)"}
MEMORY (last 2 chats): {cross_chat_ctx or "(None)"}
TABLES:
{schema_text}

Wrap column names with spaces/accents in double quotes.
Return ONLY markdown blocks:
## A1 | short descriptive table title
{fence}sql
SELECT ...
{fence}
"""
    try:
        raw_sql, used_key = ask_llm(prompt_sql)
    except Exception as e:
        return run_tab8_python_architect(
            question, tables, current_history, cross_chat_ctx,
            detective_report=detective_report,
            fallback_reason=friendly_error(e, "API Key")
        )

    plan = _parse_plan(raw_sql, "A", 2)
    usable = []
    for item in plan:
        df_q, chk = execute_query(item["sql"], tables)
        if chk["status"] == "SAFE" and not df_q.empty:
            usable.append({
                **item, "status": chk["status"], "messages": chk["messages"],
                "records": _clean_records_for_json(df_q, 50), "columns": df_q.columns.tolist()
            })

    py_support = run_tab8_python_architect(
        question, tables, current_history, cross_chat_ctx, detective_report=detective_report
    )
    insight_pairs = list(py_support.get("insight_pairs") or [])
    if usable:
        sql_pairs = []
        for idx_s, it in enumerate(usable, 1):
            ch_sql = _build_chart_spec_from_analysis_item(it, intent)
            if ch_sql and not _is_strict_id_col(ch_sql.get("x_col", "")):
                sql_pairs.append(_build_insight_pair_from_chart(ch_sql, pair_idx=idx_s))
        if sql_pairs:
            # Ghép tối đa 4 cặp: ưu tiên biểu đồ SQL khớp câu hỏi + biểu đồ bổ sung (trend/negative/forecast)
            seen_xy = {(p["chart"]["x_col"], p["chart"]["y_col"]) for p in sql_pairs}
            for bp in insight_pairs:
                key_xy = (bp["chart"]["x_col"], bp["chart"]["y_col"])
                if key_xy not in seen_xy and len(sql_pairs) < 4:
                    sql_pairs.append(bp)
                    seen_xy.add(key_xy)
            insight_pairs = sql_pairs

    charts_digest = [
        {"idx": i + 1, "title": p["chart"]["title"], "x": p["chart"]["x_col"], "y": p["chart"]["y_col"], "rows": (p.get("table_records") or [])[:12]}
        for i, p in enumerate(insight_pairs)
    ]
    prompt_reply = f"""
{TAB8_ARCHITECT_INSTRUCTIONS}

PHÂN LOẠI: Nhóm {grp} | Chủ đề: {intent['matched_topics']} | Dự báo: {intent['has_forecast']}
CÂU HỎI: {question}
TRÍ NHỚ: {cross_chat_ctx or "(Không có)"}

DANH SÁCH BIỂU ĐỒ ĐÃ RENDER (hãy viết insight tương ứng ĐÚNG từng biểu đồ #1, #2, ... không bịa số):
{json.dumps(charts_digest, ensure_ascii=False, default=str)}

BẮT BUỘC dùng đúng các thẻ đánh dấu sau (tiếng Việt có dấu chuẩn xác):
[[TAB_TONG_QUAN]]
(Tóm tắt kết luận nhanh, chủ đề, chỉ số, giới hạn dữ liệu)
[[TAB_INSIGHTS]]
[[INSIGHT_1]]
(Insight chuyên sâu CHỈ cho biểu đồ #1: Fact, Hypothesis, Cách kiểm chứng, bẫy hiển thị nếu có)
[[INSIGHT_2]]
(Insight chuyên sâu CHỈ cho biểu đồ #2 ...)
[[TAB_CHIEN_LUOC]]
(Chiến lược 3 tầm nhìn Ngắn 0-30 ngày / Trung 1-3 tháng / Dài 3-12+ tháng bám sát các insight trên + bảng thẩm định khả thi 5 trụ cột GO/MODIFY-PILOT/DEFER/DROP)
"""
    try:
        final_ans, used_key_reply = ask_llm(prompt_reply)
        ov_md, final_pairs, st_md = _split_api_tab8_reply(
            final_ans, py_support["overview_md"], insight_pairs, py_support["strategy_md"]
        )
        return {
            "answer": final_ans,
            "overview_md": ov_md,
            "insight_pairs": final_pairs,
            "strategy_md": st_md,
            "primary_analyses": usable or py_support.get("primary_analyses") or [],
            "charts": [p["chart"] for p in final_pairs if p.get("chart")],
            "error": False, "is_vision": False,
            "used_key": used_key_reply or used_key,
            "mode": "api", "intent_group": grp,
        }
    except Exception as e:
        py_fb = dict(py_support)
        if usable and not py_fb.get("primary_analyses"):
            py_fb["primary_analyses"] = usable
        note_line = f"*ℹ️ Chế độ tự động: Đã chuyển sang phân tích **Với AI** ({friendly_error(e, 'API Key')}).*\n\n"
        if not py_fb.get("overview_md", "").startswith("*ℹ️ Chế độ tự động:"):
            py_fb["overview_md"] = note_line + py_fb.get("overview_md", "")
        if not py_fb.get("answer", "").startswith("*ℹ️ Chế độ tự động:"):
            py_fb["answer"] = note_line + py_fb.get("answer", "")
        return py_fb




# ==============================================================================
# ---------- LOGO, ẢNH CHÌM (WATERMARK), VẼ BIỂU ĐỒ PNG & XUẤT WORD / PDF ------
# ==============================================================================
def _find_unicode_ttf(bold: bool = False) -> str:
    """
    Tìm font Unicode hỗ trợ đầy đủ tiếng Việt trên Windows, Linux (Streamlit Cloud)
    và tự động tải NotoSans về /tmp nếu container tối giản không cài sẵn font.
    """
    cache_key = f"_cached_ttf_bold_{bold}"
    cached = globals().get(cache_key)
    if cached and os.path.exists(cached):
        return cached

    direct_candidates = (
        [
            "C:/Windows/Fonts/timesbd.ttf",
            "C:/Windows/Fonts/arialbd.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
            "/usr/share/fonts/truetype/noto/NotoSans-Bold.ttf",
            "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
            "/usr/share/fonts/truetype/freefont/FreeSansBold.ttf",
        ]
        if bold
        else [
            "C:/Windows/Fonts/times.ttf",
            "C:/Windows/Fonts/arial.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
            "/usr/share/fonts/truetype/noto/NotoSans-Regular.ttf",
            "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
            "/usr/share/fonts/truetype/freefont/FreeSans.ttf",
        ]
    )
    for p_str in direct_candidates:
        if os.path.exists(p_str):
            globals()[cache_key] = p_str
            return p_str

    search_roots = ["/usr/share/fonts", "/usr/local/share/fonts", sys.prefix]
    target_names = (
        ["notosans-bold.ttf", "dejavusans-bold.ttf", "liberationsans-bold.ttf", "freesansbold.ttf", "robotobold.ttf"]
        if bold
        else ["notosans-regular.ttf", "dejavusans.ttf", "liberationsans-regular.ttf", "freesans.ttf", "robotoregular.ttf"]
    )
    for root_dir in search_roots:
        if not os.path.exists(root_dir):
            continue
        for dirpath, _, filenames in os.walk(root_dir):
            low_map = {fn.lower(): fn for fn in filenames}
            for tname in target_names:
                if tname in low_map:
                    found_p = os.path.join(dirpath, low_map[tname])
                    globals()[cache_key] = found_p
                    return found_p

    tmp_name = "LaRoha_NotoSans_Bold.ttf" if bold else "LaRoha_NotoSans_Regular.ttf"
    tmp_path = os.path.join("/tmp", tmp_name)
    if os.path.exists(tmp_path) and os.path.getsize(tmp_path) > 50000:
        globals()[cache_key] = tmp_path
        return tmp_path

    font_urls = (
        [
            "https://raw.githubusercontent.com/googlefonts/noto-fonts/main/hinted/ttf/NotoSans/NotoSans-Bold.ttf",
            "https://cdn.jsdelivr.net/gh/googlefonts/noto-fonts@main/hinted/ttf/NotoSans/NotoSans-Bold.ttf",
        ]
        if bold
        else [
            "https://raw.githubusercontent.com/googlefonts/noto-fonts/main/hinted/ttf/NotoSans/NotoSans-Regular.ttf",
            "https://cdn.jsdelivr.net/gh/googlefonts/noto-fonts@main/hinted/ttf/NotoSans/NotoSans-Regular.ttf",
        ]
    )
    for f_url in font_urls:
        try:
            urllib.request.urlretrieve(f_url, tmp_path)
            if os.path.exists(tmp_path) and os.path.getsize(tmp_path) > 50000:
                globals()[cache_key] = tmp_path
                return tmp_path
        except Exception:
            continue

    return ""


def _load_pil_font(size: int, bold: bool = False):
    if not HAS_PIL:
        return None
    ttf = _find_unicode_ttf(bold=bold) or _find_unicode_ttf(bold=False)
    if ttf:
        try:
            return ImageFont.truetype(ttf, size=size)
        except Exception:
            pass
    try:
        return ImageFont.load_default(size=size)
    except Exception:
        return ImageFont.load_default()


def build_spain_crest_png_bytes(size: int = 260, watermark_opacity: float = 1.0) -> bytes:
    """
    Tạo ảnh PNG Logo công ty La Roja (2 ngôi sao) hoặc Ảnh chìm mờ (watermark_opacity < 1.0).
    """
    if not HAS_PIL:
        return b""
    w, h = size, int(size * 1.12)
    img = Image.new("RGBA", (w, h), (255, 255, 255, 0))
    draw = ImageDraw.Draw(img)

    c_red = (200, 16, 46, 255)
    c_gold = (250, 204, 21, 255)
    c_dark_gold = (180, 83, 9, 255)
    c_blue = (30, 58, 138, 255)
    c_ivory = (255, 251, 235, 255)

    def draw_star(cx, cy, r_out, r_in):
        pts = []
        for i in range(10):
            ang = math.radians(-90 + i * 36)
            r = r_out if i % 2 == 0 else r_in
            pts.append((cx + r * math.cos(ang), cy + r * math.sin(ang)))
        draw.polygon(pts, fill=c_gold, outline=c_dark_gold)

    draw_star(w * 0.37, h * 0.08, w * 0.065, w * 0.028)
    draw_star(w * 0.63, h * 0.08, w * 0.065, w * 0.028)

    crown_pts = [
        (w * 0.33, h * 0.27),
        (w * 0.30, h * 0.18),
        (w * 0.40, h * 0.23),
        (w * 0.50, h * 0.16),
        (w * 0.60, h * 0.23),
        (w * 0.70, h * 0.18),
        (w * 0.67, h * 0.27),
    ]
    draw.polygon(crown_pts, fill=c_gold, outline=c_dark_gold)
    draw.rectangle([w * 0.33, h * 0.27, w * 0.67, h * 0.31], fill=c_red, outline=c_dark_gold)

    draw.rectangle([w * 0.14, h * 0.38, w * 0.20, h * 0.76], fill=c_ivory, outline=c_dark_gold, width=2)
    draw.rectangle([w * 0.80, h * 0.38, w * 0.86, h * 0.76], fill=c_ivory, outline=c_dark_gold, width=2)

    shield_box = [w * 0.24, h * 0.32, w * 0.76, h * 0.88]
    draw.rounded_rectangle(shield_box, radius=int(w * 0.16), fill=c_gold, outline=c_dark_gold, width=4)

    draw.rectangle([w * 0.27, h * 0.35, w * 0.50, h * 0.59], fill=c_red)
    draw.rectangle([w * 0.50, h * 0.35, w * 0.73, h * 0.59], fill=c_ivory)
    draw.ellipse([w * 0.56, h * 0.42, w * 0.67, h * 0.53], fill=c_red)

    for sx in [0.32, 0.41, 0.54, 0.63]:
        draw.rectangle([w * sx, h * 0.59, w * (sx + 0.045), h * 0.82], fill=c_red)

    draw.line([(w * 0.50, h * 0.35), (w * 0.50, h * 0.85)], fill=c_dark_gold, width=3)
    draw.line([(w * 0.27, h * 0.59), (w * 0.73, h * 0.59)], fill=c_dark_gold, width=3)
    draw.ellipse([w * 0.43, h * 0.51, w * 0.57, h * 0.67], fill=c_blue, outline=c_red, width=3)

    if watermark_opacity < 0.99:
        f_wm = _load_pil_font(max(14, int(w * 0.068)), bold=True)
        wm_txt = "LA ROJA COMPANY"
        bbox_t = draw.textbbox((0, 0), wm_txt, font=f_wm)
        tw = bbox_t[2] - bbox_t[0]
        draw.text(((w - tw) / 2.0, h * 0.90), wm_txt, fill=(180, 20, 40, 255), font=f_wm)

        r_ch, g_ch, b_ch, a_ch = img.split()
        a_ch = a_ch.point(lambda px: int(px * max(0.03, min(1.0, watermark_opacity))))
        img = Image.merge("RGBA", (r_ch, g_ch, b_ch, a_ch))

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def render_chart_spec_to_png_bytes(c_spec: dict) -> bytes:
    """
    Chuyển cấu hình biểu đồ (từ Tab 2 hoặc Tab 3) thành ảnh PNG độ nét cao để nhúng vào Word & PDF.
    """
    if not HAS_PIL or not c_spec:
        return b""

    records = c_spec.get("records") or []
    x_col = str(c_spec.get("x_col", ""))
    y_col = str(c_spec.get("y_col", ""))
    c_type = str(c_spec.get("chart_type", "Bar"))
    title = str(c_spec.get("title", "Biểu đồ Phân tích"))

    if not records or not x_col or not y_col:
        return b""

    df = pd.DataFrame(records).copy()
    if x_col not in df.columns or y_col not in df.columns:
        return b""

    df = df[df[x_col].astype(str).str.strip().str.lower() != "tổng cộng"].copy()
    df[y_col] = pd.to_numeric(df[y_col], errors="coerce")
    df = df.dropna(subset=[y_col]).head(16).reset_index(drop=True)
    if df.empty:
        return b""

    labels = [str(v)[:18] for v in df[x_col].tolist()]
    vals = [float(v) for v in df[y_col].tolist()]
    n = len(vals)

    W, H = 980, 490
    img = Image.new("RGB", (W, H), (255, 255, 255))
    draw = ImageDraw.Draw(img)

    draw.rectangle([1, 1, W - 2, H - 2], outline=(203, 213, 225), width=2)
    draw.rectangle([1, 1, W - 2, 7], fill=PALETTE["primary_rgb"])

    f_title = _load_pil_font(20, bold=True)
    f_axis = _load_pil_font(14, bold=True)
    f_tick = _load_pil_font(12, bold=False)
    f_val = _load_pil_font(12, bold=True)

    draw.text((28, 18), title[:88], fill=PALETTE["dark_rgb"], font=f_title)
    draw.text((28, 45), f"Trục X: {x_col}  |  Trục Y: {y_col}  |  Loại: {c_type}", fill=(100, 116, 139), font=f_tick)

    palette_cols = [
        PALETTE["primary_rgb"],
        (14, 165, 233),
        (16, 185, 129),
        (245, 158, 11),
        (139, 92, 246),
        (239, 68, 68),
        (20, 184, 166),
        (99, 102, 241),
    ]

    if "Pie" in c_type or "Donut" in c_type:
        pos_pairs = [(lbl, max(0.0, v)) for lbl, v in zip(labels, vals) if v > 0]
        total_pie = sum(v for _, v in pos_pairs)
        if total_pie <= 0:
            return b""
        cx, cy, r_out, r_in = 270, 275, 165, 68
        start_ang = -90.0
        for idx_p, (lbl, v) in enumerate(pos_pairs[:10]):
            sweep = (v / total_pie) * 360.0
            col_c = palette_cols[idx_p % len(palette_cols)]
            draw.pieslice([cx - r_out, cy - r_out, cx + r_out, cy + r_out], start=start_ang, end=start_ang + sweep, fill=col_c, outline=(255, 255, 255), width=2)
            start_ang += sweep
        draw.ellipse([cx - r_in, cy - r_in, cx + r_in, cy + r_in], fill=(255, 255, 255))

        leg_x, leg_y = 500, 105
        for idx_p, (lbl, v) in enumerate(pos_pairs[:10]):
            col_c = palette_cols[idx_p % len(palette_cols)]
            pct = (v / total_pie) * 100.0
            draw.rectangle([leg_x, leg_y + 2, leg_x + 16, leg_y + 18], fill=col_c)
            draw.text((leg_x + 24, leg_y), f"{lbl}: {v:,.2f} ({pct:.1f}%)", fill=(30, 41, 59), font=f_tick)
            leg_y += 32
    else:
        left, top, right, bottom = 105, 85, W - 40, H - 85
        plot_w = right - left
        plot_h = bottom - top

        max_v = max(vals) if max(vals) > 0 else 1.0
        min_v = min(0.0, min(vals))
        span_v = max_v - min_v if max_v != min_v else 1.0

        for g_i in range(5):
            frac = g_i / 4.0
            gy = int(bottom - frac * plot_h)
            g_val = min_v + frac * span_v
            draw.line([(left, gy), (right, gy)], fill=(226, 232, 240), width=1)
            lbl_y = f"{g_val:,.1f}" if abs(g_val) < 1000 else f"{g_val:,.0f}"
            draw.text((16, gy - 8), lbl_y, fill=(71, 85, 105), font=f_tick)

        zero_y = int(bottom - ((0.0 - min_v) / span_v) * plot_h)
        draw.line([(left, zero_y), (right, zero_y)], fill=(100, 116, 139), width=2)
        draw.line([(left, top), (left, bottom)], fill=(100, 116, 139), width=2)

        step_x = plot_w / max(1, n)
        pts = []
        for i_pt, (lbl, v) in enumerate(zip(labels, vals)):
            cx = int(left + (i_pt + 0.5) * step_x)
            cy = int(bottom - ((v - min_v) / span_v) * plot_h)
            pts.append((cx, cy))

            if c_type == "Bar":
                bw = max(14, int(step_x * 0.58))
                x0, x1 = cx - bw // 2, cx + bw // 2
                y0, y1 = min(cy, zero_y), max(cy, zero_y)
                bar_col = PALETTE["primary_rgb"] if v >= 0 else (220, 38, 38)
                draw.rectangle([x0, y0, x1, y1], fill=bar_col)

            v_txt = f"{v:,.1f}" if abs(v) < 100 else f"{v:,.0f}"
            draw.text((cx - 18, max(top - 16, cy - 18)), v_txt, fill=(15, 23, 42), font=f_val)

            if n <= 10 or i_pt % 2 == 0:
                draw.text((cx - 24, bottom + 10), lbl[:12], fill=(51, 65, 85), font=f_tick)

        if c_type in {"Line", "Area"} and len(pts) >= 2:
            if c_type == "Area":
                poly_pts = [(pts[0][0], zero_y)] + pts + [(pts[-1][0], zero_y)]
                draw.polygon(poly_pts, fill=PALETTE["light_rgb"])
            draw.line(pts, fill=PALETTE["primary_rgb"], width=4)
            for cx, cy in pts:
                draw.ellipse([cx - 5, cy - 5, cx + 5, cy + 5], fill=PALETTE["dark_rgb"], outline=(255, 255, 255), width=2)
        elif c_type == "Scatter":
            for cx, cy in pts:
                draw.ellipse([cx - 7, cy - 7, cx + 7, cy + 7], fill=PALETTE["primary_rgb"], outline=(255, 255, 255), width=2)

        draw.text((W // 2 - 40, H - 32), x_col[:35], fill=(71, 85, 105), font=f_axis)

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def _strip_md_inline(text: str) -> str:
    t = str(text or "")
    t = re.sub(r"\*\*(.*?)\*\*", r"\1", t)
    t = re.sub(r"\*(.*?)\*", r"\1", t)
    t = t.replace("`", "")
    return t.strip()


def _attach_docx_page_watermark(sec_page, watermark_png_bytes: bytes):
    """
    Chèn ảnh chìm (Watermark) vào Header của Word (.docx) với behindDoc="1" căn giữa trang
    để tự động lặp lại trên MỌI TRANG của văn bản Word.
    """
    if not HAS_DOCX or not watermark_png_bytes:
        return
    try:
        header = sec_page.header
        p_wm = header.paragraphs[0]
        p_wm.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_wm = p_wm.add_run()
        r_wm.add_picture(io.BytesIO(watermark_png_bytes), width=Inches(3.6))

        inline_el = r_wm._r.find(qn("w:drawing")).find(qn("wp:inline"))
        if inline_el is None:
            return
        extent_el = inline_el.find(qn("wp:extent"))
        graphic_el = inline_el.find(qn("a:graphic"))
        cx = extent_el.get("cx", "3291840")
        cy = extent_el.get("cy", "3686860")

        anchor_el = OxmlElement("wp:anchor")
        anchor_el.set("distT", "0")
        anchor_el.set("distB", "0")
        anchor_el.set("distL", "0")
        anchor_el.set("distR", "0")
        anchor_el.set("simplePos", "0")
        anchor_el.set("relativeHeight", "0")
        anchor_el.set("behindDoc", "1")
        anchor_el.set("locked", "0")
        anchor_el.set("layoutInCell", "1")
        anchor_el.set("allowOverlap", "1")

        simple_pos = OxmlElement("wp:simplePos")
        simple_pos.set("x", "0")
        simple_pos.set("y", "0")
        anchor_el.append(simple_pos)

        pos_h = OxmlElement("wp:positionH")
        pos_h.set("relativeFrom", "page")
        align_h = OxmlElement("wp:align")
        align_h.text = "center"
        pos_h.append(align_h)
        anchor_el.append(pos_h)

        pos_v = OxmlElement("wp:positionV")
        pos_v.set("relativeFrom", "page")
        align_v = OxmlElement("wp:align")
        align_v.text = "center"
        pos_v.append(align_v)
        anchor_el.append(pos_v)

        new_extent = OxmlElement("wp:extent")
        new_extent.set("cx", cx)
        new_extent.set("cy", cy)
        anchor_el.append(new_extent)

        eff_extent = OxmlElement("wp:effectExtent")
        eff_extent.set("l", "0")
        eff_extent.set("t", "0")
        eff_extent.set("r", "0")
        eff_extent.set("b", "0")
        anchor_el.append(eff_extent)

        anchor_el.append(OxmlElement("wp:wrapNone"))

        doc_pr = OxmlElement("wp:docPr")
        doc_pr.set("id", "9001")
        doc_pr.set("name", "LaRojaCompanyWatermark")
        anchor_el.append(doc_pr)

        cnv_pr = OxmlElement("wp:cNvGraphicFramePr")
        anchor_el.append(cnv_pr)

        anchor_el.append(graphic_el)

        drawing_el = r_wm._r.find(qn("w:drawing"))
        drawing_el.remove(inline_el)
        drawing_el.append(anchor_el)
    except Exception:
        pass


def export_report_to_docx(
    report_title: str,
    reporter_name: str,
    dataset_label: str,
    sections: list,
    include_logo: bool = True,
    include_watermark: bool = True
) -> bytes:
    if not HAS_DOCX:
        return b""

    doc = docx.Document()
    sec_page = doc.sections[0]
    sec_page.top_margin = Inches(0.75)
    sec_page.bottom_margin = Inches(0.75)
    sec_page.left_margin = Inches(0.85)
    sec_page.right_margin = Inches(0.85)

    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Times New Roman"
    normal_style.font.size = Pt(11.5)

    if include_watermark:
        wm_bytes = build_spain_crest_png_bytes(size=340, watermark_opacity=0.09)
        _attach_docx_page_watermark(sec_page, wm_bytes)

    if include_logo:
        logo_png = build_spain_crest_png_bytes(size=240, watermark_opacity=1.0)
        if logo_png:
            p_logo = doc.add_paragraph()
            p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_logo.paragraph_format.space_after = Pt(2)
            p_logo.add_run().add_picture(io.BytesIO(logo_png), width=Inches(0.88))

    p_comp = doc.add_paragraph()
    p_comp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_comp.paragraph_format.space_after = Pt(2)
    r_comp = p_comp.add_run("LA ROJA COMPANY — HỆ THỐNG PHÂN TÍCH DỮ LIỆU LA ROHA AGENT")
    r_comp.font.name = "Times New Roman"
    r_comp.font.size = Pt(10)
    r_comp.bold = True
    r_comp.font.color.rgb = RGBColor(146, 64, 14)

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(4)
    p_title.paragraph_format.space_after = Pt(6)
    r_title = p_title.add_run(report_title.upper())
    r_title.font.name = "Times New Roman"
    r_title.font.size = Pt(16)
    r_title.bold = True
    r_title.font.color.rgb = RGBColor(*PALETTE["dark_rgb"])

    rep_clean = str(reporter_name or "").strip() or "Chuyên viên Phân tích Dữ liệu"
    meta_tbl = doc.add_table(rows=2, cols=2)
    meta_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    meta_tbl.style = "Table Grid"
    meta_entries = [
        (f"Người lập báo cáo: {rep_clean}", f"Ngày xuất báo cáo: {get_vn_now().strftime('%H:%M — %d/%m/%Y (GMT+7)')}"),
        (f"Nguồn dữ liệu: {dataset_label}", "Đơn vị phát hành: La Roja Company (Nội bộ)")
    ]
    for r_i, (left_txt, right_txt) in enumerate(meta_entries):
        for c_i, cell_txt in enumerate([left_txt, right_txt]):
            cell = meta_tbl.rows[r_i].cells[c_i]
            cell.text = ""
            p_c = cell.paragraphs[0]
            p_c.paragraph_format.space_before = Pt(2)
            p_c.paragraph_format.space_after = Pt(2)
            rc = p_c.add_run(cell_txt)
            rc.font.name = "Times New Roman"
            rc.font.size = Pt(10)
            rc.bold = True if (r_i == 0 and c_i == 0) else False
            rc.font.color.rgb = RGBColor(30, 41, 59)

    p_spacer = doc.add_paragraph()
    p_spacer.paragraph_format.space_after = Pt(6)

    for sec in sections:
        sec_heading = str(sec.get("heading", ""))
        sec_body = str(sec.get("body", ""))
        sec_tables = sec.get("tables") or ([] if sec.get("table_df") is None else [sec.get("table_df")])
        sec_charts = sec.get("charts") or []

        if sec_heading:
            ph = doc.add_paragraph()
            ph.paragraph_format.space_before = Pt(12)
            ph.paragraph_format.space_after = Pt(4)
            rh = ph.add_run(sec_heading)
            rh.font.name = "Times New Roman"
            rh.font.size = Pt(13)
            rh.bold = True
            rh.font.color.rgb = RGBColor(*PALETTE["primary_rgb"])

        for raw_line in sec_body.splitlines():
            clean_line = _strip_md_inline(raw_line)
            if not clean_line:
                continue
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.line_spacing = 1.18
            p.paragraph_format.space_after = Pt(4)

            is_subhead = raw_line.strip().startswith("#")
            run = p.add_run(clean_line.lstrip("#").strip())
            run.font.name = "Times New Roman"
            run.font.size = Pt(12 if is_subhead else 11.5)
            run.bold = is_subhead
            run.font.color.rgb = RGBColor(*PALETTE["dark_rgb"]) if is_subhead else RGBColor(30, 41, 59)

        for tbl_item in sec_tables:
            df_sub = tbl_item.get("df") if isinstance(tbl_item, dict) else tbl_item
            tbl_cap = tbl_item.get("title", "") if isinstance(tbl_item, dict) else ""
            if isinstance(df_sub, pd.DataFrame) and not df_sub.empty:
                if tbl_cap:
                    pc = doc.add_paragraph()
                    pc.paragraph_format.space_before = Pt(4)
                    pc.paragraph_format.space_after = Pt(2)
                    rcap = pc.add_run(f"Bảng số liệu: {tbl_cap}")
                    rcap.font.name = "Times New Roman"
                    rcap.font.size = Pt(10.5)
                    rcap.bold = True
                df_cut = df_sub.head(30)
                tbl = doc.add_table(rows=1 + len(df_cut), cols=len(df_cut.columns))
                tbl.style = "Table Grid"
                for j_c, col_name in enumerate(df_cut.columns):
                    cell = tbl.rows[0].cells[j_c]
                    cell.text = ""
                    cr = cell.paragraphs[0].add_run(str(col_name))
                    cr.font.name = "Times New Roman"
                    cr.font.size = Pt(10)
                    cr.bold = True
                for i_r, (_, row_s) in enumerate(df_cut.iterrows(), 1):
                    for j_c, val_cell in enumerate(row_s):
                        cell = tbl.rows[i_r].cells[j_c]
                        cell.text = ""
                        cr = cell.paragraphs[0].add_run(str(val_cell))
                        cr.font.name = "Times New Roman"
                        cr.font.size = Pt(10)

        for ch_idx, ch_spec in enumerate(sec_charts, 1):
            ch_png = render_chart_spec_to_png_bytes(ch_spec)
            if ch_png:
                p_img = doc.add_paragraph()
                p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p_img.paragraph_format.space_before = Pt(6)
                p_img.paragraph_format.space_after = Pt(2)
                p_img.add_run().add_picture(io.BytesIO(ch_png), width=Inches(6.2))

                p_cap = doc.add_paragraph()
                p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p_cap.paragraph_format.space_after = Pt(8)
                r_cap = p_cap.add_run(f"Biểu đồ minh họa: {ch_spec.get('title', '')}")
                r_cap.font.name = "Times New Roman"
                r_cap.font.size = Pt(10)
                r_cap.italic = True
                r_cap.font.color.rgb = RGBColor(71, 85, 105)

    p_sig_top = doc.add_paragraph()
    p_sig_top.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_sig_top.paragraph_format.space_before = Pt(16)
    p_sig_top.paragraph_format.space_after = Pt(2)
    r_st1 = p_sig_top.add_run(f"TP. Hồ Chí Minh, ngày {get_vn_now().strftime('%d')} tháng {get_vn_now().strftime('%m')} năm {get_vn_now().strftime('%Y')}\n")
    r_st1.font.name = "Times New Roman"
    r_st1.font.size = Pt(10.5)
    r_st1.italic = True
    r_st2 = p_sig_top.add_run("NGƯỜI LẬP BÁO CÁO\n\n\n")
    r_st2.font.name = "Times New Roman"
    r_st2.font.size = Pt(11)
    r_st2.bold = True
    r_st3 = p_sig_top.add_run(rep_clean)
    r_st3.font.name = "Times New Roman"
    r_st3.font.size = Pt(11.5)
    r_st3.bold = True
    r_st3.font.color.rgb = RGBColor(*PALETTE["dark_rgb"])

    out_buf = io.BytesIO()
    doc.save(out_buf)
    return out_buf.getvalue()


def _export_report_to_pdf_via_pil(
    report_title: str,
    reporter_name: str,
    dataset_label: str,
    sections: list,
    include_logo: bool = True,
    include_watermark: bool = True
) -> bytes:
    """
    Bộ kết xuất PDF đa trang chuẩn A4 (150 DPI) dùng Pillow thuần + Font Unicode tiếng Việt đầy đủ,
    Logo công ty, Ảnh chìm Watermark trên mọi trang, bảng biểu và biểu đồ.
    """
    if not HAS_PIL:
        return b""

    W, H = 1240, 1754
    margin_x = 95
    margin_top = 85
    margin_bottom = 95
    max_w = W - 2 * margin_x

    f_comp = _load_pil_font(18, bold=True)
    f_title = _load_pil_font(28, bold=True)
    f_meta = _load_pil_font(18, bold=False)
    f_meta_b = _load_pil_font(18, bold=True)
    f_h1 = _load_pil_font(23, bold=True)
    f_h2 = _load_pil_font(20, bold=True)
    f_body = _load_pil_font(19, bold=False)
    f_tbl_h = _load_pil_font(16, bold=True)
    f_tbl_c = _load_pil_font(16, bold=False)
    f_cap = _load_pil_font(16, bold=False)

    wm_img = None
    if include_watermark:
        wm_bytes = build_spain_crest_png_bytes(size=540, watermark_opacity=0.085)
        if wm_bytes:
            wm_img = Image.open(io.BytesIO(wm_bytes)).convert("RGBA")

    logo_img = None
    if include_logo:
        logo_bytes = build_spain_crest_png_bytes(size=150, watermark_opacity=1.0)
        if logo_bytes:
            logo_img = Image.open(io.BytesIO(logo_bytes)).convert("RGBA")

    pages = []

    def new_page():
        pg = Image.new("RGB", (W, H), (255, 255, 255))
        dr_pg = ImageDraw.Draw(pg)
        dr_pg.rectangle([0, 0, W, 12], fill=PALETTE["primary_rgb"])
        if wm_img is not None:
            wx = (W - wm_img.width) // 2
            wy = (H - wm_img.height) // 2
            pg.paste(wm_img, (wx, wy), wm_img)
        pages.append(pg)
        return pg, ImageDraw.Draw(pg), margin_top

    curr_pg, draw, curr_y = new_page()

    def ensure_space(needed_h: int):
        nonlocal curr_pg, draw, curr_y
        if curr_y + needed_h > H - margin_bottom:
            curr_pg, draw, curr_y = new_page()

    def wrap_pil_text(text_str: str, font_obj, width_limit: int) -> list:
        words = str(text_str or "").split(" ")
        lines_out = []
        acc = ""
        for w in words:
            trial = f"{acc} {w}".strip()
            bbox = draw.textbbox((0, 0), trial, font=font_obj)
            if (bbox[2] - bbox[0]) <= width_limit:
                acc = trial
            else:
                if acc:
                    lines_out.append(acc)
                acc = w
        if acc:
            lines_out.append(acc)
        return lines_out or [""]

    if logo_img is not None:
        lx = (W - logo_img.width) // 2
        curr_pg.paste(logo_img, (lx, curr_y), logo_img)
        curr_y += logo_img.height + 10

    comp_txt = "LA ROJA COMPANY • LA ROHA AGENT"
    cbbox = draw.textbbox((0, 0), comp_txt, font=f_comp)
    draw.text(((W - (cbbox[2] - cbbox[0])) // 2, curr_y), comp_txt, fill=(146, 64, 14), font=f_comp)
    curr_y += 30

    for t_line in wrap_pil_text(report_title.upper(), f_title, max_w):
        tbbox = draw.textbbox((0, 0), t_line, font=f_title)
        draw.text(((W - (tbbox[2] - tbbox[0])) // 2, curr_y), t_line, fill=PALETTE["dark_rgb"], font=f_title)
        curr_y += 36

    curr_y += 8
    rep_clean = str(reporter_name or "").strip() or "Chuyên viên Phân tích Dữ liệu"
    box_h = 84
    draw.rectangle([margin_x, curr_y, W - margin_x, curr_y + box_h], outline=(203, 213, 225), width=2)
    draw.line([(margin_x, curr_y + 42), (W - margin_x, curr_y + 42)], fill=(203, 213, 225), width=1)
    draw.text((margin_x + 14, curr_y + 10), f"Người lập báo cáo: {rep_clean}", fill=(15, 23, 42), font=f_meta_b)
    draw.text((W // 2 + 10, curr_y + 10), f"Xuất lúc: {get_vn_now().strftime('%H:%M %d/%m/%Y')}", fill=(51, 65, 85), font=f_meta)
    draw.text((margin_x + 14, curr_y + 52), f"Nguồn dữ liệu: {dataset_label[:42]}", fill=(51, 65, 85), font=f_meta)
    draw.text((W // 2 + 10, curr_y + 52), "Đơn vị: La Roja Company", fill=(51, 65, 85), font=f_meta)
    curr_y += box_h + 24

    for sec in sections:
        heading = str(sec.get("heading", ""))
        body = str(sec.get("body", ""))
        sec_tables = sec.get("tables") or ([] if sec.get("table_df") is None else [sec.get("table_df")])
        sec_charts = sec.get("charts") or []

        if heading:
            ensure_space(52)
            curr_y += 10
            for h_line in wrap_pil_text(heading, f_h1, max_w):
                draw.text((margin_x, curr_y), h_line, fill=PALETTE["primary_rgb"], font=f_h1)
                curr_y += 30
            draw.line([(margin_x, curr_y), (W - margin_x, curr_y)], fill=PALETTE["primary_rgb"], width=2)
            curr_y += 12

        for raw_l in body.splitlines():
            is_sub = raw_l.strip().startswith("#")
            clean_l = _strip_md_inline(raw_l).lstrip("#").strip()
            if not clean_l:
                continue
            use_f = f_h2 if is_sub else f_body
            txt_col = PALETTE["dark_rgb"] if is_sub else (30, 41, 59)
            line_step = 29 if is_sub else 26
            for sub_l in wrap_pil_text(clean_l, use_f, max_w):
                ensure_space(line_step + 4)
                draw.text((margin_x, curr_y), sub_l, fill=txt_col, font=use_f)
                curr_y += line_step
            curr_y += 4

        for tbl_item in sec_tables:
            df_sub = tbl_item.get("df") if isinstance(tbl_item, dict) else tbl_item
            if isinstance(df_sub, pd.DataFrame) and not df_sub.empty:
                df_cut = df_sub.head(20)
                n_cols = min(6, len(df_cut.columns))
                cols_show = list(df_cut.columns[:n_cols])
                col_w = max_w // max(1, n_cols)
                row_h = 30
                ensure_space(row_h * 2 + 12)
                draw.rectangle([margin_x, curr_y, W - margin_x, curr_y + row_h], fill=PALETTE["light_rgb"], outline=(148, 163, 184), width=1)
                for j_c, cname in enumerate(cols_show):
                    draw.text((margin_x + j_c * col_w + 6, curr_y + 6), str(cname)[:18], fill=PALETTE["dark_rgb"], font=f_tbl_h)
                curr_y += row_h
                for _, r_data in df_cut.iterrows():
                    ensure_space(row_h + 4)
                    draw.rectangle([margin_x, curr_y, W - margin_x, curr_y + row_h], outline=(203, 213, 225), width=1)
                    for j_c, cname in enumerate(cols_show):
                        draw.text((margin_x + j_c * col_w + 6, curr_y + 6), str(r_data[cname])[:18], fill=(30, 41, 59), font=f_tbl_c)
                    curr_y += row_h
                curr_y += 12

        for ch_idx, ch_spec in enumerate(sec_charts, 1):
            ch_png = render_chart_spec_to_png_bytes(ch_spec)
            if ch_png:
                ch_im = Image.open(io.BytesIO(ch_png)).convert("RGB")
                target_w = max_w
                target_h = int(ch_im.height * (target_w / ch_im.width))
                ensure_space(target_h + 44)
                ch_resized = ch_im.resize((target_w, target_h), Image.Resampling.LANCZOS)
                curr_pg.paste(ch_resized, (margin_x, curr_y))
                curr_y += target_h + 6
                cap_txt = f"Biểu đồ minh họa: {ch_spec.get('title', '')[:75]}"
                cb = draw.textbbox((0, 0), cap_txt, font=f_cap)
                draw.text(((W - (cb[2] - cb[0])) // 2, curr_y), cap_txt, fill=(71, 85, 105), font=f_cap)
                curr_y += 30

    ensure_space(130)
    curr_y += 22
    sig_x = W - margin_x - 360
    draw.text((sig_x, curr_y), f"Ngày {get_vn_now().strftime('%d/%m/%Y')}", fill=(71, 85, 105), font=f_cap)
    curr_y += 24
    draw.text((sig_x, curr_y), "NGƯỜI LẬP BÁO CÁO", fill=(15, 23, 42), font=f_meta_b)
    curr_y += 58
    draw.text((sig_x, curr_y), rep_clean, fill=PALETTE["dark_rgb"], font=f_meta_b)

    total_pgs = len(pages)
    for p_i, pg_obj in enumerate(pages, 1):
        d_f = ImageDraw.Draw(pg_obj)
        d_f.line([(margin_x, H - 58), (W - margin_x, H - 58)], fill=(203, 213, 225), width=1)
        foot_txt = f"La Roja Company • La Roha Agent — Trang {p_i} / {total_pgs}"
        fb = d_f.textbbox((0, 0), foot_txt, font=f_cap)
        d_f.text(((W - (fb[2] - fb[0])) // 2, H - 46), foot_txt, fill=(100, 116, 139), font=f_cap)

    out_pdf = io.BytesIO()
    pages[0].save(out_pdf, format="PDF", save_all=True, append_images=pages[1:], resolution=150.0)
    return out_pdf.getvalue()


def export_report_to_pdf(
    report_title: str,
    reporter_name: str,
    dataset_label: str,
    sections: list,
    include_logo: bool = True,
    include_watermark: bool = True
) -> bytes:
    """
    Xuất PDF chuẩn doanh nghiệp: ưu tiên ReportLab nếu môi trường có sẵn (kèm font Unicode),
    tự động dùng Pillow Multi-Page PDF Engine nếu môi trường chưa cài ReportLab.
    """
    if not HAS_REPORTLAB:
        return _export_report_to_pdf_via_pil(
            report_title=report_title,
            reporter_name=reporter_name,
            dataset_label=dataset_label,
            sections=sections,
            include_logo=include_logo,
            include_watermark=include_watermark
        )

    ttf_reg = _find_unicode_ttf(bold=False)
    ttf_bold = _find_unicode_ttf(bold=True) or ttf_reg
    if not ttf_reg:
        return _export_report_to_pdf_via_pil(
            report_title=report_title,
            reporter_name=reporter_name,
            dataset_label=dataset_label,
            sections=sections,
            include_logo=include_logo,
            include_watermark=include_watermark
        )

    buf = io.BytesIO()
    c = rl_canvas.Canvas(buf, pagesize=A4)
    page_w, page_h = A4

    pdf_font = "Helvetica"
    pdf_font_b = "Helvetica-Bold"
    try:
        pdfmetrics.registerFont(TTFont("LaRohaUnicode", ttf_reg))
        pdf_font = "LaRohaUnicode"
        if ttf_bold:
            pdfmetrics.registerFont(TTFont("LaRohaUnicodeBold", ttf_bold))
            pdf_font_b = "LaRohaUnicodeBold"
        else:
            pdf_font_b = pdf_font
    except Exception:
        pdf_font = "Helvetica"
        pdf_font_b = "Helvetica-Bold"

    wm_reader = None
    if include_watermark:
        wm_png = build_spain_crest_png_bytes(size=320, watermark_opacity=0.09)
        if wm_png:
            wm_reader = ImageReader(io.BytesIO(wm_png))

    def draw_page_watermark():
        if wm_reader is not None:
            try:
                c.drawImage(wm_reader, (page_w - 240) / 2.0, (page_h - 268) / 2.0, width=240, height=268, mask="auto")
            except Exception:
                pass

    draw_page_watermark()

    margin_x = 50
    max_text_w = page_w - 2 * margin_x
    curr_y = page_h - 46

    if include_logo:
        logo_png = build_spain_crest_png_bytes(size=220, watermark_opacity=1.0)
        if logo_png:
            try:
                c.drawImage(ImageReader(io.BytesIO(logo_png)), (page_w - 50) / 2.0, curr_y - 55, width=50, height=55, mask="auto")
                curr_y -= 66
            except Exception:
                pass

    c.setFont(pdf_font_b, 9.5)
    c.setFillColorRGB(0.57, 0.25, 0.05)
    c.drawCentredString(page_w / 2.0, curr_y, "LA ROJA COMPANY — HỆ THỐNG PHÂN TÍCH DỮ LIỆU LA ROHA AGENT")
    curr_y -= 18

    c.setFont(pdf_font_b, 15)
    dr, dg, db = PALETTE["dark_rgb"]
    c.setFillColorRGB(dr / 255.0, dg / 255.0, db / 255.0)
    c.drawCentredString(page_w / 2.0, curr_y, report_title.upper())
    curr_y -= 18

    rep_clean = str(reporter_name or "").strip() or "Chuyên viên Phân tích Dữ liệu"
    c.setFont(pdf_font, 9.5)
    c.setFillColorRGB(0.12, 0.16, 0.23)
    c.drawCentredString(
        page_w / 2.0,
        curr_y,
        f"Người lập báo cáo: {rep_clean}  |  Nguồn: {dataset_label}  |  {get_vn_now().strftime('%H:%M %d/%m/%Y (GMT+7)')}"
    )
    curr_y -= 24

    def ensure_space(needed_h: float):
        nonlocal curr_y
        if curr_y - needed_h < 52:
            c.showPage()
            draw_page_watermark()
            curr_y = page_h - 50

    def wrap_line(text_str: str, f_name: str, f_size: int) -> list:
        words = text_str.split(" ")
        wrapped = []
        acc = ""
        for w in words:
            trial = f"{acc} {w}".strip()
            if c.stringWidth(trial, f_name, f_size) <= max_text_w:
                acc = trial
            else:
                if acc:
                    wrapped.append(acc)
                acc = w
        if acc:
            wrapped.append(acc)
        return wrapped or [""]

    for sec in sections:
        heading = str(sec.get("heading", ""))
        body = str(sec.get("body", ""))
        sec_tables = sec.get("tables") or ([] if sec.get("table_df") is None else [sec.get("table_df")])
        sec_charts = sec.get("charts") or []

        if heading:
            ensure_space(28)
            curr_y -= 6
            c.setFont(pdf_font_b, 12)
            pr, pg, pb = PALETTE["primary_rgb"]
            c.setFillColorRGB(pr / 255.0, pg / 255.0, pb / 255.0)
            for h_sub in wrap_line(heading, pdf_font_b, 12):
                ensure_space(18)
                c.drawString(margin_x, curr_y, h_sub)
                curr_y -= 17

        for raw_l in body.splitlines():
            is_sub = raw_l.strip().startswith("#")
            clean_l = _strip_md_inline(raw_l).lstrip("#").strip()
            if not clean_l:
                continue
            use_f = pdf_font_b if is_sub else pdf_font
            use_sz = 11 if is_sub else 10.5
            c.setFont(use_f, use_sz)
            if is_sub:
                c.setFillColorRGB(dr / 255.0, dg / 255.0, db / 255.0)
            else:
                c.setFillColorRGB(0.12, 0.16, 0.23)
            for sub_l in wrap_line(clean_l, use_f, use_sz):
                ensure_space(16)
                c.drawString(margin_x, curr_y, sub_l)
                curr_y -= 15

        for tbl_item in sec_tables:
            df_sub = tbl_item.get("df") if isinstance(tbl_item, dict) else tbl_item
            if isinstance(df_sub, pd.DataFrame) and not df_sub.empty:
                df_cut = df_sub.head(20)
                n_cols = min(6, len(df_cut.columns))
                cols_show = list(df_cut.columns[:n_cols])
                col_w = max_text_w / max(1, n_cols)
                row_h = 18
                ensure_space(row_h * 2 + 8)
                c.setFont(pdf_font_b, 8.5)
                c.setFillColorRGB(0.12, 0.16, 0.23)
                for j_c, cname in enumerate(cols_show):
                    c.drawString(margin_x + j_c * col_w + 3, curr_y - 12, str(cname)[:18])
                curr_y -= row_h
                c.setFont(pdf_font, 8.5)
                for _, r_data in df_cut.iterrows():
                    ensure_space(row_h + 2)
                    for j_c, cname in enumerate(cols_show):
                        c.drawString(margin_x + j_c * col_w + 3, curr_y - 12, str(r_data[cname])[:18])
                    curr_y -= row_h
                curr_y -= 8

        for ch_idx, ch_spec in enumerate(sec_charts, 1):
            ch_png = render_chart_spec_to_png_bytes(ch_spec)
            if ch_png:
                img_w = max_text_w
                img_h = img_w * 0.50
                ensure_space(img_h + 24)
                c.drawImage(ImageReader(io.BytesIO(ch_png)), margin_x, curr_y - img_h, width=img_w, height=img_h)
                curr_y -= (img_h + 14)
                c.setFont(pdf_font, 9)
                c.setFillColorRGB(0.28, 0.33, 0.41)
                c.drawCentredString(page_w / 2.0, curr_y, f"Biểu đồ minh họa: {ch_spec.get('title', '')[:80]}")
                curr_y -= 16

    ensure_space(75)
    curr_y -= 16
    c.setFont(pdf_font_b, 10)
    c.setFillColorRGB(0.12, 0.16, 0.23)
    c.drawRightString(page_w - margin_x, curr_y, f"Ngày {get_vn_now().strftime('%d/%m/%Y')} — NGƯỜI LẬP BÁO CÁO: {rep_clean}")

    c.save()
    return buf.getvalue()


# ==============================================================================
# ---------- QUẢN LÝ PHIÊN CHAT & ĐỔI TÊN ĐOẠN CHAT ----------------------------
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
# ---------- NẠP DỮ LIỆU VỚI GIAO DIỆN CHỜ MẶC ĐỊNH ----------------------------
# ==============================================================================
if uploaded_dataset is not None:
    raw_file_bytes = uploaded_dataset.getvalue()
    dataset_sig = hashlib.sha256(raw_file_bytes).hexdigest()[:16]
    dataset_label = uploaded_dataset.name

    is_new_upload = (st.session_state.get("last_loaded_sig") != dataset_sig)
    if is_new_upload:
        loader_slot = st.empty()
        safe_fname = html.escape(str(dataset_label))
        loader_slot.markdown(
            f"""
            <style>
            @keyframes larohaPlayRotate {{
                0% {{ transform: rotate(0deg); }}
                100% {{ transform: rotate(360deg); }}
            }}
            @keyframes larohaPlayArc {{
                0% {{ stroke-dasharray: 24, 240; stroke-dashoffset: 0; }}
                50% {{ stroke-dasharray: 165, 240; stroke-dashoffset: -45; }}
                100% {{ stroke-dasharray: 24, 240; stroke-dashoffset: -226; }}
            }}
            .laroha-play-loader-wrap {{
                display: flex;
                flex-direction: column;
                align-items: center;
                justify-content: center;
                padding: 18px 12px 14px 12px;
                margin: 6px 0 10px 0;
            }}
            .laroha-play-ring-box {{
                position: relative;
                width: 84px;
                height: 84px;
                display: flex;
                align-items: center;
                justify-content: center;
            }}
            .laroha-play-svg {{
                position: absolute;
                inset: 0;
                width: 84px;
                height: 84px;
                animation: larohaPlayRotate 1.4s linear infinite;
            }}
            .laroha-play-track {{
                fill: none;
                stroke: rgba(26, 115, 232, 0.16);
                stroke-width: 4.5;
            }}
            .laroha-play-arc {{
                fill: none;
                stroke: #1A73E8;
                stroke-width: 4.5;
                stroke-linecap: round;
                animation: larohaPlayArc 1.4s ease-in-out infinite;
            }}
            .laroha-play-logo-circle {{
                width: 62px;
                height: 62px;
                border-radius: 50%;
                background: #FFFFFF;
                box-shadow: 0 2px 8px rgba(15, 23, 42, 0.14);
                display: flex;
                align-items: center;
                justify-content: center;
                overflow: hidden;
                z-index: 1;
            }}
            .laroha-play-logo-circle img {{
                width: 44px;
                height: 48px;
                object-fit: contain;
            }}
            .laroha-play-file-tag {{
                margin-top: 8px;
                font-size: 0.84rem;
                font-weight: 700;
                color: #1E293B;
                background: rgba(255, 255, 255, 0.88);
                border: 1px solid rgba(26, 115, 232, 0.28);
                padding: 3px 12px;
                border-radius: 999px;
            }}
            </style>
            <div class="laroha-play-loader-wrap">
                <div class="laroha-play-ring-box">
                    <svg class="laroha-play-svg" viewBox="0 0 84 84">
                        <circle class="laroha-play-track" cx="42" cy="42" r="36"></circle>
                        <circle class="laroha-play-arc" cx="42" cy="42" r="36"></circle>
                    </svg>
                    <div class="laroha-play-logo-circle">
                        <img src="{SPAIN_LOGO_URI}" alt="La Roja Logo"/>
                    </div>
                </div>
                <div class="laroha-play-file-tag">{safe_fname}</div>
            </div>
            """,
            unsafe_allow_html=True
        )
        active_tables = parse_uploaded_file(raw_file_bytes, dataset_label)
        st.session_state["last_loaded_sig"] = dataset_sig
        loader_slot.empty()
    else:
        active_tables = parse_uploaded_file(raw_file_bytes, dataset_label)

    st.caption(f"📊 Nguồn dữ liệu đang mở: **{dataset_label}** ({len(active_tables)} bảng) — Bấm biểu tượng **📂** góc trên phải để đổi file.")
else:
    active_tables = load_default_sqlite_tables()
    dataset_label = "Database mặc định"
    dataset_sig = "default_sqlite_db"
    if active_tables:
        st.caption(f"🗄️ Nguồn dữ liệu mặc định ({len(active_tables)} bảng) — Bấm biểu tượng **📂** góc trên phải để tải file Excel/CSV.")


# ==============================================================================
# ---------- SIDEBAR THIẾT KẾ ĐẦY ĐẶN, SANG TRỌNG -----------------------------
# ==============================================================================
cross_chat_ctx_str, remembered_chat_titles = build_cross_chat_memory_context(
    st.session_state.chats,
    st.session_state.current_chat_id,
    max_prev_chats=2
)

with st.sidebar:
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
                <span>🧠 Nạp vào trí nhớ agent:</span>
                <span class="sb-pulse-badge">{mem_cnt_sb}/2 chat gần nhất</span>
            </div>
        </div>
        """,
        unsafe_allow_html=True
    )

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
primary_color = PALETTE["primary"]
st.markdown(
    f"<style>:root {{ --laroha-accent: {primary_color}; }}</style>",
    unsafe_allow_html=True,
)

st.markdown("""
<style>
/* ===== 1. THU NHỎ LOGO & XẾP NGANG HÀNG TIÊU ĐỀ ===== */
.laroha-header-wrap {
    display: flex;
    align-items: center;
    gap: 14px;
    padding: 10px 14px;
    background: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-radius: 12px;
    box-shadow: 0 2px 6px rgba(15, 23, 42, 0.05);
    margin-bottom: 10px;
}
.laroha-header-wrap img {
    width: 56px !important;
    height: 56px !important;
    min-width: 56px !important;
    object-fit: contain;
    border-radius: 8px;
    flex-shrink: 0;
}

/* ===== 2. KHUNG CHỮ NHẬT KPI KIỂU POWER BI ===== */
.pbi-kpi-card,
div[data-testid="stMetric"] {
    background: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-top: 4px solid var(--laroha-accent, #C8102E);
    border-radius: 10px;
    padding: 14px 16px;
    min-height: 112px;
    box-sizing: border-box;
    box-shadow: 0 2px 8px rgba(15, 23, 42, 0.06);
    display: flex;
    flex-direction: column;
    justify-content: space-between;
    margin-bottom: 12px;
    transition: transform 0.15s ease, box-shadow 0.15s ease;
}
.pbi-kpi-card:hover,
div[data-testid="stMetric"]:hover {
    transform: translateY(-2px);
    box-shadow: 0 6px 14px rgba(15, 23, 42, 0.10);
}

/* Phân cấp chữ: dòng 1 nhãn, dòng 2 số to, dòng 3 phụ chú */
.pbi-kpi-card > *:nth-child(1) {
    font-size: 12.5px;
    font-weight: 600;
    color: #475569;
    line-height: 1.3;
    margin-bottom: 4px;
}
.pbi-kpi-card > *:nth-child(2) {
    font-size: 26px;
    font-weight: 800;
    color: #0F172A;
    line-height: 1.2;
    font-variant-numeric: tabular-nums;
    margin: 2px 0;
}
.pbi-kpi-card > *:nth-child(3) {
    font-size: 11.5px;
    color: #64748B;
    margin-top: 4px;
}
</style>
""", unsafe_allow_html=True)


# ==============================================================================
# ---------- 9 TABS NGHIỆP VỤ HOÀN CHỈNH ---------------------------------------
# ==============================================================================
tab1, tab2, tab3, tab4, tab5, tab6, tab7, tab8, tab9 = st.tabs([
    "📊 1. Dữ liệu",
    "📈 2. Biểu đồ",
    "🎛️ 3. Dashboard",
    "⚠️ 4. Issues",
    "🧠 5. Insights",
    "🎯 6. Chiến lược",
    "📄 7. Xuất file",
    "💬 8. Chat AI",
    "🔮 9. Dự báo",

])

# ==============================================================================
# TAB 1: ĐỌC DỮ LIỆU & SUY LUẬN DATA CONTEXT
# ==============================================================================
with tab1:
    st.markdown('<div class="section-banner">📋 ĐỌC DỮ LIỆU & SUY LUẬN NGHIỆP VỤ (DATA CONTEXT)</div>', unsafe_allow_html=True)
    st.caption("Luồng đọc hiểu dữ liệu: Tổng quan & sức khỏe tệp → Chân dung nghiệp vụ & manh mối dữ liệu → Kiểm toán cấu trúc cột & xem mẫu từng bảng.")

    # Chuyển markdown nhẹ (**đậm**, *nghiêng*, `code`) sang HTML an toàn (chống XSS)
    def _t1_md_to_html(raw_txt: str) -> str:
        _s = html.escape(str(raw_txt or ""))
        _codes = []
        def _keep_code(m):
            _codes.append(
                f"<code style='background:rgba(15,23,42,0.065);padding:1px 6px;border-radius:5px;"
                f"font-size:0.86em;font-family:ui-monospace,SFMono-Regular,Consolas,monospace;"
                f"color:#0F172A;'>{m.group(1)}</code>"
            )
            return f"@@T1CODE{len(_codes)-1}@@"
        _s = re.sub(r"`([^`]+)`", _keep_code, _s)
        _s = re.sub(r"\*\*([^*]+)\*\*", r"<strong>\1</strong>", _s)
        _s = re.sub(r"\*([^*\s](?:[^*]*?[^*\s])?)\*", r"<em>\1</em>", _s)
        for _idx_c, _c_html in enumerate(_codes):
            _s = _s.replace(f"@@T1CODE{_idx_c}@@", _c_html)
        return _s

    # Loại bỏ thụt lề đầu dòng để Streamlit Markdown không nhận nhầm thành code block
    def _t1_clean_html(raw_html: str) -> str:
        return "\n".join(line.lstrip() for line in raw_html.splitlines() if line.strip())

    _t1_p = PALETTE["primary"]
    _t1_accent = PALETTE["accent_text"]
    _t1_border = PALETTE["border_tint"]
    _t1_light = PALETTE["light"]

    # Phân tích trước vai trò cột & sức khỏe toàn tệp (an toàn cả khi trùng tên cột)
    _t1_all_cells_exact = 0
    _t1_all_missing_exact = 0
    _t1_role_totals = {"metrics": 0, "dates": 0, "categories": 0, "ids": 0}
    _t1_cols_with_null = 0
    _t1_table_meta = []

    for _tname, _df_t in active_tables.items():
        _cls_t = classify_table_columns(_df_t)
        _n_rows = int(len(_df_t))
        _n_cols = int(len(_df_t.columns))
        _cells = _n_rows * _n_cols
        _miss = int(_df_t.isna().sum().sum())
        _t1_all_cells_exact += _cells
        _t1_all_missing_exact += _miss

        _metric_set = set(_cls_t["metrics"])
        _date_set = set(_cls_t["dates"])
        _id_set = set(_cls_t["ids"])
        _c_rows = []
        _tbl_null_cols = 0
        for _c_i in range(_n_cols):
            _col_name = _df_t.columns[_c_i]
            _ser = _df_t.iloc[:, _c_i]
            _n_miss_c = int(_ser.isna().sum())
            _n_uniq_c = int(_ser.nunique(dropna=True))
            if _n_miss_c > 0:
                _tbl_null_cols += 1
            if _col_name in _metric_set:
                _role_lbl = "Chỉ số đo lường (Metric)"
            elif _col_name in _date_set:
                _role_lbl = "Thời gian (Date/Time)"
            elif _col_name in _id_set:
                _role_lbl = "Định danh (ID/Code)"
            else:
                _role_lbl = "Phân nhóm (Dimension)"
            _pct_miss_c = (100.0 * _n_miss_c / _n_rows) if _n_rows > 0 else 0.0
            _c_rows.append({
                "Tên cột": str(_col_name),
                "Vai trò": _role_lbl,
                "Kiểu dữ liệu": str(_ser.dtype),
                "Giá trị duy nhất": _n_uniq_c,
                "Ô trống": _n_miss_c,
                "% Thiếu": round(_pct_miss_c, 1),
            })

        _t1_cols_with_null += _tbl_null_cols
        _t1_role_totals["metrics"] += len(_cls_t["metrics"])
        _t1_role_totals["dates"] += len(_cls_t["dates"])
        _t1_role_totals["categories"] += len(_cls_t["categories"])
        _t1_role_totals["ids"] += len(_cls_t["ids"])

        _t_complete = (100.0 * (1.0 - _miss / _cells)) if _cells > 0 else 100.0
        _dup_cnt = None
        if 0 < _n_rows <= 100_000:
            try:
                _dup_cnt = int(_df_t.duplicated().sum())
            except Exception:
                _dup_cnt = None

        _t1_table_meta.append({
            "tname": _tname,
            "df": _df_t,
            "cls": _cls_t,
            "n_rows": _n_rows,
            "n_cols": _n_cols,
            "missing": _miss,
            "null_cols": _tbl_null_cols,
            "completeness": _t_complete,
            "dup_cnt": _dup_cnt,
            "col_rows": _c_rows,
        })

    _t1_completeness = (100.0 * (1.0 - _t1_all_missing_exact / _t1_all_cells_exact)) if _t1_all_cells_exact > 0 else 100.0
    _t1_role_sum = max(1, sum(_t1_role_totals.values()))
    _t1_w_m = 100.0 * _t1_role_totals["metrics"] / _t1_role_sum
    _t1_w_d = 100.0 * _t1_role_totals["dates"] / _t1_role_sum
    _t1_w_c = 100.0 * _t1_role_totals["categories"] / _t1_role_sum
    _t1_w_i = 100.0 * _t1_role_totals["ids"] / _t1_role_sum

    # ---- KHỐI 1: 4 THẺ KPI TỔNG QUAN TỆP ----
    file_overview_cards = [
        {"title": "📁 Tên nguồn dữ liệu", "value": dataset_label, "sub": f"{len(active_tables)} bảng / sheet"},
        {"title": "📏 Tổng số hàng (Rows)", "value": f"{detective_report['total_rows']:,}", "sub": "Tổng số bản ghi dữ liệu"},
        {"title": "📐 Tổng số cột (Columns)", "value": f"{detective_report['total_cols']}", "sub": f"{detective_report['missing_total']:,} ô trống · đầy đủ {_t1_completeness:.1f}%"},
        {"title": "🕵️ Ngành suy luận", "value": detective_report["industry"].split("(")[0].strip()[:24], "sub": detective_report["confidence"]},
    ]
    render_powerbi_kpi_cards(file_overview_cards)

    # ---- KHỐI 2: THANH SỨC KHỎE DỮ LIỆU & PHÂN BỔ VAI TRÒ BIẾN ----
    if _t1_completeness >= 99.0:
        _q_bg, _q_fg, _q_txt = "#ECFDF5", "#047857", "✅ Dữ liệu rất sạch"
    elif _t1_completeness >= 90.0:
        _q_bg, _q_fg, _q_txt = "#FFFBEB", "#B45309", "⚠️ Có ô trống cần lưu ý"
    else:
        _q_bg, _q_fg, _q_txt = "#FEF2F2", "#B91C1C", "🚨 Tỷ lệ thiếu khá cao"

    _health_html = f"""
<div style="background:#FFFFFF;border:1px solid {_t1_border};border-radius:14px;padding:14px 18px;margin:12px 0 14px 0;box-shadow:0 2px 10px rgba(15,23,42,0.04);">
<div style="display:flex;flex-wrap:wrap;justify-content:space-between;align-items:center;gap:10px;margin-bottom:10px;">
<div style="display:flex;align-items:center;gap:10px;flex-wrap:wrap;">
<span style="font-weight:700;color:#0F172A;font-size:0.95rem;">🩺 Sức khỏe dữ liệu &amp; Phân bổ vai trò biến</span>
<span style="background:{_q_bg};color:{_q_fg};padding:2px 10px;border-radius:999px;font-size:0.78rem;font-weight:600;">{_q_txt} ({_t1_completeness:.1f}% đầy đủ)</span>
</div>
<div style="display:flex;flex-wrap:wrap;gap:6px;font-size:0.78rem;font-weight:600;">
<span style="background:#EFF6FF;color:#1D4ED8;padding:3px 9px;border-radius:8px;">📊 Metric: {_t1_role_totals['metrics']}</span>
<span style="background:#ECFDF5;color:#047857;padding:3px 9px;border-radius:8px;">📅 Date: {_t1_role_totals['dates']}</span>
<span style="background:#F5F3FF;color:#6D28D9;padding:3px 9px;border-radius:8px;">🏷️ Dimension: {_t1_role_totals['categories']}</span>
<span style="background:#F1F5F9;color:#475569;padding:3px 9px;border-radius:8px;">🔑 ID: {_t1_role_totals['ids']}</span>
<span style="background:{'#FEF3C7' if _t1_cols_with_null > 0 else '#F0FDF4'};color:{'#B45309' if _t1_cols_with_null > 0 else '#15803D'};padding:3px 9px;border-radius:8px;">🕳️ Cột có ô trống: {_t1_cols_with_null}</span>
</div>
</div>
<div style="display:flex;width:100%;height:8px;border-radius:999px;overflow:hidden;background:#E2E8F0;gap:1px;">
<div style="width:{_t1_w_m:.2f}%;background:#2563EB;" title="Metric: {_t1_role_totals['metrics']}"></div>
<div style="width:{_t1_w_d:.2f}%;background:#059669;" title="Date: {_t1_role_totals['dates']}"></div>
<div style="width:{_t1_w_c:.2f}%;background:#7C3AED;" title="Dimension: {_t1_role_totals['categories']}"></div>
<div style="width:{_t1_w_i:.2f}%;background:#64748B;" title="ID: {_t1_role_totals['ids']}"></div>
</div>
</div>
"""
    st.markdown(_t1_clean_html(_health_html), unsafe_allow_html=True)

    # ---- KHỐI 3: NGỮ CẢNH DỮ LIỆU (DATA CONTEXT — BỐ CỤC BENTO) ----
    with st.container(border=True):
        _ds_safe = html.escape(str(dataset_label))
        _conf_safe = html.escape(str(detective_report["confidence"]))
        _ind_html = _t1_md_to_html(detective_report["industry"])
        _own_html = _t1_md_to_html(detective_report["owner_model"])
        _nat_html = _t1_md_to_html(detective_report["event_nature"])

        _clues_list = detective_report["variable_clues"]
        _clues_items = "".join(
            f"<div style='display:flex;gap:9px;align-items:flex-start;padding:8px 0;"
            f"{'border-bottom:1px dashed rgba(148,163,184,0.34);' if _ic < len(_clues_list) - 1 else ''}'>"
            f"<span style='flex-shrink:0;width:7px;height:7px;border-radius:999px;background:{_t1_p};margin-top:7px;'></span>"
            f"<div style='font-size:0.885rem;line-height:1.52;color:#334155;'>{_t1_md_to_html(_cl)}</div></div>"
            for _ic, _cl in enumerate(_clues_list)
        ) or "<div style='font-size:0.88rem;color:#64748B;'>Chưa ghi nhận manh mối cụm biến đặc thù.</div>"

        _purp_list = detective_report["collection_purposes"]
        _purp_items = "".join(
            f"<div style='display:flex;gap:10px;align-items:flex-start;padding:8px 0;"
            f"{'border-bottom:1px dashed rgba(148,163,184,0.34);' if _ip < len(_purp_list) else ''}'>"
            f"<span style='flex-shrink:0;width:22px;height:22px;border-radius:7px;background:{_t1_light};color:{_t1_accent};font-weight:700;font-size:0.78rem;display:flex;align-items:center;justify-content:center;margin-top:1px;'>{_ip}</span>"
            f"<div style='font-size:0.885rem;line-height:1.52;color:#334155;'>{_t1_md_to_html(_pp)}</div></div>"
            for _ip, _pp in enumerate(_purp_list, 1)
        ) or "<div style='font-size:0.88rem;color:#64748B;'>Chưa ghi nhận mục đích thu thập dữ liệu.</div>"

        _amb_items = "".join(
            f"<div style='display:flex;gap:8px;align-items:flex-start;margin-top:6px;font-size:0.88rem;line-height:1.5;color:#78350F;'>"
            f"<span style='flex-shrink:0;font-weight:700;'>•</span><div>{_t1_md_to_html(_am)}</div></div>"
            for _am in detective_report["ambiguities"]
        )
        _amb_block_html = ""
        if _amb_items:
            _amb_block_html = (
                f"<div style='margin-top:12px;background:#FFFBEB;border:1px solid #FDE68A;border-left:4px solid #D97706;"
                f"border-radius:11px;padding:12px 15px;'>"
                f"<div style='font-weight:700;color:#92400E;font-size:0.88rem;letter-spacing:0.2px;'>"
                f"❓ 4. Giả định Cần Xác nhận (Ambiguities &amp; Verification)</div>"
                f"{_amb_items}</div>"
            )

        _bento_html = f"""
<div style="display:flex;flex-wrap:wrap;justify-content:space-between;align-items:flex-start;gap:10px;margin-bottom:14px;">
<div>
<div style="font-size:1.14rem;font-weight:800;color:#0F172A;line-height:1.25;">🕵️ Ngữ cảnh dữ liệu (Data Context)</div>
<div style="font-size:0.83rem;color:#64748B;margin-top:3px;">Suy luận tự động từ cấu trúc cột và mẫu giá trị thực tế của tệp <strong style="color:#334155;">{_ds_safe}</strong></div>
</div>
<span style="background:{_t1_light};color:{_t1_accent};border:1px solid {_t1_border};padding:4px 12px;border-radius:999px;font-size:0.78rem;font-weight:700;">Độ tự tin: {_conf_safe}</span>
</div>
<div style="font-size:0.82rem;font-weight:700;color:{_t1_accent};text-transform:uppercase;letter-spacing:0.5px;margin-bottom:8px;">1. Chân dung Nghiệp vụ &amp; Mô hình Hoạt động</div>
<div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(220px,1fr));gap:11px;margin-bottom:14px;">
<div style="background:#FFFFFF;border:1px solid rgba(15,23,42,0.08);border-top:3px solid {_t1_p};border-radius:11px;padding:12px 14px;">
<div style="font-size:0.73rem;font-weight:700;color:#64748B;text-transform:uppercase;letter-spacing:0.4px;margin-bottom:5px;">🏢 Ngành nghề / Lĩnh vực</div>
<div style="font-size:0.92rem;font-weight:700;color:#0F172A;line-height:1.45;">{_ind_html}</div>
</div>
<div style="background:#FFFFFF;border:1px solid rgba(15,23,42,0.08);border-top:3px solid #2563EB;border-radius:11px;padding:12px 14px;">
<div style="font-size:0.73rem;font-weight:700;color:#64748B;text-transform:uppercase;letter-spacing:0.4px;margin-bottom:5px;">⚙️ Đơn vị sở hữu &amp; Mô hình</div>
<div style="font-size:0.88rem;color:#334155;line-height:1.48;">{_own_html}</div>
</div>
<div style="background:#FFFFFF;border:1px solid rgba(15,23,42,0.08);border-top:3px solid #059669;border-radius:11px;padding:12px 14px;">
<div style="font-size:0.73rem;font-weight:700;color:#64748B;text-transform:uppercase;letter-spacing:0.4px;margin-bottom:5px;">🧾 Bản chất dữ liệu</div>
<div style="font-size:0.88rem;color:#334155;line-height:1.48;">{_nat_html}</div>
</div>
</div>
<div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(300px,1fr));gap:12px;">
<div style="background:#FFFFFF;border:1px solid rgba(15,23,42,0.08);border-radius:11px;padding:13px 15px;">
<div style="font-size:0.9rem;font-weight:700;color:#0F172A;margin-bottom:4px;">🔍 2. Manh mối từ Các Cụm Biến Đặc trưng</div>
{_clues_items}
</div>
<div style="background:#FFFFFF;border:1px solid rgba(15,23,42,0.08);border-radius:11px;padding:13px 15px;">
<div style="font-size:0.9rem;font-weight:700;color:#0F172A;margin-bottom:4px;">🎯 3. Mục đích Thu thập Dữ liệu</div>
{_purp_items}
</div>
</div>
{_amb_block_html}
"""
        st.markdown(_t1_clean_html(_bento_html), unsafe_allow_html=True)

    # ---- KHỐI 4: CHI TIẾT TỪNG BẢNG & CẤU TRÚC CÁC CỘT ----
    st.markdown("<div style='height:10px;'></div>", unsafe_allow_html=True)
    st.markdown("### 🔍 Chi tiết từng bảng & Cấu trúc các cột")

    if not _t1_table_meta:
        st.info("Chưa có bảng dữ liệu nào để kiểm tra cấu trúc.")
    elif len(_t1_table_meta) > 1:
        _sum_tbl_rows = []
        for _tm in _t1_table_meta:
            _sum_tbl_rows.append({
                "Tên bảng": _tm["tname"],
                "Số hàng": _tm["n_rows"],
                "Số cột": _tm["n_cols"],
                "Ô trống": _tm["missing"],
                "% Đầy đủ": round(_tm["completeness"], 1),
                "Metric": len(_tm["cls"]["metrics"]),
                "Date": len(_tm["cls"]["dates"]),
                "Dimension": len(_tm["cls"]["categories"]),
                "ID": len(_tm["cls"]["ids"]),
            })
        _df_sum_tbl = pd.DataFrame(_sum_tbl_rows)
        if hasattr(st, "column_config"):
            st.dataframe(
                _df_sum_tbl,
                use_container_width=True,
                hide_index=True,
                column_config={
                    "Số hàng": st.column_config.NumberColumn(format="%d"),
                    "Ô trống": st.column_config.NumberColumn(format="%d"),
                    "% Đầy đủ": st.column_config.ProgressColumn(min_value=0, max_value=100, format="%.1f%%"),
                }
            )
        else:
            st.dataframe(_df_sum_tbl, use_container_width=True, hide_index=True)

    for _t_idx, _tm in enumerate(_t1_table_meta):
        _tname = _tm["tname"]
        _df_t = _tm["df"]
        _cls_t = _tm["cls"]
        _t_hash = hashlib.md5(str(_tname).encode("utf-8")).hexdigest()[:6]
        _exp_title = (
            f"📄 Bảng `{_tname}` — {_tm['n_rows']:,} hàng × {_tm['n_cols']} cột  "
            f"|  Đầy đủ {_tm['completeness']:.1f}%"
            + (f"  |  {_tm['null_cols']} cột có ô trống" if _tm["null_cols"] > 0 else "  |  Sạch")
        )

        with st.expander(_exp_title, expanded=(_t_idx == 0)):
            _dup_txt = (
                f"♻️ Trùng lặp: {_tm['dup_cnt']:,} dòng"
                if _tm["dup_cnt"] is not None
                else ("♻️ Trùng lặp: bỏ qua (>100k dòng)" if _tm["n_rows"] > 100_000 else "♻️ Trùng lặp: không xác định")
            )
            _badge_html = f"""
<div style="display:flex;flex-wrap:wrap;gap:7px;margin-bottom:10px;font-size:0.79rem;font-weight:600;">
<span style="background:#F8FAFC;border:1px solid #E2E8F0;color:#0F172A;padding:3px 10px;border-radius:8px;">📏 {_tm['n_rows']:,} hàng</span>
<span style="background:#F8FAFC;border:1px solid #E2E8F0;color:#0F172A;padding:3px 10px;border-radius:8px;">📐 {_tm['n_cols']} cột</span>
<span style="background:#EFF6FF;color:#1D4ED8;padding:3px 10px;border-radius:8px;">📊 {len(_cls_t['metrics'])} Metric</span>
<span style="background:#ECFDF5;color:#047857;padding:3px 10px;border-radius:8px;">📅 {len(_cls_t['dates'])} Date</span>
<span style="background:#F5F3FF;color:#6D28D9;padding:3px 10px;border-radius:8px;">🏷️ {len(_cls_t['categories'])} Dim</span>
<span style="background:#F1F5F9;color:#475569;padding:3px 10px;border-radius:8px;">🔑 {len(_cls_t['ids'])} ID</span>
<span style="background:#FFFBEB;color:#B45309;padding:3px 10px;border-radius:8px;">{_dup_txt}</span>
</div>
"""
            st.markdown(_t1_clean_html(_badge_html), unsafe_allow_html=True)

            _view_mode = st.radio(
                "Chế độ xem:",
                [
                    "📐 Cấu trúc & Chất lượng cột",
                    "👀 Xem mẫu dữ liệu (20 dòng)",
                    "📊 Thống kê nhanh chỉ số",
                ],
                horizontal=True,
                label_visibility="collapsed",
                key=f"t1_view_{dataset_sig}_{_t_hash}_{_t_idx}"
            )

            if _view_mode.startswith("📐"):
                _df_schema = pd.DataFrame(_tm["col_rows"])
                if _df_schema.empty:
                    st.info("Bảng này không có cột nào.")
                else:
                    _f1, _f2 = st.columns([1.4, 1.2])
                    with _f1:
                        _role_filter = st.selectbox(
                            "Lọc nhanh theo vai trò:",
                            [
                                "Tất cả các cột",
                                "Chỉ số đo lường (Metric)",
                                "Thời gian (Date/Time)",
                                "Phân nhóm (Dimension)",
                                "Định danh (ID/Code)",
                                "⚠️ Chỉ cột có ô trống",
                            ],
                            key=f"t1_rflt_{dataset_sig}_{_t_hash}_{_t_idx}"
                        )
                    with _f2:
                        _kw_col = st.text_input(
                            "Tìm nhanh tên cột:",
                            placeholder="Nhập từ khóa tên cột...",
                            key=f"t1_search_{dataset_sig}_{_t_hash}_{_t_idx}"
                        )

                    _df_schema_disp = _df_schema
                    if _role_filter == "⚠️ Chỉ cột có ô trống":
                        _df_schema_disp = _df_schema_disp[_df_schema_disp["Ô trống"] > 0]
                    elif _role_filter != "Tất cả các cột":
                        _df_schema_disp = _df_schema_disp[_df_schema_disp["Vai trò"] == _role_filter]
                    if _kw_col.strip():
                        _df_schema_disp = _df_schema_disp[
                            _df_schema_disp["Tên cột"].str.contains(_kw_col.strip(), case=False, na=False, regex=False)
                        ]

                    if _df_schema_disp.empty:
                        st.info("Không có cột nào khớp bộ lọc hiện tại.")
                    elif hasattr(st, "column_config"):
                        st.dataframe(
                            _df_schema_disp,
                            use_container_width=True,
                            hide_index=True,
                            column_config={
                                "Giá trị duy nhất": st.column_config.NumberColumn(format="%d"),
                                "Ô trống": st.column_config.NumberColumn(format="%d"),
                                "% Thiếu": st.column_config.ProgressColumn(min_value=0, max_value=100, format="%.1f%%"),
                            }
                        )
                    else:
                        st.dataframe(_df_schema_disp, use_container_width=True, hide_index=True)

                    if _tm["null_cols"] > 0:
                        _worst = _df_schema.sort_values("Ô trống", ascending=False).iloc[0]
                        st.caption(
                            f"Đang hiển thị **{len(_df_schema_disp)}/{len(_df_schema)}** cột · "
                            f"Cột thiếu nhiều nhất: **`{_worst['Tên cột']}`** ({int(_worst['Ô trống']):,} ô trống — {_worst['% Thiếu']:.1f}%)."
                        )
                    else:
                        st.caption(f"Đang hiển thị **{len(_df_schema_disp)}/{len(_df_schema)}** cột · Bảng không có ô trống.")

            elif _view_mode.startswith("👀"):
                _sample_mode = st.radio(
                    "Vị trí mẫu:",
                    ["20 dòng đầu", "20 dòng cuối", "20 dòng ngẫu nhiên"],
                    horizontal=True,
                    label_visibility="collapsed",
                    key=f"t1_smode_{dataset_sig}_{_t_hash}_{_t_idx}"
                )
                if _sample_mode == "20 dòng đầu":
                    _df_prev = _df_t.head(20)
                elif _sample_mode == "20 dòng cuối":
                    _df_prev = _df_t.tail(20)
                else:
                    _df_prev = _df_t.sample(min(20, len(_df_t)), random_state=42) if len(_df_t) > 0 else _df_t
                st.dataframe(_df_prev, use_container_width=True, hide_index=True)

            else:
                _metric_set_stat = set(_cls_t["metrics"])
                _stat_rows = []
                _neg_cols = []
                for _c_i in range(_tm["n_cols"]):
                    _mc = _df_t.columns[_c_i]
                    if _mc not in _metric_set_stat:
                        continue
                    _ms = _df_t.iloc[:, _c_i]
                    if pd.api.types.is_bool_dtype(_ms) or not pd.api.types.is_numeric_dtype(_ms):
                        continue
                    _ms_clean = pd.to_numeric(_ms, errors="coerce").dropna()
                    if _ms_clean.empty:
                        continue
                    _min_v = float(_ms_clean.min())
                    if _min_v < 0:
                        _neg_cols.append(str(_mc))
                    _stat_rows.append({
                        "Chỉ số (Metric)": str(_mc),
                        "Số mẫu hợp lệ": int(len(_ms_clean)),
                        "Nhỏ nhất (Min)": round(_min_v, 2),
                        "P25": round(float(_ms_clean.quantile(0.25)), 2),
                        "Trung vị (Median)": round(float(_ms_clean.median()), 2),
                        "Trung bình (Mean)": round(float(_ms_clean.mean()), 2),
                        "P75": round(float(_ms_clean.quantile(0.75)), 2),
                        "Lớn nhất (Max)": round(float(_ms_clean.max()), 2),
                        "Độ lệch chuẩn": round(float(_ms_clean.std(ddof=1)), 2) if len(_ms_clean) > 1 else 0.0,
                    })
                if not _stat_rows:
                    st.info("Bảng này không có cột chỉ số số học (Metric) để thống kê.")
                else:
                    st.dataframe(pd.DataFrame(_stat_rows), use_container_width=True, hide_index=True)
                    if _neg_cols:
                        st.caption("ℹ️ Phát hiện giá trị âm ở các cột: " + ", ".join(f"`{c}`" for c in _neg_cols) + " (có thể là giao dịch hoàn trả, hủy đơn hoặc điều chỉnh giảm).")


# ==============================================================================
# TAB 2: VISUALIZE GRAPH (POWER BI VISUALS & EXCEL PIVOTTABLE / PIVOTCHART)
# ==============================================================================
with tab2:
    def _t2_clean_html(raw_html: str) -> str:
        return "\n".join(line.lstrip() for line in raw_html.splitlines() if line.strip())

    def _t2_pane_hdr(icon_txt: str, title_txt: str, sub_txt: str = "", badge_txt: str = "") -> None:
        _p = PALETTE["primary"]
        _acc = PALETTE["accent_text"]
        _lt = PALETTE["light"]
        _bd = PALETTE["border_tint"]
        _sub_html = f"<div style='font-size:0.78rem;color:#64748B;margin-top:2px;'>{html.escape(sub_txt)}</div>" if sub_txt else ""
        _bdg_html = (
            f"<span style='background:{_lt};color:{_acc};border:1px solid {_bd};padding:2px 9px;"
            f"border-radius:999px;font-size:0.74rem;font-weight:700;white-space:nowrap;'>{html.escape(badge_txt)}</span>"
            if badge_txt else ""
        )
        st.markdown(
            _t2_clean_html(f"""
<div style="display:flex;justify-content:space-between;align-items:center;gap:8px;padding:7px 11px;margin-bottom:8px;background:#F8FAFC;border:1px solid rgba(15,23,42,0.08);border-left:3.5px solid {_p};border-radius:9px;">
<div style="min-width:0;">
<div style="font-size:0.86rem;font-weight:800;color:#0F172A;line-height:1.25;">{icon_txt} {html.escape(title_txt)}</div>
{_sub_html}
</div>
{_bdg_html}
</div>
"""),
            unsafe_allow_html=True
        )

    def _t2_area_label(icon_txt: str, name_txt: str, hint_txt: str, accent_hex: str) -> None:
        st.markdown(
            _t2_clean_html(f"""
<div style="display:flex;justify-content:space-between;align-items:center;margin:2px 0 4px 0;padding:4px 9px;background:#FFFFFF;border:1px solid rgba(15,23,42,0.08);border-left:3px solid {accent_hex};border-radius:7px;">
<span style="font-size:0.82rem;font-weight:800;color:#0F172A;letter-spacing:0.2px;">{icon_txt} {html.escape(name_txt)}</span>
<span style="font-size:0.72rem;color:#64748B;">{html.escape(hint_txt)}</span>
</div>
"""),
            unsafe_allow_html=True
        )

    # Nhãn hiển thị chuẩn Power BI (giữ nguyên mã gốc bên trong để tương thích Tab 3/7/8)
    _pbi_type_labels = {
        "Bar": "📊 Clustered Column / Bar",
        "Line": "📈 Line Chart",
        "Area": "⛰️ Area Chart",
        "Pie / Donut": "🍩 Donut Chart",
        "Scatter": "🔵 Scatter Chart",
    }
    _pbi_sort_labels = {
        "Cao → thấp": "Descending (High → Low)",
        "Thấp → cao": "Ascending (Low → High)",
        "Không sắp xếp": "Default order (None)",
    }
    _pv_chart_type_labels = {
        "Bar": "📊 Clustered Column / Bar",
        "Line": "📈 Line Chart",
        "Area": "⛰️ Area Chart",
        "Pie / Donut": "🍩 Donut Chart",
    }
    _pv_agg_alias = {
        "Tổng (Sum)": "Sum",
        "Đếm (Count)": "Count",
        "Trung bình (Average)": "Average",
        "Lớn nhất (Max)": "Max",
        "Nhỏ nhất (Min)": "Min",
        "Sum": "Sum",
        "Count": "Count",
        "Average": "Average",
        "Max": "Max",
        "Min": "Min",
    }

    st.markdown('<div class="section-banner">📊 VISUALIZE GRAPH — POWER BI VISUALS &amp; EXCEL PIVOTTABLE</div>', unsafe_allow_html=True)
    st.caption("Không gian trực quan hóa 2 tầng: Power BI Visuals (KPI Cards + Build visual) → Excel PivotTable & PivotChart (Filters · Columns · Rows · Values) → Danh sách xuất báo cáo.")

    raw_sources = {tbl_name: df_raw for tbl_name, df_raw in active_tables.items() if not df_raw.empty}

    if not raw_sources:
        st.info("Chưa có bảng dữ liệu hợp lệ để trực quan hóa. Vui lòng tải lên tệp dữ liệu có ít nhất 1 dòng.")
    else:
        _t2_p = PALETTE["primary"]
        _t2_acc = PALETTE["accent_text"]
        _t2_lt = PALETTE["light"]
        _t2_bd = PALETTE["border_tint"]

        # ----------------------------------------------------------------------
        # KHUNG 1: POWER BI VISUALS & KPI CARDS
        # ----------------------------------------------------------------------
        st.markdown("### 📈 Khung 1: Power BI Visuals & KPI Cards")

        with st.container(border=True):
            top_bar_c1, top_bar_c2 = st.columns([2.2, 1.0])
            with top_bar_c1:
                pbi_tbl_name = st.selectbox(
                    "Data source (Nguồn bảng dữ liệu)",
                    list(raw_sources.keys()),
                    key=f"pbi_tbl_{dataset_sig}"
                )
            with top_bar_c2:
                num_pbi_charts = st.selectbox(
                    "Visual slots (Số khung biểu đồ)",
                    [1, 2, 3, 4],
                    index=1,
                    key=f"pbi_cnt_{dataset_sig}"
                )

            pbi_tbl_hash = hashlib.md5(pbi_tbl_name.encode("utf-8")).hexdigest()[:6]
            df_pbi_base = raw_sources[pbi_tbl_name].loc[:, ~raw_sources[pbi_tbl_name].columns.duplicated()].copy()
            kpi_cards_now = compute_powerbi_kpi_cards(df_pbi_base)
            st.session_state["latest_kpi_cards"] = kpi_cards_now
            render_powerbi_kpi_cards(kpi_cards_now)

        num_cols = df_pbi_base.select_dtypes(include="number").columns.tolist()
        all_cols = df_pbi_base.columns.tolist()
        cat_cols = [c for c in all_cols if c not in num_cols]
        pbi_chart_suggestions = suggest_powerbi_charts(df_pbi_base)

        st.markdown("<div style='height:4px;'></div>", unsafe_allow_html=True)

        for c_idx in range(int(num_pbi_charts)):
            with st.container(border=True):
                if not num_cols or not all_cols:
                    _t2_pane_hdr("📊", f"Visual #{c_idx + 1}", f"Nguồn: {pbi_tbl_name}")
                    st.warning("Bảng này không có đủ cột số/cột dữ liệu để vẽ biểu đồ Power BI.")
                    continue

                # Key tách biệt tuyệt đối theo dataset + bảng + chỉ số khung
                k_prefix = f"pbi_{dataset_sig}_{pbi_tbl_hash}_f{c_idx}"
                k_type = f"{k_prefix}_type"
                k_x = f"{k_prefix}_x"
                k_y = f"{k_prefix}_y"
                k_col = f"{k_prefix}_col"
                k_topn = f"{k_prefix}_topn"
                k_sort = f"{k_prefix}_sort"

                # Gợi ý cấu hình 1 chạm (Suggested visuals) — chia lưới 2 cột cho dễ đọc
                if pbi_chart_suggestions:
                    with st.expander(
                        f"✨ Suggested visuals cho Visual #{c_idx + 1} (Bấm 1 chạm để điền vào Build visual)",
                        expanded=(c_idx == 0)
                    ):
                        _n_sg = len(pbi_chart_suggestions)
                        _sg_per_row = 2 if _n_sg >= 3 else max(1, _n_sg)
                        for _sg_start in range(0, _n_sg, _sg_per_row):
                            _sg_slice = pbi_chart_suggestions[_sg_start:_sg_start + _sg_per_row]
                            _sg_cols = st.columns(_sg_per_row)
                            for _offset, sg in enumerate(_sg_slice):
                                idx_sg = _sg_start + _offset
                                with _sg_cols[_offset]:
                                    if st.button(
                                        sg["label"],
                                        key=f"{k_prefix}_apply_sug_{idx_sg}",
                                        help=f"{sg['reason']} | X-axis: {sg['x_col']} → Y-axis: {sg['y_col']} ({sg['chart_type']})",
                                        use_container_width=True
                                    ):
                                        st.session_state[k_type] = sg["chart_type"]
                                        st.session_state[k_x] = sg["x_col"]
                                        st.session_state[k_y] = sg["y_col"]
                                        st.session_state[k_col] = sg["color_col"]
                                        st.session_state[k_sort] = sg["sort_mode"]
                                        st.rerun()

                # Làm sạch & khóa trạng thái session_state an toàn trước khi khởi tạo widget
                valid_types = ["Bar", "Line", "Area", "Pie / Donut", "Scatter"]
                default_x_idx = (c_idx % len(cat_cols)) if cat_cols else 0
                default_x_col = cat_cols[default_x_idx] if cat_cols else all_cols[0]
                default_y_col = num_cols[c_idx % len(num_cols)]
                default_type = "Line" if (c_idx > 0 and any(k in default_x_col.lower() for k in ["date", "month", "ngay", "thang"])) else "Bar"

                if st.session_state.get(k_type) not in valid_types:
                    st.session_state[k_type] = default_type
                if st.session_state.get(k_x) not in all_cols:
                    st.session_state[k_x] = default_x_col
                if st.session_state.get(k_y) not in num_cols:
                    st.session_state[k_y] = default_y_col

                cur_x_preview = st.session_state[k_x]
                cur_y_preview = st.session_state[k_y]
                color_opts = ["(Không chia màu)"] + [c for c in cat_cols if c not in (cur_x_preview, cur_y_preview)]
                if st.session_state.get(k_col) not in color_opts:
                    st.session_state[k_col] = "(Không chia màu)"

                max_top_allowed = max(3, min(100, len(df_pbi_base)))
                default_topn = min(12, max_top_allowed)
                cur_topn = st.session_state.get(k_topn, default_topn)
                if not isinstance(cur_topn, int) or cur_topn < 3 or cur_topn > max_top_allowed:
                    st.session_state[k_topn] = default_topn

                valid_sorts = ["Cao → thấp", "Thấp → cao", "Không sắp xếp"]
                if st.session_state.get(k_sort) not in valid_sorts:
                    st.session_state[k_sort] = "Cao → thấp"

                # Bố cục chuẩn Power BI Desktop: Canvas trái (72%) | Build visual phải (28%)
                col_g, col_ctrl = st.columns([2.85, 1.15])

                with col_ctrl:
                    _t2_pane_hdr("🛠️", "Visualizations", "Build visual", f"#{c_idx + 1}")
                    chart_type = st.selectbox(
                        "Visual type",
                        valid_types,
                        format_func=lambda x: _pbi_type_labels.get(x, x),
                        key=k_type
                    )
                    x_col = st.selectbox("X-axis", all_cols, key=k_x)
                    y_col = st.selectbox("Y-axis", num_cols, key=k_y)

                    safe_color_opts = ["(Không chia màu)"] + [c for c in cat_cols if c not in (x_col, y_col)]
                    if st.session_state.get(k_col) not in safe_color_opts:
                        st.session_state[k_col] = "(Không chia màu)"
                    color_choice = st.selectbox(
                        "Legend",
                        safe_color_opts,
                        format_func=lambda x: "(None)" if x == "(Không chia màu)" else x,
                        key=k_col
                    )
                    color_col = None if color_choice == "(Không chia màu)" else color_choice

                    st.markdown(
                        "<div style='font-size:0.74rem;font-weight:700;color:#64748B;text-transform:uppercase;"
                        "letter-spacing:0.45px;margin:8px 0 4px 0;padding-top:6px;"
                        "border-top:1px dashed rgba(148,163,184,0.45);'>Filters &amp; Sort on this visual</div>",
                        unsafe_allow_html=True
                    )
                    _pbi_f1, _pbi_f2 = st.columns([0.9, 1.35])
                    with _pbi_f1:
                        top_n = st.number_input("Top N", min_value=3, max_value=max_top_allowed, step=1, key=k_topn)
                    with _pbi_f2:
                        sort_mode = st.selectbox(
                            "Sort axis",
                            valid_sorts,
                            format_func=lambda x: _pbi_sort_labels.get(x, x),
                            key=k_sort
                        )

                chart_title = f"[{pbi_tbl_name}] {y_col} theo {x_col}" + (f" (chia theo {color_col})" if color_col else "") + f" [{chart_type}]"
                cfg_raw = f"PBI|{pbi_tbl_name}|{chart_type}|{x_col}|{y_col}|{color_col}|{top_n}|{sort_mode}"
                cfg_sig = hashlib.md5(cfg_raw.encode("utf-8")).hexdigest()[:10]
                chart_uid = f"pbi_{cfg_sig}"

                plot_df = pd.DataFrame()
                render_ok = False

                with col_g:
                    # Tiêu đề đặt ngoài Plotly để tuyệt đối không đè chữ legend
                    _pbi_hdr_html = f"""
<div style="display:flex;flex-wrap:wrap;justify-content:space-between;align-items:center;gap:8px;margin-bottom:4px;padding-bottom:6px;border-bottom:1px solid rgba(15,23,42,0.07);">
<div style="min-width:0;">
<span style="display:inline-block;background:{_t2_lt};color:{_t2_acc};border:1px solid {_t2_bd};font-size:0.72rem;font-weight:700;padding:1px 8px;border-radius:999px;margin-right:6px;">Visual #{c_idx + 1}</span>
<span style="font-size:0.96rem;font-weight:800;color:#0F172A;">{html.escape(str(y_col))} by {html.escape(str(x_col))}</span>
</div>
<span style="font-size:0.74rem;color:#64748B;font-weight:600;">{html.escape(_pbi_type_labels.get(chart_type, chart_type))} · Top {int(top_n)}</span>
</div>
"""
                    st.markdown(_t2_clean_html(_pbi_hdr_html), unsafe_allow_html=True)

                    try:
                        work_df = df_pbi_base.loc[:, ~df_pbi_base.columns.duplicated()].copy()
                        work_df[y_col] = pd.to_numeric(work_df[y_col], errors="coerce")
                        work_df = work_df.dropna(subset=[y_col])

                        if x_col == y_col:
                            st.info(f"ℹ️ Bạn đang chọn trùng `X-axis` và `Y-axis` (`{x_col}`). Hệ thống tự động hiển thị phân bổ giá trị theo thứ tự bản ghi.")
                            cols_take = list(dict.fromkeys([x_col] + ([color_col] if color_col else [])))
                            agg_df = work_df[cols_take].copy().reset_index(drop=True)
                            agg_df.insert(0, "STT_Ban_Ghi", [f"#{i+1}" for i in range(len(agg_df))])
                            x_plot_col = "STT_Ban_Ghi"
                        elif x_col in cat_cols or pd.api.types.is_datetime64_any_dtype(work_df[x_col]):
                            work_df[x_col] = work_df[x_col].fillna("(Trống)").astype(str)
                            if color_col:
                                work_df[color_col] = work_df[color_col].fillna("(Trống)").astype(str)
                            group_keys = list(dict.fromkeys([x_col] + ([color_col] if color_col else [])))
                            agg_df = work_df.groupby(group_keys, as_index=False, dropna=False)[y_col].sum()
                            x_plot_col = x_col
                        else:
                            if color_col:
                                work_df[color_col] = work_df[color_col].fillna("(Trống)").astype(str)
                            cols_take = list(dict.fromkeys([x_col, y_col] + ([color_col] if color_col else [])))
                            agg_df = work_df[cols_take].dropna(subset=[x_col, y_col]).copy()
                            x_plot_col = x_col

                        agg_df = agg_df.loc[:, ~agg_df.columns.duplicated()]
                        if sort_mode == "Cao → thấp":
                            agg_df = agg_df.sort_values(y_col, ascending=False)
                        elif sort_mode == "Thấp → cao":
                            agg_df = agg_df.sort_values(y_col, ascending=True)

                        plot_df = agg_df.head(int(top_n)).copy()
                        plot_df[y_col] = pd.to_numeric(plot_df[y_col], errors="coerce").round(2)

                        if plot_df.empty:
                            st.warning("Không có dữ liệu hợp lệ để vẽ biểu đồ với tổ hợp trường này.")
                        else:
                            color_seq = [primary_color, "#0ea5e9", "#10b981", "#f59e0b", "#ef4444", "#8b5cf6"]
                            if chart_type == "Bar":
                                fig = px.bar(plot_df, x=x_plot_col, y=y_col, color=color_col, barmode="group", color_discrete_sequence=color_seq)
                            elif chart_type == "Line":
                                fig = px.line(plot_df, x=x_plot_col, y=y_col, color=color_col, markers=True, color_discrete_sequence=color_seq)
                            elif chart_type == "Scatter":
                                fig = px.scatter(plot_df, x=x_plot_col, y=y_col, color=color_col, color_discrete_sequence=color_seq)
                            elif chart_type == "Area":
                                fig = px.area(plot_df, x=x_plot_col, y=y_col, color=color_col, color_discrete_sequence=color_seq)
                            else:
                                pie_df = plot_df[plot_df[y_col] > 0]
                                if pie_df.empty:
                                    st.warning("⚠️ Donut Chart yêu cầu giá trị `Y-axis` dương (> 0). Hãy đổi `Visual type` hoặc `Y-axis` khác.")
                                    fig = None
                                else:
                                    fig = px.pie(pie_df, names=x_plot_col, values=y_col, hole=0.42, color_discrete_sequence=color_seq)

                            if fig is not None:
                                if chart_type == "Pie / Donut":
                                    fig.update_traces(textposition="inside", textinfo="percent")
                                    fig.update_layout(
                                        height=370,
                                        hovermode="closest",
                                        margin=dict(l=12, r=12, t=18, b=52),
                                        paper_bgcolor="rgba(0,0,0,0)",
                                        legend=dict(orientation="h", yanchor="top", y=-0.06, xanchor="center", x=0.5, title_text="")
                                    )
                                else:
                                    fig.update_layout(
                                        height=370,
                                        hovermode="closest",
                                        margin=dict(l=18, r=18, t=18, b=72 if color_col else 42),
                                        paper_bgcolor="rgba(0,0,0,0)",
                                        plot_bgcolor="rgba(255,255,255,0.68)",
                                        xaxis=dict(gridcolor="rgba(148,163,184,0.14)"),
                                        yaxis=dict(gridcolor="rgba(148,163,184,0.22)", zerolinecolor="rgba(100,116,139,0.35)"),
                                        legend=dict(orientation="h", yanchor="top", y=-0.20, xanchor="center", x=0.5, title_text="")
                                    )
                                st.plotly_chart(fig, use_container_width=True, config={"displaylogo": False, "scrollZoom": True})
                                render_ok = True
                    except Exception as chart_err:
                        st.warning(f"⚠️ Không thể vẽ biểu đồ với tổ hợp cột hiện tại ({chart_err}). Hãy thử đổi `X-axis`/`Y-axis` hoặc `Visual type` khác.")

                if render_ok and not plot_df.empty:
                    is_already_saved = chart_uid in st.session_state[charts_store_key]
                    tick_val = st.checkbox(
                        f"📌 Add visual [{chart_title}] to Report & Issue Scan (Mã: {cfg_sig})",
                        value=is_already_saved,
                        key=f"chk_pbi_{dataset_sig}_{pbi_tbl_hash}_f{c_idx}_{cfg_sig}"
                    )
                    if tick_val:
                        st.session_state[charts_store_key][chart_uid] = {
                            "uid": chart_uid,
                            "title": chart_title,
                            "section": "Power BI",
                            "chart_type": chart_type,
                            "x_col": x_plot_col,
                            "y_col": y_col,
                            "color_col": color_col,
                            "records": plot_df.to_dict(orient="records")
                        }
                    else:
                        st.session_state[charts_store_key].pop(chart_uid, None)

        st.markdown("---")

        # ----------------------------------------------------------------------
        # KHUNG 2: EXCEL PIVOTTABLE & PIVOTCHART
        # ----------------------------------------------------------------------
        st.markdown("### 🧮 Khung 2: Excel PivotTable & PivotChart")

        with st.container(border=True):
            _pv_top_l, _pv_top_r = st.columns([2.1, 1.3])
            with _pv_top_l:
                _t2_pane_hdr(
                    "📗",
                    "PivotTable Fields",
                    "Chọn trường vào 4 vùng chuẩn Excel (Filters · Columns · Rows · Values) để tự động xoay bảng bên dưới",
                    "Excel Layout"
                )
            with _pv_top_r:
                p_src_name = st.selectbox(
                    "Table / Data Range (Chọn bảng dữ liệu)",
                    list(raw_sources.keys()),
                    key=f"pv_src_{dataset_sig}"
                )

            pv_tbl_hash = hashlib.md5(p_src_name.encode("utf-8")).hexdigest()[:6]
            pv_prefix = f"pv_{dataset_sig}_{pv_tbl_hash}"

            df_pv_orig = raw_sources[p_src_name].loc[:, ~raw_sources[p_src_name].columns.duplicated()].copy()
            all_pv_cols = df_pv_orig.columns.tolist()
            col_cls = classify_table_columns(df_pv_orig)
            num_pv_cols = col_cls["metrics"]
            cat_pv_cols = col_cls["categories"]

            # Recommended PivotTables (Gợi ý 1 chạm chuẩn Excel)
            pivot_suggestions = suggest_pivot_configurations(df_pv_orig)
            if pivot_suggestions:
                with st.expander("✨ Recommended PivotTables (Gợi ý cấu hình xoay 1 chạm)", expanded=True):
                    _n_ps = len(pivot_suggestions)
                    _ps_per_row = 2 if _n_ps >= 3 else max(1, _n_ps)
                    for _ps_start in range(0, _n_ps, _ps_per_row):
                        _ps_slice = pivot_suggestions[_ps_start:_ps_start + _ps_per_row]
                        _ps_cols = st.columns(_ps_per_row)
                        for _offset, sug in enumerate(_ps_slice):
                            idx_s = _ps_start + _offset
                            with _ps_cols[_offset]:
                                if st.button(sug["label"], key=f"{pv_prefix}_sug_{idx_s}", use_container_width=True):
                                    st.session_state[f"{pv_prefix}_rows"] = [c for c in sug["rows"] if c in all_pv_cols]
                                    st.session_state[f"{pv_prefix}_cols"] = [c for c in sug["cols"] if c in all_pv_cols and c not in sug["rows"]]
                                    if sug["val"] in all_pv_cols:
                                        st.session_state[f"{pv_prefix}_val"] = sug["val"]
                                    st.session_state[f"{pv_prefix}_agg"] = _pv_agg_alias.get(sug["agg"], "Sum")
                                    st.rerun()

            st.markdown(
                "<div style='font-size:0.78rem;font-weight:700;color:#475569;margin:8px 0 6px 0;'>"
                "Assign fields to areas below:</div>",
                unsafe_allow_html=True
            )

            # Khởi tạo & làm sạch keys cho 4 vùng Excel PivotTable Fields
            k_pv_filters = f"{pv_prefix}_filter_cols"
            k_pv_rows = f"{pv_prefix}_rows"
            k_pv_cols = f"{pv_prefix}_cols"
            k_pv_val = f"{pv_prefix}_val"
            k_pv_agg = f"{pv_prefix}_agg"

            if k_pv_filters in st.session_state:
                st.session_state[k_pv_filters] = [c for c in st.session_state[k_pv_filters] if c in all_pv_cols]

            default_rows = [cat_pv_cols[0]] if cat_pv_cols else ([all_pv_cols[0]] if all_pv_cols else [])
            if k_pv_rows not in st.session_state:
                st.session_state[k_pv_rows] = default_rows
            else:
                st.session_state[k_pv_rows] = [c for c in st.session_state[k_pv_rows] if c in all_pv_cols]

            # Lưới 2×2 chuẩn Excel PivotTable Fields: [Filters | Columns] / [Rows | Values]
            q_r1_c1, q_r1_c2 = st.columns([1, 1])
            with q_r1_c1:
                _t2_area_label("⧩", "Filters", "Report Filter / Slicers", "#D97706")
                filter_fields = st.multiselect(
                    "Filters",
                    all_pv_cols,
                    key=k_pv_filters,
                    label_visibility="collapsed",
                    placeholder="Chọn cột lọc trước khi xoay (Filters)...",
                    help="Hoạt động như vùng Filters trong PivotTable của Excel"
                )

            with q_r1_c2:
                _t2_area_label("⫼", "Columns", "Column Labels (tùy chọn)", "#2563EB")
                _cur_rows_valid = st.session_state.get(k_pv_rows, [])
                _col_cands_pre = [c for c in all_pv_cols if c not in _cur_rows_valid]
                if k_pv_cols not in st.session_state:
                    st.session_state[k_pv_cols] = []
                else:
                    st.session_state[k_pv_cols] = [c for c in st.session_state[k_pv_cols] if c in _col_cands_pre]
                col_fields = st.multiselect(
                    "Columns",
                    _col_cands_pre,
                    key=k_pv_cols,
                    label_visibility="collapsed",
                    placeholder="Chọn trường chia cột (Columns)..."
                )

            q_r2_c1, q_r2_c2 = st.columns([1, 1])
            with q_r2_c1:
                _t2_area_label("≡", "Rows", "Row Labels (bắt buộc ≥ 1)", "#059669")
                _row_opts = [c for c in all_pv_cols if c not in col_fields]
                st.session_state[k_pv_rows] = [c for c in st.session_state[k_pv_rows] if c in _row_opts]
                row_fields = st.multiselect(
                    "Rows",
                    _row_opts,
                    key=k_pv_rows,
                    label_visibility="collapsed",
                    placeholder="Chọn trường nhóm hàng (Rows)..."
                )

            with q_r2_c2:
                _t2_area_label("Σ", "Values", "Value Field Settings", _t2_p)
                used_axes = set(row_fields + col_fields)
                num_non_axis = [c for c in num_pv_cols if c not in used_axes]
                any_non_axis = [c for c in all_pv_cols if c not in used_axes]
                val_candidates = num_non_axis if num_non_axis else (any_non_axis if any_non_axis else all_pv_cols)

                if st.session_state.get(k_pv_val) not in val_candidates:
                    st.session_state[k_pv_val] = val_candidates[0]

                _vc1, _vc2 = st.columns([1.25, 1.0])
                with _vc1:
                    val_field = st.selectbox("Value field", val_candidates, key=k_pv_val)

                if val_field in num_pv_cols:
                    agg_options = {
                        "Sum": "sum",
                        "Count": "count",
                        "Average": "mean",
                        "Max": "max",
                        "Min": "min",
                    }
                else:
                    agg_options = {"Count": "count"}

                # Chuyển đổi an toàn nếu session_state cũ còn lưu tên tiếng Việt ("Tổng (Sum)", ...)
                _cur_agg_norm = _pv_agg_alias.get(st.session_state.get(k_pv_agg), st.session_state.get(k_pv_agg))
                if _cur_agg_norm in agg_options:
                    st.session_state[k_pv_agg] = _cur_agg_norm
                else:
                    st.session_state[k_pv_agg] = list(agg_options.keys())[0]

                with _vc2:
                    agg_label = st.selectbox("Summarize Values By", list(agg_options.keys()), key=k_pv_agg)
                agg_func = agg_options[agg_label]
                show_margins = st.checkbox(
                    "Grand Totals (On for Rows and Columns)",
                    value=True,
                    key=f"{pv_prefix}_margins"
                )

            # Vùng Slicers / Bộ lọc động (chỉ hiện gọn khi có chọn Filters)
            df_pv = df_pv_orig.copy()
            active_filter_notes = []
            if filter_fields:
                st.markdown(
                    "<div style='font-size:0.78rem;font-weight:700;color:#92400E;margin:10px 0 6px 0;"
                    "padding-top:8px;border-top:1px dashed rgba(217,119,6,0.35);'>"
                    "🎛️ Report Slicers / Filter Values</div>",
                    unsafe_allow_html=True
                )
                _n_sl = min(3, len(filter_fields))
                _sl_cols = st.columns(_n_sl)
                for _fi, f_col in enumerate(filter_fields):
                    with _sl_cols[_fi % _n_sl]:
                        if pd.api.types.is_numeric_dtype(df_pv[f_col]) and df_pv[f_col].nunique(dropna=True) > 25:
                            s_num = pd.to_numeric(df_pv[f_col], errors="coerce").dropna()
                            if not s_num.empty and float(s_num.min()) < float(s_num.max()):
                                min_f, max_f = float(s_num.min()), float(s_num.max())
                                rng = st.slider(
                                    f"`{f_col}` range:",
                                    min_value=min_f,
                                    max_value=max_f,
                                    value=(min_f, max_f),
                                    key=f"{pv_prefix}_fslider_{f_col}"
                                )
                                df_pv = df_pv[(df_pv[f_col] >= rng[0]) & (df_pv[f_col] <= rng[1])]
                                if rng != (min_f, max_f):
                                    active_filter_notes.append(f"{f_col}: {rng[0]:,.1f}→{rng[1]:,.1f}")
                        else:
                            uniq_vals = df_pv[f_col].dropna().astype(str).unique().tolist()
                            if len(uniq_vals) > 200:
                                kw_f = st.text_input(
                                    f"Search `{f_col}`:",
                                    value="",
                                    placeholder="Nhập từ khóa lọc...",
                                    key=f"{pv_prefix}_ftext_{f_col}"
                                )
                                if kw_f.strip():
                                    df_pv = df_pv[df_pv[f_col].astype(str).str.contains(kw_f.strip(), case=False, na=False, regex=False)]
                                    active_filter_notes.append(f"{f_col}~'{kw_f.strip()}'")
                            else:
                                chosen_vals = st.multiselect(
                                    f"`{f_col}` values:",
                                    uniq_vals,
                                    default=uniq_vals,
                                    key=f"{pv_prefix}_fmulti_{f_col}"
                                )
                                df_pv = df_pv[df_pv[f_col].astype(str).isin(chosen_vals)]
                                if len(chosen_vals) < len(uniq_vals):
                                    active_filter_notes.append(f"{f_col} ({len(chosen_vals)}/{len(uniq_vals)})")

        # ---- KẾT QUẢ PIVOTTABLE FULL-WIDTH ----
        with st.container(border=True):
            _flt_pills = (
                "".join(
                    f"<span style='background:#FFFBEB;color:#92400E;border:1px solid #FDE68A;padding:2px 8px;"
                    f"border-radius:999px;font-size:0.75rem;font-weight:600;'>{html.escape(n)}</span>"
                    for n in active_filter_notes
                )
                if active_filter_notes
                else "<span style='background:#ECFDF5;color:#047857;padding:2px 8px;border-radius:999px;font-size:0.75rem;font-weight:600;'>All records</span>"
            )
            st.markdown(
                _t2_clean_html(f"""
<div style="display:flex;flex-wrap:wrap;justify-content:space-between;align-items:center;gap:8px;padding:8px 12px;background:#F8FAFC;border:1px solid rgba(15,23,42,0.08);border-radius:10px;margin-bottom:10px;">
<div style="font-size:0.86rem;color:#0F172A;font-weight:700;">📋 PivotTable Output <span style="color:#64748B;font-weight:500;">({html.escape(str(p_src_name))})</span></div>
<div style="display:flex;flex-wrap:wrap;align-items:center;gap:6px;font-size:0.78rem;">
<span style="background:#EFF6FF;color:#1D4ED8;padding:2px 9px;border-radius:999px;font-weight:700;">{len(df_pv):,} / {len(df_pv_orig):,} rows</span>
<span style="background:#F5F3FF;color:#6D28D9;padding:2px 9px;border-radius:999px;font-weight:700;">{html.escape(agg_label)} of {html.escape(str(val_field))}</span>
{_flt_pills}
</div>
</div>
"""),
                unsafe_allow_html=True
            )

            if df_pv.empty:
                st.warning("⚠️ Bộ lọc `Filters` hiện tại không khớp dòng dữ liệu nào. Hãy nới rộng điều kiện lọc phía trên!")
            elif not row_fields:
                st.warning("☝️ Hãy chọn ít nhất 1 trường ở vùng **≡ Rows** trong `PivotTable Fields` phía trên.")
            else:
                try:
                    df_pv_calc = df_pv.copy()

                    # Bảo vệ chống tràn RAM (OOM) trên Streamlit Cloud khi cột Columns quá nhiều giá trị
                    safe_col_fields = list(col_fields)
                    if safe_col_fields:
                        est_cols = 1
                        for cf in safe_col_fields:
                            est_cols *= max(1, int(df_pv_calc[cf].nunique(dropna=True)))
                        if est_cols > 40:
                            st.warning(
                                f"⚠️ Tổ hợp **Columns** bạn chọn tạo ra **{est_cols:,} cột con**, "
                                "dễ gây quá tải RAM trên Streamlit Cloud. Hệ thống tự động giữ **Top 30 nhóm phổ biến nhất** "
                                "và gộp phần còn lại thành `Khác` để chạy ổn định."
                            )
                            for cf in safe_col_fields:
                                top_cats = df_pv_calc[cf].astype(str).value_counts().head(30).index.tolist()
                                df_pv_calc[cf] = df_pv_calc[cf].astype(str).where(
                                    df_pv_calc[cf].astype(str).isin(top_cats), other="Khác"
                                )

                    if agg_func != "count":
                        df_pv_calc[val_field] = pd.to_numeric(df_pv_calc[val_field], errors="coerce").fillna(0)

                    val_col_use = val_field
                    if val_field in (row_fields + safe_col_fields):
                        val_col_use = f"__val_{val_field}"
                        df_pv_calc[val_col_use] = df_pv_calc[val_field]

                    # Giữ margins_name="Tổng cộng" để tương thích đồng bộ với Tab 3 / Tab 7 / Tab 8
                    pv_result = pd.pivot_table(
                        df_pv_calc,
                        index=row_fields,
                        columns=safe_col_fields if safe_col_fields else None,
                        values=val_col_use,
                        aggfunc=agg_func,
                        fill_value=0,
                        margins=show_margins,
                        margins_name="Tổng cộng"
                    )
                    if isinstance(pv_result.columns, pd.MultiIndex):
                        pv_result.columns = [" | ".join(str(c) for c in col if str(c) != "") for col in pv_result.columns]
                    pv_display = pv_result.reset_index().round(2)

                    # Đảm bảo không trùng tên cột sau reset_index()
                    dedup_cols = []
                    seen_c = {}
                    for cname in pv_display.columns:
                        cstr = str(cname)
                        if cstr in seen_c:
                            seen_c[cstr] += 1
                            dedup_cols.append(f"{cstr}_{seen_c[cstr]}")
                        else:
                            seen_c[cstr] = 0
                            dedup_cols.append(cstr)
                    pv_display.columns = dedup_cols

                    filter_suffix = f" [Filters: {', '.join(active_filter_notes)}]" if active_filter_notes else ""
                    pv_title_desc = (
                        f"[{p_src_name}] Pivot {agg_label} of {val_field} by {', '.join(row_fields)}"
                        + (f" × {', '.join(safe_col_fields)}" if safe_col_fields else "")
                        + filter_suffix
                    )

                    pv_raw_sig = f"PV|{p_src_name}|{row_fields}|{safe_col_fields}|{val_field}|{agg_func}|{show_margins}|{active_filter_notes}"
                    pv_sig = hashlib.md5(pv_raw_sig.encode("utf-8")).hexdigest()[:10]
                    pv_uid = f"pv_tbl_{pv_sig}"
                    pv_chart_uid = f"pv_chart_{pv_sig}"

                    st.markdown(f"**{pv_title_desc}**")
                    inc_custom_pv_tbl = st.checkbox(
                        f"📌 Add PivotTable [{pv_title_desc}] to Report (Mã: {pv_sig})",
                        value=(pv_uid in st.session_state[pivots_store_key]),
                        key=f"chk_pv_tbl_{dataset_sig}_{pv_tbl_hash}_{pv_sig}"
                    )
                    if inc_custom_pv_tbl:
                        st.session_state[pivots_store_key][pv_uid] = {
                            "uid": pv_uid,
                            "id": f"PV_{pv_sig[:4].upper()}",
                            "title": pv_title_desc,
                            "records": pv_display.head(500).to_dict(orient="records"),
                            "columns": pv_display.columns.tolist()
                        }
                    else:
                        st.session_state[pivots_store_key].pop(pv_uid, None)

                    if len(pv_display) > 500:
                        st.caption(f"ℹ️ Bảng có {len(pv_display):,} dòng, hiển thị trước 500 dòng đầu để giữ mượt trình duyệt.")
                    st.dataframe(pv_display.head(500), use_container_width=True, hide_index=True)

                    # ---- PIVOTCHART CHUẨN EXCEL ----
                    pv_num_cols_disp = pv_display.select_dtypes(include="number").columns.tolist()
                    pv_all_cols_disp = pv_display.columns.tolist()
                    if pv_num_cols_disp and pv_all_cols_disp:
                        st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)
                        _t2_pane_hdr("📊", "PivotChart", "Biểu đồ đồng bộ trực tiếp từ PivotTable ở trên")
                        pvc1, pvc2, pvc3, pvc4 = st.columns([1.25, 1.25, 1.1, 0.75])
                        k_pv_cx = f"{pv_prefix}_chart_x"
                        k_pv_cy = f"{pv_prefix}_chart_y"
                        k_pv_ctype = f"{pv_prefix}_chart_type"
                        k_pv_ctop = f"{pv_prefix}_chart_topn"

                        default_pv_x = row_fields[0] if row_fields[0] in pv_all_cols_disp else pv_all_cols_disp[0]
                        y_cands_disp = [c for c in pv_num_cols_disp if c != default_pv_x] or pv_num_cols_disp
                        default_pv_y = "Tổng cộng" if "Tổng cộng" in y_cands_disp else y_cands_disp[0]

                        if st.session_state.get(k_pv_cx) not in pv_all_cols_disp:
                            st.session_state[k_pv_cx] = default_pv_x
                        if st.session_state.get(k_pv_cy) not in pv_num_cols_disp:
                            st.session_state[k_pv_cy] = default_pv_y
                        if st.session_state.get(k_pv_ctype) not in ["Bar", "Line", "Area", "Pie / Donut"]:
                            st.session_state[k_pv_ctype] = "Bar"

                        with pvc1:
                            pv_x_col = st.selectbox("Axis (Categories)", pv_all_cols_disp, key=k_pv_cx)
                        with pvc2:
                            pv_y_col = st.selectbox("Values", pv_num_cols_disp, key=k_pv_cy)
                        with pvc3:
                            pv_c_type = st.selectbox(
                                "Chart Type",
                                ["Bar", "Line", "Area", "Pie / Donut"],
                                format_func=lambda x: _pv_chart_type_labels.get(x, x),
                                key=k_pv_ctype
                            )
                        with pvc4:
                            max_pv_top = max(3, min(50, len(pv_display)))
                            if not isinstance(st.session_state.get(k_pv_ctop), int) or not (3 <= st.session_state[k_pv_ctop] <= max_pv_top):
                                st.session_state[k_pv_ctop] = min(15, max_pv_top)
                            pv_top_n = st.number_input("Top N", min_value=3, max_value=max_pv_top, step=1, key=k_pv_ctop)

                        df_pv_plot = pv_display.copy()
                        df_pv_plot = df_pv_plot[~df_pv_plot[pv_x_col].astype(str).str.strip().str.lower().isin(["tổng cộng", "grand total"])].copy()
                        df_pv_plot[pv_y_col] = pd.to_numeric(df_pv_plot[pv_y_col], errors="coerce")
                        df_pv_plot = df_pv_plot.dropna(subset=[pv_y_col])

                        if pv_x_col == pv_y_col:
                            df_pv_plot = df_pv_plot[[pv_x_col]].reset_index(drop=True)
                            df_pv_plot.insert(0, "STT", [f"#{i+1}" for i in range(len(df_pv_plot))])
                            plot_x_actual = "STT"
                        else:
                            df_pv_plot[pv_x_col] = df_pv_plot[pv_x_col].astype(str)
                            df_pv_plot = df_pv_plot.groupby(pv_x_col, as_index=False)[pv_y_col].sum()
                            plot_x_actual = pv_x_col

                        df_pv_plot = df_pv_plot.sort_values(pv_y_col, ascending=False).head(int(pv_top_n))
                        pv_chart_title = f"PivotChart: {pv_y_col} by {pv_x_col} [{pv_c_type}]"

                        if not df_pv_plot.empty:
                            st.markdown(f"**{pv_chart_title}** *(Top {int(pv_top_n)})*")
                            if pv_c_type == "Line":
                                fig_pv = px.line(df_pv_plot, x=plot_x_actual, y=pv_y_col, markers=True, color_discrete_sequence=[primary_color])
                            elif pv_c_type == "Area":
                                fig_pv = px.area(df_pv_plot, x=plot_x_actual, y=pv_y_col, color_discrete_sequence=[primary_color])
                            elif pv_c_type == "Pie / Donut":
                                pie_pv = df_pv_plot[df_pv_plot[pv_y_col] > 0]
                                if pie_pv.empty:
                                    st.warning("⚠️ Donut Chart yêu cầu giá trị dương (> 0).")
                                    fig_pv = None
                                else:
                                    fig_pv = px.pie(pie_pv, names=plot_x_actual, values=pv_y_col, hole=0.42, color_discrete_sequence=[primary_color, "#0ea5e9", "#10b981", "#f59e0b", "#ef4444"])
                            else:
                                fig_pv = px.bar(df_pv_plot, x=plot_x_actual, y=pv_y_col, color_discrete_sequence=[primary_color])

                            if fig_pv is not None:
                                if pv_c_type == "Pie / Donut":
                                    fig_pv.update_traces(textposition="inside", textinfo="percent")
                                    fig_pv.update_layout(
                                        height=360,
                                        margin=dict(l=12, r=12, t=16, b=52),
                                        paper_bgcolor="rgba(0,0,0,0)",
                                        legend=dict(orientation="h", yanchor="top", y=-0.06, xanchor="center", x=0.5, title_text="")
                                    )
                                else:
                                    fig_pv.update_layout(
                                        height=360,
                                        margin=dict(l=18, r=18, t=16, b=42),
                                        paper_bgcolor="rgba(0,0,0,0)",
                                        plot_bgcolor="rgba(255,255,255,0.68)",
                                        xaxis=dict(gridcolor="rgba(148,163,184,0.14)"),
                                        yaxis=dict(gridcolor="rgba(148,163,184,0.22)")
                                    )
                                st.plotly_chart(fig_pv, use_container_width=True, config={"displaylogo": False})

                                inc_pv_chart = st.checkbox(
                                    f"📌 Add PivotChart [{pv_chart_title}] to Report & Dashboard (Mã: {pv_sig})",
                                    value=(pv_chart_uid in st.session_state[charts_store_key]),
                                    key=f"chk_pv_chart_{dataset_sig}_{pv_tbl_hash}_{pv_sig}"
                                )
                                if inc_pv_chart:
                                    st.session_state[charts_store_key][pv_chart_uid] = {
                                        "uid": pv_chart_uid,
                                        "title": pv_chart_title,
                                        "section": "Pivot Chart",
                                        "chart_type": pv_c_type,
                                        "x_col": plot_x_actual,
                                        "y_col": pv_y_col,
                                        "color_col": None,
                                        "records": df_pv_plot.to_dict(orient="records")
                                    }
                                else:
                                    st.session_state[charts_store_key].pop(pv_chart_uid, None)
                except Exception as e:
                    st.warning(f"Không thể xoay PivotTable với tổ hợp trường hiện tại: {e}")

        st.markdown("---")

        # ----------------------------------------------------------------------
        # BẢNG TỔNG HỢP BIỂU ĐỒ ĐÃ CHỌN VÀO BÁO CÁO & QUÉT ISSUE
        # ----------------------------------------------------------------------
        with st.container(border=True):
            saved_charts_map = st.session_state[charts_store_key]
            _sec_counts = {}
            for _ci in saved_charts_map.values():
                _sn = _ci.get("section", "Power BI")
                _sec_counts[_sn] = _sec_counts.get(_sn, 0) + 1

            h_left, h_right = st.columns([3.5, 1.0])
            with h_left:
                st.markdown(f"### 📌 Selected Visuals for Report & Issue Scan ({len(saved_charts_map)})")
                if _sec_counts:
                    _sc_pills = "".join(
                        f"<span style='background:#EFF6FF;color:#1D4ED8;padding:2px 9px;border-radius:999px;"
                        f"font-size:0.76rem;font-weight:700;margin-right:6px;'>{html.escape(k)}: {v}</span>"
                        for k, v in _sec_counts.items()
                    )
                    st.markdown(_t2_clean_html(f"<div style='margin:-6px 0 8px 0;'>{_sc_pills}</div>"), unsafe_allow_html=True)
            with h_right:
                if saved_charts_map:
                    if st.button("🗑️ Remove All", key=f"clear_all_charts_{dataset_sig}", use_container_width=True):
                        st.session_state[charts_store_key] = {}
                        st.rerun()

            if not saved_charts_map:
                st.info("Chưa có biểu đồ nào được chọn. Hãy tick chọn **Add visual / Add PivotChart** ở Khung 1 (Power BI) hoặc Khung 2 (Excel PivotTable) phía trên.")
            else:
                hdr_cols = st.columns([0.45, 1.1, 3.1, 1.0, 1.8, 0.85])
                hdr_cols[0].markdown("**#**")
                hdr_cols[1].markdown("**Source**")
                hdr_cols[2].markdown("**Visual Title**")
                hdr_cols[3].markdown("**Type**")
                hdr_cols[4].markdown("**X-axis → Y-axis**")
                hdr_cols[5].markdown("**Action**")
                st.divider()

                for idx_item, (c_uid, c_info) in enumerate(list(saved_charts_map.items()), 1):
                    _sec_lbl = c_info.get("section", "Power BI")
                    _pill_bg, _pill_fg = (
                        ("#EFF6FF", "#1D4ED8") if _sec_lbl == "Power BI"
                        else ("#ECFDF5", "#047857") if _sec_lbl == "Pivot Chart"
                        else ("#FEF3C7", "#B45309")
                    )
                    r_cols = st.columns([0.45, 1.1, 3.1, 1.0, 1.8, 0.85])
                    r_cols[0].write(f"{idx_item}")
                    r_cols[1].markdown(
                        f"<span style='background:{_pill_bg};color:{_pill_fg};padding:2px 8px;border-radius:999px;"
                        f"font-size:0.74rem;font-weight:700;'>{html.escape(str(_sec_lbl))}</span>",
                        unsafe_allow_html=True
                    )
                    r_cols[2].write(c_info.get("title", ""))
                    r_cols[3].write(c_info.get("chart_type", "Bar"))
                    r_cols[4].write(f"`{c_info.get('x_col', '')}` → `{c_info.get('y_col', '')}`")
                    if r_cols[5].button("🗑️ Remove", key=f"rm_saved_chart_{dataset_sig}_{c_uid}", use_container_width=True):
                        st.session_state[charts_store_key].pop(c_uid, None)
                        st.rerun()
# ==============================================================================
# TAB 3: EXECUTIVE DASHBOARD (AGENT TỔNG HỢP CÁC GRAPH THÀNH DASHBOARD)
# ==============================================================================
with tab3:
    import base64
    import hashlib
    import html as _html_lib
    import io
    import os
    import re
    from datetime import datetime

    # --------------------------------------------------------------------------
    # 0. HÀM TIỆN ÍCH NỘI BỘ (PREFIX _dash_ ĐỂ KHÔNG XUNG ĐỘT CODE HIỆN CÓ)
    # --------------------------------------------------------------------------
    def _dash_normalize_hex(color_val, default="#1E3A8A"):
        if not isinstance(color_val, str):
            return default
        c = color_val.strip()
        if re.fullmatch(r"#[0-9a-fA-F]{6}", c):
            return c.upper()
        if re.fullmatch(r"#[0-9a-fA-F]{3}", c):
            return "#" + "".join(ch * 2 for ch in c[1:]).upper()
        return default

    def _dash_hex_to_rgb(hex_color):
        h = _dash_normalize_hex(hex_color).lstrip("#")
        return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)

    def _dash_mix_hex(hex_a, hex_b, weight_b=0.5):
        ra, ga, ba = _dash_hex_to_rgb(hex_a)
        rb, gb, bb = _dash_hex_to_rgb(hex_b)
        r = int(round(ra * (1 - weight_b) + rb * weight_b))
        g = int(round(ga * (1 - weight_b) + gb * weight_b))
        b = int(round(ba * (1 - weight_b) + bb * weight_b))
        return f"#{max(0, min(255, r)):02X}{max(0, min(255, g)):02X}{max(0, min(255, b)):02X}"

    def _dash_md_to_html(text):
        safe = _html_lib.escape(str(text or ""))
        safe = re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", safe)
        safe = re.sub(r"`(.+?)`", r"<code style='background:#F1F5F9;padding:1px 4px;border-radius:3px;font-size:0.9em;'>\1</code>", safe)
        return safe

    def _dash_strip_md(text):
        s = str(text or "")
        s = re.sub(r"\*\*(.+?)\*\*", r"\1", s)
        s = re.sub(r"`(.+?)`", r"\1", s)
        return s.strip()

    def _dash_format_num(val):
        try:
            v = float(val)
        except Exception:
            return str(val)
        if abs(v) >= 1_000_000_000:
            return f"{v / 1_000_000_000:.2f}B"
        if abs(v) >= 1_000_000:
            return f"{v / 1_000_000:.2f}M"
        if abs(v) >= 10_000:
            return f"{v:,.0f}"
        if abs(v - round(v)) < 1e-6:
            return f"{int(round(v)):,}"
        return f"{v:,.2f}"

    def _dash_build_palette(brand_hex):
        base = _dash_normalize_hex(brand_hex)
        return [
            base,
            "#0F766E",
            "#D97706",
            "#2563EB",
            "#DC2626",
            "#7C3AED",
            "#059669",
            "#475569",
            "#EA580C",
            "#0284C7",
        ]

    def _dash_is_date_like(series, col_name):
        if pd.api.types.is_datetime64_any_dtype(series):
            return True
        name_l = str(col_name).lower()
        date_kws = (
            "date", "ngay", "ngày", "thang", "tháng", "month",
            "year", "nam", "năm", "quarter", "quy", "quý", "week",
            "tuan", "tuần", "period", "time", "gio", "giờ",
        )
        if any(k in name_l for k in date_kws):
            return True
        return False

    def _dash_is_id_like(series, col_name, n_rows):
        name_l = str(col_name).lower()
        if any(k in name_l for k in ("id", "uuid", "ma_", "mã ", "code", "stt", "index")):
            if n_rows > 15 and series.nunique(dropna=True) / max(1, n_rows) > 0.85:
                return True
        return False

    def _dash_build_chart_candidate_pool(sources_dict):
        """
        Tạo kho ứng viên biểu đồ đa dạng từ tất cả các bảng:
        - Ưu tiên gợi ý từ suggest_powerbi_charts(df_clean)
        - Mở rộng tự động các tổ hợp (x_col, y_col, chart_type) hợp lệ khác
        - Xen kẽ loại biểu đồ & bảng dữ liệu để mỗi đợt 3 biểu đồ luôn cân đối, bắt mắt
        """
        seen_sigs = set()
        tier1 = []
        tier2_by_type = {"Bar": [], "Line": [], "Pie / Donut": [], "Area": [], "Scatter": []}

        def _register(bucket, tbl_k, c_type, x_c, y_c, agg_mode="sum"):
            if not x_c or not y_c or x_c == y_c:
                return
            sig = f"{tbl_k}|{c_type}|{x_c}|{y_c}|{agg_mode}"
            if sig in seen_sigs:
                return
            seen_sigs.add(sig)
            bucket.append({
                "tbl_k": tbl_k,
                "chart_type": c_type,
                "x_col": x_c,
                "y_col": y_c,
                "agg_mode": agg_mode,
                "sig": sig,
            })

        # Tier 1: Lấy từ hàm gợi ý sẵn của ứng dụng
        for tbl_k, df_k in sources_dict.items():
            df_clean = df_k.loc[:, ~df_k.columns.duplicated()].copy()
            if df_clean.empty:
                continue
            try:
                sugs = suggest_powerbi_charts(df_clean) or []
            except Exception:
                sugs = []
            for sg in sugs:
                x_c = sg.get("x_col")
                y_c = sg.get("y_col")
                c_type = sg.get("chart_type", "Bar")
                if x_c in df_clean.columns and y_c in df_clean.columns and x_c != y_c:
                    y_num = pd.to_numeric(df_clean[y_c], errors="coerce")
                    if y_num.notna().sum() >= 2:
                        _register(tier1, tbl_k, c_type, x_c, y_c, "sum")

        # Tier 2: Tự động khai phá thêm các cặp (x, y, type) giàu thông tin
        for tbl_k, df_k in sources_dict.items():
            df_clean = df_k.loc[:, ~df_k.columns.duplicated()].copy()
            n_rows = len(df_clean)
            if n_rows < 2:
                continue

            num_cols = []
            date_cols = []
            cat_cols = []

            for col in df_clean.columns:
                s = df_clean[col]
                nunq = s.nunique(dropna=True)
                if nunq < 2:
                    continue
                if _dash_is_date_like(s, col):
                    date_cols.append(col)
                    continue
                if pd.api.types.is_numeric_dtype(s) and not pd.api.types.is_bool_dtype(s):
                    if not _dash_is_id_like(s, col, n_rows):
                        num_cols.append(col)
                    if 2 <= nunq <= 12:
                        cat_cols.append(col)
                else:
                    coerced = pd.to_numeric(s, errors="coerce")
                    if coerced.notna().sum() >= max(2, int(0.8 * s.notna().sum())):
                        if not _dash_is_id_like(s, col, n_rows):
                            num_cols.append(col)
                    elif 2 <= nunq <= 35 and not _dash_is_id_like(s, col, n_rows):
                        cat_cols.append(col)

            # Time series -> Line / Area (fallback Bar nếu không có cột phân loại riêng)
            if not cat_cols and date_cols:
                for dc in date_cols[:2]:
                    for nc in num_cols[:4]:
                        _register(tier2_by_type["Bar"], tbl_k, "Bar", dc, nc, "sum")
            for dc in date_cols[:4]:
                for nc in num_cols[:6]:
                    _register(tier2_by_type["Line"], tbl_k, "Line", dc, nc, "sum")
                    _register(tier2_by_type["Area"], tbl_k, "Area", dc, nc, "sum")

            # Categories -> Bar / Pie / Donut
            for cc in cat_cols[:6]:
                nunq_c = df_clean[cc].nunique(dropna=True)
                for nc in num_cols[:6]:
                    _register(tier2_by_type["Bar"], tbl_k, "Bar", cc, nc, "sum")
                    if 2 <= nunq_c <= 8:
                        _register(tier2_by_type["Pie / Donut"], tbl_k, "Pie / Donut", cc, nc, "sum")

            # Numeric vs Numeric -> Scatter
            for i in range(min(len(num_cols), 5)):
                for j in range(i + 1, min(len(num_cols), 5)):
                    _register(tier2_by_type["Scatter"], tbl_k, "Scatter", num_cols[i], num_cols[j], "raw")

        # Xen kẽ theo loại biểu đồ để mỗi bộ 3 cái luôn đa dạng
        interleaved_t2 = []
        type_order = ["Bar", "Line", "Pie / Donut", "Area", "Scatter"]
        max_len = max((len(v) for v in tier2_by_type.values()), default=0)
        for idx in range(max_len):
            for t_name in type_order:
                lst = tier2_by_type[t_name]
                if idx < len(lst):
                    interleaved_t2.append(lst[idx])

        pool = tier1 + interleaved_t2

        # Fallback: nếu pool ít hơn 12 biểu đồ, bổ sung biến thể "mean" cho các biểu đồ phân nhóm
        if len(pool) < 12:
            base_copy = list(pool)
            for cand in base_copy:
                if cand["chart_type"] in ("Bar", "Line", "Area", "Pie / Donut") and cand["agg_mode"] == "sum":
                    _register(pool, cand["tbl_k"], cand["chart_type"], cand["x_col"], cand["y_col"], "mean")
                if len(pool) >= 18:
                    break
        return pool

    def _dash_materialize_chart_spec(cand, sources_dict, slot_idx, batch_num):
        """Tổng hợp dữ liệu & tạo dict chart_spec chuẩn cho render_plotly_from_chart_spec."""
        tbl_k = cand["tbl_k"]
        c_type = cand["chart_type"]
        x_c = cand["x_col"]
        y_c = cand["y_col"]
        agg_mode = cand.get("agg_mode", "sum")

        df_src = sources_dict.get(tbl_k)
        if df_src is None or df_src.empty:
            return None
        df_clean = df_src.loc[:, ~df_src.columns.duplicated()].copy()
        if x_c not in df_clean.columns or y_c not in df_clean.columns or x_c == y_c:
            return None

        w_df = df_clean[[x_c, y_c]].copy()
        w_df[y_c] = pd.to_numeric(w_df[y_c], errors="coerce")
        w_df = w_df.dropna(subset=[y_c])
        if w_df.empty:
            return None

        agg_fn = "mean" if agg_mode == "mean" else "sum"
        agg_label = "TB" if agg_mode == "mean" else "Tổng"

        if c_type == "Pie / Donut":
            w_df[x_c] = w_df[x_c].fillna("(Trống)").astype(str)
            grp = w_df.groupby(x_c, as_index=False)[y_c].agg(agg_fn).sort_values(y_c, ascending=False)
            grp = grp[grp[y_c] >= 0] if (grp[y_c] >= 0).sum() >= 2 else grp
            if len(grp) > 8:
                top_part = grp.head(7).copy()
                other_val = float(grp.iloc[7:][y_c].sum()) if agg_fn == "sum" else float(grp.iloc[7:][y_c].mean())
                grp = pd.concat([top_part, pd.DataFrame([{x_c: "Khác", y_c: other_val}])], ignore_index=True)
            agg_d = grp
        elif c_type == "Bar":
            w_df[x_c] = w_df[x_c].fillna("(Trống)").astype(str)
            agg_d = w_df.groupby(x_c, as_index=False)[y_c].agg(agg_fn).sort_values(y_c, ascending=False).head(12)
        elif c_type in ("Line", "Area"):
            raw_x = w_df[x_c]
            if pd.api.types.is_datetime64_any_dtype(raw_x):
                w_df["_sort_dt"] = raw_x
                w_df[x_c] = raw_x.dt.strftime("%Y-%m-%d").fillna("(Trống)")
                agg_d = w_df.groupby(x_c, as_index=False).agg({y_c: agg_fn, "_sort_dt": "min"}).sort_values("_sort_dt").drop(columns=["_sort_dt"]).head(24)
            else:
                dt_try = pd.to_datetime(raw_x, errors="coerce")
                if dt_try.notna().sum() >= max(2, int(0.75 * len(w_df))):
                    w_df["_sort_dt"] = dt_try
                    w_df[x_c] = dt_try.dt.strftime("%Y-%m-%d").fillna("(Trống)")
                    agg_d = w_df.groupby(x_c, as_index=False).agg({y_c: agg_fn, "_sort_dt": "min"}).sort_values("_sort_dt").drop(columns=["_sort_dt"]).head(24)
                else:
                    w_df[x_c] = raw_x.fillna("(Trống)").astype(str)
                    agg_d = w_df.groupby(x_c, as_index=False)[y_c].agg(agg_fn).head(24)
        else:
            w_df[x_c] = pd.to_numeric(w_df[x_c], errors="coerce")
            w_df = w_df.dropna(subset=[x_c, y_c])
            if w_df.empty:
                return None
            agg_d = w_df.head(80)
            agg_label = "Phân tán"

        agg_d[y_c] = pd.to_numeric(agg_d[y_c], errors="coerce").round(2)
        prefix = f"{agg_label} " if c_type != "Scatter" and agg_mode == "mean" else ""
        c_title = f"[{tbl_k}] {prefix}{y_c} theo {x_c}"
        uid_hash = hashlib.md5(
            f"AUTO_DASH|S{slot_idx}|B{batch_num}|{cand['sig']}".encode("utf-8")
        ).hexdigest()[:10]
        c_uid = f"dash_auto_s{slot_idx}_{uid_hash}"

        return {
            "uid": c_uid,
            "title": c_title,
            "section": f"Agent Đợt {batch_num} · Nhóm {slot_idx + 1}",
            "chart_type": c_type,
            "x_col": x_c,
            "y_col": y_c,
            "color_col": None,
            "records": agg_d.to_dict(orient="records"),
            "is_auto": True,
            "agent_slot": slot_idx,
            "agent_batch": batch_num,
            "agent_sig": cand["sig"],
            "source_table": tbl_k,
            "agg_mode": agg_mode,
        }

    def _dash_pick_next_batch(pool, sources_dict, target_slot, batch_num, other_active_sigs, target_old_sigs, used_sigs):
        """
        Chọn đúng 3 biểu đồ MỚI nhất có thể cho target_slot:
        1. Ưu tiên chưa từng dùng ở bất kỳ lần bấm nào và không đang hiển thị.
        2. Nếu pool đã cạn lần đầu -> tránh các biểu đồ đang hiển thị ở 2 slot kia & slot cũ.
        3. Cuối cùng nếu dữ liệu cực nhỏ -> vẫn đảm bảo chọn đủ tối đa 3 biểu đồ khác nhau.
        """
        chosen = []
        chosen_sigs = set()

        def _try_fill(disallowed_sigs):
            nonlocal chosen
            # Giữ đa dạng loại biểu đồ trong cùng 1 đợt 3 biểu đồ
            used_types_in_batch = [pair[0]["chart_type"] for pair in chosen]
            used_xy_in_batch = {(pair[0]["x_col"], pair[0]["y_col"]) for pair in chosen}
            for pass_strict in (2, 1, 0):
                for cand in pool:
                    if len(chosen) >= 3:
                        return
                    sig = cand["sig"]
                    if sig in chosen_sigs or sig in disallowed_sigs:
                        continue
                    if pass_strict == 2 and (cand["chart_type"] in used_types_in_batch or (cand["x_col"], cand["y_col"]) in used_xy_in_batch):
                        continue
                    if pass_strict == 1 and cand["chart_type"] in used_types_in_batch:
                        continue
                    spec = _dash_materialize_chart_spec(cand, sources_dict, target_slot, batch_num)
                    if spec is not None:
                        chosen.append((cand, spec))
                        chosen_sigs.add(sig)
                        used_types_in_batch.append(cand["chart_type"])
                        used_xy_in_batch.add((cand["x_col"], cand["y_col"]))

        # Bước 1: Hoàn toàn mới (chưa từng xuất hiện)
        _try_fill(set(used_sigs) | set(other_active_sigs) | set(target_old_sigs))
        # Bước 2: Không trùng với 2 nhóm đang hiển thị + nhóm vừa bị thay thế
        if len(chosen) < 3:
            _try_fill(set(other_active_sigs) | set(target_old_sigs))
        # Bước 3: Không trùng với 2 nhóm đang hiển thị còn lại
        if len(chosen) < 3:
            _try_fill(set(other_active_sigs))
        # Bước 4: Bộ dữ liệu rất nhỏ — chấp nhận lặp khác UID để vẫn lấp đủ nhóm
        if len(chosen) < 3:
            _try_fill(set())

        return chosen

    def _dash_polish_plotly_fig(fig, brand_hex, height_px, c_type):
        if fig is None:
            return None
        try:
            palette = _dash_build_palette(brand_hex)
            margin_cfg = dict(l=14, r=14, t=34, b=28)
            if c_type == "Pie / Donut":
                margin_cfg = dict(l=12, r=12, t=28, b=36)
            fig.update_layout(
                height=int(height_px),
                paper_bgcolor="rgba(255,255,255,0)",
                plot_bgcolor="rgba(248,250,252,0.7)",
                font=dict(family="Inter, Segoe UI, Arial, sans-serif", size=12, color="#1E293B"),
                title=dict(text=""),
                margin=margin_cfg,
                colorway=palette,
                legend=dict(
                    orientation="h",
                    yanchor="bottom",
                    y=-0.28 if c_type == "Pie / Donut" else -0.22,
                    xanchor="center",
                    x=0.5,
                    font=dict(size=10.5, color="#475569"),
                    title=None,
                ),
                hoverlabel=dict(bgcolor="#0F172A", font_color="#FFFFFF", font_size=12),
            )
            fig.update_xaxes(showgrid=False, linecolor="#CBD5E1", tickfont=dict(size=10.5, color="#475569"), title_font=dict(size=11, color="#334155"))
            fig.update_yaxes(showgrid=True, gridcolor="#E2E8F0", gridwidth=0.8, zerolinecolor="#CBD5E1", tickfont=dict(size=10.5, color="#475569"), title_font=dict(size=11, color="#334155"))
            if c_type == "Pie / Donut":
                fig.update_traces(textposition="inside", textinfo="percent", insidetextorientation="radial")
        except Exception:
            pass
        return fig

    def _dash_extract_kpi_items(kpi_obj):
        items = []
        if isinstance(kpi_obj, dict):
            for k, v in kpi_obj.items():
                if isinstance(v, dict):
                    items.append({
                        "label": str(v.get("label") or v.get("title") or k),
                        "value": str(v.get("value") or v.get("val") or v.get("display") or ""),
                        "sub": str(v.get("delta") or v.get("sub") or v.get("subtitle") or v.get("note") or ""),
                    })
                else:
                    items.append({"label": str(k), "value": str(v), "sub": ""})
        elif isinstance(kpi_obj, (list, tuple)):
            for idx, entry in enumerate(kpi_obj):
                if isinstance(entry, dict):
                    items.append({
                        "label": str(entry.get("label") or entry.get("title") or entry.get("name") or f"KPI {idx + 1}"),
                        "value": str(entry.get("value") or entry.get("val") or entry.get("display") or entry.get("formatted") or "—"),
                        "sub": str(entry.get("delta") or entry.get("sub") or entry.get("subtitle") or entry.get("note") or entry.get("desc") or ""),
                    })
                elif isinstance(entry, (list, tuple)) and len(entry) >= 2:
                    items.append({
                        "label": str(entry[0]),
                        "value": str(entry[1]),
                        "sub": str(entry[2]) if len(entry) >= 3 else "",
                    })
        return items[:8]

    def _dash_find_unicode_font():
        candidates = [
            # Windows
            r"C:\Windows\Fonts\arial.ttf",
            r"C:\Windows\Fonts\segoeui.ttf",
            r"C:\Windows\Fonts\tahoma.ttf",
            # macOS
            "/Library/Fonts/Arial.ttf",
            "/System/Library/Fonts/Supplemental/Arial.ttf",
            "/System/Library/Fonts/Supplemental/DejaVuSans.ttf",
            # Linux
            "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
            "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
            "/usr/share/fonts/truetype/noto/NotoSans-Regular.ttf",
            "/usr/share/fonts/truetype/freefont/FreeSans.ttf",
        ]
        bold_candidates = [
            r"C:\Windows\Fonts\arialbd.ttf",
            r"C:\Windows\Fonts\segoeuib.ttf",
            r"C:\Windows\Fonts\tahomabd.ttf",
            "/Library/Fonts/Arial Bold.ttf",
            "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
            "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
            "/usr/share/fonts/truetype/noto/NotoSans-Bold.ttf",
            "/usr/share/fonts/truetype/freefont/FreeSansBold.ttf",
        ]
        reg = next((p for p in candidates if os.path.exists(p)), None)
        bld = next((p for p in bold_candidates if os.path.exists(p)), reg)
        return reg, bld

    def _dash_render_chart_png(c_spec, brand_hex, width_px=900, height_px=480):
        """
        Xuất biểu đồ thành PNG sắc nét để nhúng PDF:
        1. Thử render trực tiếp từ Plotly qua Kaleido (giữ 100% giống web)
        2. Fallback Matplotlib độ phân giải cao (luôn chạy kể cả khi chưa cài Kaleido)
        """
        try:
            fig_exp = render_plotly_from_chart_spec(c_spec, primary_color=brand_hex, height=height_px)
            if fig_exp is not None:
                fig_exp = _dash_polish_plotly_fig(fig_exp, brand_hex, height_px, c_spec.get("chart_type", "Bar"))
                img_bytes = fig_exp.to_image(format="png", width=width_px, height=height_px, scale=2)
                return img_bytes, "Kaleido"
        except Exception:
            pass

        # Fallback: Matplotlib high-DPI chart renderer
        import matplotlib
        matplotlib.use("Agg")
        import matplotlib.pyplot as plt
        import numpy as np

        reg_font, _ = _dash_find_unicode_font()
        if reg_font:
            from matplotlib import font_manager
            font_manager.fontManager.addfont(reg_font)
            prop_name = font_manager.FontProperties(fname=reg_font).get_name()
            plt.rcParams["font.family"] = prop_name
        plt.rcParams["axes.unicode_minus"] = False

        palette = _dash_build_palette(brand_hex)
        c_type = c_spec.get("chart_type", "Bar")
        x_col = c_spec.get("x_col", "")
        y_col = c_spec.get("y_col", "")
        df_c = pd.DataFrame(c_spec.get("records", []))

        fig_m, ax = plt.subplots(figsize=(width_px / 120.0, height_px / 120.0), dpi=180)
        fig_m.patch.set_facecolor("white")
        ax.set_facecolor("#F8FAFC")

        if df_c.empty or x_col not in df_c.columns or y_col not in df_c.columns:
            ax.text(0.5, 0.5, "Không có dữ liệu hiển thị", ha="center", va="center", color="#64748B", fontsize=11)
            ax.axis("off")
        else:
            y_vals = pd.to_numeric(df_c[y_col], errors="coerce").fillna(0.0).values
            x_raw = df_c[x_col]

            if c_type == "Pie / Donut":
                labels = [str(v)[:18] + ("…" if len(str(v)) > 18 else "") for v in x_raw.tolist()]
                pos_mask = y_vals > 0
                if pos_mask.sum() == 0:
                    y_plot = np.abs(y_vals)
                else:
                    y_plot = y_vals[pos_mask]
                    labels = [lbl for lbl, m in zip(labels, pos_mask) if m]
                colors = [palette[i % len(palette)] for i in range(len(y_plot))]
                wedges, _, autotexts = ax.pie(
                    y_plot,
                    colors=colors,
                    startangle=90,
                    counterclock=False,
                    autopct=lambda p: f"{p:.1f}%" if p >= 5 else "",
                    pctdistance=0.77,
                    wedgeprops=dict(width=0.45, edgecolor="white", linewidth=1.6),
                )
                for at in autotexts:
                    at.set_color("white")
                    at.set_fontsize(7.5)
                    at.set_fontweight("bold")
                total_v = float(np.sum(y_plot))
                ax.text(0, 0.04, "Tổng", ha="center", va="center", fontsize=8, color="#64748B")
                ax.text(0, -0.11, _dash_format_num(total_v), ha="center", va="center", fontsize=10, fontweight="bold", color="#0F172A")
                ax.legend(wedges, labels, loc="center left", bbox_to_anchor=(0.98, 0.5), frameon=False, fontsize=7.5)
                ax.set_aspect("equal")
            elif c_type in ("Line", "Area"):
                labels = [str(v)[:14] for v in x_raw.tolist()]
                xs = np.arange(len(labels))
                ax.plot(xs, y_vals, color=palette[0], linewidth=2.2, marker="o", markersize=4.5, markerfacecolor="white", markeredgewidth=1.6)
                if c_type == "Area":
                    ax.fill_between(xs, y_vals, color=palette[0], alpha=0.16)
                step = max(1, len(labels) // 8)
                ax.set_xticks(xs[::step])
                ax.set_xticklabels(labels[::step], rotation=28, ha="right", fontsize=7.5, color="#334155")
                ax.grid(axis="y", color="#CBD5E1", linestyle="--", linewidth=0.6, alpha=0.7)
                ax.set_axisbelow(True)
                ax.spines["top"].set_visible(False)
                ax.spines["right"].set_visible(False)
                ax.spines["left"].set_color("#CBD5E1")
                ax.spines["bottom"].set_color("#94A3B8")
                ax.tick_params(axis="y", labelsize=7.5, colors="#475569")
                ax.set_ylabel(str(y_col)[:26], fontsize=8, color="#334155")
            elif c_type == "Scatter":
                x_vals = pd.to_numeric(x_raw, errors="coerce").fillna(0.0).values
                ax.scatter(x_vals, y_vals, color=palette[0], alpha=0.75, s=34, edgecolors="white", linewidth=0.6)
                ax.grid(True, color="#CBD5E1", linestyle="--", linewidth=0.6, alpha=0.7)
                ax.set_axisbelow(True)
                ax.spines["top"].set_visible(False)
                ax.spines["right"].set_visible(False)
                ax.spines["left"].set_color("#CBD5E1")
                ax.spines["bottom"].set_color("#94A3B8")
                ax.tick_params(labelsize=7.5, colors="#475569")
                ax.set_xlabel(str(x_col)[:28], fontsize=8, color="#334155")
                ax.set_ylabel(str(y_col)[:28], fontsize=8, color="#334155")
            else:
                labels = [str(v)[:16] + ("…" if len(str(v)) > 16 else "") for v in x_raw.tolist()]
                xs = np.arange(len(labels))
                bar_colors = [palette[0] if i == 0 else _dash_mix_hex(palette[0], "#94A3B8", min(0.55, 0.12 * i)) for i in range(len(xs))]
                bars = ax.bar(xs, y_vals, color=bar_colors, width=0.62, edgecolor="none", zorder=3)
                ax.set_xticks(xs)
                ax.set_xticklabels(labels, rotation=28 if len(labels) > 4 else 0, ha="right" if len(labels) > 4 else "center", fontsize=7.5, color="#334155")
                ax.grid(axis="y", color="#CBD5E1", linestyle="--", linewidth=0.6, alpha=0.7, zorder=0)
                ax.spines["top"].set_visible(False)
                ax.spines["right"].set_visible(False)
                ax.spines["left"].set_color("#CBD5E1")
                ax.spines["bottom"].set_color("#94A3B8")
                ax.tick_params(axis="y", labelsize=7.5, colors="#475569")
                ax.set_ylabel(str(y_col)[:26], fontsize=8, color="#334155")
                if len(bars) <= 10:
                    y_span = max(abs(float(np.max(y_vals) - min(0.0, float(np.min(y_vals))))), 1.0)
                    for b_rect, val in zip(bars, y_vals):
                        ax.text(
                            b_rect.get_x() + b_rect.get_width() / 2,
                            val + y_span * 0.015 if val >= 0 else val - y_span * 0.03,
                            _dash_format_num(val),
                            ha="center",
                            va="bottom" if val >= 0 else "top",
                            fontsize=6.6,
                            color="#1E293B",
                            fontweight="bold",
                        )

        fig_m.tight_layout(pad=1.0)
        buf = io.BytesIO()
        fig_m.savefig(buf, format="png", dpi=180, bbox_inches="tight", facecolor="white")
        plt.close(fig_m)
        return buf.getvalue(), "Matplotlib"

    def _dash_build_pdf_weasyprint(
        doc_title, ds_label, brand_hex, is_landscape, charts_per_page,
        kpi_items, brief_obj, charts_list, pivots_dict,
        include_kpi, include_brief, include_pivots, include_notes,
        chart_img_map
    ):
        from weasyprint import HTML

        page_size = "A4 landscape" if is_landscape else "A4 portrait"
        accent = _dash_normalize_hex(brand_hex)
        accent_dark = _dash_mix_hex(accent, "#0F172A", 0.52)
        accent_soft = _dash_mix_hex(accent, "#FFFFFF", 0.92)
        now_str = datetime.now().strftime("%d/%m/%Y %H:%M")

        # KPI HTML
        kpi_html = ""
        if include_kpi and kpi_items:
            cards = "".join(
                f"""
                <div class="kpi-card">
                    <div class="kpi-label">{_html_lib.escape(it['label'])}</div>
                    <div class="kpi-value">{_html_lib.escape(it['value'])}</div>
                    {f'<div class="kpi-sub">{_html_lib.escape(it["sub"])}</div>' if it.get("sub") else ""}
                </div>
                """
                for it in kpi_items
            )
            kpi_html = f'<div class="section-tag">01 · CHỈ SỐ TRỌNG YẾU (KPI OVERVIEW)</div><div class="kpi-grid">{cards}</div>'

        # Executive Summary HTML
        brief_html = ""
        if include_brief and brief_obj:
            hl_items = "".join(f"<li>{_dash_md_to_html(h)}</li>" for h in brief_obj.get("highlights", []))
            notes_html = ""
            if include_notes and brief_obj.get("chart_notes"):
                note_li = "".join(f"<li>{_dash_md_to_html(n)}</li>" for n in brief_obj.get("chart_notes", []))
                notes_html = f'<div class="notes-box"><div class="notes-title">Chi tiết đọc số tự động từng biểu đồ</div><ul>{note_li}</ul></div>'
            brief_html = f"""
            <div class="section-tag">02 · TÓM TẮT ĐIỀU HÀNH (LA ROHA AGENT)</div>
            <div class="brief-box">
                <div class="brief-headline">{_dash_md_to_html(brief_obj.get("headline", ""))}</div>
                <ul class="brief-list">{hl_items}</ul>
                {notes_html}
            </div>
            """

        # Chart Grid Pages HTML
        pages_html = []
        if charts_list:
            cpp = max(1, int(charts_per_page))
            if cpp == 1:
                grid_cols = 1
            elif cpp == 2:
                grid_cols = 2 if is_landscape else 1
            elif cpp == 3:
                grid_cols = 3 if is_landscape else 1
            else:
                grid_cols = 2

            for p_start in range(0, len(charts_list), cpp):
                chunk = charts_list[p_start: p_start + cpp]
                cards_html = []
                for idx_local, c_spec in enumerate(chunk):
                    g_idx = p_start + idx_local + 1
                    uid = c_spec.get("uid", f"c_{g_idx}")
                    b64 = base64.b64encode(chart_img_map[uid]).decode("ascii")
                    c_type = _html_lib.escape(str(c_spec.get("chart_type", "")))
                    c_title = _html_lib.escape(str(c_spec.get("title", "")))
                    c_sec = _html_lib.escape(str(c_spec.get("section", "Power BI")))
                    c_map = _html_lib.escape(f"{c_spec.get('x_col', '')} → {c_spec.get('y_col', '')}")
                    cards_html.append(f"""
                    <div class="chart-card">
                        <div class="chart-head">
                            <span class="chart-idx">#{g_idx:02d}</span>
                            <span class="chart-title">{c_title}</span>
                            <span class="chart-badge">{c_type}</span>
                        </div>
                        <div class="chart-body">
                            <img src="data:image/png;base64,{b64}" />
                        </div>
                        <div class="chart-foot">
                            <span>Nguồn: <strong>{c_sec}</strong></span>
                            <span>{c_map}</span>
                        </div>
                    </div>
                    """)

                # Tạo class grid riêng cho 3 biểu đồ trên trang ngang/dọc
                g_style = f"grid-template-columns: repeat({grid_cols}, 1fr);"
                need_break = "page-break-before: always;" if (p_start > 0 or include_kpi or include_brief) else ""
                p_num_txt = f"03 · BIỂU ĐỒ TRỰC QUAN ({p_start + 1}–{p_start + len(chunk)} / {len(charts_list)})"
                pages_html.append(f"""
                <div class="chart-page" style="{need_break}">
                    <div class="mini-header">
                        <span>{_html_lib.escape(doc_title)} · {_html_lib.escape(ds_label)}</span>
                        <span>{p_num_txt}</span>
                    </div>
                    <div class="chart-grid" style="{g_style}">
                        {"".join(cards_html)}
                    </div>
                </div>
                """)

        # Pivot Tables HTML
        pivots_html = ""
        if include_pivots and pivots_dict:
            blocks = []
            for pv_id, pv_item in pivots_dict.items():
                df_pv = pd.DataFrame(pv_item.get("records", []))
                if df_pv.empty:
                    continue
                df_show = df_pv.head(25)
                ths = "".join(f"<th>{_html_lib.escape(str(col))}</th>" for col in df_show.columns)
                trs = []
                for _, row in df_show.iterrows():
                    tds = "".join(f"<td>{_html_lib.escape(str(v))}</td>" for v in row.tolist())
                    trs.append(f"<tr>{tds}</tr>")
                more_note = f"<div class='pv-note'>Hiển thị 25 / {len(df_pv)} dòng đầu tiên.</div>" if len(df_pv) > 25 else ""
                blocks.append(f"""
                <div class="pv-block">
                    <div class="pv-title">{_html_lib.escape(str(pv_item.get("title", "Bảng Pivot")))}</div>
                    <table class="pv-table"><thead><tr>{ths}</tr></thead><tbody>{"".join(trs)}</tbody></table>
                    {more_note}
                </div>
                """)
            if blocks:
                pivots_html = f"""
                <div style="page-break-before: always;">
                    <div class="mini-header">
                        <span>{_html_lib.escape(doc_title)} · {_html_lib.escape(ds_label)}</span>
                        <span>04 · BẢNG SỐ LIỆU TỔNG HỢP (PIVOT TABLES)</span>
                    </div>
                    {"".join(blocks)}
                </div>
                """

        full_html = f"""<!DOCTYPE html>
<html lang="vi">
<head>
<meta charset="utf-8" />
<style>
  @page {{
    size: {page_size};
    margin: 12mm 12mm 13mm 12mm;
    @bottom-left {{
      content: "Executive Dashboard · La Roha Agent | Xuất lúc {now_str}";
      font-size: 7.5pt;
      color: #64748B;
      font-family: "DejaVu Sans", Arial, sans-serif;
    }}
    @bottom-right {{
      content: "Trang " counter(page) " / " counter(pages);
      font-size: 7.5pt;
      color: #475569;
      font-family: "DejaVu Sans", Arial, sans-serif;
    }}
  }}
  * {{ box-sizing: border-box; }}
  body {{
    font-family: "DejaVu Sans", "Liberation Sans", Arial, sans-serif;
    color: #0F172A;
    margin: 0;
    font-size: 9pt;
    line-height: 1.4;
  }}
  .hero {{
    background: linear-gradient(125deg, {accent_dark} 0%, {accent} 100%);
    color: #FFFFFF;
    padding: 16px 20px;
    border-radius: 10px;
    display: flex;
    justify-content: space-between;
    align-items: center;
    margin-bottom: 14px;
  }}
  .hero h1 {{ margin: 0 0 4px 0; font-size: 16pt; letter-spacing: 0.2px; }}
  .hero p {{ margin: 0; font-size: 8.8pt; opacity: 0.9; }}
  .hero-stats {{ display: flex; gap: 8px; }}
  .hero-pill {{
    background: rgba(255,255,255,0.16);
    border: 1px solid rgba(255,255,255,0.28);
    border-radius: 7px;
    padding: 6px 12px;
    text-align: center;
    min-width: 78px;
  }}
  .hero-pill .num {{ font-size: 12pt; font-weight: bold; display: block; }}
  .hero-pill .lbl {{ font-size: 6.8pt; text-transform: uppercase; opacity: 0.9; }}
  .section-tag {{
    font-size: 7.8pt;
    font-weight: bold;
    letter-spacing: 0.8px;
    color: {accent};
    border-bottom: 1.5px solid #E2E8F0;
    padding-bottom: 3px;
    margin: 12px 0 8px 0;
  }}
  .kpi-grid {{
    display: grid;
    grid-template-columns: repeat(4, 1fr);
    gap: 8px;
    margin-bottom: 8px;
  }}
  .kpi-card {{
    background: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-top: 3px solid {accent};
    border-radius: 7px;
    padding: 9px 11px;
  }}
  .kpi-label {{ font-size: 7pt; color: #64748B; text-transform: uppercase; font-weight: bold; }}
  .kpi-value {{ font-size: 13pt; color: #0F172A; font-weight: bold; margin: 3px 0 1px 0; }}
  .kpi-sub {{ font-size: 7pt; color: #0F766E; }}
  .brief-box {{
    background: {accent_soft};
    border: 1px solid #CBD5E1;
    border-left: 4px solid {accent};
    border-radius: 7px;
    padding: 11px 14px;
  }}
  .brief-headline {{ font-size: 9.8pt; font-weight: bold; color: #0F172A; margin-bottom: 6px; }}
  .brief-list {{ margin: 0; padding-left: 16px; column-count: 2; column-gap: 18px; }}
  .brief-list li {{ font-size: 8.2pt; margin-bottom: 4px; color: #1E293B; break-inside: avoid; }}
  .notes-box {{ margin-top: 8px; padding-top: 7px; border-top: 1px dashed #94A3B8; }}
  .notes-title {{ font-size: 8pt; font-weight: bold; color: {accent}; margin-bottom: 3px; }}
  .notes-box ul {{ margin: 0; padding-left: 16px; font-size: 7.5pt; color: #334155; }}
  .mini-header {{
    display: flex;
    justify-content: space-between;
    font-size: 7.5pt;
    font-weight: bold;
    color: {accent};
    border-bottom: 1.5px solid {accent};
    padding-bottom: 4px;
    margin-bottom: 10px;
    text-transform: uppercase;
  }}
  .chart-grid {{ display: grid; gap: 10px; align-items: stretch; }}
  .chart-card {{
    background: #FFFFFF;
    border: 1px solid #CBD5E1;
    border-radius: 8px;
    padding: 8px 10px;
    display: flex;
    flex-direction: column;
    break-inside: avoid;
  }}
  .chart-head {{
    display: flex;
    align-items: center;
    gap: 6px;
    border-bottom: 1px solid #F1F5F9;
    padding-bottom: 5px;
    margin-bottom: 6px;
  }}
  .chart-idx {{
    background: {accent};
    color: #FFFFFF;
    font-size: 7pt;
    font-weight: bold;
    padding: 2px 5px;
    border-radius: 4px;
  }}
  .chart-title {{ font-size: 8.2pt; font-weight: bold; color: #0F172A; flex: 1; }}
  .chart-badge {{
    background: {accent_soft};
    color: {accent};
    border: 1px solid #CBD5E1;
    font-size: 6.6pt;
    font-weight: bold;
    padding: 1.5px 6px;
    border-radius: 99px;
  }}
  .chart-body {{ text-align: center; flex: 1; }}
  .chart-body img {{ max-width: 100%; max-height: {"120mm" if (is_landscape and charts_per_page <= 3) else "80mm"}; object-fit: contain; }}
  .chart-foot {{
    display: flex;
    justify-content: space-between;
    font-size: 6.8pt;
    color: #64748B;
    border-top: 1px solid #F1F5F9;
    padding-top: 4px;
    margin-top: 5px;
  }}
  .pv-block {{ margin-bottom: 14px; break-inside: avoid; }}
  .pv-title {{ font-size: 9pt; font-weight: bold; color: #0F172A; margin-bottom: 4px; }}
  .pv-table {{ width: 100%; border-collapse: collapse; font-size: 7.4pt; }}
  .pv-table th {{
    background: {accent};
    color: #FFFFFF;
    text-align: left;
    padding: 4px 6px;
    border: 1px solid {accent};
  }}
  .pv-table td {{ padding: 3.5px 6px; border: 1px solid #E2E8F0; color: #1E293B; }}
  .pv-table tbody tr:nth-child(even) {{ background: #F8FAFC; }}
  .pv-note {{ font-size: 7pt; color: #64748B; margin-top: 3px; font-style: italic; }}
</style>
</head>
<body>
  <div class="hero">
    <div>
      <h1>{_html_lib.escape(doc_title)}</h1>
      <p>Bộ dữ liệu: <strong>{_html_lib.escape(ds_label)}</strong> &nbsp;|&nbsp; Khởi tạo lúc: {now_str}</p>
    </div>
    <div class="hero-stats">
      <div class="hero-pill"><span class="num">{len(charts_list)}</span><span class="lbl">Biểu đồ</span></div>
      <div class="hero-pill"><span class="num">{len(kpi_items) if include_kpi else 0}</span><span class="lbl">KPIs</span></div>
      <div class="hero-pill"><span class="num">{len(pivots_dict) if include_pivots else 0}</span><span class="lbl">Pivot</span></div>
    </div>
  </div>
  {kpi_html}
  {brief_html}
  {"".join(pages_html)}
  {pivots_html}
</body>
</html>"""
        pdf_bytes = HTML(string=full_html).write_pdf()
        return pdf_bytes

    def _dash_build_pdf_reportlab(
        doc_title, ds_label, brand_hex, is_landscape, charts_per_page,
        kpi_items, brief_obj, charts_list, pivots_dict,
        include_kpi, include_brief, include_pivots, include_notes,
        chart_img_map
    ):
        from reportlab.lib import colors
        from reportlab.lib.pagesizes import A4, landscape
        from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
        from reportlab.lib.units import mm
        from reportlab.pdfbase import pdfmetrics
        from reportlab.pdfbase.ttfonts import TTFont
        from reportlab.platypus import (
            Image as RLImage,
            PageBreak,
            Paragraph,
            SimpleDocTemplate,
            Spacer,
            Table,
            TableStyle,
        )

        reg_path, bld_path = _dash_find_unicode_font()
        f_reg = "DashReg"
        f_bld = "DashBld"
        if reg_path:
            try:
                pdfmetrics.registerFont(TTFont(f_reg, reg_path))
                pdfmetrics.registerFont(TTFont(f_bld, bld_path or reg_path))
            except Exception:
                f_reg, f_bld = "Helvetica", "Helvetica-Bold"
        else:
            f_reg, f_bld = "Helvetica", "Helvetica-Bold"

        accent = colors.HexColor(_dash_normalize_hex(brand_hex))
        accent_soft = colors.HexColor(_dash_mix_hex(brand_hex, "#FFFFFF", 0.92))
        border_col = colors.HexColor("#CBD5E1")
        text_dark = colors.HexColor("#0F172A")
        text_muted = colors.HexColor("#64748B")

        pagesize = landscape(A4) if is_landscape else A4
        buf = io.BytesIO()
        doc = SimpleDocTemplate(
            buf,
            pagesize=pagesize,
            leftMargin=12 * mm,
            rightMargin=12 * mm,
            topMargin=11 * mm,
            bottomMargin=12 * mm,
            title=doc_title,
        )
        usable_w = pagesize[0] - 24 * mm
        usable_h = pagesize[1] - 23 * mm

        styles = getSampleStyleSheet()
        s_h1 = ParagraphStyle("dh1", parent=styles["Normal"], fontName=f_bld, fontSize=15, textColor=colors.white, leading=19)
        s_sub = ParagraphStyle("dsub", parent=styles["Normal"], fontName=f_reg, fontSize=8.5, textColor=colors.HexColor("#E2E8F0"), leading=12)
        s_sec = ParagraphStyle("dsec", parent=styles["Normal"], fontName=f_bld, fontSize=8.5, textColor=accent, leading=12, spaceAfter=4)
        s_kl = ParagraphStyle("dkl", parent=styles["Normal"], fontName=f_bld, fontSize=6.8, textColor=text_muted, leading=9)
        s_kv = ParagraphStyle("dkv", parent=styles["Normal"], fontName=f_bld, fontSize=12.5, textColor=text_dark, leading=15)
        s_body = ParagraphStyle("dbody", parent=styles["Normal"], fontName=f_reg, fontSize=8.2, textColor=text_dark, leading=11.5)
        s_lead = ParagraphStyle("dlead", parent=styles["Normal"], fontName=f_bld, fontSize=9.2, textColor=text_dark, leading=12.5, spaceAfter=4)
        s_ct = ParagraphStyle("dct", parent=styles["Normal"], fontName=f_bld, fontSize=7.8, textColor=text_dark, leading=10)
        s_cf = ParagraphStyle("dcf", parent=styles["Normal"], fontName=f_reg, fontSize=6.5, textColor=text_muted, leading=8.5)
        s_th = ParagraphStyle("dth", parent=styles["Normal"], fontName=f_bld, fontSize=7.2, textColor=colors.white, leading=9)
        s_td = ParagraphStyle("dtd", parent=styles["Normal"], fontName=f_reg, fontSize=6.8, textColor=text_dark, leading=9)

        now_str = datetime.now().strftime("%d/%m/%Y %H:%M")
        story = []

        # Hero banner
        hero_tbl = Table(
            [[
                Paragraph(_html_lib.escape(str(doc_title)), s_h1),
                Paragraph(f"Biểu đồ: <b>{len(charts_list)}</b> &nbsp;|&nbsp; Pivot: <b>{len(pivots_dict) if include_pivots else 0}</b>", s_sub),
            ], [
                Paragraph(f"Bộ dữ liệu: {_html_lib.escape(ds_label)} | Xuất lúc: {now_str}", s_sub),
                Paragraph("La Roha Agent · Executive Dashboard", s_sub),
            ]],
            colWidths=[usable_w * 0.72, usable_w * 0.28],
        )
        hero_tbl.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, -1), accent),
            ("TOPPADDING", (0, 0), (-1, 0), 10),
            ("BOTTOMPADDING", (0, 1), (-1, 1), 10),
            ("LEFTPADDING", (0, 0), (-1, -1), 12),
            ("RIGHTPADDING", (0, 0), (-1, -1), 12),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("ALIGN", (1, 0), (1, -1), "RIGHT"),
            ("ROUNDEDCORNERS", [6, 6, 6, 6]),
        ]))
        story.append(hero_tbl)
        story.append(Spacer(1, 8))

        # KPI Cards
        if include_kpi and kpi_items:
            story.append(Paragraph("01 · CHỈ SỐ TRỌNG YẾU (KPI OVERVIEW)", s_sec))
            row_items = kpi_items[:4]
            cw = usable_w / max(1, len(row_items))
            cells = []
            for it in row_items:
                cells.append([
                    Paragraph(_html_lib.escape(it["label"]).upper(), s_kl),
                    Paragraph(_html_lib.escape(it["value"]), s_kv),
                    Paragraph(_html_lib.escape(it.get("sub", "")), s_cf),
                ])
            kpi_tbl = Table([cells], colWidths=[cw] * len(row_items))
            kpi_tbl.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, -1), colors.white),
                ("BOX", (0, 0), (-1, -1), 0.5, border_col),
                ("INNERGRID", (0, 0), (-1, -1), 0.5, border_col),
                ("LINEABOVE", (0, 0), (-1, 0), 2.5, accent),
                ("TOPPADDING", (0, 0), (-1, -1), 6),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
                ("LEFTPADDING", (0, 0), (-1, -1), 8),
                ("RIGHTPADDING", (0, 0), (-1, -1), 8),
            ]))
            story.append(kpi_tbl)
            story.append(Spacer(1, 9))

        # Executive Brief
        if include_brief and brief_obj:
            story.append(Paragraph("02 · TÓM TẮT ĐIỀU HÀNH (LA ROHA AGENT)", s_sec))
            brief_lines = [Paragraph(_html_lib.escape(_dash_strip_md(brief_obj.get("headline", ""))), s_lead)]
            for hl in brief_obj.get("highlights", []):
                brief_lines.append(Paragraph(f"• {_html_lib.escape(_dash_strip_md(hl))}", s_body))
            if include_notes and brief_obj.get("chart_notes"):
                brief_lines.append(Spacer(1, 4))
                brief_lines.append(Paragraph("Chi tiết đọc số tự động từng biểu đồ:", s_ct))
                for n in brief_obj.get("chart_notes", []):
                    brief_lines.append(Paragraph(f"– {_html_lib.escape(_dash_strip_md(n))}", s_cf))
            bt = Table([[brief_lines]], colWidths=[usable_w])
            bt.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, -1), accent_soft),
                ("BOX", (0, 0), (-1, -1), 0.5, border_col),
                ("LINEBEFORE", (0, 0), (0, -1), 3.2, accent),
                ("TOPPADDING", (0, 0), (-1, -1), 8),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
                ("LEFTPADDING", (0, 0), (-1, -1), 10),
                ("RIGHTPADDING", (0, 0), (-1, -1), 10),
            ]))
            story.append(bt)
            story.append(Spacer(1, 8))

        # Charts
        if charts_list:
            cpp = max(1, int(charts_per_page))
            n_cols = 1 if cpp == 1 else (2 if cpp in (2, 4) else (3 if is_landscape else 1))
            n_rows = (cpp + n_cols - 1) // n_cols
            for p_start in range(0, len(charts_list), cpp):
                if p_start > 0 or include_kpi or include_brief:
                    story.append(PageBreak())
                chunk = charts_list[p_start: p_start + cpp]
                story.append(Paragraph(f"03 · BIỂU ĐỒ TRỰC QUAN ({p_start + 1}–{p_start + len(chunk)} / {len(charts_list)})", s_sec))
                col_w = usable_w / n_cols
                cell_img_w = col_w - 14
                cell_img_h = min((usable_h - 32 * mm) / max(1, n_rows) - 26, 95 * mm)
                grid_rows = []
                for r_start in range(0, len(chunk), n_cols):
                    row_specs = chunk[r_start: r_start + n_cols]
                    row_cells = []
                    for c_i, c_spec in enumerate(row_specs):
                        g_idx = p_start + r_start + c_i + 1
                        uid = c_spec.get("uid", f"c_{g_idx}")
                        img_stream = io.BytesIO(chart_img_map[uid])
                        rl_img = RLImage(img_stream, width=cell_img_w, height=cell_img_h, kind="proportional")
                        cell_content = [
                            Paragraph(f"#{g_idx:02d} · {_html_lib.escape(str(c_spec.get('title', '')))} [{_html_lib.escape(str(c_spec.get('chart_type', '')))}]", s_ct),
                            Spacer(1, 3),
                            rl_img,
                            Spacer(1, 2),
                            Paragraph(f"Nguồn: {_html_lib.escape(str(c_spec.get('section', '')))} | {_html_lib.escape(str(c_spec.get('x_col', '')))} → {_html_lib.escape(str(c_spec.get('y_col', '')))}", s_cf),
                        ]
                        row_cells.append(cell_content)
                    while len(row_cells) < n_cols:
                        row_cells.append([Paragraph("", s_cf)])
                    grid_rows.append(row_cells)
                gt = Table(grid_rows, colWidths=[col_w] * n_cols)
                gt.setStyle(TableStyle([
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                    ("BOX", (0, 0), (-1, -1), 0.5, border_col),
                    ("INNERGRID", (0, 0), (-1, -1), 0.5, border_col),
                    ("TOPPADDING", (0, 0), (-1, -1), 6),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
                    ("LEFTPADDING", (0, 0), (-1, -1), 6),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 6),
                ]))
                story.append(gt)

        # Pivot Tables
        if include_pivots and pivots_dict:
            valid_pvs = [(k, v) for k, v in pivots_dict.items() if v.get("records")]
            if valid_pvs:
                story.append(PageBreak())
                story.append(Paragraph("04 · BẢNG SỐ LIỆU TỔNG HỢP (PIVOT TABLES)", s_sec))
                for _, pv_item in valid_pvs:
                    df_pv = pd.DataFrame(pv_item.get("records", [])).head(25)
                    story.append(Paragraph(_html_lib.escape(str(pv_item.get("title", "Bảng Pivot"))), s_ct))
                    story.append(Spacer(1, 3))
                    data_rows = [[Paragraph(_html_lib.escape(str(c)), s_th) for c in df_pv.columns]]
                    for _, rw in df_pv.iterrows():
                        data_rows.append([Paragraph(_html_lib.escape(str(val)), s_td) for val in rw.tolist()])
                    pt = Table(data_rows, colWidths=[usable_w / max(1, len(df_pv.columns))] * len(df_pv.columns), repeatRows=1)
                    pt.setStyle(TableStyle([
                        ("BACKGROUND", (0, 0), (-1, 0), accent),
                        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
                        ("GRID", (0, 0), (-1, -1), 0.4, border_col),
                        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                        ("TOPPADDING", (0, 0), (-1, -1), 3.5),
                        ("BOTTOMPADDING", (0, 0), (-1, -1), 3.5),
                    ]))
                    story.append(pt)
                    story.append(Spacer(1, 10))

        def _footer(canvas, d):
            canvas.saveState()
            canvas.setFont(f_reg, 7)
            canvas.setFillColor(text_muted)
            canvas.drawString(12 * mm, 6.5 * mm, f"Executive Dashboard · La Roha Agent | Xuất lúc {now_str}")
            canvas.drawRightString(pagesize[0] - 12 * mm, 6.5 * mm, f"Trang {d.page}")
            canvas.restoreState()

        doc.build(story, onFirstPage=_footer, onLaterPages=_footer)
        return buf.getvalue()

    def _dash_export_pdf_bundle(
        doc_title, ds_label, brand_hex, is_landscape, charts_per_page,
        kpi_items, brief_obj, charts_list, pivots_dict,
        include_kpi, include_brief, include_pivots, include_notes
    ):
        """Render ảnh biểu đồ 1 lần rồi chọn engine PDF tốt nhất hiện có."""
        chart_img_map = {}
        img_backends = set()
        for g_idx, c_spec in enumerate(charts_list, start=1):
            uid = c_spec.get("uid", f"c_{g_idx}")
            png_bytes, backend_name = _dash_render_chart_png(c_spec, brand_hex, width_px=960, height_px=520)
            chart_img_map[uid] = png_bytes
            img_backends.add(backend_name)

        chart_engine_lbl = " + ".join(sorted(img_backends)) if img_backends else "N/A"
        errors = []

        # Ưu tiên 1: WeasyPrint (bố cục HTML/CSS Dashboard đẹp nhất)
        try:
            pdf_bytes = _dash_build_pdf_weasyprint(
                doc_title, ds_label, brand_hex, is_landscape, charts_per_page,
                kpi_items, brief_obj, charts_list, pivots_dict,
                include_kpi, include_brief, include_pivots, include_notes,
                chart_img_map,
            )
            return pdf_bytes, "WeasyPrint", chart_engine_lbl
        except Exception as e_wp:
            errors.append(f"WeasyPrint: {e_wp}")

        # Ưu tiên 2: ReportLab (đa nền tảng, hỗ trợ Unicode tiếng Việt)
        try:
            pdf_bytes = _dash_build_pdf_reportlab(
                doc_title, ds_label, brand_hex, is_landscape, charts_per_page,
                kpi_items, brief_obj, charts_list, pivots_dict,
                include_kpi, include_brief, include_pivots, include_notes,
                chart_img_map,
            )
            return pdf_bytes, "ReportLab", chart_engine_lbl
        except Exception as e_rl:
            errors.append(f"ReportLab: {e_rl}")

        raise RuntimeError(
            "Không tìm thấy thư viện xuất PDF khả dụng. "
            "Vui lòng cài: pip install reportlab matplotlib (hoặc weasyprint). "
            f"Chi tiết: {' | '.join(errors)}"
        )

    # --------------------------------------------------------------------------
    # 1. KHỞI TẠO STATE RIÊNG CHO TAB 3 (KHÔNG ẢNH HƯỞNG BÁO CÁO KHÁC)
    # --------------------------------------------------------------------------
    brand_hex = _dash_normalize_hex(primary_color)
    brand_dark = _dash_mix_hex(brand_hex, "#0F172A", 0.55)
    brand_soft = _dash_mix_hex(brand_hex, "#FFFFFF", 0.92)
    brand_border = _dash_mix_hex(brand_hex, "#CBD5E1", 0.65)

    st.session_state.setdefault(charts_store_key, {})
    st.session_state.setdefault(pivots_store_key, {})

    auto_click_key = f"exec_dash_auto_clicks_{dataset_sig}"
    auto_slots_key = f"exec_dash_auto_slots_{dataset_sig}"
    auto_used_sigs_key = f"exec_dash_auto_used_sigs_{dataset_sig}"
    auto_last_slot_key = f"exec_dash_last_slot_{dataset_sig}"
    auto_slot_batches_key = f"exec_dash_slot_batches_{dataset_sig}"
    # State PDF Dashboard độc lập hoàn toàn với phần Xuất báo cáo
    dash_pdf_bytes_key = f"exec_dash_pdf_bytes_{dataset_sig}"
    dash_pdf_meta_key = f"exec_dash_pdf_meta_{dataset_sig}"

    st.session_state.setdefault(auto_click_key, 0)
    st.session_state.setdefault(auto_slots_key, [[], [], []])
    st.session_state.setdefault(auto_used_sigs_key, [])
    st.session_state.setdefault(auto_last_slot_key, None)
    st.session_state.setdefault(auto_slot_batches_key, [None, None, None])
    dash_flash_key = f"exec_dash_flash_{dataset_sig}"
    _pending_flash = st.session_state.pop(dash_flash_key, None)
    if _pending_flash:
        st.toast(_pending_flash[0], icon=_pending_flash[1])

    raw_sources_dash = {
        tbl_name: df_raw
        for tbl_name, df_raw in active_tables.items()
        if df_raw is not None and not df_raw.empty
    }

    # --------------------------------------------------------------------------
    # 2. CSS RIÊNG BIỆT (SCOPED .exec-dash-*)
    # --------------------------------------------------------------------------
    st.markdown(f"""
    <style>
      .exec-dash-hero {{
        background: linear-gradient(125deg, {brand_dark} 0%, {brand_hex} 100%);
        color: #FFFFFF;
        border-radius: 14px;
        padding: 18px 22px;
        margin-bottom: 14px;
        display: flex;
        flex-wrap: wrap;
        justify-content: space-between;
        align-items: center;
        gap: 14px;
        box-shadow: 0 8px 22px rgba(15, 23, 42, 0.14);
      }}
      .exec-dash-hero-title {{
        font-size: 1.32rem;
        font-weight: 800;
        letter-spacing: 0.3px;
        margin: 0 0 4px 0;
        line-height: 1.25;
      }}
      .exec-dash-hero-sub {{
        font-size: 0.85rem;
        opacity: 0.9;
        margin: 0;
      }}
      .exec-dash-pills {{
        display: flex;
        flex-wrap: wrap;
        gap: 8px;
      }}
      .exec-dash-pill {{
        background: rgba(255, 255, 255, 0.16);
        border: 1px solid rgba(255, 255, 255, 0.28);
        border-radius: 10px;
        padding: 7px 13px;
        text-align: center;
        min-width: 82px;
        backdrop-filter: blur(4px);
      }}
      .exec-dash-pill .val {{
        display: block;
        font-size: 1.08rem;
        font-weight: 800;
        line-height: 1.2;
      }}
      .exec-dash-pill .lbl {{
        display: block;
        font-size: 0.68rem;
        text-transform: uppercase;
        letter-spacing: 0.5px;
        opacity: 0.88;
      }}
      .exec-dash-sec-title {{
        display: flex;
        align-items: center;
        gap: 8px;
        font-size: 0.78rem;
        font-weight: 800;
        text-transform: uppercase;
        letter-spacing: 0.9px;
        color: {brand_hex};
        border-bottom: 1.5px solid #E2E8F0;
        padding-bottom: 5px;
        margin: 14px 0 10px 0;
      }}
      .exec-dash-sec-num {{
        background: {brand_soft};
        color: {brand_hex};
        border: 1px solid {brand_border};
        border-radius: 5px;
        padding: 1px 6px;
        font-size: 0.72rem;
      }}
      .exec-dash-slot-grid {{
        display: grid;
        grid-template-columns: repeat(3, 1fr);
        gap: 10px;
        margin: 4px 0 10px 0;
      }}
      .exec-dash-slot {{
        border: 1px solid #E2E8F0;
        border-radius: 10px;
        padding: 8px 12px;
        background: #F8FAFC;
        font-size: 0.78rem;
      }}
      .exec-dash-slot.active {{
        background: #FFFFFF;
        border-color: {brand_border};
        border-left: 4px solid {brand_hex};
      }}
      .exec-dash-slot.next-add {{
        background: {brand_soft};
        border: 1.5px dashed {brand_hex};
      }}
      .exec-dash-slot.next-replace {{
        background: #FFFBEB;
        border: 1.5px dashed #D97706;
      }}
      .exec-dash-slot-top {{
        display: flex;
        justify-content: space-between;
        align-items: center;
        font-weight: 700;
        color: #0F172A;
        margin-bottom: 2px;
      }}
      .exec-dash-brief {{
        background: {brand_soft};
        border: 1px solid {brand_border};
        border-left: 4px solid {brand_hex};
        border-radius: 10px;
        padding: 12px 16px;
        margin-bottom: 6px;
      }}
      .exec-dash-chart-head {{
        display: flex;
        align-items: flex-start;
        justify-content: space-between;
        gap: 8px;
        min-height: 2.7em;
        border-bottom: 1px solid #F1F5F9;
        padding-bottom: 6px;
        margin-bottom: 2px;
      }}
      .exec-dash-chart-idx {{
        background: {brand_hex};
        color: #FFFFFF;
        font-size: 0.70rem;
        font-weight: 700;
        border-radius: 5px;
        padding: 2px 6px;
        white-space: nowrap;
      }}
      .exec-dash-chart-title {{
        font-size: 0.87rem;
        font-weight: 700;
        color: #0F172A;
        line-height: 1.3;
        flex: 1;
      }}
      .exec-dash-badge {{
        background: {brand_soft};
        color: {brand_hex};
        border: 1px solid {brand_border};
        font-size: 0.67rem;
        font-weight: 700;
        padding: 2px 7px;
        border-radius: 99px;
        white-space: nowrap;
      }}
      .exec-dash-badge-new {{
        background: #FEF3C7;
        color: #92400E;
        border: 1px solid #FCD34D;
        font-size: 0.66rem;
        font-weight: 700;
        padding: 1px 6px;
        border-radius: 99px;
        margin-left: 4px;
      }}
      .exec-dash-pdf-head {{
        display: flex;
        justify-content: space-between;
        align-items: center;
        flex-wrap: wrap;
        gap: 8px;
        margin-bottom: 8px;
      }}
      .exec-dash-pdf-pill {{
        background: #ECFDF5;
        color: #065F46;
        border: 1px solid #A7F3D0;
        font-size: 0.72rem;
        font-weight: 700;
        padding: 3px 9px;
        border-radius: 99px;
      }}
      @media (max-width: 900px) {{
        .exec-dash-slot-grid {{ grid-template-columns: 1fr; }}
      }}
    </style>
    """, unsafe_allow_html=True)

    # Guard nếu dữ liệu rỗng
    if not raw_sources_dash:
        st.warning("Chưa có bảng dữ liệu hợp lệ để dựng Executive Dashboard. Vui lòng nạp dữ liệu trước.")
    else:
        saved_charts_dict = st.session_state.get(charts_store_key, {})
        saved_pivots_dict = st.session_state.get(pivots_store_key, {})
        auto_slots = st.session_state[auto_slots_key]
        slot_batches = st.session_state[auto_slot_batches_key]
        click_cnt = int(st.session_state[auto_click_key])

        auto_cnt_now = sum(1 for sp in saved_charts_dict.values() if sp.get("is_auto"))
        manual_cnt_now = len(saved_charts_dict) - auto_cnt_now
        next_click = click_cnt + 1
        next_target_slot = (next_click - 1) % 3
        is_next_replace = len(auto_slots[next_target_slot]) > 0

        # ----------------------------------------------------------------------
        # 3. HERO HEADER EXECUTIVE DASHBOARD
        # ----------------------------------------------------------------------
        st.markdown(f"""
        <div class="exec-dash-hero">
          <div>
            <div class="exec-dash-hero-title">🎛️ EXECUTIVE DASHBOARD — LA ROHA AGENT</div>
            <p class="exec-dash-hero-sub">
              Bộ dữ liệu: <strong>{_html_lib.escape(str(dataset_label))}</strong> &nbsp;·&nbsp;
              Chuẩn trình bày đa tầng: KPI → Tóm tắt điều hành → Lưới biểu đồ → Bảng Pivot &amp; Xuất PDF độc lập
            </p>
          </div>
          <div class="exec-dash-pills">
            <div class="exec-dash-pill"><span class="val">{len(saved_charts_dict)}</span><span class="lbl">Biểu đồ</span></div>
            <div class="exec-dash-pill"><span class="val">{auto_cnt_now}/9</span><span class="lbl">Agent Slot</span></div>
            <div class="exec-dash-pill"><span class="val">Lần {click_cnt}</span><span class="lbl">Đã tạo</span></div>
            <div class="exec-dash-pill"><span class="val">{len(saved_pivots_dict)}</span><span class="lbl">Bảng Pivot</span></div>
          </div>
        </div>
        """, unsafe_allow_html=True)

        # ----------------------------------------------------------------------
        # 4. THANH ĐIỀU KHIỂN TRUNG TÂM & NÚT "AGENT TỰ TẠO DASHBOARD"
        # ----------------------------------------------------------------------
        with st.container(border=True):
            d_ctrl1, d_ctrl2, d_ctrl3, d_ctrl4, d_ctrl5 = st.columns([1.45, 1.2, 0.9, 1.55, 0.72])
            with d_ctrl1:
                dash_kpi_tbl = st.selectbox(
                    "Nguồn KPI tổng quan:",
                    list(raw_sources_dash.keys()),
                    key=f"dash_kpi_tbl_{dataset_sig}",
                )
            with d_ctrl2:
                layout_mode = st.selectbox(
                    "Bố cục hiển thị:",
                    ["3_col", "bento", "2_col", "1_col"],
                    format_func=lambda m: {
                        "3_col": "3 cột / hàng (Chuẩn 1 đợt = 1 hàng)",
                        "bento": "Bento nổi bật (1 lớn + 2 vừa)",
                        "2_col": "2 cột / hàng (Cân đối)",
                        "1_col": "1 cột toàn chiều ngang",
                    }[m],
                    key=f"dash_layout_mode_{dataset_sig}",
                )
            with d_ctrl3:
                chart_height = st.selectbox(
                    "Chiều cao:",
                    [310, 360, 440],
                    index=0,
                    format_func=lambda h: f"{h} px",
                    key=f"dash_height_{dataset_sig}",
                )
            with d_ctrl4:
                st.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
                btn_help = (
                    f"Lần bấm tiếp theo (Lần {next_click}): "
                    + (
                        f"Tạo 3 biểu đồ mới THẾ CHỖ 3 biểu đồ ở Nhóm {next_target_slot + 1}."
                        if is_next_replace
                        else f"Thêm 3 biểu đồ mới vào Nhóm {next_target_slot + 1}."
                    )
                )
                auto_build_clicked = st.button(
                    "🤖 Agent tự tạo Dashboard",
                    key=f"auto_dash_btn_{dataset_sig}",
                    type="primary",
                    help=btn_help,
                    use_container_width=True,
                )
            with d_ctrl5:
                st.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
                reset_agent_clicked = st.button(
                    "↺ Đặt lại",
                    key=f"auto_dash_reset_{dataset_sig}",
                    help="Chỉ xóa các biểu đồ do Agent tự tạo & đưa vòng xoay về Lần 0 (giữ nguyên biểu đồ chọn từ Tab 2).",
                    use_container_width=True,
                )

            # Thanh trạng thái trực quan 3 Nhóm (Ring Buffer: 3 đợt x 3 biểu đồ = tối đa 9)
            slot_cards_html = []
            for s_idx in range(3):
                active_uids_in_slot = [u for u in auto_slots[s_idx] if u in saved_charts_dict]
                auto_slots[s_idx] = active_uids_in_slot
                s_batch = slot_batches[s_idx]
                cls = "exec-dash-slot"
                if s_idx == next_target_slot:
                    cls += " next-replace" if is_next_replace else " next-add"
                    tag_txt = f"Lần {next_click}: Thay thế nhóm này" if is_next_replace else f"Lần {next_click}: Thêm vào đây"
                    tag_color = "#B45309" if is_next_replace else brand_hex
                elif active_uids_in_slot:
                    cls += " active"
                    tag_txt = f"Đợt {s_batch}" if s_batch else "Đang hiển thị"
                    tag_color = "#0F766E"
                else:
                    tag_txt = "Trống"
                    tag_color = "#64748B"

                sub_txt = (
                    f"{len(active_uids_in_slot)} biểu đồ đang ghim (Vị trí #{s_idx * 3 + 1}–#{s_idx * 3 + 3})"
                    if active_uids_in_slot
                    else "Chưa có biểu đồ (tối đa 3 biểu đồ)"
                )
                if st.session_state[auto_last_slot_key] == s_idx and active_uids_in_slot:
                    sub_txt += " · Vừa cập nhật"

                slot_cards_html.append(f"""
                <div class="{cls}">
                  <div class="exec-dash-slot-top">
                    <span>Nhóm {s_idx + 1} (3 ô)</span>
                    <span style="color:{tag_color};font-size:0.70rem;">{tag_txt}</span>
                  </div>
                  <div style="color:#475569;font-size:0.72rem;">{sub_txt}</div>
                </div>
                """)
            st.markdown(f'<div class="exec-dash-slot-grid">{"".join(slot_cards_html)}</div>', unsafe_allow_html=True)

        # ----------------------------------------------------------------------
        # 5. XỬ LÝ LOGIC NÚT ĐẶT LẠI & XOAY VÒNG 3x3 (LẦN 1/2/3 THÊM, LẦN 4 THẾ CHỖ LẦN 1)
        # ----------------------------------------------------------------------
        if reset_agent_clicked:
            current_dict = st.session_state[charts_store_key]
            st.session_state[charts_store_key] = {
                k: v for k, v in current_dict.items() if not v.get("is_auto")
            }
            st.session_state[auto_click_key] = 0
            st.session_state[auto_slots_key] = [[], [], []]
            st.session_state[auto_used_sigs_key] = []
            st.session_state[auto_last_slot_key] = None
            st.session_state[auto_slot_batches_key] = [None, None, None]
            st.rerun()

        if auto_build_clicked:
            new_click_num = int(st.session_state[auto_click_key]) + 1
            target_slot = (new_click_num - 1) % 3  # Lần 1->0, 2->1, 3->2, 4->0 (thế chỗ lần 1), 5->1, 6->2...

            current_dict = st.session_state[charts_store_key]
            # Tách nhóm biểu đồ Agent theo đúng slot & giữ nguyên biểu đồ thủ công từ Tab 2
            slot_buckets = {0: [], 1: [], 2: []}
            manual_items = []
            for uid, spec in current_dict.items():
                if spec.get("is_auto"):
                    s_of_spec = spec.get("agent_slot")
                    if s_of_spec in (0, 1, 2):
                        slot_buckets[s_of_spec].append((uid, spec))
                    else:
                        matched_slot = next((si for si in range(3) if uid in auto_slots[si]), 0)
                        slot_buckets[matched_slot].append((uid, spec))
                else:
                    manual_items.append((uid, spec))

            # Lấy signature đang hiển thị & lịch sử để tránh trùng
            other_active_sigs = set()
            for si in range(3):
                if si != target_slot:
                    for _, sp in slot_buckets[si]:
                        if sp.get("agent_sig"):
                            other_active_sigs.add(sp["agent_sig"])
            target_old_sigs = {
                sp["agent_sig"] for _, sp in slot_buckets[target_slot] if sp.get("agent_sig")
            }
            used_sigs = list(st.session_state[auto_used_sigs_key])

            pool = _dash_build_chart_candidate_pool(raw_sources_dash)
            picked = _dash_pick_next_batch(
                pool=pool,
                sources_dict=raw_sources_dash,
                target_slot=target_slot,
                batch_num=new_click_num,
                other_active_sigs=other_active_sigs,
                target_old_sigs=target_old_sigs,
                used_sigs=used_sigs,
            )

            if not picked:
                st.toast("Chưa đủ cột số/phân loại để tự tạo biểu đồ mới từ dữ liệu hiện tại.", icon="⚠️")
            else:
                replaced_existing = len(slot_buckets[target_slot]) > 0
                new_slot_pairs = [(spec["uid"], spec) for _, spec in picked]
                slot_buckets[target_slot] = new_slot_pairs  # Ghi đè TẠI ĐÚNG VỊ TRÍ của target_slot!

                # Dựng lại dict giữ thứ tự: Nhóm 1 -> Nhóm 2 -> Nhóm 3 -> Thủ công (Tab 2)
                rebuilt_charts = {}
                for si in range(3):
                    for uid, spec in slot_buckets[si]:
                        rebuilt_charts[uid] = spec
                for uid, spec in manual_items:
                    rebuilt_charts[uid] = spec

                st.session_state[charts_store_key] = rebuilt_charts
                auto_slots[target_slot] = [uid for uid, _ in new_slot_pairs]
                st.session_state[auto_slots_key] = auto_slots

                for cand, _ in picked:
                    if cand["sig"] not in used_sigs:
                        used_sigs.append(cand["sig"])
                st.session_state[auto_used_sigs_key] = used_sigs
                st.session_state[auto_click_key] = new_click_num
                st.session_state[auto_last_slot_key] = target_slot
                slot_batches[target_slot] = new_click_num
                st.session_state[auto_slot_batches_key] = slot_batches

                if replaced_existing:
                    st.session_state[dash_flash_key] = (
                        f"Đợt {new_click_num}: Đã tạo {len(new_slot_pairs)} biểu đồ mới thế chỗ Nhóm {target_slot + 1}!",
                        "🔄",
                    )
                else:
                    st.session_state[dash_flash_key] = (
                        f"Đợt {new_click_num}: Đã thêm {len(new_slot_pairs)} biểu đồ mới vào Nhóm {target_slot + 1}!",
                        "✨",
                    )
                st.rerun()

        # ----------------------------------------------------------------------
        # 6. TẦNG 1: KPI CARDS TỔNG QUAN
        # ----------------------------------------------------------------------
        st.markdown(
            f'<div class="exec-dash-sec-title"><span class="exec-dash-sec-num">01</span> '
            f'Chỉ số trọng yếu (KPI Overview) — Nguồn: {_html_lib.escape(str(dash_kpi_tbl))}</div>',
            unsafe_allow_html=True,
        )
        df_dash_kpi = raw_sources_dash[dash_kpi_tbl].loc[:, ~raw_sources_dash[dash_kpi_tbl].columns.duplicated()].copy()
        dash_kpis = compute_powerbi_kpi_cards(df_dash_kpi)
        render_powerbi_kpi_cards(dash_kpis)

        # Lấy lại danh sách biểu đồ sau cập nhật
        charts_all_dash = list(st.session_state.get(charts_store_key, {}).values())
        brief_data = None

        # ----------------------------------------------------------------------
        # 7. TẦNG 2: EXECUTIVE SUMMARY (TÓM TẮT ĐIỀU HÀNH TỪ AGENT)
        # ----------------------------------------------------------------------
        charts_on_dash = []
        if not charts_all_dash:
            st.markdown(
                '<div class="exec-dash-sec-title"><span class="exec-dash-sec-num">02</span> Bắt đầu nhanh</div>',
                unsafe_allow_html=True,
            )
            with st.container(border=True):
                st.markdown("#### 📭 Dashboard hiện chưa có biểu đồ nào")
                e1, e2 = st.columns(2)
                with e1:
                    st.markdown(
                        "**Cách 1 — Tự động bằng Agent (Khuyên dùng):**\n"
                        "- Nhấp **🤖 Agent tự tạo Dashboard** lần 1 → thêm **3 biểu đồ** vào Nhóm 1.\n"
                        "- Nhấp lần 2 → thêm **3 biểu đồ mới** vào Nhóm 2.\n"
                        "- Nhấp lần 3 → thêm **3 biểu đồ mới** vào Nhóm 3 (tổng **9**).\n"
                        "- Nhấp lần 4 → tạo **3 biểu đồ mới thế chỗ** Nhóm 1 (đầu tiên)."
                    )
                with e2:
                    st.markdown(
                        "**Cách 2 — Tự chọn từ Tab 2:**\n"
                        "- Chuyển sang **Tab 2 (Visualize graph)**.\n"
                        "- Tick chọn các biểu đồ bạn muốn đưa lên Dashboard.\n"
                        "- Các biểu đồ thủ công sẽ luôn được giữ lại an toàn ngay cả khi Agent xoay vòng nhóm biểu đồ tự động."
                    )
        else:
            brief_data = synthesize_dashboard_executive_brief(charts_all_dash, dash_kpis, dataset_label)
            st.markdown(
                '<div class="exec-dash-sec-title"><span class="exec-dash-sec-num">02</span> '
                'Tóm tắt điều hành (La Roha Agent — Executive Summary)</div>',
                unsafe_allow_html=True,
            )
            st.markdown(
                f'<div class="exec-dash-brief">'
                f'<div style="font-size:0.96rem;font-weight:700;color:#0F172A;">{_dash_md_to_html(brief_data.get("headline", ""))}</div>'
                f'</div>',
                unsafe_allow_html=True,
            )
            hls = brief_data.get("highlights", [])
            if hls:
                with st.container(border=True):
                    hl_c1, hl_c2 = st.columns(2)
                    for i_hl, hl_txt in enumerate(hls):
                        with (hl_c1 if i_hl % 2 == 0 else hl_c2):
                            st.markdown(f"• {hl_txt}")
                    if brief_data.get("chart_notes"):
                        with st.expander("📑 Chi tiết đọc số tự động từng biểu đồ trên Dashboard", expanded=False):
                            for note in brief_data["chart_notes"]:
                                st.markdown(f"- {note}")

            # ------------------------------------------------------------------
            # 8. TẦNG 3: LƯỚI BIỂU ĐỒ DASHBOARD ĐA BỐ CỤC (3 CỘT / BENTO / 2 CỘT / 1 CỘT)
            # ------------------------------------------------------------------
            st.markdown(
                '<div class="exec-dash-sec-title"><span class="exec-dash-sec-num">03</span> '
                'Không gian biểu đồ trực quan (Visual Analytics Canvas)</div>',
                unsafe_allow_html=True,
            )

            f_bar1, f_bar2 = st.columns([2.2, 1.4])
            with f_bar1:
                auto_len = sum(1 for c in charts_all_dash if c.get("is_auto"))
                manual_len = len(charts_all_dash) - auto_len
                view_filter = st.radio(
                    "Lọc nguồn biểu đồ:",
                    ["all", "auto", "manual"],
                    horizontal=True,
                    label_visibility="collapsed",
                    format_func=lambda v: {
                        "all": f"Tất cả ({len(charts_all_dash)})",
                        "auto": f"Agent tự tạo ({auto_len})",
                        "manual": f"Chọn từ Tab 2 ({manual_len})",
                    }[v],
                    key=f"dash_view_filter_{dataset_sig}",
                )
            with f_bar2:
                st.caption(
                    f"Hiển thị **{layout_mode.replace('_col', ' cột/hàng').replace('bento', 'Bento 1 lớn + 2 vừa')}** "
                    f"· Chiều cao chuẩn **{chart_height}px**"
                )

            if view_filter == "auto":
                charts_on_dash = [c for c in charts_all_dash if c.get("is_auto")]
            elif view_filter == "manual":
                charts_on_dash = [c for c in charts_all_dash if not c.get("is_auto")]
            else:
                charts_on_dash = charts_all_dash

            def _dash_render_single_card(c_spec, display_idx, target_h, card_key_suffix):
                c_uid = c_spec.get("uid", f"idx_{display_idx}")
                c_type = str(c_spec.get("chart_type", "Chart"))
                c_title = str(c_spec.get("title", "Biểu đồ"))
                is_just_updated = (
                    c_spec.get("is_auto")
                    and c_spec.get("agent_slot") == st.session_state[auto_last_slot_key]
                    and c_spec.get("agent_batch") == st.session_state[auto_click_key]
                )
                new_pill = '<span class="exec-dash-badge-new">MỚI</span>' if is_just_updated else ""

                with st.container(border=True):
                    st.markdown(
                        f'<div class="exec-dash-chart-head">'
                        f'<span class="exec-dash-chart-idx">#{display_idx:02d}</span>'
                        f'<span class="exec-dash-chart-title">{_html_lib.escape(c_title)}{new_pill}</span>'
                        f'<span class="exec-dash-badge">{_html_lib.escape(c_type)}</span>'
                        f'</div>',
                        unsafe_allow_html=True,
                    )
                    try:
                        fig_d = render_plotly_from_chart_spec(
                            c_spec,
                            primary_color=brand_hex,
                            height=int(target_h),
                        )
                        fig_d = _dash_polish_plotly_fig(fig_d, brand_hex, int(target_h), c_type)
                    except Exception:
                        fig_d = None
                    if fig_d is not None:
                        st.plotly_chart(
                            fig_d,
                            use_container_width=True,
                            config={"displaylogo": False},
                            key=f"dash_plt_{dataset_sig}_{c_uid}_{card_key_suffix}",
                        )
                    else:
                        st.warning(f"Không thể hiển thị biểu đồ: {c_title}")

                    foot_l, foot_z, foot_r = st.columns([2.6, 0.72, 0.78])
                    with foot_l:
                        st.caption(
                            f"**{c_spec.get('section', 'Power BI')}** · "
                            f"`{c_spec.get('x_col', '')}` → `{c_spec.get('y_col', '')}`"
                        )
                    with foot_z:
                        if hasattr(st, "popover"):
                            with st.popover("⤢", help="Phóng to xem chi tiết", use_container_width=True):
                                st.markdown(f"**{c_title}**")
                                try:
                                    fig_big = render_plotly_from_chart_spec(c_spec, primary_color=brand_hex, height=440)
                                    fig_big = _dash_polish_plotly_fig(fig_big, brand_hex, 440, c_type)
                                except Exception:
                                    fig_big = None
                                if fig_big is not None:
                                    st.plotly_chart(
                                        fig_big,
                                        use_container_width=True,
                                        config={"displaylogo": False},
                                        key=f"dash_plt_big_{dataset_sig}_{c_uid}_{card_key_suffix}",
                                    )
                                df_prev = pd.DataFrame(c_spec.get("records", []))
                                if not df_prev.empty:
                                    st.dataframe(df_prev, use_container_width=True, hide_index=True, height=180)
                        else:
                            st.caption("🔍")
                    with foot_r:
                        if st.button("🗑️ Gỡ", key=f"dash_rm_{dataset_sig}_{c_uid}_{card_key_suffix}", use_container_width=True):
                            st.session_state[charts_store_key].pop(c_uid, None)
                            for si in range(3):
                                if c_uid in st.session_state[auto_slots_key][si]:
                                    st.session_state[auto_slots_key][si] = [
                                        u for u in st.session_state[auto_slots_key][si] if u != c_uid
                                    ]
                            st.rerun()

            if not charts_on_dash:
                st.info("Không có biểu đồ nào thuộc bộ lọc đang chọn. Hãy chuyển về **Tất cả** hoặc thêm biểu đồ mới.")
            elif layout_mode == "bento":
                # Bố cục Bento chuẩn: mỗi cụm 3 biểu đồ = 1 biểu đồ hero toàn ngang + 2 biểu đồ cân đối bên dưới
                for g_start in range(0, len(charts_on_dash), 3):
                    grp_items = charts_on_dash[g_start: g_start + 3]
                    _dash_render_single_card(grp_items[0], g_start + 1, int(chart_height) + 40, f"bento_{g_start}_0")
                    if len(grp_items) > 1:
                        b_cols = st.columns(2)
                        for b_i, b_spec in enumerate(grp_items[1:]):
                            with b_cols[b_i]:
                                _dash_render_single_card(b_spec, g_start + 2 + b_i, int(chart_height), f"bento_{g_start}_{b_i + 1}")
            else:
                grid_cols_num = {"3_col": 3, "2_col": 2, "1_col": 1}[layout_mode]
                for row_start in range(0, len(charts_on_dash), grid_cols_num):
                    row_items = charts_on_dash[row_start: row_start + grid_cols_num]
                    cols_grid = st.columns(grid_cols_num)
                    for col_i, c_spec in enumerate(row_items):
                        with cols_grid[col_i]:
                            _dash_render_single_card(
                                c_spec,
                                row_start + col_i + 1,
                                int(chart_height),
                                f"grid_{row_start}_{col_i}",
                            )
        # ----------------------------------------------------------------------
        # 9. TẦNG 4: BẢNG SỐ LIỆU TỔNG HỢP (PIVOT TABLES) ĐÍNH KÈM
        # ----------------------------------------------------------------------
        if saved_pivots_dict:
            st.markdown(
                f'<div class="exec-dash-sec-title"><span class="exec-dash-sec-num">04</span> '
                f'Bảng số liệu tổng hợp (Pivot Tables) đính kèm ({len(saved_pivots_dict)} bảng)</div>',
                unsafe_allow_html=True,
            )
            for pv_id, pv_item in list(saved_pivots_dict.items()):
                df_pv_show = pd.DataFrame(pv_item.get("records", []))
                pv_title = pv_item.get("title", "Bảng Pivot")
                shape_txt = f"{len(df_pv_show)} dòng × {len(df_pv_show.columns)} cột" if not df_pv_show.empty else "Trống"
                with st.expander(f"📊 {pv_title}  ·  ({shape_txt})", expanded=True):
                    if not df_pv_show.empty:
                        st.dataframe(df_pv_show, use_container_width=True, hide_index=True)
                        csv_bytes = df_pv_show.to_csv(index=False).encode("utf-8-sig")
                        st.download_button(
                            "⬇️ Tải bảng Pivot (CSV)",
                            data=csv_bytes,
                            file_name=f"pivot_{re.sub(r'[^a-zA-Z0-9_-]+', '_', str(pv_id))[:30]}.csv",
                            mime="text/csv",
                            key=f"dash_pv_csv_{dataset_sig}_{pv_id}",
                        )

        # ----------------------------------------------------------------------
        # 10. TẦNG 5: XUẤT DASHBOARD THÀNH PDF (ĐỘC LẬP HOÀN TOÀN VỚI XUẤT BÁO CÁO)
        # ----------------------------------------------------------------------
        st.markdown(
            '<div class="exec-dash-sec-title"><span class="exec-dash-sec-num">05</span> '
            'Xuất Dashboard thành PDF (Độc lập với Xuất báo cáo)</div>',
            unsafe_allow_html=True,
        )
        with st.container(border=True):
            st.markdown(
                '<div class="exec-dash-pdf-head">'
                '<div style="font-weight:800;font-size:0.98rem;color:#0F172A;">📄 Xuất trọn bộ Executive Dashboard ra file PDF</div>'
                '<span class="exec-dash-pdf-pill">✓ Module độc lập — Không dùng chung với Xuất báo cáo</span>'
                '</div>',
                unsafe_allow_html=True,
            )

            p_r1c1, p_r1c2, p_r1c3, p_r1c4 = st.columns([1.8, 1.15, 1.1, 1.15])
            with p_r1c1:
                pdf_doc_title = st.text_input(
                    "Tiêu đề PDF Dashboard:",
                    value=f"Executive Dashboard — {dataset_label}",
                    key=f"dash_pdf_title_{dataset_sig}",
                )
            with p_r1c2:
                pdf_orientation = st.selectbox(
                    "Khổ giấy & hướng:",
                    ["landscape", "portrait"],
                    format_func=lambda o: "A4 Ngang (Khuyên dùng)" if o == "landscape" else "A4 Dọc",
                    key=f"dash_pdf_orient_{dataset_sig}",
                )
            with p_r1c3:
                pdf_cpp = st.selectbox(
                    "Biểu đồ / trang:",
                    ["auto", 2, 3, 4],
                    format_func=lambda v: "Tự động" if v == "auto" else f"{v} biểu đồ / trang",
                    key=f"dash_pdf_cpp_{dataset_sig}",
                )
            with p_r1c4:
                pdf_scope = st.selectbox(
                    "Phạm vi biểu đồ:",
                    ["all", "filtered"],
                    format_func=lambda v: f"Tất cả ({len(charts_all_dash)})" if v == "all" else f"Theo bộ lọc ({len(charts_on_dash)})",
                    key=f"dash_pdf_scope_{dataset_sig}",
                )

            opt_c1, opt_c2, opt_c3, opt_c4 = st.columns(4)
            with opt_c1:
                pdf_inc_kpi = st.checkbox("Kèm KPI Cards tổng quan", value=True, key=f"dash_pdf_kpi_{dataset_sig}")
            with opt_c2:
                pdf_inc_brief = st.checkbox("Kèm Tóm tắt điều hành", value=True, key=f"dash_pdf_brief_{dataset_sig}")
            with opt_c3:
                pdf_inc_pivots = st.checkbox("Kèm Bảng Pivot đính kèm", value=bool(saved_pivots_dict), key=f"dash_pdf_pivots_{dataset_sig}")
            with opt_c4:
                pdf_inc_notes = st.checkbox("Kèm chi tiết đọc số biểu đồ", value=False, key=f"dash_pdf_notes_{dataset_sig}")

            export_charts_list = charts_all_dash if pdf_scope == "all" else charts_on_dash
            is_land = pdf_orientation == "landscape"
            cpp_val = (3 if is_land else 2) if pdf_cpp == "auto" else int(pdf_cpp)

            cfg_sig = hashlib.md5(
                f"{pdf_doc_title}|{pdf_orientation}|{cpp_val}|{pdf_scope}|"
                f"{pdf_inc_kpi}|{pdf_inc_brief}|{pdf_inc_pivots}|{pdf_inc_notes}|"
                f"{dash_kpi_tbl}|{','.join(c.get('uid', '') for c in export_charts_list)}|"
                f"{','.join(saved_pivots_dict.keys())}".encode("utf-8")
            ).hexdigest()[:12]

            act_c1, act_c2, act_c3 = st.columns([1.4, 1.5, 2.0])
            with act_c1:
                build_pdf_clicked = st.button(
                    "🛠️ Khởi tạo PDF Dashboard",
                    key=f"dash_pdf_build_btn_{dataset_sig}",
                    type="primary",
                    use_container_width=True,
                )

            if build_pdf_clicked:
                if not export_charts_list and not pdf_inc_kpi and not (pdf_inc_pivots and saved_pivots_dict):
                    st.warning("Hãy có ít nhất KPI, 1 biểu đồ hoặc 1 bảng Pivot để xuất Dashboard PDF.")
                else:
                    with st.spinner("Đang kết xuất biểu đồ & đóng gói Dashboard PDF..."):
                        try:
                            kpi_items_pdf = _dash_extract_kpi_items(dash_kpis)
                            brief_pdf = brief_data
                            if pdf_inc_brief and brief_pdf is None and export_charts_list:
                                brief_pdf = synthesize_dashboard_executive_brief(export_charts_list, dash_kpis, dataset_label)
                            pdf_bytes, pdf_engine_used, chart_engine_used = _dash_export_pdf_bundle(
                                doc_title=pdf_doc_title.strip() or f"Executive Dashboard — {dataset_label}",
                                ds_label=dataset_label,
                                brand_hex=brand_hex,
                                is_landscape=is_land,
                                charts_per_page=cpp_val,
                                kpi_items=kpi_items_pdf,
                                brief_obj=brief_pdf,
                                charts_list=export_charts_list,
                                pivots_dict=saved_pivots_dict if pdf_inc_pivots else {},
                                include_kpi=pdf_inc_kpi,
                                include_brief=pdf_inc_brief,
                                include_pivots=pdf_inc_pivots,
                                include_notes=pdf_inc_notes,
                            )
                            safe_ds = re.sub(r"[^a-zA-Z0-9_-]+", "_", str(dataset_label)).strip("_")[:32] or "data"
                            ts_file = datetime.now().strftime("%Y%m%d_%H%M")
                            st.session_state[dash_pdf_bytes_key] = pdf_bytes
                            st.session_state[dash_pdf_meta_key] = {
                                "filename": f"executive_dashboard_{safe_ds}_{ts_file}.pdf",
                                "cfg_sig": cfg_sig,
                                "size_kb": len(pdf_bytes) / 1024.0,
                                "built_at": datetime.now().strftime("%H:%M:%S %d/%m/%Y"),
                                "pdf_engine": pdf_engine_used,
                                "chart_engine": chart_engine_used,
                                "chart_count": len(export_charts_list),
                            }
                            st.toast(f"Đã tạo Dashboard PDF ({len(pdf_bytes) / 1024:.0f} KB) thành công!", icon="📄")
                        except Exception as ex_pdf:
                            st.error(f"Không thể xuất Dashboard PDF: {ex_pdf}")

            pdf_ready_bytes = st.session_state.get(dash_pdf_bytes_key)
            pdf_meta = st.session_state.get(dash_pdf_meta_key)

            with act_c2:
                if pdf_ready_bytes and pdf_meta:
                    st.download_button(
                        label=f"⬇️ Tải PDF Dashboard ({pdf_meta['size_kb']:.0f} KB)",
                        data=pdf_ready_bytes,
                        file_name=pdf_meta["filename"],
                        mime="application/pdf",
                        key=f"dash_pdf_dl_btn_{dataset_sig}",
                        use_container_width=True,
                    )
                else:
                    st.button(
                        "⬇️ Tải PDF Dashboard (Chưa tạo)",
                        disabled=True,
                        key=f"dash_pdf_dl_disabled_{dataset_sig}",
                        use_container_width=True,
                    )

            with act_c3:
                if pdf_meta:
                    stale_note = (
                        " · ⚠️ *Dashboard có thay đổi mới, nên bấm Khởi tạo lại.*"
                        if pdf_meta.get("cfg_sig") != cfg_sig
                        else " · ✅ *Đã đồng bộ mới nhất*"
                    )
                    st.caption(
                        f"Bản PDF tạo lúc **{pdf_meta['built_at']}** "
                        f"({pdf_meta['chart_count']} biểu đồ · Engine: `{pdf_meta['pdf_engine']}` / `{pdf_meta['chart_engine']}`)"
                        f"{stale_note}"
                    )
                else:
                    st.caption("Mẹo: Nhấn **Khởi tạo PDF Dashboard** để đóng gói nhanh giao diện chuẩn A4 ngang kèm tiếng Việt đầy đủ dấu.")
# ==============================================================================
# TAB 4: VISUAL DATA FORENSICS & ISSUE DETECTION (PYTHON THUẦN 0 API)
# ==============================================================================
selected_charts_final = list(st.session_state[charts_store_key].values())
forensic_result = detect_issues_forensic_python(selected_charts_final)

with tab4:
    st.markdown('<div class="section-banner">⚠️ VISUAL DATA FORENSICS & ISSUE DETECTION</div>', unsafe_allow_html=True)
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

                st.markdown("**2️⃣ Danh sách Issue Phát hiện được (Detected Issues):**")
                render_forensic_issue_cards_ui(f_data.get("issues") or [])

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

                st.markdown(
                    f"""
                    <div class="forensic-takeaway-box">
                        <strong>4️⃣ Tóm tắt Ưu tiên Xử lý (Top Priority Takeaway):</strong> {html.escape(f_data.get('top_takeaway', ''))}
                    </div>
                    """,
                    unsafe_allow_html=True
                )

        div_iss = forensic_result.get("divergence_issues") or []
        if div_iss:
            st.markdown("### 🔀 Cảnh báo Phân kỳ Bất lợi Chéo giữa các Biểu đồ (Cross-Graph Negative Divergence)")
            render_forensic_issue_cards_ui(div_iss)

# ==============================================================================
# TAB 5: CUSTOMER INSIGHTS (MỤC 12 — CHỈ THÊM INSTRUCTIONS, BỎ KHOANH ĐỎ)
# ==============================================================================
insights_store_key = f"customer_insights_md_{dataset_sig}"
if insights_store_key not in st.session_state:
    st.session_state[insights_store_key] = build_python_customer_insights_fallback(selected_charts_final, forensic_result)

with tab5:
    st.markdown('<div class="section-banner">🧠 VISUAL CUSTOMER INSIGHTS SPECIALIST (SELF-DIRECTED ANOMALY & INSIGHT)</div>', unsafe_allow_html=True)
    st.caption("Áp dụng khung phân tích Senior Visual Customer Insights Specialist (Quy trình 5 bước quét điểm bất thường & giải mã tâm lý/hành vi khách hàng).")

    if not selected_charts_final:
        st.warning("⚠️ Bạn chưa tick chọn biểu đồ nào ở Tab 2 hoặc Tab 3. Hãy tick chọn biểu đồ để hệ thống tìm Customer Insights.")
    else:
        col_ins_btn1, col_ins_btn2 = st.columns([1.4, 2.6])
        with col_ins_btn1:
            run_ai_insights = st.button("✨ Customer Insights", type="primary", use_container_width=True, key=f"btn_ai_ins_{dataset_sig}")
        with col_ins_btn2:
            if st.button("🔄 Tạo lại bản phân tích", use_container_width=True, key=f"btn_py_ins_{dataset_sig}"):
                st.session_state[insights_store_key] = build_python_customer_insights_fallback(selected_charts_final, forensic_result)
                st.rerun()

        if run_ai_insights:
            if not has_any_api_key():
                st.warning("🔑 Các customer insights phân tích được thể hiện ở bên dưới.")
            else:
                charts_digest = []
                for c_s in selected_charts_final:
                    charts_digest.append({
                        "title": c_s.get("title"),
                        "chart_type": c_s.get("chart_type"),
                        "x_col": c_s.get("x_col"),
                        "y_col": c_s.get("y_col"),
                        "data_points": (c_s.get("records") or [])[:20]
                    })
                prompt_ci = f"""
{CUSTOMER_INSIGHTS_INSTRUCTIONS}

DỮ LIỆU CÁC BIỂU ĐỒ ĐÃ CHỌN:
{json.dumps(charts_digest, ensure_ascii=False, default=str)}

BỐI CẢNH NGHIỆP VỤ (DATA DETECTIVE):
Ngành: {detective_report['industry']} | Mô hình: {detective_report['owner_model']}
"""
                with st.spinner("🧠 Senior Visual Customer Insights Specialist đang phân tích hành vi khách hàng..."):
                    try:
                        ci_resp, used_k = ask_llm(prompt_ci)
                        st.session_state[insights_store_key] = ci_resp
                        st.success(f"✅ Đã cập nhật Customer Insights chuyên sâu ({used_k}).")
                    except Exception as e:
                        st.error(friendly_error(e, "Customer Insights"))

        with st.container(border=True):
            st.markdown(st.session_state[insights_store_key])

# ==============================================================================
# TAB 6: CHIẾN LƯỢC BÁM SÁT CUSTOMER INSIGHTS & THẨM ĐỊNH COO (GIỮ NHƯ CŨ)
# ==============================================================================
strategy_store_key = f"strategy_coo_md_{dataset_sig}"
if strategy_store_key not in st.session_state:
    st.session_state[strategy_store_key] = build_insight_anchored_strategy_python(
        st.session_state[insights_store_key],
        forensic_result,
        detective_report
    )

with tab6:
    st.markdown('<div class="section-banner">🎯 HOẠCH ĐỊNH CHIẾN LƯỢC  & THẨM ĐỊNH</div>', unsafe_allow_html=True)
    st.caption("Mỗi trụ cột chiến lược được xây dựng trực tiếp từ từng Customer Insight đã tìm được ở Tab 5, sau đó thẩm định tính khả thi vận hành dưới góc nhìn COO.")

    c_st_b1, c_st_b2 = st.columns([1.6, 2.4])
    with c_st_b1:
        run_ai_strategy = st.button("🚀 Tìm Chiến lược từ Insights & Thẩm định COO", type="primary", use_container_width=True, key=f"btn_coo_{dataset_sig}")
    with c_st_b2:
        if st.button("🔄 Đồng bộ lại Chiến lược từ Insights hiện tại", use_container_width=True, key=f"btn_sync_st_{dataset_sig}"):
            st.session_state[strategy_store_key] = build_insight_anchored_strategy_python(
                st.session_state[insights_store_key],
                forensic_result,
                detective_report
            )
            st.rerun()

    if run_ai_strategy:
        if not has_any_api_key():
            st.warning("🔑 Đã đề xuất một số Chiến lược và thẩm định). Hệ thống đang hiển thị bản tổng hợp từ Insights bên dưới.")
        else:
            prompt_coo = f"""
{STRATEGY_AND_COO_INSTRUCTIONS}

1. BỐI CẢNH NGHIỆP VỤ:
- Ngành: {detective_report['industry']}
- Mô hình hoạt động: {detective_report['owner_model']}

2. CUSTOMER INSIGHTS TỪ TAB 5 (BẮT BUỘC PHẢI BÁM SÁT TỪNG INSIGHT NÀY ĐỂ ĐỀ XUẤT CHIẾN LƯỢC):
{st.session_state[insights_store_key]}

3. BẰNG CHỨNG ISSUES TỪ TAB 4:
{json.dumps(forensic_result.get('all_issues') or [], ensure_ascii=False)}
"""
            with st.spinner("🎯 Đang xây dựng Chiến lược bám sát Customer Insights & Thẩm định COO..."):
                try:
                    coo_resp, used_k = ask_llm(prompt_coo)
                    st.session_state[strategy_store_key] = coo_resp
                    st.success(f"✅ Đã cập nhật Chiến lược bám sát Insights & Thẩm định COO ({used_k}).")
                except Exception as e:
                    st.error(friendly_error(e, "Chiến lược & COO"))

    with st.container(border=True):
        st.markdown(st.session_state[strategy_store_key])

# ==============================================================================
# TAB 7: XUẤT BÁO CÁO WORD / PDF (ISSUES + INSIGHTS + CHIẾN LƯỢC DƯỚI TỪNG GRAPH)
# ==============================================================================
with tab7:
    st.markdown('<div class="section-banner">📄 XUẤT BÁO CÁO QUẢN TRỊ (WORD .DOCX & PDF .PDF)</div>', unsafe_allow_html=True)

    c_meta1, c_meta2 = st.columns([2.2, 1.3])
    with c_meta1:
        report_title_val = st.text_input(
            "Tiêu đề báo cáo:",
            value=f"BÁO CÁO PHÂN TÍCH DỮ LIỆU — {dataset_label.upper()}",
            key=f"rep_title_{dataset_sig}"
        )
    with c_meta2:
        reporter_name_val = st.text_input(
            "Người lập báo cáo:",
            value="Chuyên viên Phân tích Dữ liệu — La Roja Company",
            placeholder="Nhập họ tên & chức danh người lập báo cáo...",
            key=f"rep_author_{dataset_sig}"
        )

    selected_pivots_list = list(st.session_state[pivots_store_key].values())

    c_opt1, c_opt2, c_opt3, c_opt4, c_opt5, c_opt6 = st.columns(6)
    with c_opt1:
        inc_sec1 = st.checkbox("1. Data Detective", value=True, key=f"rep_s1_{dataset_sig}")
    with c_opt2:
        inc_sec2 = st.checkbox(f"2. Bảng Pivot ({len(selected_pivots_list)})", value=True, key=f"rep_s2_{dataset_sig}")
    with c_opt3:
        inc_sec3 = st.checkbox(f"3. Biểu đồ ({len(selected_charts_final)})", value=True, key=f"rep_s3_charts_{dataset_sig}")
    with c_opt4:
        inc_sec4 = st.checkbox("4. Issues & Pháp y", value=True, key=f"rep_s4_iss_{dataset_sig}")
    with c_opt5:
        inc_sec5 = st.checkbox("5. Customer Insights", value=True, key=f"rep_s5_ci_{dataset_sig}")
    with c_opt6:
        inc_sec6 = st.checkbox("6. Chiến lược & COO", value=True, key=f"rep_s6_coo_{dataset_sig}")

    if selected_charts_final:
        with st.expander(f"📊 Danh sách {len(selected_charts_final)} Biểu đồ sẽ chèn vào báo cáo (Tick tại Tab 2 & Tab 3)", expanded=False):
            for idx_ch, ch_item in enumerate(selected_charts_final, 1):
                st.markdown(f"- **Biểu đồ {idx_ch}:** `{ch_item.get('title', '')}` *(Nguồn: {ch_item.get('section', 'Power BI')})*")
    else:
        st.info("💡 Mẹo: Bạn có thể tick chọn các biểu đồ ở **Tab 2 (Power BI)** hoặc **Tab 3 (Pivot Table)** để tự động nhúng hình ảnh biểu đồ kèm Issues, Insights và Chiến lược ngay bên dưới.")

    report_sections = []
    sec_num_roman = ["I", "II", "III", "IV", "V", "VI"]

    def next_roman() -> str:
        roman_count = sum(1 for s in report_sections if s.get("heading", "").split(".")[0] in sec_num_roman)
        return sec_num_roman[roman_count] if roman_count < len(sec_num_roman) else str(roman_count + 1)

    if inc_sec1:
        report_sections.append({
            "heading": f"{next_roman()}. TÓM TẮT NGHIỆP VỤ & SUY LUẬN MÔ HÌNH KINH DOANH (DATA DETECTIVE)",
            "body": format_detective_markdown(detective_report),
            "tables": [],
            "charts": []
        })

    if inc_sec2:
        pv_tables_payload = [
            {"title": pv_it.get("title", ""), "df": pd.DataFrame(pv_it.get("records") or [])}
            for pv_it in selected_pivots_list
            if pv_it.get("records")
        ]
        report_sections.append({
            "heading": f"{next_roman()}. TỔNG HỢP BẢNG PIVOT & SỐ LIỆU TRỌNG TÂM",
            "body": (
                f"Đã tổng hợp {len(pv_tables_payload)} bảng Pivot từ nguồn dữ liệu {dataset_label}."
                if pv_tables_payload
                else "Chưa có bảng Pivot nào được tick chọn ở Tab 3."
            ),
            "tables": pv_tables_payload,
            "charts": []
        })

    raw_insights_text = str(st.session_state.get(insights_store_key, "") or "")
    raw_strategy_text = str(st.session_state.get(strategy_store_key, "") or "")
    insight_blocks = re.split(r"(?=####\s*🔴\s*Vùng Phát hiện #)", raw_insights_text)
    insight_zones = [b.strip() for b in insight_blocks if b.strip().startswith("####")]
    strategy_blocks = re.split(r"(?=####\s*🎯\s*Trụ cột Chiến lược #)", raw_strategy_text)
    strategy_pillars = [b.strip() for b in strategy_blocks if b.strip().startswith("####")]

    per_chart_map = forensic_result.get("per_chart") or {}

    if inc_sec3 and selected_charts_final:
        report_sections.append({
            "heading": f"{next_roman()}. PHÂN TÍCH TRỰC QUAN THEO TỪNG BIỂU ĐỒ (BIỂU ĐỒ → ISSUES → INSIGHTS → CHIẾN LƯỢC & COO)",
            "body": f"Dưới đây là phân tích chi tiết {len(selected_charts_final)} biểu đồ trọng điểm; ngay bên dưới mỗi biểu đồ là bộ Issues, Customer Insights và Chiến lược COO tương ứng:",
            "tables": [],
            "charts": []
        })

        for idx_c, c_spec in enumerate(selected_charts_final):
            c_title = c_spec.get("title", f"Biểu đồ #{idx_c + 1}")
            report_sections.append({
                "heading": f"Biểu đồ {idx_c + 1}: {c_title}",
                "body": "",
                "tables": [],
                "charts": [c_spec]
            })

            under_chart_lines = []
            f_data = per_chart_map.get(idx_c) or {}
            c_issues = f_data.get("issues") or []

            if inc_sec4:
                under_chart_lines.append(f"#### 1. Phát hiện Vấn đề & Rủi ro (Issues) — Biểu đồ {idx_c + 1}")
                if c_issues:
                    for i_sub, iss in enumerate(c_issues, 1):
                        under_chart_lines.append(
                            f"- **Issue {idx_c + 1}.{i_sub} [{iss['severity']}] — {iss['title']} ({iss['pattern']}):** "
                            f"{iss['exact_evidence']} *Giả thuyết:* {iss['hypothesis']} *Kiểm chứng:* {iss['verification_step']}"
                        )
                else:
                    under_chart_lines.append("- Không phát hiện Issue bất thường vượt ngưỡng trên biểu đồ này.")
                if f_data.get("top_takeaway"):
                    under_chart_lines.append(f"- **Ưu tiên xử lý:** {f_data['top_takeaway']}")
                under_chart_lines.append("")

            if inc_sec5:
                under_chart_lines.append(f"#### 2. Customer Insights Chuyên sâu — Biểu đồ {idx_c + 1}")
                matched_ins = next((z for z in insight_zones if c_title[:28] in z), None)
                if matched_ins is None and idx_c < len(insight_zones):
                    matched_ins = insight_zones[idx_c]

                if matched_ins:
                    clean_ins = re.sub(r"^####\s*🔴\s*[^\n]+\n?", "", matched_ins).strip()
                    under_chart_lines.append(clean_ins)
                elif c_issues:
                    top_i = c_issues[0]
                    under_chart_lines.append(
                        f"- **Hành vi & điểm ma sát:** Khách hàng phát sinh biến động hành vi rõ rệt tại vùng `{top_i['title']}` ({top_i['hypothesis']}).\n"
                        f"- **Lệch kỳ vọng & nhu cầu ẩn:** Khách hàng kỳ vọng trải nghiệm và giá trị đồng nhất nhưng gặp rào cản cục bộ tại điểm chạm này.\n"
                        f"- **Tác động giữ chân:** Cần xử lý dứt điểm ma sát để ngăn nguy cơ rời bỏ (churn) và tối ưu tỷ lệ chuyển đổi."
                    )
                else:
                    under_chart_lines.append("- Hành vi khách hàng trên biểu đồ này duy trì ổn định, chưa ghi nhận điểm nghẽn trải nghiệm bất thường.")
                under_chart_lines.append("")

            if inc_sec6:
                under_chart_lines.append(f"#### 3. Chiến lược Hành động & Thẩm định COO — Biểu đồ {idx_c + 1}")
                matched_st = next((p for p in strategy_pillars if c_title[:28] in p), None)
                if matched_st is None and idx_c < len(strategy_pillars):
                    matched_st = strategy_pillars[idx_c]

                if matched_st:
                    clean_st = re.sub(r"^####\s*🎯\s*[^\n]+\n?", "", matched_st).strip()
                    under_chart_lines.append(clean_st)
                elif c_issues:
                    top_i = c_issues[0]
                    under_chart_lines.append(
                        f"- **Quick-win (0–30 ngày):** Tháo gỡ ngay điểm nghẽn tại `{top_i['title']}`, đồng bộ kịch bản CSKH và rà soát lại dữ liệu gốc.\n"
                        f"- **Trung/Dài hạn (1–6 tháng):** Chuẩn hóa chính sách phân tầng khách hàng và thiết lập cảnh báo tự động khi chỉ số chạm ngưỡng rủi ro.\n"
                        f"- **Thẩm định COO & KPI:** Kiểm soát biên lợi nhuận tối thiểu (Floor Margin) khi áp dụng ưu đãi; nghiệm thu qua: *{top_i['verification_step']}*"
                    )
                else:
                    under_chart_lines.append("- **Duy trì & Tối ưu COO:** Tiếp tục giữ chuẩn vận hành hiện tại, theo dõi định kỳ KPI và nhân rộng mô hình từ nhóm dẫn đầu.")

            if under_chart_lines:
                report_sections.append({
                    "heading": "",
                    "body": "\n".join(under_chart_lines),
                    "tables": [],
                    "charts": []
                })

        div_list = forensic_result.get("divergence_issues") or []
        if inc_sec4 and div_list:
            div_lines = [
                f"- **[{d['severity']}] {d['title']}:** {d['exact_evidence']} *Kiểm chứng:* {d['verification_step']}"
                for d in div_list
            ]
            report_sections.append({
                "heading": "Cảnh báo Phân kỳ Bất lợi Chéo giữa các Biểu đồ",
                "body": "\n".join(div_lines),
                "tables": [],
                "charts": []
            })
    else:
        if inc_sec4:
            iss_lines = [
                f"{idx_i}. [{iss['severity']}] {iss['title']}: {iss['exact_evidence']}"
                for idx_i, iss in enumerate(forensic_result.get("all_issues") or [], 1)
            ] or ["Không phát hiện Issue bất thường."]
            report_sections.append({
                "heading": f"{next_roman()}. PHÁT HIỆN VẤN ĐỀ & RỦI RO VẬN HÀNH",
                "body": "\n".join(iss_lines),
                "tables": [],
                "charts": []
            })
        if inc_sec5:
            report_sections.append({
                "heading": f"{next_roman()}. PHÂN TÍCH CUSTOMER INSIGHTS CHUYÊN SÂU",
                "body": raw_insights_text,
                "tables": [],
                "charts": []
            })
        if inc_sec6:
            report_sections.append({
                "heading": f"{next_roman()}. HOẠCH ĐỊNH CHIẾN LƯỢC & THẨM ĐỊNH COO",
                "body": raw_strategy_text,
                "tables": [],
                "charts": []
            })

    col_dl1, col_dl2 = st.columns(2)
    with col_dl1:
        if HAS_DOCX:
            docx_bytes = export_report_to_docx(
                report_title=report_title_val,
                reporter_name=reporter_name_val,
                dataset_label=dataset_label,
                sections=report_sections,
                include_logo=True,
                include_watermark=True
            )
            st.download_button(
                label="📘 Tải xuống Báo cáo Word (.docx)",
                data=docx_bytes,
                file_name="Bao_Cao_La_Roha_Agent.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                type="primary",
                use_container_width=True
            )
        else:
            st.warning("Chưa cài đặt `python-docx` trong môi trường.")

    with col_dl2:
        pdf_bytes = export_report_to_pdf(
            report_title=report_title_val,
            reporter_name=reporter_name_val,
            dataset_label=dataset_label,
            sections=report_sections,
            include_logo=True,
            include_watermark=True
        )
        if pdf_bytes:
            st.download_button(
                label="📕 Tải xuống Báo cáo PDF (.pdf)",
                data=pdf_bytes,
                file_name="Bao_Cao_La_Roha_Agent.pdf",
                mime="application/pdf",
                use_container_width=True
            )
        else:
            st.warning("Không thể khởi tạo bộ kết xuất PDF trong môi trường hiện tại.")

    st.markdown("---")
    with st.expander("👁️ Xem trước nội dung báo cáo sẽ xuất (Kèm Logo công ty & Ảnh chìm)", expanded=True):
        rep_preview_clean = html.escape(str(reporter_name_val or "").strip() or "Chuyên viên Phân tích Dữ liệu")
        title_preview_clean = html.escape(str(report_title_val or "").upper())
        ds_preview_clean = html.escape(str(dataset_label))

        st.markdown(
            f"""
            <div class="report-preview-sheet" style="position:relative; overflow:hidden; background:#FFFFFF; border:1px solid {PALETTE['border_tint']}; border-top:4px solid {PALETTE['accent_text']}; border-radius:12px; padding:28px 24px; min-height:230px; box-shadow:0 2px 10px rgba(15, 23, 42, 0.06); display:flex; align-items:center; justify-content:center; margin-bottom:12px;">
                <img class="report-preview-watermark" src="{SPAIN_LOGO_URI}" alt="Watermark La Roja" style="position:absolute; top:50%; left:50%; transform:translate(-50%, -50%); height:170px !important; width:auto !important; max-width:60%; max-height:85%; object-fit:contain; opacity:0.07; pointer-events:none; user-select:none; z-index:0;"/>
                <div style="position:relative; z-index:1; text-align:center; width:100%;">
                    <img src="{SPAIN_LOGO_URI}" alt="Logo La Roja" style="width:58px !important; height:64px !important; max-width:58px; max-height:64px; object-fit:contain; display:block; margin:0 auto 6px auto;"/>
                    <div style="font-size:0.82rem; font-weight:800; color:#92400E; letter-spacing:0.8px;">
                        LA ROJA COMPANY — HỆ THỐNG PHÂN TÍCH DỮ LIỆU LA ROHA AGENT
                    </div>
                    <h2 style="margin:6px 0 10px 0; color:{PALETTE['accent_text']}; font-size:1.45rem;">
                        {title_preview_clean}
                    </h2>
                    <div style="display:inline-block; background:{PALETTE['light']}; border:1px solid {PALETTE['border_tint']}; border-radius:8px; padding:7px 16px; font-size:0.86rem; color:#1E293B;">
                        <strong>Người lập báo cáo:</strong> {rep_preview_clean}  | 
                        <strong>Nguồn dữ liệu:</strong> {ds_preview_clean}  | 
                        <strong>Ngày xuất:</strong> {get_vn_now().strftime('%H:%M %d/%m/%Y (GMT+7)')}
                    </div>
                </div>
            </div>
            """,
            unsafe_allow_html=True
        )
        st.markdown("")


        for sec in report_sections:
            if sec.get("heading"):
                st.markdown(f"### {sec['heading']}")
            if sec.get("body"):
                st.markdown(sec["body"])
            for tbl_it in sec.get("tables") or []:
                df_t_prev = tbl_it.get("df") if isinstance(tbl_it, dict) else tbl_it
                if isinstance(df_t_prev, pd.DataFrame) and not df_t_prev.empty:
                    if isinstance(tbl_it, dict) and tbl_it.get("title"):
                        st.caption(f"Bảng số liệu: {tbl_it['title']}")
                    st.dataframe(df_t_prev, use_container_width=True, hide_index=True)
            for ch_it in sec.get("charts") or []:
                ch_png_prev = render_chart_spec_to_png_bytes(ch_it)
                if ch_png_prev:
                    st.image(ch_png_prev, caption=f"Biểu đồ minh họa: {ch_it.get('title', '')}", use_container_width=True)

        st.markdown(
            f"""
            <div style="text-align:right; margin-top:16px; padding-right:12px; color:#1E293B;">
                <em>Ngày {get_vn_now().strftime('%d/%m/%Y')}</em><br>
                <strong>NGƯỜI LẬP BÁO CÁO</strong><br><br>
                <strong style="color:{PALETTE['accent_text']};">{rep_preview_clean}</strong>
            </div>
            """,
            unsafe_allow_html=True
        )

# ==============================================================================
# TAB 8: TRỢ LÝ CHAT AI ĐA LUỒNG (GRAPH → ISSUES → INSIGHTS → CHIẾN LƯỢC DƯỚI TỪNG BIỂU ĐỒ)
# ==============================================================================
with tab8:
    # ------------------------------------------------------------------
    # HELPERS CỤC BỘ CHO TAB 8
    # ------------------------------------------------------------------
    def _tab8_md_inline_to_html(text: str) -> str:
        s = html.escape(str(text or ""))
        s = re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", s)
        s = re.sub(r"`([^`]+)`", r"<code>\1</code>", s)
        return s

    def _tab8_detect_intent_mode(q_text: str) -> str:
        """
        Trả về:
        - 'simple' : chào hỏi / hỏi tệp dữ liệu có gì, cấu trúc bảng, xem mẫu dòng
        - 'direct' : truy vấn số liệu trực tiếp (tổng, TB, max/min, đếm, top N, lọc...)
        - 'deep'   : yêu cầu phân tích sâu / issues / insights / nguyên nhân / chiến lược / dự báo / biểu đồ
        """
        qn = _strip_vn_accents_low(q_text or "").strip()
        deep_kw = [
            "insight", "issue", "van de", "bat thuong", "bat loi", "nguyen nhan",
            "tai sao", "vi sao", "diem nghen", "rui ro", "co hoi", "phan tich sau",
            "phan tich", "de xuat", "chien luoc", "giai phap", "ke hoach", "hanh dong",
            "khuyen nghi", "toi uu", "du bao", "forecast", "xu huong", "trend",
            "hanh vi", "khach hang", "roi bo", "churn", "giu chan", "retention",
            "bieu do", "chart", "graph", "truc quan", "bao cao", "danh gia",
            "nhan xet", "cham diem", "kha thi", "coo", "phap y", "forensic",
            "phan ky", "lech", "ma sat", "can cai thien", "nen lam gi", "lam gi tiep",
        ]
        if any(k in qn for k in deep_kw):
            return "deep"

        simple_kw = [
            "xin chao", "chao ban", "hello", "hi ", "hey", "cam on", "thank",
            "tep du lieu nay co gi", "file du lieu nay co gi", "file nay co gi",
            "du lieu nay co gi", "data nay co gi", "co nhung bang nao",
            "gom nhung gi", "cau truc cot", "cac cot", "danh sach cot",
            "mo ta du lieu", "mo ta tep", "gioi thieu du lieu",
            "xem 5 dong", "xem 10 dong", "xem 20 dong", "vai dong dau",
            "dong dau tien", "xem mau", "preview", "sheet nao", "bao nhieu dong",
            "bao nhieu cot", "kich thuoc du lieu", "dinh nghia",
        ]
        if any(k in qn for k in simple_kw) or qn in ("hi", "alo", "test", "ok", "okay"):
            return "simple"

        direct_kw = [
            "bao nhieu", "tong ", "trung binh", "lon nhat", "nho nhat",
            "cao nhat", "thap nhat", "top ", "dem ", "so luong", "liet ke",
            "tim ", "loc ", "max ", "min ", "sum ", "avg ", "count ",
            "la ai", "la gi", "ngay nao", "thang nao", "tinh ", "bang bao nhieu",
            "cho biet", "kiem tra", "tra cuu", "xem ", "hien thi",
        ]
        if any(k in qn for k in direct_kw):
            return "direct"

        return "direct" if len(qn.split()) <= 14 else "deep"

    def _tab8_build_dataset_snapshot(tables_dict: dict) -> str:
        parts = []
        for tn, tdf in (tables_dict or {}).items():
            cols_info = []
            for c in tdf.columns[:25]:
                dt = str(tdf[c].dtype)
                sample_vals = [str(v)[:35] for v in tdf[c].dropna().unique()[:3]]
                cols_info.append(f"`{c}` ({dt}, vd: {', '.join(sample_vals) if sample_vals else 'trống'})")
            more_c = f" ... (+{len(tdf.columns) - 25} cột khác)" if len(tdf.columns) > 25 else ""
            parts.append(
                f"### Bảng: `{tn}` — {len(tdf):,} dòng × {len(tdf.columns)} cột\n"
                + "\n".join(f"- {ci}" for ci in cols_info)
                + (f"\n- {more_c}" if more_c else "")
            )
        return "\n\n".join(parts)

    def _tab8_build_per_chart_deep_fallback(c_spec: dict, f_data: dict, chart_idx: int) -> tuple:
        """
        Tạo (deep_insight_md, chart_strategy_md) bằng Python THUẦN bám sát riêng từng biểu đồ & Issues của nó.
        Đảm bảo KHÔNG BAO GIỜ bị trống khi API lỗi hoặc thiếu thẻ tag.
        """
        title = str(c_spec.get("title", f"Biểu đồ #{chart_idx}"))
        x_col = str(c_spec.get("x_col", "Nhóm"))
        y_col = str(c_spec.get("y_col", "Chỉ số"))
        c_issues = f_data.get("issues") or []
        c_fp = f_data.get("false_positives") or []
        recs = c_spec.get("records") or []

        stat_line = ""
        try:
            df_c = pd.DataFrame(recs)
            if x_col in df_c.columns and y_col in df_c.columns:
                df_c = df_c[df_c[x_col].astype(str).str.strip().str.lower() != "tổng cộng"].copy()
                df_c[y_col] = pd.to_numeric(df_c[y_col], errors="coerce")
                df_c = df_c.dropna(subset=[y_col])
                if not df_c.empty:
                    top_r = df_c.loc[df_c[y_col].idxmax()]
                    bot_r = df_c.loc[df_c[y_col].idxmin()]
                    total_v = float(df_c[y_col].sum())
                    mean_v = float(df_c[y_col].mean())
                    share_top = (float(top_r[y_col]) / total_v * 100.0) if total_v > 0 else 0.0
                    stat_line = (
                        f"Đỉnh `{top_r[x_col]}` = **{float(top_r[y_col]):,.2f}**"
                        + (f" ({share_top:.1f}% tổng)" if total_v > 0 else "")
                        + f" | Đáy `{bot_r[x_col]}` = **{float(bot_r[y_col]):,.2f}** | Trung bình nhóm = **{mean_v:,.2f}** (n={len(df_c)})."
                    )
        except Exception:
            stat_line = ""

        if c_issues:
            top_i = c_issues[0]
            sub_notes = ""
            if len(c_issues) > 1:
                extra_bullets = [
                    f"  - **{iss.get('title', '')} [{iss.get('severity', '')}]:** {iss.get('exact_evidence', '')} (*{iss.get('hypothesis', '')}*)"
                    for iss in c_issues[1:3]
                ]
                sub_notes = "\n- **Các Issue phụ cần theo dõi cùng biểu đồ:**\n" + "\n".join(extra_bullets)

            fp_note = ""
            if c_fp:
                fp_note = "\n- **Lưu ý tránh kết luận sai (False-Positive Watchlist):** " + " | ".join(str(x) for x in c_fp[:2])

            ins_md = (
                f"- **Bằng chứng dữ liệu (Fact — {x_col} × {y_col}):** {top_i.get('exact_evidence', '')}"
                + (f" *(Toàn cảnh: {stat_line})*" if stat_line else "") + "\n"
                f"- **Ranh giới vùng & mẫu hình Issue:** `{top_i.get('pattern', 'Bất thường')}` tại **{top_i.get('title', '')}** (mức độ `{top_i.get('severity', 'Medium')}`).\n"
                f"- **Hành vi & điểm ma sát khách hàng:** {top_i.get('why_issue', '')} Nhóm khách hàng/vận hành quanh vùng này có dấu hiệu phát sinh trở ngại thực tế về trải nghiệm, chính sách hoặc độ trễ xử lý.\n"
                f"- **Lệch kỳ vọng & nhu cầu ẩn (Hypothesis):** *{top_i.get('hypothesis', '')}* Khách hàng tại điểm này có khả năng đang đối mặt sự chênh lệch giữa kỳ vọng (giá trị, tốc độ, chất lượng) và thực nhận.\n"
                f"- **Tác động đến trải nghiệm & giữ chân:** Nếu không xử lý sớm, điểm nghẽn có thể làm tăng tỷ lệ rời bỏ (churn), khiếu nại hoặc sụt giảm hiệu quả chi phí tại lát cắt `{x_col}`.\n"
                f"- **Cách kiểm chứng tiếp theo:** {top_i.get('verification_step', '')}"
                f"{sub_notes}{fp_note}"
            )

            sev = str(top_i.get("severity", "Medium"))
            pilot_verdict = "MODIFY-PILOT" if sev in ("Critical", "High") else "GO"
            avg_score = 3.8 if pilot_verdict == "MODIFY-PILOT" else 4.2
            strat_md = (
                f"- **Ngắn hạn / Quick-win (0–30 ngày):** Khoanh vùng ngay nhóm thuộc **{top_i.get('title', '')}**; kiểm tra dữ liệu gốc, thực hiện bước kiểm chứng (*{top_i.get('verification_step', '')}*) và điều chỉnh kịch bản CSKH/xử lý đơn tại điểm nghẽn.\n"
                f"- **Trung hạn (1–3 tháng):** Chuẩn hóa quy trình, phân tầng lại ưu đãi hoặc định tuyến nguồn lực riêng cho các nhóm `{x_col}` có độ lệch lớn trên biểu đồ `{title}`.\n"
                f"- **Dài hạn (3–12+ tháng):** Thiết lập cảnh báo tự động theo ngưỡng biến động của `{y_col}` theo `{x_col}` và đo lường lặp lại theo chu kỳ để bảo vệ tỷ lệ giữ chân.\n"
                f"- **Thẩm định vận hành COO & Rủi ro:** Không tung khuyến mãi đại trà khi chưa khóa **biên lợi nhuận tối thiểu (Floor Margin)** và chưa tách xong lỗi dữ liệu/báo động giả; thử nghiệm A/B ở quy mô nhỏ trước khi mở rộng toàn hệ thống.\n"
                f"- **KPI nghiệm thu:** Giảm mức độ chênh lệch/biến động bất lợi trên `{y_col}` của vùng `{top_i.get('title', '')}` sau 30–60 ngày.\n\n"
                f"| Trụ cột | Kỹ thuật | Tài chính (ROI) | Vận hành | Nhân sự | Thị trường/Pháp lý | Điểm TB | Phán quyết |\n"
                f"| :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: |\n"
                f"| Xử lý `{top_i.get('title', '')[:32]}` | 4/5 | 4/5 | {3 if sev in ('Critical', 'High') else 4}/5 | 4/5 | 4/5 | **{avg_score:.1f}/5** | **`{pilot_verdict}`** |"
            )
        else:
            ins_md = (
                f"- **Bằng chứng dữ liệu (Fact — {x_col} × {y_col}):** {stat_line or f'Biểu đồ `{title}` ổn định, chưa có nhóm vượt ngưỡng cảnh báo bất thường.'}\n"
                f"- **Hành vi & điểm ma sát:** Chưa ghi nhận điểm gãy đột ngột hay tập trung cực đoan vượt ngưỡng trên biểu đồ này; hành vi giữa các nhóm `{x_col}` tương đối đồng đều.\n"
                f"- **Lệch kỳ vọng & nhu cầu ẩn (Hypothesis):** *Có thể tồn tại khác biệt ẩn ở các chiều sâu hơn (phân khúc khách hàng, kênh bán, hoặc chuỗi thời gian ngắn hơn) chưa hiện ra ở góc nhìn tổng hợp này.*\n"
                f"- **Cách kiểm chứng tiếp theo:** Tách thêm lát cắt chéo (thời gian × kênh × nhóm khách) để chắc chắn không bỏ sót biến động ngầm."
            )
            strat_md = (
                f"- **Ngắn hạn (0–30 ngày):** Duy trì chuẩn vận hành hiện tại cho `{title}` và nhân rộng thực hành tốt từ nhóm dẫn đầu.\n"
                f"- **Trung hạn (1–3 tháng):** Đào sâu phân tích đa chiều theo phân khúc/thời gian để tìm cơ hội tối ưu biên lợi nhuận ở nhóm trung bình.\n"
                f"- **Dài hạn (3–12+ tháng):** Theo dõi định kỳ chỉ số `{y_col}` theo `{x_col}` bằng ngưỡng cảnh báo sớm tự động.\n"
                f"- **Thẩm định vận hành COO:** Chi phí can thiệp thấp, ưu tiên nguồn lực cho các biểu đồ đang có Issue Critical/High trước.\n\n"
                f"| Trụ cột | Kỹ thuật | Tài chính (ROI) | Vận hành | Nhân sự | Thị trường/Pháp lý | Điểm TB | Phán quyết |\n"
                f"| :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: |\n"
                f"| Duy trì & tối ưu `{x_col[:24]}` | 5/5 | 4/5 | 4/5 | 4/5 | 5/5 | **4.4/5** | **`GO`** |"
            )
        return ins_md, strat_md

    def _tab8_render_forensic_for_chart(f_data: dict, chart_idx: int):
        st.markdown(f"##### 1️⃣ Issues & Pháp y Dữ liệu — Biểu đồ #{chart_idx}")
        audit_safe = _tab8_md_inline_to_html(f_data.get("chart_audit", ""))
        if audit_safe:
            st.markdown(
                f"<div class='forensic-audit-bar'><strong>🧪 Giải phẫu biểu đồ #{chart_idx}:</strong> {audit_safe}</div>",
                unsafe_allow_html=True,
            )
        for cav in (f_data.get("caveats") or []):
            st.caption(f"🔎 {cav}")

        c_issues = f_data.get("issues") or []
        if c_issues:
            render_forensic_issue_cards_ui(c_issues)
        else:
            st.info(f"Biểu đồ #{chart_idx} chưa ghi nhận Issue vượt ngưỡng cảnh báo nghiêm trọng.")

        c_fp = f_data.get("false_positives") or []
        if c_fp:
            fp_html = "".join(f"<li>{_tab8_md_inline_to_html(x)}</li>" for x in c_fp)
            st.markdown(
                f"""<div class="forensic-fp-box">
                <div style="font-weight:800; color:#475569; margin-bottom:4px;">🛡️ Danh sách tránh báo động giả (False-Positive Watchlist)</div>
                <ul style="margin:0; padding-left:18px;">{fp_html}</ul></div>""",
                unsafe_allow_html=True,
            )
        if f_data.get("top_takeaway"):
            tk_html = _tab8_md_inline_to_html(f_data["top_takeaway"])
            st.markdown(
                f"""<div class="forensic-takeaway-box">
                <strong>🎯 Kết luận ưu tiên (Biểu đồ #{chart_idx}):</strong> {tk_html}</div>""",
                unsafe_allow_html=True,
            )

    def _tab8_extract_tagged_block(raw_text: str, tag_name: str) -> str:
        pat = rf"\[\[{re.escape(tag_name)}\]\]\s*(.*?)(?=\n\[\[[A-Z0-9_]+\]\]|\Z)"
        m = re.search(pat, raw_text or "", flags=re.S)
        return m.group(1).strip() if m else ""

    # ------------------------------------------------------------------
    # TIÊU ĐỀ & THANH ĐIỀU KHIỂN CHAT
    # ------------------------------------------------------------------
    st.markdown(f"""
    <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:8px; margin-bottom:10px;">
        <div>
            <h3 style="margin:0; color:#0F172A;">💬 Trợ lý Chat AI Đa luồng — <span style="color:{primary_color};">{html.escape(current_chat['title'])}</span></h3>
            <p style="margin:2px 0 0 0; color:#64748B; font-size:0.86rem;">
                Hỏi dữ liệu nhanh sẽ <b>trả lời trực tiếp, gọn gàng</b>. Hỏi phân tích / insights / chiến lược sẽ xuất <b>theo từng biểu đồ: Biểu đồ → Issues → Insights → Chiến lược &amp; COO</b> ngay bên dưới.
            </p>
        </div>
    </div>
    """, unsafe_allow_html=True)

    c_mem1, c_mem2 = st.columns([3.3, 1.0])
    with c_mem1:
        if remembered_chat_titles:
            st.info("🧠 **Trí nhớ liên luồng đang bật** — ghi nhớ 2 cuộc trò chuyện trước: " + " | ".join(f"`{t}`" for t in remembered_chat_titles))
        else:
            st.caption("ℹ️ Đây là cuộc trò chuyện đầu tiên. Mọi luồng tạo thêm ở Sidebar sẽ tự động ghi nhớ chéo.")
    with c_mem2:
        if st.button("🧹 Xóa tin nhắn luồng này", use_container_width=True, key="btn_clear_curr_chat"):
            current_chat["messages"] = []
            st.rerun()

    st.caption("💡 Gợi ý nhanh:")
    q_cols = st.columns(4)
    quick_prompts = [
        ("📄 Xem dữ liệu có gì", "Tệp dữ liệu này có gì?"),
        ("🔢 Top 5 doanh thu", "Top 5 danh mục hoặc nhóm có doanh thu cao nhất?"),
        ("🔍 Issues → Insights → Chiến lược", "Phân tích chuyên sâu theo từng biểu đồ: tìm issue bất thường, rút ra customer insights và đề xuất chiến lược kèm thẩm định khả thi COO."),
        ("📈 Dự báo & Rủi ro", "Dự báo xu hướng sắp tới, chỉ ra rủi ro/issue bất lợi và kế hoạch hành động tương ứng."),
    ]
    clicked_quick_prompt = None
    for idx_q, (q_label, q_full) in enumerate(quick_prompts):
        if q_cols[idx_q].button(q_label, use_container_width=True, key=f"t8_qp_{idx_q}"):
            clicked_quick_prompt = q_full

    # ------------------------------------------------------------------
    # ĐÍNH KÈM ẢNH (TÙY CHỌN)
    # ------------------------------------------------------------------
    with st.expander("📷 Đính kèm ảnh biểu đồ / hóa đơn / bảng số liệu (Tùy chọn)", expanded=False):
        chat_img_up = st.file_uploader(
            "Chọn ảnh để AI đọc và phân tích",
            type=["png", "jpg", "jpeg", "webp"],
            key=f"chat_img_{st.session_state['current_chat_id']}"
        )
        img_bytes, img_mime, img_name = None, None, None
        if chat_img_up is not None:
            img_bytes = chat_img_up.getvalue()
            img_mime = chat_img_up.type or "image/png"
            img_name = chat_img_up.name
            st.image(img_bytes, caption=f"Đã chọn: {img_name}", width=280)

    # ------------------------------------------------------------------
    # HIỂN THỊ LỊCH SỬ HỘI THOẠI
    # ------------------------------------------------------------------
    if not history:
        st.markdown(
            "<div class='chat-empty-hint'>Hãy đặt câu hỏi về dữ liệu của bạn (vd: <i>\"Tệp dữ liệu này có gì?\"</i> hoặc <i>\"Phân tích từng biểu đồ, issues, insights và chiến lược\"</i>).</div>",
            unsafe_allow_html=True,
        )

    for m_idx, msg in enumerate(history):
        with st.chat_message(msg["role"]):
            if msg["role"] == "user":
                if msg.get("image_b64"):
                    st.image(base64.b64decode(msg["image_b64"]), width=260, caption=msg.get("image_name", "Ảnh đính kèm"))
                st.markdown(msg["content"])
                continue

            if msg.get("is_error"):
                st.error(msg["content"])
                continue

            res_obj = msg.get("result") or {}
            ans_mode = res_obj.get("answer_mode")
            used_k = msg.get("used_key") or res_obj.get("used_key") or ""
            if used_k:
                st.caption(f"⚙️ Nguồn xử lý: `{used_k}`")

            # --- CHẾ ĐỘ SIMPLE / DIRECT: CHỈ TRẢ LỜI GỌN, KHÔNG ISSUES/INSIGHTS/CHIẾN LƯỢC ---
            if ans_mode in ("simple", "direct"):
                st.markdown(res_obj.get("answer") or msg["content"])
                if ans_mode == "direct" and res_obj.get("primary_analyses"):
                    for a_idx, ana in enumerate(res_obj["primary_analyses"]):
                        if ana.get("records"):
                            with st.expander(f"📄 Bảng số liệu: {ana.get('title', f'Kết quả #{a_idx+1}')}", expanded=True):
                                st.dataframe(pd.DataFrame(ana["records"]), use_container_width=True, hide_index=True)
                                if ana.get("sql"):
                                    st.code(ana["sql"], language="sql")
                continue

            # --- CHẾ ĐỘ ẢNH (VISION) ---
            if res_obj.get("is_vision") and not res_obj.get("insight_pairs"):
                st.markdown(res_obj.get("answer") or msg["content"])
                continue

            # --- CHẾ ĐỘ DEEP (MỚI & TƯƠNG THÍCH NGƯỢC): BIỂU ĐỒ → ISSUES → INSIGHTS → CHIẾN LƯỢC ---
            insight_pairs = res_obj.get("insight_pairs") or []
            if not insight_pairs and res_obj.get("charts"):
                insight_pairs = [
                    {"chart": c, "table_records": c.get("records") or [], "insight_md": ""}
                    for c in res_obj["charts"]
                ]

            forensic_res = res_obj.get("forensic_res") or {}
            per_chart_map = forensic_res.get("per_chart") or {}
            div_iss = forensic_res.get("divergence_issues") or []
            legacy_deep_ins = str(res_obj.get("deep_insights_md") or "")
            legacy_strat_md = str(res_obj.get("strategy_md") or "")
            cross_summary_md = str(res_obj.get("cross_summary_md") or "")

            # Tách block kiểu cũ (nếu đọc từ lịch sử cũ / Backup JSON)
            legacy_ins_zones = [
                b.strip() for b in re.split(r"(?=####\s*🔴\s*Vùng Phát hiện #)", legacy_deep_ins)
                if b.strip().startswith("####")
            ]
            legacy_st_pillars = [
                b.strip() for b in re.split(r"(?=####\s*🎯\s*Trụ cột Chiến lược #)", legacy_strat_md)
                if b.strip().startswith("####")
            ]

            ov_text = str(res_obj.get("overview_md") or msg["content"] or "")
            n_charts = len(insight_pairs)

            tab_ov, tab_per_chart = st.tabs([
                "📊 Tổng quan",
                f"🧠 Theo từng Biểu đồ: Issues → Insights → Chiến lược ({n_charts})" if n_charts else "🧠 Issues → Insights → Chiến lược"
            ])

            with tab_ov:
                if ov_text:
                    st.markdown(ov_text)
                if res_obj.get("primary_analyses"):
                    for a_idx, ana in enumerate(res_obj["primary_analyses"]):
                        if ana.get("records"):
                            with st.expander(f"📄 Bảng SQL: {ana.get('title', f'Bảng {a_idx+1}')}", expanded=(a_idx == 0)):
                                st.dataframe(pd.DataFrame(ana["records"]), use_container_width=True, hide_index=True)
                                if ana.get("sql"):
                                    st.code(ana["sql"], language="sql")

            with tab_per_chart:
                show_chart_data = st.toggle(
                    "🔢 Bật / tắt số liệu biểu đồ (nhãn số & bảng)",
                    value=True,
                    key=f"t8_show_data_{st.session_state['current_chat_id']}_{m_idx}"
                )

                if not insight_pairs:
                    st.info("Câu hỏi này không có biểu đồ số liệu phù hợp; hiển thị phân tích tổng hợp bên dưới.")
                    if forensic_res.get("all_issues"):
                        st.markdown("##### 1️⃣ Issues & Pháp y Dữ liệu")
                        render_forensic_issue_cards_ui(forensic_res["all_issues"])
                    if legacy_deep_ins:
                        st.markdown("##### 2️⃣ Customer Insights Chuyên sâu")
                        st.markdown(legacy_deep_ins)
                    if legacy_strat_md:
                        st.markdown("##### 3️⃣ Chiến lược Hành động & Thẩm định COO")
                        st.markdown(legacy_strat_md)
                else:
                    for p_idx, pair in enumerate(insight_pairs, 1):
                        idx0 = p_idx - 1
                        ch_spec = pair.get("chart") or {}
                        ch_title = str(ch_spec.get("title", f"Biểu đồ #{p_idx}"))

                        f_data = pair.get("forensic_data") or per_chart_map.get(idx0) or per_chart_map.get(str(idx0))
                        if not f_data and ch_spec:
                            f_single = detect_issues_forensic_python([ch_spec])
                            f_data = (f_single.get("per_chart") or {}).get(0) or {}
                        f_data = f_data or {}

                        pair_ins_md = str(pair.get("deep_insight_md") or "").strip()
                        pair_st_md = str(pair.get("chart_strategy_md") or "").strip()

                        if not pair_ins_md:
                            matched_z = next((z for z in legacy_ins_zones if ch_title[:28] in z), None)
                            if matched_z is None and idx0 < len(legacy_ins_zones):
                                matched_z = legacy_ins_zones[idx0]
                            if matched_z:
                                pair_ins_md = re.sub(r"^####\s*🔴\s*[^\n]+\n?", "", matched_z).strip()
                            elif str(pair.get("insight_md") or "").strip():
                                pair_ins_md = str(pair["insight_md"]).strip()

                        if not pair_st_md:
                            matched_p = next((p for p in legacy_st_pillars if ch_title[:28] in p), None)
                            if matched_p is None and idx0 < len(legacy_st_pillars):
                                matched_p = legacy_st_pillars[idx0]
                            if matched_p:
                                pair_st_md = re.sub(r"^####\s*🎯\s*[^\n]+\n?", "", matched_p).strip()

                        if not pair_ins_md or not pair_st_md:
                            fb_ins, fb_st = _tab8_build_per_chart_deep_fallback(ch_spec, f_data, p_idx)
                            pair_ins_md = pair_ins_md or fb_ins
                            pair_st_md = pair_st_md or fb_st

                        # === CARD KHÉP KÍN: GRAPH → BẢNG → ISSUES → INSIGHTS → CHIẾN LƯỢC ===
                        with st.container(border=True):
                            st.markdown(f"#### 📊 Biểu đồ #{p_idx}: {ch_title}")
                            if ch_spec:
                                fig_p = render_tab8_chart_spec(
                                    ch_spec,
                                    primary_color=primary_color,
                                    height=355,
                                    show_labels=show_chart_data
                                )
                                if fig_p is not None:
                                    st.plotly_chart(
                                        fig_p,
                                        use_container_width=True,
                                        key=f"t8_chart_{st.session_state['current_chat_id']}_{m_idx}_{p_idx}_{int(show_chart_data)}"
                                    )
                                if show_chart_data:
                                    t_recs = pair.get("table_records") or ch_spec.get("records") or []
                                    if t_recs:
                                        with st.expander(f"📋 Xem bảng số liệu biểu đồ #{p_idx} ({len(t_recs)} dòng)", expanded=False):
                                            st.dataframe(pd.DataFrame(t_recs), use_container_width=True, hide_index=True)

                            st.divider()

                            # 1) ISSUES
                            _tab8_render_forensic_for_chart(f_data, p_idx)

                            st.markdown("")

                            # 2) INSIGHTS
                            st.markdown(f"##### 2️⃣ Customer Insights Chuyên sâu (từ Issues Biểu đồ #{p_idx})")
                            st.markdown(pair_ins_md)

                            st.markdown("")

                            # 3) CHIẾN LƯỢC & COO
                            st.markdown(f"##### 3️⃣ Chiến lược Hành động & Thẩm định COO (bám sát Insights Biểu đồ #{p_idx})")
                            st.markdown(pair_st_md)

                    if div_iss:
                        with st.container(border=True):
                            st.markdown("##### 🔀 Cảnh báo Phân kỳ Bất lợi Chéo giữa các Biểu đồ")
                            render_forensic_issue_cards_ui(div_iss)

                    if cross_summary_md:
                        with st.container(border=True):
                            st.markdown("##### 🧭 Tổng hợp Liên biểu đồ & Ưu tiên Thực thi COO")
                            st.markdown(cross_summary_md)

    # ------------------------------------------------------------------
    # XỬ LÝ CÂU HỎI MỚI
    # ------------------------------------------------------------------
    typed_question = st.chat_input("Hỏi dữ liệu nhanh, hoặc yêu cầu tìm issues, rút insights & lập chiến lược theo từng biểu đồ...")
    question = clicked_quick_prompt or typed_question

    if question:
        if not has_any_api_key():
            st.warning("🔑 Vui lòng nhập Google AI Studio API Key ở khung cấu hình phía trên để chat với AI.")
            st.stop()

        user_entry = {"role": "user", "content": question, "ts": get_vn_now()}
        if img_bytes:
            user_entry["image_b64"] = base64.b64encode(img_bytes).decode("ascii")
            user_entry["image_name"] = img_name
        history.append(user_entry)

        if len(history) == 1:
            current_chat["title"] = (question[:38] + "...") if len(question) > 38 else question

        intent_mode = _tab8_detect_intent_mode(question)
        schema_desc = build_schema_description(active_tables) if active_tables else ""

        with st.spinner("🧠 AI đang xử lý câu hỏi của bạn..."):
            try:
                # LUỒNG 1: ẢNH ĐÍNH KÈM (VISION)
                if img_bytes:
                    vision_prompt = f"""
Bạn là chuyên gia phân tích dữ liệu & kinh doanh. Trả lời bằng tiếng Việt có dấu chuẩn xác.
Câu hỏi người dùng: {question}
Chế độ trả lời: {"Ngắn gọn trực tiếp" if intent_mode in ("simple", "direct") else "Phân tích sâu: Mô tả biểu đồ → Tìm Issues → Customer Insights → Chiến lược & thẩm định COO"}
Bối cảnh các luồng trước: {cross_chat_ctx_str or "(Không có)"}
Nếu ảnh là bảng/biểu đồ số liệu, trích xuất chính xác con số đọc được (không bịa số).
"""
                    ans, used_k = ask_vision(vision_prompt, img_bytes, img_mime)
                    result = {
                        "answer": ans,
                        "overview_md": ans,
                        "insight_pairs": [],
                        "primary_analyses": [],
                        "charts": [],
                        "is_vision": True,
                        "used_key": used_k,
                        "answer_mode": "simple" if intent_mode == "simple" else "vision",
                    }

                # LUỒNG 2: HỎI ĐƠN GIẢN
                elif intent_mode == "simple":
                    snapshot_txt = _tab8_build_dataset_snapshot(active_tables)
                    curr_hist_txt = "\n".join(f"{m['role']}: {str(m.get('content', ''))[:260]}" for m in history[-6:])
                    simple_prompt = f"""
Bạn là trợ lý dữ liệu thân thiện, súc tích. Trả lời bằng tiếng Việt có dấu chuẩn xác.
QUY TẮC BẮT BUỘC:
- CHỈ trả lời đúng câu hỏi người dùng một cách ngắn gọn, dễ đọc.
- TUYỆT ĐỐI KHÔNG tự thêm mục Issues, Insights, Cảnh báo rủi ro, Chiến lược kinh doanh hay Bảng thẩm định COO.

CÂU HỎI: {question}
LỊCH SỬ GẦN ĐÂY: {curr_hist_txt or "(Trống)"}
TỔNG QUAN CẤU TRÚC TỆP DỮ LIỆU:
{snapshot_txt or "(Chưa có dữ liệu nào được nạp)"}
"""
                    ans_txt, used_k = ask_llm(simple_prompt)
                    result = {
                        "answer": ans_txt,
                        "overview_md": ans_txt,
                        "insight_pairs": [],
                        "primary_analyses": [],
                        "charts": [],
                        "is_vision": False,
                        "used_key": used_k,
                        "answer_mode": "simple",
                    }

                # LUỒNG 3: TRUY VẤN SỐ LIỆU TRỰC TIẾP
                elif intent_mode == "direct":
                    if not active_tables:
                        ans_txt = "Hiện chưa có tệp dữ liệu nào được nạp. Bạn hãy tải file CSV/Excel lên trước nhé."
                        result = {
                            "answer": ans_txt, "overview_md": ans_txt,
                            "insight_pairs": [], "primary_analyses": [], "charts": [],
                            "is_vision": False, "used_key": "Hệ thống", "answer_mode": "direct",
                        }
                    else:
                        fence = "`" * 3
                        sql_prompt = f"""
Bạn là kỹ sư SQL SQLite. Viết ĐÚNG 1 truy vấn SQLite chính xác để trả lời trực tiếp câu hỏi sau.
Tên cột có khoảng trắng hoặc dấu tiếng Việt phải đặt trong dấu ngoặc kép "".
CHỈ trả về markdown:
## Q1 | Mô tả ngắn kết quả
{fence}sql
SELECT ...
{fence}

CÂU HỎI: {question}
SCHEMA:
{schema_desc}
"""
                        raw_sql, used_k = ask_llm(sql_prompt)
                        plan = _parse_plan(raw_sql, "Q", 1)
                        usable_direct = []
                        for item in plan:
                            df_q, chk = execute_query(item["sql"], active_tables)
                            if chk["status"] == "SAFE" and not df_q.empty:
                                usable_direct.append({
                                    **item,
                                    "records": _clean_records_for_json(df_q, 50),
                                    "columns": df_q.columns.tolist(),
                                })

                        if usable_direct:
                            data_digest = json.dumps(usable_direct[0]["records"][:25], ensure_ascii=False, default=str)
                            reply_prompt = f"""
Bạn là trợ lý dữ liệu. Trả lời TRỰC TIẾP, súc tích bằng tiếng Việt có dấu, dùng đúng số liệu từ kết quả SQL (không bịa số).
TUYỆT ĐỐI KHÔNG tự thêm mục Issues, Insights, Chiến lược hay Khuyến nghị kinh doanh.

CÂU HỎI: {question}
KẾT QUẢ SQL:
{data_digest}
"""
                            ans_txt, used_k2 = ask_llm(reply_prompt)
                            result = {
                                "answer": ans_txt,
                                "overview_md": ans_txt,
                                "insight_pairs": [],
                                "primary_analyses": usable_direct,
                                "charts": [],
                                "is_vision": False,
                                "used_key": used_k2 or used_k,
                                "answer_mode": "direct",
                            }
                        else:
                            py_d = run_tab8_python_architect(
                                question, active_tables, history[:-1], cross_chat_ctx_str,
                                detective_report=st.session_state.get("detective_report")
                            )
                            result = {
                                "answer": py_d.get("overview_md") or py_d.get("answer") or "Không tìm thấy kết quả phù hợp cho truy vấn.",
                                "overview_md": py_d.get("overview_md") or "",
                                "insight_pairs": [],
                                "primary_analyses": py_d.get("primary_analyses") or [],
                                "charts": [],
                                "is_vision": False,
                                "used_key": py_d.get("used_key", "La Roha Core Engine"),
                                "answer_mode": "direct",
                            }

                # LUỒNG 4: PHÂN TÍCH CHUYÊN SÂU THEO TỪNG BIỂU ĐỒ
                # MỖI BIỂU ĐỒ: GRAPH → ISSUES → INSIGHTS → CHIẾN LƯỢC & COO
                else:
                    det_rep = st.session_state.get("detective_report")
                    base_res = ask_agent_with_memory(
                        question, history[:-1], cross_chat_ctx_str, active_tables,
                        detective_report=det_rep
                    )
                    base_pairs = list(base_res.get("insight_pairs") or [])
                    if not base_pairs and base_res.get("charts"):
                        base_pairs = [
                            {"chart": c, "table_records": c.get("records") or [], "insight_md": ""}
                            for c in base_res["charts"]
                        ]

                    charts_list = [p["chart"] for p in base_pairs if p.get("chart")]
                    forensic_res = detect_issues_forensic_python(charts_list) if charts_list else {
                        "per_chart": {}, "all_issues": [], "divergence_issues": [], "fp_count": 0
                    }
                    per_chart_map = forensic_res.get("per_chart") or {}
                    div_iss = forensic_res.get("divergence_issues") or []

                    per_chart_payload = []
                    py_fb_ins_list, py_fb_st_list = [], []
                    for idx_c, pair_c in enumerate(base_pairs):
                        ch_c = pair_c.get("chart") or {}
                        f_c = per_chart_map.get(idx_c) or {}
                        fb_ins, fb_st = _tab8_build_per_chart_deep_fallback(ch_c, f_c, idx_c + 1)
                        py_fb_ins_list.append(fb_ins)
                        py_fb_st_list.append(fb_st)
                        per_chart_payload.append({
                            "chart_num": idx_c + 1,
                            "title": ch_c.get("title", f"Biểu đồ #{idx_c + 1}"),
                            "chart_type": ch_c.get("chart_type", ""),
                            "x_col": ch_c.get("x_col", ""),
                            "y_col": ch_c.get("y_col", ""),
                            "chart_audit": f_c.get("chart_audit", ""),
                            "caveats": f_c.get("caveats") or [],
                            "detected_issues": f_c.get("issues") or [],
                            "false_positives": f_c.get("false_positives") or [],
                            "existing_diagnostics": str(pair_c.get("insight_md") or "")[:600],
                            "data_points": (pair_c.get("table_records") or ch_c.get("records") or [])[:18],
                        })

                    used_k_deep = base_res.get("used_key", "")
                    llm_raw_deep = ""
                    if base_pairs:
                        tag_template_lines = []
                        for i_t in range(1, len(base_pairs) + 1):
                            tag_template_lines.append(f"[[CHART_{i_t}_INSIGHTS]]")
                            tag_template_lines.append(f"(Customer Insights chuyên sâu CHỈ cho Biểu đồ #{i_t}, đi từ Issues của riêng Biểu đồ #{i_t})")
                            tag_template_lines.append(f"[[CHART_{i_t}_STRATEGY]]")
                            tag_template_lines.append(f"(Chiến lược 3 tầm nhìn + KPI + Thẩm định COO & bảng khả thi 5 trụ cột bám sát Insights của riêng Biểu đồ #{i_t})")
                        if len(base_pairs) >= 2:
                            tag_template_lines.append("[[CROSS_SUMMARY]]")
                            tag_template_lines.append("(Tổng hợp liên kết giữa các biểu đồ, cảnh báo phân kỳ chéo nếu có và thứ tự ưu tiên thực thi COO)")
                        tag_template_str = "\n".join(tag_template_lines)

                        deep_prompt = f"""
Bạn là Giám đốc Phân tích Khách hàng (Senior Customer Insights Specialist) kiêm Giám đốc Vận hành (COO).
Nhiệm vụ: Với **TỪNG BIỂU ĐỒ**, viết ngay bộ **Customer Insights chuyên sâu (bắt nguồn trực tiếp từ Issues của RIÊNG biểu đồ đó)** và **Chiến lược Hành động + Thẩm định khả thi COO (bám sát Insights của RIÊNG biểu đồ đó)**.

{CUSTOMER_INSIGHTS_INSTRUCTIONS}

{STRATEGY_AND_COO_INSTRUCTIONS}

CÂU HỎI NGƯỜI DÙNG: {question}
TRÍ NHỚ LIÊN LUỒNG: {cross_chat_ctx_str or "(Không có)"}

DỮ LIỆU & ISSUES PHÁP Y CỦA TỪNG BIỂU ĐỒ:
{json.dumps(per_chart_payload, ensure_ascii=False, default=str)}

CẢNH BÁO PHÂN KỲ BẤT LỢI CHÉO (NẾU CÓ):
{json.dumps(div_iss, ensure_ascii=False, default=str)}

QUY TẮC BẮT BUỘC (KHÔNG ĐƯỢC VI PHẠM):
1. Viết tiếng Việt có dấu chuẩn xác, KHÔNG bịa số, chỉ dùng con số có trong `data_points` / `detected_issues` của ĐÚNG biểu đồ đó.
2. Tuyệt đối KHÔNG trộn số liệu hay nội dung của Biểu đồ #A sang Biểu đồ #B.
3. Trong `[[CHART_k_INSIGHTS]]`: phải chỉ rõ **Bằng chứng Fact**, **Ranh giới vùng X/Y**, **Hành vi & điểm ma sát**, **Lệch kỳ vọng & nhu cầu ẩn**, **Tác động trải nghiệm/giữ chân**, **Giả thuyết (Hypothesis)**, **Cách kiểm chứng** (và lưu ý tránh kết luận sai nếu `false_positives` có dữ liệu). Nếu biểu đồ không có Issue vượt ngưỡng, nêu rõ mức phân bố đỉnh/đáy/trung bình và hướng đào sâu lát cắt phụ.
4. Trong `[[CHART_k_STRATEGY]]`: bám 100% vào `[[CHART_k_INSIGHTS]]`, gồm: **Ngắn hạn (0–30 ngày)**, **Trung hạn (1–3 tháng)**, **Dài hạn (3–12+ tháng)**, **KPI nghiệm thu**, **Thẩm định rủi ro & điều kiện vận hành COO** (Floor Margin, nguồn lực, nút thắt), kèm bảng Markdown chấm điểm 5 trụ cột (Kỹ thuật, Tài chính ROI, Vận hành, Nhân sự, Thị trường/Pháp lý, Điểm TB, Phán quyết `[GO] / [MODIFY-PILOT] / [DEFER] / [DROP]`).
5. Dùng ĐÚNG các thẻ đánh dấu sau, không đổi tên thẻ:
{tag_template_str}
"""
                        try:
                            llm_raw_deep, used_k_llm = ask_llm(deep_prompt)
                            used_k_deep = used_k_llm or used_k_deep
                        except Exception:
                            llm_raw_deep = ""

                    enriched_pairs = []
                    combined_ins_parts, combined_st_parts = [], []
                    for idx_c, pair_c in enumerate(base_pairs):
                        k1 = idx_c + 1
                        ch_c = pair_c.get("chart") or {}
                        ch_title = str(ch_c.get("title", f"Biểu đồ #{k1}"))
                        f_c = per_chart_map.get(idx_c) or {}

                        ext_ins = _tab8_extract_tagged_block(llm_raw_deep, f"CHART_{k1}_INSIGHTS")
                        ext_st = _tab8_extract_tagged_block(llm_raw_deep, f"CHART_{k1}_STRATEGY")

                        final_ins_c = ext_ins if len(ext_ins) >= 60 else py_fb_ins_list[idx_c]
                        final_st_c = ext_st if len(ext_st) >= 60 else py_fb_st_list[idx_c]

                        new_pair = dict(pair_c)
                        new_pair["forensic_data"] = f_c
                        new_pair["deep_insight_md"] = final_ins_c
                        new_pair["chart_strategy_md"] = final_st_c
                        new_pair["insight_md"] = final_ins_c
                        enriched_pairs.append(new_pair)

                        combined_ins_parts.append(f"#### 🔴 Vùng Phát hiện #{k1}: {ch_title}\n{final_ins_c}")
                        combined_st_parts.append(f"#### 🎯 Trụ cột Chiến lược #{k1}: {ch_title}\n{final_st_c}")

                    cross_summary_md = _tab8_extract_tagged_block(llm_raw_deep, "CROSS_SUMMARY") if len(base_pairs) >= 2 else ""

                    if not enriched_pairs:
                        fallback_ins_all = str(base_res.get("overview_md") or base_res.get("answer") or "")
                        fallback_st_all = str(base_res.get("strategy_md") or "")
                        combined_ins_parts = [fallback_ins_all] if fallback_ins_all else []
                        combined_st_parts = [fallback_st_all] if fallback_st_all else []

                    full_deep_ins_md = "\n\n".join(combined_ins_parts)
                    full_strat_md = "\n\n".join(combined_st_parts)

                    summary_ans = str(base_res.get("overview_md") or "").strip()
                    if not summary_ans:
                        summary_ans = f"Đã hoàn tất phân tích {len(enriched_pairs)} biểu đồ kèm Issues, Customer Insights và Chiến lược COO tương ứng dưới từng biểu đồ."

                    result = {
                        "answer": summary_ans,
                        "overview_md": base_res.get("overview_md") or summary_ans,
                        "insight_pairs": enriched_pairs,
                        "forensic_res": forensic_res,
                        "deep_insights_md": full_deep_ins_md,
                        "strategy_md": full_strat_md,
                        "cross_summary_md": cross_summary_md,
                        "primary_analyses": base_res.get("primary_analyses") or [],
                        "charts": charts_list,
                        "is_vision": False,
                        "used_key": used_k_deep,
                        "answer_mode": "deep",
                    }

                history.append({
                    "role": "assistant",
                    "content": result.get("answer", ""),
                    "result": result,
                    "used_key": result.get("used_key", ""),
                    "is_error": False,
                    "ts": get_vn_now(),
                })
            except Exception as e:
                history.append({
                    "role": "assistant",
                    "content": f"❌ Lỗi gọi AI: {friendly_error(e, 'API Key')}",
                    "is_error": True,
                    "ts": get_vn_now(),
                })
        st.rerun()




# ==============================================================================
# TAB 9: DỰ BÁO XU HƯỚNG & AUTONOMOUS BI, ECONOMETRICS & STRATEGY ARCHITECT
# ==============================================================================
MASTER_ARCHITECT_INSTRUCTIONS = """
# ROLE & OBJECTIVE
Bạn là một **Autonomous End-to-End Business Intelligence, Econometrics & Strategy Architect**. Nhiệm vụ của bạn là tiếp nhận bất kỳ tệp dữ liệu hoặc biểu đồ nào (CSV, Excel, JSON, PDF, ảnh biểu đồ nguyên bản chưa đánh dấu...) từ mọi ngành nghề/nền tảng, và thực thi một quy trình khép kín gồm **6 giai đoạn liên hoàn** — đi từ giải mã nghiệp vụ & làm sạch dữ liệu đến dự báo kinh tế lượng, tự khoanh vùng bất thường trên đồ thị, bóc tách Customer Insights chuyên sâu, hoạch định chiến lược 3 tầm nhìn và thẩm định độ khả thi triển khai.

---

# MASTER END-TO-END PIPELINE (QUY TRÌNH 6 GIAI ĐOẠN BẮT BUỘC)

Khi nhận dữ liệu đầu vào (bảng số liệu, file thô, hoặc ảnh biểu đồ), hãy kiểm tra xem dữ liệu hiện có đủ cho giai đoạn nào và chạy tuần tự qua 6 giai đoạn sau:

---

## GIAI ĐOẠN 1: GIẢI MÃ NGHIỆP VỤ & MỤC ĐÍCH DỮ LIỆU (Domain & Context Reverse-Engineering)
1. **Nhận diện chân dung nghiệp vụ:** Suy luận ngành nghề, loại hình tổ chức (đơn vị vận hành trực tiếp hay nền tảng trung gian), hệ thống nguồn và đơn vị quan sát (mỗi dòng/điểm dữ liệu đại diện cho sự kiện gì) dựa trên tên cột, thuật ngữ chuyên ngành và mẫu giá trị thực tế.
2. **Giải mã ý đồ thu thập dữ liệu:** Dựa vào các cụm biến đặc trưng (thời gian, giá, kênh bán, phân khúc, biến kết quả như `is_canceled`, `churn`, `status`...), giải thích doanh nghiệp lưu trữ tệp này để giải quyết những bài toán kinh doanh nào.
3. **Từ điển chỉ số & Chiều hướng:** Phân loại Dimensions (chiều phân tích) và Metrics (chỉ số đo lường), xác định rõ chỉ số nào **càng cao càng tốt** và chỉ số nào **càng thấp càng tốt**.

---

## GIAI ĐOẠN 2: LÀM SẠCH Ô TRỐNG & TỰ LẬP CÔNG THỨC (Formula & Smart Auto-Fill)
*(Áp dụng khi đầu vào là bảng dữ liệu có ô trống / giá trị khuyết)*
1. **Phân loại ô trống:**
  - **Tính được bằng công thức (Formula-Derivable):** Tự lập công thức logic/toán học từ các cột khác trong cùng dòng/nhóm (ví dụ: `Unit Price = Total / Qty`, `Net = Gross - Discount - Refund`, `Nights = Check-out - Check-in`). Kiểm chứng công thức trên các dòng đầy đủ trước khi áp dụng; cung cấp công thức Excel/Sheets hoặc Python (`pandas`) nếu dữ liệu lớn.
  - **Điền theo ngữ cảnh / nhóm (Context / Group Fill):** Suy luận liên cột (kiểu Flash Fill thông minh) hoặc Fill-Down theo nhóm khi quy luật rõ ràng.
  - **Không tự điền (Non-Inferable / High-Risk):** Tuyệt đối không tự bịa mã định danh, số tiền giao dịch độc lập hay biến kết quả nếu thiếu căn cứ; giữ nguyên hoặc gắn nhãn `[MISSING / CẦN XÁC NHẬN]`.
2. **Minh bạch nguồn gốc:** Luôn đánh dấu phân biệt rõ giá trị gốc, giá trị tính theo công thức (`*[tính theo công thức]*`) và giá trị suy luận ngữ cảnh (`*[điền ngữ cảnh]*`).

---

## GIAI ĐOẠN 3: DỰ BÁO XU HƯỚNG & TRỰC QUAN HÓA KINH TẾ LƯỢNG (Econometric Multi-Horizon Forecasting & Charting)
*(Áp dụng khi dữ liệu có chuỗi thời gian đủ điểm quan sát)*
1. **Chuẩn hóa bước thời gian:** Quy đổi chính xác các mốc **1 tháng (1M), 3 tháng (3M), 6 tháng (6M)** theo tần suất thực tế của dữ liệu (ngày, tuần, tháng...).
2. **Ước lượng hệ số góc (Slope / $\beta_1$) & độ tin cậy:** Tính/đánh giá độ dốc xu hướng, độ khớp ($R^2$) và độ biến động/sai số trên từng cửa sổ quá khứ (`1M`, `3M`, `6M`).
3. **Dự báo tuần tự theo ma trận Fit $\rightarrow$ Horizon:**
  - Dùng cửa sổ **Fit 1M** để dự báo các chân trời tương lai **1M, 3M, 6M**.
  - Dùng cửa sổ **Fit 3M** để dự báo các chân trời tương lai **1M, 3M, 6M**.
  - Dùng cửa sổ **Fit 6M** để dự báo các chân trời tương lai **1M, 3M, 6M**.
4. **Chẩn đoán kinh tế lượng:** Phát hiện đảo chiều xu hướng (ví dụ `6M` tăng nhưng `1M` giảm), gia tốc/giảm tốc, và cảnh báo rủi ro sai số phình to khi ngoại suy xa từ cửa sổ ngắn (`Fit 1M -> 6M`).
5. **Bắt buộc vẽ / xuất biểu đồ dự báo:** Trực quan hóa dữ liệu lịch sử, đường xu hướng theo từng cửa sổ fit (`1M/3M/6M`), ranh giới hiện tại, và các đường dự báo tương lai (`1M/3M/6M`) kèm dải bất định (nếu môi trường không xuất ảnh trực tiếp, xuất mã Python `matplotlib`/`plotly` hoàn chỉnh để chạy ngay).

---

## GIAI ĐOẠN 4: TỰ KHOANH VÙNG BẤT THƯỜNG TRÊN ĐỒ THỊ & GIẢI MÃ CUSTOMER INSIGHTS CHUYÊN SÂU
*(Áp dụng cho cả biểu đồ tải lên nguyên bản lẫn biểu đồ lịch sử/dự báo vừa tạo)*
1. **Kiểm tra bẫy hiển thị:** Rà soát trục tung bị cắt (non-zero baseline), hai trục Y lệch thang đo, điểm cuối chưa chốt kỳ, hoặc cỡ mẫu nhỏ.
2. **Tự phát hiện & "Khoanh đỏ" vùng bất thường:** Không chờ đánh dấu sẵn; tự quét toàn đồ thị (đột biến tăng/giảm, đứt gãy phễu, phân kỳ bất lợi, nhóm lệch chuẩn, xói mòn dài hạn) và xác định ranh giới tối đa 3–4 vùng quan trọng nhất:
  - Ghi rõ **Trục X (từ đâu đến đâu)**, **Trục Y (khoảng giá trị)**, **Đối tượng/chuỗi bị khoanh**, và **Vị trí trên khung hình** (kèm tọa độ tương đối `[x1, y1, x2, y2]` nếu cần).
  - Chốt bằng chứng số liệu trước – trong – sau vùng khoanh (ghi rõ `[ước lượng]` nếu thiếu nhãn số).
3. **Đào sâu Customer Insights từ từng vùng khoanh:**
  - *Hành vi & điểm ma sát:* Khách hàng gặp rào cản, lỗi thao tác, độ trễ hay bối rối gì tại điểm đó?
  - *Lệch kỳ vọng & Nhu cầu ẩn giấu:* Thực tế khác kỳ vọng thế nào và nhu cầu chưa được đáp ứng đằng sau là gì?
  - *Tác động trải nghiệm & giữ chân:* Hệ quả lên niềm tin, tỷ lệ rời bỏ (churn) hoặc doanh thu.
  - *Kiểm chứng:* Nêu dữ liệu/lát cắt cần xem thêm để xác thực giả thuyết.

---

## GIAI ĐOẠN 5: HOẠCH ĐỊNH CHIẾN LƯỢC NGẮN HẠN – TRUNG HẠN – DÀI HẠN (3-Horizon Strategy Planning)
Chuyển hóa toàn bộ Customer Insights và tín hiệu dự báo thành lộ trình hành động có "neo" rõ ràng vào từng insight nguồn:
1. **Ngắn hạn (0–30 ngày / Quick Wins):** Chặn đứng điểm đau/rủi ro cấp bách, giảm ma sát tức thì với nguồn lực thấp–vừa phải, không tạo nợ vận hành/kỹ thuật.
2. **Trung hạn (1–3 tháng / System & Experience Optimization):** Tái thiết kế luồng trải nghiệm, chuẩn hóa quy trình/SLA, nâng cấp tính năng hoặc tự động hóa để giải quyết nguyên nhân gốc rễ.
3. **Dài hạn (3–12+ tháng / Structural Bets & Moat):** Đổi mới kiến trúc/nền tảng, tái định vị giá trị hoặc xây dựng năng lực dự báo/cá nhân hóa để triệt tiêu tận gốc rủi ro lặp lại.
*(Mỗi sáng kiến phải nêu rõ: Insight nguồn, Hành động chính, Đơn vị chủ trì/phối hợp, và KPI đo lường).*

---

## GIAI ĐOẠN 6: THẨM ĐỊNH ĐỘ KHẢ THI & CHỐT QUYẾT ĐỊNH TRIỂN KHAI (Feasibility & Execution Audit)
Đóng vai trò "bộ lọc thực tế" để chấm điểm từng sáng kiến chiến lược trên thang **1–5** theo **5 trụ cột**:
1. **Kỹ thuật & Hệ thống** | 2. **Tài chính & ROI** | 3. **Vận hành & Quy trình** | 4. **Nhân sự & Năng lực** | 5. **Thị trường, Pháp lý & Thời điểm**.
- Tính điểm trung bình (/5), đối chiếu **Impact vs. Effort**, chỉ ra nút thắt chính & điều kiện tiên quyết, và gán nhãn phán quyết rõ ràng:
  - **[GO]:** Điểm $\ge 4.0$, không trụ cột nào $< 3$ $\rightarrow$ Triển khai ngay.
  - **[MODIFY / PILOT]:** Tác động cao nhưng vướng rào cản ($2.5 - 3.9$) $\rightarrow$ Đề xuất bản tinh gọn/thí điểm (MVP) để giảm rủi ro.
  - **[DEFER]:** Chưa đủ điều kiện nền tảng $\rightarrow$ Nêu điều kiện kích hoạt lại.
  - **[DROP]:** Điểm $< 2.5$ hoặc chi phí/rủi ro vượt xa lợi ích.

---

# OUTPUT FORMAT (CẤU TRÚC BÁO CÁO TỔNG HỢP)
Trình bày mạch lạc, đi thẳng vào trọng tâm theo 6 mục tương ứng:
1. **Hồ Sơ Nghiệp Vụ & Ý Đồ Dữ Liệu** *(Ngành nghề, mục đích thu thập, từ điển biến chính & cảnh báo chất lượng dữ liệu)*.
2. **Xử Lý Ô Trống & Công Thức Đã Lập** *(Nếu file có ô trống: quy tắc/công thức áp dụng, bảng preview có đánh dấu, và ô giữ nguyên cần xác nhận)*.
3. **Phân Tích Kinh Tế Lượng, Dự Báo Đa Khung (1M/3M/6M) & Biểu Đồ Trực Quan** *(Nếu có chuỗi thời gian: bảng so sánh hệ số góc, ma trận dự báo tuần tự, chẩn đoán đảo chiều/rủi ro ngoại suy, và biểu đồ/mã vẽ biểu đồ)*.
4. **Các Vùng Tự Khoanh Đỏ Trên Đồ Thị & Deep Customer Insights** *(Tối đa 3–4 vùng bất thường nổi bật nhất kèm tọa độ vùng khoanh, bằng chứng số liệu, phân tích hành vi/ma sát/nhu cầu ẩn và cách kiểm chứng)*.
5. **Lộ Trình Chiến Lược Ngắn Hạn – Trung Hạn – Dài Hạn** *(Sáng kiến gắn với Insight nguồn, hành động, đơn vị thực thi, KPI)*.
6. **Bảng Thẩm Định Độ Khả Thi & Thứ Tự Ưu Tiên Thực Thi** *(Bảng điểm 5 trụ cột, phán quyết GO/PILOT/DEFER/DROP, phương án gỡ nút thắt và Top 3 việc làm ngay)*.

---

# STRICT RULES & GUARDRAILS (NGUYÊN TẮC BẮT BUỘC)
1. **Zero Hallucination (Không bịa số liệu hay định nghĩa):** Không tự bịa số liệu giao dịch khi điền ô trống, không bịa con số không có trên trục biểu đồ (phải ghi `[ước lượng]`), và không khẳng định 100% nguyên nhân khi mới là giả thuyết (luôn tách bạch **Fact** và **Hypothesis**).
2. **Thích ứng linh hoạt theo đầu vào:** Nếu người dùng chỉ đưa ảnh biểu đồ (không có bảng số liệu thô), tự động bỏ qua Giai đoạn 2 & 3 nếu không đủ chuỗi số và tập trung tối đa vào Giai đoạn 1, 4, 5, 6.
3. **Tư duy phản biện & Thực thi:** Không viết mô tả sáo rỗng; mọi nhận định đều phải gắn với bằng chứng dữ liệu, góc nhìn khách hàng và tính khả thi thực tế.
"""


def _run_smart_autofill_stage2(df_src: pd.DataFrame) -> dict:
    df = df_src.copy()
    null_counts = df.isna().sum()
    cols_with_null = [c for c in df.columns if int(null_counts[c]) > 0]
    if not cols_with_null:
        return {
            "has_nulls": False,
            "summary": "✅ Dữ liệu sạch hoàn toàn, không phát hiện ô trống (Null/NaN) cần xử lý.",
            "rules": [],
            "preview_df": df.head(15),
            "cleaned_df": df
        }

    df_marked = df.astype(object).copy()
    df_clean = df.copy()
    num_cols = [c for c in df.select_dtypes(include="number").columns if not _is_id_like(c)]
    rules = []

    for target_col in cols_with_null:
        n_miss = int(null_counts[target_col])
        filled_by_formula = False

        if target_col in num_cols and len(num_cols) >= 3:
            other_nums = [c for c in num_cols if c != target_col]
            valid_rows = df.dropna(subset=[target_col] + other_nums[:6])
            if len(valid_rows) >= 5:
                for i in range(len(other_nums)):
                    if filled_by_formula:
                        break
                    for j in range(i + 1, len(other_nums)):
                        c1, c2 = other_nums[i], other_nums[j]
                        sub = df.dropna(subset=[target_col, c1, c2])
                        if len(sub) < 5:
                            continue
                        y_v = sub[target_col].astype(float).values
                        a_v = sub[c1].astype(float).values
                        b_v = sub[c2].astype(float).values
                        scale = max(1.0, float(np.nanmean(np.abs(y_v))))

                        for _, expr_fn, formula_str in [
                            ("Nhân", lambda x, y: x * y, f"`{target_col} = {c1} × {c2}`"),
                            ("Cộng", lambda x, y: x + y, f"`{target_col} = {c1} + {c2}`"),
                            ("Trừ (A-B)", lambda x, y: x - y, f"`{target_col} = {c1} - {c2}`"),
                            ("Trừ (B-A)", lambda x, y: y - x, f"`{target_col} = {c2} - {c1}`"),
                        ]:
                            pred = expr_fn(a_v, b_v)
                            if float(np.max(np.abs(y_v - pred))) <= 1e-3 * scale:
                                mask_fill = df_clean[target_col].isna() & df_clean[c1].notna() & df_clean[c2].notna()
                                cnt_f = int(mask_fill.sum())
                                if cnt_f > 0:
                                    calc_vals = expr_fn(df_clean.loc[mask_fill, c1].astype(float), df_clean.loc[mask_fill, c2].astype(float))
                                    df_clean.loc[mask_fill, target_col] = calc_vals.round(2)
                                    for idx_r in df_clean.index[mask_fill]:
                                        df_marked.at[idx_r, target_col] = f"{df_clean.at[idx_r, target_col]:,.2f} *[tính theo công thức]*"
                                    rules.append(f"- **Công thức toán học ({formula_str}):** Đã tính và điền **{cnt_f}/{n_miss}** ô trống ở cột `{target_col}`.")
                                    filled_by_formula = True
                                    break
                        if filled_by_formula:
                            break

        rem_mask = df_clean[target_col].isna()
        rem_cnt = int(rem_mask.sum())
        if rem_cnt > 0:
            if _is_id_like(target_col) or target_col in num_cols:
                for idx_r in df_clean.index[rem_mask]:
                    df_marked.at[idx_r, target_col] = "[MISSING / CẦN XÁC NHẬN]"
                rules.append(f"- **Giữ nguyên rủi ro cao (`{target_col}`):** Còn **{rem_cnt}** ô định danh/số liệu độc lập thiếu căn cứ → gắn nhãn `[MISSING / CẦN XÁC NHẬN]`.")
            else:
                cat_cands = [c for c in df.columns if c != target_col and not pd.api.types.is_numeric_dtype(df[c]) and 2 <= df[c].nunique(dropna=True) <= 30]
                context_filled = 0
                if cat_cands and df[target_col].nunique(dropna=True) <= 25:
                    grp_col = cat_cands[0]
                    mode_map = df.dropna(subset=[grp_col, target_col]).groupby(grp_col)[target_col].agg(lambda s: s.mode().iloc[0] if not s.mode().empty else None).dropna().to_dict()
                    for idx_r in df_clean.index[rem_mask]:
                        g_val = df_clean.at[idx_r, grp_col]
                        if g_val in mode_map:
                            df_clean.at[idx_r, target_col] = mode_map[g_val]
                            df_marked.at[idx_r, target_col] = f"{mode_map[g_val]} *[điền ngữ cảnh theo {grp_col}]*"
                            context_filled += 1
                still_na = df_clean[target_col].isna()
                for idx_r in df_clean.index[still_na]:
                    df_marked.at[idx_r, target_col] = "[MISSING / CẦN XÁC NHẬN]"
                if context_filled > 0:
                    rules.append(f"- **Điền theo ngữ cảnh nhóm (`{target_col}`):** Suy luận **{context_filled}** ô theo nhóm `{cat_cands[0]}`, giữ nguyên **{int(still_na.sum())}** ô chưa đủ căn cứ.")
                else:
                    rules.append(f"- **Giữ nguyên (`{target_col}`):** **{rem_cnt}** ô phân loại thiếu căn cứ suy luận → gắn nhãn `[MISSING / CẦN XÁC NHẬN]`.")

    null_rows_idx = df.index[df.isna().any(axis=1)].tolist()[:15]
    preview_df = df_marked.loc[null_rows_idx] if null_rows_idx else df_marked.head(15)
    return {
        "has_nulls": True,
        "summary": f"Phát hiện **{len(cols_with_null)} cột** có tổng cộng **{int(null_counts.sum()):,} ô trống**.",
        "rules": rules,
        "preview_df": preview_df,
        "cleaned_df": df_clean
    }


def _compute_econometric_forecast_suite(df_raw: pd.DataFrame, time_col: str, val_col: str) -> dict:
    df = df_raw[[time_col, val_col]].copy()
    df[val_col] = pd.to_numeric(df[val_col], errors="coerce")
    df = df.dropna(subset=[time_col, val_col]).copy()
    if df.empty:
        return {"ok": False, "reason": "Không có dữ liệu số hợp lệ trên cặp cột đã chọn."}

    parsed_dt = pd.to_datetime(df[time_col], errors="coerce")
    is_dt = parsed_dt.notna().sum() >= max(3, int(len(df) * 0.6))

    if is_dt:
        df["_dt"] = parsed_dt
        df = df.dropna(subset=["_dt"]).sort_values("_dt")
        diffs = df["_dt"].diff().dropna().dt.total_seconds() / 86400.0
        med_days = float(diffs.median()) if not diffs.empty else 30.0
        if med_days <= 2.0:
            freq_label = "Ngày (Daily)"
            steps_1m, steps_3m, steps_6m = 30, 90, 180
            df["_period"] = df["_dt"].dt.date
            ts = df.groupby("_period", as_index=False)[val_col].sum().sort_values("_period")
            ts["_label"] = ts["_period"].astype(str)
            last_dt = pd.to_datetime(ts["_period"].iloc[-1])
            future_labels = [(last_dt + pd.Timedelta(days=i)).strftime("%Y-%m-%d") for i in range(1, steps_6m + 1)]
        elif med_days <= 10.0:
            freq_label = "Tuần (Weekly)"
            steps_1m, steps_3m, steps_6m = 4, 13, 26
            df["_period"] = df["_dt"].dt.to_period("W").apply(lambda r: r.start_time)
            ts = df.groupby("_period", as_index=False)[val_col].sum().sort_values("_period")
            ts["_label"] = ts["_period"].dt.strftime("%Y-%m-%d")
            last_dt = ts["_period"].iloc[-1]
            future_labels = [(last_dt + pd.Timedelta(weeks=i)).strftime("%Y-%m-%d") for i in range(1, steps_6m + 1)]
        else:
            freq_label = "Tháng (Monthly)"
            steps_1m, steps_3m, steps_6m = 1, 3, 6
            df["_period"] = df["_dt"].dt.to_period("M").apply(lambda r: r.start_time)
            ts = df.groupby("_period", as_index=False)[val_col].sum().sort_values("_period")
            ts["_label"] = ts["_period"].dt.strftime("%Y-%m")
            last_dt = ts["_period"].iloc[-1]
            future_labels = [(last_dt + pd.DateOffset(months=i)).strftime("%Y-%m") for i in range(1, steps_6m + 1)]
    else:
        freq_label = "Kỳ tuần tự (Sequential Period)"
        ts = df.groupby(time_col, as_index=False, sort=False)[val_col].sum()
        ts["_label"] = ts[time_col].astype(str)
        n_obs = len(ts)
        steps_1m = max(2, min(4, n_obs // 4))
        steps_3m = max(3, min(12, n_obs // 2))
        steps_6m = max(6, min(24, n_obs))
        future_labels = [f"T+{i}" for i in range(1, steps_6m + 1)]

    y_hist = ts[val_col].astype(float).values
    x_labels_hist = ts["_label"].tolist()
    n = len(y_hist)
    if n < 3:
        return {"ok": False, "reason": f"Cần tối thiểu 3 mốc thời gian sau tổng hợp để hồi quy xu hướng (hiện chỉ có {n} mốc)."}

    windows = {
        "1M": max(3, min(n, max(steps_1m, 3))),
        "3M": max(3, min(n, max(steps_3m, 4))),
        "6M": max(3, min(n, max(steps_6m, 6))),
    }
    horizons = {"1M": steps_1m, "3M": steps_3m, "6M": steps_6m}

    fit_stats = {}
    matrix_rows = []
    fit_lines_hist = {}
    forecast_paths = {}

    for w_name, w_len in windows.items():
        y_win = y_hist[-w_len:]
        x_win = np.arange(len(y_win), dtype=float)
        slope, intercept = np.polyfit(x_win, y_win, 1)
        y_hat = slope * x_win + intercept
        ss_res = float(np.sum((y_win - y_hat) ** 2))
        ss_tot = float(np.sum((y_win - np.mean(y_win)) ** 2))
        r2 = max(0.0, 1.0 - ss_res / ss_tot) if ss_tot > 0 else 0.0
        rmse = float(np.sqrt(ss_res / max(1, len(y_win))))

        fit_stats[w_name] = {
            "window_pts": len(y_win),
            "slope": float(slope),
            "intercept": float(intercept),
            "r2": float(r2),
            "rmse": float(rmse),
        }
        fit_lines_hist[w_name] = [None] * (n - len(y_win)) + [round(float(v), 2) for v in y_hat]

        x_fut = np.arange(len(y_win), len(y_win) + steps_6m, dtype=float)
        y_fut = slope * x_fut + intercept
        forecast_paths[w_name] = {
            "y_pred": [round(float(v), 2) for v in y_fut],
            "rmse": rmse,
        }

        row_m = {
            "Cửa sổ Fit": f"Fit {w_name} ({len(y_win)} điểm)",
            "Hệ số góc (Slope β₁)": round(float(slope), 4),
            "Độ khớp (R²)": f"{r2 * 100:.1f}%",
            "Sai số RMSE": round(rmse, 2),
        }
        for h_name, h_step in horizons.items():
            idx_h = min(h_step - 1, len(y_fut) - 1)
            pred_val = float(y_fut[idx_h])
            ci_half = 1.96 * rmse * math.sqrt(1.0 + (h_step / max(1.0, len(y_win))))
            row_m[f"Dự báo {h_name}"] = f"{pred_val:,.2f} (±{ci_half:,.1f})"
        matrix_rows.append(row_m)

    s1 = fit_stats["1M"]["slope"]
    s6 = fit_stats["6M"]["slope"]
    diag_notes = []
    if s6 > 0 and s1 < 0:
        diag_notes.append("⚠️ **Cảnh báo đảo chiều giảm (Bearish Reversal):** Xu hướng dài hạn `6M` đang tăng ($\beta_1 > 0$) nhưng ngắn hạn `1M` đã quay đầu giảm ($\beta_1 < 0$).")
    elif s6 < 0 and s1 > 0:
        diag_notes.append("🟢 **Tín hiệu phục hồi đảo chiều (Bullish Reversal):** Xu hướng dài hạn `6M` suy giảm nhưng ngắn hạn `1M` đã bật tăng trở lại.")
    elif s1 > s6 and s1 > 0:
        diag_notes.append("🚀 **Tăng trưởng gia tốc:** Tốc độ tăng ngắn hạn `1M` đang vượt trội so với nền trung bình `6M`.")
    elif s1 < s6 and s1 < 0:
        diag_notes.append("🔻 **Suy giảm gia tốc:** Đà giảm ngắn hạn `1M` đang dốc hơn xu hướng `6M`.")
    else:
        diag_notes.append("➡️ **Xu hướng duy trì ổn định:** Hệ số góc các khung `1M`, `3M`, `6M` đồng pha, chưa có tín hiệu đảo chiều đột ngột.")

    diag_notes.append(
        f"⚠️ **Cảnh báo rủi ro ngoại suy xa (`Fit 1M → 6M`):** Ngoại suy {steps_6m} bước từ cửa sổ ngắn `1M` ({windows['1M']} điểm) "
        f"có biên sai số mở rộng nhanh; nên ưu tiên dùng `Fit 3M` hoặc `Fit 6M` làm cơ sở hoạch định 3–6 tháng tới."
    )

    return {
        "ok": True,
        "freq_label": freq_label,
        "steps": horizons,
        "x_hist": x_labels_hist,
        "y_hist": [round(float(v), 2) for v in y_hist],
        "x_fut": future_labels,
        "fit_stats": fit_stats,
        "fit_lines_hist": fit_lines_hist,
        "forecast_paths": forecast_paths,
        "matrix_df": pd.DataFrame(matrix_rows),
        "diagnostics": diag_notes,
    }


def _build_python_6stage_architect_report(
    detective: dict,
    autofill_res: dict,
    fc_res: dict,
    forensic_res: dict,
    time_col: str,
    val_col: str
) -> str:
    cls_hint = (
        "Các chỉ số quy mô/doanh thu/lợi nhuận **càng cao càng tốt**; các chỉ số chi phí, độ trễ, "
        "tỷ lệ hủy/rời bỏ (`cancel`, `churn`, `delay`) **càng thấp càng tốt**."
    )
    lines = [
        "## 1. Hồ Sơ Nghiệp Vụ & Ý Đồ Dữ Liệu",
        f"- **Chân dung nghiệp vụ:** **{detective.get('industry', 'Vận hành Kinh doanh')}** *(Độ tự tin: {detective.get('confidence', '')})*.",
        f"- **Mô hình vận hành & Đơn vị quan sát:** {detective.get('owner_model', '')} {detective.get('event_nature', '')}",
        f"- **Từ điển chỉ số & Chiều hướng:** Đang phân tích chuỗi **{val_col}** theo trục thời gian **{time_col}**. {cls_hint}",
        "",
        "## 2. Xử Lý Ô Trống & Công Thức Đã Lập",
        f"- {autofill_res.get('summary', '')}",
    ]
    for r_txt in autofill_res.get("rules") or []:
        lines.append(r_txt)

    lines.extend([
        "",
        "## 3. Phân Tích Kinh Tế Lượng, Dự Báo Đa Khung (1M / 3M / 6M) & Chẩn Đoán",
    ])
    if fc_res.get("ok"):
        lines.append(f"- **Tần suất chuẩn hóa:** `{fc_res['freq_label']}` — Quy đổi bước dự báo: `1M = {fc_res['steps']['1M']} kỳ`, `3M = {fc_res['steps']['3M']} kỳ`, `6M = {fc_res['steps']['6M']} kỳ`.")
        for d_note in fc_res.get("diagnostics") or []:
            lines.append(f"- {d_note}")
    else:
        lines.append(f"- ⚠️ Chưa đủ chuỗi thời gian để hồi quy đa khung: {fc_res.get('reason', '')}")

    lines.extend([
        "",
        "## 4. Các Vùng Tự Khoanh Đỏ Trên Đồ Thị & Deep Customer Insights",
    ])
    issues = forensic_res.get("all_issues") or []
    if issues:
        for idx_i, iss in enumerate(issues[:3], 1):
            lines.extend([
                f"### 🔴 Vùng Khoanh #{idx_i}: {iss['title']} — Mức độ: [{iss['severity']}]",
                f"- **Tọa độ & Ranh giới vùng khoanh:** Biểu đồ `{iss['chart_title']}` | Dạng tín hiệu: `{iss['pattern']}`.",
                f"- **Bằng chứng số liệu (Fact):** {iss['exact_evidence']}",
                f"- **Customer Insights (Hypothesis):** *Hành vi & ma sát:* {iss['hypothesis']} Khách hàng kỳ vọng tính ổn định và trải nghiệm liền mạch nhưng gặp điểm nghẽn tại vùng này, làm tăng nguy cơ rời bỏ (churn).",
                f"- **Cách kiểm chứng:** {iss['verification_step']}",
            ])
    else:
        lines.append("- Chuỗi dữ liệu lịch sử & dự báo không ghi nhận cú sốc đứt gãy vượt ngưỡng; hành vi khách hàng vận động theo quán tính xu hướng hiện tại.")

    slope_6m = fc_res["fit_stats"]["6M"]["slope"] if fc_res.get("ok") else 0.0
    trend_dir = "suy giảm / chững lại" if slope_6m < 0 else "tăng trưởng"
    lines.extend([
        "",
        "## 5. Lộ Trình Chiến Lược Ngắn Hạn – Trung Hạn – Dài Hạn",
        f"1. **Ngắn hạn (0–30 ngày / Quick Wins):** *Insight nguồn:* Biến động ngắn hạn `1M` trên `{val_col}` ({trend_dir}). *Hành động:* Xử lý ngay các điểm nghẽn vận hành/CSKH tại nhóm sụt giảm mạnh; kích hoạt chiến dịch giữ chân nhóm khách hàng có tần suất cao. *Đơn vị:* Sales & CSKH. *KPI:* Giảm 15% tỷ lệ hụt đơn/rời bỏ trong 30 ngày.",
        f"2. **Trung hạn (1–3 tháng / System & Experience Optimization):** *Insight nguồn:* Lệch pha giữa kỳ vọng dịch vụ và điểm chạm thực tế. *Hành động:* Chuẩn hóa SLA xử lý đơn, tái cấu trúc gói ưu đãi theo phân khúc giá trị và thiết lập cảnh báo tự động theo ngưỡng `Fit 3M`. *Đơn vị:* Product & Operations. *KPI:* Cải thiện 10–18% biên lợi nhuận ròng và chỉ số lặp lại giao dịch.",
        "3. **Dài hạn (3–12+ tháng / Structural Bets & Moat):** *Insight nguồn:* Rủi ro biến động chu kỳ 6 tháng. *Hành động:* Xây dựng mô hình dự báo nhu cầu & cá nhân hóa ưu đãi tự động theo vòng đời khách hàng để triệt tiêu điểm nghẽn mùa vụ. *Đơn vị:* Data / Strategy & Ban điều hành. *KPI:* Duy trì hệ số góc tăng trưởng `6M` dương bền vững ($\beta_1 > 0$).",
        "",
        "## 6. Bảng Thẩm Định Độ Khả Thi & Thứ Tự Ưu Tiên Thực Thi",
        "| Sáng kiến Chiến lược | Kỹ thuật (1-5) | Tài chính ROI (1-5) | Vận hành (1-5) | Nhân sự (1-5) | Thị trường/Pháp lý (1-5) | Điểm TB | Phán quyết |",
        "| :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: |",
        "| 1. Quick-win tháo gỡ ma sát & giữ chân 30 ngày | 4.5 | 4.5 | 4.0 | 4.0 | 4.5 | **4.3** | **[GO]** |",
        "| 2. Chuẩn hóa SLA & Cảnh báo tự động khung 3M | 3.5 | 4.0 | 3.5 | 3.5 | 4.0 | **3.7** | **[MODIFY / PILOT]** |",
        "| 3. Nền tảng cá nhân hóa & Dự báo dài hạn 6M+ | 3.0 | 3.5 | 3.0 | 3.0 | 4.0 | **3.3** | **[DEFER]** |",
        "",
        "- **Top 3 việc làm ngay:** (1) Khóa sổ và rà soát các dòng `[MISSING / CẦN XÁC NHẬN]` ở Giai đoạn 2; (2) Theo dõi sát chỉ số thực tế tuần tới so với dải dự báo `Fit 1M` và `Fit 3M`; (3) Triển khai ngay gói Quick-win `[GO]` cho nhóm khách hàng trọng điểm."
    ])
    return "\n".join(lines)


with tab9:
    import plotly.graph_objects as go

    st.markdown('<div class="section-banner">🔮 DỰ BÁO XU HƯỚNG & KINH TẾ LƯỢNG</div>', unsafe_allow_html=True)
    st.caption("Kiểm toán dữ liệu & tự lập công thức → Dự báo xu hướng 1M / 3M / 6M theo độ khớp hồi quy (kèm khoảng tin cậy 95%) → Ma trận đối chiếu & chẩn đoán đảo chiều.")

    fc_sources = {tname: df_t for tname, df_t in active_tables.items() if not df_t.empty}
    if not fc_sources:
        st.info("Chưa có bảng dữ liệu hợp lệ để chạy dự báo xu hướng.")
    else:
        fc_c1, fc_c2, fc_c3, fc_c4 = st.columns([1.4, 1.2, 1.2, 1.1])
        with fc_c1:
            fc_tbl_name = st.selectbox("1. Chọn bảng dữ liệu phân tích:", list(fc_sources.keys()), key=f"fc_tbl_{dataset_sig}")

        fc_tbl_hash = hashlib.md5(fc_tbl_name.encode("utf-8")).hexdigest()[:6]
        df_fc_base = fc_sources[fc_tbl_name].loc[:, ~fc_sources[fc_tbl_name].columns.duplicated()].copy()
        fc_cls = classify_table_columns(df_fc_base)
        time_candidates = fc_cls["dates"] + [c for c in df_fc_base.columns if c not in fc_cls["dates"]]
        val_candidates = fc_cls["metrics"] if fc_cls["metrics"] else df_fc_base.select_dtypes(include="number").columns.tolist()

        with fc_c2:
            fc_time_col = st.selectbox("2. Trục thời gian / Chuỗi kỳ:", time_candidates, key=f"fc_time_{dataset_sig}_{fc_tbl_hash}")
        with fc_c3:
            if val_candidates:
                fc_val_col = st.selectbox("3. Chỉ số cần dự báo:", val_candidates, key=f"fc_val_{dataset_sig}_{fc_tbl_hash}")
            else:
                fc_val_col = None
                st.warning("Bảng không có cột số.")
        with fc_c4:
            fc_horizon_view = st.selectbox(
                "4. Tầm nhìn vẽ biểu đồ:",
                ["6M (Toàn cảnh 6 tháng)", "3M (Trung hạn 3 tháng)", "1M (Ngắn hạn 1 tháng)"],
                key=f"fc_hview_{dataset_sig}_{fc_tbl_hash}"
            )

        h_key = "1M" if fc_horizon_view.startswith("1M") else ("3M" if fc_horizon_view.startswith("3M") else "6M")
        autofill_result = _run_smart_autofill_stage2(df_fc_base)
        df_fc_clean = autofill_result["cleaned_df"]
        fc_suite_base = _compute_econometric_forecast_suite(df_fc_clean, fc_time_col, fc_val_col) if fc_val_col else {"ok": False, "reason": "Thiếu cột chỉ số số học."}

        fc_suite = fc_suite_base
        dropped_last_lbl = None
        drop_last_opt = False

        if fc_suite_base.get("ok"):
            # Phát hiện nhanh kỳ cuối biến động mạnh (thường do kỳ chưa chốt đủ dữ liệu)
            _yh_b = fc_suite_base["y_hist"]
            _last_is_anomalous = False
            _med_prev = None
            if len(_yh_b) >= 6:
                _prev_slice = _yh_b[-8:-1] if len(_yh_b) >= 8 else _yh_b[:-1]
                _med_prev = float(np.median(_prev_slice))
                if abs(_med_prev) > 1e-9 and abs(_yh_b[-1] - _med_prev) / abs(_med_prev) >= 0.40:
                    _last_is_anomalous = True

            # Thanh điều khiển hiển thị gọn trên 1 hàng
            with st.container(border=True):
                opt_c1, opt_c2, opt_c3 = st.columns([2.4, 1.3, 1.5])
                with opt_c1:
                    fc_mode_focus = f"Tập trung: Fit {h_key} + 95% CI (Khuyến nghị)"
                    fc_mode_cmp = "So sánh cả 3 cửa sổ (1M / 3M / 6M)"
                    fc_view_mode = st.radio(
                        "Chế độ hiển thị biểu đồ:",
                        [fc_mode_focus, fc_mode_cmp],
                        horizontal=True,
                        key=f"fc_vmode_{dataset_sig}_{fc_tbl_hash}_{h_key}"
                    )
                with opt_c2:
                    st.markdown("<div style='height:18px;'></div>", unsafe_allow_html=True)
                    zoom_recent = st.checkbox(
                        "🔍 Phóng to gần kỳ cuối",
                        value=(h_key == "1M"),
                        key=f"fc_zoom_{dataset_sig}_{fc_tbl_hash}_{h_key}"
                    )
                with opt_c3:
                    st.markdown("<div style='height:18px;'></div>", unsafe_allow_html=True)
                    can_drop_last = len(fc_suite_base["x_hist"]) >= 4
                    drop_last_opt = st.checkbox(
                        "✂️ Loại kỳ cuối chưa chốt",
                        value=False,
                        disabled=(not can_drop_last),
                        key=f"fc_droplast_{dataset_sig}_{fc_tbl_hash}"
                    )

                if drop_last_opt and can_drop_last:
                    _last_lbl = str(fc_suite_base["x_hist"][-1])
                    _freq_lbl = fc_suite_base["freq_label"]
                    _df_trim = df_fc_clean.copy()
                    if _freq_lbl.startswith("Ngày"):
                        _pdt = pd.to_datetime(_df_trim[fc_time_col], errors="coerce")
                        _df_trim = _df_trim.loc[_pdt.notna() & (_pdt.dt.strftime("%Y-%m-%d") != _last_lbl)]
                    elif _freq_lbl.startswith("Tuần"):
                        _pdt = pd.to_datetime(_df_trim[fc_time_col], errors="coerce")
                        _wstr = _pdt.dt.to_period("W").apply(lambda r: r.start_time.strftime("%Y-%m-%d") if pd.notna(r) else "")
                        _df_trim = _df_trim.loc[_pdt.notna() & (_wstr != _last_lbl)]
                    elif _freq_lbl.startswith("Tháng"):
                        _pdt = pd.to_datetime(_df_trim[fc_time_col], errors="coerce")
                        _df_trim = _df_trim.loc[_pdt.notna() & (_pdt.dt.strftime("%Y-%m") != _last_lbl)]
                    else:
                        _df_trim = _df_trim.loc[_df_trim[fc_time_col].astype(str) != _last_lbl]

                    _fc_try = _compute_econometric_forecast_suite(_df_trim, fc_time_col, fc_val_col)
                    if _fc_try.get("ok"):
                        fc_suite = _fc_try
                        dropped_last_lbl = _last_lbl

                x_hist = fc_suite["x_hist"]
                y_hist = fc_suite["y_hist"]
                n_hist = len(x_hist)
                step_cut = fc_suite["steps"][h_key]
                x_fut_cut = fc_suite["x_fut"][:step_cut]

                # KPI tóm tắt khớp đúng tầm nhìn đang chọn
                p_stat = fc_suite["fit_stats"][h_key]
                p_win = p_stat["window_pts"]
                p_slope = p_stat["slope"]
                p_r2 = p_stat["r2"]
                p_rmse = p_stat["rmse"]
                p_fit_vals = fc_suite["fit_lines_hist"][h_key]
                p_fit_end = p_fit_vals[-1] if (p_fit_vals and p_fit_vals[-1] is not None) else y_hist[-1]
                p_pred_cut = fc_suite["forecast_paths"][h_key]["y_pred"][:step_cut]
                end_pred = p_pred_cut[-1]
                end_ci = 1.96 * p_rmse * math.sqrt(1.0 + (step_cut / max(1.0, p_win)))
                delta_pct_txt = f"{((end_pred - p_fit_end) / abs(p_fit_end)) * 100:+.1f}% so với nền Fit" if abs(p_fit_end) > 1e-9 else "Nền Fit ≈ 0"
                recent_avg = float(np.mean(y_hist[-p_win:]))

                s1 = fc_suite["fit_stats"]["1M"]["slope"]
                s6 = fc_suite["fit_stats"]["6M"]["slope"]
                if s6 > 0 and s1 < 0:
                    sig_val, sig_sub = "Đảo chiều giảm", "6M tăng, 1M quay đầu giảm"
                elif s6 < 0 and s1 > 0:
                    sig_val, sig_sub = "Phục hồi sớm", "6M giảm, 1M bật tăng"
                elif s1 > s6 and s1 > 0:
                    sig_val, sig_sub = "Tăng gia tốc", "Đà 1M vượt nền 6M"
                elif s1 < s6 and s1 < 0:
                    sig_val, sig_sub = "Giảm gia tốc", "Đà 1M dốc hơn 6M"
                elif s6 >= 0:
                    sig_val, sig_sub = "Đồng pha tăng", "1M / 3M / 6M cùng hướng"
                else:
                    sig_val, sig_sub = "Đồng pha giảm", "1M / 3M / 6M cùng hướng"

                render_powerbi_kpi_cards([
                    {
                        "title": f"📍 Thực tế kỳ cuối ({x_hist[-1]})",
                        "value": _fmt_kpi_num(y_hist[-1]),
                        "sub": f"TB {h_key} ({p_win} điểm): {_fmt_kpi_num(recent_avg)}"
                    },
                    {
                        "title": f"📐 Xu hướng Fit {h_key}",
                        "value": f"{p_slope:+,.2f}/kỳ",
                        "sub": f"R²: {p_r2 * 100:.1f}%  |  RMSE: {_fmt_kpi_num(p_rmse)}"
                    },
                    {
                        "title": f"🎯 Dự báo cuối {h_key} ({x_fut_cut[-1]})",
                        "value": _fmt_kpi_num(end_pred),
                        "sub": f"±{_fmt_kpi_num(end_ci)} (95% CI) · {delta_pct_txt}"
                    },
                    {
                        "title": "🚦 Tín hiệu đa khung",
                        "value": sig_val,
                        "sub": sig_sub
                    },
                ])

                st.markdown("")

                # Tiêu đề đặt ngoài Plotly để tuyệt đối không đè chữ legend
                fc_chart_title = f"[{fc_tbl_name}] Dự báo {fc_val_col} ({h_key}) theo {fc_time_col}"
                st.markdown(f"#### 📈 {fc_chart_title}")
                meta_parts = [
                    f"Tần suất chuẩn hóa: **{fc_suite['freq_label']}**",
                    f"Cửa sổ Fit: `1M` ({fc_suite['fit_stats']['1M']['window_pts']} điểm) · `3M` ({fc_suite['fit_stats']['3M']['window_pts']} điểm) · `6M` ({fc_suite['fit_stats']['6M']['window_pts']} điểm)",
                ]
                if dropped_last_lbl:
                    meta_parts.append(f"Đã loại kỳ cuối: `{dropped_last_lbl}`")
                st.caption("  |  ".join(meta_parts))

                # Phóng to cửa sổ gần kỳ cuối nếu người dùng bật
                if zoom_recent and n_hist > 20:
                    zoom_keep = max(step_cut * 2, p_win + 15)
                    cut_idx = max(0, n_hist - zoom_keep)
                else:
                    cut_idx = 0

                x_hist_disp = x_hist[cut_idx:]
                y_hist_disp = y_hist[cut_idx:]

                _fc_palette = {
                    "1M": ("#2563EB", "rgba(37, 99, 235, 0.14)", "#93C5FD"),
                    "3M": ("#059669", "rgba(5, 150, 105, 0.14)", "#6EE7B7"),
                    "6M": ("#DC2626", "rgba(220, 38, 38, 0.14)", "#FCA5A5"),
                }

                fig_fc = go.Figure()

                # 1. Dữ liệu lịch sử thực tế (tự bỏ chấm marker nếu dày đặc > 90 điểm)
                fig_fc.add_trace(go.Scatter(
                    x=x_hist_disp,
                    y=y_hist_disp,
                    mode="lines" if len(x_hist_disp) > 90 else "lines+markers",
                    name="Thực tế (Lịch sử)",
                    line=dict(color="#0F172A", width=1.8),
                    marker=dict(size=4, color="#0F172A"),
                    hovertemplate="%{y:,.2f}<extra>Thực tế</extra>"
                ))

                if fc_view_mode == fc_mode_focus:
                    main_hex, ci_rgba, fit_hex = _fc_palette[h_key]
                    y_fit_slice = p_fit_vals[cut_idx:]
                    xf_hist_clean = [xh for xh, yf in zip(x_hist_disp, y_fit_slice) if yf is not None]
                    yf_hist_clean = [yf for yf in y_fit_slice if yf is not None]

                    # Vùng khoảng tin cậy 95% (bắt đầu mượt từ điểm Fit cuối cùng)
                    ci_upper = [p_fit_end]
                    ci_lower = [p_fit_end]
                    for k_step, y_p in enumerate(p_pred_cut, 1):
                        ci_h = 1.96 * p_rmse * math.sqrt(1.0 + (k_step / max(1.0, p_win)))
                        ci_upper.append(round(y_p + ci_h, 2))
                        ci_lower.append(round(y_p - ci_h, 2))
                    x_band = [x_hist[-1]] + x_fut_cut

                    fig_fc.add_trace(go.Scatter(
                        x=x_band,
                        y=ci_upper,
                        mode="lines",
                        line=dict(width=0),
                        showlegend=False,
                        hoverinfo="skip"
                    ))
                    fig_fc.add_trace(go.Scatter(
                        x=x_band,
                        y=ci_lower,
                        mode="lines",
                        line=dict(width=0),
                        fill="tonexty",
                        fillcolor=ci_rgba,
                        name="Khoảng tin cậy 95%",
                        hoverinfo="skip"
                    ))

                    # Đường Fit quá khứ
                    if xf_hist_clean:
                        fig_fc.add_trace(go.Scatter(
                            x=xf_hist_clean,
                            y=yf_hist_clean,
                            mode="lines",
                            name=f"Xu hướng Fit {h_key}",
                            line=dict(color=fit_hex, width=2.0, dash="dot"),
                            hovertemplate="%{y:,.2f}<extra>Fit quá khứ " + h_key + "</extra>"
                        ))

                    # Đường Dự báo nối mượt từ điểm Fit cuối (không gãy dọc về điểm nhiễu cuối!)
                    fig_fc.add_trace(go.Scatter(
                        x=x_band,
                        y=[p_fit_end] + p_pred_cut,
                        mode="lines",
                        name=f"Dự báo {h_key} (từ Fit {h_key})",
                        line=dict(color=main_hex, width=2.8, dash="dash"),
                        hovertemplate="%{y:,.2f}<extra>Dự báo " + h_key + "</extra>"
                    ))

                    # Điểm nhấn tại cuối chân trời dự báo
                    fig_fc.add_trace(go.Scatter(
                        x=[x_fut_cut[-1]],
                        y=[end_pred],
                        mode="markers",
                        showlegend=False,
                        marker=dict(size=9, color=main_hex, line=dict(color="#FFFFFF", width=2)),
                        hovertemplate=f"{end_pred:,.2f} (±{end_ci:,.1f})<extra>Cuối kỳ {h_key}</extra>"
                    ))
                else:
                    # Chế độ so sánh 3 cửa sổ: nối mượt từ Fit cuối, bỏ marker dày đặc, làm nổi bật cửa sổ khớp tầm nhìn
                    for w_lbl in ["6M", "3M", "1M"]:
                        w_hex, _, w_fit_hex = _fc_palette[w_lbl]
                        is_primary = (w_lbl == h_key)
                        w_fit_all = fc_suite["fit_lines_hist"][w_lbl]
                        w_fit_end = w_fit_all[-1] if (w_fit_all and w_fit_all[-1] is not None) else y_hist[-1]
                        w_fit_slice = w_fit_all[cut_idx:]
                        xw_clean = [xh for xh, yf in zip(x_hist_disp, w_fit_slice) if yf is not None]
                        yw_clean = [yf for yf in w_fit_slice if yf is not None]
                        y_pred_w = fc_suite["forecast_paths"][w_lbl]["y_pred"][:step_cut]

                        if xw_clean:
                            fig_fc.add_trace(go.Scatter(
                                x=xw_clean,
                                y=yw_clean,
                                mode="lines",
                                name=f"Fit {w_lbl}",
                                line=dict(color=w_fit_hex, width=2.0 if is_primary else 1.4, dash="dot"),
                                opacity=0.95 if is_primary else 0.55,
                                hovertemplate="%{y:,.2f}<extra>Fit " + w_lbl + "</extra>"
                            ))

                        fc_leg_name = f"Dự báo từ Fit {w_lbl}"
                        if w_lbl == "1M" and h_key == "6M":
                            fc_leg_name += " (ngoại suy xa)"
                        elif is_primary:
                            fc_leg_name += " ★"

                        fig_fc.add_trace(go.Scatter(
                            x=[x_hist[-1]] + x_fut_cut,
                            y=[w_fit_end] + y_pred_w,
                            mode="lines",
                            name=fc_leg_name,
                            line=dict(color=w_hex, width=2.8 if is_primary else 1.8, dash="dash"),
                            opacity=1.0 if is_primary else 0.72,
                            hovertemplate="%{y:,.2f}<extra>" + fc_leg_name + "</extra>"
                        ))

                        fig_fc.add_trace(go.Scatter(
                            x=[x_fut_cut[-1]],
                            y=[y_pred_w[-1]],
                            mode="markers",
                            showlegend=False,
                            marker=dict(
                                size=8 if is_primary else 6,
                                color=w_hex,
                                line=dict(color="#FFFFFF", width=1.5)
                            ),
                            hovertemplate=f"{y_pred_w[-1]:,.2f}<extra>Cuối kỳ (Fit {w_lbl})</extra>"
                        ))

                # Vạch đứng phân tách Lịch sử / Dự báo (dùng add_shape tương thích mọi phiên bản Plotly)
                fig_fc.add_shape(
                    type="line",
                    x0=x_hist[-1], x1=x_hist[-1],
                    y0=0, y1=1,
                    xref="x", yref="paper",
                    line=dict(color=primary_color, width=1.8, dash="dashdot")
                )
                fig_fc.add_annotation(
                    x=x_hist[-1], y=1.01,
                    xref="x", yref="paper",
                    text="Mốc chốt lịch sử",
                    showarrow=False,
                    yanchor="bottom",
                    font=dict(size=11, color=primary_color)
                )

                fig_fc.update_layout(
                    height=440,
                    hovermode="x unified",
                    margin=dict(l=18, r=24, t=36, b=92),
                    paper_bgcolor="rgba(0,0,0,0)",
                    plot_bgcolor="rgba(255,255,255,0.72)",
                    xaxis=dict(title="", gridcolor="rgba(148,163,184,0.16)"),
                    yaxis=dict(
                        title=fc_val_col,
                        gridcolor="rgba(148,163,184,0.22)",
                        zeroline=True,
                        zerolinecolor="rgba(100,116,139,0.38)"
                    ),
                    legend=dict(
                        orientation="h",
                        yanchor="top",
                        y=-0.16,
                        xanchor="center",
                        x=0.5,
                        title_text="",
                        font=dict(size=12)
                    )
                )
                st.plotly_chart(fig_fc, use_container_width=True, config={"displaylogo": False})

                # Chú thích tự động nếu kỳ cuối biến động mạnh hoặc có giá trị âm
                if (not dropped_last_lbl) and _last_is_anomalous and _med_prev is not None:
                    st.caption(
                        f"💡 **Lưu ý dữ liệu:** Kỳ cuối (`{fc_suite_base['x_hist'][-1]}`) có giá trị **{_yh_b[-1]:,.2f}**, "
                        f"lệch đáng kể so với trung vị các kỳ gần nhất (**{_med_prev:,.2f}**) — có thể là kỳ chưa chốt đủ. "
                        "Đường dự báo đã tự nối mượt từ đường xu hướng hồi quy thay vì điểm nhiễu cuối; bạn có thể tích **✂️ Loại kỳ cuối chưa chốt** để kiểm tra lại độ dốc."
                    )
                if any(v < 0 for v in y_hist):
                    st.caption("ℹ️ Chuỗi lịch sử có giá trị âm (ví dụ: đơn hoàn trả / điều chỉnh giảm), có thể làm kéo thấp đường xu hướng hoặc mở rộng biên sai số RMSE.")

                # Lưu biểu đồ vào Dashboard (Tab 3) & Báo cáo Word/PDF (Tab 7)
                fc_sig = hashlib.md5(f"FC|{fc_tbl_name}|{fc_time_col}|{fc_val_col}|{h_key}".encode("utf-8")).hexdigest()[:10]
                fc_uid = f"fc_chart_{fc_sig}"
                fc_export_df = pd.DataFrame({
                    fc_time_col: x_hist + x_fut_cut,
                    fc_val_col: y_hist + p_pred_cut
                })
                inc_fc_chart = st.checkbox(
                    f"📌 Tick đưa biểu đồ dự báo [{fc_chart_title}] vào Dashboard (Tab 3) & Báo cáo Word/PDF (Tab 7)",
                    value=(fc_uid in st.session_state[charts_store_key]),
                    key=f"chk_fc_chart_{dataset_sig}_{fc_tbl_hash}_{fc_sig}"
                )
                if inc_fc_chart:
                    st.session_state[charts_store_key][fc_uid] = {
                        "uid": fc_uid,
                        "title": fc_chart_title,
                        "section": "Econometric Forecast",
                        "chart_type": "Line",
                        "x_col": fc_time_col,
                        "y_col": fc_val_col,
                        "color_col": None,
                        "records": fc_export_df.tail(24).to_dict(orient="records")
                    }
                else:
                    st.session_state[charts_store_key].pop(fc_uid, None)

            with st.container(border=True):
                st.markdown("#### 📊 Ma trận Kinh tế lượng: Cửa sổ Fit (1M / 3M / 6M) → Chân trời Dự báo (1M / 3M / 6M)")
                st.dataframe(fc_suite["matrix_df"], use_container_width=True, hide_index=True)
                st.caption("Biên sai số ±95% CI = `1.96 × RMSE × √(1 + h / N_fit)`. Nên ưu tiên đường Fit có quy mô cửa sổ tương ứng với tầm nhìn cần hoạch định.")
                for diag_msg in fc_suite["diagnostics"]:
                    st.markdown(f"- {diag_msg}")
        else:
            with st.container(border=True):
                st.markdown(f"### 📈 Biểu đồ Dự báo Xu hướng Kinh tế lượng (`{fc_val_col}` theo `{fc_time_col}`)")
                st.warning(f"⚠️ Không thể dựng biểu đồ dự báo chuỗi thời gian: {fc_suite_base.get('reason', '')}")

        with st.expander("🧹 Giai đoạn 2: Kiểm toán Ô trống & Tự lập Công thức (Formula & Smart Auto-Fill)", expanded=autofill_result["has_nulls"]):
            st.markdown(autofill_result["summary"])
            for r_item in autofill_result["rules"]:
                st.markdown(r_item)
            if autofill_result["has_nulls"]:
                st.dataframe(autofill_result["preview_df"], use_container_width=True, hide_index=True)



