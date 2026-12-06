import base64
import hashlib
import html
import io
import json
import math
import os
import re
import sqlite3
import sys
import urllib.request
import uuid
from datetime import datetime, timedelta, timezone

import numpy as np
import pandas as pd
import plotly.express as px
import streamlit as st

try:
    import google.generativeai as genai
    HAS_GENAI = True
except Exception:
    HAS_GENAI = False

try:
    from PIL import Image, ImageDraw, ImageFont
    HAS_PIL = True
except Exception:
    HAS_PIL = False

try:
    import docx
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Inches, Pt, RGBColor
    HAS_DOCX = True
except Exception:
    HAS_DOCX = False

try:
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.utils import ImageReader
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.pdfgen import canvas as rl_canvas
    HAS_REPORTLAB = True
except Exception:
    HAS_REPORTLAB = False

st.set_page_config(
    page_title="La Roha Agent — La Roja Company",
    page_icon="🇪🇸",
    layout="wide",
    initial_sidebar_state="expanded"
)


def get_vn_now() -> datetime:
    return datetime.now(timezone(timedelta(hours=7)))


def _hex_to_rgb(hex_str: str) -> tuple:
    h = str(hex_str or "#0284C7").strip().lstrip("#")
    if len(h) == 3:
        h = "".join(c * 2 for c in h)
    if len(h) != 6:
        return (2, 132, 199)
    try:
        return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))
    except Exception:
        return (2, 132, 199)


def _rgb_to_hex(rgb: tuple) -> str:
    r, g, b = [max(0, min(255, int(x))) for x in rgb]
    return f"#{r:02X}{g:02X}{b:02X}"


def _mix_rgb(rgb: tuple, target_rgb: tuple, ratio: float) -> tuple:
    r = int(rgb[0] * (1.0 - ratio) + target_rgb[0] * ratio)
    g = int(rgb[1] * (1.0 - ratio) + target_rgb[1] * ratio)
    b = int(rgb[2] * (1.0 - ratio) + target_rgb[2] * ratio)
    return (r, g, b)


def _relative_luminance(rgb: tuple) -> float:
    def _lin(c):
        v = c / 255.0
        return v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4
    return 0.2126 * _lin(rgb[0]) + 0.7152 * _lin(rgb[1]) + 0.0722 * _lin(rgb[2])


def build_dynamic_palette(primary_hex: str) -> dict:
    p_rgb = _hex_to_rgb(primary_hex)
    dark_rgb = _mix_rgb(p_rgb, (15, 23, 42), 0.58)
    deep_rgb = _mix_rgb(p_rgb, (0, 0, 0), 0.32)
    soft_rgb = _mix_rgb(p_rgb, (255, 255, 255), 0.88)
    light_rgb = _mix_rgb(p_rgb, (255, 255, 255), 0.94)
    border_rgb = _mix_rgb(p_rgb, (255, 255, 255), 0.72)

    lum = _relative_luminance(p_rgb)
    contrast_with_white = (1.05) / (lum + 0.05)
    accent_text_rgb = p_rgb if contrast_with_white >= 4.2 else dark_rgb

    return {
        "primary": _rgb_to_hex(p_rgb),
        "primary_rgb": p_rgb,
        "dark": _rgb_to_hex(dark_rgb),
        "dark_rgb": dark_rgb,
        "deep": _rgb_to_hex(deep_rgb),
        "soft": _rgb_to_hex(soft_rgb),
        "light": _rgb_to_hex(light_rgb),
        "light_rgb": light_rgb,
        "border_tint": _rgb_to_hex(border_rgb),
        "accent_text": _rgb_to_hex(accent_text_rgb),
    }


if "theme_primary_hex" not in st.session_state:
    st.session_state["theme_primary_hex"] = "#0284C7"

PALETTE = build_dynamic_palette(st.session_state["theme_primary_hex"])


def _find_unicode_ttf(bold: bool = False) -> str:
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


@st.cache_data(show_spinner=False)
def _get_spain_logo_data_uri() -> str:
    png_bytes = build_spain_crest_png_bytes(size=220, watermark_opacity=1.0)
    if png_bytes:
        return "data:image/png;base64," + base64.b64encode(png_bytes).decode("utf-8")
    svg_fallback = """<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 120 120">
      <circle cx="60" cy="60" r="56" fill="#0284C7" stroke="#FACC15" stroke-width="5"/>
      <text x="60" y="68" text-anchor="middle" fill="#FFFFFF" font-size="28" font-weight="bold">LR</text>
    </svg>"""
    return "data:image/svg+xml;base64," + base64.b64encode(svg_fallback.encode("utf-8")).decode("utf-8")


SPAIN_LOGO_URI = _get_spain_logo_data_uri()


def inject_global_css(pal: dict):
    p_hex = pal["primary"]
    p_rgb = pal["primary_rgb"]
    dark_hex = pal["dark"]
    deep_hex = pal["deep"]
    soft_hex = pal["soft"]
    light_hex = pal["light"]
    border_hex = pal["border_tint"]
    accent_txt = pal["accent_text"]

    st.markdown(
        f"""
        <style>
        .stApp {{
            background: linear-gradient(155deg, {light_hex} 0%, #FFFFFF 48%, {soft_hex} 100%) !important;
            color: #0F172A !important;
        }}
        [data-testid="stSidebar"] {{
            background: linear-gradient(180deg, {soft_hex} 0%, #FFFFFF 42%, {light_hex} 100%) !important;
            border-right: 1.5px solid {border_hex} !important;
        }}
        .laroha-header-wrap {{
            display: flex;
            align-items: center;
            gap: 14px;
            padding: 8px 0 6px 0;
        }}
        .laroha-header-logo {{
            width: 56px;
            height: 62px;
            object-fit: contain;
            filter: drop-shadow(0 3px 6px rgba(15, 23, 42, 0.14));
        }}
        .laroha-header-title {{
            font-size: 2.15rem;
            font-weight: 800;
            letter-spacing: -0.4px;
            margin: 0;
            line-height: 1.15;
            background: linear-gradient(120deg, {accent_txt} 0%, {p_hex} 62%, {dark_hex} 100%);
            -webkit-background-clip: text;
            -webkit-text-fill-color: transparent;
        }}
        .laroha-header-sub {{
            font-size: 0.92rem;
            color: #475569;
            margin-top: 3px;
            font-weight: 500;
        }}
        .section-banner {{
            background: linear-gradient(120deg, {p_hex} 0%, {dark_hex} 100%);
            color: #FFFFFF;
            padding: 11px 16px;
            border-radius: 12px;
            font-weight: 700;
            font-size: 1.02rem;
            letter-spacing: 0.2px;
            box-shadow: 0 4px 12px rgba({p_rgb[0]}, {p_rgb[1]}, {p_rgb[2]}, 0.22);
            margin-bottom: 12px;
        }}
        .pbi-kpi-card {{
            background: linear-gradient(145deg, #FFFFFF 0%, {light_hex} 100%);
            border: 1.5px solid {border_hex};
            border-top: 4px solid {p_hex};
            border-radius: 14px;
            padding: 14px 16px;
            box-shadow: 0 4px 14px rgba(15, 23, 42, 0.05);
            height: 100%;
        }}
        .pbi-kpi-title {{
            font-size: 0.78rem;
            font-weight: 700;
            color: #475569;
            text-transform: uppercase;
            letter-spacing: 0.4px;
            margin-bottom: 6px;
        }}
        .pbi-kpi-value {{
            font-size: 1.55rem;
            font-weight: 800;
            color: {accent_txt};
            line-height: 1.2;
            margin-bottom: 4px;
        }}
        .pbi-kpi-sub {{
            font-size: 0.78rem;
            color: #64748B;
            font-weight: 500;
        }}
        .sb-brand-card {{
            display: flex;
            align-items: center;
            gap: 11px;
            background: linear-gradient(135deg, #FFFFFF 0%, {soft_hex} 100%);
            border: 1.5px solid {border_hex};
            border-radius: 14px;
            padding: 11px 12px;
            margin-bottom: 10px;
            box-shadow: 0 4px 12px rgba({p_rgb[0]}, {p_rgb[1]}, {p_rgb[2]}, 0.12);
        }}
        .sb-brand-card img {{
            width: 44px;
            height: 49px;
            object-fit: contain;
            flex-shrink: 0;
        }}
        .sb-brand-name {{
            font-size: 0.98rem;
            font-weight: 800;
            color: {accent_txt};
            line-height: 1.15;
        }}
        .sb-brand-sub {{
            font-size: 0.74rem;
            color: #475569;
            font-weight: 600;
            margin-top: 2px;
        }}
        .sb-status-pill {{
            display: inline-block;
            margin-top: 4px;
            padding: 1px 8px;
            border-radius: 999px;
            font-size: 0.68rem;
            font-weight: 700;
            background: {light_hex};
            color: {accent_txt};
            border: 1px solid {border_hex};
        }}
        .sb-pulse-card {{
            background: rgba(255, 255, 255, 0.86);
            border: 1px solid {border_hex};
            border-left: 4px solid {p_hex};
            border-radius: 12px;
            padding: 9px 11px;
            margin: 8px 0 12px 0;
            box-shadow: 0 2px 8px rgba(15, 23, 42, 0.04);
        }}
        .sb-pulse-row {{
            display: flex;
            justify-content: space-between;
            align-items: center;
            font-size: 0.77rem;
            color: #334155;
            padding: 2px 0;
        }}
        .sb-pulse-badge {{
            font-weight: 700;
            color: {accent_txt};
            background: {light_hex};
            padding: 1px 7px;
            border-radius: 6px;
            font-size: 0.73rem;
        }}
        .sb-footer-card {{
            margin-top: 14px;
            padding: 10px 12px;
            border-radius: 12px;
            background: linear-gradient(125deg, {dark_hex} 0%, {deep_hex} 100%);
            color: #FFFFFF;
            text-align: center;
            font-size: 0.75rem;
            font-weight: 700;
            box-shadow: 0 4px 10px rgba(15, 23, 42, 0.16);
        }}
        [data-testid="stSidebar"] .stButton > button {{
            border-radius: 10px !important;
            font-weight: 600 !important;
            transition: all 0.16s ease !important;
        }}
        [data-testid="stSidebar"] .stButton > button:hover {{
            border-color: {p_hex} !important;
            transform: translateY(-1px);
        }}
        .forensic-issue-box {{
            background: #FFFFFF;
            border: 1px solid #E2E8F0;
            border-left: 5px solid #0284C7;
            border-radius: 12px;
            padding: 12px 15px;
            margin: 8px 0;
            box-shadow: 0 3px 10px rgba(15, 23, 42, 0.04);
        }}
        .forensic-critical {{ border-left-color: #DC2626 !important; background: #FFF5F5 !important; }}
        .forensic-high {{ border-left-color: #EA580C !important; background: #FFF7ED !important; }}
        .forensic-medium {{ border-left-color: #D97706 !important; background: #FFFBEB !important; }}
        .forensic-audit-bar {{
            background: {light_hex};
            border: 1px solid {border_hex};
            border-radius: 10px;
            padding: 10px 14px;
            margin-bottom: 10px;
            font-size: 0.88rem;
            color: #0F172A;
        }}
        .forensic-fp-box {{
            background: #F8FAFC;
            border: 1px dashed #94A3B8;
            border-radius: 10px;
            padding: 10px 14px;
            margin-top: 10px;
            font-size: 0.86rem;
            color: #334155;
        }}
        .forensic-takeaway-box {{
            background: linear-gradient(120deg, {soft_hex} 0%, #FFFFFF 100%);
            border: 1px solid {border_hex};
            border-radius: 10px;
            padding: 10px 14px;
            margin-top: 10px;
            font-size: 0.88rem;
            color: #0F172A;
        }}
        .report-preview-sheet {{
            position: relative;
            background: #FFFFFF;
            border: 1.5px solid {border_hex};
            border-radius: 14px;
            padding: 28px 32px;
            box-shadow: 0 8px 24px rgba(15, 23, 42, 0.06);
            overflow: hidden;
        }}
        .report-preview-watermark {{
            position: absolute;
            top: 50%;
            left: 50%;
            transform: translate(-50%, -50%);
            width: 310px;
            opacity: 0.075;
            pointer-events: none;
            z-index: 0;
        }}

        /* Màn hình chờ xử lý file: khung tròn logo + dòng xanh quét kiểu CH Play */
        .laroha-file-loader-wrap {{
            display: flex;
            flex-direction: column;
            align-items: center;
            justify-content: center;
            padding: 26px 18px;
            margin: 10px 0 14px 0;
            border-radius: 16px;
            background: rgba(255, 255, 255, 0.92);
            border: 1px solid rgba(14, 165, 233, 0.35);
            box-shadow: 0 10px 28px rgba(2, 132, 199, 0.14);
        }}
        .laroha-circle-stage {{
            position: relative;
            width: 112px;
            height: 112px;
            border-radius: 50%;
            overflow: hidden;
            background: radial-gradient(circle, #FFFFFF 55%, #E0F2FE 100%);
            border: 3px solid #0284C7;
            box-shadow: 0 0 0 5px rgba(14, 165, 233, 0.18), 0 8px 20px rgba(2, 132, 199, 0.25);
            display: flex;
            align-items: center;
            justify-content: center;
        }}
        .laroha-circle-stage img {{
            width: 72px;
            height: 80px;
            object-fit: contain;
            z-index: 1;
        }}
        .laroha-circle-stage::after {{
            content: "";
            position: absolute;
            top: -30%;
            left: -130%;
            width: 65%;
            height: 160%;
            background: linear-gradient(
                90deg,
                rgba(56, 189, 248, 0) 0%,
                rgba(14, 165, 233, 0.45) 45%,
                rgba(125, 211, 252, 0.92) 50%,
                rgba(14, 165, 233, 0.45) 55%,
                rgba(56, 189, 248, 0) 100%
            );
            transform: rotate(22deg);
            animation: larohaBlueSweep 1.25s ease-in-out infinite;
            z-index: 2;
            pointer-events: none;
        }}
        @keyframes larohaBlueSweep {{
            0%   {{ left: -130%; }}
            100% {{ left: 165%; }}
        }}
        .laroha-loader-title {{
            margin-top: 12px;
            font-size: 0.96rem;
            font-weight: 800;
            color: #0369A1;
        }}
        .laroha-loader-sub {{
            font-size: 0.80rem;
            color: #475569;
            margin-top: 2px;
        }}
        </style>
        """,
        unsafe_allow_html=True
    )


inject_global_css(PALETTE)


def _sanitize_sql_name(raw_name: str, fallback: str) -> str:
    s = re.sub(r"[^0-9A-Za-z_]", "_", str(raw_name or "").strip())
    s = re.sub(r"_+", "_", s).strip("_")
    if not s or s[0].isdigit():
        s = f"{fallback}_{s}" if s else fallback
    return s[:48]


def _normalize_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    out.dropna(how="all", inplace=True)
    out.dropna(axis=1, how="all", inplace=True)
    new_cols = []
    seen = {}
    for idx, c in enumerate(out.columns):
        cname = str(c).strip()
        if not cname or cname.lower().startswith("unnamed:"):
            cname = f"cot_{idx + 1}"
        if cname in seen:
            seen[cname] += 1
            cname = f"{cname}_{seen[cname]}"
        else:
            seen[cname] = 1
        new_cols.append(cname)
    out.columns = new_cols

    for col in out.columns:
        if out[col].dtype == object:
            s_non_null = out[col].dropna().astype(str).str.strip()
            if len(s_non_null) > 0:
                cleaned_num = (
                    s_non_null
                    .str.replace(r"[₫$€£¥,\s]", "", regex=True)
                    .str.replace(r"%$", "", regex=True)
                )
                conv_num = pd.to_numeric(cleaned_num, errors="coerce")
                if conv_num.notna().mean() >= 0.85:
                    full_cleaned = (
                        out[col].astype(str).str.strip()
                        .str.replace(r"[₫$€£¥,\s]", "", regex=True)
                        .str.replace(r"%$", "", regex=True)
                    )
                    out[col] = pd.to_numeric(full_cleaned, errors="coerce")
    return out.reset_index(drop=True)


@st.cache_data(show_spinner=False)
def parse_uploaded_file(raw_bytes: bytes, filename: str) -> dict:
    ext = os.path.splitext(str(filename).lower())[1]
    tables = {}
    if ext == ".csv":
        df_csv = None
        for enc in ["utf-8-sig", "utf-8", "cp1258", "latin1"]:
            try:
                df_csv = pd.read_csv(io.BytesIO(raw_bytes), encoding=enc)
                break
            except Exception:
                continue
        if df_csv is None:
            df_csv = pd.read_csv(io.BytesIO(raw_bytes), encoding_errors="replace")
        norm_df = _normalize_dataframe(df_csv)
        if not norm_df.empty:
            tname = _sanitize_sql_name(os.path.splitext(filename)[0], "bang_du_lieu")
            tables[tname] = norm_df
    else:
        excel_file = pd.ExcelFile(io.BytesIO(raw_bytes))
        for idx, sheet in enumerate(excel_file.sheet_names):
            raw_sh = excel_file.parse(sheet)
            norm_sh = _normalize_dataframe(raw_sh)
            if not norm_sh.empty:
                tname = _sanitize_sql_name(sheet, f"sheet_{idx + 1}")
                if tname in tables:
                    tname = f"{tname}_{idx + 1}"
                tables[tname] = norm_sh
    return tables


@st.cache_data(show_spinner=False)
def load_default_sqlite_tables() -> dict:
    for cand in ["data.db", "database.db", "sample.db", "app.db"]:
        if os.path.exists(cand):
            try:
                conn = sqlite3.connect(cand)
                tbl_names = [
                    r[0] for r in conn.execute(
                        "SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%'"
                    ).fetchall()
                ]
                out = {}
                for t in tbl_names:
                    df_t = pd.read_sql_query(f'SELECT * FROM "{t}" LIMIT 5000', conn)
                    norm_t = _normalize_dataframe(df_t)
                    if not norm_t.empty:
                        out[_sanitize_sql_name(t, "bang_db")] = norm_t
                conn.close()
                if out:
                    return out
            except Exception:
                pass
    return {}


def _is_id_like(col_name: str) -> bool:
    low = str(col_name).lower().strip()
    return bool(re.search(r"(^|_)(id|code|ma|mã|sku|stt|key|index|no|num)(_|$)", low)) or low in {
        "id", "code", "stt", "index", "ma", "mã"
    }


def classify_table_columns(df: pd.DataFrame) -> dict:
    metrics, categories, dates, ids = [], [], [], []
    for col in df.columns:
        s = df[col]
        low = str(col).lower()
        if pd.api.types.is_datetime64_any_dtype(s) or any(
            k in low for k in ["date", "time", "ngày", "ngay", "tháng", "month", "năm", "year", "quý", "quarter"]
        ):
            dates.append(col)
        elif _is_id_like(col):
            ids.append(col)
        elif pd.api.types.is_numeric_dtype(s):
            metrics.append(col)
        else:
            categories.append(col)
    return {"metrics": metrics, "categories": categories, "dates": dates, "ids": ids}


def suggest_pivot_configurations(df: pd.DataFrame) -> list:
    cls = classify_table_columns(df)
    cats = cls["categories"]
    dates = cls["dates"]
    mets = [m for m in cls["metrics"] if not _is_id_like(m)] or cls["metrics"]
    suggestions = []

    if cats and mets:
        suggestions.append({
            "label": f"✨ Gợi ý 1: Tổng {mets[0]} theo {cats[0]}",
            "rows": [cats[0]],
            "cols": [cats[1]] if len(cats) > 1 and df[cats[1]].nunique() <= 8 else [],
            "val": mets[0],
            "agg": "Tổng (Sum)"
        })
    if dates and mets:
        suggestions.append({
            "label": f"📈 Gợi ý 2: Xu hướng {mets[0]} theo {dates[0]}",
            "rows": [dates[0]],
            "cols": [cats[0]] if cats and df[cats[0]].nunique() <= 6 else [],
            "val": mets[0],
            "agg": "Tổng (Sum)"
        })
    if len(cats) >= 2 and mets:
        suggestions.append({
            "label": f"🧩 Gợi ý 3: Ma trận {cats[0]} × {cats[1]} ({mets[0]})",
            "rows": [cats[0]],
            "cols": [cats[1]] if df[cats[1]].nunique() <= 10 else [],
            "val": mets[0],
            "agg": "Tổng (Sum)"
        })
    return suggestions[:3]


def build_chart_spec_from_df(df: pd.DataFrame, title: str, section: str = "Pivot Chart"):
    if df is None or df.empty or len(df.columns) < 2:
        return None
    work = df[df.iloc[:, 0].astype(str).str.strip().str.lower() != "tổng cộng"].copy()
    if work.empty:
        work = df.copy()
    x_col = work.columns[0]
    num_cols = [c for c in work.columns[1:] if pd.api.types.is_numeric_dtype(work[c])]
    if not num_cols:
        for c in work.columns[1:]:
            conv = pd.to_numeric(work[c], errors="coerce")
            if conv.notna().sum() > 0:
                work[c] = conv
                num_cols.append(c)
    if not num_cols:
        return None
    y_col = num_cols[0]
    plot_df = work[[x_col, y_col]].dropna().head(15)
    if plot_df.empty:
        return None
    return {
        "title": title,
        "section": section,
        "chart_type": "Bar",
        "x_col": str(x_col),
        "y_col": str(y_col),
        "color_col": None,
        "records": plot_df.to_dict(orient="records")
    }


DOMAIN_PROFILES = [
    {
        "industry": "Thương mại Điện tử & Bán lẻ Đa kênh (E-Commerce & Retail)",
        "keywords": ["order", "cart", "sku", "product", "item", "gmv", "checkout", "voucher", "coupon", "shipping", "ship", "đơn", "giỏ", "sản phẩm", "khuyến mãi", "vận chuyển"],
        "system_single": "Hệ thống POS & Quản lý Bán hàng nội bộ",
        "system_multi": "Nền tảng Thương mại Điện tử / Marketplace đa gian hàng",
        "event_desc": "một đơn hàng, giỏ hàng hoặc dòng chi tiết sản phẩm trong giao dịch mua bán"
    },
    {
        "industry": "Tài chính, Ngân hàng & Bảo hiểm (BFSI / FinTech)",
        "keywords": ["loan", "credit", "debit", "balance", "interest", "apr", "default", "fraud", "claim", "policy", "account", "txn", "vay", "tín dụng", "số dư", "lãi suất", "rủi ro"],
        "system_single": "Core Banking / Hệ thống Quản trị Tín dụng nội bộ",
        "system_multi": "Nền tảng Tài chính số / Hệ thống Đối soát đa đối tác",
        "event_desc": "một giao dịch tài chính, khoản vay, hợp đồng bảo hiểm hoặc sự kiện kiểm soát rủi ro"
    },
    {
        "industry": "Logistics, Chuỗi cung ứng & Kho vận (Logistics & Supply Chain)",
        "keywords": ["shipment", "tracking", "warehouse", "inventory", "stock", "carrier", "delivery", "eta", "lead_time", "route", "kho", "tồn kho", "giao hàng", "vận đơn", "chuyến"],
        "system_single": "Hệ thống Quản lý Kho & Điều phối Vận tải (WMS/TMS)",
        "system_multi": "Nền tảng Điều phối Logistics đa kho / đa đơn vị vận chuyển",
        "event_desc": "một chuyến hàng, vận đơn giao nhận hoặc biến động tồn kho tại điểm/kho"
    },
    {
        "industry": "SaaS, Sản phẩm Số & Tăng trưởng Người dùng (SaaS & Product Analytics)",
        "keywords": ["user", "session", "churn", "subscription", "mrr", "arr", "dau", "mau", "retention", "signup", "funnel", "event", "người dùng", "phiên", "gia hạn"],
        "system_single": "Product Analytics & Hệ thống Quản trị Thuê bao (CRM/Billing)",
        "system_multi": "Nền tảng SaaS Multi-tenant phục vụ nhiều tổ chức/khách hàng",
        "event_desc": "một phiên tương tác, sự kiện hành vi người dùng hoặc chu kỳ thuê bao dịch vụ"
    },
    {
        "industry": "Y tế, Chăm sóc Sức khỏe & Bệnh viện (Healthcare & Hospital)",
        "keywords": ["patient", "hospital", "clinic", "doctor", "diagnosis", "treatment", "ward", "admission", "bệnh nhân", "khám", "điều trị", "viện phí", "khoa"],
        "system_single": "Hệ thống Thông tin Bệnh viện / Phòng khám (HIS/EMR)",
        "system_multi": "Hệ thống Liên thông Chuỗi Cơ sở Y tế / Phòng khám",
        "event_desc": "một lượt khám, hồ sơ điều trị hoặc ghi nhận lâm sàng của người bệnh"
    },
    {
        "industry": "Du lịch, Khách sạn & Ẩm thực (Hospitality & F&B)",
        "keywords": ["booking", "hotel", "room", "guest", "check_in", "check_out", "table", "menu", "occupancy", "adr", "revpar", "đặt phòng", "khách", "bàn", "thực đơn"],
        "system_single": "Hệ thống Quản lý Khách sạn / Nhà hàng (PMS/POS)",
        "system_multi": "Nền tảng Đặt chỗ / Chuỗi Cơ sở Lưu trú & F&B",
        "event_desc": "một lượt đặt phòng/đặt bàn, lưu trú hoặc hóa đơn phục vụ khách"
    }
]


def run_data_detective_python(tables: dict, dataset_label: str) -> dict:
    total_rows = sum(len(df) for df in tables.values())
    total_cols = sum(len(df.columns) for df in tables.values())
    missing_total = sum(int(df.isna().sum().sum()) for df in tables.values())

    all_cols_with_table = []
    core_entities = []
    outcome_signals = []
    time_vars = []
    price_value_vars = []
    channel_segment_vars = []
    branch_provider_vars = []

    for tname, df in tables.items():
        cls = classify_table_columns(df)
        for col in df.columns:
            low = str(col).lower()
            nunique = int(df[col].nunique(dropna=True))
            all_cols_with_table.append((tname, col, nunique))

            if col in cls["ids"] or any(k in low for k in ["customer_id", "user_id", "order_id", "client_id", "member_id", "account_id", "ma_kh", "ma_don"]):
                if nunique >= 2:
                    core_entities.append((tname, col, nunique))

            if any(k in low for k in ["status", "state", "churn", "cancel", "refund", "return", "fraud", "default", "outcome", "result", "trạng thái", "hủy", "hoàn", "lỗi"]):
                if 2 <= nunique <= 50:
                    outcome_signals.append((tname, col, df[col]))

            if col in cls["dates"] or any(k in low for k in ["date", "time", "created", "updated", "timestamp", "duration", "delay", "lead_time", "ngày", "giờ", "thời gian"]):
                time_vars.append((tname, col))

            if col in cls["metrics"] and any(k in low for k in ["price", "amount", "revenue", "sales", "total", "cost", "fee", "discount", "profit", "gmv", "mrr", "giá", "doanh thu", "tiền", "chi phí", "lợi nhuận"]):
                price_value_vars.append((tname, col))

            if any(k in low for k in ["channel", "source", "segment", "tier", "region", "city", "country", "category", "type", "kênh", "nhóm", "khu vực", "loại"]):
                if 2 <= nunique <= 100:
                    channel_segment_vars.append((tname, col, nunique))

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
        for _, col, _ in all_cols_with_table:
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
        st.markdown("### 🕵️ Hồ sơ Giải mã Nghiệp vụ (Data Detective — Python Thuần 0 API)")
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
                c_issues.append({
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
                })

            if min_v < 0:
                c_issues.append({
                    "chart_title": title,
                    "severity": "Critical",
                    "pattern": "Sharp Spike / Sudden Drop",
                    "title": f"Phát hiện giá trị âm bất thường tại '{min_lbl}' ({min_v:,.2f})",
                    "exact_evidence": f"Nhóm/mốc '{min_lbl}' ghi nhận `{y_col}` = **{min_v:,.2f}** (âm sâu dưới ngưỡng 0; trung bình biểu đồ: {mean_v:,.2f}).",
                    "why_issue": "Gây thất thoát trực tiếp (lỗ ròng, hoàn hủy vượt doanh thu) hoặc phản ánh lỗi nhập liệu/hạch toán.",
                    "hypothesis": "Có thể do chiết khấu vượt biên lợi nhuận, tỷ lệ hoàn trả hàng tăng đột biến hoặc bản ghi điều chỉnh âm.",
                    "verification_step": f"Truy xuất toàn bộ bản ghi gốc thuộc nhóm '{min_lbl}' có `{y_col}` nhỏ hơn 0 để kiểm toán từng dòng."
                })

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
                c_issues.append({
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
                })

        if total_v > 0 and max_v > 0 and n_pts >= 3:
            top1_share = (max_v / total_v) * 100.0
            if top1_share >= 48.0:
                c_issues.append({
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
                })

        if is_time_axis and n_pts >= 4:
            eff_vals = vals[:-1] if trailing_incomplete else vals
            eff_labels = labels[:-1] if trailing_incomplete else labels
            if len(eff_vals) >= 3:
                consecutive_drops = sum(1 for k in range(1, len(eff_vals)) if eff_vals[k] < eff_vals[k - 1])
                if consecutive_drops >= max(2, len(eff_vals) - 2) and eff_vals[-1] < eff_vals[0] * 0.85:
                    erosion_pct = ((eff_vals[0] - eff_vals[-1]) / abs(eff_vals[0])) * 100.0 if eff_vals[0] != 0 else 0
                    c_issues.append({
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
                    })

        if n_pts >= 4 and mean_v != 0:
            cv = std_v / abs(mean_v)
            if cv >= 0.65 and not c_issues:
                c_issues.append({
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
                })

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


CUSTOMER_INSIGHTS_INSTRUCTIONS = """
Bạn là Senior Visual Customer Insights Specialist. Tự phát hiện ranh giới các vùng bất thường trên biểu đồ nguyên bản và suy luận ra Issue cùng Customer Insight chuyên sâu về hành vi, ma sát, kỳ vọng và tác động giữ chân khách hàng.
"""


def build_python_customer_insights_fallback(selected_charts: list, forensic_res: dict) -> str:
    issues = forensic_res.get("all_issues") or []
    lines = [
        "### 1. Tổng quan Quét Đồ thị & Cảnh báo Hiển thị",
        f"- Hệ thống đã quét độc lập **{len(selected_charts)} biểu đồ** được chọn và cô lập được **{len(issues)} vùng bất thường** có tín hiệu tác động trực tiếp đến hành vi khách hàng.",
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
                f"  - *Hành vi & điểm ma sát:* Khách hàng gặp rào cản hoặc thay đổi quyết định đột ngột tại phân khúc/mốc thời gian này ({iss['hypothesis']}).",
                "  - *Lệch kỳ vọng & nhu cầu ẩn:* Khách hàng kỳ vọng sự đồng nhất về giá trị, tốc độ phản hồi và ưu đãi xuyên suốt hành trình.",
                "  - *Tác động đến trải nghiệm / giữ chân:* Nếu không tháo gỡ ma sát tại vùng này, tỷ lệ rời bỏ (churn) sẽ tăng cao.",
                f"- **Cách kiểm chứng giả thuyết:** {iss['verification_step']}",
                ""
            ])
    return "\n".join(lines)


STRATEGY_AND_COO_INSTRUCTIONS = """
Bạn là Giám đốc Chiến lược (CSO) & Giám đốc Vận hành (COO) của La Roja Company. Đề xuất chiến lược bám sát 100% từng Customer Insight và thẩm định khả thi vận hành dưới góc nhìn COO.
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
                "- **Giải pháp Chiến lược:** Triển khai quick-win 0–30 ngày tháo gỡ ma sát và chuẩn hóa phân tầng khách hàng 1–6 tháng.",
                f"- **KPI nghiệm thu:** Giảm tối thiểu 15–25% tỷ lệ đứt gãy; kiểm chứng qua: *{verify_txt}*",
                ""
            ])
    else:
        lines.append("- Tối ưu trải nghiệm và giữ chân khách hàng theo dữ liệu hành vi thực tế.")
    return "\n".join(lines)


SENIOR_ANALYST_INSTRUCTIONS = """
Bạn là Senior Data Analyst & BI Consultant của La Roja Company. Trả lời chính xác, bám sát số liệu, 100% tiếng Việt có dấu.
"""


def build_cross_chat_memory_context(chats: dict, current_cid: str, max_prev_chats: int = 2) -> tuple:
    other_chats = [
        (cid, cdata) for cid, cdata in chats.items()
        if cid != current_cid and (cdata.get("messages") or [])
    ]
    recent_two = other_chats[-max_prev_chats:]
    if not recent_two:
        return "", []
    blocks, titles = [], []
    for idx_m, (_, cdata) in enumerate(recent_two, 1):
        c_title = cdata.get("title", f"Đoạn chat #{idx_m}")
        titles.append(c_title)
        lines = [f"[Đoạn chat trước #{idx_m}: {c_title}]"]
        for m in (cdata.get("messages") or [])[-4:]:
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
        return f"⚠️ {stage}: API Key tạm hết hạn mức (429 Quota)."
    if "503" in msg or "overloaded" in msg.lower():
        return f"⚠️ {stage}: Máy chủ Gemini AI đang quá tải (503)."
    return f"⚠️ {stage}: {msg[:220]}"


def ask_llm(prompt: str):
    if not HAS_GENAI:
        raise RuntimeError("Thiếu thư viện google-generativeai")
    keys = _get_ordered_keys()
    if not keys:
        raise RuntimeError("Chưa cấu hình API Key.")
    last_err = None
    for label, api_key in keys:
        genai.configure(api_key=api_key)
        for m_name in ["gemini-2.5-flash", "gemini-2.0-flash"]:
            try:
                model = genai.GenerativeModel(m_name)
                resp = model.generate_content(prompt)
                txt = getattr(resp, "text", "") or ""
                if txt.strip():
                    return txt.strip(), f"{label} ({m_name})"
            except Exception as e:
                last_err = e
    raise last_err or RuntimeError("Không thể nhận phản hồi từ Gemini AI.")


def ask_vision(question: str, img_b64: str, current_history: list, cross_chat_ctx: str):
    if not HAS_GENAI:
        raise RuntimeError("Thiếu thư viện google-generativeai")
    keys = _get_ordered_keys()
    if not keys:
        raise RuntimeError("Chưa cấu hình API Key.")
    img_bytes = base64.b64decode(img_b64)
    prompt = f"{SENIOR_ANALYST_INSTRUCTIONS}\nNGỮ CẢNH:\n{cross_chat_ctx}\nCÂU HỎI: {question}"
    for label, api_key in keys:
        genai.configure(api_key=api_key)
        for m_name in ["gemini-2.5-flash", "gemini-2.0-flash"]:
            try:
                model = genai.GenerativeModel(m_name)
                resp = model.generate_content([prompt, {"mime_type": "image/png", "data": img_bytes}])
                txt = getattr(resp, "text", "") or ""
                if txt.strip():
                    return txt.strip(), f"{label} ({m_name})"
            except Exception:
                continue
    raise RuntimeError("Không thể phân tích hình ảnh biểu đồ.")


def build_schema_description(tables: dict) -> str:
    lines = []
    for tname, df in tables.items():
        cols_desc = ", ".join(f'"{c}" ({df[c].dtype})' for c in df.columns)
        lines.append(f'- Table "{tname}" ({len(df)} rows): Columns = [{cols_desc}]')
    return "\n".join(lines)


def execute_query(sql: str, tables: dict):
    sql_clean = sql.strip().rstrip(";")
    if not re.match(r"^(SELECT|WITH)\b", sql_clean, flags=re.I):
        return pd.DataFrame(), {"status": "BLOCKED", "messages": ["Chỉ cho phép SELECT/WITH."]}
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


def ask_agent_with_memory(question: str, current_history: list, cross_chat_ctx: str, tables: dict):
    schema_text = build_schema_description(tables)
    fence = "`" * 3
    prompt_sql = f"""
USER QUESTION: {question}
MEMORY FROM LAST 2 CHATS: {cross_chat_ctx or "(None)"}
AVAILABLE TABLES:
{schema_text}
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
    usable = []
    for item in plan:
        df_q, chk = execute_query(item["sql"], tables)
        if chk["status"] == "SAFE" and not df_q.empty:
            usable.append({**item, "records": df_q.to_dict(orient="records"), "columns": df_q.columns.tolist()})

    try:
        final_ans, _ = ask_llm(f"{SENIOR_ANALYST_INSTRUCTIONS}\nCâu hỏi: {question}\nDữ liệu: {usable[:2]}")
    except Exception:
        final_ans = f"Đã trích xuất {len(usable)} bảng dữ liệu."
    return {"answer": final_ans, "primary_analyses": usable, "error": False, "is_vision": False, "used_key": used_key}


def render_chart_spec_to_png_bytes(c_spec: dict) -> bytes:
    if not HAS_PIL or not c_spec:
        return b""
    records = c_spec.get("records") or []
    x_col = str(c_spec.get("x_col", ""))
    y_col = str(c_spec.get("y_col", ""))
    if not records or x_col not in records[0] or y_col not in records[0]:
        return b""
    df = pd.DataFrame(records)
    df[y_col] = pd.to_numeric(df[y_col], errors="coerce")
    df = df.dropna(subset=[y_col]).head(12)
    if df.empty:
        return b""
    W, H = 800, 380
    img = Image.new("RGB", (W, H), (255, 255, 255))
    draw = ImageDraw.Draw(img)
    f_t = _load_pil_font(18, bold=True)
    f_l = _load_pil_font(12, bold=False)
    draw.text((24, 16), str(c_spec.get("title", "Biểu đồ"))[:70], fill=PALETTE["dark_rgb"], font=f_t)
    vals = df[y_col].astype(float).tolist()
    lbls = df[x_col].astype(str).tolist()
    max_v = max(abs(v) for v in vals) or 1.0
    step_x = (W - 90) / max(1, len(vals))
    for i, (l_txt, v_val) in enumerate(zip(lbls, vals)):
        bh = int(abs(v_val) / max_v * 220)
        x0 = int(60 + i * step_x + 6)
        x1 = int(60 + (i + 1) * step_x - 6)
        y1 = 310
        y0 = y1 - bh
        draw.rectangle([x0, y0, x1, y1], fill=PALETTE["primary_rgb"])
        draw.text((x0, y1 + 8), l_txt[:10], fill=(51, 65, 85), font=f_l)
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def export_report_to_docx(report_title: str, reporter_name: str, dataset_label: str, sections: list, include_logo: bool = True, include_watermark: bool = True) -> bytes:
    if not HAS_DOCX:
        return b""
    doc = docx.Document()
    p_t = doc.add_paragraph()
    p_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_t = p_t.add_run(report_title.upper())
    r_t.bold = True
    r_t.font.size = Pt(15)
    doc.add_paragraph(f"Người lập báo cáo: {reporter_name} | Nguồn: {dataset_label}")
    for sec in sections:
        if sec.get("heading"):
            h = doc.add_paragraph()
            rh = h.add_run(sec["heading"])
            rh.bold = True
        if sec.get("body"):
            doc.add_paragraph(sec["body"])
        for ch_spec in sec.get("charts") or []:
            png_b = render_chart_spec_to_png_bytes(ch_spec)
            if png_b:
                doc.add_paragraph().add_run().add_picture(io.BytesIO(png_b), width=Inches(5.8))
    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def export_report_to_pdf(report_title: str, reporter_name: str, dataset_label: str, sections: list, include_logo: bool = True, include_watermark: bool = True) -> bytes:
    if not HAS_PIL:
        return b""
    W, H = 1240, 1754
    pg = Image.new("RGB", (W, H), (255, 255, 255))
    draw = ImageDraw.Draw(pg)
    f_h = _load_pil_font(26, bold=True)
    f_b = _load_pil_font(18, bold=False)
    draw.text((90, 90), report_title.upper()[:65], fill=PALETTE["dark_rgb"], font=f_h)
    draw.text((90, 135), f"Người lập: {reporter_name} | Nguồn: {dataset_label}", fill=(71, 85, 105), font=f_b)
    y = 190
    for sec in sections:
        if sec.get("heading") and y < H - 120:
            draw.text((90, y), sec["heading"][:80], fill=PALETTE["primary_rgb"], font=f_b)
            y += 32
        for line in str(sec.get("body", "")).splitlines():
            if line.strip() and y < H - 80:
                draw.text((90, y), line.strip()[:105], fill=(30, 41, 59), font=f_b)
                y += 26
    out = io.BytesIO()
    pg.save(out, format="PDF", resolution=150.0)
    return out.getvalue()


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


def _fmt_kpi_num(val) -> str:
    try:
        v = float(val)
        if abs(v) >= 1_000_000_000:
            return f"{v / 1_000_000_000:,.2f}B"
        if abs(v) >= 1_000_000:
            return f"{v / 1_000_000:,.2f}M"
        return f"{int(v):,}" if v.is_integer() else f"{v:,.2f}"
    except Exception:
        return str(val)


def compute_powerbi_kpi_cards(df: pd.DataFrame) -> list:
    if df is None or df.empty:
        return []
    num_cols = [c for c in df.select_dtypes(include="number").columns if not _is_id_like(c)]
    if not num_cols:
        num_cols = df.select_dtypes(include="number").columns.tolist()
    cards = [{"title": "📦 Tổng số dòng", "value": f"{len(df):,}", "sub": f"{len(df.columns)} cột"}]
    if num_cols:
        s_valid = pd.to_numeric(df[num_cols[0]], errors="coerce").dropna()
        cards.append({"title": f"💰 Tổng {num_cols[0]}", "value": _fmt_kpi_num(s_valid.sum()), "sub": "Tổng cộng"})
        cards.append({"title": f"📊 Trung bình {num_cols[0]}", "value": _fmt_kpi_num(s_valid.mean()), "sub": "Trung bình"})
        cards.append({"title": f"🚀 Cao nhất ({num_cols[0]})", "value": _fmt_kpi_num(s_valid.max()), "sub": "Max"})
    return cards


def render_powerbi_kpi_cards(cards: list):
    if not cards:
        return
    cols = st.columns(len(cards))
    for col_box, card in zip(cols, cards):
        with col_box:
            st.markdown(
                f"""
                <div class="pbi-kpi-card">
                    <div class="pbi-kpi-title">{html.escape(str(card.get('title', '')))}</div>
                    <div class="pbi-kpi-value">{html.escape(str(card.get('value', '')))}</div>
                    <div class="pbi-kpi-sub">{html.escape(str(card.get('sub', '')))}</div>
                </div>
                """,
                unsafe_allow_html=True
            )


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
    with st.popover("📂", help="Tải lên file dữ liệu Excel / CSV", use_container_width=True):
        uploaded_dataset = st.file_uploader(
            "Chọn file Excel (.xlsx, .xls) hoặc CSV:",
            type=["xlsx", "xls", "csv"],
            key="top_icon_dataset_uploader"
        )

with col_icon_json:
    st.markdown("<div style='height: 12px;'></div>", unsafe_allow_html=True)
    with st.popover("💾", help="Sao lưu & Khôi phục lịch sử Chat JSON", use_container_width=True):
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
                loaded_data = json.loads(uploaded_backup.getvalue().decode("utf-8"))
                if isinstance(loaded_data, dict) and loaded_data:
                    st.session_state.chats = loaded_data
                    st.session_state.current_chat_id = list(loaded_data.keys())[-1]
                    st.rerun()
            except Exception as e:
                st.error(f"File JSON không hợp lệ: {e}")


# ==============================================================================
# ---------- NẠP DỮ LIỆU VỚI HIỆU ỨNG CHỜ KHUNG TRÒN LOGO + DÒNG XANH ---------
# ==============================================================================
if uploaded_dataset is not None:
    raw_file_bytes = uploaded_dataset.getvalue()
    dataset_sig = hashlib.sha256(raw_file_bytes).hexdigest()[:16]
    dataset_label = uploaded_dataset.name

    loader_slot = st.empty()
    is_new_upload = (st.session_state.get("last_loaded_sig") != dataset_sig)
    if is_new_upload:
        safe_fname = html.escape(dataset_label)
        loader_slot.markdown(
            f"""
            <div class="laroha-file-loader-wrap">
                <div class="laroha-circle-stage">
                    <img src="{SPAIN_LOGO_URI}" alt="La Roha Processing"/>
                </div>
                <div class="laroha-loader-title">Agent đang xử lý file: {safe_fname}</div>
                <div class="laroha-loader-sub">Đang phân tích cấu trúc bảng & chuẩn bị dữ liệu...</div>
            </div>
            """,
            unsafe_allow_html=True
        )
        try:
            active_tables = parse_uploaded_file(raw_file_bytes, dataset_label)
            st.session_state["last_loaded_sig"] = dataset_sig
        finally:
            loader_slot.empty()
    else:
        active_tables = parse_uploaded_file(raw_file_bytes, dataset_label)

    st.caption(f"📊 Nguồn dữ liệu đang mở: **{dataset_label}** ({len(active_tables)} bảng)")
else:
    active_tables = load_default_sqlite_tables()
    dataset_label = "Database mặc định"
    dataset_sig = "default_sqlite_db"
    if active_tables:
        st.caption(f"🗄️ Nguồn dữ liệu mặc định ({len(active_tables)} bảng)")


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
    if st.button("➕ Chat mới", type="primary", use_container_width=True):
        create_chat()
        st.rerun()

    for cid, chat in reversed(list(st.session_state.chats.items())):
        c_open, c_del = st.columns([0.82, 0.18])
        with c_open:
            prefix = "🔴 " if cid == st.session_state.current_chat_id else "💬 "
            if st.button(f"{prefix}{chat['title']}", key=f"open_{cid}", use_container_width=True):
                st.session_state.current_chat_id = cid
                st.rerun()
        with c_del:
            if st.button("🗑️", key=f"del_{cid}", use_container_width=True):
                delete_chat(cid)
                st.rerun()

current_chat = st.session_state.chats[st.session_state.current_chat_id]
history = current_chat["messages"]

if not active_tables:
    st.info("⬆️ Hãy bấm biểu tượng **📂** góc trên phải để tải file Excel hoặc CSV.")
    st.stop()

charts_store_key = f"saved_charts_{dataset_sig}"
pivots_store_key = f"saved_pivots_{dataset_sig}"
if charts_store_key not in st.session_state:
    st.session_state[charts_store_key] = {}
if pivots_store_key not in st.session_state:
    st.session_state[pivots_store_key] = {}

detective_report = run_data_detective_python(active_tables, dataset_label)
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

with tab1:
    st.markdown('<div class="section-banner">📋 ĐỌC DỮ LIỆU & SUY LUẬN NGHIỆP VỤ (DATA DETECTIVE)</div>', unsafe_allow_html=True)
    render_powerbi_kpi_cards([
        {"title": "📁 Nguồn dữ liệu", "value": dataset_label, "sub": f"{len(active_tables)} bảng"},
        {"title": "📏 Tổng số dòng", "value": f"{detective_report['total_rows']:,}", "sub": "Bản ghi"},
        {"title": "📐 Tổng số cột", "value": f"{detective_report['total_cols']}", "sub": f"{detective_report['missing_total']:,} ô trống"},
        {"title": "🕵️ Ngành suy luận", "value": detective_report["industry"].split("(")[0].strip()[:22], "sub": detective_report["confidence"]}
    ])
    render_data_detective_ui(detective_report, dataset_label)
    for tname, df_t in active_tables.items():
        with st.expander(f"Bảng `{tname}` ({len(df_t):,} dòng × {len(df_t.columns)} cột)"):
            st.dataframe(df_t.head(25), use_container_width=True, hide_index=True)

with tab2:
    st.markdown('<div class="section-banner">📊 POWER BI VISUALS</div>', unsafe_allow_html=True)
    raw_sources = {k: v for k, v in active_tables.items() if not v.empty}
    pbi_tbl = st.selectbox("Chọn bảng:", list(raw_sources.keys()), key=f"pbi_tbl_{dataset_sig}")
    df_pbi = raw_sources[pbi_tbl]
    num_cols = df_pbi.select_dtypes(include="number").columns.tolist()
    all_cols = df_pbi.columns.tolist()
    if num_cols:
        x_c = st.selectbox("Trục X:", all_cols, key=f"pbi_x_{dataset_sig}")
        y_c = st.selectbox("Trục Y:", num_cols, key=f"pbi_y_{dataset_sig}")
        agg_df = df_pbi.groupby(x_c, as_index=False, dropna=False)[y_c].sum().head(15)
        fig = px.bar(agg_df, x=x_c, y=y_c, title=f"{y_c} theo {x_c}", color_discrete_sequence=[primary_color])
        st.plotly_chart(fig, use_container_width=True)
        uid = f"pbi_{hashlib.md5(f'{pbi_tbl}|{x_c}|{y_c}'.encode()).hexdigest()[:10]}"
        if st.checkbox("📌 Đưa biểu đồ vào báo cáo & quét Issue", value=(uid in st.session_state[charts_store_key]), key=f"chk_{uid}"):
            st.session_state[charts_store_key][uid] = {
                "uid": uid, "title": f"{y_c} theo {x_c}", "section": "Power BI",
                "chart_type": "Bar", "x_col": x_c, "y_col": y_c, "records": agg_df.to_dict(orient="records")
            }
        else:
            st.session_state[charts_store_key].pop(uid, None)

with tab3:
    st.markdown('<div class="section-banner">🧮 INTERACTIVE PIVOT TABLE</div>', unsafe_allow_html=True)
    pv_tbl = st.selectbox("Chọn bảng Pivot:", list(active_tables.keys()), key=f"pv_tbl_{dataset_sig}")
    df_pv = active_tables[pv_tbl]
    cls_pv = classify_table_columns(df_pv)
    r_cols = st.multiselect("Hàng (Rows):", df_pv.columns.tolist(), default=cls_pv["categories"][:1] or df_pv.columns.tolist()[:1], key=f"pv_r_{dataset_sig}")
    v_col = st.selectbox("Giá trị (Values):", cls_pv["metrics"] or df_pv.columns.tolist(), key=f"pv_v_{dataset_sig}")
    if r_cols and v_col:
        pv_df = pd.pivot_table(df_pv, index=r_cols, values=v_col, aggfunc="sum" if v_col in cls_pv["metrics"] else "count", fill_value=0).reset_index()
        st.dataframe(pv_df, use_container_width=True, hide_index=True)

selected_charts_final = list(st.session_state[charts_store_key].values())
forensic_result = detect_issues_forensic_python(selected_charts_final)

with tab4:
    st.markdown('<div class="section-banner">⚠️ VISUAL DATA FORENSICS & ISSUES (0 API)</div>', unsafe_allow_html=True)
    if not selected_charts_final:
        st.info("Tick chọn biểu đồ ở Tab 2 để quét Issue.")
    else:
        for idx_c, c_spec in enumerate(selected_charts_final):
            f_data = (forensic_result.get("per_chart") or {}).get(idx_c) or {}
            st.markdown(f"#### {c_spec.get('title')}")
            render_forensic_issue_cards_ui(f_data.get("issues") or [])

insights_key = f"ci_{dataset_sig}"
if insights_key not in st.session_state:
    st.session_state[insights_key] = build_python_customer_insights_fallback(selected_charts_final, forensic_result)

with tab5:
    st.markdown('<div class="section-banner">🧠 CUSTOMER INSIGHTS</div>', unsafe_allow_html=True)
    if st.button("✨ Đào sâu Customer Insights (AI)", key=f"btn_ci_{dataset_sig}") and has_any_api_key():
        ans, _ = ask_llm(f"{CUSTOMER_INSIGHTS_INSTRUCTIONS}\nDữ liệu biểu đồ: {selected_charts_final}")
        st.session_state[insights_key] = ans
    st.markdown(st.session_state[insights_key])

strategy_key = f"st_{dataset_sig}"
if strategy_key not in st.session_state:
    st.session_state[strategy_key] = build_insight_anchored_strategy_python(st.session_state[insights_key], forensic_result, detective_report)

with tab6:
    st.markdown('<div class="section-banner">🎯 CHIẾN LƯỢC & THẨM ĐỊNH COO</div>', unsafe_allow_html=True)
    if st.button("🚀 Sinh Chiến lược & COO (AI)", key=f"btn_st_{dataset_sig}") and has_any_api_key():
        ans, _ = ask_llm(f"{STRATEGY_AND_COO_INSTRUCTIONS}\nInsights:\n{st.session_state[insights_key]}")
        st.session_state[strategy_key] = ans
    st.markdown(st.session_state[strategy_key])

with tab7:
    st.markdown('<div class="section-banner">📄 XUẤT BÁO CÁO WORD / PDF</div>', unsafe_allow_html=True)
    r_title = st.text_input("Tiêu đề báo cáo:", value=f"BÁO CÁO PHÂN TÍCH — {dataset_label}", key=f"rt_{dataset_sig}")
    r_author = st.text_input("Người lập:", value="Chuyên viên Phân tích — La Roja Company", key=f"ra_{dataset_sig}")
    secs = [
        {"heading": "I. Nghiệp vụ", "body": format_detective_markdown(detective_report), "charts": []},
        {"heading": "II. Biểu đồ", "body": "", "charts": selected_charts_final},
        {"heading": "III. Customer Insights", "body": st.session_state[insights_key], "charts": []},
        {"heading": "IV. Chiến lược & COO", "body": st.session_state[strategy_key], "charts": []},
    ]
    c_d1, c_d2 = st.columns(2)
    with c_d1:
        if HAS_DOCX:
            st.download_button("📘 Tải Word (.docx)", export_report_to_docx(r_title, r_author, dataset_label, secs), "Bao_Cao_La_Roha.docx", use_container_width=True)
    with c_d2:
        pdf_b = export_report_to_pdf(r_title, r_author, dataset_label, secs)
        if pdf_b:
            st.download_button("📕 Tải PDF (.pdf)", pdf_b, "Bao_Cao_La_Roha.pdf", use_container_width=True)

with tab8:
    st.subheader(f"🤖 Trợ lý AI Chat — {current_chat['title']}")
    with st.expander("🔑 API Key", expanded=(not has_any_api_key())):
        k1 = st.text_input("Google AI Studio API Key:", value=st.session_state["api_key_query"], type="password")
        if st.button("Lưu Key"):
            st.session_state["api_key_query"] = k1.strip()
            st.rerun()
    for m in history:
        with st.chat_message(m["role"]):
            st.markdown(m.get("content", ""))
    q_in = st.chat_input("Nhập câu hỏi phân tích dữ liệu...")
    if q_in and has_any_api_key():
        res = ask_agent_with_memory(q_in, history, cross_chat_ctx_str, active_tables)
        history.append({"role": "user", "content": q_in})
        history.append({"role": "assistant", "content": res["answer"], "result": res})
        st.rerun()
