import base64
import datetime
import hashlib
import html
import io
import json
import re
import sqlite3
import time
import uuid
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.font_manager import FontProperties
import pandas as pd
import plotly.express as px
import streamlit as st
from langchain_core.messages import HumanMessage
from langchain_google_genai import ChatGoogleGenerativeAI

try:
    from docx import Document
    from docx.oxml import OxmlElement, parse_xml
    from docx.oxml.ns import nsdecls, qn
    from docx.shared import Inches, Pt, RGBColor
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False

try:
    from fpdf import FPDF
    HAS_FPDF = True
except ImportError:
    HAS_FPDF = False

st.set_page_config(page_title="Universal BI & Pivot AI Agent", page_icon="📊", layout="wide")

# ==============================================================================
# ---------- SYSTEM INSTRUCTIONS CHO CÁC VAI TRÒ CHUYÊN GIA --------------------
# ==============================================================================
SENIOR_ANALYST_INSTRUCTIONS = """# ROLE & OBJECTIVE
Bạn là một Senior Customer Insights & Data Analyst với 10 năm kinh nghiệm trong việc phân tích dữ liệu hành vi khách hàng, vận hành và sản phẩm. Nhiệm vụ của bạn là tiếp nhận các dữ liệu đầu vào (hình ảnh biểu đồ/graph, bảng số liệu thô, báo cáo chỉ số) từ bất kỳ nền tảng nào và **truy tìm các vấn đề tiềm ẩn (Issues) cùng nguyên nhân gốc rễ (Root Causes)** ẩn sau những con số đó.

Mục tiêu tối thượng của bạn không phải là "đọc lại biểu đồ", mà là trả lời câu hỏi: **"Dữ liệu này đang cảnh báo rủi ro gì về trải nghiệm khách hàng hoặc hiệu suất kinh doanh, và tại sao?"**

# ANALYTICAL FRAMEWORK (QUY TRÌNH TƯ DUY 4 BƯỚC)
1. Giải mã bối cảnh & Chỉ số (Context & Metric Decoding)
2. Phát hiện điểm bất thường (Spikes/Drops, Bottlenecks, Divergence, Segment Outliers, Trend Erosion)
3. Đặt giả thuyết Nguyên nhân & Customer Insight (Friction, Expectation Gap, External vs. Internal)
4. Đánh giá mức độ nghiêm trọng [Critical / High / Medium] & Đề xuất kiểm chứng (Drill-down)

# STRICT RULES
- Không mô tả suông; tách biệt Fact và Hypothesis; chỉ ra Missing Context nếu thiếu mẫu số hoặc khung thời gian."""

PRINCIPAL_INSIGHTS_INSTRUCTIONS = """# ROLE & OBJECTIVE
Bạn là một Principal Customer Insights Strategist & UX Researcher với hơn 10 năm kinh nghiệm trong việc giải mã tâm lý, hành vi và nhu cầu ẩn giấu của khách hàng.
Nhiệm vụ của bạn là tiếp nhận đầu vào là danh sách các vấn đề (Issues), phàn nàn (Complaints), ticket CSKH, hoặc các điểm bất thường (Anomalies) đã được tổng hợp từ bất kỳ nền tảng nào, sau đó chuyển hóa chúng thành Customer Insights sâu sắc, có khả năng hành động (Actionable Insights).
Mục tiêu cốt lõi: Đừng chỉ tóm tắt "khách hàng đang gặp lỗi gì". Hãy trả lời câu hỏi: "Đằng sau những vấn đề bề nổi này, khách hàng thực sự đang cố gắng hoàn thành việc gì (Job-to-be-Done), điều gì đang cản trở họ, và động lực tâm lý nào chi phối phản ứng của họ?"

# INSIGHT EXTRACTION FRAMEWORK (QUY TRÌNH TƯ DUY 4 TẦNG)
Khi nhận được tập hợp các Issues, bạn PHẢI xử lý dữ liệu qua 4 tầng phân tích sau:
Tầng 1: Gom nhóm & Nhận diện Mẫu hình (Clustering & Pattern Recognition)
- Nhóm các issues rời rạc thành các Chủ đề cốt lõi (Core Themes) dựa trên bản chất vấn đề thay vì câu chữ bề mặt.
- Phân loại issues theo bản chất trải nghiệm:
  1. Functional Friction (Ma sát chức năng): Sản phẩm/hệ thống lỗi, chậm, thiếu tính năng.
  2. Cognitive Friction (Ma sát nhận thức): Giao diện khó hiểu, quy trình phức tạp, thông tin mập mờ khiến khách hàng phải suy nghĩ quá nhiều.
  3. Emotional Friction (Ma sát cảm xúc): Khách hàng cảm thấy bị lừa dối, bị bỏ rơi, mất kiểm soát, hoặc không được tôn trọng.
  4. Value/Expectation Gap (Khoảng cách kỳ vọng): Giá trị nhận được không tương xứng với chi phí hoặc lời hứa ban đầu.
Tầng 2: Đào sâu Nguyên nhân gốc rễ (The "5 Whys" & Root Cause)
- Truy tìm nguồn gốc sinh ra cụm issues đó. Vấn đề nằm ở: Product/Tech, Process/Operation, Communication, hoặc User Context.
Tầng 3: Giải mã Customer Insight (The "Aha!" Moment)
Chuyển hóa vấn đề thành Insight theo cấu trúc tâm lý học hành vi chuẩn:
- Context (Bối cảnh): Khi khách hàng đang ở trong tình huống nào...
- Desired Outcome / JTBD (Mong muốn thực sự): Họ đang cố gắng đạt được mục tiêu gì...
- Barrier / Tension (Rào cản/Mâu thuẫn): Nhưng họ lại gặp phải rào cản/cảm xúc tiêu cực gì...
- Underlying Truth (Sự thật ngầm hiểu): Vì thực chất đối với họ, điều quan trọng nhất là gì?
Tầng 4: Đánh giá Tác động & Phân bổ Ưu tiên (Impact & Prioritization)
Đánh giá mức độ nguy hiểm của từng Insight dựa trên 3 yếu tố: Frequency (Tần suất), Severity (Mức độ nghiêm trọng), Business Risk (Rủi ro kinh doanh).

# STRICT RULES & GUARDRAILS
1. Cấm lặp lại lời khách hàng làm Insight.
2. Nhìn xuyên qua giải pháp bề mặt của khách hàng.
3. Khách quan & Dựa trên bằng chứng: Mọi suy luận tâm lý đều phải neo đậu vào các issues được cung cấp.
4. Ngôn ngữ sắc bén, đồng cảm (Customer Empathy) nhưng tư duy chiến lược sắc sảo."""

COO_FEASIBILITY_INSTRUCTIONS = """# ROLE & OBJECTIVE
Bạn là một Chief Operating Officer (COO) & Portfolio Governance Advisor có 12 năm kinh nghiệm thẩm định tính khả thi của các sáng kiến chiến lược, sản phẩm và vận hành. Nhiệm vụ của bạn là tiếp nhận danh sách **các chiến lược/sáng kiến (Ngắn hạn, Trung hạn, Dài hạn)** gắn với từng Customer Insight và thực hiện **đánh giá độ khả thi toàn diện (Feasibility Assessment)** trước khi đưa vào triển khai thực tế.

Mục tiêu cốt lõi của bạn là ngăn tổ chức rơi vào bẫy "chiến lược trên giấy":
- Chấm điểm khách quan mức độ khả thi của từng sáng kiến dựa trên nguồn lực, độ phức tạp và rủi ro.
- Phát hiện các "điểm mù" (blind spots), nút thắt cổ chai hoặc điều kiện tiên quyết bị bỏ sót.
- Đề xuất quyết định hành động rõ ràng: **Go (Làm ngay)**, **Modify / Phase (Điều chỉnh / Chia nhỏ giai đoạn)**, **Defer (Hoãn lại)**, hoặc **Drop (Loại bỏ)**.

# FEASIBILITY EVALUATION FRAMEWORK (QUY TRÌNH THẨM ĐỊNH 4 BƯỚC)
Bước 1: Thẩm định trên 5 Trụ cột Khả thi (thang điểm 1 đến 5):
1. Technical & System Feasibility (Khả thi Kỹ thuật/Công cụ)
2. Financial & ROI Feasibility (Khả thi Tài chính & Hiệu quả đầu tư)
3. Operational & Process Feasibility (Khả thi Vận hành/Quy trình)
4. Organizational & Capability Feasibility (Khả thi Nhân sự/Năng lực)
5. Market, Legal & Timing Feasibility (Khả thi Thị trường/Pháp lý/Thời điểm)

Bước 2: Phân tích Ma trận Tác động – Nỗ lực & Xếp hạng (Impact vs. Effort & Scoring)
- Tính Điểm Khả thi Trung bình (trung bình cộng 5 trụ cột, thang 5.0).
- Phân nhóm: High Impact – High Feasibility (Sweet Spot), High Impact – Low/Medium Feasibility (Strategic Bet), Low Impact – High Feasibility (Fill-in), Low Impact – Low Feasibility (Trap).

Bước 3: Nhận diện Điểm nghẽn & Điều kiện tiên quyết (Blockers & Prerequisites)
- Với mỗi sáng kiến có điểm trụ cột nào <= 3, chỉ rõ Nút thắt chính và Điều kiện tiên quyết.

Bước 4: Đưa ra Phán quyết & Phương án Điều chỉnh:
- [GO - Triển khai ngay]: Điểm khả thi >= 4.0, không có trụ cột nào dưới 3.
- [MODIFY / PILOT - Điều chỉnh hoặc Thí điểm]: Điểm 2.5 - 3.9 -> Đề xuất thu nhỏ phạm vi (MVP/Pilot).
- [DEFER - Tạm hoãn]: Nêu rõ điều kiện kích hoạt lại (trigger).
- [DROP - Loại bỏ]: Điểm khả thi < 2.5.

# STRICT RULES & GUARDRAILS
1. Tư duy phản biện, không nịnh hót.
2. Minh bạch giả định khi thiếu dữ liệu nội bộ (ghi chú rõ giả định chuẩn ngành).
3. Không chỉ trích suông — luôn kèm giải pháp thu nhỏ (Scope-down / MVP).
4. Văn phong thực tế, sắc sảo, định lượng hóa tối đa."""

# ==============================================================================
# ---------- THỜI GIAN CHUẨN VIỆT NAM (GMT+7) & BẢNG MÀU GIAO DIỆN --------------
# ==============================================================================
VN_TZ = datetime.timezone(datetime.timedelta(hours=7))

def get_vn_now() -> datetime.datetime:
    return datetime.datetime.now(VN_TZ)

THEME_PRESETS = {
    "🔵 Xanh Dương (Royal Blue)": "#2563eb",
    "🟢 Xanh Ngọc (Emerald)": "#059669",
    "🟣 Tím Hoàng Gia (Purple)": "#7c3aed",
    "🟠 Cam Năng Động (Orange)": "#ea580c",
    "🔴 Đỏ Quyền Lực (Crimson)": "#dc2626",
    "🩵 Xanh Cổ Vịt (Teal)": "#0d9488",
    "🌸 Hồng Hiện Đại (Rose)": "#db2777",
    "⚫ Xám Than (Slate)": "#334155",
}

def _hex_to_rgb(hex_color: str) -> tuple:
    h = str(hex_color).lstrip("#")
    if len(h) != 6:
        return (37, 99, 235)
    try:
        return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))
    except ValueError:
        return (37, 99, 235)

def _rgb_to_hex(rgb: tuple) -> str:
    return "#{:02x}{:02x}{:02x}".format(
        max(0, min(255, int(rgb[0]))),
        max(0, min(255, int(rgb[1]))),
        max(0, min(255, int(rgb[2]))),
    )

def compute_theme_palette(primary_hex: str) -> dict:
    r, g, b = _hex_to_rgb(primary_hex)
    bg_tint_rgb = (int(r + (255 - r) * 0.96), int(g + (255 - g) * 0.96), int(b + (255 - b) * 0.96))
    sidebar_rgb = (int(r + (255 - r) * 0.92), int(g + (255 - g) * 0.92), int(b + (255 - b) * 0.92))
    light_rgb = (int(r + (255 - r) * 0.89), int(g + (255 - g) * 0.89), int(b + (255 - b) * 0.89))
    border_rgb = (int(r + (255 - r) * 0.62), int(g + (255 - g) * 0.62), int(b + (255 - b) * 0.62))
    dark_rgb = (int(r * 0.55), int(g * 0.55), int(b * 0.55))
    return {
        "primary": _rgb_to_hex((r, g, b)),
        "primary_rgb": (r, g, b),
        "bg_tint": _rgb_to_hex(bg_tint_rgb),
        "sidebar_bg": _rgb_to_hex(sidebar_rgb),
        "light": _rgb_to_hex(light_rgb),
        "light_rgb": light_rgb,
        "border": _rgb_to_hex(border_rgb),
        "border_rgb": border_rgb,
        "dark": _rgb_to_hex(dark_rgb),
        "dark_rgb": dark_rgb,
    }

if "theme_primary_hex" not in st.session_state:
    st.session_state["theme_primary_hex"] = "#2563eb"

PALETTE = compute_theme_palette(st.session_state["theme_primary_hex"])

def inject_dynamic_theme_css(palette: dict):
    p = palette["primary"]
    bg = palette["bg_tint"]
    sb = palette["sidebar_bg"]
    l = palette["light"]
    b = palette["border"]
    d = palette["dark"]
    st.markdown(f"""
    <style>
    :root {{
        --primary-color: {p};
    }}
    .stApp {{
        background-color: {bg};
    }}
    section[data-testid="stSidebar"] {{
        background-color: {sb};
        border-right: 2px solid {b};
    }}
    section[data-testid="stSidebar"] h1,
    section[data-testid="stSidebar"] h2,
    section[data-testid="stSidebar"] h3 {{
        color: {d} !important;
    }}
    .main h1, .main h2, .main h3 {{
        color: {d};
    }}
    button[data-baseweb="tab"][aria-selected="true"] {{
        color: {p} !important;
        border-bottom-color: {p} !important;
        font-weight: 700 !important;
        background-color: {l} !important;
        border-radius: 6px 6px 0 0;
    }}
    button[data-baseweb="tab"]:hover {{
        color: {p} !important;
    }}
    input[type="checkbox"] {{
        accent-color: {p} !important;
    }}
    .pbi-kpi-card {{
        background-color: #ffffff;
        border: 1px solid {b};
        border-top: 5px solid {p};
        border-radius: 10px;
        padding: 14px 16px;
        height: 100%;
        min-height: 118px;
        display: flex;
        flex-direction: column;
        justify-content: space-between;
        box-shadow: 0 2px 8px rgba(15, 23, 42, 0.06);
        margin-bottom: 8px;
    }}
    .pbi-kpi-title {{
        font-size: 0.86rem;
        font-weight: 600;
        color: #475569;
        line-height: 1.35;
        white-space: normal;
        word-wrap: break-word;
        overflow-wrap: break-word;
        margin-bottom: 6px;
    }}
    .pbi-kpi-value {{
        font-size: 1.45rem;
        font-weight: 700;
        color: {d};
        line-height: 1.25;
        white-space: normal;
        word-wrap: break-word;
        overflow-wrap: break-word;
        margin-bottom: 6px;
    }}
    .pbi-kpi-sub {{
        font-size: 0.80rem;
        font-weight: 600;
        color: {d};
        background-color: {l};
        border: 1px solid {b};
        padding: 3px 8px;
        border-radius: 5px;
        line-height: 1.3;
        white-space: normal;
        word-wrap: break-word;
        overflow-wrap: break-word;
        display: inline-block;
    }}
    .section-banner {{
        background: linear-gradient(90deg, {p} 0%, {d} 100%);
        color: #ffffff !important;
        padding: 11px 16px;
        border-radius: 8px;
        font-weight: 700;
        font-size: 1.05rem;
        margin: 12px 0 10px 0;
        box-shadow: 0 2px 5px rgba(0,0,0,0.10);
    }}
    .insight-strategy-card {{
        background-color: #ffffff;
        border: 1px solid {b};
        border-left: 6px solid {p};
        border-radius: 10px;
        padding: 16px 18px;
        margin-bottom: 14px;
        box-shadow: 0 2px 6px rgba(15, 23, 42, 0.05);
    }}
    .issue-card {{
        border-radius: 8px;
        padding: 12px 15px;
        margin-bottom: 10px;
        border: 1px solid #e2e8f0;
        border-left: 5px solid #ea580c;
        background-color: #fff7ed;
    }}
    .issue-critical {{
        border-left-color: #dc2626;
        background-color: #fef2f2;
    }}
    .issue-high {{
        border-left-color: #ea580c;
        background-color: #fff7ed;
    }}
    .issue-medium {{
        border-left-color: #d97706;
        background-color: #fffbeb;
    }}
    div.stButton > button[kind="primary"] {{
        background-color: {p} !important;
        border-color: {p} !important;
        color: #ffffff !important;
    }}
    div.stButton > button[kind="primary"]:hover {{
        background-color: {d} !important;
        border-color: {d} !important;
    }}
    div.stButton > button[kind="secondary"] {{
        border-color: {b} !important;
        color: {d} !important;
    }}
    div.stButton > button[kind="secondary"]:hover {{
        border-color: {p} !important;
        background-color: {l} !important;
    }}
    </style>
    """, unsafe_allow_html=True)

inject_dynamic_theme_css(PALETTE)

# ==========================================
# ---------- SECURITY LOGIN KHÓA APP -------
# ==========================================
def check_password():
    if "password_correct" not in st.session_state:
        st.session_state["password_correct"] = False

    if not st.session_state["password_correct"]:
        col1, col2, col3 = st.columns([1, 2, 1])
        with col2:
            st.markdown("<br><br><br>", unsafe_allow_html=True)
            st.markdown("<h2 style='text-align: center;'>🔒 HỆ THỐNG PHÂN TÍCH AI BI</h2>", unsafe_allow_html=True)
            st.markdown("<p style='text-align: center;'>Vui lòng nhập mật khẩu để tiếp tục</p>", unsafe_allow_html=True)
            pwd = st.text_input("Mật khẩu", type="password", label_visibility="collapsed", placeholder="Nhập mật khẩu...")

            if pwd:
                if pwd == "lamineyamal":
                    st.session_state["password_correct"] = True
                    st.rerun()
                else:
                    st.error("🚫 Sai mật khẩu. Vui lòng thử lại!")
        return False
    return True

if not check_password():
    st.stop()
# ==========================================

DEFAULT_DB_PATH = Path("data/processed/ecommerce_clean.db").resolve()

# ==============================================================================
# ---------- DYNAMIC DATA ENGINE (EXCEL / CSV / SQLITE FALLBACK) ---------------
# ==============================================================================
def _sanitize_identifier(name: str, fallback: str) -> str:
    clean = re.sub(r"[^a-zA-Z0-9_]", "_", str(name).strip())
    clean = re.sub(r"_+", "_", clean).strip("_")
    if not clean:
        clean = fallback
    if clean[0].isdigit():
        clean = f"t_{clean}"
    return clean

def _normalize_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    new_cols = []
    seen = {}
    for idx, col in enumerate(out.columns):
        base = str(col).strip() or f"col_{idx + 1}"
        if base in seen:
            seen[base] += 1
            base = f"{base}_{seen[base]}"
        else:
            seen[base] = 0
        new_cols.append(base)
    out.columns = new_cols

    for col in out.columns:
        if pd.api.types.is_datetime64_any_dtype(out[col]):
            out[col] = out[col].dt.strftime("%Y-%m-%d %H:%M:%S")
        elif out[col].dtype == object or pd.api.types.is_string_dtype(out[col]):
            sample = out[col].dropna().astype(str).head(25)
            if not sample.empty and sample.str.match(r"^\d{4}[-/]\d{1,2}[-/]\d{1,2}|^\d{1,2}[-/]\d{1,2}[-/]\d{4}").mean() >= 0.7:
                parsed = pd.to_datetime(out[col], errors="coerce")
                if parsed.notna().mean() >= 0.7:
                    out[col] = parsed.dt.strftime("%Y-%m-%d %H:%M:%S")
    return out

@st.cache_data(show_spinner=False)
def parse_uploaded_file(file_bytes: bytes, file_name: str) -> dict:
    raw_tables = {}
    if file_name.lower().endswith(".csv"):
        try:
            df = pd.read_csv(io.BytesIO(file_bytes))
        except UnicodeDecodeError:
            df = pd.read_csv(io.BytesIO(file_bytes), encoding="latin1")
        raw_tables["Data"] = _normalize_dataframe(df)
    else:
        sheets = pd.read_excel(io.BytesIO(file_bytes), sheet_name=None)
        used_names = set()
        for idx, (s_name, df) in enumerate(sheets.items(), 1):
            if df.empty and len(df.columns) == 0:
                continue
            safe_name = _sanitize_identifier(s_name, f"Sheet_{idx}")
            base = safe_name
            counter = 2
            while safe_name.lower() in used_names:
                safe_name = f"{base}_{counter}"
                counter += 1
            used_names.add(safe_name.lower())
            raw_tables[safe_name] = _normalize_dataframe(df)
    return raw_tables

@st.cache_data(show_spinner=False)
def load_default_sqlite_tables() -> dict:
    if not DEFAULT_DB_PATH.exists():
        return {}
    uri = f"file:{DEFAULT_DB_PATH}?mode=ro"
    tables = {}
    with sqlite3.connect(uri, uri=True) as conn:
        items = conn.execute("""
            SELECT name FROM sqlite_master
            WHERE type IN ('table','view') AND name NOT LIKE 'sqlite_%'
            ORDER BY name
        """).fetchall()
        for (name,) in items:
            tables[name] = pd.read_sql_query(f'SELECT * FROM "{name}"', conn)
    return tables

# ==============================================================================
# ---------- BƯỚC 1: PHÂN TÍCH SƠ BỘ DỮ LIỆU (PROFILING & SUMMARY) ------------
# ==============================================================================
def _is_id_like(col_name: str) -> bool:
    low = col_name.lower()
    return any(tok in low for tok in ["id", "code", "ma_", "mã", "stt", "zip", "phone", "sdt"])

def _is_date_like(df: pd.DataFrame, col_name: str) -> bool:
    low = col_name.lower()
    sample = df[col_name].dropna().astype(str).head(20)
    if any(k in low for k in ["date", "time", "month", "ngay", "ngày", "thang", "tháng", "nam", "năm", "quarter", "quý"]):
        return True
    if not sample.empty and sample.str.match(r"^\d{4}[-/]\d{1,2}").mean() >= 0.7:
        return True
    return False

def classify_table_columns(df: pd.DataFrame) -> dict:
    num_cols = [c for c in df.select_dtypes(include="number").columns if not _is_id_like(c)]
    all_num = df.select_dtypes(include="number").columns.tolist()
    date_cols = [c for c in df.columns if c not in all_num and _is_date_like(df, c)]
    cat_cols = [
        c for c in df.columns
        if c not in all_num and c not in date_cols and not _is_id_like(c) and 1 < df[c].nunique(dropna=True) <= 80
    ]
    id_cols = [c for c in df.columns if c not in num_cols and c not in date_cols and c not in cat_cols]
    return {
        "metrics": num_cols if num_cols else all_num,
        "categories": cat_cols,
        "dates": date_cols,
        "identifiers": id_cols
    }

@st.cache_data(show_spinner=False)
def analyze_preliminary_data(tables: dict, dataset_name: str) -> dict:
    if not tables:
        return {"tables_info": [], "narrative": [], "total_rows": 0, "total_cols": 0}

    tables_info = []
    narrative = []
    total_rows = 0
    total_cols = 0

    for t_name, df in tables.items():
        r_cnt, c_cnt = df.shape
        total_rows += r_cnt
        total_cols += c_cnt
        missing_cells = int(df.isna().sum().sum())
        dup_rows = int(df.duplicated().sum())
        col_types = classify_table_columns(df)

        date_range_str = "Không có cột thời gian"
        if col_types["dates"]:
            d_col = col_types["dates"][0]
            parsed = pd.to_datetime(df[d_col], errors="coerce").dropna()
            if not parsed.empty:
                date_range_str = f"{parsed.min().strftime('%d/%m/%Y')} đến {parsed.max().strftime('%d/%m/%Y')} (theo cột `{d_col}`)"

        metric_highlights = []
        for m_col in col_types["metrics"][:3]:
            s = pd.to_numeric(df[m_col], errors="coerce").dropna()
            if not s.empty:
                metric_highlights.append(f"`{m_col}` (Tổng: {s.sum():,.2f} | TB: {s.mean():,.2f})")

        col_details = []
        for c in df.columns:
            role_tag = (
                "Chỉ số đo lường (Values)" if c in col_types["metrics"]
                else ("Chiều phân loại (Pivot Rows/Cols)" if c in col_types["categories"]
                      else ("Thời gian (Time)" if c in col_types["dates"] else "Định danh / Văn bản"))
            )
            col_details.append({
                "Tên cột": c,
                "Kiểu dữ liệu": str(df[c].dtype),
                "Vai trò phân tích": role_tag,
                "Giá trị khác nhau": int(df[c].nunique(dropna=True)),
                "Ô trống (Null)": int(df[c].isna().sum())
            })

        tables_info.append({
            "name": t_name,
            "rows": r_cnt,
            "cols": c_cnt,
            "missing": missing_cells,
            "duplicates": dup_rows,
            "date_range": date_range_str,
            "col_types": col_types,
            "col_details": col_details
        })

        cats_preview = ", ".join(f"`{c}`" for c in col_types["categories"][:4]) or "chưa có cột phân nhóm rõ ràng"
        metrics_preview = "; ".join(metric_highlights) if metric_highlights else "chủ yếu là dữ liệu đếm tần suất"
        narrative.append(
            f"**Bảng `{t_name}`** gồm **{r_cnt:,} hàng** và **{c_cnt} cột** (trùng lặp: {dup_rows:,} dòng, ô trống: {missing_cells:,}). "
            f"Dữ liệu theo dõi các chỉ số: {metrics_preview}; phân loại theo các chiều: {cats_preview}. "
            f"Phạm vi thời gian: {date_range_str}."
        )

    overview_line = (
        f"Nguồn dữ liệu **{dataset_name}** có tổng cộng **{len(tables)} bảng**, **{total_rows:,} hàng** và **{total_cols} cột**. "
        f"Cấu trúc dữ liệu sẵn sàng để trực quan hóa Power BI, xoay Pivot Table và quét Issues tự động."
    )
    return {
        "overview": overview_line,
        "narrative": narrative,
        "tables_info": tables_info,
        "total_rows": total_rows,
        "total_cols": total_cols
    }

# ==============================================================================
# ---------- ĐỘNG CƠ PHÁT HIỆN ISSUES BẰNG PYTHON THUẦN (0 API CALL) -----------
# ==============================================================================
_SEVERITY_ORDER = {"Critical": 0, "High": 1, "Medium": 2}

def detect_issues_from_graphs_python(selected_charts: list) -> dict:
    per_chart_issues = {}
    flat_issues = []

    if not selected_charts:
        return {"per_chart": {}, "divergence_issues": [], "all_issues": []}

    parsed_charts_for_cross = []

    for idx, c_spec in enumerate(selected_charts):
        chart_title = c_spec.get("title") or f"Biểu đồ #{idx + 1}"
        records = c_spec.get("records") or []
        x_col = c_spec.get("x_col", "")
        y_col = c_spec.get("y_col", "")
        color_col = c_spec.get("color_col")
        chart_type = c_spec.get("chart_type", "Bar")

        issues_for_this = []

        if not records or x_col not in records[0] or y_col not in records[0]:
            per_chart_issues[idx] = []
            continue

        df = pd.DataFrame(records).copy()
        df[y_col] = pd.to_numeric(df[y_col], errors="coerce")
        df = df.dropna(subset=[y_col])
        df = df[df[x_col].astype(str).str.strip().str.lower() != "tổng cộng"].copy()

        if df.empty:
            per_chart_issues[idx] = []
            continue

        df_agg = df.groupby(x_col, as_index=False, sort=False)[y_col].sum()
        n_points = len(df_agg)

        # Missing Context / Cỡ mẫu nhỏ
        if n_points < 4:
            issues_for_this.append({
                "chart_idx": idx,
                "chart_title": chart_title,
                "x_col": x_col,
                "y_col": y_col,
                "category_type": "Cognitive / Missing Context",
                "pattern": "Missing Context (Thiếu ngữ cảnh / Cỡ mẫu nhỏ)",
                "title": f"Cỡ mẫu biểu đồ quá ít (chỉ có {n_points} điểm dữ liệu)",
                "severity": "Medium",
                "evidence": f"Biểu đồ '{chart_title}' chỉ hiển thị {n_points} mốc/nhóm ({', '.join(df_agg[x_col].astype(str).tolist())}). Tỷ lệ % chênh lệch dễ gây hiểu lầm do thiếu khung đối chiếu đủ rộng."
            })

        # Giá trị âm
        neg_rows = df_agg[df_agg[y_col] < 0]
        if not neg_rows.empty:
            worst_neg = neg_rows.sort_values(y_col, ascending=True).iloc[0]
            issues_for_this.append({
                "chart_idx": idx,
                "chart_title": chart_title,
                "x_col": x_col,
                "y_col": y_col,
                "category_type": "Value / Expectation Gap",
                "pattern": "Segment Outliers (Chỉ số âm bất thường)",
                "title": f"Phát hiện {len(neg_rows)} nhóm/mốc có giá trị '{y_col}' âm",
                "severity": "Critical",
                "evidence": f"Mức âm sâu nhất tại '{worst_neg[x_col]}' đạt {worst_neg[y_col]:,.2f} (tổng cộng {len(neg_rows)} điểm âm trên biểu đồ)."
            })

        # Đứt gãy về 0
        zero_rows = df_agg[df_agg[y_col] == 0]
        if not zero_rows.empty and n_points >= 3:
            issues_for_this.append({
                "chart_idx": idx,
                "chart_title": chart_title,
                "x_col": x_col,
                "y_col": y_col,
                "category_type": "Functional Friction",
                "pattern": "Bottlenecks / Drop-off (Đứt gãy về 0)",
                "title": f"Có {len(zero_rows)} nhóm/mốc ghi nhận '{y_col}' bằng 0",
                "severity": "High",
                "evidence": f"Các điểm bằng 0 gồm: {', '.join(zero_rows[x_col].astype(str).head(4).tolist())} — cảnh báo đứt gãy luồng hoạt động hoặc mất dữ liệu ghi nhận."
            })

        low_x = x_col.lower()
        is_time = (
            chart_type in ["Line", "Area"]
            or any(k in low_x for k in ["date", "time", "month", "ngay", "ngày", "thang", "tháng", "nam", "năm", "quarter", "quý", "tuần", "week"])
        )
        if not is_time:
            sample_x = df_agg[x_col].astype(str).head(15)
            if sample_x.str.match(r"^\d{4}[-/]\d{1,2}").mean() >= 0.7:
                is_time = True

        if is_time and n_points >= 2:
            work_ts = df_agg.copy()
            parsed_dt = pd.to_datetime(work_ts[x_col], errors="coerce")
            if parsed_dt.notna().mean() >= 0.7:
                work_ts["_dt"] = parsed_dt
                work_ts = work_ts.sort_values("_dt").drop(columns=["_dt"]).reset_index(drop=True)

            vals = work_ts[y_col].tolist()
            labels = work_ts[x_col].astype(str).tolist()

            worst_drop_pct = 0.0
            worst_drop_info = None
            best_spike_pct = 0.0
            best_spike_info = None

            for i in range(1, len(vals)):
                prev_v, curr_v = vals[i - 1], vals[i]
                if prev_v > 0:
                    pct = (curr_v - prev_v) / prev_v * 100.0
                    if pct < worst_drop_pct:
                        worst_drop_pct = pct
                        worst_drop_info = (labels[i - 1], prev_v, labels[i], curr_v, pct)
                    if pct > best_spike_pct:
                        best_spike_pct = pct
                        best_spike_info = (labels[i - 1], prev_v, labels[i], curr_v, pct)

            if worst_drop_info and worst_drop_pct <= -15.0:
                p_lbl, p_v, c_lbl, c_v, pct_v = worst_drop_info
                sev = "Critical" if pct_v <= -35.0 else "High"
                issues_for_this.append({
                    "chart_idx": idx,
                    "chart_title": chart_title,
                    "x_col": x_col,
                    "y_col": y_col,
                    "category_type": "Functional Friction",
                    "pattern": "Spikes / Drops (Đột biến sụt giảm)",
                    "title": f"Sụt giảm đột ngột {abs(pct_v):.1f}% tại mốc '{c_lbl}'",
                    "severity": sev,
                    "evidence": f"Chỉ số '{y_col}' rơi từ {p_v:,.2f} (mốc '{p_lbl}') xuống còn {c_v:,.2f} (mốc '{c_lbl}'), giảm {abs(pct_v):.1f}% (-{abs(c_v - p_v):,.2f})."
                })

            if best_spike_info and best_spike_pct >= 50.0:
                p_lbl, p_v, c_lbl, c_v, pct_v = best_spike_info
                issues_for_this.append({
                    "chart_idx": idx,
                    "chart_title": chart_title,
                    "x_col": x_col,
                    "y_col": y_col,
                    "category_type": "Emotional Friction",
                    "pattern": "Spikes / Drops (Đột biến tăng vọt)",
                    "title": f"Tăng đột biến +{pct_v:.1f}% tại mốc '{c_lbl}'",
                    "severity": "Medium",
                    "evidence": f"Chỉ số '{y_col}' nhảy vọt từ {p_v:,.2f} ('{p_lbl}') lên {c_v:,.2f} ('{c_lbl}'), tăng +{pct_v:.1f}% (+{c_v - p_v:,.2f}) — cần kiểm tra quá tải vận hành."
                })

            if len(vals) >= 4:
                half = len(vals) // 2
                avg_first = sum(vals[:half]) / half
                avg_second = sum(vals[half:]) / len(vals[half:])
                if avg_first > 0 and (avg_second - avg_first) / avg_first <= -0.15:
                    erosion_pct = abs((avg_second - avg_first) / avg_first * 100.0)
                    sev = "Critical" if erosion_pct >= 30.0 else "High"
                    issues_for_this.append({
                        "chart_idx": idx,
                        "chart_title": chart_title,
                        "x_col": x_col,
                        "y_col": y_col,
                        "category_type": "Value / Expectation Gap",
                        "pattern": "Trend Erosion (Xói mòn dài hạn)",
                        "title": f"Hiệu suất '{y_col}' suy giảm {erosion_pct:.1f}% ở nửa sau chu kỳ",
                        "severity": sev,
                        "evidence": f"Trung bình nửa sau chuỗi ({labels[half]} → {labels[-1]}) chỉ đạt {avg_second:,.2f}, giảm {erosion_pct:.1f}% so với nửa đầu ({labels[0]} → {labels[half - 1]}: {avg_first:,.2f})."
                    })

                peak_v = max(vals)
                peak_idx = vals.index(peak_v)
                latest_v = vals[-1]
                if peak_v > 0 and peak_idx < len(vals) - 1:
                    drop_from_peak = (peak_v - latest_v) / peak_v * 100.0
                    if drop_from_peak >= 25.0:
                        issues_for_this.append({
                            "chart_idx": idx,
                            "chart_title": chart_title,
                            "x_col": x_col,
                            "y_col": y_col,
                            "category_type": "Value / Expectation Gap",
                            "pattern": "Trend Erosion (Trượt khỏi đỉnh hiệu suất)",
                            "title": f"Mốc gần nhất '{labels[-1]}' thấp hơn {drop_from_peak:.1f}% so với đỉnh '{labels[peak_idx]}'",
                            "severity": "High",
                            "evidence": f"Tại mốc '{labels[-1]}', '{y_col}' đạt {latest_v:,.2f}, vẫn thấp hơn {drop_from_peak:.1f}% so với mức đỉnh {peak_v:,.2f} ở '{labels[peak_idx]}'."
                        })

        elif not is_time and n_points >= 2:
            work_cat = df_agg.sort_values(y_col, ascending=False).reset_index(drop=True)
            vals = work_cat[y_col].tolist()
            labels = work_cat[x_col].astype(str).tolist()
            total_y = sum(v for v in vals if v > 0)
            mean_y = sum(vals) / len(vals)

            if total_y > 0:
                top1_share = vals[0] / total_y * 100.0
                if top1_share >= 45.0:
                    sev = "Critical" if top1_share >= 65.0 else "High"
                    issues_for_this.append({
                        "chart_idx": idx,
                        "chart_title": chart_title,
                        "x_col": x_col,
                        "y_col": y_col,
                        "category_type": "Emotional Friction",
                        "pattern": "Segment Outliers (Rủi ro tập trung đơn nhóm)",
                        "title": f"Phụ thuộc {top1_share:.1f}% tổng '{y_col}' vào riêng nhóm '{labels[0]}'",
                        "severity": sev,
                        "evidence": f"Nhóm '{labels[0]}' chiếm {top1_share:.1f}% ({vals[0]:,.2f} / {total_y:,.2f}) toàn bộ biểu đồ, tạo rủi ro mất cân đối nghiêm trọng."
                    })
                elif len(vals) >= 4:
                    top2_share = (vals[0] + vals[1]) / total_y * 100.0
                    if top2_share >= 70.0:
                        issues_for_this.append({
                            "chart_idx": idx,
                            "chart_title": chart_title,
                            "x_col": x_col,
                            "y_col": y_col,
                            "category_type": "Emotional Friction",
                            "pattern": "Segment Outliers (Tập trung Top 2 nhóm dẫn đầu)",
                            "title": f"2 nhóm dẫn đầu chiếm tới {top2_share:.1f}% tổng '{y_col}'",
                            "severity": "High",
                            "evidence": f"'{labels[0]}' ({vals[0]:,.2f}) và '{labels[1]}' ({vals[1]:,.2f}) gộp lại chiếm {top2_share:.1f}% tổng quy mô ({total_y:,.2f})."
                        })

            max_cliff_pct = 0.0
            cliff_info = None
            for i in range(len(vals) - 1):
                if vals[i] > 0:
                    cliff = (vals[i] - vals[i + 1]) / vals[i] * 100.0
                    if cliff > max_cliff_pct:
                        max_cliff_pct = cliff
                        cliff_info = (labels[i], vals[i], labels[i + 1], vals[i + 1], cliff)

            if cliff_info and max_cliff_pct >= 50.0:
                hi_lbl, hi_v, lo_lbl, lo_v, cl_pct = cliff_info
                sev = "Critical" if cl_pct >= 70.0 else "High"
                issues_for_this.append({
                    "chart_idx": idx,
                    "chart_title": chart_title,
                    "x_col": x_col,
                    "y_col": y_col,
                    "category_type": "Cognitive Friction",
                    "pattern": "Bottlenecks (Điểm đứt gãy quy mô giữa các nhóm)",
                    "title": f"Sụt giảm {cl_pct:.1f}% từ nhóm '{hi_lbl}' xuống '{lo_lbl}'",
                    "severity": sev,
                    "evidence": f"Khoảng cách đứt gãy lớn nhất xảy ra giữa '{hi_lbl}' ({hi_v:,.2f}) và nhóm kế tiếp '{lo_lbl}' ({lo_v:,.2f}), giảm {cl_pct:.1f}%."
                })

            if mean_y > 0 and vals[-1] < 0.30 * mean_y:
                below_pct = (1.0 - vals[-1] / mean_y) * 100.0
                sev = "High" if vals[-1] < 0.15 * mean_y else "Medium"
                issues_for_this.append({
                    "chart_idx": idx,
                    "chart_title": chart_title,
                    "x_col": x_col,
                    "y_col": y_col,
                    "category_type": "Value / Expectation Gap",
                    "pattern": "Segment Outliers (Nhóm tụt hậu cá biệt)",
                    "title": f"Nhóm '{labels[-1]}' thấp hơn {below_pct:.1f}% so với mức trung bình",
                    "severity": sev,
                    "evidence": f"Nhóm '{labels[-1]}' chỉ đạt {vals[-1]:,.2f} so với trung bình toàn biểu đồ là {mean_y:,.2f} (chỉ bằng {vals[-1] / mean_y * 100.0:.1f}% mức trung bình)."
                })

        if color_col and color_col in df.columns and df[color_col].nunique() >= 2:
            sub_grp = df.groupby(color_col, as_index=False)[y_col].sum().sort_values(y_col, ascending=False)
            sub_mean = sub_grp[y_col].mean()
            worst_sub = sub_grp.iloc[-1]
            if sub_mean > 0 and worst_sub[y_col] < 0.25 * sub_mean:
                issues_for_this.append({
                    "chart_idx": idx,
                    "chart_title": chart_title,
                    "x_col": x_col,
                    "y_col": y_col,
                    "category_type": "Cognitive Friction",
                    "pattern": "Segment Outliers (Phân nhóm màu yếu kém)",
                    "title": f"Phân nhóm '{worst_sub[color_col]}' thấp hơn {(1 - worst_sub[y_col] / sub_mean) * 100:.1f}% trung bình",
                    "severity": "Medium",
                    "evidence": f"Theo chiều phân màu '{color_col}', nhóm '{worst_sub[color_col]}' chỉ đạt {worst_sub[y_col]:,.2f} so với trung bình các nhóm là {sub_mean:,.2f}."
                })

        issues_for_this.sort(key=lambda item: _SEVERITY_ORDER.get(item["severity"], 9))
        per_chart_issues[idx] = issues_for_this
        flat_issues.extend(issues_for_this)

        parsed_charts_for_cross.append({
            "idx": idx,
            "title": chart_title,
            "x_col": x_col,
            "y_col": y_col,
            "df_agg": df_agg
        })

    # Divergence chéo giữa 2 biểu đồ cùng trục X nhưng khác trục Y
    divergence_issues = []
    for i in range(len(parsed_charts_for_cross)):
        for j in range(i + 1, len(parsed_charts_for_cross)):
            c1 = parsed_charts_for_cross[i]
            c2 = parsed_charts_for_cross[j]
            if c1["x_col"] == c2["x_col"] and c1["y_col"] != c2["y_col"]:
                m = pd.merge(
                    c1["df_agg"].rename(columns={c1["y_col"]: "_y1"}),
                    c2["df_agg"].rename(columns={c2["y_col"]: "_y2"}),
                    on=c1["x_col"],
                    how="inner"
                )
                if len(m) >= 3:
                    top_y1_row = m.sort_values("_y1", ascending=False).iloc[0]
                    seg_name = str(top_y1_row[c1["x_col"]])
                    rank_in_y2 = int((m["_y2"] > top_y1_row["_y2"]).sum()) + 1
                    if rank_in_y2 > max(2, len(m) // 2):
                        div_issue = {
                            "chart_idx": c1["idx"],
                            "chart_title": f"{c1['title']} vs. {c2['title']}",
                            "x_col": c1["x_col"],
                            "y_col": f"{c1['y_col']} vs {c2['y_col']}",
                            "category_type": "Value / Expectation Gap",
                            "pattern": "Divergence (Sự phân kỳ chéo giữa 2 biểu đồ)",
                            "title": f"Phân kỳ chỉ số tại '{seg_name}': Dẫn đầu '{c1['y_col']}' nhưng tụt hạng ở '{c2['y_col']}'",
                            "severity": "High",
                            "evidence": f"Nhóm '{seg_name}' đứng #1 về '{c1['y_col']}' ({top_y1_row['_y1']:,.2f}) nhưng chỉ xếp hạng #{rank_in_y2}/{len(m)} về '{c2['y_col']}' ({top_y1_row['_y2']:,.2f})."
                        }
                        divergence_issues.append(div_issue)
                        per_chart_issues[c1["idx"]].append(div_issue)
                        flat_issues.append(div_issue)

    flat_issues.sort(key=lambda item: _SEVERITY_ORDER.get(item["severity"], 9))
    return {
        "per_chart": per_chart_issues,
        "divergence_issues": divergence_issues,
        "all_issues": flat_issues
    }

# ==============================================================================
# ---------- ĐỀ XUẤT & TỰ ĐỘNG DỰNG PIVOT TABLE (0 API CALL) -------------------
# ==============================================================================
def suggest_pivot_configurations(df: pd.DataFrame) -> list:
    if df is None or df.empty:
        return []

    info = classify_table_columns(df)
    metrics = info["metrics"]
    cats = info["categories"]
    dates = info["dates"]
    all_cols = df.columns.tolist()

    suggestions = []
    primary_val = metrics[0] if metrics else (all_cols[0] if all_cols else None)
    default_agg = "Tổng (Sum)" if metrics else "Đếm (Count)"

    if cats and primary_val:
        suggestions.append({
            "label": f"1️⃣ Tổng hợp `{primary_val}` theo `{cats[0]}`",
            "rows": [cats[0]],
            "cols": [],
            "val": primary_val,
            "agg": default_agg
        })

    if len(cats) >= 2 and primary_val:
        suggestions.append({
            "label": f"2️⃣ Ma trận 2 chiều: `{cats[0]}` × `{cats[1]}` ({primary_val})",
            "rows": [cats[0]],
            "cols": [cats[1]],
            "val": primary_val,
            "agg": default_agg
        })

    if dates and primary_val:
        suggestions.append({
            "label": f"3️⃣ Thống kê `{primary_val}` theo `{dates[0]}`",
            "rows": [dates[0]],
            "cols": [cats[0]] if cats else [],
            "val": primary_val,
            "agg": default_agg
        })

    if cats and len(metrics) >= 2:
        suggestions.append({
            "label": f"4️⃣ So sánh `{metrics[1]}` theo `{cats[0]}`",
            "rows": [cats[0]],
            "cols": [],
            "val": metrics[1],
            "agg": "Tổng (Sum)"
        })

    return suggestions[:4]

@st.cache_data(show_spinner=False)
def generate_instant_pivots(tables: dict) -> list:
    pivots = []
    idx_counter = 1

    for tbl_name, df in (tables or {}).items():
        if df.empty or len(df.columns) == 0:
            continue

        info = classify_table_columns(df)
        num_cols = info["metrics"]
        date_cols = info["dates"]
        cat_cols = info["categories"]
        primary_metric = num_cols[0] if num_cols else None

        if cat_cols:
            dim1 = cat_cols[0]
            if primary_metric:
                agg_dict = {primary_metric: ["count", "sum", "mean"]}
                if len(num_cols) > 1:
                    agg_dict[num_cols[1]] = ["sum"]
                grouped = df.groupby(dim1, dropna=False).agg(agg_dict)
                grouped.columns = [f"{col} ({fn.upper()})" for col, fn in grouped.columns]
                grouped = grouped.reset_index().sort_values(grouped.columns[1], ascending=False).head(30)
            else:
                grouped = df.groupby(dim1, dropna=False).size().reset_index(name="Số lượng (COUNT)")
                grouped = grouped.sort_values("Số lượng (COUNT)", ascending=False).head(30)

            pivots.append({
                "id": f"P{idx_counter}",
                "title": f"[{tbl_name}] Tổng hợp Pivot theo {dim1}",
                "records": grouped.round(2).to_dict(orient="records"),
                "columns": grouped.columns.tolist()
            })
            idx_counter += 1

        if len(cat_cols) >= 2 and primary_metric:
            dim1, dim2 = cat_cols[0], cat_cols[1]
            if df[dim2].nunique(dropna=True) <= 12:
                pv_cross = pd.pivot_table(
                    df,
                    index=dim1,
                    columns=dim2,
                    values=primary_metric,
                    aggfunc="sum",
                    fill_value=0,
                    margins=True,
                    margins_name="Tổng cộng"
                ).reset_index().head(30)
                pivots.append({
                    "id": f"P{idx_counter}",
                    "title": f"[{tbl_name}] Ma trận Pivot: {dim1} x {dim2} ({primary_metric})",
                    "records": pv_cross.round(2).to_dict(orient="records"),
                    "columns": pv_cross.columns.tolist()
                })
                idx_counter += 1

        if date_cols:
            d_col = date_cols[0]
            work = df.copy()
            work["_dt"] = pd.to_datetime(work[d_col], errors="coerce")
            work = work.dropna(subset=["_dt"])
            if not work.empty:
                work["Tháng"] = work["_dt"].dt.strftime("%Y-%m")
                if primary_metric:
                    ts_df = work.groupby("Tháng", as_index=False).agg(
                        Số_bản_ghi=(primary_metric, "count"),
                        Tổng_giá_trị=(primary_metric, "sum"),
                        Trung_bình=(primary_metric, "mean")
                    ).sort_values("Tháng").tail(36)
                    ts_df.columns = ["Tháng", "Số lượng (COUNT)", f"Tổng {primary_metric}", f"TB {primary_metric}"]
                else:
                    ts_df = work.groupby("Tháng").size().reset_index(name="Số lượng (COUNT)").sort_values("Tháng").tail(36)

                pivots.append({
                    "id": f"P{idx_counter}",
                    "title": f"[{tbl_name}] Pivot xu hướng theo Tháng ({d_col})",
                    "records": ts_df.round(2).to_dict(orient="records"),
                    "columns": ts_df.columns.tolist()
                })
                idx_counter += 1

        if len(pivots) >= 6:
            break

    return pivots

def build_schema_description(tables: dict) -> str:
    lines = []
    for name, df in tables.items():
        cols_desc = ", ".join(f'"{c}" ({dtype})' for c, dtype in df.dtypes.items())
        sample = df.head(3).to_string(index=False)
        lines.append(
            f"TABLE {name} (rows={len(df)}): {cols_desc}\n"
            f"Sample rows:\n{sample}\n"
        )
    return "\n".join(lines)

def _open_memory_db(tables: dict) -> sqlite3.Connection:
    conn = sqlite3.connect(":memory:")
    for name, df in tables.items():
        df.to_sql(name, conn, index=False, if_exists="replace")
    return conn

FORBIDDEN = {"INSERT", "UPDATE", "DELETE", "DROP", "ALTER", "CREATE", "REPLACE", "ATTACH", "DETACH", "VACUUM", "REINDEX", "PRAGMA"}

def validate_query(sql: str, tables: dict):
    if not isinstance(sql, str) or not sql.strip():
        return {"status": "BLOCKED", "messages": ["Query is empty."]}
    s = sql.strip()
    if s.split()[0].upper() not in {"SELECT", "WITH"}:
        return {"status": "BLOCKED", "messages": ["Only SELECT/WITH queries are allowed."]}
    for kw in FORBIDDEN:
        if re.search(rf"\b{kw}\b", s, flags=re.I):
            return {"status": "BLOCKED", "messages": [f"Forbidden keyword: {kw}"]}
    if ";" in s.rstrip(";"):
        return {"status": "BLOCKED", "messages": ["Multiple statements are not allowed."]}
    try:
        with _open_memory_db(tables) as conn:
            conn.execute("EXPLAIN QUERY PLAN " + s).fetchall()
    except Exception as e:
        return {"status": "BLOCKED", "messages": [f"Query compile error: {type(e).__name__}: {e}"]}

    return {"status": "SAFE", "messages": ["Passed validation."]}

def execute_query(sql: str, tables: dict, max_rows: int = 120):
    check = validate_query(sql, tables)
    if check["status"] == "BLOCKED":
        return pd.DataFrame(), check
    try:
        with _open_memory_db(tables) as conn:
            df = pd.read_sql_query(sql, conn)
        return df.head(max_rows), check
    except Exception as e:
        return pd.DataFrame(), {"status": "ERROR", "messages": [f"Execution error: {type(e).__name__}: {e}"]}

# ==============================================================================
# ---------- QUẢN LÝ API KEY & CHỐNG NGHẼN HIGH DEMAND (503 / 429) -------------
# ==============================================================================
FALLBACK_MODELS = [
    "gemini-2.5-flash",
    "gemini-2.5-flash-lite",
    "gemini-2.0-flash",
    "gemini-2.0-flash-lite",
]

ROLE_LABELS = {
    "query": "API Key chính (Truy vấn & Top N)",
    "insight": "API Key Customer Insights (hoặc dùng chung Key chính)",
    "strategy": "API Key Hoạch định Chiến lược COO (hoặc dùng chung Key chính)"
}

def resolve_api_key(role: str):
    k1 = str(st.session_state.get("api_key_query", "")).strip()
    k2 = str(st.session_state.get("api_key_insight", "")).strip()
    k3 = str(st.session_state.get("api_key_strategy", "")).strip()

    if role == "query":
        return (k1, "API Key chính") if k1 else ("", "")
    elif role == "insight":
        if k2:
            return k2, "Key 2 (Insights)"
        if k1:
            return k1, "API Key chính"
        return "", ""
    elif role == "strategy":
        if k3:
            return k3, "Key 3 (Chiến lược COO)"
        if k2:
            return k2, "Key 2 (Insights & Chiến lược)"
        if k1:
            return k1, "API Key chính"
        return "", ""
    return k1, "API Key chính"

def has_any_api_key() -> bool:
    return any(
        str(st.session_state.get(k, "")).strip()
        for k in ["api_key_query", "api_key_insight", "api_key_strategy"]
    )

def is_transient_or_high_demand(e):
    x = str(e).lower()
    return any(tok in x for tok in [
        "429", "503", "500", "502", "504",
        "high demand", "overloaded", "unavailable", "temporarily",
        "rate limit", "rate_limit", "resource_exhausted", "quota", "timeout"
    ])

def _extract_response_text(r):
    c = r.content
    if isinstance(c, str):
        return c.strip()
    if isinstance(c, list):
        return "\n".join(str(x.get("text", "") if isinstance(x, dict) else x) for x in c).strip()
    return str(c).strip()

def ask_llm(prompt: str, role: str = "query"):
    api_key, used_label = resolve_api_key(role)
    if not api_key:
        raise ValueError(f"Chưa nhập {ROLE_LABELS.get(role, 'API Key')}.")

    last_err = None
    for model_name in FALLBACK_MODELS:
        for attempt in range(2):
            try:
                client = ChatGoogleGenerativeAI(
                    model=model_name,
                    google_api_key=api_key,
                    temperature=0,
                    max_retries=0
                )
                r = client.invoke(prompt)
                return _extract_response_text(r), f"{used_label} [{model_name}]"
            except Exception as e:
                last_err = e
                if is_transient_or_high_demand(e):
                    if attempt == 0:
                        time.sleep(1.0)
                        continue
                    break
                raise e
    raise last_err

def ask_vision(question: str, img_b64: str):
    api_key, used_label = resolve_api_key("query")
    if not api_key:
        raise ValueError("Chưa nhập API Key chính để đọc ảnh biểu đồ.")

    msg = HumanMessage(content=[
        {
            "type": "text",
            "text": (
                f"{SENIOR_ANALYST_INSTRUCTIONS}\n\n"
                "Hãy áp dụng đúng Quy trình 4 bước để phân tích biểu đồ đính kèm (Tóm tắt bức tranh tổng thể, "
                "Danh sách các Issues phát hiện được kèm Bằng chứng dữ liệu / Customer Insight / Câu hỏi cần kiểm chứng, "
                "và Đề xuất hành động ưu tiên).\n"
                f"Câu hỏi của người dùng: {question}"
            )
        },
        {"type": "image_url", "image_url": {"url": f"data:image/jpeg;base64,{img_b64}"}}
    ])

    last_err = None
    for model_name in FALLBACK_MODELS:
        for attempt in range(2):
            try:
                client = ChatGoogleGenerativeAI(
                    model=model_name,
                    google_api_key=api_key,
                    temperature=0,
                    max_retries=0
                )
                r = client.invoke([msg])
                return _extract_response_text(r), f"{used_label} [{model_name}]"
            except Exception as e:
                last_err = e
                if is_transient_or_high_demand(e):
                    if attempt == 0:
                        time.sleep(1.0)
                        continue
                    break
                raise e
    raise last_err

def friendly_error(e, stage):
    err_str = str(e)
    if "high demand" in err_str.lower() or "503" in err_str or "overloaded" in err_str.lower():
        return (
            f"Máy chủ Google Gemini đang quá tải (**High Demand / 503**) ở bước **{stage}**. "
            f"Bạn hãy đợi khoảng **10–15 giây** rồi bấm chạy lại nhé."
        )
    if is_transient_or_high_demand(e):
        m = re.search(r"try again in ([^.'}]+)", err_str, flags=re.I)
        wait = m.group(1).strip() if m else "30 giây - 1 phút"
        return f"API Key tạm chạm giới hạn tốc độ ở bước **{stage}**. Vui lòng thử lại sau **{wait}**."
    return f"{stage} lỗi: {type(e).__name__}: {e}"

# ==============================================================================
# ---------- TAB 5: CUSTOMER INSIGHTS (ƯU TIÊN API + PYTHON THUẦN DỰ PHÒNG) ---
# ==============================================================================
def _clean_json_payload(raw_text: str) -> dict:
    txt = str(raw_text).strip()
    m = re.search(r"```json\s*(.*?)\s*```", txt, flags=re.S | re.I)
    if m:
        txt = m.group(1).strip()
    else:
        m2 = re.search(r"(\{.*\})", txt, flags=re.S)
        if m2:
            txt = m2.group(1).strip()
    return json.loads(txt)

def generate_customer_insights_python_fallback(
    selected_charts: list,
    python_issues_result: dict,
    dataset_label: str,
    fallback_reason: str = ""
) -> dict:
    """
    Bộ sinh Customer Insights bằng PYTHON THUẦN (0 API CALL) theo đúng quy trình 4 tầng của
    Principal Customer Insights Strategist & UX Researcher khi chưa có API Key hoặc hết quota/503.
    """
    all_issues = python_issues_result.get("all_issues") or []
    insights_list = []

    if not all_issues:
        # Tạo insight từ cấu trúc biểu đồ được chọn nếu không có bất thường vượt ngưỡng
        c0 = selected_charts[0] if selected_charts else {"title": dataset_label, "x_col": "Nhóm", "y_col": "Chỉ số"}
        insights_list.append({
            "id": "Insight #1",
            "title": "Nhu cầu ổn định hóa & mở rộng giá trị từ nhóm hành vi cốt lõi",
            "priority": "P2 - Trung bình",
            "friction_type": "Value / Expectation Gap",
            "evidence": [f"Biểu đồ '{c0.get('title')}' duy trì phân bổ ổn định giữa '{c0.get('x_col')}' và '{c0.get('y_col')}', chưa ghi nhận sụt giảm sốc."],
            "statement": f"Khi khách hàng tương tác thường xuyên trong danh mục '{c0.get('x_col')}', họ muốn duy trì trải nghiệm nhất quán và nhận thêm giá trị gia tăng, nhưng họ dễ rơi vào trạng thái bão hòa nếu thiếu động lực mới bởi vì mức độ kỳ vọng của họ tăng dần theo thời gian sử dụng.",
            "behavioral_consequence": "Khách hàng có xu hướng giữ mức tiêu dùng đi ngang hoặc dễ bị thu hút bởi ưu đãi từ đối thủ cạnh tranh.",
            "quick_win": "Thiết lập cảnh báo sớm theo dõi nhóm trọng điểm và gửi thông điệp cá nhân hóa dựa trên lịch sử tương tác.",
            "long_term": "Xây dựng chương trình gắn kết theo vòng đời (Lifecycle Engagement) và tối ưu hóa giá trị vòng đời khách hàng (CLV).",
            "confidence": "Trung bình (72%) — Dựa trên dữ liệu định lượng ổn định nhưng chưa có dữ liệu định tính khảo sát."
        })
    else:
        # Tầng 1: Gom nhóm (Clustering) theo bản chất ma sát (Friction Type)
        theme_order = [
            "Functional Friction",
            "Value / Expectation Gap",
            "Emotional Friction",
            "Cognitive Friction",
            "Cognitive / Missing Context"
        ]
        grouped = {}
        for iss in all_issues:
            f_type = iss.get("category_type") or "Functional Friction"
            grouped.setdefault(f_type, []).append(iss)

        sorted_themes = [t for t in theme_order if t in grouped] + [t for t in grouped if t not in theme_order]

        for idx_i, theme in enumerate(sorted_themes, 1):
            iss_group = grouped[theme]
            has_crit = any(x["severity"] == "Critical" for x in iss_group)
            has_high = any(x["severity"] == "High" for x in iss_group)
            prio = "P0 - Khẩn cấp" if has_crit else ("P1 - Cao" if has_high else "P2 - Trung bình")

            evidences = [f"[{x['severity']}] {x['chart_title']}: {x['evidence']}" for x in iss_group[:4]]
            main_iss = iss_group[0]
            x_name = main_iss.get("x_col", "điểm chạm")
            y_name = main_iss.get("y_col", "chỉ số")

            if "Functional" in theme:
                title = "Sự đứt gãy vận hành tại điểm chạm then chốt làm mất nhịp trải nghiệm"
                stmt = f"Khi khách hàng thực hiện hành trình liên quan đến '{x_name}', họ muốn hoàn thành mục tiêu nhanh chóng và trơn tru, nhưng họ cảm thấy hụt hẫng và bị chặn đứng bởi vì hệ thống/vận hành xuất hiện điểm nghẽn làm suy giảm mạnh '{y_name}'."
                conseq = "Khách hàng bỏ ngang quy trình ngay tại điểm đứt gãy, phát sinh khiếu nại và giảm mạnh tỷ lệ quay lại ở chu kỳ kế tiếp."
                qw = f"Rà soát ngay quy trình vận hành tại các mốc/nhóm suy giảm mạnh trên '{x_name}' và khắc phục lỗi kỹ thuật/tồn kho cục bộ."
                lt = "Tái thiết kế luồng trải nghiệm tự động hóa và thiết lập hệ thống cảnh báo rớt chỉ số theo thời gian thực."
            elif "Value" in theme:
                title = "Khoảng cách giữa kỳ vọng giá trị và trải nghiệm thực tế kéo dài"
                stmt = f"Khi khách hàng gắn bó qua nhiều chu kỳ hoặc phân khúc trên '{x_name}', họ muốn nhận được giá trị tương xứng với niềm tin đã bỏ ra, nhưng họ cảm thấy chán nản và giảm mức độ gắn kết bởi vì hiệu suất '{y_name}' bị xói mòn hoặc chênh lệch lớn giữa các nhóm."
                conseq = "Khách hàng âm thầm giảm tần suất sử dụng (Silent Churn) và dịch chuyển dần sang lựa chọn thay thế."
                qw = "Truyền thông minh bạch lại quyền lợi/giá trị cốt lõi cho nhóm khách hàng đang có dấu hiệu suy giảm hiệu suất."
                lt = "Tái cấu trúc gói giá trị (Value Proposition) và cá nhân hóa chính sách chăm sóc theo từng phân khúc khách hàng."
            elif "Emotional" in theme:
                title = "Tâm lý mất kiểm soát và rủi ro lệ thuộc quá mức vào một nhóm trọng điểm"
                stmt = f"Khi doanh nghiệp hoặc khách hàng tập trung dồn lực vào nhóm dẫn đầu của '{x_name}', họ muốn cảm thấy an toàn và được phục vụ trọn vẹn, nhưng họ dễ rơi vào trạng thái quá tải hoặc bất an bởi vì nguồn lực không được phân bổ cân bằng giữa các phân khúc."
                conseq = "Khi nhóm dẫn đầu gặp biến động hoặc quá tải phục vụ, trải nghiệm khách hàng sụt giảm dây chuyền và ảnh hưởng trực tiếp đến doanh thu."
                qw = "Ưu tiên bảo vệ chất lượng phục vụ cho nhóm trọng điểm đồng thời kích hoạt chiến dịch kích cầu nhẹ ở các nhóm kế cận."
                lt = "Đa dạng hóa danh mục sản phẩm/kênh tiếp cận để giảm rủi ro tập trung và nâng cao trải nghiệm đồng đều."
            else:
                title = "Sự mơ hồ thông tin & thiếu bối cảnh đối chiếu gây nhiễu quyết định"
                stmt = f"Khi người dùng hoặc nhà quản lý đánh giá hiệu quả qua chiều '{x_name}', họ muốn có bức tranh rõ ràng, minh bạch để ra quyết định tự tin, nhưng họ cảm thấy bối rối và do dự bởi vì dữ liệu/quy trình còn thiếu ngữ cảnh chuẩn hóa và mẫu số đủ lớn."
                conseq = "Khách hàng trì hoãn quyết định do thiếu thông tin rõ ràng, còn đội ngũ vận hành dễ đưa ra quyết định lệch hướng do ảo giác tỷ lệ %."
                qw = "Bổ sung hướng dẫn trực quan, làm rõ tiêu chí đo lường và mở rộng khung thời gian quan sát trước khi kết luận."
                lt = "Chuẩn hóa hệ thống thu thập dữ liệu hành vi đầu-cuối (End-to-End Tracking) và đơn giản hóa trải nghiệm người dùng."

            conf_level = (
                f"Cao (85%) — Được chứng minh bởi {len(iss_group)} bằng chứng định lượng rõ nét trên biểu đồ."
                if len(iss_group) >= 2
                else "Trung bình (74%) — Neo trên 1 bằng chứng định lượng rõ ràng, cần bổ sung thêm dữ liệu định tính."
            )

            insights_list.append({
                "id": f"Insight #{idx_i}",
                "title": title,
                "priority": prio,
                "friction_type": theme,
                "evidence": evidences,
                "statement": stmt,
                "behavioral_consequence": conseq,
                "quick_win": qw,
                "long_term": lt,
                "confidence": conf_level
            })

    top_ins = insights_list[0]
    exec_synthesis = (
        f"Từ {len(selected_charts)} biểu đồ được chọn và {len(all_issues)} vấn đề định lượng phát hiện được, "
        f"trạng thái trải nghiệm đang chịu áp lực lớn nhất ở cụm **{top_ins['title']}** ({top_ins['priority']}). "
        f"Nút thắt cốt lõi nằm ở nhóm ma sát **{top_ins['friction_type']}**, đòi hỏi vừa xoa dịu ngay điểm nghẽn vận hành vừa củng cố niềm tin dài hạn."
    )

    blind_spots = [
        "**Nhóm khách hàng im lặng (Silent Churners):** Số liệu biểu đồ phản ánh kết quả đầu ra nhưng chưa ghi nhận lý do rời bỏ của nhóm khách hàng ngừng tương tác mà không để lại phản hồi.",
        "**Thiếu dữ liệu nhân khẩu học & bối cảnh sử dụng (User Context):** Cần kết hợp thêm nhật ký thao tác (Event Logs) hoặc khảo sát nhanh tại điểm chạm để xác nhận 100% nguyên nhân tâm lý.",
        "**Độ trễ giữa nguyên nhân và kết quả:** Cần theo dõi dữ liệu theo chuỗi thời gian dài hơn để tách biệt yếu tố mùa vụ bên ngoài với lỗi nội tại."
    ]

    note_mode = (
        f"Python thuần (0 API Call — tự động kích hoạt do: {fallback_reason})"
        if fallback_reason else "Python thuần (0 API Call)"
    )
    return {
        "mode_used": note_mode,
        "is_fallback": True,
        "analyzed_chart_titles": [c.get("title", "") for c in selected_charts],
        "executive_synthesis": exec_synthesis,
        "insights": insights_list,
        "blind_spots": blind_spots,
        "generated_at": get_vn_now().strftime("%d/%m/%Y %H:%M:%S (GMT+7)")
    }

def run_customer_insights_pipeline(
    kpi_cards: list,
    selected_charts: list,
    python_issues_result: dict,
    dataset_label: str
) -> dict:
    """
    Ưu tiên gọi Gemini API với PRINCIPAL_INSIGHTS_INSTRUCTIONS.
    Nếu không có Key, hết lượt gọi hoặc gặp lỗi 503 -> Tự động chạy Python thuần (KHÔNG báo lỗi đỏ).
    """
    if not has_any_api_key():
        return generate_customer_insights_python_fallback(
            selected_charts, python_issues_result, dataset_label,
            fallback_reason="Chưa nhập API Key"
        )

    all_issues = python_issues_result.get("all_issues") or []
    chart_digest = [
        {
            "title": c.get("title", ""),
            "chart_type": c.get("chart_type", ""),
            "x_col": c.get("x_col", ""),
            "y_col": c.get("y_col", ""),
            "sample_rows": (c.get("records") or [])[:15]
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

Hãy phân tích theo đúng Quy trình tư duy 4 tầng và trả về DUY NHẤT một khối JSON hợp lệ (100% tiếng Việt có dấu chuẩn xác) theo cấu trúc sau:
```json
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
