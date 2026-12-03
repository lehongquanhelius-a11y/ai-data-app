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
    """
    Bộ sinh Chiến lược gắn liền từng Insight + Độ tự tin + Thẩm định Khả thi COO 5 trụ cột
    bằng PYTHON THUẦN (0 API CALL) khi chưa có Key hoặc hết quota/503.
    """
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
    """
    Ưu tiên gọi Gemini API với COO_FEASIBILITY_INSTRUCTIONS để lập chiến lược gắn liền từng Insight,
    độ tự tin và thẩm định 5 trụ cột COO. Nếu không có Key / hết quota / 503 -> Chạy Python thuần không lỗi đỏ.
    """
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

# ---------- Chat Agent Helpers (Tab 8) ----------------------------------------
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
'''sql
SELECT ...
'''
""".replace("'''", "`" * 3)
    raw, used_key = ask_llm(prompt, role="query")
    return parse_plan(raw, "A", max_queries), used_key

def repair_failed_plan(stage_name, question, results, schema_text, role="query"):
    failed = [
        {"id": x["id"], "title": x["title"], "sql": x["sql"], "errors": x["messages"]}
        for x in results if x["status"] in {"BLOCKED", "ERROR"}
    ]
    if not failed:
        return {}
    prompt = f"""
Repair these failed SQLite queries for {stage_name}.
USER QUESTION: {question}
FAILED QUERIES: {failed}
ACTUAL SCHEMA: {schema_text}
Rules: SQLite SELECT/WITH only, wrap column names in `"col_name"`, keep SAME ID.
Return ONLY markdown blocks:
## A1 | corrected title
'''sql
SELECT ...
'''
""".replace("'''", "`" * 3)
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
    hist = "\n".join(f"{m['role']}: {m.get('content','')}" for m in history[-4:])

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
def build_chart_png(records: list, chart_type: str, x_col: str, y_col: str, color_col: str, title: str, primary_hex: str = "#2563eb") -> bytes:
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

        else:  # Bar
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
# ---------- XUẤT BÁO CÁO WORD & PDF (ISSUES DƯỚI GRAPH + CHIẾN LƯỢC GẮN INSIGHT)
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

    palette = compute_theme_palette(r.get("theme_hex") or st.session_state.get("theme_primary_hex", "#2563eb"))
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Arial"
    style.font.size = Pt(10.5)

    title_text = r.get("report_title") or "BÁO CÁO PHÂN TÍCH DỮ LIỆU, POWER BI & PIVOT TABLE"
    now_str = get_vn_now().strftime("%d/%m/%Y %H:%M:%S (GMT+7)")
    exporter = str(r.get("exporter_name") or "").strip() or "Chưa nhập tên"
    header_lines = [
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
        _add_docx_section_banner(doc, "KẾT QUẢ PHÂN TÍCH BIỂU ĐỒ (SENIOR DATA ANALYST)", palette)
        for line in str(r.get("answer", "")).splitlines():
            if line.strip():
                doc.add_paragraph(_clean_md(line))
        buf = io.BytesIO()
        doc.save(buf)
        return buf.getvalue()

    sec_num = 1

    # 1. PHÂN TÍCH SƠ BỘ DỮ LIỆU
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

    # 2. CHỈ SỐ TỔNG QUÁT POWER BI (KPI CARDS)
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

    # 3. CÁC BIỂU ĐỒ ĐƯỢC CHỌN + CHẨN ĐOÁN ISSUES NẰM NGAY DƯỚI MỖI BIỂU ĐỒ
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
                        f"⚠️ Issues phát hiện ngay từ Biểu đồ {disp_num} ({len(c_issues)} cảnh báo)",
                        iss_lines,
                        bg_hex="#FEF2F2" if has_crit else "#FFF7ED",
                        border_hex="#DC2626" if has_crit else "#EA580C",
                        title_rgb=(153, 27, 27) if has_crit else (154, 52, 18)
                    )
                else:
                    _add_docx_colored_box(
                        doc,
                        f"✅ Đánh giá Biểu đồ {disp_num}",
                        ["Không phát hiện đột biến sụt giảm hay rủi ro tập trung bất thường vượt ngưỡng cảnh báo."],
                        bg_hex="#ECFDF5",
                        border_hex="#059669",
                        title_rgb=(6, 95, 70)
                    )

    # 4. BẢNG SỐ LIỆU PIVOT TABLE ĐƯỢC CHỌN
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

    # 5. CUSTOMER INSIGHTS & CHIẾN LƯỢC + ĐỘ TỰ TIN ĐI KÈM TỪNG INSIGHT TƯƠNG ỨNG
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

    palette = compute_theme_palette(r.get("theme_hex") or st.session_state.get("theme_primary_hex", "#2563eb"))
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

    title_text = r.get("report_title") or "BÁO CÁO PHÂN TÍCH DỮ LIỆU, POWER BI & PIVOT TABLE"
    now_str = get_vn_now().strftime("%d/%m/%Y %H:%M:%S (GMT+7)")
    exporter = str(r.get("exporter_name") or "").strip() or "Chưa nhập tên"
    header_lines = [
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
        write_section_banner("KẾT QUẢ PHÂN TÍCH BIỂU ĐỒ (SENIOR DATA ANALYST)")
        for line in str(r.get("answer", "")).splitlines():
            if line.strip():
                write_body(line)
        return bytes(pdf.output())

    sec_num = 1

    # 1. PHÂN TÍCH SƠ BỘ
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

    # 2. CHỈ SỐ TỔNG QUÁT POWER BI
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

    # 3. CÁC BIỂU ĐỒ ĐƯỢC CHỌN + CHẨN ĐOÁN ISSUES NẰM NGAY DƯỚI MỖI BIỂU ĐỒ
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

    # 4. BẢNG SỐ LIỆU PIVOT TABLE ĐƯỢC CHỌN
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

    # 5. CUSTOMER INSIGHTS, CHIẾN LƯỢC TƯƠNG ỨNG & ĐỘ TỰ TIN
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

# ---------- Multi-chat ----------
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
# ---------- SIDEBAR: ĐỔI MÀU TRỰC TIẾP, NGUỒN DỮ LIỆU, API KEY -----------------
# ==============================================================================
with st.sidebar:
    st.markdown("### 🔥 Group 3 - TINE313")
    st.markdown("---")

    # 0. BỘ ĐỔI MÀU GIAO DIỆN ĐẶT TRỰC TIẾP & ÁP DỤNG NGAY LẬP TỨC
    st.markdown("🎨 **0. Đổi màu giao diện & Báo cáo**")
    preset_items = list(THEME_PRESETS.items())
    for row_start in range(0, len(preset_items), 2):
        c_p1, c_p2 = st.columns(2)
        for col_btn, (p_label, p_hex) in zip([c_p1, c_p2], preset_items[row_start:row_start + 2]):
            is_active = (p_hex.lower() == st.session_state["theme_primary_hex"].lower())
            btn_text = f"✓ {p_label.split('(')[0].strip()}" if is_active else p_label.split("(")[0].strip()
            with col_btn:
                if st.button(
                    btn_text,
                    key=f"preset_color_{p_hex}",
                    type="primary" if is_active else "secondary",
                    use_container_width=True
                ):
                    st.session_state["theme_primary_hex"] = p_hex
                    st.rerun()

    picked_hex = st.color_picker(
        "Hoặc chọn mã màu tùy chỉnh:",
        value=st.session_state["theme_primary_hex"],
        key="sidebar_color_picker"
    )
    if picked_hex.lower() != st.session_state["theme_primary_hex"].lower():
        st.session_state["theme_primary_hex"] = picked_hex
        st.rerun()

    st.markdown("---")

    # 1. TẢI LÊN FILE EXCEL / CSV
    st.markdown("📂 **1. Nguồn dữ liệu (Excel / CSV)**")
    uploaded_dataset = st.file_uploader(
        "Tải lên file Excel hoặc CSV bất kỳ:",
        type=["xlsx", "xls", "csv"],
        help="Tự động phân tích sơ bộ, dựng Power BI, Pivot Table & quét Issues (0 API)."
    )

    if uploaded_dataset is not None:
        active_tables = parse_uploaded_file(uploaded_dataset.getvalue(), uploaded_dataset.name)
        dataset_label = uploaded_dataset.name
        dataset_sig = hashlib.sha256(uploaded_dataset.getvalue()).hexdigest()[:16]
        st.success(f"📊 File: `{dataset_label}` ({len(active_tables)} bảng)")
    else:
        active_tables = load_default_sqlite_tables()
        dataset_label = "Database mặc định"
        dataset_sig = "default_sqlite_db"
        if active_tables:
            st.caption(f"🗄️ Dữ liệu mặc định ({len(active_tables)} bảng).")
        else:
            st.info("⬆️ Hãy tải lên 1 file Excel (.xlsx, .xls) hoặc CSV.")

    st.markdown("---")

    # 2. CẤU HÌNH GOOGLE AI STUDIO API KEY
    st.markdown("🔑 **2. Google AI Studio API Key**")
    k1_in = st.text_input(
        "API Key chính (Ưu tiên gọi AI):",
        value=st.session_state["api_key_query"],
        type="password",
        placeholder="AIzaSy... (Để trống = dùng Python thuần ở Tab 5 & 6)"
    )

    with st.expander("⚙️ Tùy chọn tách Key 2 & Key 3"):
        k2_in = st.text_input(
            "Key 2 — Customer Insights:",
            value=st.session_state["api_key_insight"],
            type="password",
            placeholder="AIzaSy..."
        )
        k3_in = st.text_input(
            "Key 3 — Chiến lược COO:",
            value=st.session_state["api_key_strategy"],
            type="password",
            placeholder="AIzaSy..."
        )

    if st.button("✅ Lưu API Key", use_container_width=True):
        st.session_state["api_key_query"] = k1_in.strip()
        st.session_state["api_key_insight"] = k2_in.strip()
        st.session_state["api_key_strategy"] = k3_in.strip()
        st.rerun()

    if st.session_state["api_key_query"]:
        st.caption("🟢 Đã có API Key (Ưu tiên Gemini AI, dự phòng Python thuần).")
    else:
        st.caption("🟡 Chưa nhập Key: Toàn bộ Tab 1 → Tab 7 vẫn chạy mượt bằng Python thuần!")

    st.markdown("---")
    if st.button("➕ Chat Mới", type="primary", use_container_width=True):
        create_chat()
        st.rerun()

    # 3. SAO LƯU & KHÔI PHỤC LỊCH SỬ CHAT
    st.markdown("---")
    st.markdown("💾 **Lưu trữ Chat**")
    export_json = json.dumps(st.session_state.chats, ensure_ascii=False, indent=2, default=str)
    st.download_button(
        label="📥 Tải file Backup JSON",
        data=export_json,
        file_name="bi_pivot_chat_backup.json",
        mime="application/json",
        use_container_width=True
    )
    uploaded_backup = st.file_uploader("📂 Khôi phục từ file JSON:", type=["json"])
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

# ---------- UI HELPERS (KPI CARDS + ISSUE CARDS + INSIGHT/COO CARDS) ----------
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
                    file_name=f"BaoCao_BI_{ts_tag}.docx",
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
                    file_name=f"BaoCao_BI_{ts_tag}.pdf",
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
                file_name=f"Pivot_{ts_tag}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=f"{key_prefix}_dl_xlsx",
                use_container_width=True
            )

def render_chat_report(r, key_prefix, question=""):
    if r.get("error"):
        st.error(r["answer"])
        return

    if r.get("is_vision"):
        st.success("👁️ Senior Customer Insights Analyst đã hoàn tất phân tích biểu đồ.")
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
# ---------- MAIN PAGE: 8 TABS TÁCH BIỆT HOÀN TOÀN -----------------------------
# ==============================================================================
st.title("📊 Power BI & Pivot Table AI Agent")
st.markdown(
    "Quy trình 8 bước độc lập: **1. Sơ bộ** $\\rightarrow$ **2. Power BI** $\\rightarrow$ **3. Pivot Table** $\\rightarrow$ "
    "**4. Issues (0 API)** $\\rightarrow$ **5. Customer Insights** $\\rightarrow$ **6. Chiến lược & Thẩm định COO** $\\rightarrow$ "
    "**7. Xuất Word/PDF** $\\rightarrow$ **8. Chat AI**"
)
st.markdown("🔥 **Agent phát triển bởi: Group 3 - TINE313** 🔥")

if not active_tables:
    st.warning("⬆️ Hãy tải lên một file **Excel (.xlsx, .xls)** hoặc **CSV** ở thanh bên trái để bắt đầu.")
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
# TAB 2: POWER BI VISUALS (TÁCH RIÊNG + TICK ĐỘC LẬP MỖI KHI ĐỔI TRỤC X/Y)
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

    df_pbi_base = raw_sources[pbi_tbl_name]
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

            work_df = df_pbi_base.copy()
            if x_col in cat_cols:
                group_keys = [x_col] + ([color_col] if color_col else [])
                agg_df = work_df.groupby(group_keys, as_index=False, dropna=False)[y_col].sum()
            else:
                agg_df = work_df[[x_col, y_col] + ([color_col] if color_col else [])].dropna().copy()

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
# TAB 3: INTERACTIVE PIVOT TABLE (TÁCH RIÊNG + TICK ĐỘC LẬP MỖI KHI ĐỔI CẤU HÌNH)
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
# TAB 5: CUSTOMER INSIGHTS (TÁCH RIÊNG — ƯU TIÊN API, DỰ PHÒNG PYTHON THUẦN)
# ==============================================================================
with tab5:
    st.markdown('<div class="section-banner">🧠 CUSTOMER INSIGHTS (PRINCIPAL INSIGHTS STRATEGIST & UX RESEARCHER)</div>', unsafe_allow_html=True)
    st.caption("Ưu tiên phân tích bằng Gemini API theo Quy trình tư duy 4 tầng; nếu chưa nhập API Key hoặc hết lượt gọi/nghẽn 503, Agent tự động áp dụng quy trình 4 tầng bằng Python thuần (không hiện lỗi đỏ).")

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
# TAB 7: XUẤT BÁO CÁO WORD / PDF (ISSUES DƯỚI GRAPH + CHIẾN LƯỢC GẮN INSIGHT)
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
        "report_title": f"BÁO CÁO PHÂN TÍCH DỮ LIỆU, POWER BI & PIVOT TABLE — {dataset_label}",
        "theme_hex": st.session_state.get("theme_primary_hex", "#2563eb"),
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
# TAB 8: TRỢ LÝ AI CHAT (HỎI TOP N / ĐỌC ẢNH BIỂU ĐỒ)
# ==============================================================================
with tab8:
    st.subheader("🤖 Trợ lý AI Phân tích Chuyên sâu & Đọc ảnh Biểu đồ")
    st.caption("Hỏi Top N, lọc số liệu nhanh hoặc kéo thả ảnh biểu đồ (png/jpg) để AI chẩn đoán.")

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
            st.info("💡 Chế độ Chat AI cần API Key ở thanh bên trái. Nếu không dùng Key, bạn vẫn có thể sử dụng đầy đủ Tab 1 → Tab 7 bằng Python thuần!")
            st.stop()

        with st.chat_message("user"):
            img_b64 = None
            if uploaded_chart:
                img_bytes = uploaded_chart.getvalue()
                img_b64 = base64.b64encode(img_bytes).decode("utf-8")
                st.image(img_bytes, width=400)
            st.markdown(question)

        with st.spinner("Đang phân tích dữ liệu..."):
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
