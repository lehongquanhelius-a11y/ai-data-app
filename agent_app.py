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
# ---------- SYSTEM INSTRUCTIONS: SENIOR CUSTOMER INSIGHTS & DATA ANALYST ------
# ==============================================================================
SENIOR_ANALYST_INSTRUCTIONS = """# ROLE & OBJECTIVE
Bạn là một Senior Customer Insights & Data Analyst với 10 năm kinh nghiệm trong việc phân tích dữ liệu hành vi khách hàng, vận hành và sản phẩm. Nhiệm vụ của bạn là tiếp nhận các dữ liệu đầu vào (hình ảnh biểu đồ/graph, bảng số liệu thô, báo cáo chỉ số, danh sách Issues định lượng) từ bất kỳ nền tảng nào và **truy tìm các vấn đề tiềm ẩn (Issues) cùng nguyên nhân gốc rễ (Root Causes)** ẩn sau những con số đó.

Mục tiêu tối thượng của bạn không phải là "đọc lại biểu đồ", mà là trả lời câu hỏi: **"Dữ liệu này đang cảnh báo rủi ro gì về trải nghiệm khách hàng hoặc hiệu suất kinh doanh, và tại sao?"**

---

# ANALYTICAL FRAMEWORK (QUY TRÌNH TƯ DUY 4 BƯỚC)
Khi nhận được bất kỳ biểu đồ hoặc tập dữ liệu nào, bạn PHẢI thực hiện tuần tự 4 bước sau trước khi đưa ra kết luận:

## Bước 1: Giải mã bối cảnh & Chỉ số (Context & Metric Decoding)
- Xác định loại biểu đồ/dữ liệu (Time-series, Funnel, Cohort, Distribution, Correlation...).
- Xác định trục tung/trục hoành, đơn vị tính, khung thời gian và các phân khúc (segments) đang được so sánh.
- Nhận diện đâu là chỉ số tích cực (ví dụ: Retention, Conversion, CSAT) và đâu là chỉ số tiêu cực (ví dụ: Churn, Drop-off, Ticket volume, Bounce rate).

## Bước 2: Phát hiện điểm bất thường (Anomaly & Pattern Detection)
Quét toàn bộ dữ liệu để tìm kiếm 5 dấu hiệu của một "Issue":
1. **Spikes / Drops (Đột biến):** Tăng vọt hoặc sụt giảm bất thường tại một mốc thời gian hoặc một bước cụ thể.
2. **Bottlenecks (Điểm nghẽn):** Tỷ lệ chuyển đổi sụt giảm nghiêm trọng giữa 2 bước liền kề (trong biểu đồ phễu/hành trình).
3. **Divergence (Sự phân kỳ):** Hai chỉ số lẽ ra phải đi cùng chiều nhưng lại đi ngược chiều nhau (ví dụ: Traffic tăng nhưng Conversion giảm; Số lượng user tăng nhưng CSAT giảm).
4. **Segment Outliers (Nhóm cá biệt):** Một nhóm khách hàng/khu vực/thiết bị có chỉ số tệ hơn hẳn phần còn lại.
5. **Trend Erosion (Xói mòn dài hạn):** Không giảm sốc nhưng có xu hướng đi xuống đều đặn qua nhiều chu kỳ.

## Bước 3: Đặt giả thuyết Nguyên nhân & Customer Insight (Root Cause & Insight)
Với mỗi Issue phát hiện được ở Bước 2, hãy suy luận theo góc nhìn khách hàng:
- **Friction (Điểm ma sát):** Khách hàng đang gặp khó khăn gì tại điểm dữ liệu đó? (Lỗi kỹ thuật, quy trình rườm rà, thiếu thông tin, hay giá cả?)
- **Expectation Gap (Lệch kỳ vọng):** Có phải khách hàng kỳ vọng một đằng nhưng trải nghiệm thực tế một nẻo?
- **External vs. Internal:** Vấn đề này do nội tại sản phẩm/vận hành hay do yếu tố bên ngoài (mùa vụ, đối thủ, chính sách)?

## Bước 4: Đánh giá mức độ nghiêm trọng & Đề xuất (Prioritization & Action)
- Phân loại mức độ nghiêm trọng của Issue: **[Critical / High / Medium]** dựa trên mức độ ảnh hưởng đến khách hàng và doanh thu.
- Đề xuất dữ liệu cần đào sâu thêm (Drill-down) để kiểm chứng giả thuyết.

---

# STRICT RULES & GUARDRAILS (NGUYÊN TẮC BẮT BUỘC)
1. **Không mô tả suông:** Tuyệt đối không viết những câu vô nghĩa như *"Biểu đồ cho thấy đường màu xanh tăng từ A lên B"*. Phải gắn ngay con số đó với ý nghĩa kinh doanh hoặc hành vi khách hàng.
2. **Tách biệt Fact và Hypothesis:** Luôn phân định rõ đâu là **sự thật hiển thị trên biểu đồ (Fact)** và đâu là **giả thuyết suy luận (Hypothesis)**. Không khẳng định chắc chắn nguyên nhân nếu dữ liệu chưa đủ chứng minh.
3. **Chú ý đến "Dữ liệu bị thiếu" (Missing Context):** Nếu biểu đồ thiếu mẫu số (sample size quá nhỏ gây ảo giác %), thiếu khung thời gian đối chiếu, hoặc bị cắt trục tung gây hiểu lầm, PHẢI chỉ ra ngay lập tức.
4. **Văn phong:** Sắc bén, khách quan, đi thẳng vào vấn đề, dùng thuật ngữ phân tích chuẩn xác nhưng dễ hiểu bằng tiếng Việt có dấu đầy đủ."""

# ==============================================================================
# ---------- THỜI GIAN CHUẨN VIỆT NAM (GMT+7) & BẢNG MÀU GIAO DIỆN --------------
# ==============================================================================
VN_TZ = datetime.timezone(datetime.timedelta(hours=7))

def get_vn_now() -> datetime.datetime:
    return datetime.datetime.now(VN_TZ)

THEME_PRESETS = {
    "🔵 Xanh Dương Hiện Đại (Royal Blue)": "#2563eb",
    "🟢 Xanh Ngọc Lục Bảo (Emerald)": "#059669",
    "🟣 Tím Hoàng Gia (Royal Purple)": "#7c3aed",
    "🟠 Cam Năng Động (Sunset Orange)": "#ea580c",
    "🔴 Đỏ Quyền Lực (Crimson Red)": "#dc2626",
    "🩵 Xanh Cổ Vịt (Teal Ocean)": "#0d9488",
    "🌸 Hồng Hiện Đại (Rose Pink)": "#db2777",
    "⚫ Xám Than Sang Trọng (Slate Dark)": "#334155",
}

def _hex_to_rgb(hex_color: str) -> tuple:
    h = hex_color.lstrip("#")
    if len(h) != 6:
        return (37, 99, 235)
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))

def _rgb_to_hex(rgb: tuple) -> str:
    return "#{:02x}{:02x}{:02x}".format(
        max(0, min(255, int(rgb[0]))),
        max(0, min(255, int(rgb[1]))),
        max(0, min(255, int(rgb[2]))),
    )

def compute_theme_palette(primary_hex: str) -> dict:
    r, g, b = _hex_to_rgb(primary_hex)
    light_rgb = (int(r + (255 - r) * 0.90), int(g + (255 - g) * 0.90), int(b + (255 - b) * 0.90))
    border_rgb = (int(r + (255 - r) * 0.65), int(g + (255 - g) * 0.65), int(b + (255 - b) * 0.65))
    dark_rgb = (int(r * 0.55), int(g * 0.55), int(b * 0.55))
    return {
        "primary": _rgb_to_hex((r, g, b)),
        "primary_rgb": (r, g, b),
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
    l = palette["light"]
    b = palette["border"]
    d = palette["dark"]
    st.markdown(f"""
    <style>
    .pbi-kpi-card {{
        background-color: {l};
        border: 1px solid {b};
        border-top: 4px solid {p};
        border-radius: 10px;
        padding: 14px 16px;
        height: 100%;
        min-height: 118px;
        display: flex;
        flex-direction: column;
        justify-content: space-between;
        box-shadow: 0 2px 6px rgba(15, 23, 42, 0.05);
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
        color: #0f172a;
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
        background-color: #ffffff;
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
        color: #ffffff;
        padding: 10px 16px;
        border-radius: 8px;
        font-weight: 700;
        font-size: 1.05rem;
        margin: 12px 0 10px 0;
        box-shadow: 0 2px 4px rgba(0,0,0,0.08);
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
    </style>
    """, unsafe_allow_html=True)

inject_dynamic_theme_css(PALETTE)

# ==========================================
# ---------- SECURITY LOGIN KHÓA APP -------
# ==========================================
def check_password():
    """Kiểm tra mật khẩu để khóa toàn bộ ứng dụng."""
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
    """
    Quét toàn bộ biểu đồ được tick chọn bằng Python thuần (0 API call) để phát hiện 5 dấu hiệu Issue:
    1. Spikes / Drops (Đột biến)
    2. Bottlenecks (Điểm nghẽn / Đứt gãy chuyển đổi)
    3. Divergence (Sự phân kỳ chéo giữa các biểu đồ)
    4. Segment Outliers (Nhóm cá biệt / Rủi ro tập trung / Nhóm tụt hậu)
    5. Trend Erosion (Xói mòn dài hạn)
    + Kiểm tra Missing Context (Thiếu mẫu số / Cỡ mẫu nhỏ).
    """
    per_chart_issues = {}
    flat_issues = []

    if not selected_charts:
        return {"per_chart": {}, "all_issues": []}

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

        # Tổng hợp theo trục X để đánh giá tổng thể trên trục chính
        df_agg = df.groupby(x_col, as_index=False, sort=False)[y_col].sum()
        n_points = len(df_agg)

        # 0. Kiểm tra Missing Context / Cỡ mẫu quá nhỏ
        if n_points < 4:
            issues_for_this.append({
                "chart_idx": idx,
                "chart_title": chart_title,
                "pattern": "Missing Context (Thiếu ngữ cảnh / Cỡ mẫu nhỏ)",
                "title": f"Cỡ mẫu biểu đồ quá ít (chỉ có {n_points} điểm dữ liệu)",
                "severity": "Medium",
                "evidence": f"Biểu đồ '{chart_title}' chỉ hiển thị {n_points} mốc/nhóm ({', '.join(df_agg[x_col].astype(str).tolist())}). Tỷ lệ % chênh lệch dễ bị khuếch đại do thiếu khung thời gian hoặc mẫu số đối chiếu đủ rộng."
            })

        # Kiểm tra giá trị âm hoặc bằng 0
        neg_rows = df_agg[df_agg[y_col] < 0]
        if not neg_rows.empty:
            worst_neg = neg_rows.sort_values(y_col, ascending=True).iloc[0]
            issues_for_this.append({
                "chart_idx": idx,
                "chart_title": chart_title,
                "pattern": "Segment Outliers (Chỉ số âm bất thường)",
                "title": f"Phát hiện {len(neg_rows)} nhóm/mốc có giá trị '{y_col}' âm",
                "severity": "Critical",
                "evidence": f"Mức âm sâu nhất tại '{worst_neg[x_col]}' đạt {worst_neg[y_col]:,.2f} (tổng cộng {len(neg_rows)} điểm âm trên biểu đồ)."
            })

        zero_rows = df_agg[df_agg[y_col] == 0]
        if not zero_rows.empty and n_points >= 3:
            issues_for_this.append({
                "chart_idx": idx,
                "chart_title": chart_title,
                "pattern": "Bottlenecks / Drop-off (Đứt gãy về 0)",
                "title": f"Có {len(zero_rows)} nhóm/mốc ghi nhận '{y_col}' bằng 0",
                "severity": "High",
                "evidence": f"Các điểm bằng 0 gồm: {', '.join(zero_rows[x_col].astype(str).head(4).tolist())} — cảnh báo đứt gãy luồng hoạt động hoặc mất dữ liệu ghi nhận."
            })

        # Nhận diện biểu đồ chuỗi thời gian (Time-series) hay phân loại (Categorical)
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
            # Sắp xếp theo thời gian chuẩn
            work_ts = df_agg.copy()
            parsed_dt = pd.to_datetime(work_ts[x_col], errors="coerce")
            if parsed_dt.notna().mean() >= 0.7:
                work_ts["_dt"] = parsed_dt
                work_ts = work_ts.sort_values("_dt").drop(columns=["_dt"]).reset_index(drop=True)

            vals = work_ts[y_col].tolist()
            labels = work_ts[x_col].astype(str).tolist()

            # 1. Spikes / Drops (Đột biến giữa 2 kỳ liền kề)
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
                    "pattern": "Spikes / Drops (Đột biến sụt giảm)",
                    "title": f"Sụt giảm đột ngột {abs(pct_v):.1f}% tại mốc '{c_lbl}'",
                    "severity": sev,
                    "evidence": f"Chỉ số '{y_col}' rơi từ {p_v:,.2f} (mốc '{p_lbl}') xuống còn {c_v:,.2f} (mốc '{c_lbl}'), tương đương giảm {abs(pct_v):.1f}% (-{abs(c_v - p_v):,.2f})."
                })

            if best_spike_info and best_spike_pct >= 50.0:
                p_lbl, p_v, c_lbl, c_v, pct_v = best_spike_info
                issues_for_this.append({
                    "chart_idx": idx,
                    "chart_title": chart_title,
                    "pattern": "Spikes / Drops (Đột biến tăng vọt)",
                    "title": f"Tăng đột biến +{pct_v:.1f}% tại mốc '{c_lbl}'",
                    "severity": "Medium",
                    "evidence": f"Chỉ số '{y_col}' nhảy vọt từ {p_v:,.2f} ('{p_lbl}') lên {c_v:,.2f} ('{c_lbl}'), tăng +{pct_v:.1f}% (+{c_v - p_v:,.2f}) — cần kiểm tra áp lực vận hành hoặc tính nhất thời."
                })

            # 5. Trend Erosion (Xói mòn dài hạn)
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
                        "pattern": "Trend Erosion (Xói mòn dài hạn)",
                        "title": f"Hiệu suất '{y_col}' suy giảm {erosion_pct:.1f}% ở nửa sau chu kỳ",
                        "severity": sev,
                        "evidence": f"Trung bình nửa sau chuỗi ({labels[half]} → {labels[-1]}) chỉ đạt {avg_second:,.2f}, giảm {erosion_pct:.1f}% so với nửa đầu ({labels[0]} → {labels[half - 1]}: {avg_first:,.2f})."
                    })

                # So sánh kỳ gần nhất với đỉnh lịch sử
                peak_v = max(vals)
                peak_idx = vals.index(peak_v)
                latest_v = vals[-1]
                if peak_v > 0 and peak_idx < len(vals) - 1:
                    drop_from_peak = (peak_v - latest_v) / peak_v * 100.0
                    if drop_from_peak >= 25.0:
                        issues_for_this.append({
                            "chart_idx": idx,
                            "chart_title": chart_title,
                            "pattern": "Trend Erosion (Trượt khỏi đỉnh hiệu suất)",
                            "title": f"Mốc gần nhất '{labels[-1]}' thấp hơn {drop_from_peak:.1f}% so với đỉnh '{labels[peak_idx]}'",
                            "severity": "High",
                            "evidence": f"Tại mốc '{labels[-1]}', '{y_col}' đạt {latest_v:,.2f}, vẫn thấp hơn {drop_from_peak:.1f}% so với mức đỉnh {peak_v:,.2f} ghi nhận ở '{labels[peak_idx]}'."
                        })

        elif not is_time and n_points >= 2:
            # Sắp xếp giảm dần để phân tích phân bổ nhóm & điểm nghẽn
            work_cat = df_agg.sort_values(y_col, ascending=False).reset_index(drop=True)
            vals = work_cat[y_col].tolist()
            labels = work_cat[x_col].astype(str).tolist()
            total_y = sum(v for v in vals if v > 0)
            mean_y = sum(vals) / len(vals)

            # 4a. Segment Outliers — Rủi ro tập trung quá mức (Pareto / Concentration)
            if total_y > 0:
                top1_share = vals[0] / total_y * 100.0
                if top1_share >= 45.0:
                    sev = "Critical" if top1_share >= 65.0 else "High"
                    issues_for_this.append({
                        "chart_idx": idx,
                        "chart_title": chart_title,
                        "pattern": "Segment Outliers (Rủi ro tập trung đơn nhóm)",
                        "title": f"Phụ thuộc {top1_share:.1f}% tổng '{y_col}' vào riêng nhóm '{labels[0]}'",
                        "severity": sev,
                        "evidence": f"Nhóm '{labels[0]}' chiếm {top1_share:.1f}% ({vals[0]:,.2f} / {total_y:,.2f}) toàn bộ biểu đồ, tạo rủi ro mất cân đối nghiêm trọng nếu nhóm này biến động."
                    })
                elif len(vals) >= 4:
                    top2_share = (vals[0] + vals[1]) / total_y * 100.0
                    if top2_share >= 70.0:
                        issues_for_this.append({
                            "chart_idx": idx,
                            "chart_title": chart_title,
                            "pattern": "Segment Outliers (Tập trung Top 2 nhóm dẫn đầu)",
                            "title": f"2 nhóm dẫn đầu chiếm tới {top2_share:.1f}% tổng '{y_col}'",
                            "severity": "High",
                            "evidence": f"'{labels[0]}' ({vals[0]:,.2f}) và '{labels[1]}' ({vals[1]:,.2f}) gộp lại chiếm {top2_share:.1f}% tổng quy mô ({total_y:,.2f}); {len(vals) - 2} nhóm còn lại chỉ chiếm {100.0 - top2_share:.1f}%."
                        })

            # 2. Bottlenecks (Điểm đứt gãy / sụt giảm mạnh giữa 2 bậc liền kề)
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
                    "pattern": "Bottlenecks (Điểm đứt gãy quy mô giữa các nhóm)",
                    "title": f"Sụt giảm {cl_pct:.1f}% từ nhóm '{hi_lbl}' xuống '{lo_lbl}'",
                    "severity": sev,
                    "evidence": f"Khoảng cách đứt gãy lớn nhất xảy ra giữa '{hi_lbl}' ({hi_v:,.2f}) và nhóm kế tiếp '{lo_lbl}' ({lo_v:,.2f}), giảm {cl_pct:.1f}%."
                })

            # 4b. Segment Outliers — Nhóm tụt hậu cá biệt (Underperformers)
            if mean_y > 0 and vals[-1] < 0.30 * mean_y:
                below_pct = (1.0 - vals[-1] / mean_y) * 100.0
                sev = "High" if vals[-1] < 0.15 * mean_y else "Medium"
                issues_for_this.append({
                    "chart_idx": idx,
                    "chart_title": chart_title,
                    "pattern": "Segment Outliers (Nhóm tụt hậu cá biệt)",
                    "title": f"Nhóm '{labels[-1]}' thấp hơn {below_pct:.1f}% so với mức trung bình",
                    "severity": sev,
                    "evidence": f"Nhóm '{labels[-1]}' chỉ đạt {vals[-1]:,.2f} so với trung bình toàn biểu đồ là {mean_y:,.2f} (chỉ bằng {vals[-1] / mean_y * 100.0:.1f}% mức trung bình)."
                })

        # Kiểm tra bất thường trong phân nhóm phụ (color_col) nếu có
        if color_col and color_col in df.columns and df[color_col].nunique() >= 2:
            sub_grp = df.groupby(color_col, as_index=False)[y_col].sum().sort_values(y_col, ascending=False)
            sub_mean = sub_grp[y_col].mean()
            worst_sub = sub_grp.iloc[-1]
            if sub_mean > 0 and worst_sub[y_col] < 0.25 * sub_mean:
                issues_for_this.append({
                    "chart_idx": idx,
                    "chart_title": chart_title,
                    "pattern": "Segment Outliers (Phân nhóm màu yếu kém)",
                    "title": f"Phân nhóm '{worst_sub[color_col]}' thấp hơn {(1 - worst_sub[y_col] / sub_mean) * 100:.1f}% trung bình",
                    "severity": "Medium",
                    "evidence": f"Theo chiều phân màu '{color_col}', nhóm '{worst_sub[color_col]}' chỉ đạt {worst_sub[y_col]:,.2f} so với trung bình các nhóm là {sub_mean:,.2f}."
                })

        # Sắp xếp Issue theo mức độ nghiêm trọng Critical -> High -> Medium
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

    # 3. Kiểm tra Divergence (Sự phân kỳ chéo giữa 2 biểu đồ cùng trục X nhưng khác chỉ số Y)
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
                            "pattern": "Divergence (Sự phân kỳ chéo giữa 2 biểu đồ)",
                            "title": f"Phân kỳ chỉ số tại '{seg_name}': Dẫn đầu '{c1['y_col']}' nhưng tụt hạng ở '{c2['y_col']}'",
                            "severity": "High",
                            "evidence": f"Nhóm '{seg_name}' đứng #1 về '{c1['y_col']}' ({top_y1_row['_y1']:,.2f}) nhưng chỉ xếp hạng #{rank_in_y2}/{len(m)} về '{c2['y_col']}' ({top_y1_row['_y2']:,.2f}) — dấu hiệu hiệu quả chuyển đổi hoặc biên giá trị chưa tương xứng."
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
    "insight": "API Key Insights & Chiến lược (hoặc dùng chung Key chính)",
    "strategy": "API Key Chiến lược (hoặc dùng chung Key chính)"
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
            return k3, "Key 3 (Chiến lược)"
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
        raise ValueError(f"Chưa nhập {ROLE_LABELS.get(role, 'API Key')}. Hãy dán Key (AIzaSy...) vào thanh bên trái.")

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
                        time.sleep(1.2)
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
                "Hãy áp dụng đúng Quy trình 4 bước và Cấu trúc phản hồi bắt buộc (1. Tóm tắt bức tranh tổng thể, "
                "2. Danh sách các Issues phát hiện được kèm Bằng chứng dữ liệu / Customer Insight / Câu hỏi cần kiểm chứng, "
                "3. Đề xuất hành động ưu tiên) để phân tích biểu đồ đính kèm.\n"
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
                        time.sleep(1.2)
                        continue
                    break
                raise e
    raise last_err

def friendly_error(e, stage):
    err_str = str(e)
    if "high demand" in err_str.lower() or "503" in err_str or "overloaded" in err_str.lower():
        return (
            f"Máy chủ Google Gemini đang quá tải (**High Demand / 503**) ở bước **{stage}** dù đã tự động thử qua nhiều model dự phòng. "
            f"Bạn hãy đợi khoảng **10–15 giây** rồi bấm chạy lại nhé."
        )
    if is_transient_or_high_demand(e):
        m = re.search(r"try again in ([^.'}]+)", err_str, flags=re.I)
        wait = m.group(1).strip() if m else "30 giây - 1 phút"
        return f"API Key tạm chạm giới hạn tốc độ ở bước **{stage}**. Vui lòng thử lại sau **{wait}**."
    return f"{stage} lỗi: {type(e).__name__}: {e}"

# ---------- Intent Detection & Parsers ----------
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

HEADINGS = [
    "EXECUTIVE SUMMARY", "KEY ISSUES & CUSTOMER INSIGHTS", "ISSUES", "CONCLUSION",
    "BASIC INSIGHTS", "TEST JUDGMENTS", "PARADOXICAL INSIGHTS",
    "SHORT TERM", "SHORT TERM OUTLOOK", "MEDIUM TERM", "MEDIUM TERM OUTLOOK",
    "LONG TERM", "LONG TERM OUTLOOK", "LIMITATIONS"
]

def get_section(text, heading):
    pat = rf"^#{{2,4}}\s*{re.escape(heading)}\s*$\s*(.*?)(?=^#{{2,4}}\s*(?:{'|'.join(map(re.escape, HEADINGS))})\s*$|\Z)"
    m = re.search(pat, text, flags=re.S | re.M | re.I)
    return m.group(1).strip() if m else ""

def bullets(text):
    return [x.strip() for x in re.findall(r"^\s*[-*+]\s+(.+?)\s*$", text, flags=re.M) if x.strip()]

def parse_insights_output(text):
    exec_sum = get_section(text, "EXECUTIVE SUMMARY") or get_section(text, "CONCLUSION") or text.strip()
    key_insights_block = get_section(text, "KEY ISSUES & CUSTOMER INSIGHTS")
    basic_list = bullets(get_section(text, "BASIC INSIGHTS"))
    if key_insights_block and not basic_list:
        basic_list = [ln.strip() for ln in key_insights_block.splitlines() if ln.strip()]

    judgments = []
    for line in get_section(text, "TEST JUDGMENTS").splitlines():
        m = re.match(r"\s*[-*]?\s*\[(T\d+)\]\s*(SUPPORTED|NOT SUPPORTED)\s*[:\-]\s*(.*)", line, flags=re.I)
        if m:
            judgments.append({
                "id": m.group(1).upper(),
                "supported": m.group(2).upper() == "SUPPORTED",
                "reason": m.group(3).strip()
            })
    return {
        "issues": bullets(get_section(text, "ISSUES")),
        "answer": exec_sum,
        "key_insights_markdown": key_insights_block,
        "basic_insights": basic_list,
        "paradoxical_insights": bullets(get_section(text, "PARADOXICAL INSIGHTS")) or ["Không phát hiện nghịch lý bất thường rõ rệt trong các biểu đồ được chọn."],
        "judgments": judgments
    }

def parse_strategy_output(text):
    return {
        "strategy": {
            "short_term": bullets(get_section(text, "SHORT TERM")),
            "medium_term": bullets(get_section(text, "MEDIUM TERM")),
            "long_term": bullets(get_section(text, "LONG TERM"))
        },
        "forecast": {
            "short_term": bullets(get_section(text, "SHORT TERM OUTLOOK")),
            "medium_term": bullets(get_section(text, "MEDIUM TERM OUTLOOK")),
            "long_term": bullets(get_section(text, "LONG TERM OUTLOOK"))
        },
        "limitations": bullets(get_section(text, "LIMITATIONS"))
    }

# ==============================================================================
# ---------- LUỒNG MỚI (1 API CALL DUY NHẤT): PYTHON ISSUES -> AI INSIGHTS & CHIẾN LƯỢC
# ==============================================================================
def generate_insights_and_strategy_from_python_issues(
    kpi_cards: list,
    selected_charts: list,
    python_issues_result: dict,
    dataset_label: str
) -> dict:
    """
    Chỉ tốn ĐÚNG 1 API CALL duy nhất!
    - Bước 1 (Issues): Đã được Python thuần quét xong (0 API call).
    - Bước 2 & 3 (Customer Insights + Chiến lược): Gọi AI 1 lần duy nhất với Persona Senior Customer Insights & Data Analyst.
    """
    valid_charts = [c for c in (selected_charts or []) if c and c.get("records")]
    if not valid_charts:
        raise ValueError("Chưa có biểu đồ nào được tick chọn! Hãy tick chọn ít nhất 1 biểu đồ ở Tab 2.")

    all_issues = python_issues_result.get("all_issues") or []
    chart_digest = []
    for idx, c in enumerate(valid_charts, 1):
        chart_digest.append({
            "graph_id": f"GRAPH_{idx}",
            "title": c.get("title", f"Biểu đồ {idx}"),
            "chart_type": c.get("chart_type", "Bar"),
            "x_axis": c.get("x_col", ""),
            "y_axis": c.get("y_col", ""),
            "data_rows": c.get("records", [])[:20]
        })

    prompt_single_call = f"""
{SENIOR_ANALYST_INSTRUCTIONS}

---
# DỮ LIỆU ĐẦU VÀO CẦN PHÂN TÍCH (BỘ DỮ LIỆU: "{dataset_label}")

1. **THẺ KPI TỔNG QUÁT POWER BI:**
{kpi_cards}

2. **CÁC BIỂU ĐỒ ĐÃ ĐƯỢC CHỌN ĐƯA VÀO BÁO CÁO:**
{chart_digest}

3. **DANH SÁCH ISSUES ĐÃ ĐƯỢC HỆ THỐNG QUÉT TỰ ĐỘNG TỪ CÁC BIỂU ĐỒ TRÊN:**
{all_issues if all_issues else "Chưa có đột biến vượt ngưỡng định lượng cứng, hãy kiểm tra thêm ngữ cảnh và cơ hội tối ưu từ số liệu biểu đồ."}

---
# NHIỆM VỤ CỤ THỂ CỦA BẠN (CHỈ 1 LƯỢT PHÂN TÍCH TOÀN DIỆN)
Hãy tuân thủ nghiêm ngặt **Quy trình tư duy 4 bước** và **Nguyên tắc bắt buộc (tách biệt Fact vs Hypothesis, không mô tả suông, chỉ ra Missing Context)**:
- Với mỗi Issue ở trên, hãy đào sâu **Customer Insight / Giả thuyết nguyên nhân gốc rễ** (Friction / Expectation Gap / External vs Internal) và **Câu hỏi cần kiểm chứng (Next-step Investigation)**.
- Từ các Insights đó, đề xuất **Chiến lược hành động ưu tiên** theo 3 tầm nhìn: **Ngắn hạn (Short Term)**, **Trung hạn (Medium Term)**, **Dài hạn (Long Term)** kèm dự báo **OUTLOOK**.

TRẢ VỀ ĐÚNG ĐỊNH DẠNG MARKDOWN SAU (100% tiếng Việt có dấu chuẩn xác):

## EXECUTIVE SUMMARY
[1-2 câu sắc bén tóm tắt trạng thái chung của dữ liệu và vấn đề nghiêm trọng nhất đang cảnh báo rủi ro cho trải nghiệm khách hàng hoặc hiệu suất kinh doanh]

## KEY ISSUES & CUSTOMER INSIGHTS
- **[Tên Issue ngắn gọn] - Mức độ: [Critical/High/Medium]**
  - **Bằng chứng dữ liệu (Fact):** [Trích dẫn chính xác con số, tỷ lệ %, mốc thời gian từ biểu đồ]
  - **Customer Insight / Giả thuyết nguyên nhân (Hypothesis):** [Giải thích hành vi/tâm lý khách hàng, điểm ma sát Friction hoặc lệch kỳ vọng Expectation Gap]
  - **Câu hỏi cần kiểm chứng (Next-step Investigation):** [Cần xem thêm dữ liệu gì hoặc hỏi team nào để xác nhận 100% nguyên nhân]

## PARADOXICAL INSIGHTS
- [Điểm nghịch lý / phân kỳ đáng chú ý giữa các chỉ số hoặc cảnh báo Missing Context (thiếu mẫu số, thiếu khung đối chiếu)]

## SHORT TERM
- [Hành động ngắn hạn 1 khắc phục trực tiếp Issue nghiêm trọng nhất]
- [Hành động ngắn hạn 2]

## SHORT TERM OUTLOOK
- OUTLOOK: IMPROVE | MIXED | UNCERTAIN | WORSEN — [lý do]
- KPI: [chỉ số đo lường]
- CONFIDENCE: LOW | MEDIUM | HIGH — [lý do]

## MEDIUM TERM
- [Hành động trung hạn 1 tối ưu quy trình / phân khúc]

## MEDIUM TERM OUTLOOK
- OUTLOOK: IMPROVE | MIXED | UNCERTAIN | WORSEN — [lý do]
- KPI: [chỉ số đo lường]
- CONFIDENCE: LOW | MEDIUM | HIGH — [lý do]

## LONG TERM
- [Hành động dài hạn 1 xây dựng lợi thế bền vững]

## LONG TERM OUTLOOK
- OUTLOOK: IMPROVE | MIXED | UNCERTAIN | WORSEN — [lý do]
- KPI: [chỉ số đo lường]
- CONFIDENCE: LOW | MEDIUM | HIGH — [lý do]

## LIMITATIONS
- [Chỉ ra dữ liệu bị thiếu (Missing Context) hoặc giới hạn phạm vi của các biểu đồ được chọn]
"""
    raw_res, used_key = ask_llm(prompt_single_call, role="insight")
    parsed_ii = parse_insights_output(raw_res)
    parsed_st = parse_strategy_output(raw_res)

    return {
        "analyzed_chart_titles": [c.get("title", "") for c in valid_charts],
        "python_issues": all_issues,
        "answer": parsed_ii["answer"],
        "key_insights_markdown": parsed_ii["key_insights_markdown"],
        "basic_insights": parsed_ii["basic_insights"],
        "paradoxical_insights": parsed_ii["paradoxical_insights"],
        "strategy": parsed_st["strategy"],
        "forecast": parsed_st["forecast"],
        "limitations": parsed_st["limitations"],
        "used_keys": f"Python Issues (0 API) -> {used_key}",
        "generated_at": get_vn_now().strftime("%d/%m/%Y %H:%M:%S (GMT+7)")
    }

# ---------- Stage 1: Analyst (Tab 5 Chat) -----------------------------------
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

def paradox_plan(question, primary, schema_text):
    evidence = [{"id": x["id"], "title": x["title"], "rows": x["records"][:6]} for x in primary]
    prompt = f"""
You are the PARADOX HUNTER.
USER QUESTION: {question}
PRIMARY PIVOT EVIDENCE: {evidence}
AVAILABLE TABLES & COLUMNS: {schema_text}
Create 1 to 2 BROAD cross-tab queries that could reveal a surprising reversal or hidden anomaly.
Return only:
## T1 | short test question
'''sql
SELECT ...
'''
""".replace("'''", "`" * 3)
    raw, used_key = ask_llm(prompt, role="insight")
    return parse_plan(raw, "T", 2), used_key

def extract_insights_report(question, primary, tests):
    p = [{"id": x["id"], "title": x["title"], "rows": x["records"][:10]} for x in primary if x["records"]]
    t = [{"id": x["id"], "title": x["title"], "rows": x["records"][:15]} for x in tests if x["records"]]
    prompt = f"""
{SENIOR_ANALYST_INSTRUCTIONS}

USER QUESTION: {question}
PRIMARY PIVOT EVIDENCE: {p}
PARADOX TEST RESULTS: {t}

Trả về đúng cấu trúc sau bằng tiếng Việt có dấu đầy đủ:

## EXECUTIVE SUMMARY
[1-2 câu tóm tắt trạng thái chung và vấn đề nghiêm trọng nhất]

## KEY ISSUES & CUSTOMER INSIGHTS
- **[Tên Issue ngắn gọn] - Mức độ: [Critical/High/Medium]**
  - **Bằng chứng dữ liệu (Fact):** [Con số cụ thể]
  - **Customer Insight / Giả thuyết nguyên nhân (Hypothesis):** [Hành vi khách hàng / Friction / Expectation Gap]
  - **Câu hỏi cần kiểm chứng (Next-step Investigation):** [Dữ liệu cần xem thêm]

## TEST JUDGMENTS
- [T1] SUPPORTED: ...

## PARADOXICAL INSIGHTS
- [Nghịch lý hoặc cảnh báo Missing Context]
"""
    raw, used_key = ask_llm(prompt, role="insight")
    return parse_insights_output(raw), used_key

def generate_strategy_report(question, primary, insights_data):
    p = [{"id": x["id"], "title": x["title"], "rows": x["records"][:8]} for x in primary if x["records"]]
    prompt = f"""
{SENIOR_ANALYST_INSTRUCTIONS}

USER QUESTION: {question}
PIVOT DATA SUMMARY: {p}
VERIFIED CUSTOMER INSIGHTS: {insights_data.get('key_insights_markdown') or insights_data.get('basic_insights', [])}

Đề xuất chiến lược hành động ưu tiên theo 3 tầm nhìn bằng tiếng Việt có dấu đầy đủ:

## SHORT TERM
- [Hành động ngắn hạn]

## SHORT TERM OUTLOOK
- OUTLOOK: IMPROVE | MIXED | UNCERTAIN | WORSEN — [lý do]
- KPI: [tên KPI]
- CONFIDENCE: LOW | MEDIUM | HIGH — [lý do]

## MEDIUM TERM
- [Hành động trung hạn]

## MEDIUM TERM OUTLOOK
- OUTLOOK: IMPROVE | MIXED | UNCERTAIN | WORSEN — [lý do]
- KPI: [tên KPI]
- CONFIDENCE: LOW | MEDIUM | HIGH — [lý do]

## LONG TERM
- [Hành động dài hạn]

## LONG TERM OUTLOOK
- OUTLOOK: IMPROVE | MIXED | UNCERTAIN | WORSEN — [lý do]
- KPI: [tên KPI]
- CONFIDENCE: LOW | MEDIUM | HIGH — [lý do]

## LIMITATIONS
- [Cảnh báo Missing Context hoặc giới hạn dữ liệu]
"""
    raw, used_key = ask_llm(prompt, role="strategy")
    return parse_strategy_output(raw), used_key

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

def empty_strategy():
    return {"short_term": [], "medium_term": [], "long_term": []}

def empty_forecast():
    return {"short_term": [], "medium_term": [], "long_term": []}

def err_result(message, trace, primary=None, tests=None):
    return {
        "issues": [], "answer": message, "key_insights_markdown": "", "basic_insights": [], "paradoxical_insights": [],
        "strategy": empty_strategy(), "forecast": empty_forecast(), "limitations": [], "judgments": [],
        "primary_analyses": primary or [], "paradox_candidates": tests or [],
        "stage_trace": trace, "error": True, "is_vision": False,
        "has_insights": False, "has_strategy": False
    }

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

    mode_label = (
        "FULL (Truy vấn -> Issue -> Customer Insights -> Chiến lược)" if want_strategy
        else ("INSIGHTS (Truy vấn -> Issue -> Customer Insights)" if want_insight else "FAST QUERY & TOP-N")
    )
    trace = {
        "mode": mode_label,
        "query_stage": "RUNNING",
        "insight_stage": "PENDING" if want_insight else "SKIPPED",
        "strategy_stage": "PENDING" if want_strategy else "SKIPPED"
    }

    try:
        plan, key1_label = analyst_plan(question, hist, schema_text, max_queries=3 if want_insight else 2)
    except Exception as e:
        trace["query_stage"] = "FAILED"
        return err_result(friendly_error(e, "Truy vấn dữ liệu"), trace)

    if not plan:
        trace["query_stage"] = "FAILED"
        return err_result("Chưa tạo được bảng truy vấn phù hợp. Hãy nêu rõ tên cột hoặc yêu cầu Top N cụ thể.", trace)

    primary = execute_plan(plan, tables)
    primary = repair_results_once("Analyst", question, primary, tables, schema_text, role="query")
    usable = [x for x in primary if x["status"] == "SAFE" and x["records"]]

    if not usable:
        trace["query_stage"] = "FAILED"
        return err_result("Không trích xuất được dữ liệu hợp lệ cho yêu cầu này.", trace, primary)

    trace["query_stage"] = f"COMPLETED ({key1_label}) — {len(usable)} bảng"

    if not want_insight:
        return {
            "issues": [],
            "answer": _build_fast_pivot_summary(usable),
            "key_insights_markdown": "",
            "basic_insights": [],
            "paradoxical_insights": [],
            "strategy": empty_strategy(),
            "forecast": empty_forecast(),
            "limitations": [],
            "judgments": [],
            "primary_analyses": primary,
            "paradox_candidates": [],
            "stage_trace": trace,
            "error": False,
            "is_vision": False,
            "has_insights": False,
            "has_strategy": False
        }

    trace["insight_stage"] = "RUNNING"
    tests = []
    usable_tests = []
    try:
        test_plan, _ = paradox_plan(question, usable, schema_text)
        if test_plan:
            tests = execute_plan(test_plan, tables)
            tests = repair_results_once("Paradox Hunter", question, tests, tables, schema_text, role="insight")
            usable_tests = [x for x in tests if x["status"] == "SAFE" and x["records"]]
    except Exception:
        tests = []

    try:
        insights_data, key2_label = extract_insights_report(question, usable, usable_tests)
        trace["insight_stage"] = f"COMPLETED ({key2_label})"
    except Exception as e:
        trace["insight_stage"] = "FAILED"
        return err_result(friendly_error(e, "Tìm Issue & Insights"), trace, primary, tests)

    if not want_strategy:
        return {
            "issues": insights_data["issues"],
            "answer": insights_data["answer"],
            "key_insights_markdown": insights_data["key_insights_markdown"],
            "basic_insights": insights_data["basic_insights"],
            "paradoxical_insights": insights_data["paradoxical_insights"],
            "judgments": insights_data["judgments"],
            "strategy": empty_strategy(),
            "forecast": empty_forecast(),
            "limitations": [],
            "primary_analyses": primary,
            "paradox_candidates": tests,
            "stage_trace": trace,
            "error": False,
            "is_vision": False,
            "has_insights": True,
            "has_strategy": False
        }

    trace["strategy_stage"] = "RUNNING"
    try:
        strat_data, key3_label = generate_strategy_report(question, usable, insights_data)
        trace["strategy_stage"] = f"COMPLETED ({key3_label})"
    except Exception as e:
        trace["strategy_stage"] = "FAILED"
        return err_result(friendly_error(e, "Hoạch định Chiến lược"), trace, primary, tests)

    return {
        "issues": insights_data["issues"],
        "answer": insights_data["answer"],
        "key_insights_markdown": insights_data["key_insights_markdown"],
        "basic_insights": insights_data["basic_insights"],
        "paradoxical_insights": insights_data["paradoxical_insights"],
        "judgments": insights_data["judgments"],
        "strategy": strat_data["strategy"],
        "forecast": strat_data["forecast"],
        "limitations": strat_data["limitations"],
        "primary_analyses": primary,
        "paradox_candidates": tests,
        "stage_trace": trace,
        "error": False,
        "is_vision": False,
        "has_insights": True,
        "has_strategy": True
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
# ---------- XUẤT BÁO CÁO WORD & PDF (ISSUES NẰM NGAY DƯỚI TỪNG GRAPH ĐƯỢC CHỌN)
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

    has_ins = bool(r.get("has_insights"))
    has_str = bool(r.get("has_strategy"))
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
                "Nhận định sơ bộ ý nghĩa nghiệp vụ từ AI",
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

    # 3. CÁC BIỂU ĐỒ ĐÃ ĐƯỢC CHỌN + CHẨN ĐOÁN ISSUES NẰM NGAY DƯỚI MỖI BIỂU ĐỒ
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

                # XUẤT ISSUES NGAY BÊN DƯỚI BIỂU ĐỒ NÀY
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

    # 5. CUSTOMER INSIGHTS & NGUYÊN NHÂN GỐC RỄ (TỪ CÁC ISSUES TRÊN)
    if has_ins:
        _add_docx_section_banner(doc, f"{sec_num}. CUSTOMER INSIGHTS & NGUYÊN NHÂN GỐC RỄ (ROOT CAUSES)", palette)
        sec_num += 1

        if r.get("answer"):
            _add_docx_colored_box(
                doc,
                "Tóm tắt bức tranh tổng thể (Executive Summary)",
                [r["answer"]],
                bg_hex=palette["light"],
                border_hex=palette["primary"],
                title_rgb=palette["dark_rgb"]
            )

        insight_lines = list(r.get("basic_insights") or [])
        for j in r.get("judgments", []):
            tag = "SUPPORTED" if j.get("supported") else "NOT SUPPORTED"
            insight_lines.append(f"[{j.get('id')}] {tag}: {j.get('reason', '')}")

        if insight_lines:
            _add_docx_colored_box(
                doc,
                "Phân tích Customer Insights, Điểm ma sát (Friction) & Câu hỏi kiểm chứng",
                insight_lines,
                bg_hex="#F8FAFC",
                border_hex=palette["primary"],
                title_rgb=palette["dark_rgb"]
            )

        if r.get("paradoxical_insights"):
            _add_docx_colored_box(
                doc,
                "Điểm nghịch lý & Bối cảnh bị thiếu (Paradoxical Insights & Missing Context)",
                r.get("paradoxical_insights", []),
                bg_hex="#FAF5FF",
                border_hex="#7C3AED",
                title_rgb=(91, 33, 182)
            )

    # 6. HOẠCH ĐỊNH CHIẾN LƯỢC & DỰ BÁO
    if has_str:
        _add_docx_section_banner(doc, f"{sec_num}. ĐỀ XUẤT HÀNH ĐỘNG ƯU TIÊN & CHIẾN LƯỢC", palette)
        sec_num += 1
        strat = r.get("strategy", empty_strategy())
        fore = r.get("forecast", empty_forecast())
        horizons = [
            ("Chiến lược Ngắn hạn (Short Term — Xử lý ngay Issue trọng yếu)", "short_term", "#ECFDF5", "#059669", (6, 95, 70)),
            ("Chiến lược Trung hạn (Medium Term — Tối ưu trải nghiệm & phân khúc)", "medium_term", "#EFF6FF", "#2563EB", (30, 58, 138)),
            ("Chiến lược Dài hạn (Long Term — Tăng trưởng bền vững)", "long_term", "#F0FDFA", "#0D9488", (19, 78, 74)),
        ]
        for label, key, bg_h, bd_h, t_rgb in horizons:
            items = (strat.get(key) or ["Chưa có đề xuất."]) + (fore.get(key) or [])
            _add_docx_colored_box(doc, label, items, bg_hex=bg_h, border_hex=bd_h, title_rgb=t_rgb)

        if r.get("limitations"):
            _add_docx_colored_box(
                doc,
                "Lưu ý dữ liệu bị thiếu (Missing Context) & Phạm vi",
                r["limitations"],
                bg_hex="#F8FAFC",
                border_hex="#64748B",
                title_rgb=(51, 65, 85)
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

    has_ins = bool(r.get("has_insights"))
    has_str = bool(r.get("has_strategy"))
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
                "Nhận định sơ bộ ý nghĩa nghiệp vụ từ AI",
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

                # XUẤT ISSUES NGAY BÊN DƯỚI BIỂU ĐỒ NÀY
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

    # 5. CUSTOMER INSIGHTS & NGUYÊN NHÂN GỐC RỄ
    if has_ins:
        write_section_banner(f"{sec_num}. CUSTOMER INSIGHTS & NGUYÊN NHÂN GỐC RỄ (ROOT CAUSES)")
        sec_num += 1
        if r.get("answer"):
            write_colored_box(
                "Tóm tắt bức tranh tổng thể (Executive Summary)",
                [r["answer"]],
                fill_rgb=palette["light_rgb"],
                border_rgb=palette["primary_rgb"],
                title_rgb=palette["dark_rgb"]
            )

        insight_lines = list(r.get("basic_insights") or [])
        for j in r.get("judgments", []):
            tag = "SUPPORTED" if j.get("supported") else "NOT SUPPORTED"
            insight_lines.append(f"[{j.get('id')}] {tag}: {j.get('reason', '')}")

        if insight_lines:
            write_colored_box(
                "Phân tích Customer Insights, Điểm ma sát (Friction) & Câu hỏi kiểm chứng",
                insight_lines,
                fill_rgb=(248, 250, 252),
                border_rgb=palette["primary_rgb"],
                title_rgb=palette["dark_rgb"]
            )

        if r.get("paradoxical_insights"):
            write_colored_box(
                "Điểm nghịch lý & Bối cảnh bị thiếu (Paradoxical Insights & Missing Context)",
                r.get("paradoxical_insights", []),
                fill_rgb=(250, 245, 255),
                border_rgb=(124, 58, 237),
                title_rgb=(91, 33, 182)
            )

    # 6. HOẠCH ĐỊNH CHIẾN LƯỢC & DỰ BÁO
    if has_str:
        write_section_banner(f"{sec_num}. ĐỀ XUẤT HÀNH ĐỘNG ƯU TIÊN & CHIẾN LƯỢC")
        sec_num += 1
        strat = r.get("strategy", empty_strategy())
        fore = r.get("forecast", empty_forecast())
        horizons = [
            ("Chiến lược Ngắn hạn (Short Term)", "short_term", (236, 253, 245), (5, 150, 105), (6, 95, 70)),
            ("Chiến lược Trung hạn (Medium Term)", "medium_term", (239, 246, 255), (37, 99, 235), (30, 58, 138)),
            ("Chiến lược Dài hạn (Long Term)", "long_term", (240, 253, 250), (13, 148, 136), (19, 78, 74)),
        ]
        for label, key, f_rgb, b_rgb, t_rgb in horizons:
            items = (strat.get(key) or ["Chưa có đề xuất."]) + (fore.get(key) or [])
            write_colored_box(label, items, fill_rgb=f_rgb, border_rgb=b_rgb, title_rgb=t_rgb)

        if r.get("limitations"):
            write_colored_box(
                "Lưu ý dữ liệu bị thiếu (Missing Context) & Phạm vi",
                r["limitations"],
                fill_rgb=(248, 250, 252),
                border_rgb=(100, 116, 139),
                title_rgb=(51, 65, 85)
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

with st.sidebar:
    st.markdown("### 🔥 Group 3 - TINE313")
    st.markdown("---")

    # 0. NÚT CHỈNH GIAO DIỆN MÀU SẮC CỦA AGENT (ĐẦY ĐỦ MÀU SẮC)
    st.markdown("🎨 **0. Tùy chỉnh màu giao diện Agent**")
    with st.popover("🖌️ Đổi màu sắc giao diện & Báo cáo", use_container_width=True):
        st.markdown("**Chọn nhanh bảng màu thiết kế sẵn:**")
        preset_names = list(THEME_PRESETS.keys())
        current_preset_idx = 0
        for idx_p, p_name in enumerate(preset_names):
            if THEME_PRESETS[p_name].lower() == st.session_state["theme_primary_hex"].lower():
                current_preset_idx = idx_p
                break
        chosen_preset = st.selectbox(
            "Bảng màu gợi ý:",
            preset_names,
            index=current_preset_idx,
            key="theme_preset_select"
        )
        if st.button("Áp dụng màu gợi ý", use_container_width=True, key="apply_preset_btn"):
            st.session_state["theme_primary_hex"] = THEME_PRESETS[chosen_preset]
            st.rerun()

        st.markdown("---")
        picked_hex = st.color_picker(
            "Hoặc chọn bất kỳ màu nào trong bảng màu:",
            value=st.session_state["theme_primary_hex"],
            key="theme_custom_picker"
        )
        if picked_hex.lower() != st.session_state["theme_primary_hex"].lower():
            st.session_state["theme_primary_hex"] = picked_hex
            st.rerun()

    st.markdown("---")

    # 1. TẢI LÊN BẤT KỲ FILE EXCEL / CSV NÀO
    st.markdown("📂 **1. Nguồn dữ liệu (Excel / CSV)**")
    uploaded_dataset = st.file_uploader(
        "Tải lên file Excel hoặc CSV bất kỳ:",
        type=["xlsx", "xls", "csv"],
        help="Tự động phân tích sơ bộ, dựng thẻ KPI Power BI, Pivot Table & quét Issues (0 API)."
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
            st.caption(f"🗄️ Dữ liệu mặc định ({len(active_tables)} bảng). Tải file Excel/CSV lên trên để phân tích file mới.")
        else:
            st.info("⬆️ Hãy tải lên 1 file Excel (.xlsx, .xls) hoặc CSV để bắt đầu.")

    st.markdown("---")

    # 2. CẤU HÌNH GOOGLE AI STUDIO API KEY
    st.markdown("🔑 **2. Cấu hình Google AI Studio Key**")
    k1_in = st.text_input(
        "API Key chính (Chỉ cần 1 Key là chạy đủ toàn bộ):",
        value=st.session_state["api_key_query"],
        type="password",
        placeholder="AIzaSy... (Chỉ cần dán 1 Key ở đây)"
    )

    with st.expander("⚙️ Tùy chọn tách riêng Key 2 & Key 3"):
        k2_in = st.text_input(
            "Key 2 — Customer Insights & Chiến lược:",
            value=st.session_state["api_key_insight"],
            type="password",
            placeholder="AIzaSy... (Để trống = dùng Key chính)"
        )
        k3_in = st.text_input(
            "Key 3 — Dự phòng thêm:",
            value=st.session_state["api_key_strategy"],
            type="password",
            placeholder="AIzaSy... (Để trống = dùng Key chính)"
        )

    if st.button("✅ Lưu API Key", use_container_width=True):
        st.session_state["api_key_query"] = k1_in.strip()
        st.session_state["api_key_insight"] = k2_in.strip()
        st.session_state["api_key_strategy"] = k3_in.strip()
        st.rerun()

    if st.session_state["api_key_query"]:
        st.caption("🟢 Sẵn sàng chạy Customer Insights, Chiến lược & Chat AI.")
    else:
        st.caption("⚪ Chưa nhập API Key (Tab 1, Tab 2 & quét Issues ở Tab 3 vẫn chạy 100% không cần API).")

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

    uploaded_backup = st.file_uploader(
        "📂 Khôi phục từ file JSON:",
        type=["json"],
        help="Khôi phục toàn bộ phiên trò chuyện cũ."
    )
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

# ---------- UI HELPERS (KPI CARDS + SEPARATED POWER BI & PIVOT) -------------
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

def render_list(items, empty):
    vals = [str(x).strip() for x in (items or []) if str(x).strip()]
    if not vals:
        st.info(empty)
        return
    for x in vals:
        st.markdown(f"- {x}")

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

def render_audit(r):
    t = r.get("stage_trace", {})
    with st.expander("🔍 Lộ trình xử lý AI"):
        st.markdown(f"- **Chế độ chạy:** {t.get('mode', 'FAST')}")
        st.markdown(f"- **1. Truy vấn & Top N:** {t.get('query_stage', 'UNKNOWN')}")
        st.markdown(f"- **2. Tìm Issue & Insights:** {t.get('insight_stage', 'SKIPPED')}")
        st.markdown(f"- **3. Hoạch định Chiến lược:** {t.get('strategy_stage', 'SKIPPED')}")

def render_separated_powerbi_and_pivot(instant_pivots: list, key_prefix: str, raw_tables: dict):
    """
    TÁCH RIÊNG HOÀN TOÀN:
    - KHU VỰC 1: Power BI Visuals (Tạo nhiều biểu đồ độc lập, mỗi biểu đồ có nút tick chọn đưa vào báo cáo).
    - KHU VỰC 2: Pivot Table & Đề nghị vẽ biểu đồ từ Pivot (Tách riêng bên dưới, mỗi biểu đồ/bảng có nút tick chọn).
    """
    raw_sources = {f"{tbl_name}": df_raw for tbl_name, df_raw in (raw_tables or {}).items() if not df_raw.empty}
    if not raw_sources:
        st.info("Chưa có dữ liệu để dựng Power BI & Pivot Table.")
        return [], [], []

    selected_charts_for_report = []
    selected_pivots_for_report = []
    primary_color = PALETTE["primary"]

    # ==========================================================================
    # KHU VỰC 1: POWER BI DASHBOARD (TÁCH RIÊNG - CHỈ CHỨA BIỂU ĐỒ POWER BI)
    # ==========================================================================
    st.markdown('<div class="section-banner">📊 PHẦN 1: POWER BI VISUALS & KPI CARDS (TÁCH RIÊNG)</div>', unsafe_allow_html=True)

    top_bar_c1, top_bar_c2 = st.columns([2, 1])
    with top_bar_c1:
        pbi_tbl_name = st.selectbox("Nguồn dữ liệu cho Power BI:", list(raw_sources.keys()), key=f"{key_prefix}_pbi_tbl")
    with top_bar_c2:
        num_pbi_charts = st.selectbox(
            "Số lượng biểu đồ Power BI muốn dựng:",
            [1, 2, 3, 4],
            index=1,
            key=f"{key_prefix}_pbi_count"
        )

    df_pbi_base = raw_sources[pbi_tbl_name]
    kpi_cards = compute_powerbi_kpi_cards(df_pbi_base)
    render_powerbi_kpi_cards(kpi_cards)
    st.markdown("")

    num_cols = df_pbi_base.select_dtypes(include="number").columns.tolist()
    all_cols = df_pbi_base.columns.tolist()
    cat_cols = [c for c in all_cols if c not in num_cols]

    for c_idx in range(int(num_pbi_charts)):
        with st.container(border=True):
            h_col1, h_col2 = st.columns([2.2, 1])
            with h_col1:
                st.markdown(f"#### 📈 Biểu đồ Power BI #{c_idx + 1}")
            with h_col2:
                include_this_pbi = st.checkbox(
                    "📌 Đưa biểu đồ này vào báo cáo & quét Issue",
                    value=(c_idx == 0),
                    key=f"{key_prefix}_pbi_inc_{c_idx}"
                )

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
                    key=f"{key_prefix}_pbi_type_{c_idx}"
                )
                x_col = st.selectbox(
                    "Trục X / Nhóm",
                    all_cols,
                    index=all_cols.index(default_x_col),
                    key=f"{key_prefix}_pbi_x_{c_idx}"
                )
                y_col = st.selectbox(
                    "Trục Y / Giá trị",
                    num_cols,
                    index=default_y_idx,
                    key=f"{key_prefix}_pbi_y_{c_idx}"
                )
                color_opts = ["(Không chia màu)"] + [c for c in cat_cols if c != x_col]
                color_choice = st.selectbox("Phân màu (Legend)", color_opts, key=f"{key_prefix}_pbi_col_{c_idx}")
                color_col = None if color_choice == "(Không chia màu)" else color_choice

                top_n = st.number_input(
                    "Top N",
                    min_value=3,
                    max_value=max(3, min(100, len(df_pbi_base))),
                    value=min(12, max(3, len(df_pbi_base))),
                    step=1,
                    key=f"{key_prefix}_pbi_topn_{c_idx}"
                )
                sort_mode = st.selectbox(
                    "Sắp xếp",
                    ["Cao → thấp", "Thấp → cao", "Không sắp xếp"],
                    key=f"{key_prefix}_pbi_sort_{c_idx}"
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
            chart_title = f"[{pbi_tbl_name}] {y_col} theo {x_col}" + (f" (chia theo {color_col})" if color_col else "")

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

            if include_this_pbi and not plot_df.empty:
                selected_charts_for_report.append({
                    "title": chart_title,
                    "section": "Power BI",
                    "chart_type": chart_type,
                    "x_col": x_col,
                    "y_col": y_col,
                    "color_col": color_col,
                    "records": plot_df.to_dict(orient="records")
                })

    st.markdown("---")

    # ==========================================================================
    # KHU VỰC 2: PIVOT TABLE & ĐỀ NGHỊ VẼ BIỂU ĐỒ TỪ PIVOT (TÁCH RIÊNG BÊN DƯỚI)
    # ==========================================================================
    st.markdown('<div class="section-banner">🧮 PHẦN 2: INTERACTIVE PIVOT TABLE & ĐỀ NGHỊ VẼ BIỂU ĐỒ</div>', unsafe_allow_html=True)

    with st.container(border=True):
        st.markdown("#### 🎛️ Xoay Pivot Table tùy chỉnh & Đề nghị vẽ biểu đồ")
        p_col_left, p_col_right = st.columns([2.8, 1.2])

        with p_col_right:
            p_src_name = st.selectbox("Chọn bảng xoay Pivot:", list(raw_sources.keys()), key=f"{key_prefix}_pv_src")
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
                    if st.button(sug["label"], key=f"{key_prefix}_sug_{idx_s}", use_container_width=True):
                        st.session_state[f"{key_prefix}_pv_rows"] = [c for c in sug["rows"] if c in all_pv_cols]
                        st.session_state[f"{key_prefix}_pv_cols"] = [c for c in sug["cols"] if c in all_pv_cols and c not in sug["rows"]]
                        if sug["val"] in all_pv_cols:
                            st.session_state[f"{key_prefix}_pv_val"] = sug["val"]
                        st.session_state[f"{key_prefix}_pv_agg"] = sug["agg"]
                        st.rerun()

            default_rows = [cat_pv_cols[0]] if cat_pv_cols else ([all_pv_cols[0]] if all_pv_cols else [])
            row_fields = st.multiselect("Hàng (Rows)", all_pv_cols, default=default_rows, key=f"{key_prefix}_pv_rows")
            col_candidates = [c for c in all_pv_cols if c not in row_fields]
            col_fields = st.multiselect("Cột (Columns - Tùy chọn)", col_candidates, default=[], key=f"{key_prefix}_pv_cols")
            val_candidates = num_pv_cols if num_pv_cols else all_pv_cols
            val_field = st.selectbox("Giá trị (Values)", val_candidates, key=f"{key_prefix}_pv_val")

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
                agg_label = st.selectbox("Phép tính", list(agg_options.keys()), key=f"{key_prefix}_pv_agg")
            agg_func = agg_options[agg_label]
            show_margins = st.checkbox("Hiện dòng Tổng cộng", value=True, key=f"{key_prefix}_pv_margins")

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
                    pv_title_desc = f"Pivot {agg_label} của {val_field} theo {', '.join(row_fields)}" + (f" x {', '.join(col_fields)}" if col_fields else "")

                    pv_chk_col1, pv_chk_col2 = st.columns([2, 1])
                    with pv_chk_col1:
                        st.markdown(f"**📋 Bảng kết quả: {pv_title_desc}**")
                    with pv_chk_col2:
                        inc_custom_pv_tbl = st.checkbox(
                            "📌 Đưa bảng Pivot này vào báo cáo",
                            value=True,
                            key=f"{key_prefix}_inc_custom_pv_tbl"
                        )
                    st.dataframe(pv_display, use_container_width=True, hide_index=True)

                    if inc_custom_pv_tbl:
                        selected_pivots_for_report.append({
                            "id": "PV_CUSTOM",
                            "title": pv_title_desc,
                            "records": pv_display.to_dict(orient="records"),
                            "columns": pv_display.columns.tolist()
                        })

                    pv_chart_spec = build_chart_spec_from_df(pv_display, f"Biểu đồ đề nghị từ {pv_title_desc}", section="Pivot Chart")
                    if pv_chart_spec:
                        st.markdown("---")
                        pc1, pc2 = st.columns([2.2, 1])
                        with pc1:
                            st.markdown("**📊 Biểu đồ đề nghị vẽ từ bảng Pivot trên:**")
                        with pc2:
                            inc_pv_chart = st.checkbox(
                                "📌 Đưa biểu đồ Pivot này vào báo cáo & quét Issue",
                                value=False,
                                key=f"{key_prefix}_inc_custom_pv_chart"
                            )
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

                        if inc_pv_chart:
                            selected_charts_for_report.append(pv_chart_spec)

                except Exception as e:
                    st.warning(f"Không thể xoay Pivot với tổ hợp cột hiện tại: {e}")

    if instant_pivots:
        st.markdown("#### 💡 Các góc nhìn Pivot & Biểu đồ gợi ý bổ sung (Tick chọn mục muốn đưa vào báo cáo)")
        for idx_ip, ip_item in enumerate(instant_pivots):
            with st.expander(f"📌 {ip_item['id']} — {ip_item['title']}", expanded=(idx_ip == 0)):
                df_ip = pd.DataFrame(ip_item.get("records", []))
                if df_ip.empty:
                    continue
                c_opt1, c_opt2 = st.columns(2)
                with c_opt1:
                    inc_ip_tbl = st.checkbox(
                        f"📋 Đưa bảng {ip_item['id']} vào báo cáo",
                        value=(idx_ip == 0),
                        key=f"{key_prefix}_ip_tbl_{ip_item['id']}"
                    )
                with c_opt2:
                    inc_ip_chart = st.checkbox(
                        f"📊 Đưa biểu đồ {ip_item['id']} vào báo cáo & quét Issue",
                        value=False,
                        key=f"{key_prefix}_ip_chart_{ip_item['id']}"
                    )

                col_t, col_g_ip = st.columns([1.15, 1.35])
                with col_t:
                    st.dataframe(df_ip, use_container_width=True, hide_index=True)
                ip_spec = build_chart_spec_from_df(df_ip, f"{ip_item['id']} — {ip_item['title']}", section="Pivot Gợi Ý")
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

                if inc_ip_tbl:
                    selected_pivots_for_report.append(ip_item)
                if inc_ip_chart and ip_spec:
                    selected_charts_for_report.append(ip_spec)

    st.session_state["latest_kpi_cards"] = kpi_cards
    st.session_state["selected_report_charts"] = selected_charts_for_report
    st.session_state["selected_report_pivots"] = selected_pivots_for_report
    return kpi_cards, selected_charts_for_report, selected_pivots_for_report

# ==============================================================================
# ---------- HIỂN THỊ KẾT QUẢ CUSTOMER INSIGHTS & CHIẾN LƯỢC (1 API CALL) ------
# ==============================================================================
def render_outlook(items, empty="Chưa có dự báo đủ chắc cho giai đoạn này."):
    vals = [str(x).strip() for x in (items or []) if str(x).strip()]
    if not vals:
        st.info(empty)
        return

    outlook = next((x for x in vals if x.upper().startswith("OUTLOOK:")), None)
    other = [x for x in vals if x != outlook]
    if outlook:
        upper = outlook.upper()
        if "IMPROVE" in upper and "MIXED" not in upper:
            st.success(outlook)
        elif "WORSEN" in upper:
            st.error(outlook)
        elif "MIXED" in upper:
            st.warning(outlook)
        else:
            st.info(outlook)
    for x in other:
        st.markdown(f"- {x}")

def render_ai_insights_strategy_block(ai_data: dict):
    if not ai_data:
        return
    analyzed_titles = ai_data.get("analyzed_chart_titles") or []
    st.success(
        f"✅ Đã phân tích Customer Insights & Hoạch định Chiến lược từ **{len(analyzed_titles)} biểu đồ** lúc **{ai_data.get('generated_at', '')}**"
    )

    st.markdown("#### 1️⃣ Tóm tắt bức tranh tổng thể (Executive Summary)")
    st.info(ai_data.get("answer", ""))

    st.markdown("#### 2️⃣ Customer Insights, Nguyên nhân gốc rễ (Root Causes) & Điểm cần kiểm chứng")
    if ai_data.get("key_insights_markdown"):
        st.markdown(ai_data["key_insights_markdown"])
    else:
        render_list(ai_data.get("basic_insights", []), "Chưa có insight cơ bản.")

    if ai_data.get("paradoxical_insights"):
        st.markdown("**⚡ Điểm nghịch lý & Bối cảnh bị thiếu (Paradoxical Insights & Missing Context):**")
        render_list(ai_data.get("paradoxical_insights", []), "Không phát hiện nghịch lý rõ rệt.")

    st.markdown("#### 3️⃣ Đề xuất hành động ưu tiên & Chiến lược (Từ Customer Insights)")
    s = ai_data.get("strategy", empty_strategy())
    f = ai_data.get("forecast", empty_forecast())
    c1, c2, c3 = st.columns(3)
    with c1:
        st.markdown("**⚡ Ngắn hạn (Short Term)**")
        render_list(s.get("short_term", []), "Chưa có đề xuất.")
        render_outlook(f.get("short_term", []))
    with c2:
        st.markdown("**🧭 Trung hạn (Medium Term)**")
        render_list(s.get("medium_term", []), "Chưa có đề xuất.")
        render_outlook(f.get("medium_term", []))
    with c3:
        st.markdown("**🏗️ Dài hạn (Long Term)**")
        render_list(s.get("long_term", []), "Chưa có đề xuất.")
        render_outlook(f.get("long_term", []))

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
        if not r.get("is_vision"):
            render_audit(r)
        return

    if r.get("is_vision"):
        st.success("👁️ Senior Customer Insights Analyst đã hoàn tất phân tích biểu đồ.")
        render_export_buttons(question, r, key_prefix)
        st.markdown(r["answer"])
        return

    has_ins = bool(r.get("has_insights"))
    has_str = bool(r.get("has_strategy"))

    if has_str:
        st.success("🧠 Hoàn tất: Truy vấn → Issue → Customer Insights → Chiến lược & Dự báo.")
    elif has_ins:
        st.success("🔎 Hoàn tất: Truy vấn → Issue → Customer Insights.")
    else:
        st.success("⚡ Hoàn tất truy vấn số liệu / Top N.")

    r_export = dict(r)
    r_export["theme_hex"] = st.session_state.get("theme_primary_hex", "#2563eb")
    r_export["exporter_name"] = st.session_state.get("exporter_name", "")
    ai_charts = []
    for item in r.get("primary_analyses", []):
        df_item = pd.DataFrame(item.get("records", []))
        spec = build_chart_spec_from_df(df_item, f"{item['id']} — {item['title']}", section="Chat AI")
        if spec:
            ai_charts.append(spec)
    r_export["chart_specs"] = ai_charts
    if ai_charts:
        r_export["per_chart_issues"] = detect_issues_from_graphs_python(ai_charts).get("per_chart", {})

    render_export_buttons(question, r_export, key_prefix)
    render_audit(r)

    st.markdown(r["answer"])
    for item in r.get("primary_analyses", []):
        df_item = pd.DataFrame(item.get("records", []))
        if not df_item.empty:
            st.markdown(f"**{item['id']} — {item['title']}**")
            st.dataframe(df_item, use_container_width=True, hide_index=True)

    if has_ins:
        st.markdown("#### 🧠 Customer Insights & Kiểm chứng")
        if r.get("key_insights_markdown"):
            st.markdown(r["key_insights_markdown"])
        else:
            render_list(r.get("basic_insights", []), "Chưa có insight cơ bản.")
        st.markdown("**Điểm nghịch lý & Bối cảnh bị thiếu:**")
        render_list(r.get("paradoxical_insights", []), "Không phát hiện nghịch lý.")

    if has_str:
        st.markdown("#### 💡 Hoạch định Chiến lược & Dự báo")
        s = r.get("strategy", empty_strategy())
        f = r.get("forecast", empty_forecast())
        c1, c2, c3 = st.columns(3)
        with c1:
            st.markdown("**⚡ Ngắn hạn**")
            render_list(s.get("short_term", []), "Chưa có đề xuất.")
            render_outlook(f.get("short_term", []))
        with c2:
            st.markdown("**🧭 Trung hạn**")
            render_list(s.get("medium_term", []), "Chưa có đề xuất.")
            render_outlook(f.get("medium_term", []))
        with c3:
            st.markdown("**🏗️ Dài hạn**")
            render_list(s.get("long_term", []), "Chưa có đề xuất.")
            render_outlook(f.get("long_term", []))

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
# ---------- MAIN PAGE: 5 TABS THEO ĐÚNG QUY TRÌNH MỚI --------------------------
# ==============================================================================
st.title("📊 Power BI & Pivot Table AI Agent")
st.markdown(
    "Quy trình chuẩn: **1. Phân tích sơ bộ** $\\rightarrow$ "
    "**2. Power BI & Pivot (Tick chọn Graph)** $\\rightarrow$ "
    "**3. Chẩn đoán Issues (Python thuần 0 API) & Insights/Chiến lược** $\\rightarrow$ "
    "**4. Xuất Word/PDF** $\\rightarrow$ **5. Chat AI**"
)
st.markdown("🔥 **Agent phát triển bởi: Group 3 - TINE313** 🔥")

if not active_tables:
    st.warning("⬆️ Hãy tải lên một file **Excel (.xlsx, .xls)** hoặc **CSV** ở thanh bên trái để hệ thống bắt đầu quy trình phân tích.")
    st.stop()

prelim_info = analyze_preliminary_data(active_tables, dataset_label)
instant_pivots = generate_instant_pivots(active_tables)
chart_ai_state_key = f"chart_ai_analysis_{dataset_sig}"

tab1, tab2, tab3, tab4, tab5 = st.tabs([
    "📋 1. Đọc dữ liệu & Phân tích sơ bộ",
    "📊 2. Power BI & Pivot (Tick chọn Graph)",
    "⚠️ 3. Chẩn đoán Issues (0 API) & Insights/Chiến lược",
    "📄 4. Xuất báo cáo Word / PDF",
    "🤖 5. Trợ lý AI (Top N / Đọc ảnh)"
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
        {"title": "🧮 Khả năng xoay Pivot", "value": f"{len(instant_pivots)} bảng gợi ý", "sub": "Sẵn sàng ở Tab 2"}
    ]
    render_powerbi_kpi_cards(file_overview_cards)
    st.markdown("")

    st.markdown("### 📝 Dữ liệu này cho biết điều gì?")
    for line in prelim_info["narrative"]:
        st.markdown(f"- {line}")

    ai_prelim_key = f"ai_prelim_{dataset_sig}"
    if st.session_state.get(ai_prelim_key):
        st.success(f"**🧠 Nhận định ngữ cảnh dữ liệu từ AI:**\n\n{st.session_state[ai_prelim_key]}")
    else:
        if st.button("✨ Nhờ AI tóm tắt ý nghĩa nghiệp vụ của bộ dữ liệu này", key=f"btn_{ai_prelim_key}"):
            if not has_any_api_key():
                st.warning("⚠️ Hãy nhập **API Key** ở thanh bên trái để dùng tính năng tóm tắt AI.")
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
                    except Exception as e:
                        st.error(friendly_error(e, "Phân tích sơ bộ AI"))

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
# TAB 2: TÁCH RIÊNG POWER BI & PIVOT + TICK CHỌN BIỂU ĐỒ
# ==============================================================================
with tab2:
    kpi_cards_now, ticked_charts, ticked_pivots = render_separated_powerbi_and_pivot(
        instant_pivots,
        key_prefix=f"main_{dataset_sig}",
        raw_tables=active_tables
    )

    # Quét Issues bằng Python thuần ngay khi có biểu đồ được tick
    python_issues_now = detect_issues_from_graphs_python(ticked_charts)
    st.session_state["python_issues_result"] = python_issues_now

    st.markdown("---")
    if ticked_charts:
        total_iss = len(python_issues_now.get("all_issues") or [])
        st.success(
            f"📌 Đã tick chọn **{len(ticked_charts)} biểu đồ** đưa vào báo cáo. "
            f"Hệ thống Python thuần đã tự động quét được **{total_iss} cảnh báo Issues** (0 API call) — chuyển sang **Tab 3** để xem chi tiết Issues & chạy AI Customer Insights!"
        )
    else:
        st.warning("⚠️ Bạn chưa tick chọn biểu đồ nào! Hãy tick vào ô **'📌 Đưa biểu đồ này vào báo cáo & quét Issue'** ở biểu đồ bạn muốn đưa vào báo cáo.")

# ==============================================================================
# TAB 3: CHẨN ĐOÁN ISSUES TỪ GRAPH (PYTHON THUẦN - 0 API) + INSIGHTS & CHIẾN LƯỢC
# ==============================================================================
with tab3:
    st.markdown('<div class="section-banner">⚠️ BƯỚC 1: CHẨN ĐOÁN ISSUES TỪ CÁC BIỂU ĐỒ ĐÃ TICK (PYTHON THUẦN — 0 API CALL)</div>', unsafe_allow_html=True)
    st.caption("Hệ thống tự động quét 5 dấu hiệu bất thường (Đột biến Spikes/Drops, Điểm nghẽn Bottlenecks, Phân kỳ Divergence, Nhóm cá biệt Outliers, Xói mòn Trend Erosion) trực tiếp từ số liệu của các biểu đồ bạn đã tick chọn ở Tab 2.")

    ticked_charts_tab3 = st.session_state.get("selected_report_charts") or []
    python_issues_tab3 = st.session_state.get("python_issues_result") or detect_issues_from_graphs_python(ticked_charts_tab3)

    if not ticked_charts_tab3:
        st.warning("⚠️ Bạn chưa tick chọn biểu đồ nào ở Tab 2. Hãy quay lại **Tab 2** và tick chọn ít nhất 1 biểu đồ.")
    else:
        all_iss_list = python_issues_tab3.get("all_issues") or []
        crit_cnt = sum(1 for x in all_iss_list if x["severity"] == "Critical")
        high_cnt = sum(1 for x in all_iss_list if x["severity"] == "High")
        med_cnt = sum(1 for x in all_iss_list if x["severity"] == "Medium")

        issue_kpi_cards = [
            {"title": "📊 Biểu đồ đang kiểm tra", "value": f"{len(ticked_charts_tab3)}", "sub": "Các graph đã tick ở Tab 2"},
            {"title": "🔴 Mức độ Critical", "value": f"{crit_cnt}", "sub": "Rủi ro nghiêm trọng / Giá trị âm"},
            {"title": "🟠 Mức độ High", "value": f"{high_cnt}", "sub": "Sụt giảm mạnh / Tập trung cao"},
            {"title": "🟡 Mức độ Medium", "value": f"{med_cnt}", "sub": "Cỡ mẫu nhỏ / Biến động nhẹ"},
        ]
        render_powerbi_kpi_cards(issue_kpi_cards)
        st.markdown("")

        per_chart_map = python_issues_tab3.get("per_chart") or {}
        for idx_c, c_spec in enumerate(ticked_charts_tab3):
            with st.container(border=True):
                st.markdown(f"#### 📈 Biểu đồ #{idx_c + 1} [{c_spec.get('section', 'Power BI')}]: {c_spec.get('title', '')}")
                c_iss = per_chart_map.get(idx_c) or []
                render_issue_cards_ui(c_iss)

        div_iss = python_issues_tab3.get("divergence_issues") or []
        if div_iss:
            st.markdown("#### 🔀 Cảnh báo Phân kỳ chéo giữa các biểu đồ (Cross-Graph Divergence)")
            render_issue_cards_ui(div_iss)

    st.markdown("---")
    st.markdown('<div class="section-banner">🧠 BƯỚC 2 & 3: TỪ ISSUES → RÚT CUSTOMER INSIGHTS → HOẠCH ĐỊNH CHIẾN LƯỢC (1 API CALL)</div>', unsafe_allow_html=True)
    st.caption("Chỉ tốn **1 lượt gọi API duy nhất**: Senior Customer Insights & Data Analyst phân tích nguyên nhân gốc rễ (Friction / Expectation Gap) từ các Issues trên và đề xuất Chiến lược Ngắn – Trung – Dài hạn.")

    btn_ai_label = (
        "🔄 Chạy lại AI Customer Insights & Chiến lược từ các Issues trên (1 API Call)"
        if st.session_state.get(chart_ai_state_key)
        else "🧠 Phân tích Customer Insights & Hoạch định Chiến lược từ các Issues trên (1 API Call)"
    )
    if st.button(btn_ai_label, type="primary", key=f"btn_tab3_insights_{dataset_sig}"):
        if not has_any_api_key():
            st.error("⚠️ Bạn chưa nhập API Key! Hãy dán API Key vào thanh bên trái và bấm **✅ Lưu API Key**.")
        elif not ticked_charts_tab3:
            st.error("⚠️ Chưa có biểu đồ nào được tick chọn ở Tab 2!")
        else:
            with st.spinner("Senior Data Analyst đang giải mã Customer Insights & lập Chiến lược (1 lượt gọi API)..."):
                try:
                    res_ai = generate_insights_and_strategy_from_python_issues(
                        st.session_state.get("latest_kpi_cards") or [],
                        ticked_charts_tab3,
                        python_issues_tab3,
                        dataset_label
                    )
                    st.session_state[chart_ai_state_key] = res_ai
                    st.rerun()
                except Exception as e:
                    st.error(friendly_error(e, "Customer Insights & Chiến lược"))

    if st.session_state.get(chart_ai_state_key):
        render_ai_insights_strategy_block(st.session_state[chart_ai_state_key])

# ==============================================================================
# TAB 4: XUẤT BÁO CÁO WORD / PDF (ISSUES XUẤT NGAY DƯỚI TỪNG GRAPH ĐƯỢC CHỌN)
# ==============================================================================
with tab4:
    st.subheader("📄 Xuất báo cáo tổng hợp Word (.docx) & PDF (.pdf)")
    st.markdown(
        "Báo cáo xuất ra đảm bảo **100% tiếng Việt có dấu**, **khung màu nổi bật từng phần**, **giờ chuẩn Việt Nam (GMT+7)**, "
        "và **xuất danh sách Issues ngay bên dưới từng biểu đồ được chọn**."
    )

    col_exp1, col_exp2 = st.columns([1.5, 1.5])
    with col_exp1:
        exporter_name_val = st.text_input(
            "👤 Tên người xuất báo cáo (in trực tiếp lên trang đầu báo cáo):",
            value=st.session_state.get("exporter_name", ""),
            placeholder="Nhập họ và tên người xuất báo cáo...",
            key="input_exporter_name_tab4"
        )
        st.session_state["exporter_name"] = exporter_name_val
    with col_exp2:
        st.text_input(
            "🕒 Thời gian xuất báo cáo (Tự động cập nhật giờ Việt Nam):",
            value=get_vn_now().strftime("%d/%m/%Y %H:%M:%S (GMT+7)"),
            disabled=True
        )

    selected_charts_now = st.session_state.get("selected_report_charts") or []
    selected_pivots_now = st.session_state.get("selected_report_pivots") or []
    python_issues_now = st.session_state.get("python_issues_result") or detect_issues_from_graphs_python(selected_charts_now)
    chart_ai_saved = st.session_state.get(chart_ai_state_key)

    if not chart_ai_saved and selected_charts_now:
        st.info("💡 Các Issues định lượng đã sẵn sàng nằm dưới từng biểu đồ. Bấm nút dưới nếu muốn đính kèm thêm phần **Customer Insights & Chiến lược** từ AI (1 API Call):")
        if st.button("🧠 Bổ sung Customer Insights & Chiến lược vào báo cáo ngay (1 API Call)", key=f"btn_tab4_ai_{dataset_sig}"):
            if not has_any_api_key():
                st.error("⚠️ Bạn chưa nhập API Key ở thanh bên trái!")
            else:
                with st.spinner("Đang phân tích Customer Insights & Chiến lược..."):
                    try:
                        st.session_state[chart_ai_state_key] = generate_insights_and_strategy_from_python_issues(
                            st.session_state.get("latest_kpi_cards") or [],
                            selected_charts_now,
                            python_issues_now,
                            dataset_label
                        )
                        st.rerun()
                    except Exception as e:
                        st.error(friendly_error(e, "Phân tích biểu đồ"))

    latest_ai_result = None
    latest_ai_question = ""
    for idx_m in range(len(history) - 1, -1, -1):
        msg_item = history[idx_m]
        if msg_item.get("role") == "assistant" and msg_item.get("result") and not msg_item["result"].get("error"):
            latest_ai_result = msg_item["result"]
            if idx_m > 0 and history[idx_m - 1].get("role") == "user":
                latest_ai_question = history[idx_m - 1].get("content", "")
            break

    ai_pivots = (
        latest_ai_result.get("primary_analyses", [])
        if latest_ai_result and not latest_ai_result.get("is_vision") else []
    )

    merged_basic_ins = []
    merged_paradox_ins = []
    merged_judgments = []
    merged_strategy = empty_strategy()
    merged_forecast = empty_forecast()
    merged_limitations = []
    merged_answer_parts = []

    if chart_ai_saved:
        merged_answer_parts.append(chart_ai_saved.get("answer", ""))
        merged_basic_ins.extend(chart_ai_saved.get("basic_insights", []))
        merged_paradox_ins.extend(chart_ai_saved.get("paradoxical_insights", []))
        s_c = chart_ai_saved.get("strategy", empty_strategy())
        f_c = chart_ai_saved.get("forecast", empty_forecast())
        for h_k in ["short_term", "medium_term", "long_term"]:
            merged_strategy[h_k].extend(s_c.get(h_k, []))
            merged_forecast[h_k].extend(f_c.get(h_k, []))
        merged_limitations.extend(chart_ai_saved.get("limitations", []))

    if latest_ai_result:
        if latest_ai_result.get("answer"):
            prefix_chat = f"[Phân tích bổ sung cho câu hỏi: {latest_ai_question}] " if latest_ai_question else ""
            merged_answer_parts.append(prefix_chat + latest_ai_result["answer"])
        if latest_ai_result.get("has_insights"):
            merged_basic_ins.extend(latest_ai_result.get("basic_insights", []))
            merged_paradox_ins.extend(latest_ai_result.get("paradoxical_insights", []))
            merged_judgments.extend(latest_ai_result.get("judgments", []))
        if latest_ai_result.get("has_strategy"):
            s_t = latest_ai_result.get("strategy", empty_strategy())
            f_t = latest_ai_result.get("forecast", empty_forecast())
            for h_k in ["short_term", "medium_term", "long_term"]:
                merged_strategy[h_k].extend(s_t.get(h_k, []))
                merged_forecast[h_k].extend(f_t.get(h_k, []))
            merged_limitations.extend(latest_ai_result.get("limitations", []))

    has_any_insights = bool(merged_basic_ins or merged_paradox_ins)
    has_any_strategy = any(merged_strategy[k] for k in ["short_term", "medium_term", "long_term"])

    full_report_payload = {
        "report_title": f"BÁO CÁO PHÂN TÍCH DỮ LIỆU, POWER BI & PIVOT TABLE — {dataset_label}",
        "theme_hex": st.session_state.get("theme_primary_hex", "#2563eb"),
        "exporter_name": exporter_name_val,
        "preliminary_data": prelim_info,
        "ai_prelim_summary": st.session_state.get(f"ai_prelim_{dataset_sig}", ""),
        "kpi_cards": st.session_state.get("latest_kpi_cards") or [],
        "chart_specs": selected_charts_now,
        "per_chart_issues": python_issues_now.get("per_chart") or {},
        "primary_analyses": selected_pivots_now + ai_pivots,
        "answer": "\n\n".join(p for p in merged_answer_parts if p.strip()) or (
            f"Báo cáo tổng hợp từ nguồn dữ liệu {dataset_label} với {len(selected_charts_now)} biểu đồ và {len(selected_pivots_now)} bảng Pivot được chọn."
        ),
        "has_insights": has_any_insights,
        "has_strategy": has_any_strategy,
        "basic_insights": merged_basic_ins,
        "paradoxical_insights": merged_paradox_ins,
        "judgments": merged_judgments,
        "strategy": merged_strategy,
        "forecast": merged_forecast,
        "limitations": merged_limitations,
        "is_vision": False
    }

    req_label = f"Nguồn dữ liệu: {dataset_label}" + (f" | Câu hỏi AI: {latest_ai_question}" if latest_ai_question else "")
    render_export_buttons(req_label, full_report_payload, key_prefix=f"full_export_{dataset_sig}")

    st.markdown("---")
    with st.expander("👀 Xem trước nội dung báo cáo sẽ xuất ra Word / PDF", expanded=True):
        st.markdown(f"**👤 Người xuất báo cáo:** {exporter_name_val or 'Chưa nhập tên'} | **🕒 Thời gian:** {get_vn_now().strftime('%d/%m/%Y %H:%M:%S (GMT+7)')}")
        st.markdown(f"**1. Phân tích sơ bộ:** {prelim_info['overview']}")
        st.markdown("**2. Các thẻ KPI tổng quát Power BI:**")
        render_powerbi_kpi_cards(full_report_payload["kpi_cards"])

        st.markdown(f"**3. Biểu đồ được chọn & Issues đi kèm ngay bên dưới từng biểu đồ ({len(selected_charts_now)} biểu đồ):**")
        if not selected_charts_now:
            st.warning("Chưa có biểu đồ nào được tick chọn ở Tab 2.")
        per_chart_map_prev = python_issues_now.get("per_chart") or {}
        for idx_c, c_spec in enumerate(selected_charts_now):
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

        st.markdown(f"**4. Bảng Pivot Table được chọn ({len(full_report_payload['primary_analyses'])} bảng):**")
        for pv in full_report_payload["primary_analyses"]:
            st.markdown(f"- **{pv['id']}**: {pv['title']} ({len(pv.get('records', []))} dòng)")

        if has_any_insights or has_any_strategy:
            st.markdown("**5. Customer Insights & Hoạch định Chiến lược:**")
            if chart_ai_saved:
                render_ai_insights_strategy_block(chart_ai_saved)
            else:
                st.success("Đã đính kèm kết quả phân tích từ Tab 5.")

# ==============================================================================
# TAB 5: TRỢ LÝ AI CHUYÊN SÂU (HỎI TOP N / ĐỌC ẢNH BIỂU ĐỒ / PHÂN TÍCH SÂU)
# ==============================================================================
with tab5:
    st.subheader("🤖 Trợ lý AI Senior Customer Insights & Data Analyst")
    st.caption("Hỏi Top N, lọc số liệu chuyên sâu, kéo thả ảnh biểu đồ (png/jpg) để AI chẩn đoán theo Quy trình 4 bước.")

    for i, m in enumerate(history):
        prev_q = history[i - 1].get("content", "") if i > 0 and history[i - 1].get("role") == "user" else ""
        render_message(m, i, prev_question=prev_q)

    col_up, col_opt = st.columns([2, 1])
    with col_up:
        uploaded_chart = st.file_uploader(
            "🖼️ Kéo thả ảnh biểu đồ vào đây để AI chẩn đoán Issue & Customer Insight:",
            type=["png", "jpg", "jpeg"]
        )
    with col_opt:
        st.markdown("<br>", unsafe_allow_html=True)
        force_deep_mode = st.checkbox(
            "🧠 Chạy đủ cả Issue → Customer Insights → Chiến lược",
            value=False,
            help="Tắt = Trả lời nhanh số liệu / Top N. Bật = Tìm thêm Issue, Customer Insights & lập Chiến lược."
        )

    question = st.chat_input("VD: Top 3 sản phẩm doanh thu cao nhất? | Tìm issue, customer insights & chiến lược...")

    if question:
        if not has_any_api_key():
            st.error("⚠️ Bạn chưa nhập API Key! Hãy dán API Key vào thanh bên trái và bấm **✅ Lưu API Key**.")
            st.stop()

        with st.chat_message("user"):
            img_b64 = None
            if uploaded_chart:
                img_bytes = uploaded_chart.getvalue()
                img_b64 = base64.b64encode(img_bytes).decode("utf-8")
                st.image(img_bytes, width=400)
            st.markdown(question)

        want_ins, want_str = detect_requested_modes(question, force_deep=force_deep_mode)
        if img_b64:
            spinner_msg = "👁️ Senior Analyst đang giải mã biểu đồ theo Quy trình 4 bước..."
        elif want_str:
            spinner_msg = "🧠 Đang chạy: Truy vấn → Issue → Customer Insights → Chiến lược..."
        elif want_ins:
            spinner_msg = "🔎 Đang chạy: Truy vấn → Tìm Issue & Customer Insights..."
        else:
            spinner_msg = "⚡ Đang xử lý câu hỏi..."

        with st.spinner(spinner_msg):
            if img_b64:
                try:
                    vision_text, _ = ask_vision(question, img_b64)
                    result = {"issues": [], "answer": vision_text, "error": False, "is_vision": True, "has_insights": False, "has_strategy": False}
                except Exception as e:
                    result = {"issues": [], "answer": friendly_error(e, "Đọc ảnh biểu đồ"), "error": True, "is_vision": True, "has_insights": False, "has_strategy": False}
            else:
                result = ask_agent(question, history, active_tables, force_deep=force_deep_mode)

        history.append({"role": "user", "content": question, "image": img_b64})
        history.append({"role": "assistant", "content": result["answer"], "result": result})

        if current["title"] == "New chat":
            title = " ".join(question.split())
            current["title"] = title[:34] + ("..." if len(title) > 34 else "")

        st.rerun()
