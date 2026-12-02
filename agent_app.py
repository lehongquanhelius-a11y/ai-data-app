import base64
import datetime
import hashlib
import html
import io
import json
import re
import sqlite3
import unicodedata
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
    from docx.shared import Inches, Pt
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False

try:
    from fpdf import FPDF
    HAS_FPDF = True
except ImportError:
    HAS_FPDF = False

st.set_page_config(page_title="Universal BI & Pivot AI Agent", page_icon="📊", layout="wide")

# CSS đảm bảo thẻ KPI Power BI xuống dòng tự nhiên, không bao giờ cắt chữ
st.markdown("""
<style>
.pbi-kpi-card {
    background-color: #f8fafc;
    border: 1px solid #cbd5e1;
    border-top: 4px solid #2563eb;
    border-radius: 8px;
    padding: 14px 16px;
    height: 100%;
    min-height: 118px;
    display: flex;
    flex-direction: column;
    justify-content: space-between;
    box-shadow: 0 2px 4px rgba(15, 23, 42, 0.04);
    margin-bottom: 8px;
}
.pbi-kpi-title {
    font-size: 0.86rem;
    font-weight: 600;
    color: #475569;
    line-height: 1.35;
    white-space: normal;
    word-wrap: break-word;
    overflow-wrap: break-word;
    margin-bottom: 6px;
}
.pbi-kpi-value {
    font-size: 1.45rem;
    font-weight: 700;
    color: #0f172a;
    line-height: 1.25;
    white-space: normal;
    word-wrap: break-word;
    overflow-wrap: break-word;
    margin-bottom: 6px;
}
.pbi-kpi-sub {
    font-size: 0.80rem;
    font-weight: 500;
    color: #1d4ed8;
    background-color: #eff6ff;
    padding: 3px 8px;
    border-radius: 4px;
    line-height: 1.3;
    white-space: normal;
    word-wrap: break-word;
    overflow-wrap: break-word;
    display: inline-block;
}
</style>
""", unsafe_allow_html=True)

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
    if any(k in low for k in ["date", "time", "month", "ngay", "ngày", "thang", "tháng", "nam", "năm"]):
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
    """Phân tích sơ bộ toàn bộ dữ liệu: số hàng, số cột, cấu trúc và ý nghĩa tổng quan."""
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
        f"Cấu trúc dữ liệu sẵn sàng để tổng hợp đa chiều (Pivot Table) và trực quan hóa trên Power BI."
    )
    return {
        "overview": overview_line,
        "narrative": narrative,
        "tables_info": tables_info,
        "total_rows": total_rows,
        "total_cols": total_cols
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

# ---------- Internal Query Validation & Execution (Hidden from UI) ----------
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
# ---------- QUẢN LÝ API KEY (CHẠY MƯỢT VỚI 1 KEY HOẶC TÁCH 3 KEYS) -----------
# ==============================================================================
FALLBACK_MODELS = ["gemini-2.5-flash", "gemini-2.5-flash-lite"]

ROLE_LABELS = {
    "query": "API Key chính (Truy vấn & Top N)",
    "insight": "API Key Insights (hoặc dùng chung Key chính)",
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
            return k1, "API Key chính (Insights)"
        return "", ""
    elif role == "strategy":
        if k3:
            return k3, "Key 3 (Chiến lược)"
        if k1:
            return k1, "API Key chính (Chiến lược)"
        return "", ""
    return k1, "API Key chính"

def has_any_api_key() -> bool:
    return any(
        str(st.session_state.get(k, "")).strip()
        for k in ["api_key_query", "api_key_insight", "api_key_strategy"]
    )

def is_rate_limit(e):
    x = str(e).lower()
    return any(tok in x for tok in ["429", "rate limit", "rate_limit", "resource_exhausted", "quota"])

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
        try:
            client = ChatGoogleGenerativeAI(
                model=model_name,
                google_api_key=api_key,
                temperature=0,
                max_retries=1
            )
            r = client.invoke(prompt)
            return _extract_response_text(r), used_label
        except Exception as e:
            last_err = e
            if is_rate_limit(e):
                continue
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
                "Hãy phân tích biểu đồ/hình ảnh này như một Giám đốc Dữ liệu chuyên nghiệp. "
                "Chỉ ra các điểm chính và số liệu nổi bật.\n"
                f"Câu hỏi của tôi: {question}"
            )
        },
        {"type": "image_url", "image_url": {"url": f"data:image/jpeg;base64,{img_b64}"}}
    ])

    last_err = None
    for model_name in FALLBACK_MODELS:
        try:
            client = ChatGoogleGenerativeAI(
                model=model_name,
                google_api_key=api_key,
                temperature=0,
                max_retries=1
            )
            r = client.invoke([msg])
            return _extract_response_text(r), used_label
        except Exception as e:
            last_err = e
            if is_rate_limit(e):
                continue
            raise e
    raise last_err

def friendly_error(e, stage):
    if is_rate_limit(e):
        m = re.search(r"try again in ([^.'}]+)", str(e), flags=re.I)
        wait = m.group(1).strip() if m else "vài phút"
        return f"API Key tạm chạm giới hạn tốc độ ở bước **{stage}**. Vui lòng thử lại sau **{wait}**."
    return f"{stage} lỗi: {type(e).__name__}: {e}"

# ---------- Intent Detection ----------
INSIGHT_KEYWORDS = [
    "insight", "insights", "nghịch lý", "nghich ly", "paradox",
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

# ---------- Tolerant parsers ----------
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
    "CONCLUSION", "BASIC INSIGHTS", "TEST JUDGMENTS", "PARADOXICAL INSIGHTS",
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
    ans = get_section(text, "CONCLUSION") or text.strip()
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
        "answer": ans,
        "basic_insights": bullets(get_section(text, "BASIC INSIGHTS")),
        "paradoxical_insights": bullets(get_section(text, "PARADOXICAL INSIGHTS")) or ["Không có insight nghịch lý đủ chắc được xác minh trong lượt này."],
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
# ---------- RÚT INSIGHTS & CHIẾN LƯỢC TỪ CHÍNH CÁC BIỂU ĐỒ BÁO CÁO (2 CALLS) --
# ==============================================================================
def analyze_charts_to_insights_and_strategy(kpi_cards: list, chart_specs: list, dataset_label: str) -> dict:
    """
    Chỉ tốn 2 API calls:
    - Call 1 (Insights): Đọc số liệu của các biểu đồ Power BI + thẻ KPI để rút Insights cơ bản & nghịch lý.
    - Call 2 (Strategy): Dựa trực tiếp vào các Insights vừa tìm được để hoạch định Chiến lược & Dự báo.
    """
    valid_charts = [c for c in (chart_specs or []) if c and c.get("records")]
    if not valid_charts and not kpi_cards:
        raise ValueError("Chưa có dữ liệu biểu đồ hoặc thẻ KPI nào để phân tích.")

    chart_digest = []
    for idx, c in enumerate(valid_charts, 1):
        chart_digest.append({
            "chart_id": f"CHART_{idx}",
            "title": c.get("title", f"Biểu đồ {idx}"),
            "chart_type": c.get("chart_type", "Bar"),
            "x_axis": c.get("x_col", ""),
            "y_axis": c.get("y_col", ""),
            "data_rows": c.get("records", [])[:20]
        })

    prompt_insights = f"""
You are a SENIOR POWER BI & DATA INSIGHTS ANALYST.
Analyze the Power BI KPI Cards and the underlying datasets of all Charts in the report for dataset "{dataset_label}".

POWER BI KPI CARDS:
{kpi_cards}

REPORT CHARTS & UNDERLYING DATA:
{chart_digest}

CRITICAL INSTRUCTIONS:
1. GROUNDED IN CHART DATA ONLY: Extract concrete insights strictly from the KPI cards and charts above (compare top vs bottom groups, concentration %, growth/decline trends across charts, and cross-chart contrasts).
2. FACTS ONLY: 'BASIC INSIGHTS' and 'PARADOXICAL INSIGHTS' must contain ONLY descriptive facts and exact numbers from the charts. Do NOT put strategic recommendations ("cần", "nên", "đề xuất") in these sections.
3. Write in Vietnamese.

Return EXACTLY this format:

## CONCLUSION
[Tóm tắt 2-3 câu về bức tranh tổng thể rút ra từ các biểu đồ]

## BASIC INSIGHTS
- [Insight 1 từ biểu đồ kèm số liệu & tỷ trọng cụ thể]
- [Insight 2 từ biểu đồ kèm số liệu cụ thể]
- [Insight 3 từ biểu đồ kèm số liệu cụ thể]

## PARADOXICAL INSIGHTS
- [Điểm nghịch lý / chênh lệch bất thường khi đối chiếu các biểu đồ với nhau, hoặc "Không phát hiện nghịch lý rõ rệt giữa các biểu đồ hiện tại."]
"""
    raw_ins, used_ins_key = ask_llm(prompt_insights, role="insight")
    insights_data = parse_insights_output(raw_ins)

    prompt_strategy = f"""
You are the CHIEF BUSINESS STRATEGIST.
Based STRICTLY on the Insights extracted from the Power BI charts below, formulate an actionable Strategic Plan and Outlook across Short Term, Medium Term, and Long Term.

DATASET: {dataset_label}

KPI CARDS:
{kpi_cards}

EXTRACTED CHART INSIGHTS:
- Summary: {insights_data.get('answer', '')}
- Basic Insights: {insights_data.get('basic_insights', [])}
- Paradoxical Insights: {insights_data.get('paradoxical_insights', [])}

CRITICAL INSTRUCTIONS:
1. Every strategic action MUST directly address a specific insight or bottleneck identified in the charts above.
2. Provide 1-2 concrete recommendations for EACH horizon (SHORT TERM, MEDIUM TERM, LONG TERM).
3. Provide an OUTLOOK block with 3 bullets (OUTLOOK, KPI, CONFIDENCE) for each horizon.
4. Write in Vietnamese.

Return EXACTLY this format:

## SHORT TERM
- [Hành động ngắn hạn 1 gắn trực tiếp với insight biểu đồ]

## SHORT TERM OUTLOOK
- OUTLOOK: IMPROVE | MIXED | UNCERTAIN | WORSEN — [lý do]
- KPI: [tên chỉ số đo lường]
- CONFIDENCE: LOW | MEDIUM | HIGH — [lý do]

## MEDIUM TERM
- [Hành động trung hạn 2 gắn trực tiếp với insight biểu đồ]

## MEDIUM TERM OUTLOOK
- OUTLOOK: IMPROVE | MIXED | UNCERTAIN | WORSEN — [lý do]
- KPI: [tên chỉ số đo lường]
- CONFIDENCE: LOW | MEDIUM | HIGH — [lý do]

## LONG TERM
- [Hành động dài hạn 3 gắn trực tiếp với insight biểu đồ]

## LONG TERM OUTLOOK
- OUTLOOK: IMPROVE | MIXED | UNCERTAIN | WORSEN — [lý do]
- KPI: [tên chỉ số đo lường]
- CONFIDENCE: LOW | MEDIUM | HIGH — [lý do]

## LIMITATIONS
- [Lưu ý về phạm vi dữ liệu biểu đồ]
"""
    raw_strat, used_strat_key = ask_llm(prompt_strategy, role="strategy")
    strat_data = parse_strategy_output(raw_strat)

    return {
        "answer": insights_data["answer"],
        "basic_insights": insights_data["basic_insights"],
        "paradoxical_insights": insights_data["paradoxical_insights"],
        "strategy": strat_data["strategy"],
        "forecast": strat_data["forecast"],
        "limitations": strat_data["limitations"],
        "used_keys": f"{used_ins_key} -> {used_strat_key}",
        "generated_at": datetime.datetime.now().strftime("%d/%m/%Y %H:%M")
    }

# ---------- Stage 1: Analyst (Dùng API Key 1 - Truy vấn & Top N) -------------
def analyst_plan(question, history_text, schema_text, max_queries=2):
    prompt = f"""
You are the BI PIVOT & TOP-N ANALYST stage.

USER QUESTION:
{question}

RECENT CONTEXT:
{history_text}

AVAILABLE TABLES & COLUMNS:
{schema_text}

Create 1 to {max_queries} PIVOT-STYLE or TOP-N analytical queries that directly answer the user's request.

RULES:
- Use SQLite SELECT/WITH syntax only.
- Always wrap column names with spaces, accents, or special characters in double quotes, e.g. "Doanh thu", "Khu vực".
- Use ONLY tables and columns that literally exist in AVAILABLE TABLES & COLUMNS above.
- If the user asks for "Top 3", "Top 5", "Top 10", etc., sort descending (`ORDER BY ... DESC`) and apply the exact `LIMIT N`.
- For general pivot questions, group by 1-2 dimensions and compute COUNT, SUM, AVG.

Return ONLY markdown blocks in this exact format (no extra prose):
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

Rules:
- SQLite SELECT/WITH only.
- Wrap column names in double quotes `"col_name"`.
- Use ONLY existing tables/columns.
- Keep the SAME ID for each repaired query.

Return ONLY markdown blocks like:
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
            repaired_result = execute_plan([replacement], tables)[0]
            new_results.append(repaired_result)
        else:
            new_results.append(old_item)
    return new_results

# ---------- Stage 2: Insights & Paradox Hunter (Dùng API Key 2 / Key chính) -
def paradox_plan(question, primary, schema_text):
    evidence = [{"id": x["id"], "title": x["title"], "rows": x["records"][:6]} for x in primary]
    prompt = f"""
You are the PARADOX HUNTER.
USER QUESTION: {question}
PRIMARY PIVOT EVIDENCE: {evidence}
AVAILABLE TABLES & COLUMNS: {schema_text}

Create 1 to 2 BROAD cross-tab queries that could reveal a surprising reversal or hidden anomaly.
Rules:
- SQLite SELECT/WITH syntax only.
- Wrap column names with spaces/accents in double quotes `"col_name"`.
- Use ONLY real tables/columns from AVAILABLE TABLES & COLUMNS.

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
You are the SENIOR DATA INSIGHTS ANALYST.

USER QUESTION:
{question}

PRIMARY PIVOT EVIDENCE:
{p}

PARADOX TEST RESULTS:
{t}

CRITICAL INSTRUCTIONS:
1. GROUNDED IN DATA ONLY: Base all numbers and facts strictly on the tables above.
2. FACTS ONLY: 'BASIC INSIGHTS' and 'PARADOXICAL INSIGHTS' must contain ONLY descriptive facts and numbers. Do NOT write strategic recommendations or action verbs ("cần", "nên", "đề xuất") here.

Return EXACTLY this format:

## CONCLUSION
[Short summary of key findings]

## BASIC INSIGHTS
- [Fact 1 with specific numbers]
- [Fact 2 with specific numbers]

## TEST JUDGMENTS
- [T1] SUPPORTED: ...

## PARADOXICAL INSIGHTS
- [Surprising reversal/anomaly with numbers, or "Không có insight nghịch lý đủ chắc được xác minh trong lượt này."]

Use the user's language (Vietnamese if user asked in Vietnamese).
"""
    raw, used_key = ask_llm(prompt, role="insight")
    return parse_insights_output(raw), used_key

# ---------- Stage 3: Hoạch định Chiến lược & Dự báo (Dùng API Key 3 / Key chính)
def generate_strategy_report(question, primary, insights_data):
    p = [{"id": x["id"], "title": x["title"], "rows": x["records"][:8]} for x in primary if x["records"]]
    prompt = f"""
You are the CHIEF BUSINESS STRATEGIST.

USER QUESTION:
{question}

PIVOT DATA SUMMARY:
{p}

VERIFIED INSIGHTS:
- Summary: {insights_data.get('answer', '')}
- Basic Insights: {insights_data.get('basic_insights', [])}
- Paradoxical Insights: {insights_data.get('paradoxical_insights', [])}

CRITICAL INSTRUCTIONS:
1. Generate 1-2 concrete, actionable strategic recommendations for EVERY time horizon (SHORT TERM, MEDIUM TERM, LONG TERM) based strictly on the data and insights above.
2. For each horizon, provide an OUTLOOK block with 3 bullets: OUTLOOK, KPI, CONFIDENCE.

Return EXACTLY this format:

## SHORT TERM
- [Actionable solution 1]

## SHORT TERM OUTLOOK
- OUTLOOK: IMPROVE | MIXED | UNCERTAIN | WORSEN — [reason]
- KPI: [kpi name]
- CONFIDENCE: LOW | MEDIUM | HIGH — [reason]

## MEDIUM TERM
- [Actionable solution 2]

## MEDIUM TERM OUTLOOK
- OUTLOOK: IMPROVE | MIXED | UNCERTAIN | WORSEN — [reason]
- KPI: [kpi name]
- CONFIDENCE: LOW | MEDIUM | HIGH — [reason]

## LONG TERM
- [Actionable solution 3]

## LONG TERM OUTLOOK
- OUTLOOK: IMPROVE | MIXED | UNCERTAIN | WORSEN — [reason]
- KPI: [kpi name]
- CONFIDENCE: LOW | MEDIUM | HIGH — [reason]

## LIMITATIONS
- [Data limitation or scope note]

Use the user's language (Vietnamese if user asked in Vietnamese).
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

# ---------- Workflow Orchestrator (Tab 4 Chat) ------------------------------
def empty_strategy():
    return {"short_term": [], "medium_term": [], "long_term": []}

def empty_forecast():
    return {"short_term": [], "medium_term": [], "long_term": []}

def err_result(message, trace, primary=None, tests=None):
    return {
        "answer": message, "basic_insights": [], "paradoxical_insights": [],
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
        "FULL (Truy vấn -> Insights -> Chiến lược)" if want_strategy
        else ("INSIGHTS (Truy vấn -> Insights)" if want_insight else "FAST QUERY & TOP-N")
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
            "answer": _build_fast_pivot_summary(usable),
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
        return err_result(friendly_error(e, "Tìm Insights"), trace, primary, tests)

    if not want_strategy:
        return {
            "answer": insights_data["answer"],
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
        "answer": insights_data["answer"],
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
# ---------- VẼ BIỂU ĐỒ PNG CHẤT LƯỢNG CAO ĐỂ CHÈN VÀO WORD & PDF -------------
# ==============================================================================
def _find_unicode_fonts():
    regular_candidates = [
        Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"),
        Path("/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf"),
        Path("/usr/share/fonts/truetype/noto/NotoSans-Regular.ttf"),
        Path("C:/Windows/Fonts/arial.ttf"),
        Path("/System/Library/Fonts/Supplemental/Arial.ttf"),
    ]
    bold_candidates = [
        Path("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
        Path("/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf"),
        Path("/usr/share/fonts/truetype/noto/NotoSans-Bold.ttf"),
        Path("C:/Windows/Fonts/arialbd.ttf"),
        Path("/System/Library/Fonts/Supplemental/Arial Bold.ttf"),
    ]
    reg = next((str(p) for p in regular_candidates if p.exists()), None)
    bold = next((str(p) for p in bold_candidates if p.exists()), reg)
    return reg, bold

@st.cache_data(show_spinner=False)
def build_chart_png(records: list, chart_type: str, x_col: str, y_col: str, color_col: str, title: str) -> bytes:
    """Vẽ biểu đồ PNG bằng Matplotlib hỗ trợ đầy đủ tiếng Việt để nhúng vào Word và PDF."""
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
    palette = ["#2563eb", "#0ea5e9", "#10b981", "#f59e0b", "#ef4444", "#8b5cf6", "#ec4899", "#14b8a6"]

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
                ax.plot(x_labels, y_vals, marker="o", linewidth=2.2, color="#2563eb")
            ax.grid(True, linestyle="--", alpha=0.35)

        elif c_type == "Area":
            ax.fill_between(range(len(x_labels)), y_vals, color="#3b82f6", alpha=0.3)
            ax.plot(range(len(x_labels)), y_vals, marker="o", linewidth=2, color="#2563eb")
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
                ax.scatter(x_labels, y_vals, s=55, color="#2563eb")
            ax.grid(True, linestyle="--", alpha=0.35)

        else:  # Bar (Default)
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
                bars = ax.bar(range(len(x_labels)), y_vals, color="#2563eb", width=0.62)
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

def build_chart_spec_from_df(df: pd.DataFrame, title: str) -> dict:
    if df is None or df.empty or len(df.columns) < 2:
        return {}
    num_cols = df.select_dtypes(include="number").columns.tolist()
    if not num_cols:
        return {}
    non_num = [c for c in df.columns if c not in num_cols]
    x_col = non_num[0] if non_num else df.columns[0]
    y_col = num_cols[0]
    c_type = "Line" if any(k in x_col.lower() for k in ["tháng", "month", "date", "ngày", "năm"]) else "Bar"
    return {
        "title": title,
        "chart_type": c_type,
        "x_col": x_col,
        "y_col": y_col,
        "color_col": None,
        "records": df.head(25).to_dict(orient="records")
    }

def collect_dashboard_assets(instant_pivots: list):
    """Gom toàn bộ Bảng Pivot & Biểu đồ hiện có từ Tab 2 để phân tích Insights hoặc xuất báo cáo."""
    combined_pivots = []
    latest_pv = st.session_state.get("latest_custom_pivot")
    latest_pv_title = st.session_state.get("latest_custom_pivot_title") or "Bảng Pivot tùy chỉnh (Tab 2)"
    if latest_pv is not None and not latest_pv.empty:
        combined_pivots.append({
            "id": "PV_CUSTOM",
            "title": latest_pv_title,
            "records": latest_pv.to_dict(orient="records"),
            "columns": latest_pv.columns.tolist()
        })
    combined_pivots.extend(instant_pivots)

    all_chart_specs = []
    seen_titles = set()

    main_chart = st.session_state.get("latest_main_chart_spec")
    if main_chart and main_chart.get("records"):
        all_chart_specs.append(main_chart)
        seen_titles.add(main_chart["title"])

    if latest_pv is not None and not latest_pv.empty:
        custom_chart = build_chart_spec_from_df(latest_pv, f"Biểu đồ Pivot tùy chỉnh: {latest_pv_title}")
        if custom_chart and custom_chart["title"] not in seen_titles:
            all_chart_specs.append(custom_chart)
            seen_titles.add(custom_chart["title"])

    for pv_item in instant_pivots:
        df_inst = pd.DataFrame(pv_item.get("records", []))
        inst_chart = build_chart_spec_from_df(df_inst, f"{pv_item['id']} — {pv_item['title']}")
        if inst_chart and inst_chart["title"] not in seen_titles:
            all_chart_specs.append(inst_chart)
            seen_titles.add(inst_chart["title"])

    return combined_pivots, all_chart_specs

# ==============================================================================
# ---------- XUẤT BÁO CÁO WORD (.DOCX), PDF (.PDF) & EXCEL (.XLSX) ĐẦY ĐỦ ------
# ==============================================================================
def _clean_md(text: str) -> str:
    cleaned = re.sub(r"\*\*(.*?)\*\*", r"\1", str(text))
    cleaned = re.sub(r"`(.*?)`", r"\1", cleaned)
    cleaned = re.sub(r"[\r\t]+", " ", cleaned)
    return cleaned.strip()

def _strip_accents(text: str) -> str:
    replacements = {
        "đ": "d", "Đ": "D", "×": "x", "—": "-", "–": "-",
        "→": "->", "←": "<-", "•": "-", "“": '"', "”": '"', "’": "'"
    }
    for k, v in replacements.items():
        text = text.replace(k, v)
    nfkd = unicodedata.normalize("NFKD", text)
    ascii_only = "".join(c for c in nfkd if not unicodedata.combining(c))
    return ascii_only.encode("latin-1", errors="ignore").decode("latin-1")

def _soft_wrap_long_tokens(text: str, max_len: int = 45) -> str:
    words = text.split(" ")
    wrapped = []
    for w in words:
        if len(w) > max_len:
            wrapped.append(" ".join(w[i:i + max_len] for i in range(0, len(w), max_len)))
        else:
            wrapped.append(w)
    return " ".join(wrapped)

def build_docx_report(question: str, r: dict) -> bytes:
    if not HAS_DOCX:
        raise RuntimeError("Thiếu thư viện python-docx trong requirements.txt")

    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Arial"
    style.font.size = Pt(11)

    has_ins = bool(r.get("has_insights"))
    has_str = bool(r.get("has_strategy"))
    title_text = r.get("report_title") or "BÁO CÁO PHÂN TÍCH DỮ LIỆU, POWER BI & PIVOT TABLE"
    doc.add_heading(title_text, level=0)

    now_str = datetime.datetime.now().strftime("%d/%m/%Y %H:%M")
    doc.add_paragraph(f"Thời gian xuất báo cáo: {now_str}")
    if question:
        p_q = doc.add_paragraph()
        p_q.add_run("Nguồn / Yêu cầu phân tích: ").bold = True
        p_q.add_run(_clean_md(question))

    if r.get("is_vision"):
        doc.add_heading("Kết quả phân tích biểu đồ (AI Vision)", level=1)
        for line in str(r.get("answer", "")).splitlines():
            if line.strip():
                doc.add_paragraph(_clean_md(line))
        buf = io.BytesIO()
        doc.save(buf)
        return buf.getvalue()

    sec_num = 1

    # BƯỚC 1: PHÂN TÍCH SƠ BỘ DỮ LIỆU
    prelim = r.get("preliminary_data")
    if prelim and prelim.get("tables_info"):
        doc.add_heading(f"{sec_num}. Đọc dữ liệu & Phân tích sơ bộ", level=1)
        sec_num += 1
        doc.add_paragraph(_clean_md(prelim.get("overview", "")))
        for line in prelim.get("narrative", []):
            doc.add_paragraph(_clean_md(line), style="List Bullet")
        if r.get("ai_prelim_summary"):
            p_ai = doc.add_paragraph()
            p_ai.add_run("Nhận định sơ bộ từ AI: ").bold = True
            p_ai.add_run(_clean_md(r["ai_prelim_summary"]))

        tbl_meta = doc.add_table(rows=1, cols=5)
        tbl_meta.style = "Table Grid"
        headers = ["Tên bảng", "Số hàng", "Số cột", "Ô trống", "Phạm vi thời gian"]
        for idx, h in enumerate(headers):
            tbl_meta.rows[0].cells[idx].text = h
        for t_info in prelim["tables_info"]:
            rc = tbl_meta.add_row().cells
            rc[0].text = str(t_info["name"])
            rc[1].text = f"{t_info['rows']:,}"
            rc[2].text = str(t_info["cols"])
            rc[3].text = f"{t_info['missing']:,}"
            rc[4].text = str(t_info["date_range"])

    # BƯỚC 2A: CHỈ SỐ TỔNG QUÁT POWER BI (KPI CARDS)
    kpi_cards = r.get("kpi_cards") or []
    if kpi_cards:
        doc.add_heading(f"{sec_num}. Chỉ số tổng quát Power BI (KPI Cards)", level=1)
        sec_num += 1
        tbl_kpi = doc.add_table(rows=1, cols=3)
        tbl_kpi.style = "Table Grid"
        tbl_kpi.rows[0].cells[0].text = "Chỉ số KPI"
        tbl_kpi.rows[0].cells[1].text = "Giá trị tổng quát"
        tbl_kpi.rows[0].cells[2].text = "Ghi chú chi tiết"
        for card in kpi_cards:
            rc = tbl_kpi.add_row().cells
            rc[0].text = _clean_md(card.get("title", ""))
            rc[1].text = _clean_md(card.get("value", ""))
            rc[2].text = _clean_md(card.get("sub", ""))

    # BƯỚC 2B: TOÀN BỘ BIỂU ĐỒ POWER BI
    chart_specs = [c for c in (r.get("chart_specs") or []) if c and c.get("records")]
    if chart_specs:
        doc.add_heading(f"{sec_num}. Biểu đồ trực quan hóa Power BI ({len(chart_specs)} biểu đồ)", level=1)
        sec_num += 1
        for idx_c, c_spec in enumerate(chart_specs, 1):
            png_bytes = build_chart_png(
                c_spec.get("records", []),
                c_spec.get("chart_type", "Bar"),
                c_spec.get("x_col", ""),
                c_spec.get("y_col", ""),
                c_spec.get("color_col"),
                c_spec.get("title", f"Biểu đồ {idx_c}")
            )
            if png_bytes:
                doc.add_heading(f"Biểu đồ {idx_c}: {c_spec.get('title', '')}", level=2)
                doc.add_picture(io.BytesIO(png_bytes), width=Inches(6.2))

    # BƯỚC 2C: TẤT CẢ BẢNG SỐ LIỆU PIVOT TABLE
    valid_pivots = [x for x in r.get("primary_analyses", []) if x.get("records")]
    if valid_pivots:
        doc.add_heading(f"{sec_num}. Toàn bộ bảng số liệu Pivot Table ({len(valid_pivots)} bảng)", level=1)
        sec_num += 1
        for item in valid_pivots:
            doc.add_heading(f"{item['id']} - {item['title']}", level=2)
            df_p = pd.DataFrame(item["records"]).head(35)
            tbl = doc.add_table(rows=1, cols=len(df_p.columns))
            tbl.style = "Table Grid"
            for c_idx, col_name in enumerate(df_p.columns):
                tbl.rows[0].cells[c_idx].text = str(col_name)
            for _, row_vals in df_p.iterrows():
                row_cells = tbl.add_row().cells
                for c_idx, val in enumerate(row_vals):
                    row_cells[c_idx].text = "" if pd.isna(val) else str(val)

    # BƯỚC 3A: INSIGHTS RÚT RA TỪ CÁC BIỂU ĐỒ & DỮ LIỆU
    if has_ins:
        doc.add_heading(f"{sec_num}. Insights phân tích từ biểu đồ & số liệu", level=1)
        sec_num += 1
        if r.get("answer"):
            for line in str(r.get("answer", "")).splitlines():
                if line.strip():
                    doc.add_paragraph(_clean_md(line))
        doc.add_heading("Insights cơ bản (Basic Insights)", level=2)
        for item in r.get("basic_insights") or []:
            doc.add_paragraph(_clean_md(item), style="List Bullet")
        for j in r.get("judgments", []):
            tag = "SUPPORTED" if j.get("supported") else "NOT SUPPORTED"
            doc.add_paragraph(f"[{j.get('id')}] {tag}: {_clean_md(j.get('reason', ''))}", style="List Bullet")
        doc.add_heading("Insights nghịch lý & điểm bất thường (Paradoxical Insights)", level=2)
        for item in r.get("paradoxical_insights") or []:
            doc.add_paragraph(_clean_md(item), style="List Bullet")
    elif r.get("answer"):
        doc.add_heading(f"{sec_num}. Tóm tắt tổng hợp", level=1)
        sec_num += 1
        for line in str(r.get("answer", "")).splitlines():
            if line.strip():
                doc.add_paragraph(_clean_md(line))

    # BƯỚC 3B: HOẠCH ĐỊNH CHIẾN LƯỢC & DỰ BÁO TỪ INSIGHTS TRÊN
    if has_str:
        doc.add_heading(f"{sec_num}. Hoạch định chiến lược & Dự báo (Từ Insights biểu đồ)", level=1)
        sec_num += 1
        strat = r.get("strategy", empty_strategy())
        fore = r.get("forecast", empty_forecast())
        horizons = [
            ("Ngắn hạn (Short Term)", "short_term"),
            ("Trung hạn (Medium Term)", "medium_term"),
            ("Dài hạn (Long Term)", "long_term"),
        ]
        for label, key in horizons:
            doc.add_heading(label, level=2)
            for act in strat.get(key) or ["Chưa có đề xuất."]:
                doc.add_paragraph(_clean_md(act), style="List Bullet")
            for out_line in fore.get(key) or []:
                p_out = doc.add_paragraph(style="List Bullet")
                p_out.add_run(_clean_md(out_line)).italic = True

        if r.get("limitations"):
            doc.add_heading(f"{sec_num}. Giới hạn dữ liệu & Diễn giải", level=1)
            for lim in r["limitations"]:
                doc.add_paragraph(_clean_md(lim), style="List Bullet")

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()

def build_pdf_report(question: str, r: dict) -> bytes:
    if not HAS_FPDF:
        raise RuntimeError("Thiếu thư viện fpdf2 trong requirements.txt")

    pdf = FPDF()
    pdf.set_margins(left=14, top=14, right=14)
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()

    effective_w = pdf.w - pdf.l_margin - pdf.r_margin

    reg_font, bold_font = _find_unicode_fonts()
    if reg_font:
        pdf.add_font("UniFont", "", reg_font)
        pdf.add_font("UniFont", "B", bold_font)
        font_family = "UniFont"
    else:
        font_family = "Helvetica"

    def prepare_txt(text: str) -> str:
        t = _soft_wrap_long_tokens(_clean_md(text), max_len=45)
        t = _strip_accents(t) if font_family == "Helvetica" else t
        return t.strip()

    def write_heading(text, size=12.5):
        txt = prepare_txt(text)
        if not txt:
            return
        pdf.ln(3)
        pdf.set_x(pdf.l_margin)
        pdf.set_font(font_family, "B", size)
        pdf.multi_cell(effective_w, 7, txt)
        pdf.ln(1)
        pdf.set_x(pdf.l_margin)

    def write_body(text, bullet=False):
        txt = prepare_txt(text)
        if not txt:
            return
        pdf.set_x(pdf.l_margin)
        pdf.set_font(font_family, "", 9.8)
        prefix = "- " if bullet else ""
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
        pdf.set_fill_color(230, 236, 245)
        for c in cols:
            label = prepare_txt(c)[:max_chars]
            pdf.cell(col_w, 6.5, label, border=1, fill=True)
        pdf.ln()
        pdf.set_x(pdf.l_margin)

        pdf.set_font(font_family, "", 7.8)
        for _, row in df_show.iterrows():
            pdf.set_x(pdf.l_margin)
            for c in df_show.columns:
                val = "" if pd.isna(row[c]) else str(row[c])
                cell_txt = prepare_txt(val)[:max_chars]
                pdf.cell(col_w, 6, cell_txt, border=1)
            pdf.ln()
        pdf.ln(2)
        pdf.set_x(pdf.l_margin)

    has_ins = bool(r.get("has_insights"))
    has_str = bool(r.get("has_strategy"))
    title_text = r.get("report_title") or "BÁO CÁO PHÂN TÍCH DỮ LIỆU, POWER BI & PIVOT TABLE"
    write_heading(title_text, size=14)

    now_str = datetime.datetime.now().strftime("%d/%m/%Y %H:%M")
    write_body(f"Thời gian xuất báo cáo: {now_str}")
    if question:
        write_body(f"Nguồn / Yêu cầu phân tích: {question}")
    pdf.ln(2)

    if r.get("is_vision"):
        write_heading("Kết quả phân tích biểu đồ (AI Vision)", size=12)
        for line in str(r.get("answer", "")).splitlines():
            if line.strip():
                write_body(line)
        return bytes(pdf.output())

    sec_num = 1

    # BƯỚC 1: PHÂN TÍCH SƠ BỘ
    prelim = r.get("preliminary_data")
    if prelim and prelim.get("tables_info"):
        write_heading(f"{sec_num}. Đọc dữ liệu & Phân tích sơ bộ", size=12)
        sec_num += 1
        write_body(prelim.get("overview", ""))
        for line in prelim.get("narrative", []):
            write_body(line, bullet=True)
        if r.get("ai_prelim_summary"):
            write_body(f"Nhận định sơ bộ từ AI: {r['ai_prelim_summary']}")

    # BƯỚC 2A: CHỈ SỐ TỔNG QUÁT POWER BI
    kpi_cards = r.get("kpi_cards") or []
    if kpi_cards:
        write_heading(f"{sec_num}. Chỉ số tổng quát Power BI (KPI Cards)", size=12)
        sec_num += 1
        for card in kpi_cards:
            sub_txt = f" ({card.get('sub')})" if card.get("sub") else ""
            write_body(f"{card.get('title', '')}: {card.get('value', '')}{sub_txt}", bullet=True)

    # BƯỚC 2B: TOÀN BỘ BIỂU ĐỒ POWER BI
    chart_specs = [c for c in (r.get("chart_specs") or []) if c and c.get("records")]
    if chart_specs:
        write_heading(f"{sec_num}. Biểu đồ trực quan hóa Power BI ({len(chart_specs)} biểu đồ)", size=12)
        sec_num += 1
        for idx_c, c_spec in enumerate(chart_specs, 1):
            png_bytes = build_chart_png(
                c_spec.get("records", []),
                c_spec.get("chart_type", "Bar"),
                c_spec.get("x_col", ""),
                c_spec.get("y_col", ""),
                c_spec.get("color_col"),
                c_spec.get("title", f"Biểu đồ {idx_c}")
            )
            if png_bytes:
                write_heading(f"Biểu đồ {idx_c}: {c_spec.get('title', '')}", size=10.5)
                img_w = effective_w
                img_h = img_w * 0.50
                if pdf.get_y() + img_h > pdf.page_break_trigger:
                    pdf.add_page()
                pdf.set_x(pdf.l_margin)
                pdf.image(io.BytesIO(png_bytes), x=pdf.l_margin, y=pdf.get_y(), w=img_w)
                pdf.set_y(pdf.get_y() + img_h + 4)
                pdf.set_x(pdf.l_margin)

    # BƯỚC 2C: TẤT CẢ BẢNG SỐ LIỆU PIVOT TABLE
    valid_pivots = [x for x in r.get("primary_analyses", []) if x.get("records")]
    if valid_pivots:
        write_heading(f"{sec_num}. Toàn bộ bảng số liệu Pivot Table ({len(valid_pivots)} bảng)", size=12)
        sec_num += 1
        for item in valid_pivots:
            write_heading(f"{item['id']} - {item['title']}", size=10.5)
            write_pivot_table(pd.DataFrame(item["records"]))

    # BƯỚC 3A: INSIGHTS RÚT RA TỪ BIỂU ĐỒ
    if has_ins:
        write_heading(f"{sec_num}. Insights phân tích từ biểu đồ & số liệu", size=12)
        sec_num += 1
        if r.get("answer"):
            for line in str(r.get("answer", "")).splitlines():
                if line.strip():
                    write_body(line)
        write_heading("* Insights cơ bản:", size=10.5)
        for item in r.get("basic_insights") or []:
            write_body(item, bullet=True)
        for j in r.get("judgments", []):
            tag = "SUPPORTED" if j.get("supported") else "NOT SUPPORTED"
            write_body(f"[{j.get('id')}] {tag}: {j.get('reason', '')}", bullet=True)
        write_heading("* Insights nghịch lý & điểm bất thường:", size=10.5)
        for item in r.get("paradoxical_insights") or []:
            write_body(item, bullet=True)
    elif r.get("answer"):
        write_heading(f"{sec_num}. Tóm tắt tổng hợp", size=12)
        sec_num += 1
        for line in str(r.get("answer", "")).splitlines():
            if line.strip():
                write_body(line)

    # BƯỚC 3B: HOẠCH ĐỊNH CHIẾN LƯỢC & DỰ BÁO
    if has_str:
        write_heading(f"{sec_num}. Hoạch định chiến lược & Dự báo (Từ Insights biểu đồ)", size=12)
        sec_num += 1
        strat = r.get("strategy", empty_strategy())
        fore = r.get("forecast", empty_forecast())
        for label, key in [("Ngắn hạn", "short_term"), ("Trung hạn", "medium_term"), ("Dài hạn", "long_term")]:
            write_heading(f"* {label}:", size=11)
            for act in strat.get(key) or ["Chưa có đề xuất."]:
                write_body(act, bullet=True)
            for out_line in fore.get(key) or []:
                write_body(out_line, bullet=True)

        if r.get("limitations"):
            write_heading(f"{sec_num}. Giới hạn dữ liệu & Diễn giải", size=12)
            for lim in r["limitations"]:
                write_body(lim, bullet=True)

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

    # 1. TẢI LÊN BẤT KỲ FILE EXCEL / CSV NÀO
    st.markdown("📂 **1. Nguồn dữ liệu (Excel / CSV)**")
    uploaded_dataset = st.file_uploader(
        "Tải lên file Excel hoặc CSV bất kỳ:",
        type=["xlsx", "xls", "csv"],
        help="Tự động phân tích sơ bộ, dựng thẻ KPI Power BI & Pivot Table."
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

    # 2. CẤU HÌNH GOOGLE AI STUDIO API KEY (CHỈ CẦN 1 KEY LÀ CHẠY ĐỦ MỌI TÍNH NĂNG)
    st.markdown("🔑 **2. Cấu hình Google AI Studio Key**")
    k1_in = st.text_input(
        "API Key chính (Dùng cho toàn bộ hệ thống):",
        value=st.session_state["api_key_query"],
        type="password",
        placeholder="AIzaSy... (Chỉ cần dán 1 Key ở đây)"
    )

    with st.expander("⚙️ Tùy chọn tách riêng Key 2 & Key 3 (nếu dùng tần suất cao)"):
        k2_in = st.text_input(
            "Key 2 — Tìm Insights (Để trống = dùng Key chính):",
            value=st.session_state["api_key_insight"],
            type="password",
            placeholder="AIzaSy... (Tùy chọn)"
        )
        k3_in = st.text_input(
            "Key 3 — Hoạch định Chiến lược (Để trống = dùng Key chính):",
            value=st.session_state["api_key_strategy"],
            type="password",
            placeholder="AIzaSy... (Tùy chọn)"
        )

    if st.button("✅ Lưu API Key", use_container_width=True):
        st.session_state["api_key_query"] = k1_in.strip()
        st.session_state["api_key_insight"] = k2_in.strip()
        st.session_state["api_key_strategy"] = k3_in.strip()
        st.rerun()

    if st.session_state["api_key_query"]:
        st.caption("🟢 Sẵn sàng chạy đầy đủ Insights, Chiến lược & Chat AI.")
    else:
        st.caption("⚪ Chưa nhập API Key (Tab 1 & Tab 2 vẫn chạy bình thường).")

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

# ---------- UI HELPERS (KPI CARDS + POWER BI + PIVOT) -----------------------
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

def render_audit(r):
    t = r.get("stage_trace", {})
    with st.expander("🔍 Lộ trình xử lý AI"):
        st.markdown(f"- **Chế độ chạy:** {t.get('mode', 'FAST')}")
        st.markdown(f"- **1. Truy vấn & Top N:** {t.get('query_stage', 'UNKNOWN')}")
        st.markdown(f"- **2. Tìm Insights:** {t.get('insight_stage', 'SKIPPED')}")
        st.markdown(f"- **3. Hoạch định Chiến lược:** {t.get('strategy_stage', 'SKIPPED')}")

def render_powerbi_and_pivot_section(pivots_list, key_prefix, raw_tables, save_to_session=False):
    frames = []
    for item in (pivots_list or []):
        df = pd.DataFrame(item.get("records", []))
        if not df.empty:
            frames.append((item, df))

    all_sources = {}
    for tbl_name, df_raw in (raw_tables or {}).items():
        if not df_raw.empty:
            all_sources[f"Dữ liệu gốc: {tbl_name}"] = df_raw
    for item, df in frames:
        all_sources[f"{item['id']} — {item['title']}"] = df

    if not all_sources:
        st.info("Chưa có dữ liệu để dựng Power BI & Pivot Table.")
        return [], None, ""

    # ==========================================================
    # PHẦN A: THẺ KPI TỔNG QUÁT & BIỂU ĐỒ POWER BI
    # ==========================================================
    st.markdown("### 1️⃣ Chỉ số tổng quát & Biểu đồ Power BI")
    col_graph, col_controls = st.columns([3, 1])

    with col_controls:
        st.markdown("**⚙️ Bộ lọc & Tùy chỉnh Visual**")
        selected_label = st.selectbox("Nguồn dữ liệu", list(all_sources.keys()), key=f"{key_prefix}_viz_source")
        df = all_sources[selected_label]
        numeric_cols = df.select_dtypes(include="number").columns.tolist()

        if not numeric_cols:
            st.warning("Bảng này không có cột số.")
            plot_df = df.copy()
            chart_type = "Table"
            show_table = False
            x_col = df.columns[0]
            y_col = None
            color_col = None
        else:
            all_cols = df.columns.tolist()
            categorical_cols = [c for c in all_cols if c not in numeric_cols]
            default_x = categorical_cols[0] if categorical_cols else all_cols[0]

            chart_type = st.selectbox(
                "Kiểu biểu đồ",
                ["Bar", "Line", "Scatter", "Area", "Pie / Donut", "Table"],
                key=f"{key_prefix}_viz_type"
            )
            x_col = st.selectbox("Trục X / Nhóm", all_cols, index=all_cols.index(default_x), key=f"{key_prefix}_viz_x")
            y_col = st.selectbox("Trục Y / Giá trị", numeric_cols, key=f"{key_prefix}_viz_y")
            color_options = ["(Không chia màu)"] + [c for c in categorical_cols if c != x_col]
            color_choice = st.selectbox("Phân nhóm màu (Legend)", color_options, key=f"{key_prefix}_viz_color")
            color_col = None if color_choice == "(Không chia màu)" else color_choice

            top_n = st.number_input(
                "Top N",
                min_value=3,
                max_value=max(3, min(100, len(df))),
                value=min(15, max(3, len(df))),
                step=1,
                key=f"{key_prefix}_viz_topn"
            )
            sort_mode = st.selectbox("Sắp xếp theo Y", ["Không sắp xếp", "Cao → thấp", "Thấp → cao"], key=f"{key_prefix}_viz_sort")
            show_table = st.checkbox("Hiện bảng dữ liệu bên dưới", value=False, key=f"{key_prefix}_viz_table_toggle")

            plot_df = df.copy()
            if x_col not in numeric_cols:
                values = [v for v in plot_df[x_col].dropna().astype(str).unique().tolist()]
                if 1 < len(values) <= 80:
                    chosen = st.multiselect(
                        f"Slicer lọc {x_col}",
                        values,
                        default=[],
                        placeholder="Để trống = giữ tất cả",
                        key=f"{key_prefix}_viz_filter"
                    )
                    if chosen:
                        plot_df = plot_df[plot_df[x_col].astype(str).isin(chosen)]

            if sort_mode == "Cao → thấp":
                plot_df = plot_df.sort_values(y_col, ascending=False)
            elif sort_mode == "Thấp → cao":
                plot_df = plot_df.sort_values(y_col, ascending=True)

            plot_df = plot_df.head(int(top_n))

    active_df_for_kpi = plot_df if not plot_df.empty else df
    kpi_cards = compute_powerbi_kpi_cards(
        active_df_for_kpi,
        primary_num_col=y_col,
        cat_col=x_col if x_col not in (numeric_cols or []) else None
    )

    with col_graph:
        render_powerbi_kpi_cards(kpi_cards)
        st.markdown("")

        if not numeric_cols:
            st.dataframe(plot_df, use_container_width=True, hide_index=True)
        elif plot_df.empty:
            st.warning("Bộ lọc hiện tại không còn quan sát nào để vẽ.")
        elif chart_type == "Table":
            st.dataframe(plot_df, use_container_width=True, hide_index=True)
        else:
            if chart_type == "Bar":
                fig = px.bar(plot_df, x=x_col, y=y_col, color=color_col, barmode="group", title=selected_label)
            elif chart_type == "Line":
                fig = px.line(plot_df, x=x_col, y=y_col, color=color_col, markers=True, title=selected_label)
            elif chart_type == "Scatter":
                fig = px.scatter(plot_df, x=x_col, y=y_col, color=color_col, title=selected_label)
            elif chart_type == "Area":
                fig = px.area(plot_df, x=x_col, y=y_col, color=color_col, title=selected_label)
            else:
                fig = px.pie(plot_df, names=x_col, values=y_col, hole=0.35, title=selected_label)

            fig.update_layout(hovermode="closest", margin=dict(l=20, r=20, t=55, b=20))
            st.plotly_chart(
                fig,
                use_container_width=True,
                config={"displaylogo": False, "scrollZoom": True, "modeBarButtonsToAdd": ["drawline", "drawrect", "eraseshape"]}
            )
            if show_table:
                st.dataframe(plot_df, use_container_width=True, hide_index=True)

    st.markdown("---")

    # ==========================================================
    # PHẦN B: INTERACTIVE PIVOT TABLE & ĐỀ XUẤT XOAY PIVOT
    # ==========================================================
    st.markdown("### 2️⃣ Interactive Pivot Table & Đề xuất góc nhìn xoay Pivot")

    p_col_table, p_col_cfg = st.columns([3, 1.2])
    with p_col_cfg:
        st.markdown("**🎛️ Cấu hình Pivot Fields**")
        p_src_name = st.selectbox("Chọn bảng dữ liệu", list(all_sources.keys()), key=f"{key_prefix}_pv_src")
        df_pv = all_sources[p_src_name].copy()
        all_pv_cols = df_pv.columns.tolist()
        col_classification = classify_table_columns(df_pv)
        num_pv_cols = col_classification["metrics"]
        cat_pv_cols = col_classification["categories"]
        date_pv_cols = col_classification["dates"]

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
        row_fields = st.multiselect(
            "Hàng (Rows)",
            all_pv_cols,
            default=default_rows,
            key=f"{key_prefix}_pv_rows"
        )
        col_candidates = [c for c in all_pv_cols if c not in row_fields]
        col_fields = st.multiselect(
            "Cột (Columns - Tùy chọn)",
            col_candidates,
            default=[],
            key=f"{key_prefix}_pv_cols"
        )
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
            st.caption("Cột chữ tự động dùng hàm Đếm (Count).")
        else:
            agg_label = st.selectbox("Phép tính (Summarize by)", list(agg_options.keys()), key=f"{key_prefix}_pv_agg")
        agg_func = agg_options[agg_label]
        show_margins = st.checkbox("Hiện hàng/cột Tổng cộng", value=True, key=f"{key_prefix}_pv_margins")

    pv_display = None
    pv_title_desc = ""

    with p_col_table:
        pivotable_dims = cat_pv_cols + date_pv_cols
        dims_str = ", ".join(f"`{c}`" for c in pivotable_dims[:8]) if pivotable_dims else "Chưa có cột phân nhóm rõ ràng"
        vals_str = ", ".join(f"`{c}`" for c in num_pv_cols[:8]) if num_pv_cols else "Chỉ đếm số dòng (Count)"
        st.info(
            f"**Các cột có thể xoay Pivot trong `{p_src_name}`:**\n"
            f"- **Chiều phân nhóm (Hàng/Cột):** {dims_str}\n"
            f"- **Chỉ số tính toán (Giá trị):** {vals_str}"
        )

        if not row_fields:
            st.warning("👈 Hãy chọn ít nhất 1 trường ở mục **Hàng (Rows)** hoặc bấm một nút **Đề xuất xoay Pivot nhanh** bên phải.")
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
                st.dataframe(pv_display, use_container_width=True, hide_index=True)
            except Exception as e:
                st.warning(f"Không thể xoay Pivot với tổ hợp cột hiện tại: {e}")

    if save_to_session:
        st.session_state["latest_kpi_cards"] = kpi_cards
        st.session_state["latest_custom_pivot"] = pv_display
        st.session_state["latest_custom_pivot_title"] = pv_title_desc
        if y_col and not plot_df.empty:
            st.session_state["latest_main_chart_spec"] = {
                "title": f"{selected_label} ({chart_type if chart_type != 'Table' else 'Bar'})",
                "chart_type": "Bar" if chart_type == "Table" else chart_type,
                "x_col": x_col,
                "y_col": y_col,
                "color_col": color_col,
                "records": plot_df.head(30).to_dict(orient="records")
            }
        else:
            st.session_state["latest_main_chart_spec"] = None

    return kpi_cards, pv_display, pv_title_desc

# ==============================================================================
# ---------- DYNAMIC BASELINE FORECAST (CHỈ HIỆN KHI YÊU CẦU CHIẾN LƯỢC) ------
# ==============================================================================
def _detect_time_and_kpi_candidates(tables: dict) -> list:
    candidates = []
    for tbl_name, df in (tables or {}).items():
        if df.empty or len(df) < 4:
            continue
        num_cols = df.select_dtypes(include="number").columns.tolist()
        if not num_cols:
            continue

        date_cols = [c for c in df.columns if c not in num_cols and _is_date_like(df, c)]
        for d_col in date_cols:
            parsed = pd.to_datetime(df[d_col], errors="coerce")
            if parsed.notna().sum() >= 4:
                candidates.append((tbl_name, d_col, num_cols))
    return candidates

def linear_projection_dynamic(df: pd.DataFrame, date_col: str, metric_col: str, agg_mode: str, horizon: int, lookback: int):
    work = df[[date_col, metric_col]].copy()
    work["_dt"] = pd.to_datetime(work[date_col], errors="coerce")
    work[metric_col] = pd.to_numeric(work[metric_col], errors="coerce")
    work = work.dropna(subset=["_dt", metric_col])
    if work.empty:
        return None, None

    work["month"] = work["_dt"].dt.to_period("M").dt.to_timestamp()
    if agg_mode == "Trung bình theo tháng":
        grouped = work.groupby("month", as_index=False)[metric_col].mean()
    else:
        grouped = work.groupby("month", as_index=False)[metric_col].sum()

    hist = grouped.sort_values("month").tail(int(lookback)).copy()
    if len(hist) < 4:
        return None, None

    y = hist[metric_col].astype(float).tolist()
    x = list(range(len(y)))
    x_mean = sum(x) / len(x)
    y_mean = sum(y) / len(y)
    denom = sum((v - x_mean) ** 2 for v in x)
    if denom == 0:
        return None, None

    slope = sum((xv - x_mean) * (yv - y_mean) for xv, yv in zip(x, y)) / denom
    intercept = y_mean - slope * x_mean

    last_month = hist["month"].iloc[-1]
    future_months = pd.date_range(last_month + pd.offsets.MonthBegin(1), periods=int(horizon), freq="MS")
    preds = [max(0.0, intercept + slope * (len(x) + i)) for i in range(int(horizon))]

    observed = hist.rename(columns={metric_col: "value"})[["month", "value"]]
    observed["series"] = "Thực tế (Observed)"
    projected = pd.DataFrame({"month": future_months, "value": preds, "series": "Dự báo tuyến tính (Projected)"})
    return pd.concat([observed, projected], ignore_index=True), slope

def render_baseline_forecast(key_prefix, raw_tables):
    st.markdown("### 🔮 Dự báo xu hướng tuyến tính (Baseline Trend Forecast)")
    candidates = _detect_time_and_kpi_candidates(raw_tables)
    if not candidates:
        st.info("File dữ liệu hiện tại không có cột ngày/tháng kèm cột số đủ dài (tối thiểu 4 tháng) để dựng dự báo.")
        return

    c1, c2, c3, c4 = st.columns([1.4, 1.2, 0.8, 0.8])
    with c1:
        source_opts = {f"{t} ({d})": (t, d, nums) for t, d, nums in candidates}
        chosen_src = st.selectbox("Bảng & Cột thời gian", list(source_opts.keys()), key=f"{key_prefix}_fc_src")
        tbl_name, date_col, num_cols = source_opts[chosen_src]
    with c2:
        metric_col = st.selectbox("Chỉ số KPI", num_cols, key=f"{key_prefix}_fc_metric")
    with c3:
        agg_mode = st.selectbox("Gom nhóm", ["Tổng theo tháng", "Trung bình theo tháng"], key=f"{key_prefix}_fc_agg")
    with c4:
        horizon = st.selectbox("Dự báo tiếp", [1, 3, 6], index=1, format_func=lambda n: f"{n} tháng", key=f"{key_prefix}_fc_horizon")

    plot_df, slope = linear_projection_dynamic(raw_tables[tbl_name], date_col, metric_col, agg_mode, horizon, lookback=12)
    if plot_df is None:
        st.info("Cần ít nhất 4 tháng dữ liệu hợp lệ để dự báo xu hướng tuyến tính.")
        return

    fig = px.line(plot_df, x="month", y="value", color="series", markers=True, title=f"{metric_col} ({agg_mode}) — Thực tế vs Dự báo")
    fig.update_layout(hovermode="x unified", margin=dict(l=20, r=20, t=55, b=20), legend_title_text="")
    st.plotly_chart(fig, use_container_width=True, config={"displaylogo": False, "scrollZoom": True})

    if slope > 0:
        st.success(f"Xu hướng: **{metric_col}** đang tăng (+{slope:,.2f}/tháng).")
    elif slope < 0:
        st.warning(f"Xu hướng: **{metric_col}** đang giảm ({slope:,.2f}/tháng).")
    else:
        st.info(f"Xu hướng của **{metric_col}** gần như đi ngang.")

def render_outlook(items, empty="Chưa có dự báo đủ chắc cho horizon này."):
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

def render_chart_ai_insights_block(chart_ai_data: dict):
    """Hiển thị đẹp mắt kết quả Insights & Chiến lược rút từ các biểu đồ."""
    if not chart_ai_data:
        return
    st.success(f"✅ Đã rút Insights & Hoạch định Chiến lược từ biểu đồ lúc **{chart_ai_data.get('generated_at', '')}**")
    st.markdown(f"**📌 Tóm tắt tổng thể từ biểu đồ:** {chart_ai_data.get('answer', '')}")

    col_i1, col_i2 = st.columns(2)
    with col_i1:
        st.markdown("#### 🔍 Insights cơ bản (Từ Biểu đồ & KPI)")
        render_list(chart_ai_data.get("basic_insights", []), "Chưa có insight cơ bản.")
    with col_i2:
        st.markdown("#### ⚡ Insights nghịch lý & điểm bất thường")
        render_list(chart_ai_data.get("paradoxical_insights", []), "Không phát hiện nghịch lý rõ rệt.")

    st.markdown("#### 💡 Hoạch định Chiến lược & Dự báo (Từ Insights biểu đồ)")
    s = chart_ai_data.get("strategy", empty_strategy())
    f = chart_ai_data.get("forecast", empty_forecast())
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

def render_export_buttons(question, r, key_prefix):
    col_doc, col_pdf, col_xlsx, _ = st.columns([1.25, 1.25, 1.25, 1.25])
    with col_doc:
        if HAS_DOCX:
            try:
                docx_bytes = build_docx_report(question, r)
                st.download_button(
                    label="📄 Xuất Word (.docx)",
                    data=docx_bytes,
                    file_name=f"Report_{key_prefix}.docx",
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
                    file_name=f"Report_{key_prefix}.pdf",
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
                file_name=f"Pivot_{key_prefix}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key=f"{key_prefix}_dl_xlsx",
                use_container_width=True
            )

def render_chat_report(r, key_prefix, raw_tables, question=""):
    if r.get("error"):
        st.error(r["answer"])
        if not r.get("is_vision"):
            render_audit(r)
        return

    if r.get("is_vision"):
        st.success("👁️ AI Vision Agent đã hoàn tất phân tích biểu đồ.")
        render_export_buttons(question, r, key_prefix)
        st.markdown(r["answer"])
        return

    has_ins = bool(r.get("has_insights"))
    has_str = bool(r.get("has_strategy"))

    if has_str:
        st.success("🧠 Hoàn tất: Truy vấn → Insights → Chiến lược & Dự báo.")
    elif has_ins:
        st.success("🔎 Hoàn tất: Truy vấn & Phân tích Insights.")
    else:
        st.success("⚡ Hoàn tất truy vấn số liệu / Top N.")

    r_export = dict(r)
    ai_charts = []
    for item in r.get("primary_analyses", []):
        df_item = pd.DataFrame(item.get("records", []))
        spec = build_chart_spec_from_df(df_item, f"{item['id']} — {item['title']}")
        if spec:
            ai_charts.append(spec)
    r_export["chart_specs"] = ai_charts

    render_export_buttons(question, r_export, key_prefix)
    render_audit(r)

    st.markdown(r["answer"])
    for item in r.get("primary_analyses", []):
        df_item = pd.DataFrame(item.get("records", []))
        if not df_item.empty:
            st.markdown(f"**{item['id']} — {item['title']}**")
            st.dataframe(df_item, use_container_width=True, hide_index=True)

    if has_ins:
        st.markdown("#### 🧠 Insights & Kiểm chứng")
        render_list(r.get("basic_insights", []), "No basic insight produced.")
        st.markdown("**Insight nghịch lý:**")
        render_list(r.get("paradoxical_insights", []), "No verified paradox.")

    if has_str:
        st.markdown("#### 💡 Hoạch định Chiến lược & Dự báo")
        s = r.get("strategy", empty_strategy())
        f = r.get("forecast", empty_forecast())
        c1, c2, c3 = st.columns(3)
        with c1:
            st.markdown("**⚡ Ngắn hạn**")
            render_list(s.get("short_term", []), "No short-term recommendation.")
            render_outlook(f.get("short_term", []))
        with c2:
            st.markdown("**🧭 Trung hạn**")
            render_list(s.get("medium_term", []), "No medium-term recommendation.")
            render_outlook(f.get("medium_term", []))
        with c3:
            st.markdown("**🏗️ Dài hạn**")
            render_list(s.get("long_term", []), "No long-term recommendation.")
            render_outlook(f.get("long_term", []))

        render_baseline_forecast(f"{key_prefix}_forecast", raw_tables)

def render_message(m, msg_index, raw_tables, prev_question=""):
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
            render_chat_report(m["result"], key_prefix=f"msg_{msg_index}", raw_tables=raw_tables, question=prev_question)
        else:
            st.markdown(m.get("content", ""))

# ==============================================================================
# ---------- MAIN PAGE: CHIA THÀNH 4 TABS THEO ĐÚNG TRÌNH TỰ XỬ LÝ ------------
# ==============================================================================
st.title("📊 Power BI & Pivot Table AI Agent")
st.markdown("Quy trình chuẩn: **1. Phân tích sơ bộ** $\\rightarrow$ **2. Power BI & Pivot (+ Insights/Chiến lược biểu đồ)** $\\rightarrow$ **3. Xuất Word/PDF** $\\rightarrow$ **4. Chat AI**")
st.markdown("🔥 **Agent phát triển bởi: Group 3 - TINE313** 🔥")

if not active_tables:
    st.warning("⬆️ Hãy tải lên một file **Excel (.xlsx, .xls)** hoặc **CSV** ở thanh bên trái để hệ thống bắt đầu quy trình phân tích.")
    st.stop()

prelim_info = analyze_preliminary_data(active_tables, dataset_label)
instant_pivots = generate_instant_pivots(active_tables)
chart_ai_state_key = f"chart_ai_analysis_{dataset_sig}"

tab1, tab2, tab3, tab4 = st.tabs([
    "📋 1. Đọc dữ liệu & Phân tích sơ bộ",
    "📊 2. Power BI & Interactive Pivot",
    "📄 3. Xuất báo cáo Word / PDF",
    "🤖 4. Trợ lý AI (Top N / Hỏi đáp sâu)"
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
        {
            "title": "🧮 Khả năng xoay Pivot",
            "value": f"{len(instant_pivots)} bảng gợi ý",
            "sub": "Sẵn sàng ở Tab 2"
        }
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
                            "Hãy đóng vai Chuyên gia Phân tích Dữ liệu. Dựa trên cấu trúc các bảng và dòng mẫu sau, "
                            "hãy tóm tắt ngắn gọn trong 4-5 gạch đầu dòng tiếng Việt: bộ dữ liệu này thuộc lĩnh vực gì, "
                            "cho biết những thông tin gì quan trọng, và gợi ý 3 góc nhìn phân tích giá trị nhất.\n\n"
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
# TAB 2: POWER BI KPI CARDS + BIỂU ĐỒ + PIVOT + RÚT INSIGHTS & CHIẾN LƯỢC
# ==============================================================================
with tab2:
    st.subheader("📊 Dashboard Power BI & Interactive Pivot Table")
    kpi_cards_now, custom_pv_now, custom_pv_title_now = render_powerbi_and_pivot_section(
        instant_pivots,
        key_prefix=f"main_{dataset_sig}",
        raw_tables=active_tables,
        save_to_session=True
    )

    st.markdown("---")
    st.markdown("### 3️⃣ Rút Insights & Hoạch định Chiến lược từ chính các biểu đồ trên")
    st.caption("Chỉ tốn 2 lượt gọi API: Tự động đối chiếu toàn bộ biểu đồ Power BI và thẻ KPI ở trên để rút Insights và đề xuất Chiến lược (tự động đưa vào file Word/PDF ở Tab 3).")

    _, current_chart_specs = collect_dashboard_assets(instant_pivots)

    btn_label = (
        "🔄 Cập nhật lại Insights & Chiến lược từ các biểu đồ hiện tại"
        if st.session_state.get(chart_ai_state_key)
        else "🧠 Phân tích Insights & Hoạch định Chiến lược từ các biểu đồ trên"
    )
    if st.button(btn_label, type="primary", key=f"btn_chart_ai_{dataset_sig}"):
        if not has_any_api_key():
            st.error("⚠️ Bạn chưa nhập API Key! Hãy dán API Key vào thanh bên trái và bấm **✅ Lưu API Key**.")
        else:
            with st.spinner("Đang phân tích các biểu đồ để rút Insights & Chiến lược (2 bước)..."):
                try:
                    res_chart_ai = analyze_charts_to_insights_and_strategy(
                        kpi_cards_now,
                        current_chart_specs,
                        dataset_label
                    )
                    st.session_state[chart_ai_state_key] = res_chart_ai
                    st.rerun()
                except Exception as e:
                    st.error(friendly_error(e, "Phân tích Insights & Chiến lược từ biểu đồ"))

    if st.session_state.get(chart_ai_state_key):
        render_chart_ai_insights_block(st.session_state[chart_ai_state_key])

# ==============================================================================
# TAB 3: XUẤT BÁO CÁO WORD / PDF ĐẦY ĐỦ MỌI BƯỚC, BIỂU ĐỒ, INSIGHTS & CHIẾN LƯỢC
# ==============================================================================
with tab3:
    st.subheader("📄 Xuất báo cáo tổng hợp Word (.docx) & PDF (.pdf)")
    st.markdown(
        "Báo cáo xuất ra tích hợp **đầy đủ mọi phần**: "
        "**1. Phân tích sơ bộ** $\\rightarrow$ **2. Thẻ KPI Power BI** $\\rightarrow$ "
        "**3. Toàn bộ Biểu đồ Power BI** $\\rightarrow$ **4. Toàn bộ Bảng Pivot Table** $\\rightarrow$ **5. Insights & Chiến lược**."
    )

    combined_pivots, all_chart_specs = collect_dashboard_assets(instant_pivots)
    chart_ai_saved = st.session_state.get(chart_ai_state_key)

    # Nếu chưa bấm rút Insights & Chiến lược từ biểu đồ, cho phép bấm ngay tại Tab 3 trước khi xuất
    if not chart_ai_saved:
        st.info("💡 Bạn chưa chạy phân tích Insights & Chiến lược cho các biểu đồ. Bấm nút dưới đây nếu muốn tự động bổ sung vào file Word/PDF trước khi tải:")
        if st.button("🧠 Bổ sung Insights & Chiến lược từ biểu đồ vào báo cáo ngay", key=f"btn_tab3_ai_{dataset_sig}"):
            if not has_any_api_key():
                st.error("⚠️ Bạn chưa nhập API Key ở thanh bên trái!")
            else:
                with st.spinner("Đang rút Insights & Chiến lược từ các biểu đồ..."):
                    try:
                        kpis_for_ai = st.session_state.get("latest_kpi_cards") or []
                        st.session_state[chart_ai_state_key] = analyze_charts_to_insights_and_strategy(
                            kpis_for_ai,
                            all_chart_specs,
                            dataset_label
                        )
                        st.rerun()
                    except Exception as e:
                        st.error(friendly_error(e, "Phân tích biểu đồ"))

    # Lấy kết quả hỏi đáp thêm ở Tab 4 (nếu có)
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
    seen_chart_titles = {c["title"] for c in all_chart_specs}
    for apv in ai_pivots:
        df_apv = pd.DataFrame(apv.get("records", []))
        apv_chart = build_chart_spec_from_df(df_apv, f"{apv['id']} — {apv['title']}")
        if apv_chart and apv_chart["title"] not in seen_chart_titles:
            all_chart_specs.append(apv_chart)
            seen_chart_titles.add(apv_chart["title"])

    # Hợp nhất Insights & Chiến lược (ưu tiên kết quả từ biểu đồ, kèm bổ sung từ Tab 4 nếu có)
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
        "preliminary_data": prelim_info,
        "ai_prelim_summary": st.session_state.get(f"ai_prelim_{dataset_sig}", ""),
        "kpi_cards": st.session_state.get("latest_kpi_cards") or [],
        "chart_specs": all_chart_specs,
        "answer": "\n\n".join(p for p in merged_answer_parts if p.strip()) or (
            f"Báo cáo tổng hợp tự động từ nguồn dữ liệu {dataset_label} gồm {len(all_chart_specs)} biểu đồ Power BI và {len(combined_pivots)} bảng Pivot Table."
        ),
        "primary_analyses": combined_pivots + ai_pivots,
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

    req_label = f"Nguồn dữ liệu: {dataset_label}" + (f" | Câu hỏi AI bổ sung: {latest_ai_question}" if latest_ai_question else "")
    render_export_buttons(req_label, full_report_payload, key_prefix=f"full_export_{dataset_sig}")

    st.markdown("---")
    with st.expander("👀 Xem trước toàn bộ nội dung, biểu đồ & Insights sẽ xuất ra Word / PDF", expanded=True):
        st.markdown(f"**1. Phân tích sơ bộ:** {prelim_info['overview']}")
        for line in prelim_info["narrative"]:
            st.markdown(f"- {line}")

        st.markdown("**2. Các thẻ KPI tổng quát Power BI:**")
        render_powerbi_kpi_cards(full_report_payload["kpi_cards"])

        st.markdown(f"**3. Toàn bộ Biểu đồ Power BI được chèn vào báo cáo ({len(all_chart_specs)} biểu đồ):**")
        for idx_c, c_spec in enumerate(all_chart_specs, 1):
            st.markdown(f"- **Biểu đồ {idx_c}:** {c_spec['title']}")
            png_preview = build_chart_png(
                c_spec.get("records", []),
                c_spec.get("chart_type", "Bar"),
                c_spec.get("x_col", ""),
                c_spec.get("y_col", ""),
                c_spec.get("color_col"),
                c_spec.get("title", "")
            )
            if png_preview:
                st.image(png_preview, width=650)

        st.markdown(f"**4. Toàn bộ bảng Pivot Table đưa vào báo cáo ({len(full_report_payload['primary_analyses'])} bảng):**")
        for pv in full_report_payload["primary_analyses"]:
            st.markdown(f"- **{pv['id']}**: {pv['title']} ({len(pv.get('records', []))} dòng)")

        if has_any_insights or has_any_strategy:
            st.markdown("**5. Insights & Hoạch định Chiến lược đính kèm trong báo cáo:**")
            if chart_ai_saved:
                render_chart_ai_insights_block(chart_ai_saved)
            else:
                st.success("Đã đính kèm Insights & Chiến lược từ Tab 4.")

# ==============================================================================
# TAB 4: TRỢ LÝ AI CHUYÊN SÂU (HỎI TOP N / ĐỌC ẢNH BIỂU ĐỒ / PHÂN TÍCH SÂU)
# ==============================================================================
with tab4:
    st.subheader("🤖 Trợ lý AI Phân Tích Theo Yêu Cầu")
    st.caption("Hỏi Top N, lọc số liệu chuyên sâu, đọc ảnh biểu đồ (png/jpg) hoặc yêu cầu phân tích Insights & Chiến lược riêng.")

    for i, m in enumerate(history):
        prev_q = history[i - 1].get("content", "") if i > 0 and history[i - 1].get("role") == "user" else ""
        render_message(m, i, raw_tables=active_tables, prev_question=prev_q)

    col_up, col_opt = st.columns([2, 1])
    with col_up:
        uploaded_chart = st.file_uploader(
            "🖼️ Kéo thả ảnh biểu đồ vào đây để AI đọc:",
            type=["png", "jpg", "jpeg"]
        )
    with col_opt:
        st.markdown("<br>", unsafe_allow_html=True)
        force_deep_mode = st.checkbox(
            "🧠 Chạy đủ cả Insights & Chiến lược",
            value=False,
            help="Tắt = Trả lời nhanh số liệu / Top N. Bật = Tìm thêm Insights & lập Chiến lược."
        )

    question = st.chat_input("VD: Top 3 sản phẩm doanh thu cao nhất? | Tìm insights & chiến lược tăng trưởng...")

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
            spinner_msg = "👁️ Đang đọc biểu đồ bằng Gemini Vision..."
        elif want_str:
            spinner_msg = "🧠 Đang chạy: Truy vấn → Insights → Hoạch định Chiến lược..."
        elif want_ins:
            spinner_msg = "🔎 Đang chạy: Truy vấn → Tìm Insights..."
        else:
            spinner_msg = "⚡ Đang xử lý câu hỏi..."

        with st.spinner(spinner_msg):
            if img_b64:
                try:
                    vision_text, _ = ask_vision(question, img_b64)
                    result = {"answer": vision_text, "error": False, "is_vision": True, "has_insights": False, "has_strategy": False}
                except Exception as e:
                    result = {"answer": f"Lỗi đọc ảnh từ Gemini Vision: {e}", "error": True, "is_vision": True, "has_insights": False, "has_strategy": False}
            else:
                result = ask_agent(question, history, active_tables, force_deep=force_deep_mode)

        history.append({"role": "user", "content": question, "image": img_b64})
        history.append({"role": "assistant", "content": result["answer"], "result": result})

        if current["title"] == "New chat":
            title = " ".join(question.split())
            current["title"] = title[:34] + ("..." if len(title) > 34 else "")

        st.rerun()
