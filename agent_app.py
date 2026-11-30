import base64
import datetime
import hashlib
import io
import json
import re
import sqlite3
import unicodedata
import uuid
from pathlib import Path

import pandas as pd
import plotly.express as px
import streamlit as st
from langchain_core.messages import HumanMessage
from langchain_google_genai import ChatGoogleGenerativeAI

try:
    from docx import Document
    from docx.shared import Pt
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False

try:
    from fpdf import FPDF
    HAS_FPDF = True
except ImportError:
    HAS_FPDF = False

st.set_page_config(page_title="Universal BI & Pivot AI Agent", page_icon="📊", layout="wide")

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
# ---------- TỰ ĐỘNG DỰNG PIVOT TABLE NGAY KHI TẢI FILE (0 API CALL) -----------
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

@st.cache_data(show_spinner=False)
def generate_instant_pivots(tables: dict) -> list:
    """Tự động sinh các bảng Pivot Table chuẩn từ dữ liệu tải lên mà không cần gọi AI."""
    pivots = []
    idx_counter = 1

    for tbl_name, df in (tables or {}).items():
        if df.empty or len(df.columns) == 0:
            continue

        num_cols = [c for c in df.select_dtypes(include="number").columns if not _is_id_like(c)]
        if not num_cols:
            num_cols = df.select_dtypes(include="number").columns.tolist()

        date_cols = [c for c in df.columns if c not in num_cols and _is_date_like(df, c)]
        cat_cols = [
            c for c in df.columns
            if c not in num_cols and c not in date_cols and not _is_id_like(c) and 1 < df[c].nunique(dropna=True) <= 60
        ]

        primary_metric = num_cols[0] if num_cols else None

        # Pivot 1: Tổng hợp theo chiều phân loại chính (Category Pivot)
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

        # Pivot 2: Ma trận Pivot 2 chiều (Hàng x Cột) nếu có >= 2 cột phân loại và 1 cột số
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
                    "title": f"[{tbl_name}] Ma trận Pivot: {dim1} × {dim2} ({primary_metric})",
                    "records": pv_cross.round(2).to_dict(orient="records"),
                    "columns": pv_cross.columns.tolist()
                })
                idx_counter += 1

        # Pivot 3: Xu hướng theo Tháng nếu có cột thời gian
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
# ---------- LLM (1 GOOGLE AI STUDIO API KEY NHẬP TRỰC TIẾP TRÊN UI) ------------
# ==============================================================================
FALLBACK_MODELS = ["gemini-2.5-flash", "gemini-2.5-flash-lite"]

def get_user_api_key():
    return str(st.session_state.get("user_gemini_api_key", "")).strip()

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

def ask_llm(prompt):
    api_key = get_user_api_key()
    if not api_key:
        raise ValueError("Chưa nhập Google AI Studio API Key. Hãy dán Key (AIzaSy...) vào ô ở thanh bên trái.")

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
            return _extract_response_text(r)
        except Exception as e:
            last_err = e
            if is_rate_limit(e):
                continue
            raise e
    raise last_err

def ask_vision(question, img_b64):
    api_key = get_user_api_key()
    if not api_key:
        raise ValueError("Chưa nhập Google AI Studio API Key. Hãy dán Key (AIzaSy...) vào ô ở thanh bên trái.")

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
            return _extract_response_text(r)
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

# ---------- Intent Detection (Nhẹ mặc định, chỉ chạy sâu khi yêu cầu) ---------
DEEP_KEYWORDS = [
    "insight", "insights", "chiến lược", "chien luoc", "strategy",
    "dự báo", "du bao", "forecast", "outlook", "triển vọng",
    "nghịch lý", "nghich ly", "paradox", "bất thường", "bat thuong",
    "đề xuất", "de xuat", "giải pháp", "giai phap", "khuyến nghị",
    "phân tích sâu", "phan tich sau", "tại sao", "nguyên nhân"
]

def wants_deep_analysis(question: str, force_deep: bool = False) -> bool:
    if force_deep:
        return True
    q = question.lower()
    return any(kw in q for kw in DEEP_KEYWORDS)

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

def parse_final(text):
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
        "limitations": bullets(get_section(text, "LIMITATIONS")),
        "judgments": judgments
    }

# ---------- Stage 1: Analyst (Pivot Table Style Aggregations) ----------
def analyst_plan(question, history_text, schema_text, max_queries=3):
    prompt = f"""
You are the BI PIVOT ANALYST stage.

USER QUESTION:
{question}

RECENT CONTEXT:
{history_text}

AVAILABLE TABLES & COLUMNS:
{schema_text}

Create 1 to {max_queries} PIVOT-STYLE analytical queries that directly answer the user's request.

PIVOT & ANALYTICAL RULES:
- Use SQLite SELECT/WITH syntax only.
- Always wrap column names with spaces, accents, or special characters in double quotes, e.g. "Doanh thu", "Khu vực".
- Use ONLY tables and columns that literally exist in AVAILABLE TABLES & COLUMNS above.
- Design queries like Excel Pivot Tables:
  + Group by 1-2 key dimensions (category, region, status, or strftime('%Y-%m', date_col) for time).
  + Include clear aggregated metrics (COUNT, SUM, AVG, or conditional pivot columns `SUM(CASE WHEN ... THEN ... ELSE 0 END)`).
  + Order results meaningfully (highest metric first or chronological for time series).

Return ONLY markdown blocks in this exact format (no extra prose):
## A1 | short pivot table title
'''sql
SELECT ...
'''
## A2 | short pivot table title
'''sql
SELECT ...
'''
""".replace("'''", "`" * 3)
    return parse_plan(ask_llm(prompt), "A", max_queries)

def repair_failed_plan(stage_name, question, results, schema_text):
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

    raw = ask_llm(prompt)
    prefix = "A" if stage_name.lower().startswith("analyst") else "T"
    repaired = parse_plan(raw, prefix, len(failed))
    return {item["id"]: item for item in repaired}

def repair_results_once(stage_name, question, results, tables, schema_text):
    if not any(x["status"] in {"BLOCKED", "ERROR"} for x in results):
        return results
    try:
        repaired_map = repair_failed_plan(stage_name, question, results, schema_text)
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

# ---------- Stage 2: Paradox Hunter (Chỉ chạy khi bật chế độ sâu) ----------
def paradox_plan(question, primary, schema_text):
    evidence = [{"id": x["id"], "title": x["title"], "rows": x["records"][:6]} for x in primary]
    prompt = f"""
You are the PARADOX HUNTER.
USER QUESTION: {question}
PRIMARY PIVOT EVIDENCE: {evidence}
AVAILABLE TABLES & COLUMNS: {schema_text}

Create exactly 2 BROAD, falsifiable cross-tab queries that could reveal a surprising reversal or hidden anomaly.
Rules:
- SQLite SELECT/WITH syntax only.
- Wrap column names with spaces/accents in double quotes `"col_name"`.
- Use ONLY real tables/columns from AVAILABLE TABLES & COLUMNS.

Return only:
## T1 | short test question
'''sql
SELECT ...
'''
## T2 | short test question
'''sql
SELECT ...
'''
""".replace("'''", "`" * 3)
    return parse_plan(ask_llm(prompt), "T", 2)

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

# ---------- Stage 3: Final Judge + Strategist (Chỉ chạy khi bật chế độ sâu) ---
def final_report(question, primary, tests):
    p = [{"id": x["id"], "title": x["title"], "rows": x["records"][:10]} for x in primary if x["records"]]
    t = [{"id": x["id"], "title": x["title"], "rows": x["records"][:15]} for x in tests if x["records"]]

    prompt = f"""
You are the FINAL DATA JUDGE + BUSINESS STRATEGIST.

USER QUESTION:
{question}

PRIMARY PIVOT EVIDENCE:
{p}

PARADOX TEST RESULTS:
{t}

CRITICAL INSTRUCTIONS:
1. GROUNDED IN DATA ONLY: Base all numbers and insights strictly on the tables above.
2. MANDATORY STRATEGY SECTIONS: Generate 1-2 actionable recommendations for EVERY time horizon (SHORT TERM, MEDIUM TERM, LONG TERM).
3. FACTS ONLY IN INSIGHTS: 'BASIC INSIGHTS' and 'PARADOXICAL INSIGHTS' must contain ONLY descriptive facts and numbers. No advice or action verbs ("cần", "nên", "đề xuất") in Insights.
4. OUTLOOKS: For each horizon, provide exactly 3 bullets: OUTLOOK, KPI, CONFIDENCE.

Return EXACTLY this format:

## CONCLUSION
[Short summary of findings]

## BASIC INSIGHTS
- [Fact 1 with numbers]
- [Fact 2 with numbers]

## TEST JUDGMENTS
- [T1] SUPPORTED: ...
- [T2] NOT SUPPORTED: ...

## PARADOXICAL INSIGHTS
- [Fact 3 or "Không có insight nghịch lý đủ chắc được xác minh trong lượt này."]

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
- [Limitation or data gap]

Use the user's language (Vietnamese if user asked in Vietnamese).
"""
    return parse_final(ask_llm(prompt))

# ---------- Workflow Orchestrator (Chế độ Nhẹ vs Chế độ Sâu) ----------------
def empty_strategy():
    return {"short_term": [], "medium_term": [], "long_term": []}

def empty_forecast():
    return {"short_term": [], "medium_term": [], "long_term": []}

def err_result(message, trace, primary=None, tests=None):
    return {
        "answer": message, "basic_insights": [], "paradoxical_insights": [],
        "strategy": empty_strategy(), "forecast": empty_forecast(), "limitations": [], "judgments": [],
        "primary_analyses": primary or [], "paradox_candidates": tests or [],
        "stage_trace": trace, "error": True, "is_vision": False, "deep_mode": False
    }

def _build_fast_pivot_summary(usable_pivots: list) -> str:
    """Tạo tóm tắt nhanh bằng Python từ các bảng Pivot vừa trích xuất (0 tốn API token)."""
    lines = [f"Đã tổng hợp thành công **{len(usable_pivots)} bảng Pivot Table** theo yêu cầu:"]
    for item in usable_pivots:
        df = pd.DataFrame(item["records"])
        row_cnt = len(df)
        first_col = df.columns[0]
        num_cols = df.select_dtypes(include="number").columns.tolist()
        if num_cols and not df.empty:
            top_metric = num_cols[0]
            top_row = df.sort_values(top_metric, ascending=False).iloc[0]
            lines.append(
                f"- **{item['id']} ({item['title']})**: {row_cnt} nhóm dữ liệu; dẫn đầu theo `{top_metric}` là **{top_row[first_col]}** ({top_row[top_metric]:,.2f})."
            )
        else:
            lines.append(f"- **{item['id']} ({item['title']})**: {row_cnt} dòng dữ liệu tổng hợp.")
    lines.append("\nBạn có thể tải ngay báo cáo **Word (.docx)**, **PDF (.pdf)** hoặc **Excel (.xlsx)** ở các nút phía trên.")
    return "\n".join(lines)

def ask_agent(question, history, tables, dataset_sig, force_deep=False):
    deep_mode = wants_deep_analysis(question, force_deep=force_deep)
    schema_text = build_schema_description(tables)
    hist = "\n".join(f"{m['role']}: {m.get('content','')}" for m in history[-4:])

    trace = {
        "mode": "DEEP (Insights + Chiến lược + Dự báo)" if deep_mode else "FAST PIVOT & POWER BI (Nhẹ)",
        "analyst": "RUNNING",
        "paradox_hunter": "SKIPPED (Chỉ chạy khi yêu cầu Insights/Chiến lược)" if not deep_mode else "PENDING",
        "strategist": "SKIPPED (Chỉ chạy khi yêu cầu Insights/Chiến lược)" if not deep_mode else "PENDING"
    }

    # Bước 1: Tạo bảng Pivot Table (Luôn chạy - chỉ 1 LLM call)
    try:
        plan = analyst_plan(question, hist, schema_text, max_queries=4 if deep_mode else 2)
    except Exception as e:
        trace["analyst"] = "FAILED"
        return err_result(friendly_error(e, "Pivot Analyst"), trace)

    if not plan:
        trace["analyst"] = "FAILED"
        return err_result("Chưa tạo được bảng Pivot phù hợp. Hãy thử nêu rõ tên cột cần nhóm hoặc tính tổng.", trace)

    primary = execute_plan(plan, tables)
    primary = repair_results_once("Analyst", question, primary, tables, schema_text)
    usable = [x for x in primary if x["status"] == "SAFE" and x["records"]]

    if not usable:
        trace["analyst"] = "FAILED"
        return err_result("Không trích xuất được dữ liệu hợp lệ cho bảng Pivot này.", trace, primary)

    trace["analyst"] = f"COMPLETED — {len(usable)} bảng Pivot"

    # Nếu KHÔNG yêu cầu Insights / Chiến lược / Dự báo -> Trả về ngay kết quả Pivot & Power BI!
    if not deep_mode:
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
            "deep_mode": False
        }

    # Bước 2 & 3: Chỉ chạy khi người dùng yêu cầu Insights / Chiến lược / Dự báo
    trace["paradox_hunter"] = "RUNNING"
    try:
        test_plan = paradox_plan(question, usable, schema_text)
    except Exception:
        test_plan = []

    tests = execute_plan(test_plan, tables) if test_plan else []
    if tests:
        tests = repair_results_once("Paradox Hunter", question, tests, tables, schema_text)
    usable_tests = [x for x in tests if x["status"] == "SAFE" and x["records"]]
    trace["paradox_hunter"] = f"COMPLETED — {len(usable_tests)} bảng kiểm chứng" if test_plan else "SKIPPED"

    trace["strategist"] = "RUNNING"
    try:
        report = final_report(question, usable, usable_tests)
    except Exception as e:
        trace["strategist"] = "FAILED"
        return err_result(friendly_error(e, "Insights & Strategist"), trace, primary, tests)

    trace["strategist"] = "COMPLETED"
    return {
        **report,
        "primary_analyses": primary,
        "paradox_candidates": tests,
        "stage_trace": trace,
        "error": False,
        "is_vision": False,
        "deep_mode": True
    }

# ==============================================================================
# ---------- XUẤT BÁO CÁO WORD (.DOCX), PDF (.PDF) & PIVOT EXCEL (.XLSX) -------
# ==============================================================================
def _clean_md(text: str) -> str:
    cleaned = re.sub(r"\*\*(.*?)\*\*", r"\1", str(text))
    cleaned = re.sub(r"`(.*?)`", r"\1", cleaned)
    return cleaned.strip()

def _strip_accents(text: str) -> str:
    text = text.replace("đ", "d").replace("Đ", "D")
    nfkd = unicodedata.normalize("NFKD", text)
    return "".join(c for c in nfkd if not unicodedata.combining(c))

def _soft_wrap_long_tokens(text: str, max_len: int = 55) -> str:
    words = text.split(" ")
    wrapped = []
    for w in words:
        if len(w) > max_len:
            wrapped.append(" ".join(w[i:i + max_len] for i in range(0, len(w), max_len)))
        else:
            wrapped.append(w)
    return " ".join(wrapped)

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

def build_docx_report(question: str, r: dict) -> bytes:
    if not HAS_DOCX:
        raise RuntimeError("Thiếu thư viện python-docx trong requirements.txt")

    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Arial"
    style.font.size = Pt(11)

    is_deep = bool(r.get("deep_mode"))
    title_text = "BÁO CÁO PIVOT TABLE, INSIGHTS & CHIẾN LƯỢC AI" if is_deep else "BÁO CÁO TỔNG HỢP PIVOT TABLE (POWER BI)"
    doc.add_heading(title_text, level=0)

    now_str = datetime.datetime.now().strftime("%d/%m/%Y %H:%M")
    doc.add_paragraph(f"Thời gian xuất báo cáo: {now_str}")
    if question:
        p_q = doc.add_paragraph()
        p_q.add_run("Nội dung / Yêu cầu: ").bold = True
        p_q.add_run(_clean_md(question))

    if r.get("is_vision"):
        doc.add_heading("Kết quả phân tích biểu đồ (AI Vision)", level=1)
        for line in str(r.get("answer", "")).splitlines():
            if line.strip():
                doc.add_paragraph(_clean_md(line))
    else:
        doc.add_heading("1. Tóm tắt tổng quan", level=1)
        for line in str(r.get("answer", "")).splitlines():
            if line.strip():
                doc.add_paragraph(_clean_md(line))

        valid_pivots = [x for x in r.get("primary_analyses", []) if x.get("records")]
        if valid_pivots:
            doc.add_heading("2. Bảng số liệu Pivot Table", level=1)
            for item in valid_pivots:
                doc.add_heading(f"{item['id']} — {item['title']}", level=2)
                df_p = pd.DataFrame(item["records"]).head(25)
                tbl = doc.add_table(rows=1, cols=len(df_p.columns))
                tbl.style = "Table Grid"
                for c_idx, col_name in enumerate(df_p.columns):
                    tbl.rows[0].cells[c_idx].text = str(col_name)
                for _, row_vals in df_p.iterrows():
                    row_cells = tbl.add_row().cells
                    for c_idx, val in enumerate(row_vals):
                        row_cells[c_idx].text = "" if pd.isna(val) else str(val)

        # Chỉ xuất Insights, Chiến lược, Dự báo nếu có dữ liệu (khi được yêu cầu)
        if is_deep:
            doc.add_heading("3. Insight cơ bản & Insight nghịch lý", level=1)
            for item in r.get("basic_insights") or []:
                doc.add_paragraph(_clean_md(item), style="List Bullet")
            for j in r.get("judgments", []):
                tag = "SUPPORTED" if j.get("supported") else "NOT SUPPORTED"
                doc.add_paragraph(f"[{j.get('id')}] {tag}: {_clean_md(j.get('reason', ''))}", style="List Bullet")
            for item in r.get("paradoxical_insights") or []:
                doc.add_paragraph(_clean_md(item), style="List Bullet")

            doc.add_heading("4. Đề xuất chiến lược & Dự báo (Outlook)", level=1)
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
                doc.add_heading("5. Giới hạn dữ liệu & Diễn giải", level=1)
                for lim in r["limitations"]:
                    doc.add_paragraph(_clean_md(lim), style="List Bullet")

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()

def build_pdf_report(question: str, r: dict) -> bytes:
    if not HAS_FPDF:
        raise RuntimeError("Thiếu thư viện fpdf2 trong requirements.txt")

    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()

    reg_font, bold_font = _find_unicode_fonts()
    if reg_font:
        pdf.add_font("UniFont", "", reg_font)
        pdf.add_font("UniFont", "B", bold_font)
        font_family = "UniFont"
    else:
        font_family = "Helvetica"

    def prepare_txt(text: str) -> str:
        t = _soft_wrap_long_tokens(_clean_md(text))
        return _strip_accents(t) if font_family == "Helvetica" else t

    def write_heading(text, size=13):
        pdf.ln(3)
        pdf.set_font(font_family, "B", size)
        pdf.multi_cell(0, 7, prepare_txt(text))
        pdf.ln(1)

    def write_body(text, bullet=False):
        pdf.set_font(font_family, "", 10)
        prefix = "- " if bullet else ""
        pdf.multi_cell(0, 5.5, prepare_txt(prefix + str(text)))

    def write_pivot_table(df_p: pd.DataFrame):
        df_show = df_p.head(20).copy()
        cols = [str(c) for c in df_show.columns]
        usable_w = pdf.w - pdf.l_margin - pdf.r_margin
        col_w = max(18.0, usable_w / max(1, len(cols)))

        # Header
        pdf.set_font(font_family, "B", 8.5)
        pdf.set_fill_color(230, 236, 245)
        for c in cols:
            label = prepare_txt(c)[:22]
            pdf.cell(col_w, 6.5, label, border=1, fill=True)
        pdf.ln()

        # Rows
        pdf.set_font(font_family, "", 8.5)
        for _, row in df_show.iterrows():
            for c in df_show.columns:
                val = "" if pd.isna(row[c]) else str(row[c])
                cell_txt = prepare_txt(val)[:22]
                pdf.cell(col_w, 6, cell_txt, border=1)
            pdf.ln()
        pdf.ln(2)

    is_deep = bool(r.get("deep_mode"))
    title_text = "BÁO CÁO PIVOT TABLE, INSIGHTS & CHIẾN LƯỢC AI" if is_deep else "BÁO CÁO TỔNG HỢP PIVOT TABLE (POWER BI)"
    write_heading(title_text, size=14)

    now_str = datetime.datetime.now().strftime("%d/%m/%Y %H:%M")
    write_body(f"Thời gian xuất báo cáo: {now_str}")
    if question:
        write_body(f"Nội dung / Yêu cầu: {question}")
    pdf.ln(2)

    if r.get("is_vision"):
        write_heading("Kết quả phân tích biểu đồ (AI Vision)", size=12)
        for line in str(r.get("answer", "")).splitlines():
            if line.strip():
                write_body(line)
    else:
        write_heading("1. Tóm tắt tổng quan", size=12)
        for line in str(r.get("answer", "")).splitlines():
            if line.strip():
                write_body(line)

        valid_pivots = [x for x in r.get("primary_analyses", []) if x.get("records")]
        if valid_pivots:
            write_heading("2. Bảng số liệu Pivot Table", size=12)
            for item in valid_pivots:
                write_heading(f"{item['id']} — {item['title']}", size=10.5)
                write_pivot_table(pd.DataFrame(item["records"]))

        if is_deep:
            write_heading("3. Insight cơ bản & Insight nghịch lý", size=12)
            for item in r.get("basic_insights") or []:
                write_body(item, bullet=True)
            for j in r.get("judgments", []):
                tag = "SUPPORTED" if j.get("supported") else "NOT SUPPORTED"
                write_body(f"[{j.get('id')}] {tag}: {j.get('reason', '')}", bullet=True)
            for item in r.get("paradoxical_insights") or []:
                write_body(item, bullet=True)

            write_heading("4. Đề xuất chiến lược & Dự báo (Outlook)", size=12)
            strat = r.get("strategy", empty_strategy())
            fore = r.get("forecast", empty_forecast())
            for label, key in [("Ngắn hạn", "short_term"), ("Trung hạn", "medium_term"), ("Dài hạn", "long_term")]:
                write_heading(f"* {label}:", size=11)
                for act in strat.get(key) or ["Chưa có đề xuất."]:
                    write_body(act, bullet=True)
                for out_line in fore.get(key) or []:
                    write_body(out_line, bullet=True)

            if r.get("limitations"):
                write_heading("5. Giới hạn dữ liệu & Diễn giải", size=12)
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
if "user_gemini_api_key" not in st.session_state:
    st.session_state["user_gemini_api_key"] = ""

with st.sidebar:
    st.markdown("### 🔥 Group 3 - TINE313")
    st.markdown("---")

    # 1. TẢI LÊN BẤT KỲ FILE EXCEL / CSV NÀO (CHẠY NGAY POWER BI & PIVOT KHÔNG CẦN API KEY)
    st.markdown("📂 **1. Nguồn dữ liệu (Excel / CSV)**")
    uploaded_dataset = st.file_uploader(
        "Tải lên file Excel hoặc CSV bất kỳ:",
        type=["xlsx", "xls", "csv"],
        help="Tự động tạo Dashboard Power BI & Pivot Table ngay lập tức."
    )

    if uploaded_dataset is not None:
        active_tables = parse_uploaded_file(uploaded_dataset.getvalue(), uploaded_dataset.name)
        dataset_label = f"`{uploaded_dataset.name}` ({len(active_tables)} bảng)"
        dataset_sig = hashlib.sha256(uploaded_dataset.getvalue()).hexdigest()[:16]
        st.success(f"📊 Đang dùng: {dataset_label}")
    else:
        active_tables = load_default_sqlite_tables()
        dataset_label = "Database mặc định"
        dataset_sig = "default_sqlite_db"
        if active_tables:
            st.caption(f"🗄️ Dữ liệu mặc định ({len(active_tables)} bảng). Tải file Excel/CSV lên trên để phân tích file mới.")
        else:
            st.info("⬆️ Hãy tải lên 1 file Excel (.xlsx, .xls) hoặc CSV để bắt đầu.")

    st.markdown("---")

    # 2. Ô NHẬP 1 API KEY GOOGLE AI STUDIO (CHỈ CẦN KHI CHAT VỚI AI)
    st.markdown("🔑 **2. Google AI Studio API Key**")
    api_input = st.text_input(
        "Dán API Key:",
        value=st.session_state["user_gemini_api_key"],
        type="password",
        placeholder="AIzaSy...",
        label_visibility="collapsed"
    )
    if st.button("✅ Lưu API Key", use_container_width=True):
        st.session_state["user_gemini_api_key"] = api_input.strip()
        st.rerun()

    if get_user_api_key():
        st.success("🟢 Đã nhận API Key")
    else:
        st.caption("💡 Chỉ cần nhập Key khi muốn chat với AI; Power BI & Pivot tự động bên phải chạy miễn phí.")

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

# ---------- UI HELPERS ----------
def render_list(items, empty):
    vals = [str(x).strip() for x in (items or []) if str(x).strip()]
    if not vals:
        st.info(empty)
        return
    for x in vals:
        st.markdown(f"- {x}")

def render_audit(r):
    t = r.get("stage_trace", {})
    with st.expander("🔍 Trạng thái xử lý"):
        st.markdown(f"- **Chế độ:** {t.get('mode', 'FAST')}")
        st.markdown(f"- **1. Pivot Builder:** {t.get('analyst', 'UNKNOWN')}")
        st.markdown(f"- **2. Paradox Hunter:** {t.get('paradox_hunter', 'SKIPPED')}")
        st.markdown(f"- **3. Insights & Strategist:** {t.get('strategist', 'SKIPPED')}")

def analysis_frames(r):
    out = []
    for item in r.get("primary_analyses", []):
        df = pd.DataFrame(item.get("records", []))
        if not df.empty:
            out.append((item, df))
    return out

def render_interactive_dashboard(pivots_list, key_prefix, raw_tables):
    frames = []
    for item in (pivots_list or []):
        df = pd.DataFrame(item.get("records", []))
        if not df.empty:
            frames.append((item, df))

    tab_chart, tab_pivot, tab_summary = st.tabs([
        "📈 Biểu đồ Power BI (Charts)",
        "🧮 Bảng Pivot xoay tự do (Interactive Matrix)",
        "📑 Các bảng Pivot tổng hợp"
    ])

    # TAB 1: BIỂU ĐỒ POWER BI TƯƠNG TÁC
    with tab_chart:
        all_sources = {}
        for item, df in frames:
            all_sources[f"{item['id']} — {item['title']}"] = df
        for tbl_name, df_raw in (raw_tables or {}).items():
            if not df_raw.empty:
                all_sources[f"Dữ liệu gốc: {tbl_name}"] = df_raw

        if not all_sources:
            st.info("Không có bảng dữ liệu phù hợp để trực quan hóa.")
        else:
            col_graph, col_controls = st.columns([3, 1])
            with col_controls:
                st.markdown("**⚙️ Bảng điều khiển Visual**")
                selected_label = st.selectbox("Nguồn dữ liệu", list(all_sources.keys()), key=f"{key_prefix}_viz_source")
                df = all_sources[selected_label]
                numeric_cols = df.select_dtypes(include="number").columns.tolist()

                if not numeric_cols:
                    st.warning("Bảng này không có cột số.")
                    plot_df = df.copy()
                    chart_type = "Table"
                    show_table = False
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

            with col_graph:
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

    # TAB 2: TRÌNH TẠO PIVOT TABLE ĐỘNG GIỐNG EXCEL / POWER BI MATRIX
    with tab_pivot:
        pivot_sources = {f"Dữ liệu gốc: {k}": v for k, v in (raw_tables or {}).items() if not v.empty}
        for item, df in frames:
            pivot_sources[f"{item['id']} — {item['title']}"] = df

        if not pivot_sources:
            st.info("Chưa có dữ liệu để tạo Pivot Table.")
        else:
            p_col_table, p_col_cfg = st.columns([3, 1.15])
            with p_col_cfg:
                st.markdown("**🎛️ Cấu hình Pivot Fields**")
                p_src_name = st.selectbox("Chọn bảng dữ liệu", list(pivot_sources.keys()), key=f"{key_prefix}_pv_src")
                df_pv = pivot_sources[p_src_name].copy()
                all_pv_cols = df_pv.columns.tolist()
                num_pv_cols = df_pv.select_dtypes(include="number").columns.tolist()
                cat_pv_cols = [c for c in all_pv_cols if c not in num_pv_cols]

                row_fields = st.multiselect(
                    "Hàng (Rows)",
                    all_pv_cols,
                    default=[cat_pv_cols[0]] if cat_pv_cols else ([all_pv_cols[0]] if all_pv_cols else []),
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

                agg_options = {"Tổng (Sum)": "sum", "Đếm (Count)": "count", "Trung bình (Average)": "mean", "Lớn nhất (Max)": "max", "Nhỏ nhất (Min)": "min"}
                if val_field not in num_pv_cols:
                    agg_label = "Đếm (Count)"
                    st.caption("Cột chữ tự động dùng hàm Đếm (Count).")
                else:
                    agg_label = st.selectbox("Phép tính (Summarize by)", list(agg_options.keys()), key=f"{key_prefix}_pv_agg")
                agg_func = agg_options[agg_label]
                show_margins = st.checkbox("Hiện hàng/cột Tổng cộng", value=True, key=f"{key_prefix}_pv_margins")

            with p_col_table:
                if not row_fields:
                    st.info("👈 Hãy chọn ít nhất 1 trường ở mục **Hàng (Rows)** bên phải để dựng Pivot Table.")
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
                        st.dataframe(pv_display, use_container_width=True, hide_index=True)

                        # Xuất bảng Pivot đang xoay ra Word / PDF / Excel
                        custom_report_obj = {
                            "answer": f"Bảng Pivot Table tùy chỉnh theo Hàng: {', '.join(row_fields)}" + (f" × Cột: {', '.join(col_fields)}" if col_fields else "") + f" | Giá trị: {agg_label} của {val_field}.",
                            "primary_analyses": [{"id": "PV1", "title": f"Pivot {val_field} theo {', '.join(row_fields)}", "records": pv_display.to_dict(orient="records")}],
                            "deep_mode": False,
                            "is_vision": False
                        }
                        b1, b2, b3 = st.columns(3)
                        with b1:
                            st.download_button(
                                label="📥 Tải Excel (.xlsx)",
                                data=build_pivot_excel_bytes({"Pivot_Table": pv_display}),
                                file_name=f"Pivot_{key_prefix}.xlsx",
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                key=f"{key_prefix}_dl_pv_xlsx",
                                use_container_width=True
                            )
                        with b2:
                            if HAS_DOCX:
                                st.download_button(
                                    label="📄 Xuất Word (.docx)",
                                    data=build_docx_report("Báo cáo Pivot Table tùy chỉnh", custom_report_obj),
                                    file_name=f"Pivot_{key_prefix}.docx",
                                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                                    key=f"{key_prefix}_dl_pv_docx",
                                    use_container_width=True
                                )
                        with b3:
                            if HAS_FPDF:
                                st.download_button(
                                    label="📕 Xuất PDF (.pdf)",
                                    data=build_pdf_report("Báo cáo Pivot Table tùy chỉnh", custom_report_obj),
                                    file_name=f"Pivot_{key_prefix}.pdf",
                                    mime="application/pdf",
                                    key=f"{key_prefix}_dl_pv_pdf",
                                    use_container_width=True
                                )
                    except Exception as e:
                        st.warning(f"Không thể xoay Pivot với tổ hợp cột hiện tại: {e}")

    # TAB 3: CÁC BẢNG PIVOT TỔNG HỢP
    with tab_summary:
        if not frames:
            st.info("Chưa có bảng Pivot tổng hợp.")
        else:
            valid_pivots = {}
            for item, df in frames:
                st.markdown(f"#### {item['id']} — {item['title']}")
                st.dataframe(df, use_container_width=True, hide_index=True)
                valid_pivots[f"{item['id']}_{item['title'][:20]}"] = df

            if valid_pivots:
                st.download_button(
                    label="📥 Tải toàn bộ các bảng Pivot ra Excel (.xlsx)",
                    data=build_pivot_excel_bytes(valid_pivots),
                    file_name=f"All_Pivots_{key_prefix}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key=f"{key_prefix}_dl_all_pivots"
                )

# ==============================================================================
# ---------- DYNAMIC BASELINE FORECAST (CHỈ HIỆN KHI YÊU CẦU DỰ BÁO) -----------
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

def render_export_buttons(question, r, key_prefix):
    col_doc, col_pdf, col_xlsx, _ = st.columns([1.2, 1.2, 1.2, 1.4])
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

def render_report(r, key_prefix, raw_tables, question=""):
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

    is_deep = bool(r.get("deep_mode"))
    if is_deep:
        st.success("🧠 Hoàn tất báo cáo chuyên sâu: Pivot Table + Insights + Chiến lược & Dự báo.")
    else:
        st.success("⚡ Hoàn tất báo cáo nhanh: Pivot Table & Power BI (Gõ từ khóa *'insights'*, *'chiến lược'*, *'dự báo'* nếu cần phân tích sâu).")

    render_export_buttons(question, r, key_prefix)
    render_audit(r)

    if not is_deep:
        st.markdown(r["answer"])
        render_interactive_dashboard(r.get("primary_analyses", []), f"{key_prefix}_fast", raw_tables)
        return

    # Giao diện đầy đủ chỉ hiện khi được yêu cầu phân tích sâu
    a, b, c = st.tabs(["📊 Power BI & Pivot Table", "🧠 Insights & Kiểm chứng", "💡 Chiến lược & Dự báo"])
    with a:
        st.markdown("### Kết luận tổng quan")
        st.markdown(r["answer"])
        render_interactive_dashboard(r.get("primary_analyses", []), f"{key_prefix}_deep", raw_tables)
    with b:
        st.markdown("### 1. Insight cơ bản")
        render_list(r.get("basic_insights", []), "No basic insight produced.")
        st.markdown("### 2. Insight nghịch lý")
        render_list(r.get("paradoxical_insights", []), "No verified paradox.")
        jm = {j["id"]: j for j in r.get("judgments", [])}
        for x in r.get("paradox_candidates", []):
            st.markdown(f"#### {x['id']} — {x['title']}")
            df = pd.DataFrame(x["records"])
            if not df.empty:
                st.dataframe(df, use_container_width=True, hide_index=True)
            j = jm.get(x["id"])
            if j:
                (st.success if j["supported"] else st.warning)(("SUPPORTED — " if j["supported"] else "NOT SUPPORTED — ") + j["reason"])
        if r.get("limitations"):
            with st.expander("⚠️ Giới hạn diễn giải"):
                render_list(r["limitations"], "")
    with c:
        s = r.get("strategy", empty_strategy())
        f = r.get("forecast", empty_forecast())
        c1, c2, c3 = st.columns(3)
        with c1:
            st.markdown("### ⚡ Ngắn hạn")
            render_list(s.get("short_term", []), "No short-term recommendation.")
            st.markdown("#### 🔮 Dự báo")
            render_outlook(f.get("short_term", []))
        with c2:
            st.markdown("### 🧭 Trung hạn")
            render_list(s.get("medium_term", []), "No medium-term recommendation.")
            st.markdown("#### 🔮 Dự báo")
            render_outlook(f.get("medium_term", []))
        with c3:
            st.markdown("### 🏗️ Dài hạn")
            render_list(s.get("long_term", []), "No long-term recommendation.")
            st.markdown("#### 🔮 Dự báo")
            render_outlook(f.get("long_term", []))

        st.markdown("---")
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
            render_report(m["result"], key_prefix=f"msg_{msg_index}", raw_tables=raw_tables, question=prev_question)
        else:
            st.markdown(m.get("content", ""))

# ---------- MAIN PAGE ----------
st.title("📊 Power BI & Pivot Table AI Agent")
st.markdown("Tự động tạo báo cáo **Power BI & Pivot Table** từ bất kỳ file Excel/CSV nào — Chỉ phân tích sâu *(Insights, Chiến lược, Dự báo)* khi được yêu cầu")
st.markdown("🔥 **Agent phát triển bởi: Group 3 - TINE313** 🔥")

# ==============================================================================
# ---------- KHU VỰC TỰ ĐỘNG: POWER BI & PIVOT TABLE NGAY KHI TẢI FILE ---------
# ==============================================================================
if active_tables:
    instant_pivots = generate_instant_pivots(active_tables)
    auto_report_obj = {
        "answer": f"Báo cáo Pivot Table & Power BI tự động từ nguồn dữ liệu {dataset_label} ({len(instant_pivots)} bảng Pivot được tổng hợp).",
        "primary_analyses": instant_pivots,
        "deep_mode": False,
        "is_vision": False
    }

    with st.container(border=True):
        st.subheader("⚡ Báo cáo Power BI & Pivot Table tự động")
        render_export_buttons(f"Báo cáo tự động - {dataset_label}", auto_report_obj, key_prefix=f"auto_{dataset_sig}")
        render_interactive_dashboard(instant_pivots, key_prefix=f"auto_{dataset_sig}", raw_tables=active_tables)

    with st.expander(f"👀 Xem bảng dữ liệu gốc ({len(active_tables)} bảng)", expanded=False):
        preview_tabs = st.tabs(list(active_tables.keys()))
        for p_tab, (t_name, t_df) in zip(preview_tabs, active_tables.items()):
            with p_tab:
                st.caption(f"Kích thước: {len(t_df)} dòng × {len(t_df.columns)} cột")
                st.dataframe(t_df.head(50), use_container_width=True, hide_index=True)

st.markdown("---")
st.subheader("💬 Trợ lý AI tạo Pivot theo yêu cầu & Phân tích chuyên sâu")

for i, m in enumerate(history):
    prev_q = history[i - 1].get("content", "") if i > 0 and history[i - 1].get("role") == "user" else ""
    render_message(m, i, raw_tables=active_tables, prev_question=prev_q)

col_up, col_opt = st.columns([2, 1])
with col_up:
    uploaded_chart = st.file_uploader(
        "🖼️ Kéo thả ảnh biểu đồ vào đây để AI đọc (Tùy chọn):",
        type=["png", "jpg", "jpeg"]
    )
with col_opt:
    st.markdown("<br>", unsafe_allow_html=True)
    force_deep_mode = st.checkbox(
        "🧠 Kèm Insights, Chiến lược & Dự báo",
        value=False,
        help="Tắt = Chạy siêu nhẹ (chỉ tạo Pivot Table & xuất Word/PDF). Bật = Chạy phân tích sâu."
    )

question = st.chat_input("VD: Tạo bảng Pivot tổng hợp doanh thu theo khu vực và tháng (hoặc thêm 'kèm insights & chiến lược')...")

if question:
    if not get_user_api_key():
        st.error("⚠️ Bạn chưa nhập Google AI Studio API Key! Hãy dán key vào ô bên thanh trái và bấm **✅ Lưu API Key**.")
        st.stop()

    if not uploaded_chart and not active_tables:
        st.error("⚠️ Chưa có dữ liệu! Hãy tải lên 1 file Excel (.xlsx, .xls) hoặc CSV ở thanh bên trái trước khi đặt câu hỏi.")
        st.stop()

    with st.chat_message("user"):
        img_b64 = None
        if uploaded_chart:
            img_bytes = uploaded_chart.getvalue()
            img_b64 = base64.b64encode(img_bytes).decode("utf-8")
            st.image(img_bytes, width=400)
        st.markdown(question)

    is_deep_req = wants_deep_analysis(question, force_deep=force_deep_mode)
    spinner_msg = "🧠 Đang chạy phân tích sâu (Pivot + Insights + Chiến lược + Dự báo)..." if is_deep_req else "⚡ Đang tạo bảng Pivot Table theo yêu cầu..."

    with st.spinner(spinner_msg):
        if img_b64:
            try:
                vision_text = ask_vision(question, img_b64)
                result = {"answer": vision_text, "error": False, "is_vision": True, "deep_mode": False}
            except Exception as e:
                result = {"answer": f"Lỗi đọc ảnh từ Gemini Vision: {e}", "error": True, "is_vision": True, "deep_mode": False}
        else:
            result = ask_agent(question, history, active_tables, dataset_sig, force_deep=force_deep_mode)

    history.append({"role": "user", "content": question, "image": img_b64})
    history.append({"role": "assistant", "content": result["answer"], "result": result})

    if current["title"] == "New chat":
        title = " ".join(question.split())
        current["title"] = title[:34] + ("..." if len(title) > 34 else "")

    st.rerun()
