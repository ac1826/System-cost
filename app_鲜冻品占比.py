import io
import re
import math
import json
import os
import unicodedata
from time import perf_counter
from pathlib import Path
from datetime import datetime
from collections import defaultdict
from copy import deepcopy

import pandas as pd
from period_support import (filename_period, period_label, period_range, workbook_period, group_system_uploads, unique_baselines, filter_period_rows, cumulative_performance, cumulative_ratios, cumulative_spec_ratios, batch_archive)
import streamlit as st
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter, column_index_from_string
from openpyxl.cell.cell import MergedCell
from openpyxl.worksheet.worksheet import Worksheet
from openpyxl.styles import PatternFill, Alignment, Font, Border, Side, Color

_thin_border = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin"),
)


def _apply_borders(ws, min_row=1, max_row=None, min_col=1, max_col=None):
    """Apply thin borders to a range of cells, skipping MergedCell."""
    if max_row is None:
        max_row = ws.max_row
    if max_col is None:
        max_col = ws.max_column
    for r in range(min_row, max_row + 1):
        for c in range(min_col, max_col + 1):
            cell = ws.cell(r, c)
            if not isinstance(cell, MergedCell):
                cell.border = _thin_border


SKIP_STREAMLIT_UI = os.environ.get("FRESH_FROZEN_SKIP_UI") == "1"

_OPENPYXL_MERGED_PATCHED = False


def _patch_openpyxl_merged_cell_writes():
    global _OPENPYXL_MERGED_PATCHED
    if _OPENPYXL_MERGED_PATCHED:
        return

    original_getitem = Worksheet.__getitem__
    original_cell = Worksheet.cell

    def anchor_cell(ws, row, column):
        cell = original_cell(ws, row=row, column=column)
        if not isinstance(cell, MergedCell):
            return cell
        for merged_range in ws.merged_cells.ranges:
            if merged_range.min_row <= row <= merged_range.max_row and merged_range.min_col <= column <= merged_range.max_col:
                return original_cell(ws, row=merged_range.min_row, column=merged_range.min_col)
        return cell

    def patched_getitem(ws, key):
        cell = original_getitem(ws, key)
        if isinstance(cell, MergedCell):
            return anchor_cell(ws, cell.row, cell.column)
        return cell

    def patched_cell(ws, row, column, value=None):
        cell = anchor_cell(ws, row, column)
        if value is not None:
            cell.value = value
        return cell

    Worksheet.__getitem__ = patched_getitem
    Worksheet.cell = patched_cell
    _OPENPYXL_MERGED_PATCHED = True


_patch_openpyxl_merged_cell_writes()

if not SKIP_STREAMLIT_UI:
    st.set_page_config(page_title="鲜冻品占比通用模型", layout="wide")
    st.title("鲜冻品占比通用模型")
    st.caption("上传月系统成本与Q系统成本，自动提取并导出分表结果，表格与明细分开。")


APP_DIR = Path(__file__).resolve().parent
MONITOR_DIR = APP_DIR / "monitor_logs"
MONITOR_DIR.mkdir(parents=True, exist_ok=True)
RUN_LOG_FILE = MONITOR_DIR / "fresh_frozen_run_metrics.jsonl"
DEFAULT_TEMPLATE_CANDIDATES = [
    APP_DIR / "2601系统成本" / "鲜冻品占比-1.xlsx",
    APP_DIR / "鲜冻品占比-1.xlsx",
]
_WORKBOOK_CACHE = {}
_EXTRACT_CACHE = {}


def append_run_log(payload: dict):
    with RUN_LOG_FILE.open("a", encoding="utf-8") as f:
        f.write(json.dumps(payload, ensure_ascii=False) + "\n")


def resolve_target_template_path(month_label: str) -> Path:
    digits = re.sub(r"\D", "", str(month_label or ""))
    if not digits:
        raise FileNotFoundError("未能识别月份，无法定位目标模板文件。")
    month_num = int(digits)
    candidates = [
        APP_DIR / f"26{month_num:02d}系统成本" / f"鲜冻品占比-{month_num}.xlsx",
        APP_DIR / f"鲜冻品占比-{month_num}.xlsx",
        *DEFAULT_TEMPLATE_CANDIDATES,
    ]
    for path in candidates:
        if path.exists():
            return path
    candidates_text = "、".join(str(path) for path in candidates)
    raise FileNotFoundError(f"未找到目标模板文件，请检查：{candidates_text}")


PLANT_CODE_MAP = {
    "蚌埠一厂": "BB1",
    "蚌埠二厂": "BB2",
    "辽阳": "LY",
    "天津": "TJ",
    "兖州": "YZ",
    "大连": "DL",
}

FACTORY_COMPARISON_DETAIL_SHEETS = {
    "BB09": "BB1",
    "BB49": "BB2",
    "TB11": "TX",
    "TJ09": "TJ",
    "LY05": "LY",
    "YZ05": "YZ",
    "GC11": "DL",
}


def normalize_plant_code(plant_name: str) -> str:
    name = str(plant_name).strip()
    return PLANT_CODE_MAP.get(name, 'BB1' if name.upper() == 'BB' else name.upper())


MARKET_PRICE_TEMPLATE_SHEET = "行情价覆盖"
MARKET_PRICE_TEMPLATE_COLUMNS = ["工厂", "分类", "适用范围", "基期行情价", "当前行情价"]


def _market_price_template_df():
    plants = sorted(set(PLANT_CODE_MAP.values()))
    rows = []
    for plant in plants:
        for kind in ("腿肉", "胸肉"):
            for scope in ("普通", "特殊"):
                rows.append(
                    {
                        "工厂": plant,
                        "分类": kind,
                        "适用范围": scope,
                        "基期行情价": None,
                        "当前行情价": None,
                    }
                )
        rows.append(
            {
                "工厂": plant,
                "分类": "其他",
                "适用范围": "普通",
                "基期行情价": None,
                "当前行情价": None,
            }
        )
    return pd.DataFrame(rows, columns=MARKET_PRICE_TEMPLATE_COLUMNS)


def _build_market_price_template_bytes():
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        df = _market_price_template_df()
        df.to_excel(writer, index=False, sheet_name=MARKET_PRICE_TEMPLATE_SHEET)
        ws = writer.book[MARKET_PRICE_TEMPLATE_SHEET]
        widths = {"A": 10, "B": 10, "C": 12, "D": 18, "E": 18}
        for col, width in widths.items():
            ws.column_dimensions[col].width = width
    out.seek(0)
    return out.getvalue()


def to_num(x):
    try:
        if x is None or pd.isna(x):
            return None
        s = str(x).strip()
        if s == "" or s == "-":
            return None
        s = s.replace(",", "").replace("，", "")
        # 支持 (123) 负数格式
        if s.startswith("(") and s.endswith(")"):
            s = "-" + s[1:-1]
        v = float(s)
        if math.isnan(v) or math.isinf(v):
            return None
        return v
    except Exception:
        return None


def norm_code(x):
    if x is None or pd.isna(x):
        return ""
    s = str(x).strip()
    if s.lower() == "nan":
        return ""
    if s.endswith(".0"):
        s = s[:-2]
    return s


def month_from_name(name: str) -> str:
    base = name.rsplit(".", 1)[0]
    m = re.search(r"(20)?(\d{2})(\d{2})(?:\s*\(\d+\))?$", base)
    if m:
        return str(int(m.group(3)))
    m2 = re.search(r"_(\d{4})$", base)
    if m2:
        return str(int(m2.group(1)[-2:]))
    raise ValueError(f"无法识别月份：{name}，请使用带年月的文件名")


def quarter_from_name(name: str) -> str:
    base = name.rsplit(".", 1)[0].upper()
    if "Q2-Q4" in base or "25Q2-Q4" in base:
        return "Q2-Q4"

    m = re.search(r"Q(\d+)", base, flags=re.IGNORECASE)
    if not m:
        return "Q3"

    quarter_no = int(m.group(1))
    return f"Q{quarter_no}"


def quarter_from_files(files) -> str:
    counts = defaultdict(int)
    order = []
    for f in files or []:
        label = quarter_from_name(getattr(f, "name", str(f)))
        counts[label] += 1
        if label not in order:
            order.append(label)
    if not order:
        return "Q3"
    return max(order, key=lambda label: (counts[label], -order.index(label)))


def plant_from_name(name: str) -> str:
    base = name.rsplit(".", 1)[0]
    m = re.match(r"(.+?)系统成本", base)
    if m:
        return m.group(1).strip()
    if "_" in base:
        return base.split("_", 1)[0].strip()
    return base


def _norm_col(c):
    return str(c).strip()


def _score_tsc_columns(cols):
    colset = {_norm_col(c) for c in cols}
    must = {"产品族", "修行后原料", "使用半成品规格", "行类型", "影响口径"}
    strong = {"综合单价", "修形前原料综合耗用单价", "修形利用率", "损耗率", "半成品修形人工成本", "半成品总成本", "半成品入库量"}
    score = 0
    score += 6 * len(must & colset)
    score += 3 * len(strong & colset)
    if any(_norm_col(c).startswith("310") for c in cols):
        score += 2
    return score


def _score_part_columns(cols):
    colset = {_norm_col(c) for c in cols}
    keys = {"物料号", "原料号", "原料描述", "实际数量", "调整后实际量", "辅助"}
    score = 0
    score += 4 * len(keys & colset)
    if "分类" in colset:
        score += 1
    return score


def read_sheet_safe(xls: pd.ExcelFile, sheet_name: str, score_fn=None):
    best_df = None
    best_score = -1
    for h in (0, 1, None):
        try:
            df = pd.read_excel(xls, sheet_name=sheet_name, header=h)
        except Exception:
            continue
        score = score_fn(df.columns) if score_fn else 0
        if score > best_score:
            best_df = df
            best_score = score
    return best_df


def read_tsc_df(xls: pd.ExcelFile, kind: str):
    target = f"{kind}TSC"
    for sn in xls.sheet_names:
        if sn == target:
            return read_sheet_safe(xls, sn, score_fn=_score_tsc_columns)
    return None


def read_part_df(xls: pd.ExcelFile, kind: str):
    if str(kind).strip() == "特殊":
        return read_sheet_safe(xls, "特殊", score_fn=_score_part_columns) if "特殊" in xls.sheet_names else None
    for sn in xls.sheet_names:
        if sn.endswith(kind) and not sn.endswith("TSC"):
            return read_sheet_safe(xls, sn, score_fn=_score_part_columns)
    return None


def find_col(cols, name, fallback=None):
    for c in cols:
        if str(c).strip() == name:
            return c
    if fallback is not None and 0 <= fallback < len(cols):
        return cols[fallback]
    return None


def parse_tsc(tsc_df: pd.DataFrame):
    def pick_col(preferred_names, fallback=None):
        for n in preferred_names:
            c = find_col(cols, n)
            if c is not None:
                return c
        if fallback is not None and 0 <= fallback < len(cols):
            return cols[fallback]
        return None

    def detect_col_by_tokens(candidates, tokens):
        best_col, best_score = None, 0
        sample_n = min(120, len(tsc_df))
        for c in candidates:
            score = 0
            for i in range(sample_n):
                v = tsc_df.iloc[i][c]
                if pd.isna(v):
                    continue
                s = str(v).strip()
                if any(t in s for t in tokens):
                    score += 1
            if score > best_score:
                best_col, best_score = c, score
        return best_col if best_score > 0 else None

    cols = list(tsc_df.columns)
    if len(cols) < 5:
        return [], {}

    c_prod = pick_col(["产品族"], 0)
    c_mat = pick_col(["修行后原料", "修形后原料"], 1)
    c_spec = pick_col(["使用半成品规格"], 2)
    c_type = pick_col(["行类型"], None)
    c_scope = pick_col(["影响口径"], None)

    # 部分Q表会把“行类型/影响口径”标题吞掉，改为按内容识别列
    if c_type is None:
        c_type = detect_col_by_tokens(cols[: min(10, len(cols))], ["实际单价", "实际价格", "规格占比", "差异", "对半成品成本的影响"])
    if c_scope is None:
        c_scope = detect_col_by_tokens(cols[: min(10, len(cols))], ["总成本", "单位成本"])

    if c_type is None:
        c_type = cols[3]
    if c_scope is None and c_type in cols:
        idx = cols.index(c_type)
        if idx + 1 < len(cols):
            c_scope = cols[idx + 1]
    if c_scope is None:
        c_scope = cols[4]
    c_mix = find_col(cols, "综合单价", 8)
    c_pre = find_col(cols, "修形前原料综合耗用单价", 9)
    c_util = find_col(cols, "修形利用率", 10)
    c_loss = find_col(cols, "损耗率", 11)
    c_lab = find_col(cols, "半成品修形人工成本", 13)
    c_total = find_col(cols, "半成品总成本", 14)
    c_in = find_col(cols, "半成品入库量", 15)

    raw_cols = cols[5:8] if len(cols) >= 8 else []
    if c_mix is not None and c_mix in cols:
        idx = cols.index(c_mix)
        raw_cols = cols[5:idx] if idx > 5 else []

    code_to_spec = {}
    for rc in raw_cols:
        v = None
        for i in range(min(10, len(tsc_df))):
            v = tsc_df.iloc[i][rc]
            if pd.notna(v) and str(v).strip() != "":
                break
        code_to_spec[norm_code(rc)] = str(v).strip() if pd.notna(v) else ""

    rows = []
    cur_prod, cur_mat, cur_spec = "", "", ""
    for _, r in tsc_df.iterrows():
        prod = r.get(c_prod)
        mat = norm_code(r.get(c_mat))
        spec = r.get(c_spec)
        if pd.notna(prod) and str(prod).strip() != "":
            cur_prod = str(prod).strip()
        if mat:
            cur_mat = mat
        if pd.notna(spec) and str(spec).strip() != "":
            cur_spec = str(spec).strip()

        rtype = "" if pd.isna(r.get(c_type)) else str(r.get(c_type)).strip()
        scope = "" if pd.isna(r.get(c_scope)) else str(r.get(c_scope)).strip()
        if not cur_mat or not rtype:
            continue

        raw_share = {}
        for rc in raw_cols:
            val = to_num(r.get(rc))
            if val is not None:
                raw_share[norm_code(rc)] = val

        rows.append(
            {
                "产品族": cur_prod,
                "修行后原料": cur_mat,
                "使用半成品规格": cur_spec,
                "行类型": rtype,
                "影响口径": scope,
                "综合单价": to_num(r.get(c_mix)) if c_mix is not None else None,
                "修形前原料综合耗用单价": to_num(r.get(c_pre)) if c_pre is not None else None,
                "修形利用率": to_num(r.get(c_util)) if c_util is not None else None,
                "损耗率": to_num(r.get(c_loss)) if c_loss is not None else None,
                "半成品修形人工成本": to_num(r.get(c_lab)) if c_lab is not None else None,
                "半成品总成本": to_num(r.get(c_total)) if c_total is not None else None,
                "半成品入库量": to_num(r.get(c_in)) if c_in is not None else None,
                "raw_share": raw_share,
            }
        )
    return rows, code_to_spec


def parse_part(part_df: pd.DataFrame):
    if part_df is None or part_df.empty:
        return []
    cols = list(part_df.columns)
    # 优先按列名识别，失败再回退位置
    def pick_col(*names, fallback=None):
        for n in names:
            for c in cols:
                if str(c).strip() == n:
                    return c
        if fallback is not None and 0 <= fallback < len(cols):
            return cols[fallback]
        return None

    c_mat = pick_col("物料号", "物料号　　", fallback=1)
    c_raw_code = pick_col("原料号", "原料号　　", fallback=4)
    c_raw_desc = pick_col("原料描述", "原料描述　", fallback=5)
    c_qty = pick_col("实际数量", "调整后实际量", fallback=6)
    c_aux = pick_col("辅助", fallback=9)

    out = []
    for _, row in part_df.iterrows():
        mat = norm_code(row.get(c_mat))
        raw_code = norm_code(row.get(c_raw_code))
        raw_desc = "" if c_raw_desc is None or pd.isna(row.get(c_raw_desc)) else str(row.get(c_raw_desc)).strip()
        qty = to_num(row.get(c_qty)) if c_qty is not None else None
        aux = to_num(row.get(c_aux)) if c_aux is not None else None
        if not mat or not raw_code or qty is None or qty <= 0:
            continue
        fresh_frozen = "冻品" if "冻品" in raw_desc else ("鲜品" if "鲜品" in raw_desc else "")
        out.append(
            {
                "修行后原料": mat,
                "原料号": raw_code,
                "原料描述": raw_desc,
                "数量": qty,
                "鲜冻": fresh_frozen,
                "辅助": aux,
            }
        )
    return out


def _row_type_text(row_or_text) -> str:
    if isinstance(row_or_text, dict):
        row_or_text = row_or_text.get("行类型", "")
    return "" if row_or_text is None else str(row_or_text).strip()


def _is_actual_price_row_type(row_or_text) -> bool:
    text = _row_type_text(row_or_text)
    return "实际单价" in text or "实际价格" in text


def _is_current_actual_price_row_type(row_or_text) -> bool:
    text = _row_type_text(row_or_text)
    return any(token in text for token in ("月实际单价", "月实际价格", "本月实际单价", "本月实际价格")) or bool(
        re.search(r"Q[1-4]实际(?:单价|价格)", text, re.I)
    )


def _actual_price_row_score(row):
    if not isinstance(row, dict):
        return 0
    score = 0
    for k in ("半成品总成本", "修形前原料综合耗用单价", "综合单价", "半成品入库量"):
        if to_num(row.get(k)) is not None:
            score += 1
    return score


def _baseline_actual_rank(row_or_text, quarter_label: str | None = None):
    text = _row_type_text(row_or_text).replace(" ", "")
    if "规格占比" in text or not _is_actual_price_row_type(text):
        return None
    quarter_text = str(quarter_label or "").strip().upper()
    text_upper = text.upper()
    if quarter_text and quarter_text in text_upper:
        return 0
    if re.search(r"Q[1-4]", text_upper):
        return 1
    if any(token in text for token in ("25年实际单价", "25年实际价格", "25实际单价", "25实际价格")):
        return 2
    return None


def first_match(rows_by_type: dict, include_text: str, exclude_text: str = ""):
    def as_list(v):
        return v if isinstance(v, list) else [v]

    def score_row(row):
        return _actual_price_row_score(row)

    for k, v in rows_by_type.items():
        if include_text in k and (exclude_text == "" or exclude_text not in k):
            rows = [r for r in as_list(v) if isinstance(r, dict)]
            if not rows:
                continue
            rows.sort(key=score_row, reverse=True)
            return rows[0]
    return None


def first_match_any(rows_by_type: dict, include_texts, exclude_texts=()):
    include_list = [str(t) for t in (include_texts or []) if str(t)]
    exclude_list = [str(t) for t in (exclude_texts or []) if str(t)]

    def as_list(v):
        return v if isinstance(v, list) else [v]

    def score_row(row):
        return _actual_price_row_score(row)

    for k, v in rows_by_type.items():
        if include_list and not any(text in k for text in include_list):
            continue
        if exclude_list and any(text in k for text in exclude_list):
            continue
        rows = [r for r in as_list(v) if isinstance(r, dict)]
        if not rows:
            continue
        rows.sort(key=score_row, reverse=True)
        return rows[0]
    return None


def _first_actual_price_match(rows_by_type: dict | None, must_include=(), include_any=(), exclude_texts=()):
    if not rows_by_type:
        return None
    must_list = [str(t) for t in (must_include or []) if str(t)]
    include_list = [str(t) for t in (include_any or []) if str(t)]
    exclude_list = [str(t) for t in (exclude_texts or []) if str(t)]

    def as_list(v):
        return v if isinstance(v, list) else [v]

    def score_row(row):
        return _actual_price_row_score(row)

    for k, v in rows_by_type.items():
        key = str(k)
        if must_list and not all(text in key for text in must_list):
            continue
        if include_list and not any(text in key for text in include_list):
            continue
        if exclude_list and any(text in key for text in exclude_list):
            continue
        if "实际单价" not in key and "实际价格" not in key:
            continue
        rows = [r for r in as_list(v) if isinstance(r, dict)]
        if not rows:
            continue
        rows.sort(key=score_row, reverse=True)
        return rows[0]
    return None


def _select_baseline_actual_row(sources, quarter_label: str):
    source_list = [source for source in (sources or []) if source]
    candidates = []

    def as_list(v):
        return v if isinstance(v, list) else [v]

    for source_idx, source in enumerate(source_list):
        for key_idx, (key, value) in enumerate(source.items()):
            rank = _baseline_actual_rank(key, quarter_label)
            if rank is None:
                continue
            rows = [r for r in as_list(value) if isinstance(r, dict)]
            for row_idx, row in enumerate(rows):
                candidates.append(
                    (
                        rank,
                        source_idx,
                        key_idx,
                        -_actual_price_row_score(row),
                        row_idx,
                        row,
                    )
                )
    if not candidates:
        return None
    candidates.sort(key=lambda item: item[:-1])
    return candidates[0][-1]


def match_impact_row(rows_by_type: dict, prefer_scope: str = ""):
    def as_list(v):
        return v if isinstance(v, list) else [v]

    def pick(rows):
        if not rows:
            return None
        if prefer_scope:
            scoped = [r for r in rows if str(r.get("影响口径", "")).strip() == prefer_scope]
            if scoped:
                rows = scoped
        rows = [r for r in rows if isinstance(r, dict)]
        if not rows:
            return None
        rows.sort(
            key=lambda r: (
                to_num(r.get("半成品总成本")) is not None,
                to_num(r.get("修形前原料综合耗用单价")) is not None,
            ),
            reverse=True,
        )
        return rows[0]

    for k, v in rows_by_type.items():
        if "对半成品成本的影响" in k:
            row = pick(as_list(v))
            if row is not None:
                return row
    return None


def select_material_rows(md: dict, qd: dict, quarter_label: str):
    mrow = first_match_any(md, ("月实际单价", "月实际价格", "本月实际单价", "本月实际价格"), ("Q", "25"))
    if mrow is None:
        mrow = next((first_match(md, key) for key in md
                     if re.search(r"Q[1-4]实际(?:单价|价格)", key, re.I)
                     and str(quarter_label or "").upper() not in key.upper()), None)
    qrow = _select_baseline_actual_row([qd, md], quarter_label)
    diff = first_match(md, "差异", "")
    return mrow, qrow, diff


def select_actual_rows(md: dict, qd: dict, quarter_label: str):
    current = first_match_any(md, ("月实际单价", "月实际价格", "本月实际单价", "本月实际价格"), ("Q", "25"))
    if current is None:
        current = next((first_match(md, key) for key in md
                        if re.search(r"Q[1-4]实际(?:单价|价格)", key, re.I)
                        and str(quarter_label or "").upper() not in key.upper()), None)
    if current is None:
        current = first_match_any(md, ("实际单价", "实际价格"), ("Q", "25"))
    if current is None:
        current = first_match_any(md, ("实际单价", "实际价格"))

    previous = _select_baseline_actual_row([md, qd], quarter_label)
    return current, previous


def _resolve_effective_q_qty(qrow: dict | None, impact_row: dict | None, kind: str | None = None):
    if impact_row is not None and "权威基期产量" in impact_row:
        return to_num(impact_row.get("权威基期产量")) or 0.0
    q_qty = to_num((qrow or {}).get("半成品入库量"))
    if str(kind or "").strip() == "特殊" or _is_group_level_row(impact_row):
        return q_qty or 0.0
    if q_qty in (None, 0):
        q_qty = to_num((impact_row or {}).get("半成品入库量"))
    return q_qty or 0.0


def _resolve_effective_month_qty(mrow: dict | None, impact_row: dict | None):
    if impact_row is not None and "权威本月产量" in impact_row:
        return to_num(impact_row.get("权威本月产量")) or 0.0
    return to_num((mrow or {}).get("半成品入库量")) or 0.0


def _is_zero_market_suppressed_impact_row(row: dict | None):
    if not row:
        return False

    price = to_num(row.get("修形前原料综合耗用单价"))
    util = to_num(row.get("修形利用率"))
    loss = to_num(row.get("损耗率"))
    raw = to_num(row.get("半成品原料成本"))
    lab = to_num(row.get("半成品修形人工成本"))
    total = to_num(row.get("半成品总成本"))

    if raw is None and all(v is not None for v in (price, util, loss)):
        raw = price + util + loss
    if total is None and raw is not None and lab is not None:
        total = raw + lab

    normalized_values = tuple(0.0 if v is None else float(v) for v in (price, util, loss, raw, lab, total))
    return all(abs(v) < 1e-12 for v in normalized_values)

def _actual_metric_values(row: dict | None, kind: str):
    if not row:
        return {}

    def pick(primary_key: str, fallback_key: str):
        value = to_num(row.get(primary_key))
        if value is None:
            value = to_num(row.get(fallback_key))
        return value

    pre = pick("修形前原料综合耗用单价", "pre")
    util = pick("修形利用率", "util")
    loss = pick("损耗率", "loss")
    raw = pick("半成品原料成本", "raw")
    lab = pick("半成品修形人工成本", "lab")
    qty = pick("半成品入库量", "qty")
    if raw is None:
        raw = _calc_raw_cost(kind, pre, util, loss)
    return {
        "pre": pre,
        "util": util,
        "loss": loss,
        "raw": raw,
        "lab": lab,
        "qty": qty,
    }


def _has_total_metrics(row: dict | None):
    if not row:
        return False
    metric_keys = [
        "修形前原料综合耗用单价",
        "修形利用率",
        "损耗率",
        "半成品修形人工成本",
        "半成品总成本",
    ]
    return any(to_num(row.get(key)) is not None for key in metric_keys)


TOTAL_IMPACT_METRIC_KEYS = (
    "修形前原料综合耗用单价",
    "修形利用率",
    "损耗率",
    "半成品修形人工成本",
    "半成品总成本",
)

IMPACT_RECONCILIATION_TOLERANCE = 1e-6


def _impact_source_total(row: dict | None):
    row = row or {}
    values = [to_num(row.get(key)) for key in TOTAL_IMPACT_METRIC_KEYS[:4]]
    if any(value is None for value in values):
        return None
    return sum(values)


def _impact_row_reconciles(row: dict | None, tolerance=IMPACT_RECONCILIATION_TOLERANCE):
    calculated = _impact_source_total(row)
    reported = to_num((row or {}).get("半成品总成本"))
    return calculated is not None and reported is not None and abs(calculated - reported) <= tolerance


def _authoritative_impact_for_record(rec: dict, mat):
    mat = norm_code(mat)
    # 对照报表只用于核对和名称映射，不是当月成本数据源。
    # 缺项由 resolve_material_impact 的源表回退路径处理。
    return (rec.get("month_total_impact_map") or {}).get(mat)


def _has_complete_total_metrics(row: dict | None):
    if not row:
        return False
    return all(to_num(row.get(key)) is not None for key in TOTAL_IMPACT_METRIC_KEYS)


def _is_group_level_row(row: dict | None):
    return bool((row or {}).get("组级记录"))


def _rows_are_group_level(rows_by_type: dict | None):
    return any(_is_group_level_row(row) for rows in (rows_by_type or {}).values() for row in (rows or []))


def _is_supported_material(mat, rows_by_type: dict | None = None):
    return _looks_like_semifinished_code(mat) or _rows_are_group_level(rows_by_type)


def _build_blank_total_impact_row(base_row: dict | None, qty=None):
    base_row = base_row or {}
    return {
        "产品族": base_row.get("产品族", ""),
        "修行后原料": base_row.get("修行后原料", ""),
        "使用半成品规格": base_row.get("使用半成品规格", ""),
        "行类型": "对半成品成本的影响",
        "影响口径": "总成本",
        "综合单价": None,
        "修形前原料综合耗用单价": None,
        "修形利用率": None,
        "损耗率": None,
        "半成品原料成本": None,
        "半成品修形人工成本": None,
        "半成品总成本": None,
        "半成品入库量": qty,
        "raw_share": {},
    }


def _scale_unit_impact_row(unit_row: dict, qty, base_row: dict | None = None):
    base_row = base_row or unit_row or {}
    scaled = _build_blank_total_impact_row(base_row, qty=qty)
    if qty in (None, 0):
        return scaled
    metric_keys = [
        "修形前原料综合耗用单价",
        "修形利用率",
        "损耗率",
        "半成品修形人工成本",
        "半成品总成本",
    ]
    for key in metric_keys:
        value = to_num((unit_row or {}).get(key))
        if value is not None:
            scaled[key] = value * qty
    return scaled


def resolve_material_impact(
    kind: str,
    md: dict,
    qd: dict,
    quarter_label: str,
    market_map: dict | None = None,
    fallback_actual_map: dict | None = None,
    calculation_kind_map: dict | None = None,
    authoritative_month_impact: dict | None = None,
):
    market_map = market_map or {}
    fallback_actual_map = fallback_actual_map or {}
    calculation_kind_map = calculation_kind_map or {}

    # Keep the workbook-extracted monthly total row on a separate path.  This
    # prevents a parsed/rebuilt impact row from replacing the authoritative TSC
    # split later in the export pipeline.
    month_impact = dict(authoritative_month_impact) if authoritative_month_impact else None
    if month_impact is None and "对半成品成本的影响" in md:
        impact_rows = md.get("对半成品成本的影响") or []
        month_impact = match_impact_row({"对半成品成本的影响": impact_rows}, prefer_scope="总成本")
    if month_impact is None:
        month_impact = match_impact_row(md, prefer_scope="总成本")

    if month_impact is not None and month_impact.get("新增无基期"):
        return month_impact

    quarter_impact = None
    if "对半成品成本的影响" in qd:
        impact_rows = qd.get("对半成品成本的影响") or []
        quarter_impact = match_impact_row({"对半成品成本的影响": impact_rows}, prefer_scope="总成本")
    if quarter_impact is None:
        quarter_impact = match_impact_row(qd, prefer_scope="总成本")

    # A complete monthly TSC total-impact row is authoritative. In particular,
    # Q-workbook manual labor data must never overwrite labor already supplied by
    # the monthly TSC row. Special workbooks sometimes expose an all-zero
    # placeholder, which is treated as missing and rebuilt below.
    if (
        month_impact is not None
        and _has_complete_total_metrics(month_impact)
        and _impact_row_reconciles(month_impact)
        and not (kind == "特殊" and _is_zero_market_suppressed_impact_row(month_impact))
    ):
        return month_impact

    impact = month_impact if month_impact is not None else quarter_impact
    if impact is not None:
        impact = dict(impact)
        if kind == "特殊" and _is_zero_market_suppressed_impact_row(impact):
            for key in TOTAL_IMPACT_METRIC_KEYS:
                impact[key] = None

    mrow, qrow, diff = select_material_rows(md, qd, quarter_label)
    current_actual, previous_actual = select_actual_rows(md, qd, quarter_label)
    base_row = current_actual or mrow or impact or qrow or diff or previous_actual or {}
    if not base_row:
        return None

    mat = norm_code(base_row.get("修行后原料") or (impact or {}).get("修行后原料"))
    calculation_kind = calculation_kind_map.get(mat) or kind

    qty = to_num((current_actual or {}).get("半成品入库量"))
    if qty is None:
        qty = to_num((mrow or {}).get("半成品入库量"))

    fallback_actual = (fallback_actual_map.get(mat) or {}) if mat else {}
    current_vals = _actual_metric_values(current_actual or mrow, calculation_kind)
    previous_vals = _actual_metric_values(previous_actual, calculation_kind)
    for key in ("util", "loss", "raw", "lab"):
        if to_num(previous_vals.get(key)) is None and to_num(fallback_actual.get(key)) is not None:
            previous_vals[key] = fallback_actual.get(key)

    previous_pre = to_num((previous_actual or {}).get("修形前原料综合耗用单价"))
    if previous_pre is None:
        previous_pre = to_num(fallback_actual.get("pre"))
    if previous_pre is None:
        previous_pre = to_num((market_map.get(mat) or {}).get("previous_pre"))

    if impact is not None:
        impact = _fill_missing_total_metrics(
            impact,
            calculation_kind,
            current_vals,
            previous_vals,
            previous_pre,
        )
        # Keep a monthly/Q total row as the base even when it is only
        # partially populated.  Missing fields may be rebuilt below, but
        # values already supplied by TSC must not be discarded or replaced.
        if _has_complete_total_metrics(impact) and _impact_row_reconciles(impact):
            return impact

    unit_impact = None
    if "对半成品成本的影响" in md:
        unit_impact = match_impact_row({"对半成品成本的影响": md.get("对半成品成本的影响") or []}, prefer_scope="单位成本")
    if unit_impact is None:
        unit_impact = match_impact_row(md, prefer_scope="单位成本")
    if unit_impact is None and "对半成品成本的影响" in qd:
        unit_impact = match_impact_row({"对半成品成本的影响": qd.get("对半成品成本的影响") or []}, prefer_scope="单位成本")
    if unit_impact is None:
        unit_impact = match_impact_row(qd, prefer_scope="单位成本")
    if unit_impact is not None and qty not in (None, 0):
        scaled_unit = _scale_unit_impact_row(unit_impact, qty, base_row=base_row)
        if impact is None:
            return scaled_unit
        for key in TOTAL_IMPACT_METRIC_KEYS:
            if to_num(impact.get(key)) is None and to_num(scaled_unit.get(key)) is not None:
                impact[key] = scaled_unit[key]
        if _has_complete_total_metrics(impact) and _impact_row_reconciles(impact):
            return impact

    if impact is None:
        impact = _build_blank_total_impact_row(base_row, qty=qty)
    impact = _fill_missing_total_metrics(impact, calculation_kind, current_vals, previous_vals, previous_pre)
    return impact if _has_total_metrics(impact) or base_row else None

def _validate_part_material_coverage(records, quarter_label, kind):
    issues = []
    for rec in records:
        plant = rec.get("plant", "")
        rec_q_label = rec.get("q_label") or quarter_label
        month_rows = rec.get("month_tsc_rows") or []
        q_rows = rec.get("q_tsc_rows") or []
        month_parts = rec.get("month_part_rows") or []
        q_parts = rec.get("q_part_rows") or []
        month_part_mats = {norm_code(part.get("修行后原料")) for part in month_parts if norm_code(part.get("修行后原料"))}
        q_part_mats = {norm_code(part.get("修行后原料")) for part in q_parts if norm_code(part.get("修行后原料"))}

        m_grp = defaultdict(lambda: defaultdict(list))
        q_grp = defaultdict(lambda: defaultdict(list))
        for row in month_rows:
            m_grp[row["修行后原料"]][row["行类型"]].append(row)
        for row in q_rows:
            q_grp[row["修行后原料"]][row["行类型"]].append(row)

        market_map = rec.get("market_impact_map") or {}
        fallback_actual_map = rec.get("fallback_actual_map") or {}
        calculation_kind_map = rec.get("calculation_kind_map") or {}
        allowed_mats = rec.get("allowed_mats")
        missing_month = []
        missing_q = []
        excluded_mats = set()
        for mat in sorted(set(m_grp.keys()) | set(q_grp.keys())):
            if allowed_mats is not None and mat not in allowed_mats:
                continue
            md = m_grp.get(mat, {})
            qd = q_grp.get(mat, {})
            impact = resolve_material_impact(
                kind,
                md,
                qd,
                rec_q_label,
                market_map=market_map,
                fallback_actual_map=fallback_actual_map,
                calculation_kind_map=calculation_kind_map,
                authoritative_month_impact=_authoritative_impact_for_record(rec, mat),
            )
            if impact is None or impact.get("影响口径") != "总成本":
                continue

            current_actual, previous_actual = select_actual_rows(md, qd, rec_q_label)
            mrow, qrow, _ = select_material_rows(md, qd, rec_q_label)
            month_qty = _resolve_effective_month_qty(current_actual or mrow, impact)
            q_qty = to_num((previous_actual or qrow or {}).get("半成品入库量")) or 0.0

            if _rows_are_group_level(md) or _rows_are_group_level(qd):
                continue

            missing_month_flag = month_qty > 0 and mat not in month_part_mats
            missing_q_flag = q_qty > 0 and mat not in q_part_mats
            if missing_month_flag:
                missing_month.append(mat)
            if missing_q_flag:
                missing_q.append(mat)
            # 基期没有展开明细并不抹掉当期有效的 TSC 成本影响；
            # 只在当期产量无法由当期展开明细核对时排除物料。
            if missing_month_flag:
                excluded_mats.add(mat)

        if excluded_mats:
            if allowed_mats is None:
                allowed_mats = set()
            rec["allowed_mats"] = set(allowed_mats) - excluded_mats

        if missing_month or missing_q:
            issues.append(
                {
                    "plant": plant,
                    "month": missing_month,
                    "quarter": missing_q,
                }
            )

    return None


def _validate_tsc_material_overlap(records, quarter_label, kind, min_overlap_ratio: float = 0.6):
    issues = []

    def _material_set(rows):
        mats = set()
        for row in rows or []:
            mat = norm_code(row.get("修行后原料"))
            if not mat or mat == "0":
                continue
            if not re.fullmatch(r"\d+", mat):
                continue
            mats.add(mat)
        return mats

    for rec in records:
        plant = rec.get("plant", "")
        month_rows = rec.get("source_month_tsc_rows") or rec.get("month_tsc_rows") or []
        q_rows = rec.get("q_tsc_rows") or []
        month_mats = _material_set(month_rows)
        q_mats = _material_set(q_rows)
        if not month_mats or not q_mats:
            continue
        overlap = month_mats & q_mats
        ratio = len(overlap) / min(len(month_mats), len(q_mats))
        if ratio >= min_overlap_ratio:
            continue
        issues.append(
            {
                "plant": plant,
                "ratio": ratio,
                "month_only": sorted(month_mats - q_mats),
                "quarter_only": sorted(q_mats - month_mats),
            }
        )

    if not issues:
        return

    parts = []
    for item in issues:
        month_only = ', '.join(item['month_only'][:5]) or '-'
        quarter_only = ', '.join(item['quarter_only'][:5]) or '-'
        parts.append(
            f"{item['plant']}：月/Q半成品重合度 {item['ratio']:.0%}，月独有[{month_only}]，Q独有[{quarter_only}]"
        )
    detail = ' | '.join(parts[:8])
    return f"{kind} 月文件与Q文件的半成品结构存在差异。{detail}。将按当前上传数据继续计算。"


def _leg_amount_denominator(values: dict | None) -> float:
    """Standard leg denominator: all mapped quantities except 80g."""
    values = values or {}
    return max(0.0, sum(_safe_float(value) for value in values.values()) - _safe_float(values.get("80g")))


def build_kind(records, month_label, quarter_label, kind, material_spec_profile=None):
    s1_rows = []
    m_fs = defaultdict(lambda: {"冻品": 0.0, "鲜品": 0.0})
    q_fs = defaultdict(lambda: {"冻品": 0.0, "鲜品": 0.0})
    m_spec = defaultdict(lambda: defaultdict(float))
    q_spec = defaultdict(lambda: defaultdict(float))
    spec_set = set()
    spec_group_fn = _spec_group_fn_for_kind(kind)

    for rec in records:
        plant = rec["plant"]
        month_rows = rec["month_tsc_rows"]
        q_rows = rec["q_tsc_rows"]
        rec_q_label = rec.get("q_label") or quarter_label
        code_to_spec = rec["code_to_spec"]
        month_parts = rec["month_part_rows"]
        q_parts = rec["q_part_rows"]
        month_fs_parts = rec.get("month_part_rows_raw") if kind == "腿肉" else None
        q_fs_parts = rec.get("q_part_rows_raw") if kind == "腿肉" else None
        if month_fs_parts is None:
            month_fs_parts = month_parts
        if q_fs_parts is None:
            q_fs_parts = q_parts

        m_grp = defaultdict(lambda: defaultdict(list))
        q_grp = defaultdict(lambda: defaultdict(list))
        for r in month_rows:
            m_grp[r["修行后原料"]][r["行类型"]].append(r)
        for r in q_rows:
            q_grp[r["修行后原料"]][r["行类型"]].append(r)
        market_map = rec.get("market_impact_map") or {}
        fallback_actual_map = rec.get("fallback_actual_map") or {}
        calculation_kind_map = rec.get("calculation_kind_map") or {}
        allowed_mats = rec.get("allowed_mats")

        agg = {
            "工厂": plant,
            "原料采购单价影响": 0.0,
            "行情影响": 0.0,
            "扣除行情后采购绩效": 0.0,
            "修形利用率影响": 0.0,
            "损耗率影响": 0.0,
            "修形人工成本影响": 0.0,
            "综合影响": 0.0,
            f"{month_label}月产量": 0.0,
            f"{quarter_label}月均产量": 0.0,
        }

        mats = sorted(set(m_grp.keys()) | set(q_grp.keys()))
        valid_mats = set()
        for mat in mats:
            md = m_grp.get(mat, {})
            qd = q_grp.get(mat, {})
            if not _is_supported_material(mat, md) and not _is_supported_material(mat, qd):
                continue
            if allowed_mats is not None and mat not in allowed_mats:
                continue

            impact = resolve_material_impact(
                kind,
                md,
                qd,
                rec_q_label,
                market_map=market_map,
                fallback_actual_map=fallback_actual_map,
                calculation_kind_map=calculation_kind_map,
                authoritative_month_impact=_authoritative_impact_for_record(rec, mat),
            )
            if impact is None or impact.get("影响口径") != "总成本":
                continue

            mrow, qrow, diff = select_material_rows(md, qd, rec_q_label)

            m_qty = _resolve_effective_month_qty(mrow, impact)
            q_qty = _resolve_effective_q_qty(qrow, impact, kind)
            if m_qty <= 0:
                continue

            include_production = mat not in rec.get("production_excluded_mats", set())
            if include_production:
                valid_mats.add(mat)
            price_impact = to_num(impact.get("修形前原料综合耗用单价")) or 0.0
            market_gap = _calc_market_gap(kind, price_impact, market_map, mat, m_qty, q_qty, impact)

            agg["原料采购单价影响"] += price_impact
            agg["行情影响"] += market_gap
            agg["修形利用率影响"] += to_num(impact.get("修形利用率")) or 0.0
            agg["损耗率影响"] += to_num(impact.get("损耗率")) or 0.0
            agg["修形人工成本影响"] += to_num(impact.get("半成品修形人工成本")) or 0.0
            if include_production:
                agg[f"{month_label}月产量"] += m_qty
                agg[f"{quarter_label}月均产量"] += q_qty

        for p in month_fs_parts:
            t, q = p["鲜冻"], p["数量"]
            if t in ("冻品", "鲜品"):
                m_fs[plant][t] += q

        for p in month_parts:
            q = p["数量"]
            raw_code = norm_code(p.get("原料号"))
            spec_text = code_to_spec.get(raw_code, "")
            raw_desc = str(p.get("原料描述") or "")
            spec = _resolve_spec_bucket(kind, raw_code, spec_text, raw_desc, spec_group_fn, material_spec_profile)
            if spec:
                spec_set.add(spec)
                m_spec[plant][spec] += q

        for p in q_fs_parts:
            t, q = p["鲜冻"], p["数量"]
            if t in ("冻品", "鲜品"):
                q_fs[plant][t] += q

        for p in q_parts:
            q = p["数量"]
            raw_code = norm_code(p.get("原料号"))
            spec_text = code_to_spec.get(raw_code, "")
            raw_desc = str(p.get("原料描述") or "")
            spec = _resolve_spec_bucket(kind, raw_code, spec_text, raw_desc, spec_group_fn, material_spec_profile)
            if spec:
                spec_set.add(spec)
                q_spec[plant][spec] += q

        # Q月均产量兜底：来自Q明细“辅助”或数量汇总（按千单位）。
        # 仅统计已纳入影响计算的半成品物料，避免被无关物料放大。
        q_qty_fallback = 0.0
        if q_parts and valid_mats:
            aux_by_mat = defaultdict(float)
            qty_sum = 0.0
            for p in q_parts:
                mat = p.get("修行后原料")
                if mat not in valid_mats:
                    continue
                if p.get("辅助") is not None:
                    aux_by_mat[mat] = max(aux_by_mat[mat], float(p["辅助"]))
                qty_sum += float(p["数量"])
            q_qty_fallback = (sum(aux_by_mat.values()) / 1000.0) if aux_by_mat else (qty_sum / 1000.0)

        if (
            agg[f"{quarter_label}月均产量"] == 0
            and q_qty_fallback > 0
        ):
            agg[f"{quarter_label}月均产量"] = q_qty_fallback

        s1_rows.append(agg)

    s1 = pd.DataFrame(s1_rows)
    if not s1.empty:
        s1["扣除行情后采购绩效"] = s1["原料采购单价影响"] - s1["行情影响"]
        s1["综合影响"] = (
            s1["扣除行情后采购绩效"]
            + s1["修形利用率影响"]
            + s1["损耗率影响"]
            + s1["修形人工成本影响"]
        )
        # 对齐目标模板口径：不展示完全为0的工厂行（避免空工厂干扰展示与汇总版式）
        value_cols = [
            "原料采购单价影响",
            "行情影响",
            "扣除行情后采购绩效",
            "修形利用率影响",
            "损耗率影响",
            "修形人工成本影响",
            "综合影响",
            f"{month_label}月产量",
            f"{quarter_label}月均产量",
        ]
        numeric_view = s1[value_cols].apply(pd.to_numeric, errors="coerce").fillna(0.0)
        non_zero_mask = numeric_view.abs().sum(axis=1) > 0
        if non_zero_mask.any():
            s1 = s1.loc[non_zero_mask].reset_index(drop=True)

        ordered_cols = [
            "工厂",
            "原料采购单价影响",
            "行情影响",
            "扣除行情后采购绩效",
            "修形利用率影响",
            "损耗率影响",
            "修形人工成本影响",
            "综合影响",
            f"{month_label}月产量",
            f"{quarter_label}月均产量",
        ]
        s1 = s1[[c for c in ordered_cols if c in s1.columns]]
        total = {c: (s1[c].sum() if c != "工厂" else "合计") for c in s1.columns}
        s1 = pd.concat([s1, pd.DataFrame([total])], ignore_index=True)
        base = s1.loc[s1["工厂"] == "合计", "综合影响"].iloc[0] if "合计" in s1["工厂"].values else 1.0
        base = base if base not in (0, None) else 1.0
        impact = {"工厂": "影响"}
        impact["原料采购单价影响"] = None
        impact["行情影响"] = None
        for c in ["扣除行情后采购绩效", "修形利用率影响", "损耗率影响", "修形人工成本影响", "综合影响"]:
            v = s1.loc[s1["工厂"] == "合计", c].iloc[0] if "合计" in s1["工厂"].values else 0.0
            impact[c] = v / base
        for c in [f"{month_label}月产量", f"{quarter_label}月均产量"]:
            impact[c] = None
        s1 = pd.concat([s1, pd.DataFrame([impact])], ignore_index=True)

    plants = sorted(set(list(m_fs.keys()) + list(q_fs.keys())))
    s2_rows = []
    for p in plants:
        mf, mx = m_fs[p]["冻品"], m_fs[p]["鲜品"]
        qf, qx = q_fs[p]["冻品"], q_fs[p]["鲜品"]
        mt, qt = mf + mx, qf + qx
        s2_rows += [
            {"工厂": p, "月份": _month_text(month_label), "冻品": mf / mt if mt else None, "鲜品": mx / mt if mt else None, "合计": 1 if mt else None},
            {"工厂": "", "月份": quarter_label, "冻品": qf / qt if qt else None, "鲜品": qx / qt if qt else None, "合计": 1 if qt else None},
            {"工厂": "", "月份": "差异", "冻品": _diff_ratio(mf / mt if mt else None, qf / qt if qt else None), "鲜品": _diff_ratio(mx / mt if mt else None, qx / qt if qt else None), "合计": _diff_ratio(1 if mt else None, 1 if qt else None)},
        ]
    if plants:
        mf = sum(m_fs[p]["冻品"] for p in plants)
        mx = sum(m_fs[p]["鲜品"] for p in plants)
        qf = sum(q_fs[p]["冻品"] for p in plants)
        qx = sum(q_fs[p]["鲜品"] for p in plants)
        mt, qt = mf + mx, qf + qx
        month_frozen_ratio = mf / mt if mt else None
        month_fresh_ratio = mx / mt if mt else None
        q_frozen_ratio = qf / qt if qt else None
        q_fresh_ratio = qx / qt if qt else None
        q_total_ratio = 1 if qt else None
        s2_rows += [
            {"工厂": "合计", "月份": _month_text(month_label), "冻品": month_frozen_ratio, "鲜品": month_fresh_ratio, "合计": 1 if mt else None},
            {"工厂": "", "月份": quarter_label, "冻品": q_frozen_ratio, "鲜品": q_fresh_ratio, "合计": q_total_ratio},
            {"工厂": "", "月份": "差异", "冻品": _diff_ratio(month_frozen_ratio, q_frozen_ratio), "鲜品": _diff_ratio(month_fresh_ratio, q_fresh_ratio), "合计": _diff_ratio(1 if mt else None, q_total_ratio)},
        ]
    s2 = pd.DataFrame(s2_rows)

    spec_headers = _spec_headers_for_export(kind, material_spec_profile)
    extra_specs = [] if kind == "腿肉" else sorted(sp for sp in spec_set if sp not in spec_headers)
    specs = list(spec_headers) + extra_specs
    spec_plant_slots = _plant_slots_for_kind(kind)
    spec_data_plants = sorted(p for p in set(list(m_spec.keys()) + list(q_spec.keys())) if p != "合计")
    spec_plants = (spec_plant_slots + [p for p in spec_data_plants if p not in spec_plant_slots]) if spec_data_plants else []
    s3_rows = []
    for p in spec_plants + (["合计"] if spec_plants else []):
        mm = defaultdict(float)
        qq = defaultdict(float)
        if p == "合计":
            for pp in spec_plants:
                for k, v in m_spec[pp].items():
                    mm[k] += v
                if kind != "腿肉" or pp not in LEG_BASELINE_EXCLUDED_PLANTS:
                    for k, v in q_spec[pp].items():
                        qq[k] += v
        else:
            mm.update(m_spec[p])
            qq.update(q_spec[p])
        if kind == "腿肉":
            mt = _leg_amount_denominator(mm)
            # The plant comparison sheet does not display 80g.  Use the same
            # denominator as the standalone leg-ratio helper; otherwise the
            # baseline row is diluted by 80g and renders as 83%/89% even after
            # the source workbook is refreshed.
            qt = 0.0 if p in LEG_BASELINE_EXCLUDED_PLANTS else _leg_amount_denominator(qq)
        else:
            mt, qt = sum(mm.values()), sum(qq.values())
        month_period = _comparison_period_text(_month_text(month_label))
        baseline_period = _comparison_period_text(quarter_label, baseline=True)
        r1 = {"工厂": p, "月份": month_period}
        r2 = {"工厂": "", "月份": baseline_period}
        r3 = {"工厂": "", "月份": "差异"}
        for sp in specs:
            mv = mm[sp] / mt if mt else None
            qv = 0.0 if kind == "腿肉" and p in LEG_BASELINE_EXCLUDED_PLANTS else (qq[sp] / qt if qt else None)
            r1[sp], r2[sp], r3[sp] = mv, qv, _diff_ratio(mv, qv)
        r1["合计"] = sum(r1[sp] or 0.0 for sp in specs) if mt else None
        r2["合计"] = 0.0 if kind == "腿肉" and p in LEG_BASELINE_EXCLUDED_PLANTS else (sum(r2[sp] or 0.0 for sp in specs) if qt else None)
        r3["合计"] = _diff_ratio(r1["合计"], r2["合计"])
        s3_rows += [r1, r2, r3]
    s3 = pd.DataFrame(s3_rows)

    return s1, s2, s3


def build_audit_detail(records, month_label, quarter_label, kind):
    month_qty_col = f"{month_label}月产量"
    q_qty_col = f"{quarter_label}月均产量"

    cols = [
        "工厂",
        "修行后原料",
        "产品族",
        "使用半成品规格",
        "耗用单价",
        "是否纳入综合影响",
        "是否纳入产量合计",
        "未纳入原因",
        "影响口径",
        "月行类型",
        "Q行类型",
        "差异行类型",
        "原料采购单价影响",
        "行情影响",
        "扣除行情后采购绩效",
        "修形利用率影响",
        "损耗率影响",
        "修形人工成本影响",
        "综合影响",
        month_qty_col,
        q_qty_col,
    ]

    rows = []
    for rec in records:
        plant = rec["plant"]
        month_rows = rec["month_tsc_rows"]
        q_rows = rec["q_tsc_rows"]
        rec_q_label = rec.get("q_label") or quarter_label
        q_parts = rec.get("q_part_rows") or []

        m_grp = defaultdict(lambda: defaultdict(list))
        q_grp = defaultdict(lambda: defaultdict(list))
        for r in month_rows:
            m_grp[r["修行后原料"]][r["行类型"]].append(r)
        for r in q_rows:
            q_grp[r["修行后原料"]][r["行类型"]].append(r)
        market_map = rec.get("market_impact_map") or {}
        fallback_actual_map = rec.get("fallback_actual_map") or {}
        calculation_kind_map = rec.get("calculation_kind_map") or {}
        product_family_map = rec.get("product_family_map") or {}
        allowed_mats = rec.get("allowed_mats")

        mats = sorted(set(m_grp.keys()) | set(q_grp.keys()))
        for mat in mats:
            md = m_grp.get(mat, {})
            qd = q_grp.get(mat, {})
            if not _is_supported_material(mat, md) and not _is_supported_material(mat, qd):
                continue
            if allowed_mats is not None and mat not in allowed_mats:
                continue

            impact = resolve_material_impact(
                kind,
                md,
                qd,
                rec_q_label,
                market_map=market_map,
                fallback_actual_map=fallback_actual_map,
                calculation_kind_map=calculation_kind_map,
                authoritative_month_impact=_authoritative_impact_for_record(rec, mat),
            )

            mrow, qrow, diff = select_material_rows(md, qd, rec_q_label)
            base_row = mrow or qrow or impact or {}

            m_qty = _resolve_effective_month_qty(mrow, impact)
            q_qty = _resolve_effective_q_qty(qrow, impact, kind)
            impact_scope = str((impact or {}).get("影响口径", "")).strip()
            included = impact is not None and impact_scope == "总成本" and m_qty > 0
            missing_reason = ""
            if kind == "特殊":
                if not _has_complete_total_metrics(impact) or not _impact_row_reconciles(impact):
                    # resolve_material_impact has already attempted the same
                    # actual-row reconstruction used by ordinary categories.
                    # Only leave the row out when that reconstruction itself
                    # failed; a missing special market lookup is not a reason
                    # to discard otherwise valid cost impacts.
                    missing_reason = "月度/Q2-Q4实际行不足，无法重建成本影响"
                elif m_qty <= 0:
                    missing_reason = "当期产量为空或为零"
                included = included and not missing_reason

            price_impact = to_num((impact or {}).get("修形前原料综合耗用单价"))
            market_impact = _calc_market_gap(kind, price_impact, market_map, mat, m_qty, q_qty, impact)
            net_purchase_impact = None if price_impact is None else price_impact - market_impact
            total_impact = None
            if net_purchase_impact is not None:
                total_impact = (
                    net_purchase_impact
                    + (to_num((impact or {}).get("修形利用率")) or 0.0)
                    + (to_num((impact or {}).get("损耗率")) or 0.0)
                    + (to_num((impact or {}).get("半成品修形人工成本")) or 0.0)
                )

            product_family = product_family_map.get(mat) or base_row.get("产品族", "")
            if not product_family or str(product_family).strip().upper().startswith("#") or str(product_family).strip().upper() in {"N/A", "NA"}:
                candidates = [
                    (impact or {}).get("产品族"),
                    (impact or {}).get("使用半成品规格"),
                    base_row.get("使用半成品规格", ""),
                    mat,
                ]
                product_family = next(
                    (candidate for candidate in candidates
                     if candidate and not str(candidate).strip().upper().startswith("#")
                     and str(candidate).strip().upper() not in {"N/A", "NA"}),
                    mat,
                )
            row = {
                "工厂": plant,
                "修行后原料": mat,
                "产品族": product_family,
                "使用半成品规格": (
                    (impact or {}).get("使用半成品规格")
                    if (impact or {}).get("校准来源")
                    else base_row.get("使用半成品规格", "")
                ),
                "耗用单价": to_num((mrow or {}).get("修形前原料综合耗用单价")),
                "是否纳入综合影响": "是" if included else "否",
                "是否纳入产量合计": "否" if mat in rec.get("production_excluded_mats", set()) else "是",
                "未纳入原因": missing_reason,
                "影响口径": impact_scope,
                "月行类型": (mrow or {}).get("行类型", ""),
                "Q行类型": (qrow or {}).get("行类型", ""),
                "差异行类型": (diff or {}).get("行类型", ""),
                "原料采购单价影响": price_impact,
                "行情影响": market_impact,
                "扣除行情后采购绩效": net_purchase_impact,
                "修形利用率影响": to_num((impact or {}).get("修形利用率")),
                "损耗率影响": to_num((impact or {}).get("损耗率")),
                "修形人工成本影响": to_num((impact or {}).get("半成品修形人工成本")),
                "综合影响": total_impact,
                month_qty_col: m_qty,
                q_qty_col: q_qty,
            }
            rows.append(row)

    if not rows:
        return pd.DataFrame(columns=cols)

    out = pd.DataFrame(rows)
    out = out.reindex(columns=cols)
    if kind == "特殊":
        out = _normalize_special_product_families(out)
    out = out.sort_values(by=["工厂", "是否纳入综合影响", "修行后原料"], ascending=[True, False, True], kind="stable")
    return out


def _is_complete_special_record(rec, quarter_label):
    rec_q_label = rec.get("q_label") or quarter_label
    market_map = rec.get("market_impact_map") or {}
    month_part_mats = {
        norm_code(part.get("修行后原料"))
        for part in rec.get("month_part_rows") or []
        if norm_code(part.get("修行后原料"))
    }
    grouped = defaultdict(lambda: defaultdict(list))
    for row in rec.get("month_tsc_rows") or []:
        mat = norm_code(row.get("修行后原料"))
        if mat:
            grouped[mat][row.get("行类型", "")].append(row)

    if not grouped or not month_part_mats or not market_map:
        return False

    required_metrics = (
        "修形前原料综合耗用单价",
        "修形利用率",
        "损耗率",
        "半成品修形人工成本",
        "半成品总成本",
    )
    has_positive_month_qty = False
    for mat, rows_by_type in grouped.items():
        current_actual, _ = select_actual_rows(rows_by_type, {}, rec_q_label)
        month_row, _, _ = select_material_rows(rows_by_type, {}, rec_q_label)
        month_qty = to_num((current_actual or month_row or {}).get("半成品入库量")) or 0.0
        if month_qty <= 0:
            continue

        has_positive_month_qty = True
        if mat not in month_part_mats:
            return False

        total_impact = match_impact_row(rows_by_type, prefer_scope="总成本")
        if total_impact is None or any(to_num(total_impact.get(key)) is None for key in required_metrics):
            return False

        market_payload = market_map.get(mat)
        if market_payload is None or (
            to_num(market_payload.get("market_total_impact")) is None
            and to_num(market_payload.get("market_unit_impact")) is None
        ):
            return False

    return has_positive_month_qty


def _normalize_special_product_families(df):
    out = df.copy()
    if "产品族" in out.columns:
        out["产品族"] = out["产品族"].map(
            lambda value: value.replace("无抗", "可溯源") if isinstance(value, str) else value
        )
    return out


def build_special_product_family_summary(audit_df: pd.DataFrame, month_label: str, quarter_label: str):
    month_qty_col = f"{month_label}月产量"
    q_qty_col = f"{quarter_label}月均产量"
    market_source_col = "行情差异" if "行情差异" in audit_df.columns else "行情影响"
    value_cols = [
        "原料采购单价影响",
        market_source_col,
        "扣除行情后采购绩效",
        "修形利用率影响",
        "损耗率影响",
        "修形人工成本影响",
        "综合影响",
        month_qty_col,
        q_qty_col,
    ]
    output_cols = ["产品族", *value_cols]

    detail = audit_df.copy()
    if not detail.empty:
        detail = detail[detail["是否纳入综合影响"].astype(str).str.strip() == "是"].copy()
    if not detail.empty:
        detail["产品族"] = detail.apply(
            lambda row: str(row.get("产品族") or "").strip() or str(row.get("修行后原料") or "").strip(),
            axis=1,
        )
        for col in value_cols:
            if col not in detail.columns:
                detail[col] = 0.0
            else:
                detail[col] = pd.to_numeric(detail[col], errors="coerce").fillna(0.0)
        detail = _normalize_special_product_families(detail)
        summary = detail.groupby("产品族", as_index=False, sort=False, dropna=False)[value_cols].sum()
    else:
        summary = pd.DataFrame(columns=output_cols)

    if market_source_col != "行情差异":
        summary = summary.rename(columns={market_source_col: "行情差异"})
        value_cols = ["行情差异" if col == market_source_col else col for col in value_cols]
    summary = summary.reindex(columns=["产品族", *value_cols])

    total = {"产品族": "合计"}
    for col in value_cols:
        total[col] = float(pd.to_numeric(summary[col], errors="coerce").fillna(0.0).sum()) if col in summary else 0.0
    summary = pd.concat([summary, pd.DataFrame([total])], ignore_index=True)

    denominator = total.get("综合影响") or 0.0
    impact = {"产品族": "影响"}
    impact["原料采购单价影响"] = None
    impact["行情差异"] = None
    for col in ("扣除行情后采购绩效", "修形利用率影响", "损耗率影响", "修形人工成本影响", "综合影响"):
        impact[col] = (total.get(col, 0.0) / denominator) if denominator else 0.0
    impact[month_qty_col] = None
    impact[q_qty_col] = None
    impact_row_idx = len(summary)
    for col in ["产品族", *value_cols]:
        summary.loc[impact_row_idx, col] = impact.get(col)
    summary = summary.reindex(columns=["产品族", *value_cols])
    if not audit_df.empty:
        excluded = audit_df[audit_df["是否纳入综合影响"].astype(str).str.strip() != "是"].copy()
        if not excluded.empty:
            summary['数据状态'] = '完整物料'
            missing = []
            for _, row in excluded.iterrows():
                family = str(row.get('产品族') or row.get('修行后原料') or '').replace('无抗', '可溯源')
                missing.append({'产品族': family, **{c: None for c in value_cols},
                                '数据状态': '已忽略：' + str(row.get('未纳入原因') or '数据不完整，详见特殊核对')})
            summary = pd.concat([summary, pd.DataFrame(missing)], ignore_index=True)
            summary.loc[summary['产品族'].eq('合计'), '数据状态'] = '已忽略不完整物料，按有效物料累计'
            summary.loc[summary['产品族'].eq('影响'), '数据状态'] = '按有效物料合计计算'
    return summary


def _as_workbook_source(source):
    if hasattr(source, "seek"):
        source.seek(0)
    return source


def _source_cache_key(source):
    if isinstance(source, (str, Path)):
        path = Path(source)
        try:
            stat = path.stat()
            return ("path", str(path.resolve()), stat.st_mtime_ns, stat.st_size)
        except OSError:
            return ("path", str(path))

    name = getattr(source, "name", None)
    size = None
    if hasattr(source, "size"):
        size = getattr(source, "size")
    elif hasattr(source, "getbuffer"):
        try:
            size = len(source.getbuffer())
        except Exception:
            size = None
    return ("object", id(source), str(name or ""), size)


def _clear_source_caches():
    _WORKBOOK_CACHE.clear()
    _EXTRACT_CACHE.clear()


def _load_workbook_cached(source, data_only: bool = True):
    key = (_source_cache_key(source), bool(data_only))
    wb = _WORKBOOK_CACHE.get(key)
    if wb is not None:
        return wb
    wb = load_workbook(_as_workbook_source(source), data_only=data_only, read_only=False)
    if hasattr(wb, "_external_links"):
        wb._external_links = []
    _WORKBOOK_CACHE[key] = wb
    return wb

def _cached_extract(cache_name: str, source, kind: str, builder):
    key = (cache_name, _source_cache_key(source), kind)
    if key not in _EXTRACT_CACHE:
        _EXTRACT_CACHE[key] = builder()
    value = _EXTRACT_CACHE[key]
    if isinstance(value, dict):
        return {k: (v.copy() if isinstance(v, dict) else v) for k, v in value.items()}
    if isinstance(value, list):
        return [item.copy() if isinstance(item, dict) else item for item in value]
    return deepcopy(value)


def _norm_text(value):
    return "" if value is None else str(value).strip()


def _parse_formula_ref(value):
    text = _norm_text(value)
    if not text.startswith("="):
        return None
    m = re.match(r"^=(?:'(?P<sheet1>[^']+)'|(?P<sheet2>[^!]+))!\$?(?P<col>[A-Z]+)\$?(?P<row>\d+)$", text)
    if not m:
        return None
    sheet_name = m.group("sheet1") or m.group("sheet2") or ""
    col = m.group("col") or ""
    row = m.group("row") or ""
    if not sheet_name or not col or not row:
        return None
    return {"sheet_name": sheet_name, "col": col, "row": int(row)}


def _formula_ref_value(wb, value):
    ref = _parse_formula_ref(value)
    if not ref:
        return value
    sheet_name = ref.get("sheet_name")
    if sheet_name not in wb.sheetnames:
        return value
    return wb[sheet_name][f"{ref['col']}{ref['row']}"].value


def _resolve_tsc_source_info(wb, ws, current_row: int | None, prod_col: int | None, mat_col: int | None, spec_col: int | None):
    if not current_row:
        return {}

    prod_value = _formula_ref_value(wb, ws.cell(current_row, prod_col).value) if prod_col else None
    spec_value = _formula_ref_value(wb, ws.cell(current_row, spec_col).value) if spec_col else None

    mat_value = None
    if mat_col:
        for candidate_row in (current_row + 2, current_row + 1, current_row):
            if candidate_row > ws.max_row:
                continue
            candidate = _formula_ref_value(wb, ws.cell(candidate_row, mat_col).value)
            if _looks_like_semifinished_code(candidate):
                mat_value = candidate
                break

    return {
        "产品族": _norm_text(prod_value),
        "修行后原料": norm_code(mat_value),
        "使用半成品规格": _norm_text(spec_value),
    }

def _find_header_row_ws(ws, needle: str, max_rows: int = 6):
    for r in range(1, min(ws.max_row, max_rows) + 1):
        for c in range(1, ws.max_column + 1):
            if _norm_text(ws.cell(r, c).value) == needle:
                return r
    return None


def _find_col_ws(ws, row: int | None, needle: str):
    if not row or row < 1:
        return None
    for c in range(1, ws.max_column + 1):
        if _norm_text(ws.cell(row, c).value) == needle:
            return c
    return None


def _first_col_ws(ws, rows, needles):
    for row in rows:
        for needle in needles:
            col = _find_col_ws(ws, row, needle)
            if col:
                return col
    return None


def _find_anchor_row(ws, current_row: int, mat_col: int | None, header_row: int):
    if not mat_col:
        return current_row
    for r in range(current_row, header_row, -1):
        if _looks_like_semifinished_code(ws.cell(r, mat_col).value):
            return r
    return current_row


def _iter_total_rows(ws, header_row: int):
    for r in range(header_row + 1, ws.max_row + 1):
        labels = {_norm_text(ws.cell(r, c).value) for c in range(1, min(ws.max_column, 8) + 1)}
        if "总成本" in labels:
            yield r


def _detect_content_col_ws(ws, row_start: int, row_end: int, max_cols: int, tokens):
    best_col = None
    best_score = 0
    for c in range(1, min(ws.max_column, max_cols) + 1):
        score = 0
        for r in range(max(1, row_start), min(ws.max_row, row_end) + 1):
            text = _norm_text(ws.cell(r, c).value)
            if any(token in text for token in tokens):
                score += 1
        if score > best_score:
            best_col = c
            best_score = score
    return best_col if best_score > 0 else None


def _find_type_scope_cols_ws(ws, header_row: int):
    search_rows = [header_row, header_row - 1, header_row - 2]
    type_col = _first_col_ws(ws, search_rows, ["行类型"])
    if not type_col:
        type_col = _detect_content_col_ws(
            ws,
            header_row + 1,
            header_row + 12,
            10,
            ["实际单价", "实际价格", "规格占比", "差异", "对半成品成本的影响"],
        )
    scope_col = _first_col_ws(ws, search_rows, ["影响口径"])
    if not scope_col:
        scope_col = _detect_content_col_ws(ws, header_row + 1, header_row + 12, 10, ["单位成本", "总成本"])
    if not scope_col and type_col and type_col + 1 <= ws.max_column:
        scope_col = type_col + 1
    return type_col, scope_col


def _find_metric_col_ws(ws, header_row: int, needles):
    return _first_col_ws(ws, [header_row, header_row + 1, header_row - 1], needles)


def _find_actual_rows_before_total(ws, header_row: int, total_row: int, type_col: int | None):
    if not type_col:
        return None, None
    actual_rows = []
    for r in range(max(header_row + 1, total_row - 8), total_row):
        row_type = _norm_text(ws.cell(r, type_col).value)
        if _is_actual_price_row_type(row_type):
            actual_rows.append(r)
    current_row = next((r for r in actual_rows if _is_current_actual_price_row_type(_norm_text(ws.cell(r, type_col).value))), None)
    if current_row is None:
        current_row = actual_rows[0] if actual_rows else None
    previous_candidates = [r for r in actual_rows if r != current_row]
    ranked_previous = [
        (_baseline_actual_rank(_norm_text(ws.cell(r, type_col).value)), idx, r)
        for idx, r in enumerate(previous_candidates)
    ]
    ranked_previous = [item for item in ranked_previous if item[0] is not None]
    previous_row = sorted(ranked_previous, key=lambda item: (item[0], item[1]))[0][2] if ranked_previous else None
    if previous_row is None:
        previous_row = previous_candidates[0] if previous_candidates else None
    return current_row, previous_row


def _calc_raw_cost(kind: str, pre_price, util_rate, loss_rate):
    pre_value = to_num(pre_price)
    util_value = to_num(util_rate)
    loss_value = to_num(loss_rate)
    if pre_value is None or util_value in (None, 0) or loss_value is None:
        return None
    factor = 0.95 if kind == "腿肉" else 0.7
    return (pre_value - (1 - util_value - loss_value) * pre_value * factor) / util_value


def _is_reasonable_previous_metrics(util_rate, loss_rate, raw_cost, labor_cost):
    util_value = to_num(util_rate)
    loss_value = to_num(loss_rate)
    raw_value = to_num(raw_cost)
    labor_value = to_num(labor_cost)
    return (
        util_value is not None
        and 0 < util_value <= 1.5
        and loss_value is not None
        and -0.5 <= loss_value <= 0.5
        and raw_value is not None
        and raw_value > 0
        and labor_value is not None
    )


def _find_hidden_prev_pre_ws(ws, prev_row: int | None, total_col: int | None, current_pre):
    if not prev_row or not total_col:
        return None
    current_pre_num = to_num(current_pre)
    candidates = []
    for c in range(total_col + 1, ws.max_column + 1):
        value = to_num(ws.cell(prev_row, c).value)
        if value is None:
            continue
        if current_pre_num is not None and not (0 < value <= current_pre_num * 2.5):
            continue
        diff = abs(value - current_pre_num) if current_pre_num is not None else 0.0
        candidates.append((diff, c, value))
    return min(candidates)[2] if candidates else None


def _extract_market_context_map(source, kind: str):
    return _cached_extract("market_context", source, kind, lambda: _extract_market_context_map_uncached(source, kind))


def _extract_market_context_map_uncached(source, kind: str):
    wb = _load_workbook_cached(source, data_only=True)
    wb_formula = _load_workbook_cached(source, data_only=False)
    sheet_name = _pick_market_sheet_name(wb.sheetnames, kind)
    if not sheet_name:
        return {}
    ws = wb[sheet_name]
    ws_formula = wb_formula[sheet_name]
    header_row = _find_header_row_ws(ws, "修形前原料综合耗用单价")
    if not header_row:
        return {}

    search_rows = [header_row, header_row - 1, header_row - 2]
    prod_col = _first_col_ws(ws, search_rows, ["产品族"])
    mat_col = _first_col_ws(ws, search_rows, ["修行后原料", "修形后原料"])
    spec_col = _first_col_ws(ws, search_rows, ["使用半成品规格"])
    type_col, _ = _find_type_scope_cols_ws(ws, header_row)
    pre_col = _find_metric_col_ws(ws, header_row, ["修形前原料综合耗用单价"])
    util_col = _find_metric_col_ws(ws, header_row, ["修形利用率"])
    loss_col = _find_metric_col_ws(ws, header_row, ["损耗率"])
    raw_col = _find_metric_col_ws(ws, header_row, ["半成品原料成本"])
    labor_col = _find_metric_col_ws(ws, header_row, ["半成品修形人工成本", "人工", "半成品人工成本"])
    qty_col = _first_col_ws(ws, search_rows + [header_row + 1], ["半成品入库量"])
    total_col = _find_metric_col_ws(ws, header_row, ["半成品总成本"])

    out = {}
    for row_idx in _iter_total_rows(ws, header_row):
        current_row, previous_row = _find_actual_rows_before_total(ws, header_row, row_idx, type_col)
        anchor_row = _find_anchor_row(ws_formula, row_idx, mat_col, header_row)
        source_info = _resolve_tsc_source_info(wb_formula, ws_formula, current_row, prod_col, mat_col, spec_col)
        resolved_mat = norm_code(source_info.get("修行后原料"))
        current_mat = norm_code(ws.cell(current_row, mat_col).value) if current_row and mat_col else ""
        anchor_mat = norm_code(ws_formula.cell(anchor_row, mat_col).value) if mat_col else ""
        if str(kind).strip() == "其他-全翅" and current_mat:
            mat = current_mat
        else:
            mat = resolved_mat or current_mat or anchor_mat
        # 全翅分割已从当前模型停用，不能进入行情、影响或产品族计算。
        if mat == "全翅分割":
            continue
        if not _looks_like_semifinished_code(mat):
            continue

        product_family = source_info.get("产品族") or (_norm_text(ws_formula.cell(anchor_row, prod_col).value) if prod_col else "")
        spec_name = source_info.get("使用半成品规格") or (_norm_text(ws_formula.cell(anchor_row, spec_col).value) if spec_col else "")
        current_pre = to_num(ws.cell(current_row, pre_col).value) if current_row and pre_col else None
        current_util = to_num(ws.cell(current_row, util_col).value) if current_row and util_col else None
        current_loss = to_num(ws.cell(current_row, loss_col).value) if current_row and loss_col else None
        current_raw = to_num(ws.cell(current_row, raw_col).value) if current_row and raw_col else None
        current_lab = to_num(ws.cell(current_row, labor_col).value) if current_row and labor_col else None
        current_qty = to_num(ws.cell(current_row, qty_col).value) if current_row and qty_col else None
        if current_qty is None and anchor_row and qty_col:
            current_qty = to_num(ws.cell(anchor_row, qty_col).value)
        previous_pre = to_num(ws.cell(previous_row, pre_col).value) if previous_row and pre_col else None
        if previous_pre is None:
            previous_pre = _find_hidden_prev_pre_ws(ws, previous_row, total_col, current_pre)
        previous_util = to_num(ws.cell(previous_row, util_col).value) if previous_row and util_col else None
        previous_loss = to_num(ws.cell(previous_row, loss_col).value) if previous_row and loss_col else None
        previous_raw = to_num(ws.cell(previous_row, raw_col).value) if previous_row and raw_col else None
        previous_lab = to_num(ws.cell(previous_row, labor_col).value) if previous_row and labor_col else None
        market_unit = None
        baseline_raw = _calc_raw_cost(kind, previous_pre, current_util, current_loss)
        if baseline_raw is not None and current_raw is not None:
            market_unit = current_raw - baseline_raw
        market_impact = to_num(ws.cell(row_idx, total_col).value) if total_col else None
        if market_impact is None and market_unit is not None and current_qty not in (None, 0):
            market_impact = market_unit * current_qty
        if market_impact is None and previous_raw is None and previous_pre is not None:
            previous_raw = _calc_raw_cost(kind, previous_pre, previous_util, previous_loss)
        if market_impact is None:
            impact_row = _fill_missing_total_metrics(
                {
                    "修形前原料综合耗用单价": None,
                    "修形利用率": None,
                    "损耗率": None,
                    "半成品修形人工成本": None,
                    "半成品总成本": None,
                },
                kind,
                {
                    "pre": current_pre,
                    "util": current_util,
                    "loss": current_loss,
                    "raw": current_raw,
                    "lab": current_lab,
                    "qty": current_qty,
                },
                {
                    "util": previous_util,
                    "loss": previous_loss,
                    "raw": previous_raw,
                    "lab": previous_lab,
                },
                previous_pre,
            )
            market_impact = to_num(impact_row.get("半成品总成本"))
        out[mat] = {
            "sheet_name": sheet_name,
            "产品族": product_family,
            "使用半成品规格": spec_name,
            "previous_pre": previous_pre,
            "market_unit_impact": market_unit,
            "行情影响": market_impact or 0.0,
        }
    return out

def _fill_missing_total_metrics(row: dict, kind: str, current_vals: dict, previous_vals: dict, previous_pre):
    cur_pre = to_num(current_vals.get("pre"))
    cur_util = to_num(current_vals.get("util"))
    cur_loss = to_num(current_vals.get("loss"))
    cur_raw = to_num(current_vals.get("raw"))
    cur_lab = to_num(current_vals.get("lab"))
    cur_qty = to_num(current_vals.get("qty"))
    prev_pre = to_num(previous_pre)
    prev_util = to_num(previous_vals.get("util"))
    prev_loss = to_num(previous_vals.get("loss"))
    prev_raw = to_num(previous_vals.get("raw"))
    prev_lab = to_num(previous_vals.get("lab"))

    if (
        cur_pre is None
        or cur_util in (None, 0)
        or cur_loss is None
        or cur_raw is None
        or cur_lab is None
        or cur_qty in (None, 0)
        or prev_pre is None
        or not _is_reasonable_previous_metrics(prev_util, prev_loss, prev_raw, prev_lab)
    ):
        return row

    prev_raw_with_cur = _calc_raw_cost(kind, prev_pre, cur_util, cur_loss)
    cur_raw_with_prev_loss = _calc_raw_cost(kind, cur_pre, cur_util, prev_loss)
    if prev_raw_with_cur is None or cur_raw_with_prev_loss is None:
        return row

    price_total = (cur_raw - prev_raw_with_cur) * cur_qty
    loss_total = (cur_raw - cur_raw_with_prev_loss) * cur_qty
    util_total = ((cur_raw - prev_raw) - (price_total / cur_qty) - (loss_total / cur_qty)) * cur_qty
    labor_total = (cur_lab - prev_lab) * cur_qty
    raw_total = price_total + util_total + loss_total
    total_total = raw_total + labor_total

    if row.get("修形前原料综合耗用单价") is None:
        row["修形前原料综合耗用单价"] = price_total
    if row.get("修形利用率") is None:
        row["修形利用率"] = util_total
    if row.get("损耗率") is None:
        row["损耗率"] = loss_total
    if row.get("半成品修形人工成本") is None:
        row["半成品修形人工成本"] = labor_total
    if row.get("半成品总成本") is None:
        row["半成品总成本"] = total_total
    return row


def _fallback_total_impact_from_actual_rows(kind: str, current_row: dict | None, previous_row: dict | None, qty=None):
    """Build total impact from current/previous actual rows when the uploaded month TSC
    only has actual price rows and lacks explicit 差异/对半成品成本的影响 rows.

    This keeps rows such as DL-其他 in the screen consistent with the exported workbook,
    instead of showing only volume with all impact values as 0.
    """
    current_vals = _actual_metric_values(current_row, kind)
    previous_vals = _actual_metric_values(previous_row, kind)
    qty_value = to_num(qty)
    if qty_value in (None, 0):
        qty_value = to_num(current_vals.get("qty"))
    base_row = current_row or previous_row or {}
    impact = _build_blank_total_impact_row(base_row, qty=qty_value)
    previous_pre = to_num((previous_row or {}).get("修形前原料综合耗用单价"))
    impact = _fill_missing_total_metrics(impact, kind, current_vals, previous_vals, previous_pre)
    return impact if _has_total_metrics(impact) else None


def _extract_total_impact_rows(source, kind: str):
    return _cached_extract("total_impact_rows", source, kind, lambda: _extract_total_impact_rows_uncached(source, kind))


def _extract_total_impact_rows_uncached(source, kind: str):
    wb = _load_workbook_cached(source, data_only=True)
    wb_formula = _load_workbook_cached(source, data_only=False)
    sheet_name = f"{kind}TSC"
    if sheet_name not in wb.sheetnames:
        return []
    ws = wb[sheet_name]
    ws_formula = wb_formula[sheet_name]
    header_row = _find_header_row_ws(ws, "修形前原料综合耗用单价")
    if not header_row:
        return []

    search_rows = [header_row, header_row - 1, header_row - 2]
    prod_col = _first_col_ws(ws, search_rows, ["产品族"])
    mat_col = _first_col_ws(ws, search_rows, ["修行后原料", "修形后原料"])
    spec_col = _first_col_ws(ws, search_rows, ["使用半成品规格"])
    qty_col = _first_col_ws(ws, search_rows, ["半成品入库量"])
    type_col, _ = _find_type_scope_cols_ws(ws, header_row)
    raw_col = _find_metric_col_ws(ws, header_row, ["半成品原料成本"])
    metric_cols = {
        "修形前原料综合耗用单价": _find_metric_col_ws(ws, header_row, ["修形前原料综合耗用单价"]),
        "修形利用率": _find_metric_col_ws(ws, header_row, ["修形利用率"]),
        "损耗率": _find_metric_col_ws(ws, header_row, ["损耗率"]),
        "半成品修形人工成本": _find_metric_col_ws(ws, header_row, ["半成品修形人工成本", "人工", "半成品人工成本"]),
        "半成品总成本": _find_metric_col_ws(ws, header_row, ["半成品总成本"]),
    }
    market_ctx = _extract_market_context_map(source, kind)

    out = []
    for row_idx in _iter_total_rows(ws, header_row):
        current_row, previous_row = _find_actual_rows_before_total(ws, header_row, row_idx, type_col)
        anchor_row = _find_anchor_row(ws_formula, row_idx, mat_col, header_row)
        source_info = _resolve_tsc_source_info(wb_formula, ws_formula, current_row, prod_col, mat_col, spec_col)
        resolved_mat = norm_code(source_info.get("修行后原料"))
        current_mat = norm_code(ws.cell(current_row, mat_col).value) if current_row and mat_col else ""
        anchor_mat = norm_code(ws_formula.cell(anchor_row, mat_col).value) if mat_col else ""
        if str(kind).strip() == "其他-全翅" and current_mat:
            mat = current_mat
        else:
            mat = resolved_mat or current_mat or anchor_mat
        if mat == "全翅分割":
            continue
        if not _looks_like_semifinished_code(mat):
            continue

        product_family = source_info.get("产品族") or (_norm_text(ws_formula.cell(anchor_row, prod_col).value) if prod_col else "")
        spec_name = source_info.get("使用半成品规格") or (_norm_text(ws_formula.cell(anchor_row, spec_col).value) if spec_col else "")
        qty_value = to_num(ws.cell(current_row, qty_col).value) if current_row and qty_col else None
        if qty_value is None and anchor_row and qty_col:
            qty_value = to_num(ws.cell(anchor_row, qty_col).value)

        row = {
            "产品族": product_family,
            "修行后原料": mat,
            "使用半成品规格": spec_name,
            "行类型": "对半成品成本的影响",
            "影响口径": "总成本",
            "综合单价": None,
            "半成品入库量": qty_value,
            "raw_share": {},
            "组级记录": False,
        }
        for key, col in metric_cols.items():
            row[key] = to_num(ws.cell(row_idx, col).value) if col else None
        # 源表明确标记新增时，空白影响代表没有可比基期，不能用旧对照或Q值补回。
        block_start = current_row or anchor_row
        no_baseline = any(
            "新增无基期" in str(ws.cell(r, c).value or "")
            for r in range(block_start, row_idx + 1)
            for c in range(1, (type_col or 4) + 2)
        )
        if no_baseline:
            row.update({key: 0.0 for key in TOTAL_IMPACT_METRIC_KEYS})
            row.update({"半成品原料成本": 0.0, "行情影响": 0.0, "新增无基期": True})
            out.append(row)
            continue
        if kind != "特殊" and current_row and previous_row:
            row = _fill_missing_total_metrics(
                row,
                kind,
                {
                    "pre": to_num(ws.cell(current_row, metric_cols["修形前原料综合耗用单价"]).value)
                    if metric_cols["修形前原料综合耗用单价"]
                    else None,
                    "util": to_num(ws.cell(current_row, metric_cols["修形利用率"]).value) if metric_cols["修形利用率"] else None,
                    "loss": to_num(ws.cell(current_row, metric_cols["损耗率"]).value) if metric_cols["损耗率"] else None,
                    "raw": to_num(ws.cell(current_row, raw_col).value) if raw_col else None,
                    "lab": to_num(ws.cell(current_row, metric_cols["半成品修形人工成本"]).value)
                    if metric_cols["半成品修形人工成本"]
                    else None,
                    "qty": qty_value,
                },
                {
                    "util": to_num(ws.cell(previous_row, metric_cols["修形利用率"]).value) if metric_cols["修形利用率"] else None,
                    "loss": to_num(ws.cell(previous_row, metric_cols["损耗率"]).value) if metric_cols["损耗率"] else None,
                    "raw": to_num(ws.cell(previous_row, raw_col).value) if raw_col else None,
                    "lab": to_num(ws.cell(previous_row, metric_cols["半成品修形人工成本"]).value)
                    if metric_cols["半成品修形人工成本"]
                    else None,
                },
                (market_ctx.get(mat) or {}).get("previous_pre"),
            )
        out.append(row)
    return out

def _replace_impact_rows(rows, total_rows):
    if not total_rows:
        return rows
    base_rows = [r for r in rows if "对半成品成本的影响" not in str(r.get("行类型", ""))]
    by_mat = {}
    for row in total_rows:
        mat = row.get("修行后原料")
        if mat:
            by_mat[mat] = row
    return base_rows + list(by_mat.values())


def _index_total_impact_rows(rows):
    return {
        norm_code(row.get("修行后原料")): dict(row)
        for row in rows or []
        if norm_code(row.get("修行后原料"))
    }


def _mark_full_wing_group_rows(rows):
    marked = []
    for source_row in rows or []:
        row = dict(source_row)
        if norm_code(row.get("修行后原料")) == "全翅分割":
            row["产品族"] = "全翅分割"
            row["使用半成品规格"] = "全翅分割（组级汇总）"
            row["组级记录"] = True
        marked.append(row)
    return marked


def _valid_full_wing_group_total_rows(rows):
    """Keep complete, non-zero full-wing group totals from the source TSC."""
    valid = []
    for source_row in rows or []:
        row = dict(source_row)
        if norm_code(row.get("修行后原料")) != "全翅分割":
            continue
        if not _is_group_level_row(row) or not _has_complete_total_metrics(row):
            continue
        values = [to_num(row.get(key)) for key in TOTAL_IMPACT_METRIC_KEYS]
        if not any(value is not None and abs(value) > 1e-12 for value in values):
            continue
        valid.append(row)
    return valid


def _calc_raw_cost_with_factor(pre_price, util_rate, loss_rate, factor):
    pre_value = to_num(pre_price)
    util_value = to_num(util_rate)
    loss_value = to_num(loss_rate)
    if pre_value is None or util_value in (None, 0) or loss_value is None:
        return None
    return (pre_value - (1 - util_value - loss_value) * pre_value * factor) / util_value


def _rebuild_full_wing_group_total(month_rows, quarter_rows=None, quarter_label="Q4"):
    """Rebuild the BB2 full-wing split with the workbook's 0.65 by-product factor."""
    m_grouped = defaultdict(lambda: defaultdict(list))
    q_grouped = defaultdict(lambda: defaultdict(list))
    for row in month_rows or []:
        mat = norm_code(row.get("修行后原料"))
        if mat:
            m_grouped[mat][row.get("行类型", "")].append(row)
    for row in quarter_rows or []:
        mat = norm_code(row.get("修行后原料"))
        if mat:
            q_grouped[mat][row.get("行类型", "")].append(row)

    md = m_grouped.get("全翅分割", {})
    qd = q_grouped.get("全翅分割", {})
    current, previous = select_actual_rows(md, qd, quarter_label)
    current_vals = _actual_metric_values(current, "其他")
    previous_vals = _actual_metric_values(previous, "其他")
    qty = to_num(current_vals.get("qty"))
    current_pre = to_num(current_vals.get("pre"))
    current_util = to_num(current_vals.get("util"))
    current_loss = to_num(current_vals.get("loss"))
    current_raw = to_num(current_vals.get("raw"))
    current_labor = to_num(current_vals.get("lab"))
    previous_util = to_num(previous_vals.get("util"))
    previous_loss = to_num(previous_vals.get("loss"))
    previous_raw = to_num(previous_vals.get("raw"))
    previous_labor = to_num(previous_vals.get("lab"))
    required = (
        qty,
        current_pre,
        current_util,
        current_loss,
        current_raw,
        current_labor,
        previous_util,
        previous_loss,
        previous_raw,
        previous_labor,
    )
    if qty in (None, 0) or any(value is None for value in required[1:]):
        return None

    factor = 0.65
    previous_mix_cost = _calc_raw_cost_with_factor(current_pre, previous_util, previous_loss, factor)
    current_util_cost = _calc_raw_cost_with_factor(current_pre, current_util, previous_loss, factor)
    if previous_mix_cost is None or current_util_cost is None:
        return None
    purchase = (previous_mix_cost - previous_raw) * qty
    utilization = (current_util_cost - previous_mix_cost) * qty
    loss = (current_raw - current_util_cost) * qty
    labor = (current_labor - previous_labor) * qty
    total = purchase + utilization + loss + labor
    row = {
        "产品族": "全翅分割",
        "修行后原料": "全翅分割",
        "使用半成品规格": "全翅分割（组级汇总）",
        "行类型": "对半成品成本的影响",
        "影响口径": "总成本",
        "修形前原料综合耗用单价": purchase,
        "修形利用率": utilization,
        "损耗率": loss,
        "半成品原料成本": purchase + utilization + loss,
        "半成品修形人工成本": labor,
        "半成品总成本": total,
        "半成品入库量": qty,
        "行情影响": purchase,
        "raw_share": {},
        "组级记录": True,
        "重建来源": "全翅分割专用公式",
    }
    return row if _impact_row_reconciles(row) else None


def _merge_full_wing_record(record, month_source, quarter_source, month_xls, quarter_xls):
    """全翅正常参与产量汇总、成本、鲜冻和规格计算。"""
    wing_rows = []
    wing_totals = []
    for source, xls, row_key, part_key in (
        (month_source, month_xls, "month_tsc_rows", "month_part_rows"),
        (quarter_source, quarter_xls, "q_tsc_rows", "q_part_rows"),
    ):
        frame = read_tsc_df(xls, "其他-全翅")
        rows, codes = parse_tsc(frame) if frame is not None else ([], {})
        rows = _mark_full_wing_group_rows(rows)
        rows = [row for row in rows if _looks_like_semifinished_code(row.get("修行后原料"))
                or _is_group_level_row(row)]
        totals = _extract_total_impact_rows(source, "其他-全翅")
        group_totals = _valid_full_wing_group_total_rows(totals)
        totals = [row for row in totals if norm_code(row.get("修行后原料")) != "全翅分割"] + group_totals
        wing_rows.append(rows)
        wing_totals.append(totals)
        record["code_to_spec"].update(codes)
        if "其他-全翅" in xls.sheet_names:
            parts = parse_part(read_sheet_safe(xls, "其他-全翅", _score_part_columns))
            record[part_key].extend(parts)
    if not wing_rows[0] and not wing_rows[1]:
        return
    if not any(norm_code(row.get("修行后原料")) == "全翅分割" for row in wing_totals[0]):
        rebuilt = _rebuild_full_wing_group_total(wing_rows[0], wing_rows[1], record.get("q_label"))
        if rebuilt is not None:
            wing_totals[0].append(rebuilt)
    for rows, totals, key in zip(wing_rows, wing_totals, ("month_tsc_rows", "q_tsc_rows")):
        rows = _replace_impact_rows(rows, totals)
        materials = {norm_code(row.get("修行后原料")) for row in rows}
        # 同一物料以专用表为准，避免与普通其他TSC重复计入成本。
        record[key] = [row for row in record[key] if norm_code(row.get("修行后原料")) not in materials] + rows
        if record.get("allowed_mats") is not None:
            record["allowed_mats"].update(materials)
    record["source_month_tsc_rows"] = record["month_tsc_rows"]
    record["month_total_impact_map"].update(_index_total_impact_rows(wing_totals[0]))
    record["product_family_map"]["全翅分割"] = "全翅分割"


def _extract_full_wing_child_materials(source):
    """Return output material codes represented by the group-level full-wing TSC."""
    wb = _load_workbook_cached(source, data_only=True)
    if "其他-全翅" not in wb.sheetnames:
        return set()

    children = set()
    for values in wb["其他-全翅"].iter_rows(values_only=True):
        for value in values:
            code = norm_code(value)
            if _looks_like_semifinished_code(code):
                children.add(code)
    return children


def _has_total_impact_rows(rows):
    return any(
        "对半成品成本的影响" in str(r.get("行类型", "")) and str(r.get("影响口径", "")).strip() == "总成本"
        for r in rows
    )


def _has_month_actual_rows(rows):
    return any(_is_current_actual_price_row_type(r) for r in rows)


def _pick_market_sheet_name(sheet_names, kind: str):
    kind_label = str(kind).strip()
    if kind_label in ("腿肉", "胸肉", "特殊"):
        exact_name = f"{kind_label}行情-较季度"
        return exact_name if exact_name in sheet_names else None

    candidates = [f"{kind_label}行情-较季度", f"{kind_label}行情-季度", f"{kind_label}行情", f"行情情况-{kind_label}"]
    if kind_label == "其他":
        candidates += ["其他较季度", "其他行情情况", "其他-行情"]
    for name in candidates:
        if name in sheet_names:
            return name
    return None


def _extract_market_impact_map(source, kind: str):
    return _cached_extract("market_impact_map", source, kind, lambda: _extract_market_impact_map_uncached(source, kind))


def _extract_kind_market_impact_map(kind: str, month_source, quarter_source):
    kind_label = str(kind).strip()
    source = month_source if kind_label in ("腿肉", "胸肉", "特殊") else quarter_source
    return _extract_market_impact_map(source, kind_label)


def _extract_market_impact_map_uncached(source, kind: str):
    market_ctx = _extract_market_context_map(source, kind)
    return {
        mat: {
            "sheet_name": payload.get("sheet_name"),
            "product_family": payload.get("\u4ea7\u54c1\u65cf", ""),
            "spec_name": payload.get("\u4f7f\u7528\u534a\u6210\u54c1\u89c4\u683c", ""),
            "market_unit_impact": to_num(payload.get("market_unit_impact")),
            "market_total_impact": to_num(payload.get("\u884c\u60c5\u5f71\u54cd")),
        }
        for mat, payload in market_ctx.items()
    }


def _resolve_market_impact_value(market_payload: dict | None, month_qty=None, q_qty=None):
    market_payload = market_payload or {}
    unit_impact = to_num(market_payload.get("market_unit_impact"))
    if unit_impact is not None:
        scale_qty = to_num(month_qty)
        if scale_qty in (None, 0):
            scale_qty = to_num(q_qty)
        if scale_qty not in (None, 0):
            return unit_impact * scale_qty
    return to_num(market_payload.get("market_total_impact")) or 0.0


def _merge_special_market_impact_maps(source_map, fallback_map):
    # Uploaded special-market results are authoritative, including explicit zero.
    result = dict(fallback_map or {})
    result.update(source_map or {})
    return result


def _calc_market_gap(kind: str, price_impact, market_map: dict, mat, month_qty, q_qty, impact_row):
    price_gap = to_num(price_impact) or 0.0
    if impact_row is not None and impact_row.get("新增无基期"):
        return 0.0
    if impact_row is not None and "行情影响" in impact_row and not impact_row.get("校准来源"):
        explicit_market = to_num(impact_row.get("行情影响"))
        if explicit_market is not None:
            return explicit_market
    if str(kind).strip() == "其他":
        return price_gap
    if str(kind).strip() == "特殊":
        market_payload = (market_map or {}).get(mat) or {}
        total_impact = to_num(market_payload.get("market_total_impact"))
        if total_impact is not None:
            return total_impact
        return _resolve_market_impact_value(market_payload, month_qty, q_qty)
    market_payload = (market_map or {}).get(mat) or {}
    if month_qty > 0 and any(
        to_num(market_payload.get(key)) is not None
        for key in ("market_unit_impact", "market_total_impact")
    ):
        # 当期成本分项为零仍可能存在可核对的行情差异；基期没有展开明细
        # 也不应抹掉该行情。明确标记“新增无基期”的记录已在上方归零。
        return _resolve_market_impact_value(market_payload, month_qty, q_qty)
    if q_qty > 0 and not _is_zero_market_suppressed_impact_row(impact_row):
        return _resolve_market_impact_value(market_payload, month_qty, q_qty)
    return 0.0


def _manual_actual_score(payload: dict | None):
    payload = payload or {}
    score = 0
    for key in ("pre", "util", "loss", "raw", "lab"):
        if to_num(payload.get(key)) is not None:
            score += 10
    qty = to_num(payload.get("qty")) or 0.0
    return score + qty / 1000000.0


def _merge_manual_actual_row(existing: dict | None, candidate: dict | None):
    if not candidate:
        return existing or {}
    if not existing:
        return candidate
    return candidate if _manual_actual_score(candidate) >= _manual_actual_score(existing) else existing


def _extract_manual_actual_map(source, kind: str):
    return _cached_extract("manual_actual_map", source, kind, lambda: _extract_manual_actual_map_uncached(source, kind))


def _extract_manual_actual_map_uncached(source, kind: str):
    wb = _load_workbook_cached(source)
    out = {}

    if "校验" in wb.sheetnames:
        ws = wb["校验"]
        header_row = _find_header_row_ws(ws, "物料号") or _find_header_row_ws(ws, "物料号　　")
        if header_row:
            rows = [header_row, header_row + 1]
            mat_col = _first_col_ws(ws, rows, ["物料号", "物料号　　"])
            raw_code_col = _first_col_ws(ws, rows, ["原料号", "原料号　　"])
            qty_col = _first_col_ws(ws, rows, ["入库数量", "入库数量　", "入库数量　　"])
            aux_col = _first_col_ws(ws, rows, ["辅助"])
            amount_col = _first_col_ws(ws, rows, ["调整后实际额"])
            pre_col = _first_col_ws(ws, rows, ["修形前原料单价", "修形前原料综合耗用单价"])
            util_col = _first_col_ws(ws, rows, ["修形利用率"])
            loss_col = _first_col_ws(ws, rows, ["失水率", "损耗率"])
            for row_idx in range(header_row + 1, ws.max_row + 1):
                mat = norm_code(ws.cell(row_idx, mat_col).value) if mat_col else ""
                if not mat:
                    continue
                raw_code = _norm_text(ws.cell(row_idx, raw_code_col).value) if raw_code_col else ""
                if raw_code and "人工费用" not in raw_code:
                    continue
                pre = to_num(ws.cell(row_idx, pre_col).value) if pre_col else None
                util = to_num(ws.cell(row_idx, util_col).value) if util_col else None
                loss = to_num(ws.cell(row_idx, loss_col).value) if loss_col else None
                qty = to_num(ws.cell(row_idx, qty_col).value) if qty_col else None
                raw = None
                if pre is not None and util not in (None, 0) and loss is not None:
                    raw = _calc_raw_cost(kind, pre, util, loss)
                if raw is None:
                    amount = to_num(ws.cell(row_idx, amount_col).value) if amount_col else None
                    aux = to_num(ws.cell(row_idx, aux_col).value) if aux_col else None
                    if amount is not None and aux not in (None, 0):
                        raw = amount / aux
                candidate = {"pre": pre, "util": util, "loss": loss, "raw": raw, "qty": qty}
                out[mat] = _merge_manual_actual_row(out.get(mat), candidate)

    if "人工" in wb.sheetnames:
        ws = wb["人工"]
        header_row = _find_header_row_ws(ws, "物料号") or _find_header_row_ws(ws, "物料号　　")
        if header_row:
            rows = [header_row, header_row + 1]
            mat_col = _first_col_ws(ws, rows, ["物料号", "物料号　　"])
            raw_code_col = _first_col_ws(ws, rows, ["原料号", "原料号　　"])
            qty_col = _first_col_ws(ws, rows, ["入库数量", "入库数量　", "入库数量　　"])
            amount_col = _first_col_ws(ws, rows, ["实际金额"])
            for row_idx in range(header_row + 1, ws.max_row + 1):
                mat = norm_code(ws.cell(row_idx, mat_col).value) if mat_col else ""
                if not mat:
                    continue
                raw_code = _norm_text(ws.cell(row_idx, raw_code_col).value) if raw_code_col else ""
                if raw_code and "人工费用" not in raw_code:
                    continue
                qty = to_num(ws.cell(row_idx, qty_col).value) if qty_col else None
                amount = to_num(ws.cell(row_idx, amount_col).value) if amount_col else None
                labor = (amount / qty) if amount is not None and qty not in (None, 0) else None
                current = dict(out.get(mat) or {})
                if labor is not None:
                    current["lab"] = labor
                if qty is not None and (to_num(current.get("qty")) is None or qty > (to_num(current.get("qty")) or 0.0)):
                    current["qty"] = qty
                out[mat] = current

    return out


def _looks_like_product_family(value) -> bool:
    text = _norm_text(value)
    if not text or text in ("分类", "人工费用", "#N/A"):
        return False
    if to_num(text) is not None:
        return False
    return True


def _looks_like_semifinished_code(value) -> bool:
    code = norm_code(value)
    return code.isdigit() and len(code) >= 8 and not code.startswith("310")


def _extract_product_family_map(source, kind: str):
    return _cached_extract("product_family_map", source, kind, lambda: _extract_product_family_map_uncached(source, kind))


def _extract_product_family_map_uncached(source, kind: str):
    wb = _load_workbook_cached(source)
    sheet_name = None
    for sn in wb.sheetnames:
        if sn.endswith(kind) and not sn.endswith("TSC"):
            sheet_name = sn
            break
    if not sheet_name:
        return {}

    ws = wb[sheet_name]
    out = {}
    for row_idx in range(1, ws.max_row + 1):
        left_mat = norm_code(ws.cell(row_idx, 1).value)
        left_family = _norm_text(ws.cell(row_idx, 4).value)
        right_mat = norm_code(ws.cell(row_idx, 5).value)
        right_family = _norm_text(ws.cell(row_idx, 8).value)

        if _looks_like_semifinished_code(left_mat) and _looks_like_product_family(left_family):
            out[left_mat] = left_family
        if _looks_like_semifinished_code(right_mat) and _looks_like_product_family(right_family):
            out[right_mat] = right_family
    return out


def fmt_pct(x):
    if x is None or pd.isna(x):
        return "-"
    try:
        return f"{float(x):.0%}"
    except Exception:
        return str(x)


def fmt_pct_1(x):
    if x is None or pd.isna(x):
        return "-"
    try:
        return f"{float(x):.1%}"
    except Exception:
        return str(x)


def fmt_int_paren(x):
    if x is None or pd.isna(x):
        return "-"
    try:
        v = float(x)
    except Exception:
        return str(x)
    n = int(round(v))
    if n < 0:
        return f"({abs(n):,})"
    return f"{n:,}"


def _fill_display_blanks(df: pd.DataFrame):
    out = df.copy().astype(object)
    out = out.where(~out.isna(), "-")
    return out.replace("", "-")


def _center_display(df: pd.DataFrame):
    out = _fill_display_blanks(df)
    return out.style.set_properties(**{"text-align": "center"}).set_table_styles(
        [
            {"selector": "th", "props": [("text-align", "center")]},
            {"selector": "td", "props": [("text-align", "center")]},
        ]
    )


def _rename_q_avg_qty_column(df, quarter_label, baseline_label=None):
    out = df.copy()
    source_col = f"{quarter_label}月均产量"
    target_label = baseline_label or quarter_label
    target_col = f"{target_label}平均产量"
    if source_col != target_col and source_col in out.columns and target_col not in out.columns:
        out = out.rename(columns={source_col: target_col})
    return out


def _prepare_detail_export_df(df, quarter_label, baseline_label, market_col: str, kind_label: str):
    out = _rename_q_avg_qty_column(df, quarter_label, baseline_label)
    if str(kind_label).strip() not in ("腿肉", "胸肉"):
        return out

    price_col = "原料采购单价影响"
    if price_col not in out.columns or market_col not in out.columns:
        return out

    out = out.copy()
    out[price_col] = out[market_col]
    out = out.drop(columns=[market_col])
    return out.rename(columns={price_col: market_col})


def _rename_period_label_value(df, quarter_label, baseline_label=None):
    out = df.copy()
    target_label = baseline_label or quarter_label
    if out.empty or "月份" not in out.columns or target_label == quarter_label:
        return out
    out["月份"] = out["月份"].map(lambda value: target_label if str(value).strip() == str(quarter_label) else value)
    return out

def present_s1(df, month_label, quarter_label, baseline_label=None):
    out = _rename_q_avg_qty_column(df, quarter_label, baseline_label)
    if out.empty:
        return out
    label_col = "工厂" if "工厂" in out.columns else "产品族" if "产品族" in out.columns else None
    if label_col is None:
        return out
    out = out.copy().astype(object)
    market_col = "行情差异" if "行情差异" in out.columns else "行情影响"
    q_qty_col = f"{baseline_label or quarter_label}平均产量"
    val_cols = [
        "原料采购单价影响",
        market_col,
        "扣除行情后采购绩效",
        "修形利用率影响",
        "损耗率影响",
        "修形人工成本影响",
        "综合影响",
        f"{month_label}月产量",
        q_qty_col,
    ]
    impact_mask = out[label_col].astype(str) == "影响"
    for c in val_cols:
        if c not in out.columns:
            continue
        out.loc[~impact_mask, c] = out.loc[~impact_mask, c].apply(fmt_int_paren)
    for c in ["扣除行情后采购绩效", "修形利用率影响", "损耗率影响", "修形人工成本影响", "综合影响"]:
        if c in out.columns:
            out.loc[impact_mask, c] = out.loc[impact_mask, c].apply(fmt_pct_1)
    for c in ["原料采购单价影响", market_col, f"{month_label}月产量", q_qty_col]:
        if c in out.columns:
            out.loc[impact_mask, c] = "-"
    return _fill_display_blanks(out)


def present(df, pct_cols=None):
    out = df.copy().astype(object)
    pct_cols = pct_cols or []
    for c in pct_cols:
        if c in out.columns:
            out[c] = out[c].apply(fmt_pct)
    return _fill_display_blanks(out)


def _calc_table_width(ws, header_row, start_col):
    c = start_col
    while c <= ws.max_column and ws.cell(header_row, c).value not in (None, ""):
        c += 1
    return c - start_col


def _calc_table_rows(ws, header_row, start_col):
    r = header_row + 1
    while r <= ws.max_row and ws.cell(r, start_col).value not in (None, ""):
        r += 1
    return max(0, r - header_row - 1)


def style_summary_sheet(ws, header_row=1, start_col=1, data_rows=None, data_cols=None):
    yellow = PatternFill(fill_type="solid", fgColor="FFFF00")
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    num_fmt = '#,##0;[Red](#,##0)'
    pct_fmt = "0%"
    impact_pct_fmt = '0.0%;[Red](0.0%)'

    data_cols = data_cols if data_cols is not None else _calc_table_width(ws, header_row, start_col)
    data_rows = data_rows if data_rows is not None else _calc_table_rows(ws, header_row, start_col)
    if data_cols <= 0:
        return

    headers = {
        c: str(ws.cell(header_row, c).value or "").strip()
        for c in range(start_col, start_col + data_cols)
    }
    pct_cols = {
        c for c, text in headers.items()
        if text in {"冻品", "鲜品", "合计"}
    }
    impact_pct_cols = {
        c for c, text in headers.items()
        if text in {"扣除行情后采购绩效", "修形利用率影响", "损耗率影响", "修形人工成本影响", "综合影响"}
    }

    for r in range(header_row, header_row + data_rows + 1):
        label = str(ws.cell(r, start_col).value or "").strip()
        period_text = str(ws.cell(r, start_col + 1).value or "").strip() if data_cols >= 2 else ""
        is_emphasis_row = label in {"合计", "影响"} or period_text in {"差异", "影响"}
        for c in range(start_col, start_col + data_cols):
            cell = ws.cell(r, c)
            cell.alignment = center
            if r == header_row or is_emphasis_row:
                cell.fill = yellow
            if r > header_row and cell.value in (None, ""):
                cell.value = "-"
            if r > header_row and isinstance(cell.value, (int, float)):
                if label == "影响" and c in impact_pct_cols:
                    cell.number_format = impact_pct_fmt
                else:
                    cell.number_format = pct_fmt if c in pct_cols else num_fmt
    _apply_borders(ws, min_row=header_row, max_row=header_row + data_rows, min_col=start_col, max_col=start_col + data_cols - 1)


def style_audit_sheet(ws, header_row=1, start_col=1, data_rows=None, data_cols=None):
    blue = PatternFill(fill_type="solid", fgColor="DCE6F1")
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    num_fmt = '#,##0_);[Red](#,##0)'

    data_cols = data_cols if data_cols is not None else _calc_table_width(ws, header_row, start_col)
    data_rows = data_rows if data_rows is not None else _calc_table_rows(ws, header_row, start_col)
    if data_cols <= 0:
        return

    for c in range(start_col, start_col + data_cols):
        ws.cell(header_row, c).fill = blue
    for r in range(header_row, header_row + data_rows + 1):
        for c in range(start_col, start_col + data_cols):
            cell = ws.cell(r, c)
            cell.alignment = center
            if r > header_row and isinstance(cell.value, (int, float)):
                cell.number_format = num_fmt
    _apply_borders(ws, min_row=header_row, max_row=header_row + data_rows, min_col=start_col, max_col=start_col + data_cols - 1)


def style_ratio_sheet(ws):
    yellow = PatternFill(fill_type="solid", fgColor="FFFF00")
    center = Alignment(horizontal="center", vertical="center")
    pct_fmt = "0.0%"
    for c in range(1, ws.max_column + 1):
        ws.cell(1, c).fill = yellow
    for r in range(1, ws.max_row + 1):
        row_label = ws.cell(r, 1).value
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(r, c)
            cell.alignment = center
            if row_label == "合计":
                cell.fill = yellow
            if r > 1 and c >= 3 and isinstance(cell.value, (int, float)):
                cell.number_format = pct_fmt


def _text_width(value):
    if value is None:
        return 0
    if isinstance(value, (int, float)):
        text = f"{value:,.3f}".rstrip("0").rstrip(".")
    else:
        text = str(value).strip()
    if not text:
        return 0
    return sum(2 if unicodedata.east_asian_width(ch) in ("W", "F") else 1 for ch in text)


def _autosize_columns(ws, start_row=1, end_row=None, min_width=8, max_width=28, padding=2):
    last_row = min(ws.max_row, end_row) if end_row else ws.max_row
    for col_idx in range(1, ws.max_column + 1):
        letter = get_column_letter(col_idx)
        best = 0
        for row_idx in range(start_row, last_row + 1):
            cell = ws.cell(row_idx, col_idx)
            if isinstance(cell, MergedCell):
                continue
            value = cell.value
            if value in (None, ""):
                continue
            best = max(best, _text_width(value))
        if best > 0:
            ws.column_dimensions[letter].width = min(max_width, max(min_width, best + padding))


def _apply_min_widths(ws, width_map: dict):
    for col, width in (width_map or {}).items():
        current = ws.column_dimensions[col].width or 0
        ws.column_dimensions[col].width = max(current, width)


def _set_row_heights(ws, row_ranges):
    for start_row, end_row, height in row_ranges:
        last_row = min(end_row or ws.max_row, ws.max_row)
        for row_idx in range(start_row, last_row + 1):
            ws.row_dimensions[row_idx].height = height


def _apply_output_sheet_layout(ws):
    title = str(ws.title or "")
    if title == "Sheet1":
        _autosize_columns(ws, start_row=4, end_row=12, min_width=10, max_width=18)
        _apply_min_widths(ws, {"A": 24, "B": 12, "C": 12, "D": 12, "E": 14, "F": 12, "G": 12})
        _set_row_heights(ws, [(1, 1, 22), (2, 2, 30), (4, 9, 22)])
        return

    if title in ("腿肉", "胸肉"):
        _autosize_columns(ws, start_row=3, end_row=200, min_width=8, max_width=28)
        _apply_min_widths(
            ws,
            {
                "A": 10, "B": 12, "C": 24, "D": 12, "E": 12,
                "F": 12, "G": 12, "H": 12, "I": 12, "J": 12, "K": 12, "L": 10, "M": 12,
                "N": 12, "O": 24, "P": 12, "Q": 12, "R": 12, "S": 12, "T": 12, "U": 12, "V": 12,
                "W": 12, "X": 24, "Y": 12, "Z": 12, "AA": 12, "AB": 12, "AC": 12, "AD": 12, "AE": 12, "AF": 12,
                "AQ": 10, "AR": 12, "AS": 12, "AT": 12, "AU": 12, "AV": 12, "AW": 12, "AX": 12, "AY": 12, "AZ": 12,
                "BA": 12, "BB": 12,
            },
        )
        _set_row_heights(ws, [(1, 1, 28), (2, 4, 22), (5, None, 20)])
        return

    if title.startswith("腿肉占比-") or title.startswith("胸肉占比-"):
        _autosize_columns(ws, start_row=3, end_row=250, min_width=8, max_width=30)
        _apply_min_widths(
            ws,
            {
                "A": 8, "B": 10, "C": 14, "D": 30, "E": 12, "F": 10, "G": 12, "H": 14,
                "I": 12, "J": 18, "K": 10, "L": 12, "M": 12, "N": 12, "O": 12, "P": 10,
                "Q": 12, "R": 12, "S": 12, "T": 10, "U": 12, "V": 12, "W": 12, "X": 12,
            },
        )
        _set_row_heights(ws, [(1, 3, 22), (4, None, 20)])
        return

    if title.startswith("腿肉分工厂-") or title.startswith("胸肉分工厂-"):
        _autosize_columns(ws, start_row=2, end_row=120, min_width=8, max_width=14)
        _apply_min_widths(
            ws,
            {
                "A": 8, "B": 10, "C": 10, "D": 10, "E": 10, "F": 10, "G": 10, "H": 10,
                "I": 10, "J": 10, "K": 10, "L": 10, "M": 12, "N": 12, "O": 10, "P": 10,
                "Q": 10, "R": 10, "S": 10, "T": 10, "U": 10, "V": 10, "W": 12, "X": 12,
                "Y": 10, "Z": 10, "AA": 10, "AB": 10, "AC": 10, "AD": 10, "AE": 10, "AF": 12,
                "AG": 10, "AH": 10, "AI": 10, "AJ": 10, "AK": 10, "AL": 10, "AM": 10, "AN": 10,
                "AO": 10, "AP": 10, "AQ": 10, "AR": 10,
            },
        )
        _set_row_heights(ws, [(1, 2, 22), (3, None, 20)])
        return

    if title == "原料规格":
        _autosize_columns(ws, start_row=1, end_row=400, min_width=10, max_width=30)
        _apply_min_widths(ws, {"A": 10, "B": 14, "C": 30, "D": 18})
        _set_row_heights(ws, [(1, 1, 22), (2, None, 20)])


def _apply_output_layout(wb):
    for ws in wb.worksheets:
        _apply_output_sheet_layout(ws)


def write_audit_summary_sheet(writer, sheet_name, audit_df, summary_df):
    # 右侧摘要起始列尽量对齐目标模板（W列），同时为左侧核对表保留间隔
    summary_startcol = max(22, len(audit_df.columns) + 2)  # 0-based
    _excel_safe_export_df(audit_df).to_excel(writer, index=False, sheet_name=sheet_name, startrow=0, startcol=0)
    _excel_safe_export_df(summary_df).to_excel(
        writer, index=False, sheet_name=sheet_name, startrow=0, startcol=summary_startcol
    )
    ws = writer.book[sheet_name]
    style_audit_sheet(ws, header_row=1, start_col=1, data_rows=len(audit_df), data_cols=len(audit_df.columns))
    style_summary_sheet(
        ws,
        header_row=1,
        start_col=summary_startcol + 1,
        data_rows=len(summary_df),
        data_cols=len(summary_df.columns),
    )


def _pick_summary_total(df: pd.DataFrame):
    if df is None or df.empty or "工厂" not in df.columns:
        return {}
    total_rows = df[df["工厂"].astype(str) == "合计"]
    return total_rows.iloc[0].to_dict() if not total_rows.empty else {}


def build_overview_sheet_df(kind_summaries, factory_material_profile=None):
    columns = ["项目", "明细", "扣除行情后采购绩效", "修形利用率", "损耗率", "修形人工成本", "行情影响", "合计"]
    metric_map = [
        ("扣除行情后采购绩效", "扣除行情后采购绩效"),
        ("修形利用率", "修形利用率影响"),
        ("损耗率", "损耗率影响"),
        ("修形人工成本", "修形人工成本影响"),
    ]
    rows = []
    for label, df in kind_summaries:
        total = _pick_summary_total(df)
        row = {"项目": "修形半成品绩效", "明细": label}
        for out_col, source_col in metric_map:
            row[out_col] = _safe_float(total.get(source_col))
        row["行情影响"] = _safe_float(total.get("行情差异", total.get("行情影响")))
        row["合计"] = sum(_safe_float(row.get(col)) for col in columns[2:6])
        rows.append(row)

    factory_material_profile = factory_material_profile or {}
    yield_rows = [
        ("原料", 0.0, factory_material_profile.get("raw_quantity_impact")),
        (
            "棕榈油",
            factory_material_profile.get("palm_purchase_performance"),
            factory_material_profile.get("palm_quantity_impact"),
        ),
        (
            "辅料（不含棕榈）",
            factory_material_profile.get("non_palm_purchase_performance"),
            factory_material_profile.get("non_palm_quantity_impact"),
        ),
    ]
    for detail, purchase_performance, quantity_impact in yield_rows:
        row = {"项目": "成品产成率绩效", "明细": detail}
        for col in columns[2:]:
            row[col] = 0.0
        row["扣除行情后采购绩效"] = _safe_float(purchase_performance)
        row["修形利用率"] = _safe_float(quantity_impact)
        row["合计"] = row["扣除行情后采购绩效"] + row["修形利用率"]
        rows.append(row)

    return pd.DataFrame(rows, columns=columns)


def _is_display_export_sheet(title: str) -> bool:
    title = str(title or "")
    return (
        title in {"腿肉", "胸肉", "其他", "特殊"}
        or title.startswith("腿肉占比-")
        or title.startswith("胸肉占比-")
        or title.startswith("其他占比-")
        or title.startswith("腿肉分工厂-")
        or title.startswith("胸肉分工厂-")
        or title.startswith("其他分工厂-")
    )


def _apply_export_column_widths(ws, header_row: int = 1):
    title = str(ws.title or "")
    spec_tokens = ("80g", "110g", "120", "170", "200", "220", "245", "260", "285", "300")

    for col_idx in range(1, ws.max_column + 1):
        header = ws.cell(header_row, col_idx).value
        header_text = "" if header is None else str(header).strip()
        header_key = _norm_header_key(header_text)
        width = None

        if header_key == "工厂":
            width = 10
        elif header_key == "月份":
            width = 10
        elif header_key in {"产品族", "鲜冻", "规格", "原料规格", "对应部位"}:
            width = 14
        elif header_key in {"使用半成品规格", "原料描述", "半成品描述"}:
            width = 32
        elif header_key in {"原料号", "半成品", "物料号"}:
            width = 14
        elif header_key in {"冻品", "鲜品", "合计"}:
            width = 12
        elif header_key.endswith("产量"):
            width = 12
        elif any(token in header_text for token in ("影响", "绩效", "差异", "成本")):
            width = 16
        elif any(token in header_text.lower() for token in spec_tokens) or "/" in header_text:
            width = 12

        if title == "Sheet1":
            width = max(width or 0, 12 if col_idx == 1 else 14)
        elif title in {"腿肉", "胸肉", "其他", "特殊"}:
            base = 10 if col_idx == 1 else 12
            width = max(width or 0, base)
        elif title.startswith(("腿肉占比-", "胸肉占比-", "其他占比-")):
            base = 10 if col_idx <= 2 else 12
            width = max(width or 0, base)
        elif title.startswith(("腿肉分工厂-", "胸肉分工厂-", "其他分工厂-")):
            base = 12 if col_idx <= 2 else 10
            width = max(width or 0, base)
        elif title.endswith("明细") or title.endswith("汇总") or title == "原料规格":
            width = max(width or 0, 12)

        if width is not None:
            letter = get_column_letter(col_idx)
            current = ws.column_dimensions[letter].width or 0
            ws.column_dimensions[letter].width = max(current, width)


def _export_cell_number_format(header_text: str, pct_cols=None):
    pct_cols = set(pct_cols or [])
    header_text = str(header_text or "").strip()
    header_key = _norm_header_key(header_text)
    text_header_keys = {
        "工厂",
        "月份",
        "产品族",
        "使用半成品规格",
        "原料号",
        "原料描述",
        "鲜冻",
        "原料规格",
        "对应部位",
        "半成品",
        "半成品描述",
        "规格",
        "是否纳入综合影响",
        "归类规格",
        "物料号",
    }
    if not header_text:
        return None
    if header_text in pct_cols:
        return "0%;-0%;0%"
    if header_key in text_header_keys:
        return None
    if header_key == "耗用单价":
        return '0.00_);[Red](0.00)'
    return '#,##0_);[Red](#,##0)'


def _style_export_sheet(ws, header_row: int = 1, freeze_cell=None, pct_cols=None):
    title_fill = PatternFill(fill_type="solid", fgColor="FFF2CC")
    header_fill = PatternFill(fill_type="solid", fgColor="D9EAD3")
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center", wrap_text=True)
    title_font = Font(bold=True, size=12)
    header_font = Font(bold=True)
    pct_cols = set(pct_cols or [])
    display_sheet = _is_display_export_sheet(ws.title)
    left_header_keys = {
        "工厂",
        "月份",
        "产品族",
        "使用半成品规格",
        "原料号",
        "原料描述",
        "鲜冻",
        "原料规格",
        "对应部位",
        "半成品",
        "半成品描述",
        "规格",
        "是否纳入综合影响",
        "归类规格",
        "物料号",
    }
    header_text_by_col = {}

    if freeze_cell:
        ws.freeze_panes = freeze_cell

    if header_row > 1 and ws["A1"].value not in (None, ""):
        if ws.max_column > 1:
            ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ws.max_column)
        title_cell = ws["A1"]
        title_cell.fill = title_fill
        title_cell.font = title_font
        title_cell.alignment = center
        ws.row_dimensions[1].height = 24

    ws.row_dimensions[header_row].height = 22
    for col_idx in range(1, ws.max_column + 1):
        cell = ws.cell(header_row, col_idx)
        header_text = str(cell.value or "").strip()
        header_text_by_col[col_idx] = header_text
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = center

    for row_idx in range(header_row + 1, ws.max_row + 1):
        ws.row_dimensions[row_idx].height = 20
        for col_idx in range(1, ws.max_column + 1):
            cell = ws.cell(row_idx, col_idx)
            if isinstance(cell, MergedCell):
                continue
            header_text = header_text_by_col.get(col_idx, "")
            header_key = _norm_header_key(header_text)
            if display_sheet and cell.value in (None, ""):
                cell.value = "-"
            cell.alignment = center if display_sheet or header_key not in left_header_keys else left
            if isinstance(cell.value, (int, float)):
                fmt = _export_cell_number_format(header_text, pct_cols=pct_cols)
                if fmt:
                    cell.number_format = fmt

    _autosize_columns(ws, start_row=header_row, end_row=min(ws.max_row, 500), min_width=8, max_width=38)
    _apply_export_column_widths(ws, header_row=header_row)
    _apply_borders(ws, min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column)


def _excel_safe_export_df(df: pd.DataFrame) -> pd.DataFrame:
    safe = df.copy()
    for column in safe.columns:
        safe[column] = safe[column].map(
            lambda value: f"'{value}" if isinstance(value, str) and value.startswith("=") else value
        )
    return safe


def write_export_sheet(writer, sheet_name: str, df: pd.DataFrame, title: str | None = None, pct_cols=None):
    startrow = 2 if title else 0
    _excel_safe_export_df(df).to_excel(writer, index=False, sheet_name=sheet_name, startrow=startrow)
    ws = writer.book[sheet_name]
    if title:
        ws["A1"] = title
    header_row = startrow + 1
    freeze_cell = f"A{header_row + 1}" if ws.max_row > header_row else None
    _style_export_sheet(ws, header_row=header_row, freeze_cell=freeze_cell, pct_cols=pct_cols)


def _reset_sheet(ws):
    for merged_range in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(merged_range))
    _clear_range(ws, 1, max(ws.max_row, 200), 1, max(ws.max_column, 20))


def _style_overview_sheet(ws):
    yellow = PatternFill(fill_type="solid", fgColor="FFFF00")
    blue = PatternFill(fill_type="solid", fgColor=Color(theme=4, tint=0.7999816888943144))
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    title_font = Font(bold=True, size=12)
    total_font = Font(bold=True, size=12)
    num_fmt = r'#,##0_);[Red]\(#,##0\)'

    ws.merge_cells("A1:F1")

    row_heights = {
        1: 21.0,
        2: 41.4,
        3: 20.25,
        4: 20.25,
        5: 20.25,
        6: 20.25,
        7: 37.35,
        8: 20.55,
        9: 20.55,
        10: 20.55,
        11: 20.55,
        12: 24.9,
    }
    for row_idx in range(1, 13):
        ws.row_dimensions[row_idx].height = row_heights[row_idx]
        for col_idx in range(1, 10):
            cell = ws.cell(row_idx, col_idx)
            if isinstance(cell, MergedCell):
                continue
            cell.alignment = center
            if col_idx <= 6 and row_idx >= 2:
                cell.border = _thin_border
            if row_idx == 1 and col_idx <= 6:
                cell.fill = blue
            if row_idx == 1:
                cell.font = title_font
            if col_idx <= 6 and (row_idx in (2, 6, 7, 11) or col_idx == 6):
                cell.fill = blue
            if row_idx in (6, 11):
                cell.font = total_font
            if row_idx == 12 and col_idx <= 6:
                cell.fill = yellow
                cell.font = total_font
            if col_idx == 1 and row_idx in (2, 7, 12):
                cell.font = Font(bold=row_idx == 12, size=12 if row_idx == 12 else 11, color="FFFF0000")
            if row_idx >= 3 and col_idx >= 2 and isinstance(cell.value, (int, float)):
                cell.number_format = num_fmt

    widths = {
        "A": 19,
        "B": 10.44140625,
        "C": 13,
        "D": 13,
        "E": 13,
        "F": 13,
        "G": 13,
        "H": 13,
        "I": 13,
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width
    ws.freeze_panes = None


def _overview_baseline_label(baseline_label: str, quarter_label: str | None = None) -> str:
    text = str(baseline_label or "").strip()
    quarter = str(quarter_label or "").strip()
    match = re.search(r"Q\s*([1-4])", text, flags=re.IGNORECASE) or re.search(r"Q\s*([1-4])", quarter, flags=re.IGNORECASE)
    if match:
        return f"25年Q{match.group(1)}"
    return text


def _fill_overview_sheet(
    ws,
    overview_df: pd.DataFrame,
    month_label: str,
    baseline_label: str,
    quarter_label: str | None = None,
):
    _reset_sheet(ws)
    display_baseline = _overview_baseline_label(baseline_label, quarter_label)
    ws["A1"] = f"系统成本的综合影响（{month_label}月VS{display_baseline}）"
    ws["I1"] = "正数是增加，负数是节约"

    half_rows = overview_df[overview_df["项目"] == "修形半成品绩效"].reset_index(drop=True)
    finished_rows = overview_df[overview_df["项目"] == "成品产成率绩效"].reset_index(drop=True)
    if len(half_rows) != 3 or len(finished_rows) != 3:
        raise ValueError("Sheet1数据结构异常：应包含3类半成品和3类成品产成率数据。")

    for col_idx, header in enumerate(["半成品修形绩效", "扣除行情后采购绩效", "修形利用率", "损耗率", "修形人工成本", "合计"], start=1):
        ws.cell(2, col_idx).value = header
    for row_idx, (_, row) in enumerate(half_rows.iterrows(), start=3):
        ws.cell(row_idx, 1).value = row["明细"]
        for col_idx, col_name in enumerate(["扣除行情后采购绩效", "修形利用率", "损耗率", "修形人工成本", "合计"], start=2):
            ws.cell(row_idx, col_idx).value = _safe_float(row[col_name])
    for col_idx in range(2, 7):
        ws.cell(6, col_idx).value = sum(_safe_float(ws.cell(row_idx, col_idx).value) for row_idx in range(3, 6))
    ws["A6"] = "合计"

    ws["A7"] = "成品产成率绩效"
    ws["B7"] = "价差（采购绩效）"
    ws["C7"] = "量差"
    ws["F7"] = "合计"
    for row_idx, (_, row) in enumerate(finished_rows.iterrows(), start=8):
        ws.cell(row_idx, 1).value = row["明细"]
        ws.cell(row_idx, 2).value = _safe_float(row["扣除行情后采购绩效"])
        ws.cell(row_idx, 3).value = _safe_float(row["修形利用率"])
        ws.cell(row_idx, 6).value = _safe_float(row["合计"])
    ws["A11"] = "合计"
    for col_idx in (2, 3, 6):
        ws.cell(11, col_idx).value = sum(_safe_float(ws.cell(row_idx, col_idx).value) for row_idx in range(8, 11))
    ws["A12"] = "系统成本综合影响"
    ws["F12"] = _safe_float(ws["F6"].value) + _safe_float(ws["F11"].value)

    ws["G3"] = _safe_float(half_rows.iloc[0]["行情影响"])
    ws["G4"] = _safe_float(half_rows.iloc[1]["行情影响"])
    ws["H4"] = _safe_float(ws["G3"].value) + _safe_float(ws["G4"].value) + _safe_float(ws["B3"].value) + _safe_float(ws["B4"].value)

    _style_overview_sheet(ws)


def write_overview_sheet(writer, overview_df: pd.DataFrame, month_label: str, baseline_label: str, quarter_label: str | None = None):
    if "Sheet1" in writer.book.sheetnames:
        writer.book.remove(writer.book["Sheet1"])
    ws = writer.book.create_sheet("Sheet1", 0)
    _fill_overview_sheet(ws, overview_df, month_label, baseline_label, quarter_label)


def export_calculated_workbook(
    output_stream,
    month_label: str,
    quarter_label: str,
    baseline_label: str,
    leg_records,
    bre_records,
    other_records,
    leg_s1: pd.DataFrame,
    bre_s1: pd.DataFrame,
    other_s1: pd.DataFrame,
    leg_s2: pd.DataFrame,
    bre_s2: pd.DataFrame,
    other_s2: pd.DataFrame,
    leg_s3: pd.DataFrame,
    bre_s3: pd.DataFrame,
    other_s3: pd.DataFrame,
    leg_audit: pd.DataFrame,
    bre_audit: pd.DataFrame,
    other_audit: pd.DataFrame,
    material_spec_profile=None,
    factory_material_profile=None,
    special_records=None,
    special_s1: pd.DataFrame | None = None,
    special_audit: pd.DataFrame | None = None,
):
    special_records = special_records or []
    if special_audit is None:
        special_audit = build_audit_detail(special_records, month_label, quarter_label, "特殊")
        special_audit = special_audit.rename(columns={"行情影响": "行情差异"})
    special_audit = _normalize_special_product_families(special_audit)
    if special_s1 is None:
        special_s1 = build_special_product_family_summary(special_audit, month_label, quarter_label)
    special_s1 = _normalize_special_product_families(special_s1)
    leg_detail, leg_market_col = _build_kind_detail_df(leg_audit, month_label, quarter_label)
    bre_detail, bre_market_col = _build_kind_detail_df(bre_audit, month_label, quarter_label)
    other_detail, other_market_col = _build_kind_detail_df(other_audit, month_label, quarter_label)
    special_detail, special_market_col = _build_kind_detail_df(special_audit, month_label, quarter_label)
    leg_grouped = _build_grouped_kind_summary(leg_detail, month_label, quarter_label, leg_market_col)
    bre_grouped = _build_grouped_kind_summary(bre_detail, month_label, quarter_label, bre_market_col)
    other_grouped = _build_grouped_kind_summary(other_detail, month_label, quarter_label, other_market_col)
    special_grouped = _build_grouped_kind_summary(special_detail, month_label, quarter_label, special_market_col)
    leg_detail_export = _prepare_detail_export_df(leg_detail, quarter_label, baseline_label, leg_market_col, "腿肉")
    bre_detail_export = _prepare_detail_export_df(bre_detail, quarter_label, baseline_label, bre_market_col, "胸肉")
    other_detail_export = _prepare_detail_export_df(other_detail, quarter_label, baseline_label, other_market_col, "其他")
    special_detail_export = _prepare_detail_export_df(
        special_detail, quarter_label, baseline_label, special_market_col, "特殊"
    )
    leg_grouped_export = _rename_q_avg_qty_column(leg_grouped, quarter_label, baseline_label)
    bre_grouped_export = _rename_q_avg_qty_column(bre_grouped, quarter_label, baseline_label)
    other_grouped_export = _rename_q_avg_qty_column(other_grouped, quarter_label, baseline_label)
    special_grouped_export = _rename_q_avg_qty_column(special_grouped, quarter_label, baseline_label)
    leg_audit_export = _rename_q_avg_qty_column(leg_audit, quarter_label, baseline_label)
    bre_audit_export = _rename_q_avg_qty_column(bre_audit, quarter_label, baseline_label)
    other_audit_export = _rename_q_avg_qty_column(other_audit, quarter_label, baseline_label)
    special_audit_export = _rename_q_avg_qty_column(special_audit, quarter_label, baseline_label)
    leg_parts = _build_part_detail_df(
        leg_records,
        source_key="month_part_rows_raw",
        kind="腿肉",
        material_spec_profile=material_spec_profile,
    )
    bre_parts = _build_part_detail_df(bre_records)
    other_parts = _build_part_detail_df(other_records)
    special_parts = _build_part_detail_df(special_records)
    leg_month_spec, leg_q_spec = _build_spec_amounts(
        leg_records,
        _leg_spec_group,
        kind="腿肉",
        material_spec_profile=material_spec_profile,
    )
    bre_month_spec, bre_q_spec = _build_spec_amounts(
        bre_records,
        _bre_spec_group,
        kind="胸肉",
        material_spec_profile=material_spec_profile,
    )
    other_month_spec, other_q_spec = _build_spec_amounts(
        other_records,
        _other_spec_group,
        kind="其他",
        material_spec_profile=material_spec_profile,
    )
    leg_plant_amount_df = _build_spec_amount_export_df(
        leg_month_spec,
        leg_q_spec,
        # The factory comparison uses the five standard visible buckets.  The
        # detailed amount table additionally keeps the source buckets 80g,
        # 150g以上 and 200-300 so that no quantity is lost there.
        ["无规格", "80g", "110G", "120g以上", "150g以上", "120-170g", "170-220", "200-300"],
        _plant_slots_for_kind("\u817f\u8089"),
        month_label,
        baseline_label,
    )
    bre_plant_amount_df = _build_spec_amount_export_df(
        bre_month_spec,
        bre_q_spec,
        _spec_headers_for_export("胸肉", material_spec_profile),
        _plant_slots_for_kind("\u80f8\u8089"),
        month_label,
        baseline_label,
    )
    other_plant_amount_df = _build_spec_amount_export_df(
        other_month_spec,
        other_q_spec,
        _spec_headers_for_export("其他", material_spec_profile),
        _plant_slots_for_kind("其他"),
        month_label,
        baseline_label,
    )
    material_specs = _build_material_spec_df(leg_records, bre_records, other_records, material_spec_profile=material_spec_profile)
    overview_df = build_overview_sheet_df(
        [("腿肉", leg_s1), ("胸肉", bre_s1), ("其他原料", other_s1)],
        factory_material_profile=factory_material_profile,
    )
    leg_summary_export = _rename_q_avg_qty_column(leg_s1, quarter_label, baseline_label)
    bre_summary_export = _rename_q_avg_qty_column(bre_s1, quarter_label, baseline_label)
    other_summary_export = _rename_q_avg_qty_column(other_s1, quarter_label, baseline_label)
    special_summary_export = _rename_q_avg_qty_column(special_s1, quarter_label, baseline_label)
    leg_ratio_pct_cols = ["冻品", "鲜品", "合计"]
    bre_ratio_pct_cols = ["冻品", "鲜品", "合计"]
    other_ratio_pct_cols = ["冻品", "鲜品", "合计"]
    leg_plant_pct_cols = [c for c in leg_s3.columns if c not in ("工厂", "月份")]
    bre_plant_pct_cols = [c for c in bre_s3.columns if c not in ("工厂", "月份")]
    other_plant_pct_cols = [c for c in other_s3.columns if c not in ("工厂", "月份")]
    leg_ratio_df = _rename_period_label_value(leg_s2, quarter_label, baseline_label)
    bre_ratio_df = _rename_period_label_value(bre_s2, quarter_label, baseline_label)
    other_ratio_df = _rename_period_label_value(other_s2, quarter_label, baseline_label)
    leg_plant_df = _rename_period_label_value(leg_s3, quarter_label, baseline_label)
    bre_plant_df = _rename_period_label_value(bre_s3, quarter_label, baseline_label)
    other_plant_df = _rename_period_label_value(other_s3, quarter_label, baseline_label)

    with pd.ExcelWriter(output_stream, engine="openpyxl") as writer:
        write_overview_sheet(writer, overview_df, month_label, baseline_label, quarter_label)
        write_export_sheet(writer, "腿肉", leg_summary_export, title=f"腿肉综合影响（{month_label}月 vs {baseline_label}）")
        write_export_sheet(writer, "胸肉", bre_summary_export, title=f"胸肉综合影响（{month_label}月 vs {baseline_label}）")
        write_export_sheet(writer, "其他", other_summary_export, title=f"其他综合影响（{month_label}月 vs {baseline_label}）")
        write_export_sheet(writer, "特殊", special_summary_export, title=f"特殊综合影响（{month_label}月 vs {baseline_label}）")
        write_export_sheet(writer, "腿肉明细", leg_detail_export, title=f"腿肉明细（{month_label}月 vs {baseline_label}）")
        write_export_sheet(writer, "胸肉明细", bre_detail_export, title=f"胸肉明细（{month_label}月 vs {baseline_label}）")
        write_export_sheet(writer, "其他明细", other_detail_export, title=f"其他明细（{month_label}月 vs {baseline_label}）")
        write_export_sheet(writer, "特殊明细", special_detail_export, title=f"特殊明细（{month_label}月 vs {baseline_label}）")
        write_export_sheet(writer, "腿肉产品族汇总", leg_grouped_export, title=f"腿肉产品族汇总（{month_label}月 vs {baseline_label}）")
        write_export_sheet(writer, "胸肉产品族汇总", bre_grouped_export, title=f"胸肉产品族汇总（{month_label}月 vs {baseline_label}）")
        write_export_sheet(writer, "其他产品族汇总", other_grouped_export, title=f"其他产品族汇总（{month_label}月 vs {baseline_label}）")
        write_export_sheet(writer, "特殊产品族汇总", special_grouped_export, title=f"特殊产品族汇总（{month_label}月 vs {baseline_label}）")
        write_export_sheet(writer, f"腿肉占比-{month_label}", leg_ratio_df, title=f"腿肉鲜冻品占比（{month_label}月 vs {baseline_label}）", pct_cols=leg_ratio_pct_cols)
        write_export_sheet(writer, f"胸肉占比-{month_label}", bre_ratio_df, title=f"胸肉鲜冻品占比（{month_label}月 vs {baseline_label}）", pct_cols=bre_ratio_pct_cols)
        write_export_sheet(writer, f"其他占比-{month_label}", other_ratio_df, title=f"其他鲜冻品占比（{month_label}月 vs {baseline_label}）", pct_cols=other_ratio_pct_cols)
        write_export_sheet(writer, f"腿肉分工厂-{baseline_label}", leg_plant_df, title=f"腿肉分工厂占比（{month_label}月 vs {baseline_label}）", pct_cols=leg_plant_pct_cols)
        write_export_sheet(writer, f"胸肉分工厂-{baseline_label}", bre_plant_df, title=f"胸肉分工厂占比（{month_label}月 vs {baseline_label}）", pct_cols=bre_plant_pct_cols)
        write_export_sheet(writer, f"其他分工厂-{baseline_label}", other_plant_df, title=f"其他分工厂占比（{month_label}月 vs {baseline_label}）", pct_cols=other_plant_pct_cols)
        write_export_sheet(writer, f"\u817f\u8089\u5206\u5de5\u5382\u5e95\u8868-{baseline_label}", leg_plant_amount_df, title=f"\u817f\u8089\u5206\u5de5\u5382\u5e95\u8868\uff08{month_label}\u6708 vs {baseline_label}\uff09")
        write_export_sheet(writer, f"\u80f8\u8089\u5206\u5de5\u5382\u5e95\u8868-{baseline_label}", bre_plant_amount_df, title=f"\u80f8\u8089\u5206\u5de5\u5382\u5e95\u8868\uff08{month_label}\u6708 vs {baseline_label}\uff09")
        write_export_sheet(writer, f"其他分工厂底表-{baseline_label}", other_plant_amount_df, title=f"其他分工厂底表（{month_label}月 vs {baseline_label}）")
        write_export_sheet(writer, "腿肉核对", leg_audit_export, title="腿肉核对明细")
        write_export_sheet(writer, "胸肉核对", bre_audit_export, title="胸肉核对明细")
        write_export_sheet(writer, "其他核对", other_audit_export, title="其他核对明细")
        write_export_sheet(writer, "特殊核对", special_audit_export, title="特殊核对明细")
        write_export_sheet(writer, "腿肉原料明细", leg_parts, title=f"腿肉原料明细（{month_label}月）")
        write_export_sheet(writer, "胸肉原料明细", bre_parts, title=f"胸肉原料明细（{month_label}月）")
        write_export_sheet(writer, "其他原料明细", other_parts, title=f"其他原料明细（{month_label}月）")
        write_export_sheet(writer, "特殊原料明细", special_parts, title=f"特殊原料明细（{month_label}月）")
        write_export_sheet(writer, "原料规格", material_specs, title="原料规格映射")

        style_summary_sheet(writer.book["腿肉"], header_row=3)
        style_summary_sheet(writer.book["胸肉"], header_row=3)
        style_summary_sheet(writer.book["其他"], header_row=3)
        style_summary_sheet(writer.book["特殊"], header_row=3)


        visible_sheet_names = {
            "Sheet1",
            "腿肉",
            "胸肉",
            "其他",
            "特殊",
            "特殊核对",
            f"腿肉占比-{month_label}",
            f"胸肉占比-{month_label}",
            f"其他占比-{month_label}",
            f"腿肉分工厂-{baseline_label}",
            f"胸肉分工厂-{baseline_label}",
            f"其他分工厂-{baseline_label}",
        }
        for ws in writer.book.worksheets:
            ws.sheet_state = "visible" if ws.title in visible_sheet_names else "hidden"
        if "Sheet1" in writer.book.sheetnames:
            writer.book.active = writer.book.sheetnames.index("Sheet1")


def _input_name(source):
    if hasattr(source, "name"):
        return str(source.name)
    return Path(str(source)).name


def _display_baseline_label(q_files, quarter_label: str) -> str:
    names = " ".join(_input_name(f) for f in q_files)
    if "25Q2-Q4" in names or "Q2-Q4" in names or "25年" in names:
        return "2025年4—12月" if "Q2-Q4" in names else "25年"
    return quarter_label


def _month_text(month_label: str) -> str:
    # Labels may come from either the period selector (``2026年1—8``) or
    # workbook metadata (already ending in ``月``).  Do not append a second
    # suffix, which produced the visibly incorrect ``...月月`` labels in
    # exported comparison sheets.
    text = str(month_label or "").strip()
    return text if text.endswith("月") else f"{text}月"


def _comparison_period_text(value: str, *, baseline: bool = False) -> str:
    """Preserve the caller's period wording for a reusable model.

    The calculation model accepts arbitrary month and baseline periods.  Do
    not rewrite them to the 2026/Q2-Q4 labels from one reference workbook.
    ``baseline`` is retained for API compatibility with existing exporters.
    """
    return str(value or "").strip()


def _safe_float(value) -> float:
    num = to_num(value)
    return float(num) if num is not None else 0.0


def _display_total_cost_as_market(row: dict, market_col: str) -> float:
    market_value = to_num((row or {}).get(market_col))
    if market_value is not None:
        return float(market_value)
    return _safe_float((row or {}).get("半成品总成本"))


def _clear_range(ws, min_row: int, max_row: int, min_col: int, max_col: int):
    max_row = min(max_row, ws.max_row)
    max_col = min(max_col, ws.max_column)
    for r in range(min_row, max_row + 1):
        for c in range(min_col, max_col + 1):
            cell = ws.cell(r, c)
            if isinstance(cell, MergedCell):
                continue
            cell.value = None


def _set_cell(ws, coord: str, value):
    if not isinstance(ws[coord], MergedCell):
        ws[coord] = value


def _norm_header_key(value) -> str:
    return str(value or "").strip().replace(" ", "").lower()


def _sort_plants(df: pd.DataFrame, order: list[str]) -> pd.DataFrame:
    if df.empty or "工厂" not in df.columns:
        return df
    rank = {name: idx for idx, name in enumerate(order)}
    out = df.copy()
    out["_rank"] = out["工厂"].map(lambda x: rank.get(str(x), len(rank)))
    out = out.sort_values(by=["_rank"], kind="stable").drop(columns="_rank")
    return out


def _build_kind_detail_df(audit_df: pd.DataFrame, month_label: str, quarter_label: str):
    month_qty_col = f"{month_label}月产量"
    q_qty_col = f"{quarter_label}月均产量"
    market_col = "行情差异" if "行情差异" in audit_df.columns else "行情影响"
    if audit_df.empty:
        columns = [
            "工厂",
            "产品族",
            "使用半成品规格",
            "耗用单价",
            month_qty_col,
            q_qty_col,
            "原料采购单价影响",
            "修形利用率影响",
            "损耗率影响",
            "半成品原料成本",
            "修形人工成本影响",
            "半成品总成本",
            market_col,
            "综合影响",
        ]
        return pd.DataFrame(columns=columns), market_col

    detail = audit_df.copy()
    detail = detail[detail["是否纳入综合影响"].astype(str).str.strip() == "是"].copy()
    numeric_cols = [
        "耗用单价",
        "原料采购单价影响",
        "修形利用率影响",
        "损耗率影响",
        "修形人工成本影响",
        "综合影响",
        month_qty_col,
        q_qty_col,
        market_col,
    ]
    for col in numeric_cols:
        if col in detail.columns:
            detail[col] = pd.to_numeric(detail[col], errors="coerce").fillna(0.0)
    detail["半成品原料成本"] = (
        detail["原料采购单价影响"].fillna(0.0)
        + detail["修形利用率影响"].fillna(0.0)
        + detail["损耗率影响"].fillna(0.0)
    )
    detail["半成品总成本"] = detail["半成品原料成本"] + detail["修形人工成本影响"].fillna(0.0)
    cols = [
        "工厂",
        "产品族",
        "使用半成品规格",
        "耗用单价",
        month_qty_col,
        q_qty_col,
        "原料采购单价影响",
        "修形利用率影响",
        "损耗率影响",
        "半成品原料成本",
        "修形人工成本影响",
        "半成品总成本",
        market_col,
        "综合影响",
    ]
    if "是否纳入产量合计" in detail.columns:
        cols.append("是否纳入产量合计")
    detail = detail.reindex(columns=cols)
    if not detail.empty:
        detail["_impact_abs"] = detail["综合影响"].abs()
        detail = detail.sort_values(
            by=["工厂", month_qty_col, "_impact_abs"],
            ascending=[True, False, False],
            kind="stable",
        ).drop(columns="_impact_abs")
    return detail, market_col


def _build_grouped_kind_summary(detail_df: pd.DataFrame, month_label: str, quarter_label: str, market_col: str):
    month_qty_col = f"{month_label}月产量"
    q_qty_col = f"{quarter_label}月均产量"
    if detail_df.empty:
        return pd.DataFrame(
            columns=[
                "产品族",
                "使用半成品规格",
                "原料采购单价影响",
                "修形利用率影响",
                "损耗率影响",
                "修形人工成本影响",
                "半成品总成本",
                market_col,
                month_qty_col,
                q_qty_col,
            ]
        )
    detail_df = detail_df.copy()
    if "是否纳入产量合计" in detail_df.columns:
        detail_df.loc[detail_df["是否纳入产量合计"] == "否", [month_qty_col, q_qty_col]] = 0.0
    grouped = (
        detail_df.groupby(["产品族", "使用半成品规格"], as_index=False, dropna=False)[
            [
                "原料采购单价影响",
                "修形利用率影响",
                "损耗率影响",
                "修形人工成本影响",
                "半成品总成本",
                market_col,
                month_qty_col,
                q_qty_col,
            ]
        ]
        .sum()
    )
    grouped["_sort"] = grouped["半成品总成本"].abs()
    grouped = grouped.sort_values(by=["_sort", month_qty_col], ascending=[False, False], kind="stable").drop(
        columns="_sort"
    )
    return grouped.reset_index(drop=True)


def _build_part_detail_df(records, *, source_key="month_part_rows", kind=None, material_spec_profile=None):
    rows = []
    spec_group_fn = _spec_group_fn_for_kind(kind) if kind else None
    for rec in records:
        plant = rec.get("plant", "")
        code_to_spec = rec.get("code_to_spec") or {}
        for part in rec.get(source_key) or []:
            raw_code = norm_code(part.get("原料号"))
            qty = _safe_float(part.get("数量"))
            if not raw_code or qty <= 0:
                continue
            raw_desc = str(part.get("原料描述") or "").strip()
            spec_text = str(code_to_spec.get(raw_code, "") or "").strip()
            if spec_group_fn:
                resolved_spec = _resolve_spec_bucket(
                    kind,
                    raw_code,
                    spec_text,
                    raw_desc,
                    spec_group_fn,
                    material_spec_profile,
                )
                spec_text = resolved_spec or spec_text
            rows.append(
                {
                    "工厂": plant,
                    "原料号": raw_code,
                    "原料描述": raw_desc,
                    "数量": qty,
                    "鲜冻": str(part.get("鲜冻") or "").strip(),
                    "规格": spec_text,
                }
            )
    if not rows:
        return pd.DataFrame(columns=["工厂", "原料号", "原料描述", "数量", "鲜冻", "规格"])
    out = pd.DataFrame(rows)
    out = out.sort_values(by=["工厂", "数量"], ascending=[True, False], kind="stable").reset_index(drop=True)
    return out


def _base_spec_text(spec_text: str) -> str:
    spec = str(spec_text or "").strip()
    if not spec:
        return ""
    return spec.split("/", 1)[0].strip()


def _reference_spec_key(value) -> str:
    text = "" if value is None else unicodedata.normalize("NFKC", str(value)).strip()
    if text.lower() in ("", "0", "nan", "none", "#n/a"):
        return ""
    text = text.replace("自修行", "自修形").replace("：", ":")
    return re.sub(r"\s+", "", text)


def _load_reference_impact_profile(source):
    if source is None:
        return {"lookup": {}, "warnings": []}

    if hasattr(source, "getvalue"):
        workbook_source = io.BytesIO(source.getvalue())
    else:
        workbook_source = source
    wb = load_workbook(workbook_source, read_only=True, data_only=True)
    lookup = {}
    warnings = []
    supported_kinds = ("腿肉", "胸肉", "其他", "特殊")
    valid_plants = set(PLANT_CODE_MAP.values())

    for kind in supported_kinds:
        if kind not in wb.sheetnames:
            continue
        ws = wb[kind]
        for row_idx in range(5, ws.max_row + 1):
            plant = normalize_plant_code(ws.cell(row_idx, 1).value)
            if plant not in valid_plants:
                continue
            family = _norm_text(ws.cell(row_idx, 2).value)
            spec = _norm_text(ws.cell(row_idx, 3).value)
            spec_key = _reference_spec_key(spec)
            if not spec_key and family == "全翅分割":
                spec_key = "__group__:全翅分割"
            if not spec_key:
                continue

            purchase = to_num(ws.cell(row_idx, 6).value)
            utilization = to_num(ws.cell(row_idx, 7).value)
            loss = to_num(ws.cell(row_idx, 8).value)
            labor = to_num(ws.cell(row_idx, 10).value)
            total = to_num(ws.cell(row_idx, 11).value)
            metrics = (purchase, utilization, loss, labor, total)
            month_qty = to_num(ws.cell(row_idx, 4).value) or 0.0
            if any(value is None for value in metrics):
                if month_qty > 0:
                    warnings.append(f"{kind}!{row_idx}: {plant}/{family or spec} 缺少有效影响分项")
                continue
            payload = {
                "产品族": family,
                "使用半成品规格": spec if not spec_key.startswith("__group__:") else "全翅分割（组级汇总）",
                "行类型": "对半成品成本的影响",
                "影响口径": "总成本",
                "修形前原料综合耗用单价": purchase,
                "修形利用率": utilization,
                "损耗率": loss,
                "半成品原料成本": purchase + utilization + loss,
                "半成品修形人工成本": labor,
                "半成品总成本": total,
                "行情影响": to_num(ws.cell(row_idx, 13).value),
                "权威本月产量": month_qty,
                "权威基期产量": to_num(ws.cell(row_idx, 5).value) or 0.0,
                "校准来源": f"{kind}!{row_idx}",
                "组级记录": spec_key.startswith("__group__:"),
            }
            if not _impact_row_reconciles(payload):
                warnings.append(f"{kind}!{row_idx}: {plant}/{family or spec} 分项与总成本不平")
                continue
            key = (kind, plant, spec_key)
            if key in lookup:
                warnings.append(f"{kind}!{row_idx}: {plant}/{spec or family} 存在重复校准键")
                continue
            lookup[key] = payload
            embedded_material = re.search(r"(?<!\d)(39\d{6})(?!\d)", spec)
            if embedded_material:
                lookup[(kind, plant, f"__mat__:{embedded_material.group(1)}")] = payload
    wb.close()
    return {"lookup": lookup, "warnings": warnings}


def _reference_impact_map_for_rows(material_spec_profile, kind: str, plant: str, rows):
    profile = (material_spec_profile or {}).get("reference_impacts") or {}
    lookup = profile.get("lookup") or {}
    out = {}
    for source_row in rows or []:
        mat = norm_code(source_row.get("修行后原料"))
        if not mat or mat in out:
            continue
        spec_key = _reference_spec_key(source_row.get("使用半成品规格"))
        if mat == "全翅分割":
            spec_key = "__group__:全翅分割"
        normalized_plant = normalize_plant_code(plant)
        payload = lookup.get((kind, normalized_plant, f"__mat__:{mat}"))
        if payload is None:
            payload = lookup.get((kind, normalized_plant, spec_key))
        if payload is None:
            continue
        impact = dict(payload)
        impact["修行后原料"] = mat
        if mat == "全翅分割":
            impact["组级记录"] = True
        out[mat] = impact
    return out


def _attach_reference_impacts(record: dict, material_spec_profile, kind: str):
    rows = list(record.get("month_tsc_rows") or []) + list(record.get("q_tsc_rows") or [])
    impact_map = _reference_impact_map_for_rows(
        material_spec_profile,
        kind,
        record.get("plant", ""),
        rows,
    )
    record["reference_impact_map"] = impact_map
    record.pop("authoritative_impact_map", None)
    record.pop("reference_period_qty_zero", None)
    family_map = dict(record.get("product_family_map") or {})
    for mat, impact in impact_map.items():
        family = _norm_text(impact.get("产品族"))
        if family:
            family_map[mat] = family
    record["product_family_map"] = family_map
    return record


def _normalize_material_spec_label(kind: str, spec_text: str) -> str:
    spec = str(spec_text or "").strip()
    if kind == "胸肉" and _norm_header_key(spec) == "260g":
        return "260g以上"
    return spec


def _load_material_spec_profile(source):
    if source is None:
        return None

    stream = io.BytesIO(source.getvalue()) if hasattr(source, "getvalue") else source
    xls = pd.ExcelFile(stream)
    sheet_name = "原料规格" if "原料规格" in xls.sheet_names else xls.sheet_names[-1]
    df = xls.parse(sheet_name)
    if df is None or df.empty:
        raise ValueError("上传的原料规格文件没有可用数据。")

    cols = list(df.columns)

    def pick_col(*names, fallback=None):
        for n in names:
            for c in cols:
                if str(c).strip() == n:
                    return c
        if fallback is not None and 0 <= fallback < len(cols):
            return cols[fallback]
        return None

    c_kind = pick_col("分类", fallback=0)
    c_code = pick_col("物料号", fallback=1)
    c_desc = pick_col("原料描述", fallback=2)
    c_spec = pick_col("规格", fallback=3)

    rows = []
    supported_kinds = ("腿肉", "胸肉", "其他")
    headers = {kind: [] for kind in supported_kinds}
    lookup = {kind: {} for kind in supported_kinds}
    for _, row in df.iterrows():
        kind = str(row.get(c_kind) or "").strip()
        if kind not in supported_kinds:
            continue
        raw_code = norm_code(row.get(c_code))
        spec = _normalize_material_spec_label(kind, row.get(c_spec))
        if not raw_code or not spec:
            continue
        desc = "" if c_desc is None or pd.isna(row.get(c_desc)) else str(row.get(c_desc)).strip()
        if raw_code not in lookup[kind]:
            lookup[kind][raw_code] = spec
        if spec not in headers[kind]:
            headers[kind].append(spec)
        rows.append({"分类": kind, "物料号": raw_code, "原料描述": desc, "规格": spec})

    if not rows:
        raise ValueError("上传的原料规格文件未识别到腿肉、胸肉或其他物料规格。")

    clean_df = pd.DataFrame(rows).drop_duplicates(subset=["分类", "物料号"], keep="first")
    clean_df = clean_df.sort_values(by=["分类", "物料号"], kind="stable").reset_index(drop=True)
    return {
        "df": clean_df,
        "lookup": lookup,
        "headers": headers,
        "reference_impacts": _load_reference_impact_profile(source),
    }


def _load_leg_reference_baseline_ratios(source):
    """Read the standard workbook's displayed aggregate baseline ratios.

    These values are audit controls only.  Some historical standard workbooks
    obtain them from an external linked workbook, so they must never replace
    ratios rebuilt from the uploaded Q source files.
    """
    if source is None:
        return {}
    wb = _load_workbook_cached(source, data_only=True)
    sheet_name = next((name for name in wb.sheetnames if "腿肉分工厂" in str(name)), None)
    if sheet_name is None:
        return {}
    ws = wb[sheet_name]
    known_headers = set(_spec_headers_for_kind("腿肉"))
    for row_idx in range(1, ws.max_row + 1):
        for col_idx in range(1, max(1, ws.max_column - 1)):
            if str(ws.cell(row_idx, col_idx).value or "").strip() != "合计":
                continue
            period_text = str(ws.cell(row_idx, col_idx + 1).value or "").strip().upper()
            if "Q" not in period_text:
                continue
            out = {}
            # The standard workbook has a separate baseline comparison block
            # whose headers are several rows above the aggregate row.  Only
            # accept recognized specification labels so numeric cells from the
            # intervening factory rows cannot become fake headers.
            for value_col in range(col_idx + 2, ws.max_column + 1):
                header = ""
                for header_row in range(row_idx - 1, 0, -1):
                    candidate = str(ws.cell(header_row, value_col).value or "").strip()
                    if candidate in known_headers:
                        header = candidate
                        break
                value = to_num(ws.cell(row_idx, value_col).value)
                if header and value is not None:
                    out[header] = float(value)
            if out:
                out["期间"] = period_text
                out["来源"] = f"{sheet_name}!{ws.cell(row_idx, col_idx).coordinate}"
                return out
    return {}


def _load_leg_reference_quantity_rows(source):
    """Read current-period leg quantity detail from the standard workbook."""
    if source is None:
        return []
    stream = io.BytesIO(source.getvalue()) if hasattr(source, "getvalue") else source
    wb = load_workbook(stream, read_only=True, data_only=True)
    sheet_name = next((name for name in wb.sheetnames if "腿肉占比" in str(name)), None)
    if sheet_name is None:
        return []
    ws = wb[sheet_name]
    rows = []
    plants = set(_plant_slots_for_kind("腿肉"))
    for row_idx in range(1, ws.max_row + 1):
        plant = normalize_plant_code(ws.cell(row_idx, 2).value)
        raw_code = norm_code(ws.cell(row_idx, 3).value)
        qty = to_num(ws.cell(row_idx, 5).value)
        if plant not in plants or not raw_code or qty is None:
            continue
        raw_desc = str(ws.cell(row_idx, 4).value or "").strip()
        standard_spec = _normalize_material_spec_label("腿肉", ws.cell(row_idx, 8).value)
        rows.append({
            "工厂": plant,
            "物料号": raw_code,
            "原料描述": raw_desc,
            "标准规格": standard_spec,
            "标准数量": float(qty),
        })
    return rows


def _load_leg_reference_current_amounts(source):
    if source is None:
        return {}

    stream = io.BytesIO(source.getvalue()) if hasattr(source, "getvalue") else source
    wb = load_workbook(stream, read_only=True, data_only=True)
    sheet_names = [
        name for name in wb.sheetnames
        if str(name).startswith("腿肉分工厂-") and "底表" not in str(name)
    ]
    if not sheet_names:
        return {}

    ws = wb[sheet_names[0]]
    header_row = None
    header_by_col = {}
    for row_idx in range(1, min(ws.max_row, 20) + 1):
        current = {
            col_idx: str(ws.cell(row_idx, col_idx).value).strip()
            for col_idx in range(1, ws.max_column + 1)
            if ws.cell(row_idx, col_idx).value is not None
        }
        normalized = {_norm_header_key(value) for value in current.values()}
        if "工厂" in normalized and "合计" in normalized:
            header_row = row_idx
            header_by_col = current
            break
    if header_row is None:
        return {}

    plant_col = next(
        (col for col, value in header_by_col.items() if _norm_header_key(value) == "工厂"),
        None,
    )
    if plant_col is None:
        return {}

    amounts = {}
    for row_idx in range(header_row + 1, ws.max_row + 1):
        plant = str(ws.cell(row_idx, plant_col).value or "").strip().upper()
        if plant not in LEG_REFERENCE_CURRENT_PLANTS:
            continue
        values = defaultdict(float)
        for col_idx, raw_header in header_by_col.items():
            header = _leg_spec_group(str(raw_header or ""), "")
            if header:
                values[header] += _safe_float(ws.cell(row_idx, col_idx).value)
        if values:
            amounts[plant] = dict(values)
    return amounts



def _filter_parts_by_material_spec(kind: str, parts, material_spec_profile=None):
    parts = list(parts or [])
    if kind == "其他":
        allowed_mats = {norm_code(part.get("修行后原料")) for part in parts if norm_code(part.get("修行后原料"))}
        return parts, allowed_mats

    if not material_spec_profile:
        allowed_mats = {norm_code(part.get("修行后原料")) for part in parts if norm_code(part.get("修行后原料"))}
        return parts, allowed_mats

    # 规则：
    # 1) 白名单匹配对象是“展开后的原料号”，不是半成品号；
    # 2) 命中白名单的原料行保留，未命中的原料行过滤；
    # 3) 同一半成品下面只要命中任意 1 个白名单原料号，该半成品就允许纳入后续综合影响汇总。
    kind_lookup = (material_spec_profile.get("lookup") or {}).get(kind) or {}
    allowed_raw_codes = {norm_code(code) for code in kind_lookup.keys() if norm_code(code)}

    filtered = []
    matched_mats = set()
    for part in parts:
        raw_code = norm_code(part.get("原料号"))
        raw_desc = str(part.get("原料描述") or "")
        # The standard ratio sheets aggregate valid source material rows, not
        # only rows already present in the mapping workbook.  Keep an unmapped
        # fresh/frozen leg or breast raw material when its description clearly
        # identifies the category.  This repairs the recurring omission of
        # 110g fresh leg material 31001941 and small-breast material 31001647
        # without re-introducing excluded DF/无抗/德克士 items.
        desc_key = _norm_header_key(raw_desc)
        excluded_marker = any(marker in desc_key for marker in ("df", "无抗", "德克士", "东方甄选"))
        fallback_valid = False
        if raw_code not in allowed_raw_codes and not excluded_marker:
            if kind == "腿肉":
                fallback_valid = bool(_leg_spec_group("", raw_desc))
            elif kind == "胸肉":
                fallback_valid = "胸" in raw_desc and any(token in raw_desc for token in ("鲜品", "冻品"))
        if raw_code not in allowed_raw_codes and not fallback_valid:
            continue
        filtered.append(part)
        mat = norm_code(part.get("修行后原料"))
        if mat:
            matched_mats.add(mat)

    return filtered, matched_mats

def _load_market_price_profile(source, period=None, require_period=False):
    if source is None:
        return {"df": pd.DataFrame(columns=MARKET_PRICE_TEMPLATE_COLUMNS), "lookup": {}}

    stream = io.BytesIO(source.getvalue()) if hasattr(source, "getvalue") else source
    xls = pd.ExcelFile(stream)
    sheet_name = MARKET_PRICE_TEMPLATE_SHEET if MARKET_PRICE_TEMPLATE_SHEET in xls.sheet_names else xls.sheet_names[0]
    df = xls.parse(sheet_name)
    if df is None or df.empty:
        return {"df": pd.DataFrame(columns=MARKET_PRICE_TEMPLATE_COLUMNS), "lookup": {}}

    cols = list(df.columns)

    def pick_col(*names, fallback=None):
        for name in names:
            c = find_col(cols, name)
            if c is not None:
                return c
        if fallback is not None and 0 <= fallback < len(cols):
            return cols[fallback]
        return None

    df = filter_period_rows(df, period, require_period)
    c_plant = pick_col("工厂", fallback=0)
    c_kind = pick_col("分类", fallback=1)
    c_scope = pick_col("适用范围", "价格类型")
    c_current = pick_col("当前行情价", "当前价格", "当前价", fallback=4 if c_scope is not None else 2)
    c_previous = pick_col("基期行情价", "基期价格", "基期价", fallback=3)
    key_columns = [c for c in (c_plant, c_kind, c_scope) if c is not None]
    if key_columns and df.duplicated(key_columns).any():
        raise ValueError("行情表存在同厂同分类同适用范围的重复价格")

    rows = []
    lookup = {}
    for _, row in df.iterrows():
        plant_raw = row.get(c_plant) if c_plant is not None else ""
        plant = "" if pd.isna(plant_raw) else normalize_plant_code(plant_raw)
        kind_raw = row.get(c_kind) if c_kind is not None else ""
        kind = "" if pd.isna(kind_raw) else str(kind_raw).strip()
        if kind not in ("腿肉", "胸肉", "其他") or not plant:
            continue
        scope_raw = row.get(c_scope) if c_scope is not None else "普通"
        scope = "特殊" if not pd.isna(scope_raw) and str(scope_raw).strip() == "特殊" else "普通"
        current_pre = to_num(row.get(c_current)) if c_current is not None else None
        previous_pre = to_num(row.get(c_previous)) if c_previous is not None else None
        if current_pre is None and previous_pre is None:
            continue
        payload = {"current_pre": current_pre, "previous_pre": previous_pre, "适用范围": scope}
        if (plant, kind, scope) in lookup:
            raise ValueError(f"行情表同期间重复价格：{plant}/{kind}/{scope}")
        lookup[(plant, kind, scope)] = payload
        rows.append(
            {
                "工厂": plant,
                "分类": kind,
                "适用范围": scope,
                "基期行情价": previous_pre,
                "当前行情价": current_pre,
            }
        )

    clean_df = pd.DataFrame(rows, columns=MARKET_PRICE_TEMPLATE_COLUMNS)
    if not clean_df.empty:
        clean_df = clean_df.drop_duplicates(subset=["工厂", "分类", "适用范围"], keep="last").reset_index(drop=True)
    return {"df": clean_df, "lookup": lookup}


def _parse_factory_comparison_part_rows(ws):
    header = {
        _norm_header_key(cell.value): cell.column
        for cell in next(ws.iter_rows(min_row=1, max_row=1))
        if _norm_header_key(cell.value)
    }
    required = ("物料号", "原料号", "原料描述", "实际数量")
    if any(name not in header for name in required):
        return []

    rows = []
    current_mat = ""
    max_col = max(header[name] for name in required)
    for values in ws.iter_rows(min_row=2, max_col=max_col, values_only=True):
        mat = norm_code(values[header["物料号"] - 1])
        if mat:
            current_mat = mat
        raw_code = norm_code(values[header["原料号"] - 1])
        raw_desc_value = values[header["原料描述"] - 1]
        raw_desc = "" if raw_desc_value is None else str(raw_desc_value).strip()
        qty = to_num(values[header["实际数量"] - 1])
        if not current_mat or not raw_code or qty is None or qty <= 0:
            continue
        rows.append(
            {
                "修行后原料": current_mat,
                "原料号": raw_code,
                "原料描述": raw_desc,
                "数量": qty,
                "鲜冻": "冻品" if "冻品" in raw_desc else ("鲜品" if "鲜品" in raw_desc else ""),
                "辅助": None,
            }
        )
    return rows


def _load_factory_material_comparison_profile(source, *, include_part_rows=True):
    if source is None:
        raise ValueError("请上传各厂原料比较表。")

    stream = io.BytesIO(source.getvalue()) if hasattr(source, "getvalue") else source
    wb = load_workbook(stream, read_only=True, data_only=True)

    exact_sheet_name = next((name for name in wb.sheetnames if str(name).strip() == "汇总"), None)
    if exact_sheet_name is None:
        raise ValueError("各厂原料比较表中未找到名称完全等于“汇总”的工作表。")

    ws = wb[exact_sheet_name]
    required_cells = {
        "C21": "raw_quantity_impact",
        "D21": "palm_quantity_impact",
        "E21": "non_palm_quantity_impact",
        "I21": "palm_purchase_performance",
        "J21": "non_palm_purchase_performance",
    }
    values = {}
    invalid_cells = []
    for coord, key in required_cells.items():
        value = to_num(ws[coord].value)
        if value is None:
            invalid_cells.append(coord)
        else:
            values[key] = float(value)
    if invalid_cells:
        locations = "、".join(f"汇总!{coord}" for coord in invalid_cells)
        raise ValueError(f"各厂原料比较表缺少有效数值：{locations}。请上传最新模板的原料比较表。")

    part_rows_by_plant = {}
    if include_part_rows:
        for sheet_name, plant in FACTORY_COMPARISON_DETAIL_SHEETS.items():
            if sheet_name not in wb.sheetnames:
                continue
            rows = _parse_factory_comparison_part_rows(wb[sheet_name])
            if rows:
                part_rows_by_plant[plant] = rows

    return {
        "sheet_name": ws.title,
        **values,
        "part_rows_by_plant": part_rows_by_plant,
        "warnings": [],
    }


def _source_bytes(source):
    """Return an uploaded workbook or path as bytes without changing its cursor."""
    if hasattr(source, "getvalue"):
        return source.getvalue()
    if hasattr(source, "read"):
        position = source.tell() if hasattr(source, "tell") else None
        if hasattr(source, "seek"):
            source.seek(0)
        data = source.read()
        if position is not None and hasattr(source, "seek"):
            source.seek(position)
        return data
    return Path(str(source)).read_bytes()


class _FreshComparisonView:
    """Read legacy coordinates by business keys when the exporter uses tidy tables.

    The reference workbook supplies only row identities, never result amounts.
    No compatibility cells are added to the exported workbook.
    """
    def __init__(self, workbook, reference=None):
        self.workbook = workbook
        self.reference = reference
        self.tables = {}
        for name in ("腿肉", "胸肉", "其他", "特殊"):
            ws = workbook[name]
            if ws['A3'].value not in ('工厂', '产品族'):
                continue
            headers = [c.value for c in ws[3]]
            self.tables[name] = [dict(zip(headers, row)) for row in ws.iter_rows(min_row=4, values_only=True)
                                 if row[0] not in (None, '合计', '影响')]

    def value(self, sheet, coord):
        from openpyxl.utils.cell import coordinate_from_string
        if sheet not in ("腿肉", "胸肉", "其他", "特殊"):
            raise ValueError(f"不支持的鲜冻品结果页：{sheet}")
        col, row = coordinate_from_string(coord.replace('$', '').upper())
        index = column_index_from_string(col)
        if sheet not in self.tables or index < 43:
            cell = self.workbook[sheet][coord.replace('$', '')]
            if cell.data_type == 'e' or cell.value is None:
                raise ValueError(f"鲜冻品结果缺少已计算值或存在错误：{sheet}!{coord}")
            return cell.value
        if self.reference is None:
            raise ValueError("旧版外部地址回填需要原鲜冻品规格工作簿，以核对工厂及特殊产品族行位置。")
        ws = self.reference[sheet]
        if index == 43:
            return ws.cell(row, index).value
        if sheet == '特殊' and index == 44:
            return ws.cell(row, index).value
        # AQ is the plant key; special's AR is its product-family key.
        key = ws.cell(row, 44 if sheet == '特殊' else 43).value
        if row == 2:
            return ws.cell(row, index).value
        metric_offset = index - (45 if sheet == '特殊' else 44)
        metrics = ['原料采购单价影响', '行情差异', '扣除行情后采购绩效',
                   '修形利用率影响', '损耗率影响', '修形人工成本影响', '综合影响']
        if not 0 <= metric_offset < len(metrics):
            raise ValueError(f"未支持的旧版结果字段：{sheet}!{coord}")
        metric = metrics[metric_offset]
        key_field = '产品族' if sheet == '特殊' else '工厂'
        if sheet == '特殊' and isinstance(key, str):
            key = key.replace('无抗', '可溯源')
        matches = [item for item in self.tables[sheet] if str(item[key_field]).casefold() == str(key).casefold()]
        # Exported excluded special rows are deliberately blank; valid family totals
        # remain authoritative, matching build_special_product_family_summary.
        values = [item.get(metric, item.get('行情影响') if metric == '行情差异' else None) for item in matches]
        values = [v for v in values if v is not None]
        if not values:
            # A missing summary row is zero only when the generated audit proves
            # there are no included contributions for that known source key.
            audit_name = sheet + '核对'
            if audit_name in self.workbook and key not in (None, '#N/A', '合计', '影响'):
                audit = self.workbook[audit_name]
                headers = [c.value for c in audit[3]]
                if key_field in headers and '是否纳入综合影响' in headers:
                    records = [dict(zip(headers, r)) for r in audit.iter_rows(min_row=4, values_only=True)]
                    included = [r for r in records if str(r.get(key_field)).replace('无抗', '可溯源') == str(key)
                                and r.get('是否纳入综合影响') == '是']
                    if not included and (sheet == '特殊' or key in PLANT_CODE_MAP.values()):
                        return 0.0
            raise ValueError(f"鲜冻品结果找不到有效结果：{sheet} / {key} / {metric}")
        if len(values) != 1:
            raise ValueError(f"鲜冻品结果键重复：{sheet} / {key} / {metric}")
        return values[0]

    def lookup_factory_metric(self, sheet, key, column_index):
        """Resolve old factory VLOOKUP columns against the current keyed summary."""
        if sheet not in self.tables or sheet == "特殊":
            return None
        metrics = ['原料采购单价影响', '行情差异', '扣除行情后采购绩效',
                   '修形利用率影响', '损耗率影响', '修形人工成本影响', '综合影响']
        if not 2 <= column_index <= len(metrics) + 1:
            raise ValueError('VLOOKUP 列索引越界')
        matches = [item for item in self.tables[sheet]
                   if str(item['工厂']).casefold() == str(key).casefold()]
        if not matches:
            audit_name = sheet + '核对'
            if audit_name in self.workbook and key in PLANT_CODE_MAP.values():
                audit = self.workbook[audit_name]
                headers = [cell.value for cell in audit[3]]
                if '工厂' in headers and '是否纳入综合影响' in headers:
                    included = any(
                        str(row[headers.index('工厂')]).casefold() == str(key).casefold()
                        and row[headers.index('是否纳入综合影响')] == '是'
                        for row in audit.iter_rows(min_row=4, values_only=True)
                        if row[headers.index('工厂')] is not None
                    )
                    if not included:
                        return 0.0
            raise ValueError(f'鲜冻品结果找不到工厂：{sheet} / {key}')
        if len(matches) != 1:
            raise ValueError(f'鲜冻品结果工厂重复：{sheet} / {key}')
        metric = metrics[column_index - 2]
        value = matches[0].get(metric, matches[0].get('行情影响') if metric == '行情差异' else None)
        if value is None or (isinstance(value, str) and value.startswith('#')):
            raise ValueError(f'鲜冻品结果缺少有效指标：{sheet} / {key} / {metric}')
        return value

    def sum_special_factory_metric(self, plant, column_index):
        """SUMIFS over the current special audit, using its factory and inclusion rule."""
        if '特殊核对' not in self.workbook:
            return None
        metrics = ['原料采购单价影响', '行情差异', '扣除行情后采购绩效',
                   '修形利用率影响', '损耗率影响', '修形人工成本影响', '综合影响']
        offset = column_index - 45
        if not 0 <= offset < len(metrics):
            return None
        audit = self.workbook['特殊核对']
        headers = [cell.value for cell in audit[3]]
        required = {'工厂', '是否纳入综合影响', metrics[offset]}
        if not required.issubset(headers):
            raise ValueError(f'特殊核对缺少回填字段：{sorted(required - set(headers))}')
        total = 0.0
        for values in audit.iter_rows(min_row=4, values_only=True):
            item = dict(zip(headers, values))
            if str(item['工厂']).casefold() != str(plant).casefold():
                continue
            if item['是否纳入综合影响'] != '是':
                continue
            value = to_num(item[metrics[offset]])
            if value is None:
                raise ValueError(f'特殊核对有效物料缺少数值：{plant} / {item.get("修行后原料")} / {metrics[offset]}')
            total += value
        return total


def _special_summary_metric_for_label(view, label, metric):
    label = str(label or "").strip()
    family_terms = {
        "无抗": ("可溯源", "无抗"),
        "可溯源": ("可溯源", "无抗"),
        "东方甄选": ("东方甄选",),
        "德克士": ("德克士",),
    }.get(label)
    if family_terms is None:
        return None
    rows = [row for row in view.tables.get("特殊", [])
            if any(term in str(row.get("产品族") or "") for term in family_terms)]
    values = [to_num(row.get(metric)) for row in rows]
    values = [value for value in values if value is not None]
    if not values:
        raise ValueError(f"特殊汇总分类找不到有效结果：{label} / {metric}")
    return sum(values)


def _external_comparison_reference(comparison, target_books, fresh=None):
    """Load cached AQ:AR row keys from the comparison workbook's source link."""
    from openpyxl import Workbook
    from openpyxl.utils.cell import coordinate_from_string

    for index, link in enumerate(comparison._external_links, 1):
        if str(index) not in target_books:
            continue
        external = link.externalBook
        if external is None or external.sheetNames is None or external.sheetDataSet is None:
            continue
        sheet_names = external.sheetNames.sheetName
        cached = Workbook()
        cached.remove(cached.active)
        for name in sheet_names:
            if name in ("腿肉", "胸肉", "其他", "特殊"):
                cached.create_sheet(name)
        for sheet_data in external.sheetDataSet.sheetData:
            if not 0 <= sheet_data.sheetId < len(sheet_names):
                continue
            name = sheet_names[sheet_data.sheetId]
            if name not in cached.sheetnames:
                continue
            ws = cached[name]
            for row in sheet_data.row:
                row_values = {item.r: item for item in row.cell}
                for item in row.cell:
                    col, _ = coordinate_from_string(item.r)
                    if col in ("AQ", "AR"):
                        ws[item.r] = "#N/A" if item.t == "e" else item.v
                # Some Excel links cache the plant but omit the product-family key.
                # Recover that identity only when all four unchanged cost impacts
                # match one current audit record. Cached amounts are never exported.
                if (name == '特殊' and fresh is not None and '特殊核对' in fresh
                        and ws.cell(row.r, 43).value in PLANT_CODE_MAP.values()
                        and ws.cell(row.r, 44).value is None):
                    audit = fresh['特殊核对']
                    headers = [cell.value for cell in audit[3]]
                    fingerprints = [('AS', '原料采购单价影响'), ('AV', '修形利用率影响'),
                                    ('AW', '损耗率影响'), ('AX', '修形人工成本影响')]
                    expected = {metric: to_num(row_values[f'{col}{row.r}'].v)
                                for col, metric in fingerprints if f'{col}{row.r}' in row_values}
                    if len(expected) == len(fingerprints) and all(v is not None for v in expected.values()):
                        matches = []
                        for values in audit.iter_rows(min_row=4, values_only=True):
                            item = dict(zip(headers, values))
                            if item.get('工厂') != ws.cell(row.r, 43).value:
                                continue
                            if all(to_num(item.get(metric)) is not None
                                   and math.isclose(to_num(item[metric]), value, rel_tol=1e-10, abs_tol=1e-9)
                                   for metric, value in expected.items()):
                                matches.append(item.get('产品族'))
                        if len(matches) == 1 and matches[0]:
                            ws.cell(row.r, 44).value = matches[0]
        if all(name in cached.sheetnames for name in ("腿肉", "胸肉", "其他", "特殊")):
            return cached
        cached.close()
    return None


def _eval_external_formula(formula, fresh_wb, reference_wb=None, target_books=None):
    """Evaluate the supported external formulas; reject missing/error results."""
    from openpyxl.formula import Tokenizer
    from openpyxl.utils.cell import range_boundaries
    view = fresh_wb if isinstance(fresh_wb, _FreshComparisonView) else _FreshComparisonView(fresh_wb, reference_wb)
    tokens = [t for t in Tokenizer(formula).items if t.type != 'WHITE-SPACE']
    pos = 0

    class Range:
        def __init__(self, token):
            ref = token.rsplit('!', 1)
            if len(ref) != 2:
                raise ValueError(f"仅支持鲜冻品外部引用：{token}")
            source = ref[0].strip("'").replace("''", "'")
            match = re.fullmatch(r'.*\[([^]]+)\]([^!]+)', source)
            if not match or (target_books is not None and match[1] not in target_books):
                raise ValueError(f"不能在同一公式中混用非目标外部链接：{token}")
            self.sheet = match[2]
            self.bounds = range_boundaries(ref[1].upper())
            if any(v is None for v in self.bounds):
                raise ValueError(f"回填范围必须是有限单元格区域：{token}")

        def values(self):
            a,b,c,d = self.bounds
            return [[view.value(self.sheet, f'{get_column_letter(x)}{y}') for x in range(a,c+1)] for y in range(b,d+1)]

    def scalar(value):
        if isinstance(value, Range):
            rows = value.values()
            if len(rows) != 1 or len(rows[0]) != 1:
                raise ValueError('期望单个外部单元格')
            value = rows[0][0]
        return value

    def number(value):
        value = scalar(value)
        if isinstance(value, bool) or not isinstance(value, (int, float)) or not math.isfinite(value):
            raise ValueError(f'外部结果不是有效数字：{value!r}')
        return value

    def expression():
        nonlocal pos
        value = atom()
        while pos < len(tokens) and tokens[pos].type == 'OPERATOR-INFIX' and tokens[pos].value == '+':
            pos += 1
            value = number(value) + number(atom())
        return value

    def atom():
        nonlocal pos
        if pos >= len(tokens):
            raise ValueError('外部公式不完整')
        token = tokens[pos]
        pos += 1
        if token.type == 'OPERAND':
            if token.subtype == 'RANGE':
                return Range(token.value)
            if token.subtype == 'TEXT':
                return token.value[1:-1].replace('""', '"')
            if token.subtype == 'NUMBER':
                return float(token.value)
            if token.subtype == 'LOGICAL':
                return token.value.upper() == 'TRUE'
        if token.type == 'FUNC' and token.subtype == 'OPEN':
            name = token.value[:-1].upper()
            args = []
            while pos < len(tokens):
                args.append(expression())
                sep = tokens[pos]
                pos += 1
                if sep.type == 'FUNC' and sep.subtype == 'CLOSE':
                    break
                if sep.type != 'SEP' or sep.subtype != 'ARG':
                    raise ValueError(f'不支持的外部公式：{formula}')
            if name == 'VLOOKUP' and len(args) == 4 and args[3] in (False, 0):
                key, table, col, _ = args
                if not isinstance(table, Range) or int(col) != col:
                    raise ValueError('VLOOKUP 参数无效')
                a,b,c,d = table.bounds
                if not 1 <= col <= c-a+1:
                    raise ValueError('VLOOKUP 列索引越界')
                if (isinstance(view, _FreshComparisonView) and table.sheet in view.tables
                        and table.sheet != '特殊' and a == 43):
                    return view.lookup_factory_metric(table.sheet, scalar(key), int(col))
                for row in range(b,d+1):
                    candidate = view.value(table.sheet, f'{get_column_letter(a)}{row}')
                    if str(candidate).casefold() == str(scalar(key)).casefold():
                        return view.value(table.sheet, f'{get_column_letter(a+int(col)-1)}{row}')
                raise ValueError(f'VLOOKUP 未找到工厂：{key}')
            if name == 'SUMIFS' and len(args) == 3:
                amounts, criteria, key = args
                if not isinstance(amounts, Range) or not isinstance(criteria, Range):
                    raise ValueError('SUMIFS 范围无效')
                a,b,c,d = amounts.bounds
                e,f,g,h = criteria.bounds
                if (c-a,d-b) != (g-e,h-f):
                    raise ValueError('SUMIFS 范围大小不一致')
                if (isinstance(view, _FreshComparisonView) and amounts.sheet == criteria.sheet == '特殊'
                        and a == c and e == g == 43 and b == f and d == h):
                    result = view.sum_special_factory_metric(scalar(key), a)
                    if result is not None:
                        return result
                total = 0.0
                for dy in range(d-b+1):
                    for dx in range(c-a+1):
                        criterion = view.value(criteria.sheet, f'{get_column_letter(e+dx)}{f+dy}')
                        if str(criterion).casefold() == str(scalar(key)).casefold():
                            total += number(view.value(amounts.sheet, f'{get_column_letter(a+dx)}{b+dy}'))
                return total
            if name == 'SUM':
                return sum(number(v) for arg in args for row in (arg.values() if isinstance(arg, Range) else [[arg]]) for v in row)
        raise ValueError(f'未支持的鲜冻品外部公式：{formula}')

    result = number(expression())
    if pos != len(tokens):
        raise ValueError(f'未支持的鲜冻品外部公式：{formula}')
    return result


def _summary_formula_caches(ws, replacements, cached_ws):
    """Refresh only local totals depending on replaced values; retain formulas."""
    import ast
    import operator
    from openpyxl.formula import Tokenizer
    from openpyxl.utils.cell import range_boundaries
    formulas = {c.coordinate: c.value for row in ws for c in row
                if c.data_type == 'f' and isinstance(c.value, str) and c.coordinate not in replacements}
    tokens = {coord: [t for t in Tokenizer(f).items if t.type != 'WHITE-SPACE'] for coord, f in formulas.items()}

    def coordinates(ref):
        if '!' in ref:
            name, ref = ref.rsplit('!', 1)
            if name.strip("'") != ws.title:
                return []
        if not re.fullmatch(r'\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?', ref, re.I):
            return []
        a,b,c,d = range_boundaries(ref.upper())
        return [f'{get_column_letter(x)}{y}' for y in range(b,d+1) for x in range(a,c+1)]

    dependencies = {coord: {ref for t in items if t.subtype == 'RANGE' for ref in coordinates(t.value)}
                    for coord, items in tokens.items()}
    affected = set(replacements)
    while True:
        extra = {coord for coord, refs in dependencies.items() if refs & affected} - affected
        if not extra:
            break
        affected.update(extra)
    results = dict(replacements)
    visiting = set()
    ops = {ast.Add: operator.add, ast.Sub: operator.sub, ast.Mult: operator.mul, ast.Div: operator.truediv}

    def numeric(value):
        if value is None:
            return 0.0
        if not isinstance(value, (int, float)) or isinstance(value, bool) or not math.isfinite(value):
            raise ValueError(f'汇总合计引用了非数值：{value!r}')
        return value

    def cell_value(coord):
        if coord in results:
            return results[coord]
        if coord not in affected:
            return cached_ws[coord].value
        if coord in visiting:
            raise ValueError(f'汇总内部循环引用：{coord}')
        visiting.add(coord)
        variables, parts = {}, []
        for t in tokens[coord]:
            if t.subtype == 'RANGE':
                refs = coordinates(t.value)
                if not refs:
                    raise ValueError(f'汇总!{coord} 合计包含不支持的引用：{t.value}')
                key = f'r{len(variables)}'
                values = [cell_value(ref) for ref in refs]
                variables[key] = values if ':' in t.value else values[0]
                parts.append(key)
            elif t.type == 'FUNC':
                if t.subtype == 'OPEN' and t.value.upper() != 'SUM(':
                    raise ValueError(f'汇总!{coord} 合计函数暂不支持：{t.value}')
                parts.append('SUM(' if t.subtype == 'OPEN' else ')')
            elif t.type in ('OPERATOR-INFIX', 'OPERATOR-PREFIX', 'PAREN', 'SEP') or t.subtype == 'NUMBER':
                parts.append(t.value)
            else:
                raise ValueError(f'汇总!{coord} 合计公式暂不支持：{formulas[coord]}')

        def calculate(node):
            if isinstance(node, ast.Expression):
                return calculate(node.body)
            if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)):
                return node.value
            if isinstance(node, ast.Name) and node.id in variables:
                return variables[node.id]
            if isinstance(node, ast.BinOp) and type(node.op) in ops:
                return ops[type(node.op)](numeric(calculate(node.left)), numeric(calculate(node.right)))
            if isinstance(node, ast.UnaryOp) and isinstance(node.op, (ast.UAdd, ast.USub)):
                return numeric(calculate(node.operand)) * (-1 if isinstance(node.op, ast.USub) else 1)
            if isinstance(node, ast.Call) and isinstance(node.func, ast.Name) and node.func.id == 'SUM' and not node.keywords:
                total = 0.0
                for arg in node.args:
                    value = calculate(arg)
                    for item in value if isinstance(value, list) else [value]:
                        if isinstance(item, str) and item.startswith('#'):
                            raise ValueError(f'汇总合计引用错误：{item}')
                        if isinstance(item, (int, float)) and not isinstance(item, bool):
                            total += numeric(item)
                return total
            raise ValueError(f'汇总!{coord} 合计公式暂不支持：{formulas[coord]}')

        results[coord] = numeric(calculate(ast.parse(''.join(parts), mode='eval')))
        visiting.remove(coord)
        return results[coord]

    for coord in affected:
        cell_value(coord)
    return {coord: value for coord, value in results.items() if coord not in replacements}


def _materialize_factory_comparison(source, fresh_bytes, period, reference_source=None):
    """Patch only target cells in 汇总's XML; preserve all other ZIP parts."""
    import posixpath
    import zipfile
    import xml.etree.ElementTree as ET
    from urllib.parse import unquote
    from openpyxl.formula import Tokenizer
    source_bytes = _source_bytes(source)
    comparison = load_workbook(io.BytesIO(source_bytes), keep_links=True, data_only=False)
    fresh = load_workbook(io.BytesIO(fresh_bytes), keep_links=False, data_only=True)
    reference = load_workbook(io.BytesIO(_source_bytes(reference_source)), keep_links=False, data_only=True) if reference_source is not None else None
    cached_reference = None
    try:
        if '汇总' not in comparison:
            raise ValueError('各厂原料比较表中未找到“汇总”工作表。')
        books = {str(i) for i, link in enumerate(comparison._external_links, 1)
                 if '鲜冻品占比' in unquote(link.file_link.Target)}
        cached_reference = _external_comparison_reference(comparison, books, fresh)
        view = _FreshComparisonView(fresh, cached_reference or reference)
        replacements = {}
        special_summary_metrics = {
            4: "修形利用率影响",
            5: "损耗率影响",
            6: "修形人工成本影响",
            8: "扣除行情后采购绩效",
        }
        for row in comparison['汇总']:
            for cell in row:
                if cell.data_type != 'f' or not isinstance(cell.value, str):
                    continue
                refs = [t.value for t in Tokenizer(cell.value).items if t.subtype == 'RANGE']
                identifiers = {m[1] for ref in refs for m in re.finditer(r'\[([^]]+)\]', ref)}
                named = {book for book in identifiers if '鲜冻品占比' in unquote(book)}
                if not identifiers.intersection(books | named):
                    continue
                try:
                    special_label = comparison['汇总'].cell(cell.row, 3).value
                    special_metric = special_summary_metrics.get(cell.column)
                    special_value = (
                        _special_summary_metric_for_label(view, special_label, special_metric)
                        if cell.row >= 60 and special_metric else None
                    )
                    replacements[cell.coordinate] = (
                        special_value if special_value is not None
                        else _eval_external_formula(cell.value, view, target_books=books | named)
                    )
                except Exception as exc:
                    raise ValueError(f'{period} 汇总!{cell.coordinate} 回填失败：{exc}') from exc
        if not replacements:
            raise ValueError('汇总 sheet 中未发现指向鲜冻品占比工作簿的外部公式。')
        cached = load_workbook(io.BytesIO(source_bytes), keep_links=False, data_only=True)
        try:
            caches = _summary_formula_caches(comparison['汇总'], replacements, cached['汇总'])
        finally:
            cached.close()
        ns = {'s': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
        rel_ns = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
        output = io.BytesIO()
        with zipfile.ZipFile(io.BytesIO(source_bytes)) as original, zipfile.ZipFile(output, 'w') as updated:
            workbook = ET.fromstring(original.read('xl/workbook.xml'))
            rels = {r.attrib['Id']: r.attrib['Target'] for r in ET.fromstring(original.read('xl/_rels/workbook.xml.rels'))}
            sheet = next(s for s in workbook.find('s:sheets', ns) if s.attrib['name'] == '汇总')
            target = rels[sheet.attrib[rel_ns + 'id']]
            target = target.lstrip('/') if target.startswith('/') else posixpath.normpath('xl/' + target)
            xml = original.read(target).decode('utf-8')
            # Surgical XML replacement avoids openpyxl's workbook-wide rewriting,
            # including extension metadata and caches on untouched worksheets.
            def patch_cell(match):
                tag = match.group(0)
                coord = re.search(r'\br="([^"]+)"', tag).group(1)
                if coord not in replacements and coord not in caches:
                    return tag
                if coord in replacements:
                    tag = re.sub(r'<f\b[^>]*(?:/>|>.*?</f>)', '', tag, flags=re.S)
                tag = re.sub(r'<v\b[^>]*(?:/>|>.*?</v>)', '', tag, flags=re.S)
                opening, body = tag.split('>', 1)
                opening = re.sub(r'\s+t="[^"]*"', '', opening)
                tag = opening + '>' + body
                return tag.replace('</c>', f'<v>{(replacements if coord in replacements else caches)[coord]!r}</v></c>')
            xml = re.sub(r'<c\b[^>]*(?<!/)>.*?</c>', patch_cell, xml, flags=re.S)
            changed_parts = {target: xml.encode('utf-8')}
            if 'xl/calcChain.xml' in original.namelist():
                chain = original.read('xl/calcChain.xml').decode('utf-8')
                source_sheet_id = None
                output_sheet_id = None
                def patch_chain(match):
                    nonlocal source_sheet_id, output_sheet_id
                    tag = match.group(0)
                    attrs = ET.fromstring(tag).attrib
                    source_sheet_id = attrs.get('i', source_sheet_id)
                    if source_sheet_id == sheet.attrib['sheetId'] and attrs.get('r') in replacements:
                        return ''
                    if 'i' not in attrs and source_sheet_id != output_sheet_id:
                        tag = tag.replace('/>', f' i="{source_sheet_id}"/>')
                    output_sheet_id = source_sheet_id
                    return tag
                chain = re.sub(r'<c\b[^>]*/>', patch_chain, chain)
                changed_parts['xl/calcChain.xml'] = chain.encode('utf-8')
            for part in original.infolist():
                updated.writestr(part, changed_parts.get(part.filename, original.read(part.filename)))
            updated.comment = original.comment
        return output.getvalue(), len(replacements)
    finally:
        comparison.close()
        fresh.close()
        if cached_reference is not None:
            cached_reference.close()
        if reference is not None:
            reference.close()


def _market_price_override_for(plant_code: str, kind: str, market_price_profile=None, scope: str = "普通"):
    lookup = (market_price_profile or {}).get("lookup") or {}
    plant = normalize_plant_code(plant_code)
    scope_key = "特殊" if str(scope or "").strip() == "特殊" else "普通"
    payload = lookup.get((plant, kind, scope_key))
    if payload is None and scope_key == "普通":
        payload = lookup.get((plant, kind))
    return payload or {}


def _special_market_category_by_material(parts, material_spec_profile=None):
    raw_kind = {}
    for kind in ("腿肉", "胸肉", "其他"):
        for raw_code in ((material_spec_profile or {}).get("lookup") or {}).get(kind, {}):
            raw_kind.setdefault(norm_code(raw_code), kind)

    scores = defaultdict(lambda: defaultdict(float))
    for part in parts or []:
        mat = norm_code((part or {}).get("修行后原料"))
        raw_code = norm_code((part or {}).get("原料号"))
        if not mat:
            continue
        kind = raw_kind.get(raw_code)
        if kind is None:
            desc = str((part or {}).get("原料描述") or "")
            if "胸" in desc:
                kind = "胸肉"
            elif any(token in desc for token in ("腿", "琵琶")):
                kind = "腿肉"
        if kind is None:
            continue
        scores[mat][kind] += abs(to_num((part or {}).get("数量")) or 1.0)

    return {
        mat: max(kind_scores.items(), key=lambda item: item[1])[0]
        for mat, kind_scores in scores.items()
        if kind_scores
    }


def _ordered_actual_rows(rows, quarter_label=None):
    actual_rows = [r for r in (rows or []) if _is_actual_price_row_type(r)]
    current_row = next((r for r in actual_rows if _is_current_actual_price_row_type(r)), None)
    if current_row is None:
        current_row = actual_rows[0] if actual_rows else None
    previous_candidates = [r for r in actual_rows if r is not current_row]
    ranked_previous = [
        (_baseline_actual_rank(r, quarter_label), idx, r)
        for idx, r in enumerate(previous_candidates)
    ]
    ranked_previous = [item for item in ranked_previous if item[0] is not None]
    previous_row = sorted(ranked_previous, key=lambda item: (item[0], item[1]))[0][2] if ranked_previous else None
    if previous_row is None:
        previous_row = previous_candidates[0] if previous_candidates else None
    return current_row, previous_row


def _build_override_market_impact_map(
    kind: str,
    month_rows,
    plant_code: str,
    market_price_profile=None,
    market_scope: str = "普通",
    market_category_by_material=None,
):
    market_category_by_material = {
        norm_code(mat): str(category or "").strip()
        for mat, category in (market_category_by_material or {}).items()
        if norm_code(mat)
    }
    by_mat = defaultdict(list)
    for row in month_rows or []:
        mat = norm_code((row or {}).get("修行后原料"))
        if mat:
            by_mat[mat].append(row)

    out = {}
    for mat, rows in by_mat.items():
        market_category = market_category_by_material.get(mat, kind)
        if market_category not in ("腿肉", "胸肉", "其他"):
            continue
        override = _market_price_override_for(
            plant_code,
            market_category,
            market_price_profile,
            scope=market_scope,
        )
        current_pre_override = to_num(override.get("current_pre"))
        previous_pre_override = to_num(override.get("previous_pre"))
        if current_pre_override is None and previous_pre_override is None:
            continue
        current_row, previous_row = _ordered_actual_rows(rows)
        current_vals = _actual_metric_values(current_row, market_category)
        previous_vals = _actual_metric_values(previous_row, market_category)
        cur_pre = current_pre_override if current_pre_override is not None else to_num(current_vals.get("pre"))
        prev_pre = previous_pre_override if previous_pre_override is not None else to_num(previous_vals.get("pre"))
        cur_util = to_num(current_vals.get("util"))
        cur_loss = to_num(current_vals.get("loss"))
        qty = to_num(current_vals.get("qty"))
        if cur_pre is None or prev_pre is None or cur_util in (None, 0) or cur_loss is None:
            continue
        current_raw = _calc_raw_cost(market_category, cur_pre, cur_util, cur_loss)
        baseline_raw = _calc_raw_cost(market_category, prev_pre, cur_util, cur_loss)
        if current_raw is None or baseline_raw is None:
            continue
        market_unit = current_raw - baseline_raw
        market_total = market_unit * qty if qty not in (None, 0) else None
        base_row = current_row or previous_row or {}
        out[mat] = {
            "sheet_name": MARKET_PRICE_TEMPLATE_SHEET,
            "product_family": base_row.get("产品族", ""),
            "spec_name": base_row.get("使用半成品规格", ""),
            "current_pre": cur_pre,
            "previous_pre": prev_pre,
            "market_unit_impact": market_unit,
            "market_total_impact": market_total if market_total is not None else 0.0,
            "market_category": market_category,
            "market_scope": "特殊" if str(market_scope).strip() == "特殊" else "普通",
        }
    return out


def _resolve_spec_bucket(kind: str, raw_code: str, spec_text: str, raw_desc: str, spec_group_fn, material_spec_profile=None):
    if material_spec_profile:
        kind_lookup = (material_spec_profile.get("lookup") or {}).get(kind, {})
        mapped_spec = str(kind_lookup.get(raw_code) or "").strip()
        # The standard workbook resolves the displayed specification from the
        # material-number mapping table (VLOOKUP) before using description
        # text.  This prevents a stale description such as 110g from
        # overriding an authoritative 120g以上/150g以上 mapping.
        if mapped_spec:
            return spec_group_fn(mapped_spec, raw_desc)
        if kind != "腿肉":
            return None
    if kind == "腿肉":
        desc_spec = spec_group_fn("", raw_desc)
        if desc_spec:
            return desc_spec
    return spec_group_fn(spec_text, raw_desc)


def _spec_headers_for_export(kind: str, material_spec_profile=None):
    base_headers = _spec_headers_for_kind(kind)
    if kind == "腿肉":
        return base_headers
    if not material_spec_profile:
        return base_headers

    spec_group_fn = _spec_group_fn_for_kind(kind)
    raw_headers = (material_spec_profile.get("headers") or {}).get(kind) or []
    resolved_headers = []
    for raw_header in raw_headers:
        header = spec_group_fn(str(raw_header or "").strip(), "")
        if header and header not in resolved_headers:
            resolved_headers.append(header)

    extras = [header for header in resolved_headers if header not in base_headers]
    result = list(base_headers) + extras
    return result

def _build_material_spec_df(leg_records, bre_records, other_records=None, material_spec_profile=None):
    if material_spec_profile:
        profile_df = material_spec_profile.get("df")
        if isinstance(profile_df, pd.DataFrame):
            result = profile_df.copy()
            result["规格"] = [
                _normalize_material_spec_label(kind, spec)
                for kind, spec in zip(result["分类"], result["规格"])
            ]
            return result
        return pd.DataFrame(columns=["分类", "物料号", "原料描述", "规格"])

    rows = []
    for kind, records in (("腿肉", leg_records), ("胸肉", bre_records), ("其他", other_records or [])):
        desc_map = {}
        spec_map = {}
        for rec in records:
            spec_map.update(rec.get("code_to_spec") or {})
            for part in (rec.get("month_part_rows") or []) + (rec.get("q_part_rows") or []):
                raw_code = norm_code(part.get("原料号"))
                if raw_code and raw_code not in desc_map:
                    desc_map[raw_code] = str(part.get("原料描述") or "").strip()
        for raw_code, spec in spec_map.items():
            rows.append(
                {
                    "分类": kind,
                    "物料号": raw_code,
                    "原料描述": desc_map.get(raw_code, ""),
                    "规格": _normalize_material_spec_label(kind, _base_spec_text(spec) or spec),
                }
            )
    if not rows:
        return pd.DataFrame(columns=["分类", "物料号", "原料描述", "规格"])
    out = pd.DataFrame(rows).drop_duplicates(subset=["分类", "物料号"], keep="first")
    return out.sort_values(by=["分类", "物料号"], kind="stable").reset_index(drop=True)


def _build_fresh_frozen_amounts(records, *, kind=None):
    month_amounts = defaultdict(lambda: {"冻品": 0.0, "鲜品": 0.0})
    q_amounts = defaultdict(lambda: {"冻品": 0.0, "鲜品": 0.0})
    for rec in records:
        plant = rec.get("plant", "")
        code_to_spec = rec.get("code_to_spec") or {}
        month_source = rec.get("month_part_rows_raw") if kind == "腿肉" else None
        q_source = rec.get("q_part_rows_raw") if kind == "腿肉" else None
        if month_source is None:
            month_source = rec.get("month_part_rows") or []
        if q_source is None:
            q_source = rec.get("q_part_rows") or []
        for part in month_source:
            fresh_frozen = str(part.get("鲜冻") or "").strip()
            if fresh_frozen in ("冻品", "鲜品"):
                month_amounts[plant][fresh_frozen] += _safe_float(part.get("数量")) / 1000.0
        for part in q_source:
            fresh_frozen = str(part.get("鲜冻") or "").strip()
            if fresh_frozen in ("冻品", "鲜品"):
                q_amounts[plant][fresh_frozen] += _safe_float(part.get("数量")) / 1000.0

    def with_total(source):
        total = {"冻品": 0.0, "鲜品": 0.0}
        out = {plant: dict(values) for plant, values in source.items()}
        for values in out.values():
            total["冻品"] += values.get("冻品", 0.0)
            total["鲜品"] += values.get("鲜品", 0.0)
        out["合计"] = total
        return out

    month_out = with_total(month_amounts)
    q_out = with_total(q_amounts)
    return month_out, q_out



def _is_80g_part(part, code_to_spec, material_spec_profile=None):
    """Return True if the part raw material spec resolves to 80g."""
    raw_code = norm_code(part.get("原料号"))
    raw_desc = str(part.get("原料描述") or "")
    desc_spec = _leg_spec_group("", raw_desc)
    if desc_spec:
        return desc_spec == "80g"
    spec_text = str(code_to_spec.get(raw_code) or "").strip()
    return _leg_spec_group(spec_text, raw_desc) == "80g"


def _build_spec_amount_export_df(
    month_amounts: dict,
    q_amounts: dict,
    headers: list[str],
    plants: list[str],
    month_label: str,
    baseline_label: str,
):
    columns = ["期间", "工厂", *headers, "合计"]
    rows = []

    def append_period(period_label: str, amount_map: dict):
        for plant in [*plants, "合计"]:
            values = amount_map.get(plant, {})
            row = {"期间": period_label, "工厂": plant}
            total = 0.0
            for header in headers:
                value = _safe_float(values.get(header))
                row[header] = value
                total += value
            row["合计"] = total
            rows.append(row)

    append_period(_month_text(month_label), month_amounts)
    rows.append({key: None for key in columns})
    append_period(baseline_label, q_amounts)

    df = pd.DataFrame(rows, columns=columns)
    return df


def _spec_group_fn_for_kind(kind: str):
    if kind == "腿肉":
        return _leg_spec_group
    if kind == "胸肉":
        return _bre_spec_group
    return _other_spec_group


LEG_FACTORY_RATIO_HEADERS = ("无规格", "110G", "120g以上", "120-170g", "170-220")


def _spec_headers_for_kind(kind: str):
    if kind == "腿肉":
        return list(LEG_FACTORY_RATIO_HEADERS)
    if kind == "胸肉":
        return ["无规格", "120G以上", "180g以上", "200g", "220g以上", "260g以上", "170-220g", "220-260g", "200-300", "220-300", "260-300g", "300g"]
    return ["无规格"]


def _plant_slots_for_kind(kind: str):
    if kind == "腿肉":
        return ["BB2", "BB1", "LY", "DL"]
    if kind == "胸肉":
        return ["BB1", "BB2", "TJ", "LY", "YZ", "DL"]
    return ["BB1", "BB2", "TJ", "LY", "YZ", "DL"]


def _leg_spec_group(spec_text: str, raw_desc: str = ""):
    base = _norm_header_key(_base_spec_text(spec_text)) if str(spec_text or "").strip() else _norm_header_key(raw_desc)
    if not base:
        return None
    if "无规格" in base:
        return "无规格"
    if "80g" in base:
        return "80g"
    if "150g" in base:
        return "150g以上"
    if "110g" in base:
        return "110G"
    if "120-170" in base:
        return "120-170g"
    if "170-220" in base:
        return "170-220"
    if "245-285" in base or "200-300" in base:
        return "200-300"
    if "120g" in base:
        return "120g以上"
    return None


def _bre_spec_group(spec_text: str, raw_desc: str = ""):
    base = _norm_header_key(_base_spec_text(spec_text) or raw_desc)
    if not base:
        return None
    if "无规格" in base or "内采" in base:
        return "无规格"
    if "170-220" in base:
        return "170-220g"
    if "220-260" in base:
        return "220-260g"
    if "220-300" in base:
        return "220-300"
    if "260-300" in base:
        return "260-300g"
    if "200-300" in base:
        return "200-300"
    if "180g" in base:
        return "180g以上"
    if "300g" in base:
        return "300g"
    if "260g" in base:
        return "260g以上"
    if "220g" in base:
        return "220g以上"
    if "200g" in base:
        return "200g"
    if "120" in base:
        return "120G以上"
    return None


def _other_spec_group(spec_text: str, raw_desc: str = ""):
    base = _base_spec_text(spec_text) or _base_spec_text(raw_desc)
    base = str(base or "").strip()
    if not base:
        return None
    if "无规格" in base or "内采" in base:
        return "无规格"
    return base


def _build_spec_amounts(records, spec_group_fn, *, kind=None, material_spec_profile=None):
    month_amounts = defaultdict(lambda: defaultdict(float))
    q_amounts = defaultdict(lambda: defaultdict(float))
    for rec in records:
        plant = rec.get("plant", "")
        code_to_spec = rec.get("code_to_spec") or {}
        for bucket, source in ((month_amounts, rec.get("month_part_rows") or []), (q_amounts, rec.get("q_part_rows") or [])):
            for part in source:
                raw_code = norm_code(part.get("原料号"))
                spec_text = code_to_spec.get(raw_code, "")
                header = _resolve_spec_bucket(
                    kind or "",
                    raw_code,
                    spec_text,
                    str(part.get("原料描述") or ""),
                    spec_group_fn,
                    material_spec_profile,
                )
                if not header:
                    continue
                bucket[plant][header] += _safe_float(part.get("数量")) / 1000.0

    def with_total(source):
        total = defaultdict(float)
        out = {plant: dict(values) for plant, values in source.items()}
        for values in out.values():
            for header, value in values.items():
                total[header] += value
        out["合计"] = dict(total)
        return out

    month_out = with_total(month_amounts)
    q_out = with_total(q_amounts)
    return month_out, q_out



def _ratio_from_amounts(
    amount_map,
    headers,
    excluded_headers=(),
    *,
    include_unlisted_in_denominator=False,
    total_from_visible=False,
):
    out = {}
    excluded_headers = set(excluded_headers)
    for plant, values in amount_map.items():
        # When the caller does not opt in to unlisted buckets, the denominator
        # must use the same displayed specification set as the ratios.  This is
        # important for the leg comparison: the source quantity sheet also has
        # an 80g column, but the report intentionally does not display it.  The
        # denominator is therefore ``displayed quantities - 80g``, not the raw
        # row total (which made the baseline visible total 83%/89%).
        if include_unlisted_in_denominator:
            total = sum(values.values())
        else:
            total = sum(values.get(header, 0.0) for header in headers)
        # An excluded bucket that is not part of the displayed header set has
        # already been left out by the visible-only sum (for example 80g in
        # the leg report), so do not subtract it a second time.
        if include_unlisted_in_denominator:
            total -= sum(values.get(header, 0.0) for header in excluded_headers)
        else:
            total -= sum(values.get(header, 0.0) for header in excluded_headers if header in headers)
        ratios = {header: (values.get(header, 0.0) / total if total else 0.0) for header in headers}
        visible_total = sum(values.get(header, 0.0) for header in headers)
        ratios["合计"] = (visible_total / total if total_from_visible else 1.0) if total else 0.0
        out[plant] = ratios
    return out


def _build_leg_quantity_reconciliation(records, material_spec_profile=None):
    """Reconcile current leg quantities to the uploaded standard detail.

    Quantities stay in the source unit (normally grams) so the table can be
    traced directly to each workbook row.  The ratio builders continue to
    convert quantities to tonnes only at the aggregation boundary.
    """
    profile = material_spec_profile or {}
    standard_rows = profile.get("leg_reference_quantity_rows") or []
    current = {}
    lookup = (profile.get("lookup") or {}).get("腿肉") or {}
    for record in records or []:
        plant = normalize_plant_code(record.get("plant"))
        for part in record.get("month_part_rows_raw") or record.get("month_part_rows") or []:
            raw_code = norm_code(part.get("原料号"))
            qty = to_num(part.get("数量"))
            if not plant or not raw_code or qty is None:
                continue
            key = (plant, raw_code)
            item = current.setdefault(key, {
                "工厂": plant,
                "物料号": raw_code,
                "原料描述": str(part.get("原料描述") or "").strip(),
                "当前规格": _leg_spec_group(str(lookup.get(raw_code) or ""), str(part.get("原料描述") or "")) or "",
                "当前数量": 0.0,
            })
            item["当前数量"] += float(qty)

    standard = {}
    for row in standard_rows:
        plant = normalize_plant_code(row.get("工厂"))
        raw_code = norm_code(row.get("物料号"))
        qty = to_num(row.get("标准数量"))
        if not plant or not raw_code or qty is None:
            continue
        key = (plant, raw_code)
        item = standard.setdefault(key, {
            "工厂": plant,
            "物料号": raw_code,
            "原料描述": str(row.get("原料描述") or "").strip(),
            "标准规格": str(row.get("标准规格") or "").strip(),
            "标准数量": 0.0,
        })
        item["标准数量"] += float(qty)

    rows = []
    for key in sorted(set(current) | set(standard)):
        cur = current.get(key, {})
        ref = standard.get(key, {})
        current_spec = str(cur.get("当前规格") or "").strip()
        standard_spec = str(ref.get("标准规格") or "").strip()
        description = str(cur.get("原料描述") or ref.get("原料描述") or "").strip()
        current_qty = float(cur.get("当前数量") or 0.0)
        standard_qty = float(ref.get("标准数量") or 0.0)
        quantity_diff = current_qty - standard_qty
        if current_spec and standard_spec and current_spec != standard_spec:
            status = "物料映射差异"
        elif abs(quantity_diff) > 1e-9:
            status = "源数量差异"
        else:
            status = "一致"
        rows.append({
            "工厂": key[0],
            "物料号": key[1],
            "原料描述": description,
            "当前规格": current_spec,
            "标准规格": standard_spec,
            "当前数量": current_qty,
            "标准数量": standard_qty,
            "数量差异": quantity_diff,
            "核对结论": status,
        })
    columns = ["工厂", "物料号", "原料描述", "当前规格", "标准规格", "当前数量", "标准数量", "数量差异", "核对结论"]
    return pd.DataFrame(rows, columns=columns)


LEG_REFERENCE_CURRENT_PLANTS = frozenset({"LY"})
# The standard factory comparison includes DL in the Q2-Q4 baseline.  Keep
# this set empty so plant and total rows use one consistent denominator.
LEG_BASELINE_EXCLUDED_PLANTS = frozenset()


def _leg_ratio_maps(month_amounts: dict, q_amounts: dict, headers: list[str]):
    """Build both periods from the supplied quantity maps.

    The Q2-Q4 baseline is deliberately rebuilt from the uploaded Q source;
    values from a reference workbook or an exported comparison sheet are not
    used as a replacement.  Unlisted buckets such as 150g以上 and 200-300
    remain in the denominator while the five fixed factory columns below are
    always emitted.
    """
    month_ratios = _ratio_from_amounts(
        month_amounts,
        headers,
        excluded_headers=("80g",),
        include_unlisted_in_denominator=True,
        total_from_visible=True,
    )
    q_ratios = _ratio_from_amounts(
        q_amounts,
        headers,
        excluded_headers=("80g",),
        include_unlisted_in_denominator=True,
        total_from_visible=True,
    )
    for plant in LEG_BASELINE_EXCLUDED_PLANTS:
        q_ratios[plant] = {**{header: 0.0 for header in headers}, "合计": 0.0}

    total_month = defaultdict(float)
    total_q = defaultdict(float)
    for plant, values in month_amounts.items():
        if plant == "合计":
            continue
        for header, value in values.items():
            total_month[header] += _safe_float(value)
    for plant, values in q_amounts.items():
        if plant == "合计" or plant in LEG_BASELINE_EXCLUDED_PLANTS:
            continue
        for header, value in values.items():
            total_q[header] += _safe_float(value)

    month_ratios["合计"] = _ratio_from_amounts(
        {"合计": total_month},
        headers,
        excluded_headers=("80g",),
        include_unlisted_in_denominator=True,
        total_from_visible=True,
    )["合计"]
    q_ratios["合计"] = _ratio_from_amounts(
        {"合计": total_q},
        headers,
        excluded_headers=("80g",),
        include_unlisted_in_denominator=True,
        total_from_visible=True,
    )["合计"]
    return month_ratios, q_ratios


def _leg_ratio_reconciliation_warnings(leg_s3: pd.DataFrame, reference_ratios: dict | None, tolerance=1e-6):
    """Compare rebuilt aggregate Q ratios with the standard workbook control."""
    reference_ratios = reference_ratios or {}
    if leg_s3 is None or leg_s3.empty or not reference_ratios:
        return []
    total_indexes = leg_s3.index[leg_s3["工厂"].astype(str).str.strip().eq("合计")].tolist()
    if not total_indexes:
        return []
    total_idx = total_indexes[0]
    if total_idx + 1 not in leg_s3.index:
        return []
    baseline_row = leg_s3.loc[total_idx + 1]
    source = reference_ratios.get("来源", "标准表腿肉分工厂")
    warnings = []
    for header in _spec_headers_for_kind("腿肉"):
        expected = to_num(reference_ratios.get(header))
        actual = to_num(baseline_row.get(header))
        if expected is None or actual is None:
            continue
        delta = float(actual) - float(expected)
        if abs(delta) > tolerance:
            warnings.append(
                f"腿肉合计基期{header}占比与标准表不一致：当前源文件={actual:.12f}，"
                f"标准表={expected:.12f}，差异={delta:.12f}；标准来源={source}。"
                "保留当前Q源文件重建结果，未使用标准值覆盖。"
            )
    return warnings


def _apply_leg_reference_amounts(records, month_amounts: dict, material_spec_profile=None):
    """Keep source quantities authoritative; standard quantities are audit-only."""
    return month_amounts


def _clear_rows_for_ratio_comparison(ws, start_row: int, plant_count: int, start_col: int, end_col: int):
    end_row = start_row + plant_count * 3 - 1
    _clear_range(ws, start_row, end_row, start_col, end_col)


def _fill_material_spec_sheet(ws, material_df: pd.DataFrame):
    _clear_range(ws, 2, max(ws.max_row, 200), 1, 4)
    for idx, row in material_df.iterrows():
        r = idx + 2
        ws[f"A{r}"] = row["分类"]
        ws[f"B{r}"] = row["物料号"]
        ws[f"C{r}"] = row["原料描述"]
        ws[f"D{r}"] = row["规格"]


def _fill_sheet1_summary(
    ws,
    leg_s1: pd.DataFrame,
    bre_s1: pd.DataFrame,
    month_label: str,
    baseline_label: str,
    quarter_label: str | None = None,
    other_s1: pd.DataFrame | None = None,
    factory_material_profile=None,
):
    overview_df = build_overview_sheet_df(
        [
            ("腿肉", leg_s1),
            ("胸肉", bre_s1),
            ("其他原料", other_s1 if other_s1 is not None else pd.DataFrame()),
        ],
        factory_material_profile=factory_material_profile,
    )
    _fill_overview_sheet(ws, overview_df, month_label, baseline_label, quarter_label)


def _ratio_tuple(values: dict):
    frozen = _safe_float((values or {}).get("冻品"))
    fresh = _safe_float((values or {}).get("鲜品"))
    total = frozen + fresh
    if total > 0:
        return frozen, fresh, total, frozen / total, fresh / total, 1.0
    return frozen, fresh, total, None, None, None


def _diff_ratio(month_ratio, q_ratio):
    """占比差异统一为当月减基期（Q4），单侧缺失表示无可比基期，差异留空。"""
    month_ratio = None if pd.isna(month_ratio) else month_ratio
    q_ratio = None if pd.isna(q_ratio) else q_ratio
    if month_ratio is None and q_ratio is None:
        return None
    if month_ratio is None or q_ratio is None:
        return None
    return month_ratio - q_ratio


def _fill_kind_sheet(
    ws,
    detail_df: pd.DataFrame,
    grouped_df: pd.DataFrame,
    summary_df: pd.DataFrame,
    month_label: str,
    quarter_label: str,
    baseline_label: str,
    kind_label: str,
):
    month_qty_col = f"{month_label}月产量"
    q_qty_col = f"{quarter_label}月均产量"
    market_col = "行情差异" if "行情差异" in summary_df.columns else "行情影响"

    _set_cell(ws, "W1", f"主原料系统成本的综合影响（{_month_text(month_label)}&{baseline_label}）-{kind_label}")
    _set_cell(ws, "AQ1", f"主原料系统成本的综合影响（{_month_text(month_label)}&{baseline_label}）-{kind_label}")
    _set_cell(ws, "AD2", f"{_month_text(month_label)}行情-{baseline_label}行情")
    _set_cell(ws, "D4", f"{month_label}月产量")
    _set_cell(ws, "E4", f"{baseline_label}月均产量")
    _set_cell(ws, "AE2", f"{month_label}月产量")
    _set_cell(ws, "AF2", f"{baseline_label}月均产量")
    _set_cell(ws, "AY2", f"{month_label}月产量")
    _set_cell(ws, "AZ2", f"{baseline_label}月均产量")
    if kind_label == "胸肉":
        _set_cell(ws, "M4", f"{baseline_label}行情差异")
    else:
        _set_cell(ws, "M4", "行情差异")

    _clear_range(ws, 5, max(ws.max_row, 200), 1, 13)
    _clear_range(ws, 3, max(ws.max_row, 200), 14, 22)
    _clear_range(ws, 3, max(ws.max_row, 200), 23, 32)
    _clear_range(ws, 3, max(ws.max_row, 200), 43, 54)

    detail_capacity = max(0, ws.max_row - 4)
    detail_rows = detail_df.head(detail_capacity).to_dict("records")
    for idx, row in enumerate(detail_rows, start=5):
        price = _safe_float(row.get("原料采购单价影响"))
        util = _safe_float(row.get("修形利用率影响"))
        loss = _safe_float(row.get("损耗率影响"))
        raw_cost = _safe_float(row.get("半成品原料成本"))
        labor = _safe_float(row.get("修形人工成本影响"))
        market = _safe_float(row.get(market_col))
        total = _display_total_cost_as_market(row, market_col)
        ws[f"A{idx}"] = row.get("工厂")
        ws[f"B{idx}"] = row.get("产品族")
        ws[f"C{idx}"] = row.get("使用半成品规格")
        ws[f"D{idx}"] = row.get(month_qty_col)
        ws[f"E{idx}"] = row.get(q_qty_col)
        ws[f"F{idx}"] = price
        ws[f"G{idx}"] = util
        ws[f"H{idx}"] = loss
        ws[f"I{idx}"] = raw_cost
        ws[f"J{idx}"] = labor
        ws[f"K{idx}"] = total
        ws[f"L{idx}"] = None
        ws[f"M{idx}"] = market

    group_capacity = max(0, ws.max_row - 2)
    grouped_rows = grouped_df.head(group_capacity).to_dict("records")
    for idx, row in enumerate(grouped_rows, start=3):
        price = _safe_float(row.get("原料采购单价影响"))
        util = _safe_float(row.get("修形利用率影响"))
        loss = _safe_float(row.get("损耗率影响"))
        labor = _safe_float(row.get("修形人工成本影响"))
        market = _safe_float(row.get(market_col))
        total = _display_total_cost_as_market(row, market_col)
        month_qty = _safe_float(row.get(month_qty_col))
        q_qty = _safe_float(row.get(q_qty_col))
        _set_cell(ws, f"N{idx}", row.get("产品族"))
        _set_cell(ws, f"O{idx}", row.get("使用半成品规格"))
        _set_cell(ws, f"P{idx}", price)
        _set_cell(ws, f"Q{idx}", util)
        _set_cell(ws, f"R{idx}", loss)
        _set_cell(ws, f"S{idx}", labor)
        _set_cell(ws, f"T{idx}", total)
        _set_cell(ws, f"U{idx}", market)
        _set_cell(ws, f"V{idx}", month_qty)
        _set_cell(ws, f"W{idx}", row.get("产品族"))
        _set_cell(ws, f"X{idx}", row.get("使用半成品规格"))
        _set_cell(ws, f"Y{idx}", price)
        _set_cell(ws, f"Z{idx}", util)
        _set_cell(ws, f"AA{idx}", loss)
        _set_cell(ws, f"AB{idx}", labor)
        _set_cell(ws, f"AC{idx}", total)
        _set_cell(ws, f"AD{idx}", market)
        _set_cell(ws, f"AE{idx}", month_qty)
        _set_cell(ws, f"AF{idx}", q_qty)

    summary_capacity = max(0, ws.max_row - 2)
    summary_rows = summary_df.head(summary_capacity).to_dict("records")
    for idx, row in enumerate(summary_rows, start=3):
        _set_cell(ws, f"AQ{idx}", row.get("工厂"))
        _set_cell(ws, f"AR{idx}", row.get("原料采购单价影响"))
        _set_cell(ws, f"AS{idx}", row.get(market_col))
        _set_cell(ws, f"AT{idx}", row.get("扣除行情后采购绩效"))
        _set_cell(ws, f"AU{idx}", row.get("修形利用率影响"))
        _set_cell(ws, f"AV{idx}", row.get("损耗率影响"))
        _set_cell(ws, f"AW{idx}", row.get("修形人工成本影响"))
        _set_cell(ws, f"AX{idx}", row.get("综合影响"))
        _set_cell(ws, f"AY{idx}", row.get(month_qty_col))
        _set_cell(ws, f"AZ{idx}", row.get(q_qty_col))


def _sorted_part_rows(part_df: pd.DataFrame, plant_slots: list[str]) -> pd.DataFrame:
    raw = part_df.copy()
    if raw.empty:
        return raw
    plant_rank = {name: idx for idx, name in enumerate(plant_slots)}
    raw["_rank"] = raw["工厂"].map(lambda x: plant_rank.get(str(x), len(plant_rank)))
    return raw.sort_values(by=["_rank", "数量"], ascending=[True, False], kind="stable").drop(columns="_rank")


def _write_ratio_compare_rows(
    ws,
    start_row: int,
    plant_col: str,
    label_col: str,
    value_cols: tuple[str, str, str],
    plant: str,
    month_label_text: str,
    baseline_label: str,
    month_values: tuple[float | None, float | None, float | None],
    q_values: tuple[float | None, float | None, float | None],
):
    ws[f"{plant_col}{start_row}"] = plant
    ws[f"{label_col}{start_row}"] = _comparison_period_text(month_label_text)
    ws[f"{label_col}{start_row + 1}"] = _comparison_period_text(baseline_label, baseline=True)
    ws[f"{label_col}{start_row + 2}"] = "差异"
    for col, month_value, q_value in zip(value_cols, month_values, q_values):
        ws[f"{col}{start_row}"] = month_value
        ws[f"{col}{start_row + 1}"] = q_value
        ws[f"{col}{start_row + 2}"] = _diff_ratio(month_value, q_value)
        ws[f"{col}{start_row + 2}"].number_format = "0%;-0%;0%"


def _write_spec_compare_rows(
    ws,
    start_row: int,
    plant_col: str,
    label_col: str,
    value_start_col: int,
    total_col: str,
    headers: list[str],
    plant: str,
    month_label_text: str,
    baseline_label: str,
    month_ratio: dict,
    q_ratio: dict,
):
    ws[f"{plant_col}{start_row}"] = plant
    ws[f"{label_col}{start_row}"] = month_label_text
    ws[f"{label_col}{start_row + 1}"] = baseline_label
    ws[f"{label_col}{start_row + 2}"] = "差异"
    for col_idx, header in enumerate(headers, start=value_start_col):
        month_value = month_ratio.get(header)
        q_value = q_ratio.get(header)
        ws.cell(start_row, col_idx).value = month_value
        ws.cell(start_row + 1, col_idx).value = q_value
        ws.cell(start_row + 2, col_idx).value = _diff_ratio(month_value, q_value)
        ws.cell(start_row + 2, col_idx).number_format = "0%;-0%;0%"
    ws[f"{total_col}{start_row}"] = month_ratio.get("合计")
    ws[f"{total_col}{start_row + 1}"] = q_ratio.get("合计")
    ws[f"{total_col}{start_row + 2}"] = _diff_ratio(month_ratio.get("合计"), q_ratio.get("合计"))
    ws[f"{total_col}{start_row + 2}"].number_format = "0%;-0%;0%"


def _fill_leg_ratio_sheet(ws, part_df: pd.DataFrame, month_amounts: dict, q_amounts: dict, month_label: str, baseline_label: str):
    plant_slots = ["BB2", "BB1", "LY", "DL", "合计"]
    month_label_text = _month_text(month_label)

    _set_cell(ws, "K1", month_label_text)
    _set_cell(ws, "K2", baseline_label)
    _clear_range(ws, 3, max(ws.max_row, 200), 2, 21)

    raw = _sorted_part_rows(part_df, plant_slots)
    raw_capacity = max(0, ws.max_row - 2)
    for idx, row in enumerate(raw.head(raw_capacity).to_dict("records"), start=3):
        qty = _safe_float(row.get("数量"))
        ws[f"B{idx}"] = row.get("工厂")
        ws[f"C{idx}"] = row.get("原料号")
        ws[f"D{idx}"] = row.get("原料描述")
        ws[f"E{idx}"] = qty
        ws[f"F{idx}"] = qty if qty > 0 else None
        ws[f"G{idx}"] = qty
        ws[f"H{idx}"] = row.get("鲜冻")
        ws[f"I{idx}"] = qty if qty > 0 else None
        ws[f"J{idx}"] = _base_spec_text(row.get("规格"))

    for idx, plant in enumerate(plant_slots):
        month_f, month_x, month_total, month_ratio_f, month_ratio_x, month_ratio_total = _ratio_tuple(month_amounts.get(plant, {}))
        q_f, q_x, q_total, q_ratio_f, q_ratio_x, q_ratio_total = _ratio_tuple(q_amounts.get(plant, {}))
        amount_row = 4 + idx * 2
        ratio_row = amount_row + 1
        ws[f"K{amount_row}"] = plant
        ws[f"L{amount_row}"] = month_f if month_total else None
        ws[f"M{amount_row}"] = month_x if month_total else None
        ws[f"N{amount_row}"] = month_total if month_total else None
        ws[f"K{ratio_row}"] = "鲜冻品占比"
        ws[f"L{ratio_row}"] = month_ratio_f
        ws[f"M{ratio_row}"] = month_ratio_x
        ws[f"N{ratio_row}"] = month_ratio_total

        summary_row = 4 + idx
        ws[f"P{summary_row}"] = plant
        ws[f"Q{summary_row}"] = month_ratio_f
        ws[f"R{summary_row}"] = month_ratio_x
        ws[f"S{summary_row}"] = month_ratio_total

        month_values = (month_ratio_f, month_ratio_x, month_ratio_total)
        q_values = (q_ratio_f, q_ratio_x, q_ratio_total)
        _write_ratio_compare_rows(ws, 16 + idx * 3, "K", "L", ("M", "N", "O"), plant, month_label_text, baseline_label, month_values, q_values)
        _write_ratio_compare_rows(ws, 15 + idx * 3, "Q", "R", ("S", "T", "U"), plant, month_label_text, baseline_label, month_values, q_values)


def _fill_bre_ratio_sheet(ws, part_df: pd.DataFrame, month_amounts: dict, q_amounts: dict, month_label: str, baseline_label: str):
    plant_slots = ["BB2", "BB1", "LY", "TJ", "YZ", "合计"]
    month_label_text = _month_text(month_label)

    _clear_range(ws, 4, max(ws.max_row, 250), 2, 24)

    raw = _sorted_part_rows(part_df, plant_slots)
    raw_capacity = max(0, ws.max_row - 3)
    for idx, row in enumerate(raw.head(raw_capacity).to_dict("records"), start=4):
        qty = _safe_float(row.get("数量"))
        ws[f"B{idx}"] = row.get("工厂")
        ws[f"C{idx}"] = row.get("原料号")
        ws[f"D{idx}"] = row.get("原料描述")
        ws[f"E{idx}"] = qty
        ws[f"F{idx}"] = row.get("鲜冻")
        ws[f"G{idx}"] = qty if qty > 0 else None
        ws[f"H{idx}"] = _base_spec_text(row.get("规格"))

    for idx, plant in enumerate(plant_slots):
        month_f, month_x, month_total, month_ratio_f, month_ratio_x, month_ratio_total = _ratio_tuple(month_amounts.get(plant, {}))
        q_f, q_x, q_total, q_ratio_f, q_ratio_x, q_ratio_total = _ratio_tuple(q_amounts.get(plant, {}))
        amount_row = 4 + idx * 2
        ratio_row = amount_row + 1
        ws[f"I{amount_row}"] = plant
        ws[f"J{amount_row}"] = month_f if month_total else None
        ws[f"K{amount_row}"] = month_x if month_total else None
        ws[f"L{amount_row}"] = month_total if month_total else None
        ws[f"I{ratio_row}"] = "鲜冻品占比"
        ws[f"J{ratio_row}"] = month_ratio_f
        ws[f"K{ratio_row}"] = month_ratio_x
        ws[f"L{ratio_row}"] = month_ratio_total

        month_values = (month_ratio_f, month_ratio_x, month_ratio_total)
        q_values = (q_ratio_f, q_ratio_x, q_ratio_total)
        _write_ratio_compare_rows(ws, 4 + idx * 3, "N", "O", ("P", "Q", "R"), plant, month_label_text, baseline_label, month_values, q_values)
        _write_ratio_compare_rows(ws, 4 + idx * 3, "T", "U", ("V", "W", "X"), plant, month_label_text, baseline_label, month_values, q_values)


def _fill_leg_plant_sheet(ws, month_spec_amounts: dict, q_spec_amounts: dict, month_label: str, baseline_label: str):
    headers = list(LEG_FACTORY_RATIO_HEADERS)
    plant_slots = ["BB2", "BB1", "LY", "DL", "合计"]
    month_ratios, q_ratios = _leg_ratio_maps(month_spec_amounts, q_spec_amounts, headers)
    month_label_text = _month_text(month_label)

    _set_cell(ws, "L1", month_label_text)
    _set_cell(ws, "N1", baseline_label)
    _clear_range(ws, 3, max(ws.max_row, 100), 2, 31)
    for start_col, plant_header, period_header, total_col in (
        (3, "B2", None, "H2"),
        (12, "J2", "K2", "Q2"),
        (21, "S2", "T2", "Z2"),
    ):
        ws[plant_header] = "工厂"
        if period_header:
            ws[period_header] = "月份"
        for offset, header in enumerate(headers, start=start_col):
            ws.cell(2, offset).value = header
        ws[total_col] = "合计"

    for idx, plant in enumerate(plant_slots, start=3):
        values = month_spec_amounts.get(plant, {})
        ws[f"B{idx}"] = plant
        total = 0.0
        for offset, header in enumerate(headers, start=3):
            value = _safe_float(values.get(header))
            ws.cell(idx, offset).value = value if value else None
            total += value
        ws[f"H{idx}"] = total if total else None

    for slot_idx, plant in enumerate(plant_slots):
        month_ratio = month_ratios.get(plant, {})
        q_ratio = q_ratios.get(plant, {})
        start = 3 + slot_idx * 3
        _write_spec_compare_rows(
            ws, start, "J", "K", 12, "Q", headers, plant,
            month_label_text, baseline_label, month_ratio, q_ratio,
        )
        _write_spec_compare_rows(
            ws, start, "S", "T", 21, "Z", headers, plant,
            month_label_text, baseline_label, month_ratio, q_ratio,
        )


def _fill_bre_plant_sheet(ws, month_spec_amounts: dict, q_spec_amounts: dict, month_label: str, baseline_label: str):
    headers = ["无规格", "120G以上", "200g", "220g以上", "260g以上", "170-220g", "220-260g", "200-300", "220-300", "260-300g", "300g"]
    plant_slots = ["BB1", "BB2", "TJ", "LY", "YZ", "合计"]
    # Keep the source's full denominator while displaying only the standard
    # chest specification columns.  This preserves the standard sheet's
    # intentional 99% visible total where an unlisted source bucket exists.
    month_ratios = _ratio_from_amounts(
        month_spec_amounts,
        headers,
        include_unlisted_in_denominator=True,
        total_from_visible=True,
    )
    q_ratios = _ratio_from_amounts(
        q_spec_amounts,
        headers,
        include_unlisted_in_denominator=True,
        total_from_visible=True,
    )
    month_label_text = _month_text(month_label)

    _clear_range(ws, 3, max(ws.max_row, 100), 2, 44)
    for row in ws.iter_rows(min_row=1, max_row=2):
        for cell in row:
            if _norm_header_key(cell.value) == "260g":
                cell.value = "260g以上"

    for idx, plant in enumerate(plant_slots, start=3):
        values = month_spec_amounts.get(plant, {})
        ws[f"B{idx}"] = plant
        total = 0.0
        for offset, header in enumerate(headers, start=3):
            value = _safe_float(values.get(header))
            ws.cell(idx, offset).value = value if value else None
            total += value
        ws[f"N{idx}"] = total if total else None

    for slot_idx, plant in enumerate(plant_slots):
        month_ratio = month_ratios.get(plant, {})
        q_ratio = q_ratios.get(plant, {})
        start = 3 + slot_idx * 3
        _write_spec_compare_rows(ws, start, "P", "Q", 18, "AC", headers, plant, month_label_text, baseline_label, month_ratio, q_ratio)
        _write_spec_compare_rows(ws, start, "AE", "AF", 33, "AR", headers, plant, month_label_text, baseline_label, month_ratio, q_ratio)


def _ensure_sheet(wb, sheet_name: str, *, index=None):
    if sheet_name in wb.sheetnames:
        return wb[sheet_name]
    return wb.create_sheet(title=sheet_name, index=index)


def export_template_workbook(
    template_path,
    month_label: str,
    quarter_label: str,
    baseline_label: str,
    leg_records,
    bre_records,
    leg_s1: pd.DataFrame,
    bre_s1: pd.DataFrame,
    leg_audit: pd.DataFrame,
    bre_audit: pd.DataFrame,
    material_spec_profile=None,
    factory_material_profile=None,
):
    wb = load_workbook(template_path, keep_links=False)
    if hasattr(wb, "_external_links"):
        wb._external_links = []
    leg_detail, leg_market_col = _build_kind_detail_df(leg_audit, month_label, quarter_label)
    bre_detail, bre_market_col = _build_kind_detail_df(bre_audit, month_label, quarter_label)
    leg_grouped = _build_grouped_kind_summary(leg_detail, month_label, quarter_label, leg_market_col)
    bre_grouped = _build_grouped_kind_summary(bre_detail, month_label, quarter_label, bre_market_col)

    leg_parts = _build_part_detail_df(
        leg_records,
        source_key="month_part_rows_raw",
        kind="腿肉",
        material_spec_profile=material_spec_profile,
    )
    bre_parts = _build_part_detail_df(bre_records)
    leg_month_fs, leg_q_fs = _build_fresh_frozen_amounts(leg_records, kind="腿肉")
    bre_month_fs, bre_q_fs = _build_fresh_frozen_amounts(bre_records)
    leg_month_spec, leg_q_spec = _build_spec_amounts(
        leg_records,
        _leg_spec_group,
        kind="腿肉",
        material_spec_profile=material_spec_profile,
    )
    bre_month_spec, bre_q_spec = _build_spec_amounts(
        bre_records,
        _bre_spec_group,
        kind="胸肉",
        material_spec_profile=material_spec_profile,
    )
    material_specs = _build_material_spec_df(leg_records, bre_records, material_spec_profile=material_spec_profile)

    _fill_sheet1_summary(
        _ensure_sheet(wb, "Sheet1", index=0),
        leg_s1,
        bre_s1,
        month_label,
        baseline_label,
        quarter_label,
        factory_material_profile=factory_material_profile,
    )
    _fill_kind_sheet(wb["腿肉"], leg_detail, leg_grouped, leg_s1, month_label, quarter_label, baseline_label, "腿肉")
    _fill_kind_sheet(wb["胸肉"], bre_detail, bre_grouped, bre_s1, month_label, quarter_label, baseline_label, "胸肉")
    _fill_leg_ratio_sheet(wb["腿肉占比-1"], leg_parts, leg_month_fs, leg_q_fs, month_label, baseline_label)
    _fill_bre_ratio_sheet(wb["胸肉占比-12"], bre_parts, bre_month_fs, bre_q_fs, month_label, baseline_label)
    _fill_leg_plant_sheet(wb["腿肉分工厂-Q3"], leg_month_spec, leg_q_spec, month_label, baseline_label)
    _fill_bre_plant_sheet(wb["胸肉分工厂-Q3"], bre_month_spec, bre_q_spec, month_label, baseline_label)
    _fill_material_spec_sheet(wb["原料规格"], material_specs)
    _apply_output_layout(wb)
    return wb



if SKIP_STREAMLIT_UI:
    month_files = []
    q_files = []
    material_spec_file = None
    market_price_file = None
    factory_material_file = None
else:
    month_files = st.file_uploader("上传当期系统成本文件（月度或季度）", type=["xlsx"], accept_multiple_files=True)
    q_files = st.file_uploader("上传 Qx系统成本文件", type=["xlsx"], accept_multiple_files=True)
    material_spec_file = st.file_uploader("上传原料规格文件", type=["xlsx"], accept_multiple_files=False)
    factory_material_files = st.file_uploader("上传各厂原料比较表（多月时每月一份）", type=["xlsx"], accept_multiple_files=True)
    factory_material_file = factory_material_files[0] if factory_material_files else None
    market_price_file = st.file_uploader("上传行情价覆盖文件（可选）", type=["xlsx"], accept_multiple_files=False)


def calculate_period(month_files, q_files, material_spec_file, factory_material_file, market_price_file=None, *, period=None, use_reference_impacts=True, require_market_period=False):
    _clear_source_caches()
    run_started = datetime.now()
    run_timer = perf_counter()
    run_meta = {
        "run_id": run_started.strftime("%Y%m%d_%H%M%S"),
        "started_at": run_started.isoformat(timespec="seconds"),
        "status": "running",
        "month_files": [f.name for f in month_files],
        "q_files": [f.name for f in q_files],
    }
    if material_spec_file is not None:
        run_meta["material_spec_file"] = material_spec_file.name
    if factory_material_file is not None:
        run_meta["factory_material_file"] = factory_material_file.name
    if market_price_file is not None:
        run_meta["market_price_file"] = market_price_file.name

    try:
        if not SKIP_STREAMLIT_UI:
            st.info("处理中，请等待 1-3 分钟...")
        period = period or workbook_period(month_files[0])
        month_label = period_label(period).removesuffix("月")
        if any(workbook_period(f) != period for f in month_files):
            raise ValueError("单次计算只能包含一个完整期间")
        quarter_label = quarter_from_files(q_files)

        month_map = {normalize_plant_code(plant_from_name(f.name)): f for f in month_files}
        q_map = unique_baselines(q_files, lambda name: normalize_plant_code(plant_from_name(name)))
        if len(month_map) != len(month_files):
            raise ValueError("同一期间同一工厂重复上传")
        unmatched = set(month_map) - set(q_map)
        if unmatched:
            raise ValueError(f"当期工厂缺少基期文件：{sorted(unmatched)}")
        plants = sorted(set(month_map.keys()) & set(q_map.keys()))
        plant_codes = [normalize_plant_code(p) for p in plants]
        run_meta["month_plant_count"] = len(month_map)
        run_meta["q_plant_count"] = len(q_map)
        run_meta["matched_plant_count"] = len(plants)
        run_meta["matched_plants"] = plant_codes
        if not plants:
            raise ValueError("月文件与Q文件未匹配到相同工厂。")

        if material_spec_file is None:
            raise ValueError("请上传原料规格文件，物料规格将严格按该文件计算。")
        if factory_material_file is None:
            raise ValueError("请上传各厂原料比较表，Sheet1成品产成率绩效将按该表计算。")
        material_spec_profile = _load_material_spec_profile(material_spec_file)
        factory_material_profile = _load_factory_material_comparison_profile(
            factory_material_file,
            include_part_rows=False,
        )
        market_price_profile = _load_market_price_profile(market_price_file, period, require_market_period)
        if not use_reference_impacts:
            material_spec_profile["reference_impacts"] = {"lookup": {}, "warnings": []}
        reconciliation_warnings = (
            ((material_spec_profile or {}).get("reference_impacts") or {}).get("warnings") or []
        )
        run_meta["factory_material_sheet"] = factory_material_profile.get("sheet_name")
        run_meta["factory_material_warnings"] = factory_material_profile.get("warnings", [])
        run_meta["impact_reconciliation_warnings"] = reconciliation_warnings
        run_meta["market_price_override_rows"] = len((market_price_profile or {}).get("df", pd.DataFrame()))
        if reconciliation_warnings and not SKIP_STREAMLIT_UI:
            st.warning("校准数据存在异常：\n" + "\n".join(f"- {item}" for item in reconciliation_warnings[:20]))

        leg_records = []
        bre_records = []
        other_records = []
        special_records = []
        for plant in plants:
            plant_code = normalize_plant_code(plant)
            mf, qf = month_map[plant], q_map[plant]
            mx, qx = pd.ExcelFile(mf), pd.ExcelFile(qf)
            m_leg_tsc = read_tsc_df(mx, "腿肉")
            m_bre_tsc = read_tsc_df(mx, "胸肉")
            m_other_tsc = read_tsc_df(mx, "其他")
            m_special_tsc = read_tsc_df(mx, "特殊")
            q_leg_tsc = read_tsc_df(qx, "腿肉")
            q_bre_tsc = read_tsc_df(qx, "胸肉")
            q_other_tsc = read_tsc_df(qx, "其他")
            q_special_tsc = read_tsc_df(qx, "特殊")

            m_leg_part = read_part_df(mx, "腿肉")
            m_bre_part = read_part_df(mx, "胸肉")
            m_other_part = read_part_df(mx, "其他")
            m_special_part = read_part_df(mx, "特殊")
            q_leg_part = read_part_df(qx, "腿肉")
            q_bre_part = read_part_df(qx, "胸肉")
            q_other_part = read_part_df(qx, "其他")
            q_special_part = read_part_df(qx, "特殊")

            if m_leg_tsc is not None or q_leg_tsc is not None:
                m_rows_raw, m_map_code = parse_tsc(m_leg_tsc) if m_leg_tsc is not None else ([], {})
                q_rows_raw, q_map_code = parse_tsc(q_leg_tsc) if q_leg_tsc is not None else ([], {})
                m_total_rows = _extract_total_impact_rows(mf, "腿肉")
                m_rows = _replace_impact_rows(m_rows_raw, m_total_rows)
                q_rows = _replace_impact_rows(q_rows_raw, _extract_total_impact_rows(qf, "腿肉"))
                month_rows = m_rows if m_rows else q_rows
                code_map = dict(m_map_code)
                code_map.update(q_map_code)
                leg_market_map = dict(_extract_kind_market_impact_map("腿肉", mf, qf))
                leg_market_map.update(
                    _build_override_market_impact_map(
                        "腿肉",
                        m_rows if _has_month_actual_rows(m_rows) else month_rows,
                        plant_code,
                        market_price_profile=market_price_profile,
                    )
                )
                leg_month_parts_raw = parse_part(m_leg_part) if m_leg_part is not None else parse_part(q_leg_part)
                leg_q_parts_raw = parse_part(q_leg_part)
                leg_month_parts, leg_month_mats = _filter_parts_by_material_spec("腿肉", leg_month_parts_raw, material_spec_profile)
                leg_q_parts, leg_q_mats = _filter_parts_by_material_spec("腿肉", leg_q_parts_raw, material_spec_profile)
                leg_records.append(
                    {
                        "plant": plant_code,
                        "source_month_tsc_rows": m_rows,
                        "month_tsc_rows": month_rows,
                        "q_tsc_rows": q_rows,
                        "code_to_spec": code_map,
                        "month_part_rows_raw": leg_month_parts_raw,
                        "q_part_rows_raw": leg_q_parts_raw,
                        "month_part_rows": leg_month_parts,
                        "q_part_rows": leg_q_parts,
                        "allowed_mats": leg_month_mats | leg_q_mats,
                        "q_label": quarter_from_name(qf.name),
                        "market_impact_map": leg_market_map,
                        "fallback_actual_map": _extract_manual_actual_map(qf, "腿肉"),
                        "product_family_map": _extract_product_family_map(qf, "腿肉"),
                        "month_total_impact_map": _index_total_impact_rows(m_total_rows),
                    }
                )

            if m_bre_tsc is not None or q_bre_tsc is not None:
                m_rows_raw, m_map_code = parse_tsc(m_bre_tsc) if m_bre_tsc is not None else ([], {})
                q_rows_raw, q_map_code = parse_tsc(q_bre_tsc) if q_bre_tsc is not None else ([], {})
                m_total_rows = _extract_total_impact_rows(mf, "胸肉")
                m_rows = _replace_impact_rows(m_rows_raw, m_total_rows)
                q_rows = _replace_impact_rows(q_rows_raw, _extract_total_impact_rows(qf, "胸肉"))
                month_rows = m_rows if m_rows else q_rows
                code_map = dict(m_map_code)
                code_map.update(q_map_code)
                bre_market_map = dict(_extract_kind_market_impact_map("胸肉", mf, qf))
                bre_market_map.update(
                    _build_override_market_impact_map(
                        "胸肉",
                        m_rows if _has_month_actual_rows(m_rows) else month_rows,
                        plant_code,
                        market_price_profile=market_price_profile,
                    )
                )
                bre_month_parts = parse_part(m_bre_part) if m_bre_part is not None else parse_part(q_bre_part)
                bre_q_parts = parse_part(q_bre_part)
                bre_month_parts, bre_month_mats = _filter_parts_by_material_spec("胸肉", bre_month_parts, material_spec_profile)
                bre_q_parts, bre_q_mats = _filter_parts_by_material_spec("胸肉", bre_q_parts, material_spec_profile)
                bre_records.append(
                    {
                        "plant": plant_code,
                        "source_month_tsc_rows": m_rows,
                        "month_tsc_rows": month_rows,
                        "q_tsc_rows": q_rows,
                        "code_to_spec": code_map,
                        "month_part_rows": bre_month_parts,
                        "q_part_rows": bre_q_parts,
                        "allowed_mats": bre_month_mats | bre_q_mats,
                        "q_label": quarter_from_name(qf.name),
                        "market_impact_map": bre_market_map,
                        "fallback_actual_map": _extract_manual_actual_map(qf, "胸肉"),
                        "product_family_map": _extract_product_family_map(qf, "胸肉"),
                        "month_total_impact_map": _index_total_impact_rows(m_total_rows),
                    }
                )

            if (m_other_tsc is not None or q_other_tsc is not None
                    or "其他-全翅TSC" in mx.sheet_names or "其他-全翅TSC" in qx.sheet_names):
                m_rows_raw, m_map_code = parse_tsc(m_other_tsc) if m_other_tsc is not None else ([], {})
                q_rows_raw, q_map_code = parse_tsc(q_other_tsc) if q_other_tsc is not None else ([], {})
                m_total_rows = _extract_total_impact_rows(mf, "其他")
                m_rows = _replace_impact_rows(m_rows_raw, m_total_rows)
                q_rows = _replace_impact_rows(q_rows_raw, _extract_total_impact_rows(qf, "其他"))
                month_rows = m_rows if m_rows else q_rows
                code_map = dict(m_map_code)
                code_map.update(q_map_code)
                other_market_map = dict(_extract_market_impact_map(qf, "其他"))
                other_market_map.update(
                    _build_override_market_impact_map(
                        "其他",
                        m_rows if _has_month_actual_rows(m_rows) else month_rows,
                        plant_code,
                        market_price_profile=market_price_profile,
                    )
                )
                other_month_parts = parse_part(m_other_part) if m_other_part is not None else parse_part(q_other_part)
                other_q_parts = parse_part(q_other_part)
                other_month_parts, other_month_mats = _filter_parts_by_material_spec("其他", other_month_parts, material_spec_profile)
                other_q_parts, other_q_mats = _filter_parts_by_material_spec("其他", other_q_parts, material_spec_profile)
                other_allowed_mats = other_month_mats | other_q_mats
                other_product_family_map = _extract_product_family_map(qf, "其他")
                other_records.append(
                    {
                        "plant": plant_code,
                        "source_month_tsc_rows": m_rows,
                        "month_tsc_rows": month_rows,
                        "q_tsc_rows": q_rows,
                        "code_to_spec": code_map,
                        "month_part_rows": other_month_parts,
                        "q_part_rows": other_q_parts,
                        "allowed_mats": other_allowed_mats,
                        "q_label": quarter_from_name(qf.name),
                        "market_impact_map": other_market_map,
                        "fallback_actual_map": _extract_manual_actual_map(qf, "其他"),
                        "product_family_map": other_product_family_map,
                        "month_total_impact_map": _index_total_impact_rows(m_total_rows),
                    }
                )

                _merge_full_wing_record(other_records[-1], mf, qf, mx, qx)
                # 仅排除全翅分割组级记录，保留专用表中普通翅类物料的原有取值。
                record = other_records[-1]
                for key in ("source_month_tsc_rows", "month_tsc_rows", "q_tsc_rows",
                            "month_part_rows", "q_part_rows"):
                    record[key] = [row for row in record[key]
                                   if norm_code(row.get("修行后原料")) != "全翅分割"]
                for key in ("month_total_impact_map", "product_family_map", "code_to_spec"):
                    record[key].pop("全翅分割", None)
                if record.get("allowed_mats") is not None:
                    record["allowed_mats"].discard("全翅分割")

            if m_special_tsc is not None and m_special_part is not None:
                m_rows_raw, m_map_code = parse_tsc(m_special_tsc)
                q_rows_raw, q_map_code = parse_tsc(q_special_tsc) if q_special_tsc is not None else ([], {})
                m_total_rows = _extract_total_impact_rows(mf, "特殊")
                m_rows = _replace_impact_rows(m_rows_raw, m_total_rows)
                q_rows = _replace_impact_rows(q_rows_raw, _extract_total_impact_rows(qf, "特殊"))
                code_map = dict(m_map_code)
                code_map.update(q_map_code)
                special_month_parts = parse_part(m_special_part)
                special_q_parts = parse_part(q_special_part) if q_special_part is not None else []
                special_market_map = dict(_extract_kind_market_impact_map("特殊", mf, qf))
                special_market_categories = _special_market_category_by_material(
                    special_month_parts,
                    material_spec_profile,
                )
                special_market_map = _merge_special_market_impact_maps(
                    special_market_map,
                    _build_override_market_impact_map(
                        "特殊",
                        m_rows,
                        plant_code,
                        market_price_profile=market_price_profile,
                        market_scope="特殊",
                        market_category_by_material=special_market_categories,
                    )
                )
                special_record = {
                    "plant": plant_code,
                    "source_month_tsc_rows": m_rows,
                    "month_tsc_rows": m_rows,
                    "q_tsc_rows": q_rows,
                    "code_to_spec": code_map,
                    "month_part_rows": special_month_parts,
                    "q_part_rows": special_q_parts,
                    "allowed_mats": None,
                    "q_label": quarter_from_name(qf.name),
                    "market_impact_map": special_market_map,
                    "fallback_actual_map": _extract_manual_actual_map(mf, "特殊"),
                    "product_family_map": _extract_product_family_map(mf, "特殊"),
                    "calculation_kind_map": special_market_categories,
                    "month_total_impact_map": _index_total_impact_rows(m_total_rows),
                }
                # Keep all source materials; completeness is assessed per material in the audit.
                special_records.append(special_record)

        for record_kind, records in (
            ("腿肉", leg_records),
            ("胸肉", bre_records),
            ("其他", other_records),
            ("特殊", special_records),
        ):
            for record in records:
                _attach_reference_impacts(record, material_spec_profile, record_kind)

        _validate_part_material_coverage(leg_records, quarter_label, "腿肉")
        _validate_part_material_coverage(bre_records, quarter_label, "胸肉")
        _validate_part_material_coverage(other_records, quarter_label, "其他")
        leg_s1, leg_s2, leg_s3 = build_kind(
            leg_records,
            month_label,
            quarter_label,
            "腿肉",
            material_spec_profile=material_spec_profile,
        )
        bre_s1, bre_s2, bre_s3 = build_kind(
            bre_records,
            month_label,
            quarter_label,
            "胸肉",
            material_spec_profile=material_spec_profile,
        )
        other_s1, other_s2, other_s3 = build_kind(
            other_records,
            month_label,
            quarter_label,
            "其他",
            material_spec_profile=material_spec_profile,
        )
        leg_audit = build_audit_detail(leg_records, month_label, quarter_label, "腿肉")
        bre_audit = build_audit_detail(bre_records, month_label, quarter_label, "胸肉")
        other_audit = build_audit_detail(other_records, month_label, quarter_label, "其他")
        bre_s1 = bre_s1.rename(columns={"行情影响": "行情差异"})
        special_audit = build_audit_detail(special_records, month_label, quarter_label, "特殊")
        special_audit = special_audit.rename(columns={"行情影响": "行情差异"})
        special_s1 = build_special_product_family_summary(special_audit, month_label, quarter_label)
        run_meta["leg_record_count"] = len(leg_records)
        run_meta["bre_record_count"] = len(bre_records)
        run_meta["other_record_count"] = len(other_records)
        run_meta["special_record_count"] = len(special_records)
        run_meta["leg_rows"] = {"s1": int(len(leg_s1)), "s2": int(len(leg_s2)), "s3": int(len(leg_s3))}
        run_meta["bre_rows"] = {"s1": int(len(bre_s1)), "s2": int(len(bre_s2)), "s3": int(len(bre_s3))}
        run_meta["other_rows"] = {"s1": int(len(other_s1)), "s2": int(len(other_s2)), "s3": int(len(other_s3))}
        run_meta["audit_rows"] = {"leg": int(len(leg_audit)), "bre": int(len(bre_audit)), "other": int(len(other_audit))}
        run_meta["special_rows"] = {"s1": int(len(special_s1)), "audit": int(len(special_audit))}

        baseline_label = _display_baseline_label(q_files, quarter_label)
        leg_ratio_view = _rename_period_label_value(
            present(leg_s2, pct_cols=["冻品", "鲜品", "合计"]),
            quarter_label,
            baseline_label,
        )
        bre_ratio_view = _rename_period_label_value(
            present(bre_s2, pct_cols=["冻品", "鲜品", "合计"]),
            quarter_label,
            baseline_label,
        )
        leg_plant_view = _rename_period_label_value(
            present(leg_s3, pct_cols=[c for c in leg_s3.columns if c not in ("工厂", "月份")]),
            quarter_label,
            baseline_label,
        )
        bre_plant_view = _rename_period_label_value(
            present(bre_s3, pct_cols=[c for c in bre_s3.columns if c not in ("工厂", "月份")]),
            quarter_label,
            baseline_label,
        )
        other_ratio_view = _rename_period_label_value(
            present(other_s2, pct_cols=["冻品", "鲜品", "合计"]),
            quarter_label,
            baseline_label,
        )
        other_plant_view = _rename_period_label_value(
            present(other_s3, pct_cols=[c for c in other_s3.columns if c not in ("工厂", "月份")]),
            quarter_label,
            baseline_label,
        )
        t1, t2, t3, t4, t5, t6, t7, t8, t9, t10 = st.tabs(
            [
                f"腿肉-{month_label}月",
                f"胸肉-{month_label}月",
                f"其他-{month_label}月",
                f"特殊-{month_label}月",
                f"腿肉占比-{month_label}",
                f"胸肉占比-{month_label}",
                f"其他占比-{month_label}",
                f"腿肉分工厂-{baseline_label}",
                f"胸肉分工厂-{baseline_label}",
                f"其他分工厂-{baseline_label}",
            ]
        )
        with t1:
            st.dataframe(_center_display(present_s1(leg_s1, month_label, quarter_label, baseline_label)), width="stretch")
        with t2:
            st.dataframe(_center_display(present_s1(bre_s1, month_label, quarter_label, baseline_label)), width="stretch")
        with t3:
            st.dataframe(_center_display(present_s1(other_s1, month_label, quarter_label, baseline_label)), width="stretch")
        with t4:
            st.dataframe(_center_display(present_s1(special_s1, month_label, quarter_label, baseline_label)), width="stretch")
            if not special_audit.empty:
                excluded = special_audit[special_audit["是否纳入综合影响"] != "是"]
                if not excluded.empty:
                    st.warning("部分特殊物料数据不完整，已忽略并按有效物料正常累计；具体原因请在下载结果的“特殊核对”中查看。")
            elif not special_records:
                st.info("当期系统成本未识别到特殊物料，请检查原料清单的特殊分类及特殊明细/TSC。")
        with t5:
            st.dataframe(_center_display(leg_ratio_view), width="stretch")
        with t6:
            st.dataframe(_center_display(bre_ratio_view), width="stretch")
        with t7:
            st.dataframe(_center_display(other_ratio_view), width="stretch")
        with t8:
            st.dataframe(_center_display(leg_plant_view), width="stretch")
        with t9:
            st.dataframe(_center_display(bre_plant_view), width="stretch")
        with t10:
            st.dataframe(_center_display(other_plant_view), width="stretch")

        out = io.BytesIO()
        export_calculated_workbook(
            output_stream=out,
            month_label=month_label,
            quarter_label=quarter_label,
            baseline_label=baseline_label,
            leg_records=leg_records,
            bre_records=bre_records,
            other_records=other_records,
            leg_s1=leg_s1,
            bre_s1=bre_s1,
            other_s1=other_s1,
            leg_s2=leg_s2,
            bre_s2=bre_s2,
            other_s2=other_s2,
            leg_s3=leg_s3,
            bre_s3=bre_s3,
            other_s3=other_s3,
            leg_audit=leg_audit,
            bre_audit=bre_audit,
            other_audit=other_audit,
            material_spec_profile=material_spec_profile,
            factory_material_profile=factory_material_profile,
            special_records=special_records,
            special_s1=special_s1,
            special_audit=special_audit,
        )
        out_name = f"鲜冻品占比-{period}.xlsx"
        out_bytes = out.getvalue()
        st.download_button(
            "下载鲜冻品占比结果",
            data=out_bytes,
            file_name=out_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
        comparison_out_bytes, comparison_replaced_count = _materialize_factory_comparison(
            factory_material_file,
            out_bytes,
            period,
            reference_source=material_spec_file,
        )
        comparison_out_name = f"各厂原料比较表{period}VSQ4-回填.xlsx"

        st.download_button(
            "下载各厂原料比较表（汇总已回填）",
            data=comparison_out_bytes,
            file_name=comparison_out_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
        run_meta["comparison_writeback_cells"] = comparison_replaced_count

        run_meta["status"] = "success"
        run_meta["elapsed_sec"] = round(perf_counter() - run_timer, 3)
        run_meta["month_label"] = month_label
        run_meta["quarter_label"] = quarter_label
        append_run_log(run_meta)

    except Exception as e:
        run_meta["status"] = "failed"
        run_meta["elapsed_sec"] = round(perf_counter() - run_timer, 3)
        run_meta["error"] = str(e)
        try:
            append_run_log(run_meta)
        except Exception:
            pass
        raise
    finally:
        _clear_source_caches()
    return {key: value for key, value in locals().items() if key in ("period", "out_name", "out_bytes", "comparison_out_name", "comparison_out_bytes", "comparison_replaced_count", "leg_audit", "bre_audit", "other_audit", "special_audit", "leg_records", "bre_records", "other_records", "special_records", "material_spec_profile")}






















def calculate_batch(month_files, q_files, material_spec_file, comparisons, market_price_file=None):
    try:
        grouped = group_system_uploads(month_files, lambda name: normalize_plant_code(plant_from_name(name)))
        unique_baselines(q_files, lambda name: normalize_plant_code(plant_from_name(name)))
        comparisons = list(comparisons or [])
        factory_material_file = comparisons[0] if comparisons else None
        comparison_map = {}
        if len(grouped) > 1:
            for f in comparisons:
                key = filename_period(f.name)
                if key is None or key in comparison_map:
                    raise ValueError("多月原料比较表必须按年月命名，且每月仅一份")
                comparison_map[key] = f
            if set(grouped) - set(comparison_map):
                raise ValueError(f"缺少对应月份的各厂原料比较表：{sorted(set(grouped) - set(comparison_map))}")
            st.caption("多月处理中，原料规格表只用于规格映射，不复用其中单月校准金额。")
        results = []
        for key, files in grouped.items():
            result = calculate_period(files, q_files, material_spec_file, comparison_map.get(key, factory_material_file), market_price_file,
                                      period=key, use_reference_impacts=len(grouped) == 1 and '-' not in key, require_market_period=len(grouped) > 1)
            results.append(result)
        if len(results) > 1:
            performance, amounts, specs, manifest = [], [], [], []
            for result in results:
                key = result['period']
                for kind, stem in [('腿肉', 'leg'), ('胸肉', 'bre'), ('其他', 'other'), ('特殊', 'special')]:
                    audit = result[f'{stem}_audit']
                    if not audit.empty:
                        valid = audit.copy()
                        excluded = valid['是否纳入综合影响'] != '是'
                        metric_cols = [c for c in valid if c.endswith('影响') or c in ('扣除行情后采购绩效', '行情差异')]
                        valid.loc[excluded, metric_cols] = float('nan')
                        valid['分类'] = kind
                        valid['年月'] = key
                        performance.append(valid)
                    current, _ = _build_fresh_frozen_amounts(result[f'{stem}_records'], kind=kind)
                    for plant, values in current.items():
                        if plant != '合计':
                            amounts.append({'年月': key, '分类': kind, '工厂': plant, '冻品耗用量': values['冻品'], '鲜品耗用量': values['鲜品']})
                    if kind != '特殊':
                        current_specs, _ = _build_spec_amounts(result[f'{stem}_records'], _spec_group_fn_for_kind(kind), kind=kind, material_spec_profile=result['material_spec_profile'])
                        for plant, values in current_specs.items():
                            if plant != '合计':
                                specs.extend({'年月': key, '分类': kind, '工厂': plant, '规格': spec, '耗用量': qty} for spec, qty in values.items())
                manifest.extend({'年月': key, '源文件': f.name, '工厂': plant_from_name(f.name)} for f in grouped[key])
            cumulative = cumulative_performance(performance)
            ratios = cumulative_ratios(amounts)
            st.subheader('累计绩效（逐月金额加总）')
            st.dataframe(cumulative)
            st.subheader('累计鲜冻品结构（耗用量加权）')
            st.dataframe(ratios)
            archive_files = []
            for result in results:
                archive_files.append((result['out_name'], result['out_bytes']))
                if result.get('comparison_out_bytes'):
                    archive_files.append((result['comparison_out_name'], result['comparison_out_bytes']))
            data = batch_archive(archive_files,
                                 {'累计绩效': cumulative, '累计鲜冻结构': ratios, '累计规格结构': cumulative_spec_ratios(specs), '逐月物料绩效': pd.concat(performance, ignore_index=True) if performance else pd.DataFrame(), '逐月鲜冻量': pd.DataFrame(amounts), '导入清单': pd.DataFrame(manifest)})
            st.download_button('下载全部月份及累计汇总', data=data, file_name='鲜冻品多月结果.zip', mime='application/zip')
    except Exception as exc:
        raise
    return {'results': results, 'cumulative': locals().get('cumulative'), 'ratios': locals().get('ratios'), 'archive': locals().get('data')}


if month_files and q_files:
    try:
        calculate_batch(month_files, q_files, material_spec_file, factory_material_files, market_price_file)
    except Exception as exc:
        st.error(f'处理失败：{exc}')
