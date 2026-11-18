import io
import re
import unicodedata
from pathlib import Path
import pandas as pd
import streamlit as st
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

st.set_page_config(page_title='TSC 计算模型', layout='wide')

st.title('计算模型')

HIDE_COLS = ['半成品入库量', '调整后实际量', '调整后实际额', '碎肉量', '辅助']
FMT_DISPLAY = {
    '修形前原料综合耗用单价': '{:.2f}',
    '半成品原料成本': '{:.2f}',
    '半成品修形人工成本': '{:.2f}',
    '半成品总成本': '{:.2f}',
    '修形利用率': '{:.0%}',
    '损耗率': '{:.0%}',
}

TSC_COST_DISPLAY_COLS = [
    '修形前原料综合耗用单价',
    '半成品原料成本',
    '半成品修形人工成本',
    '半成品总成本',
]

TSC_BYPRODUCT_EVIDENCE_COLS = [
    '规格外占比', '淤血断骨占比', '规格外系数', '淤血断骨系数',
]

DEFAULT_MONTH_LABEL = '11月'
DEFAULT_QUARTER_LABEL = 'Q3'
VALID_QUARTER_LABELS = {'Q1', 'Q2', 'Q3', 'Q4'}
MONTH_CODE_PATTERN = re.compile(r'(\d{4})')
MONTH_FALLBACK_PATTERN = re.compile(r'(\d{1,2})')
QUARTER_PATTERN = re.compile(r'(Q[1-4])', re.IGNORECASE)
TSC_QUARTER_ROW_PATTERN = re.compile(r'^(Q[1-4])(实际单价|规格占比)$', re.IGNORECASE)
COLUMN_ALIAS_MAP = {
    '物料号': ['物料编号', '物料编码', '物料代码', '物料'],
    '物料描述': ['物料名称', '品名', '物料规格'],
    '原料号': ['原料编号', '原料编码', '原料代码', '原料'],
    '原料描述': ['原料名称', '原料规格', '原料品名'],
    '入库数量': ['入库量', '入库数量(kg)', '入库数量（kg）'],
    '入库金额': ['入库金额(元)', '入库金额（元）', '入库金额含税'],
    '实际数量': ['实际量', '实际数量(kg)', '实际数量（kg）'],
    '实际金额': ['实际金额(元)', '实际金额（元）', '实际金额含税'],
    '配方数量': ['配方量', '配方用量', '配方数量(kg)', '配方数量（kg）'],
}
BYPRODUCT_FACTOR_FILE_NAME = '副产品计价原则系数表.xlsx'
MARKET_PRICE_SHEET_NAME = '行情价覆盖'
TSC_REFERENCE_METRIC_KEYS = [
    '修形前原料综合耗用单价',
    '修形利用率',
    '损耗率',
    '半成品原料成本',
    '半成品修形人工成本',
    '半成品总成本',
]
FIXED_OTHER_SCRAP_FACTORS = {}

LEG_TSC_SPECS = [
    '无规格', '80g', '110G', '120g以上', '150g以上',
    '120-170g', '170-220', '245-285g', '其他规格',
]
BREAST_TSC_SPECS = [
    '无规格', '180g以上', '180-220g', '200g', '220g以上', '220-260g',
    '260g以上', '200-300', '220-300', '260-300g', '300g', '170-220g',
    '其他规格',
]
TSC_USAGE_SPECS = {
    '腿肉': LEG_TSC_SPECS,
    '胸肉': BREAST_TSC_SPECS,
    '特殊': BREAST_TSC_SPECS,
    '其他': [],
}
BUILTIN_TSC_CATEGORIES = {'腿肉', '胸肉', '其他', '特殊'}
INVALID_EXCEL_SHEET_CHARS = re.compile(r'[\\/*?:\[\]]')


def _tsc_layout_category(category):
    category = str(category or '').strip()
    return category if category in BUILTIN_TSC_CATEGORIES else '其他'


def _validate_output_category(category):
    category = str(category or '').strip()
    if not category:
        raise ValueError('特殊分类不能为空白')
    if INVALID_EXCEL_SHEET_CHARS.search(category):
        raise ValueError(f'特殊分类“{category}”包含 Excel 工作表非法字符 \\ / * ? : [ ]')
    if len(category) > 31 or len(f'{category}TSC') > 31:
        raise ValueError(f'特殊分类“{category}”过长：分类名加 TSC 后不能超过 31 个字符')
    return category


def _is_custom_category(category):
    category = str(category or '').strip()
    return bool(category) and category not in BUILTIN_TSC_CATEGORIES


def _include_detail_material(material_no, category):
    """Allow explicit custom groups such as 全翅分割 alongside 3900 materials."""
    material_no = _normalize_mat(material_no)
    return str(material_no).startswith('3900') or _is_custom_category(category)


def _deduplicate_synthetic_labor_rows(labor_rows, category):
    """Keep one complete labor summary row for each custom synthetic material."""
    if (
        labor_rows is None
        or labor_rows.empty
        or not _is_custom_category(category)
        or '物料号' not in labor_rows.columns
    ):
        return labor_rows.copy() if labor_rows is not None else labor_rows

    out = labor_rows.copy()
    normalized = out['物料号'].apply(_normalize_mat)
    is_synthetic = ~normalized.astype(str).str.startswith('3900')
    repeated_synthetic = is_synthetic & normalized.duplicated(keep='first')
    return out.loc[~repeated_synthetic].copy()


def _fresh_frozen_from_desc(value):
    text = _clean_colname(value) if value is not None else ''
    if '冻品' in text or text.endswith('冻'):
        return '冻品'
    if '鲜品' in text or text.endswith('鲜'):
        return '鲜品'
    return None


SELF_PROCESSED_BUCKET = '自加工（鲜冻未区分）'


def _raw_usage_kind(metadata, description):
    """Prefer explicit fresh/frozen evidence; never guess it for self-processing."""
    kind = metadata.get('fresh_frozen') or _fresh_frozen_from_desc(description)
    if kind:
        return kind
    if '自加工' in str(description or '') or '自加工' in str(metadata.get('description', '')):
        return SELF_PROCESSED_BUCKET
    return None


def _normalize_spec_text(value):
    if value is None or pd.isna(value):
        return ''
    text = str(value).strip().replace('～', '-').replace('—', '-').replace('–', '-')
    text = re.sub(r'\s+', '', text)
    return text.lower()


def _normalize_spec_bucket(category, spec_value, raw_desc=''):
    category = _tsc_layout_category(category)
    specs = TSC_USAGE_SPECS.get(category, [])
    if not specs:
        return ''
    source = _normalize_spec_text(spec_value)
    if not source:
        source = _normalize_spec_text(raw_desc)
    aliases = {
        '无规格': {'无规格', '无规', '不限规格'},
        '80g': {'80g', '80克'},
        '110G': {'110g', '110克'},
        '120g以上': {'120g以上', '120克以上', '≥120g', '120g+'},
        '150g以上': {'150g以上', '150克以上', '≥150g', '150g+'},
        '120-170g': {'120-170g', '120-170克'},
        '170-220': {'170-220', '170-220g', '170-220克'},
        '245-285g': {'245-285g', '245-285克'},
        '180g以上': {'180g以上', '180克以上', '≥180g', '180g+'},
        '180-220g': {'180-220g', '180-220克'},
        '200g': {'200g', '200克'},
        '220g以上': {'220g以上', '220克以上', '≥220g', '220g+'},
        '220-260g': {'220-260g', '220-260克'},
        '260g以上': {'260g以上', '260克以上', '≥260g', '260g+'},
        '200-300': {'200-300', '200-300g', '200-300克'},
        '220-300': {'220-300', '220-300g', '220-300克'},
        '260-300g': {'260-300g', '260-300克'},
        '300g': {'300g', '300克'},
        '170-220g': {'170-220g', '170-220克'},
    }
    for spec in specs:
        if spec == '其他规格':
            continue
        normalized_aliases = {_normalize_spec_text(v) for v in aliases.get(spec, {spec})}
        if source in normalized_aliases:
            return spec
        if any(a and a in source for a in sorted(normalized_aliases, key=len, reverse=True)):
            return spec
    return '其他规格'


def _tsc_matrix_columns(category):
    category = _tsc_layout_category(category)
    specs = TSC_USAGE_SPECS.get(category, [])
    if category == '其他':
        return ['鲜品', '冻品', SELF_PROCESSED_BUCKET, '鲜冻品合计']
    columns = []
    for kind in ('鲜品', '冻品'):
        columns.extend(f'{kind}|{spec}' for spec in specs)
        columns.append(f'{kind}合计')
    columns.extend([SELF_PROCESSED_BUCKET, '累计'])
    return columns


def _load_raw_spec_metadata(tsc_file):
    """Read 原料号 -> category/spec/description/fresh-frozen from 原料规格."""
    try:
        df = pd.read_excel(_as_bytes_io(tsc_file), sheet_name='原料规格', header=None)
    except Exception:
        return {}
    header_row = None
    header_map = {}
    for r in range(min(len(df), 30)):
        values = [_clean_colname(v) for v in df.iloc[r].tolist()]
        code_col = _find_tsc_header_col(values, ['物料号', '原料号', '物料编码', '原料编码'])
        spec_col = _find_tsc_header_col(values, ['规格'])
        if code_col is not None and spec_col is not None:
            header_row = r
            header_map = {
                'code': code_col,
                'spec': spec_col,
                'category': _find_tsc_header_col(values, ['分类', '部位']),
                'desc': _find_tsc_header_col(values, ['原料描述', '物料描述', '原料名称', '物料名称']),
                'fresh_frozen': _find_tsc_header_col(values, ['鲜冻属性', '鲜冻品', '鲜冻']),
            }
            break
    if header_row is None:
        return {}
    out = {}
    for r in range(header_row + 1, len(df)):
        code = _normalize_mat(df.iat[r, header_map['code']])
        if not code:
            continue
        desc_col = header_map.get('desc')
        ff_col = header_map.get('fresh_frozen')
        desc = '' if desc_col is None or pd.isna(df.iat[r, desc_col]) else str(df.iat[r, desc_col]).strip()
        ff_value = '' if ff_col is None or pd.isna(df.iat[r, ff_col]) else str(df.iat[r, ff_col]).strip()
        category_col = header_map.get('category')
        category = '' if category_col is None or pd.isna(df.iat[r, category_col]) else str(df.iat[r, category_col]).strip()
        spec_val = df.iat[r, header_map['spec']]
        out[code] = {
            'category': category,
            'spec': '' if pd.isna(spec_val) else str(spec_val).strip(),
            'description': desc,
            'fresh_frozen': _fresh_frozen_from_desc(ff_value) or _fresh_frozen_from_desc(desc),
        }
    return out


def _aggregate_tsc_usage_rows(rows, category, raw_metadata=None, raw_desc_map=None):
    """Aggregate positive raw usage into stable fresh/frozen specification keys."""
    raw_metadata = raw_metadata or {}
    raw_desc_map = raw_desc_map or {}
    layout_category = _tsc_layout_category(category)
    matrix_cols = _tsc_matrix_columns(layout_category)
    qty_by_key = {key: 0.0 for key in matrix_cols}
    amt_by_key = {key: 0.0 for key in matrix_cols}
    unknown_fresh_frozen = []
    for _, row in rows.iterrows():
        code = _normalize_mat(row.get('原料号_raw', row.get('原料号', '')))
        qty = float(row.get('正向数量', 0) or 0)
        amt = float(row.get('正向金额', 0) or 0)
        if qty <= 0 or code == '人工费用':
            continue
        meta = raw_metadata.get(code, {})
        desc = raw_desc_map.get(code, '') or meta.get('description', '')
        kind = _raw_usage_kind(meta, desc)
        if not kind:
            unknown_fresh_frozen.append((code, desc))
            continue
        key = kind if layout_category == '其他' or kind == SELF_PROCESSED_BUCKET else f'{kind}|{_normalize_spec_bucket(layout_category, meta.get("spec"), desc)}'
        qty_by_key[key] = qty_by_key.get(key, 0.0) + qty
        amt_by_key[key] = amt_by_key.get(key, 0.0) + amt
    if unknown_fresh_frozen:
        details = '；'.join(f'{code}（{desc or "无描述"}）' for code, desc in unknown_fresh_frozen)
        raise ValueError(f'以下原料无法识别鲜品/冻品属性，已阻止导出：{details}')
    return qty_by_key, amt_by_key


def _is_display_number(val):
    return isinstance(val, (int, float)) and not isinstance(val, bool) and not pd.isna(val)


def _normalize_display_zero(val):
    if _is_display_number(val) and abs(val) < 1e-12:
        return 0.0
    return val


def _format_display_number(val, fmt='{:.2f}'):
    if val is None or val == '' or pd.isna(val):
        return ''
    val = _normalize_display_zero(val)
    if _is_display_number(val):
        text = fmt.format(abs(val))
        return f'({text})' if val < 0 else text
    return val


def _format_display_percent(val, decimals=0):
    if val is None or val == '' or pd.isna(val):
        return ''
    val = _normalize_display_zero(val)
    if _is_display_number(val):
        text = f'{abs(val):.{decimals}%}'
        return f'({text})' if val < 0 else text
    return val


def _format_tsc_display(df):
    """Format the Streamlit preview with row-aware TSC units.

    The same physical columns hold percentages on price/difference rows and
    currency impacts on impact rows, so a whole-column Styler format is wrong.
    """
    if df is None or df.empty:
        return df
    out = df.copy()
    out = out.where(pd.notna(out), '')

    row_type = out['行类型'].astype(str) if '行类型' in out.columns else pd.Series('', index=out.index)
    impact_mask = row_type.eq('对半成品成本的影响')
    diff_mask = row_type.eq('差异')

    for col in TSC_COST_DISPLAY_COLS:
        if col in out.columns:
            out[col] = out[col].apply(_format_display_number)

    if '修形利用率' in out.columns:
        out.loc[~impact_mask, '修形利用率'] = out.loc[~impact_mask, '修形利用率'].apply(
            lambda x: _format_display_percent(x, 0)
        )
        out.loc[impact_mask, '修形利用率'] = out.loc[impact_mask, '修形利用率'].apply(
            _format_display_number
        )

    if '损耗率' in out.columns:
        out.loc[~impact_mask & ~diff_mask, '损耗率'] = out.loc[~impact_mask & ~diff_mask, '损耗率'].apply(
            lambda x: _format_display_percent(x, 0)
        )
        out.loc[diff_mask, '损耗率'] = out.loc[diff_mask, '损耗率'].apply(
            lambda x: _format_display_percent(x, 1)
        )
        out.loc[impact_mask, '损耗率'] = out.loc[impact_mask, '损耗率'].apply(_format_display_number)

    return out

with st.sidebar:
    st.header('输入文件')
    file_compare = st.file_uploader('基础表', type=['xlsx'])
    file_rawlist = st.file_uploader('原料清单.xlsx', type=['xlsx'])
    file_q3 = st.file_uploader('系统成本', type=['xlsx'])
    file_map = st.file_uploader('半成品对应成品.xlsx', type=['xlsx'])
    file_market_price = st.file_uploader('行情价', type=['xlsx'])
    file_byproduct_fixed = st.file_uploader(
        '单一固定系数表（旧三列表）',
        type=['xlsx'],
        key='byproduct_fixed_factor',
        help='物料号、物料描述、系数。腿肉、胸肉及旧单系数规则使用此表。'
    )
    file_byproduct_dual = st.file_uploader(
        '双系数表（规格外/淤血断骨）',
        type=['xlsx'],
        key='byproduct_dual_factor',
        help='必须包含物料号、规格外系数、淤血断骨系数三列。双系数表优先于单一固定系数表。'
    )

def _find_header_row(df, keyword):
    keyword = _clean_colname(keyword)
    for i in range(min(len(df), 50)):
        row = df.iloc[i].astype(str).apply(_clean_colname)
        if row.str.contains(keyword, regex=False).any():
            return i
    return None


def _normalize_mat(val):
    if pd.isna(val):
        return ''
    if isinstance(val, (int,)):
        return str(val)
    if isinstance(val, float):
        if val.is_integer():
            return str(int(val))
        return str(val).rstrip('0').rstrip('.')
    s = str(val).strip()
    if s.endswith('.0'):
        s = s[:-2]
    return s


def _clean_colname(val):
    s = str(val).strip()
    s = re.sub(r'\s+', '', s)
    return s


def _filename_stem(name):
    return str(name).rsplit('.', 1)[0]


def _extract_month_number(text):
    text = str(text)
    month_match = MONTH_CODE_PATTERN.search(text)
    if month_match:
        month_num = int(month_match.group(1)[-2:])
        if 1 <= month_num <= 12:
            return month_num
    fallback_match = MONTH_FALLBACK_PATTERN.search(text)
    if fallback_match:
        month_num = int(fallback_match.group(1))
        if 1 <= month_num <= 12:
            return month_num
    return None


def _match_tsc_row_label(label, target):
    label_clean = _clean_colname(label)
    target_clean = _clean_colname(target)
    if label_clean == target_clean:
        return True
    alias_map = {
        '25年实际单价': {'25实际单价'},
        '25实际单价': {'25年实际单价'},
    }
    return label_clean in {_clean_colname(v) for v in alias_map.get(target_clean, set())}


def _find_tsc_header_col(row, aliases):
    clean_aliases = [_clean_colname(a) for a in aliases]
    for alias in clean_aliases:
        if alias in row:
            return row.index(alias)
    return None


TSC_FIELD_ALIASES = {
    '修行后原料': ['修行后原料', '修形后原料', '物料号'],
    '使用半成品规格': ['使用半成品规格', '半成品规格'],
    '行类型': ['行类型', '项目', '类别'],
    '影响口径': ['影响口径', '口径'],
    '综合单价': ['综合单价'],
    '修形前原料综合耗用单价': ['修形前原料综合耗用单价'],
    '修形利用率': ['修形利用率'],
    '损耗率': ['损耗率'],
    '半成品原料成本': ['半成品原料成本'],
    '半成品修形人工成本': ['半成品修形人工成本', '人工', '人工成本'],
    '半成品总成本': ['半成品总成本'],
    '半成品入库量': ['半成品入库量', '半成品入库产量'],
    'BOM': ['BOM'],
    'BOM占比': ['BOM占比'],
    '折扣比例': ['折扣比例'],
}


def _build_tsc_field_col_map(df, max_rows=12):
    field_cols = {}
    header_rows = []
    for i in range(min(len(df), max_rows)):
        row = [_clean_colname(v) for v in df.iloc[i].tolist()]
        hits = 0
        for field, aliases in TSC_FIELD_ALIASES.items():
            col = _find_tsc_header_col(row, aliases)
            if col is not None:
                # The first seen header wins; this mirrors Excel's visible table
                # header and prevents later repeated labels from shifting fields.
                field_cols.setdefault(field, col)
                hits += 1
        if hits:
            header_rows.append(i)
    if '行类型' not in field_cols:
        best_col = None
        best_score = 0
        max_scan_rows = min(len(df), 80)
        for c in range(df.shape[1]):
            score = 0
            for r in range(max_rows, max_scan_rows):
                val = _clean_colname(df.iat[r, c])
                if (
                    _match_tsc_row_label(val, '25年实际单价')
                    or _match_tsc_row_label(val, '本月实际单价')
                    or '实际单价' in val
                    or '规格占比' in val
                    or val == '差异'
                    or val == '对半成品成本的影响'
                ):
                    score += 1
            if score > best_score:
                best_score = score
                best_col = c
        if best_col is not None and best_score > 0:
            field_cols['行类型'] = best_col
    if '影响口径' not in field_cols and '行类型' in field_cols:
        label_col = field_cols['行类型']
        for c in range(label_col + 1, min(df.shape[1], label_col + 4)):
            values = {
                _clean_colname(df.iat[r, c])
                for r in range(min(len(df), 120))
                if not _is_missing_number(df.iat[r, c])
            }
            if {'单位成本', '总成本'} & values:
                field_cols['影响口径'] = c
                break
    return field_cols, header_rows


def _is_tsc_header_row(row):
    header_keys = set()
    for aliases in TSC_FIELD_ALIASES.values():
        header_keys.update(_clean_colname(a) for a in aliases)
    return bool(set(row) & header_keys)


def _tsc_raw_header_code(val):
    code = _normalize_mat(val)
    return code if code.isdigit() else ''


def _resolve_tsc_key_columns(df):
    default = {'key_row': 0, 'mat_col': 2, 'label_col': 4, 'impact_col': 5}
    field_cols, header_rows = _build_tsc_field_col_map(df)
    mat_col = field_cols.get('修行后原料')
    label_col = field_cols.get('行类型')
    impact_col = field_cols.get('影响口径')
    if mat_col is not None and label_col is not None:
        return {
            'key_row': max(header_rows) if header_rows else 0,
            'mat_col': mat_col,
            'label_col': label_col,
            'impact_col': impact_col,
        }
    spec_col = field_cols.get('使用半成品规格')
    if mat_col is not None and spec_col is not None:
        label_col = spec_col + 1 if spec_col + 1 < df.shape[1] else 4
        impact_col = label_col + 1 if label_col + 1 < df.shape[1] else None
        return {
            'key_row': max(header_rows) if header_rows else 0,
            'mat_col': mat_col,
            'label_col': label_col,
            'impact_col': impact_col,
        }

    for i in range(min(len(df), 12)):
        row = [_clean_colname(v) for v in df.iloc[i].tolist()]
        mat_col = _find_tsc_header_col(row, TSC_FIELD_ALIASES['修行后原料'])
        if mat_col is None:
            continue
        label_col = _find_tsc_header_col(row, TSC_FIELD_ALIASES['行类型'])
        impact_col = _find_tsc_header_col(row, TSC_FIELD_ALIASES['影响口径'])
        if label_col is not None:
            return {'key_row': i, 'mat_col': mat_col, 'label_col': label_col, 'impact_col': impact_col}
        spec_col = _find_tsc_header_col(row, TSC_FIELD_ALIASES['使用半成品规格'])
        if spec_col is not None:
            label_col = spec_col + 1 if spec_col + 1 < len(row) else 4
            impact_col = label_col + 1 if label_col + 1 < len(row) else None
            return {'key_row': i, 'mat_col': mat_col, 'label_col': label_col, 'impact_col': impact_col}
    return default


def _resolve_tsc_raw_layout(df):
    raw_row = None
    field_cols, _ = _build_tsc_field_col_map(df)
    comp_col = field_cols.get('综合单价')
    metric_key = '修形前原料综合耗用单价'
    for i in range(min(len(df), 12)):
        row = [_clean_colname(v) for v in df.iloc[i].tolist()]
        digit_cols = [c for c, v in enumerate(df.iloc[i].tolist()) if _tsc_raw_header_code(v)]
        if digit_cols and (metric_key in row or '综合单价' in row):
            raw_row = i
            break
    if raw_row is None:
        comp_row = _find_header_row(df, '综合单价')
        if comp_row is not None and comp_row > 0:
            raw_row = comp_row - 1
    spec_row = None
    if raw_row is not None and raw_row + 1 < len(df):
        next_row = [_clean_colname(v) for v in df.iloc[raw_row + 1].tolist()]
        spec_row = None if _is_tsc_header_row(next_row) else raw_row + 1
    if comp_col is None:
        comp_row = _find_header_row(df, '综合单价')
        if comp_row is not None:
            row = [_clean_colname(v) for v in df.iloc[comp_row].tolist()]
            for c, val in enumerate(row):
                if val == '综合单价':
                    comp_col = c
                    break
    return raw_row, spec_row, comp_col


def _get_tsc_lookup_context(df):
    if df is None:
        return None
    cache_key = '_tsc_lookup_context'
    cached = getattr(df, 'attrs', {}).get(cache_key)
    if cached is not None:
        return cached
    field_cols, header_rows = _build_tsc_field_col_map(df)
    key_cols = _resolve_tsc_key_columns(df)
    raw_row, spec_row, comp_col = _resolve_tsc_raw_layout(df)
    start_row = max(
        (max(header_rows) + 1) if header_rows else 0,
        key_cols.get('key_row', 0) + 1,
        (spec_row + 1) if spec_row is not None else 0,
    )
    context = {
        'field_cols': field_cols,
        'header_rows': header_rows,
        'key_cols': key_cols,
        'raw_row': raw_row,
        'spec_row': spec_row,
        'comp_col': comp_col,
        'start_row': start_row,
    }
    df.attrs[cache_key] = context
    return context


def _load_rawlist(rawlist_file):
    sheets = pd.read_excel(rawlist_file, sheet_name=None)
    frames = []
    for sheet_name, df in sheets.items():
        df = df.copy()
        df.columns = [_clean_colname(c) for c in df.columns]
        if '原料号' in df.columns and '部位' in df.columns:
            if '原料描述' not in df.columns:
                df['原料描述'] = ''
            if '特殊分类' not in df.columns:
                df['特殊分类'] = ''
            frames.append(df[['原料号', '原料描述', '部位', '特殊分类']])
    if not frames:
        return pd.DataFrame(columns=['原料号', '原料描述', '部位', '特殊分类'])
    raw = pd.concat(frames, ignore_index=True)
    raw['原料号'] = raw['原料号'].apply(_normalize_mat)
    raw['原料描述'] = raw['原料描述'].fillna('').astype(str).str.strip()
    raw['部位'] = raw['部位'].fillna('').astype(str).str.strip()
    raw['特殊分类'] = raw['特殊分类'].fillna('').astype(str).str.strip()
    conflict_rows = []
    for material_no, group in raw.groupby('原料号', dropna=False):
        categories = sorted({v for v in group['特殊分类'] if v})
        if len(categories) > 1:
            conflict_rows.append(f'{material_no}: {" / ".join(categories)}')
    if conflict_rows:
        raise ValueError(f'原料清单存在同一物料号的分类冲突：{"；".join(conflict_rows)}')
    for category in sorted({v for v in raw['特殊分类'] if v}):
        _validate_output_category(category)
    raw['_has_custom_category'] = raw['特殊分类'].ne('')
    raw = (
        raw.sort_values('_has_custom_category')
        # A synthetic group key may intentionally repeat with different
        # descriptions, e.g. seven rows named 全翅分割.  Keep those rows so
        # each source material can be matched and consolidated.
        .drop_duplicates(subset=['原料号', '原料描述'], keep='last')
        .drop(columns=['_has_custom_category'])
        .reset_index(drop=True)
    )
    return raw


def _apply_rawlist_group_rules(df, rawlist):
    """Replace source material ids with synthetic group keys by exact description."""
    if df.empty or rawlist.empty or '原料描述' not in rawlist.columns:
        return df
    source_ids = set(df['物料号'].apply(_normalize_mat))
    rules = rawlist[
        rawlist['特殊分类'].fillna('').astype(str).str.strip().ne('')
        & rawlist['原料描述'].fillna('').astype(str).str.strip().ne('')
        & ~rawlist['原料号'].apply(_normalize_mat).isin(source_ids)
    ].copy()
    if rules.empty:
        return df

    description_to_materials = {}
    source_headers = df[
        df['物料描述'].fillna('').astype(str).str.strip().ne('')
    ][['物料号', '物料描述']].drop_duplicates()
    for _, row in source_headers.iterrows():
        description_to_materials.setdefault(_clean_colname(row['物料描述']), set()).add(
            _normalize_mat(row['物料号'])
        )

    source_to_group = {}
    conflicts = []
    for _, rule in rules.iterrows():
        group_key = _normalize_mat(rule['原料号'])
        description_key = _clean_colname(rule['原料描述'])
        for source_material in description_to_materials.get(description_key, set()):
            existing = source_to_group.get(source_material)
            if existing and existing != group_key:
                conflicts.append(f'{source_material}: {existing} / {group_key}')
            source_to_group[source_material] = group_key
    if conflicts:
        raise ValueError(f'原料清单的描述汇总规则存在冲突：{"；".join(sorted(set(conflicts)))}')
    if not source_to_group:
        return df

    out = df.copy()
    normalized = out['物料号'].apply(_normalize_mat)
    out['物料号'] = normalized.map(source_to_group).fillna(normalized)
    return out


def _category_from_part(part):
    if part == '腿类':
        return '腿肉'
    if part == '胸类':
        return '胸肉'
    return '其他'


def _calculation_category_from_rawlist(part, special_category=''):
    custom_category = str(special_category or '').strip()
    return _validate_output_category(custom_category) if custom_category else _category_from_part(part)


def _tsc_sheet_name_for_category(category):
    category = str(category or '').strip()
    return {
        '腿肉': '腿肉TSC',
        '胸肉': '胸肉TSC',
        '其他': '其他TSC',
        '特殊': '特殊TSC',
    }.get(category, f'{category}TSC')


def _scrap_factor_for_other_desc(desc, material_no='', default=1.00):
    s = str(desc or '').strip()
    mat = _normalize_mat(material_no)
    if mat == '31003117' or '鸡背肉/B级品' in s:
        return 0.20
    if mat == '31003835' or '鸡背肉/5-14g' in s:
        return 0.70
    if '胸' in s and '碎' in s:
        return 0.70
    if '腿' in s and '碎' in s:
        return 0.95
    if '地角料' in s:
        return 1.00
    if '鸡小胸' in s:
        return 0.70
    if '翅中' in s:
        return 0.50
    if '翅根' in s:
        return 0.65
    if '琵琶' in s:
        return 0.65
    if '牛' in s:
        return 0.80
    if '猪' in s:
        return 1.00
    return default


def _byproduct_type_from_desc(desc, material_no='', product_desc=''):
    """Classify negative byproducts using descriptions, never template mappings."""
    s = str(desc or '').strip()
    product = str(product_desc or '').strip()
    if any(k in s for k in ('规格外', '超规格', '外形不符', '规格不符', '不符合规格', 'B级品', 'B极品')):
        return '规格外'
    if any(k in s for k in ('淤血', '断骨')):
        return '淤血断骨'
    bone_in_cues = (
        '带骨', '全翅', '鸡翅', '翅中', '翅根', '翅尖', '琵琶腿', '鸡腿',
        '鸭翅', '鸭腿', '鸡爪', '凤爪', '鸡架', '鸭架', '排骨',
    )
    if any(k in product for k in bone_in_cues):
        return '规格外'
    return None


def _priced_byproduct_profile(v):
    """One complete priced profile shared by actual cost and the bridge."""
    qty = v.get('调整后实际量', 0.0)
    if not qty:
        return None
    lines = v.get('副产品计价明细', [])
    if any(k is None for _, k, _, _ in lines):
        return None
    return [(q / qty, k) for q, k, _, _ in lines]


def _current_tsc_raw_cost(v, price, util, loss, factor):
    if not _uses_byproduct_profile_bridge(v['分类']):
        return _tsc_raw_cost_by(price, util, loss, factor)
    profile = _priced_byproduct_profile(v)
    if profile is None or price is None or util in (None, 0):
        return None
    return price * (1 - sum(s * k for s, k in profile)) / util


def _factor_pair(value, default=None):
    """Normalize legacy scalar and new two-factor values."""
    if isinstance(value, dict):
        spec = _to_optional_float(value.get('规格外'))
        bone = _to_optional_float(value.get('淤血断骨'))
        if spec is None:
            spec = bone
        if bone is None:
            bone = spec
        return {'规格外': spec if spec is not None else default,
                '淤血断骨': bone if bone is not None else default}
    val = _to_optional_float(value)
    if val is None:
        val = default
    return {'规格外': val, '淤血断骨': val}


def _factor_for_type(value, subtype, default=None):
    pair = _factor_pair(value, default=default)
    return pair.get(subtype) if subtype in pair else default


def _factor_scalar(value, default=None):
    pair = _factor_pair(value, default=default)
    vals = [v for v in pair.values() if v is not None]
    return sum(vals) / len(vals) if vals else default


def _scrap_factor_for_category(category, material_desc='', material_no='', has_negative=True, other_factor=None, material_factor=None):
    if material_factor not in (None, ''):
        try:
            return float(material_factor)
        except Exception:
            pass
    cat = str(category).strip()
    if cat not in {'腿肉', '胸肉'}:
        if other_factor not in (None, ''):
            try:
                return float(other_factor)
            except Exception:
                pass
        if not has_negative:
            return 0.00
        return _scrap_factor_for_other_desc(material_desc, material_no)
    return {
        '腿肉': 0.95,
        '胸肉': 0.70,
    }.get(cat, 1.00)


def _uses_byproduct_profile_bridge(category):
    """Only other/custom categories use the two-profile variance bridge."""
    return str(category or '').strip() not in {'腿肉', '胸肉', '特殊'}


def _should_use_byproduct_profile_bridge(category, reference_profile):
    """Use profile decomposition only when the reference TSC exposes it."""
    return _uses_byproduct_profile_bridge(category) and reference_profile is not None


def _is_scrap_semi_material(desc):
    return '碎肉' in str(desc or '')


def _discount_ratio_for_material(material_no):
    """TSC right-side discount ratio by semi-finished material.

    Business currently confirms these four materials from the reference sheet.
    Values are stored as decimals for Excel percent formatting.
    """
    mat = _normalize_mat(material_no)
    return {
        '39000027': 0.65,
        '39000113': 0.00,
        '39000031': 0.00,
        '39001092': 0.65,
    }.get(mat)


def _ensure_columns(df, cols):
    cols_set = set(df.columns)
    missing = [c for c in cols if c not in cols_set]
    if missing:
        raise ValueError(f'缺少列: {missing}')


def _normalize_columns(df):
    col_map = {}
    for col in df.columns:
        key = _clean_colname(col)
        if key not in col_map:
            col_map[col] = key
    df = df.rename(columns=col_map)
    # handle duplicate names by keeping the first occurrence
    df = df.loc[:, ~df.columns.duplicated()]
    return df


def _ensure_and_map_columns(df, required):
    cleaned_columns = [(col, _clean_colname(col)) for col in df.columns]
    clean_map = {}
    for col, clean in cleaned_columns:
        clean_map.setdefault(clean, col)

    def _find_col_by_keywords(keywords):
        for col, clean in cleaned_columns:
            if any(keyword in clean for keyword in keywords):
                return col
        return None

    # rename columns to required names where possible
    rename_map = {}
    for req in required:
        if req in df.columns:
            continue
        clean_req = _clean_colname(req)
        if clean_req in clean_map:
            rename_map[clean_map[clean_req]] = req
            continue
        alias_clean = [_clean_colname(alias) for alias in COLUMN_ALIAS_MAP.get(req, [])]
        col = _find_col_by_keywords(alias_clean + [clean_req])
        if col:
            rename_map[col] = req
    if rename_map:
        df = df.rename(columns=rename_map)

    # fallback: any column containing "物料号"
    if '物料号' not in df.columns:
        col = _find_col_by_keywords(['物料号', '物料'])
        if col:
            df = df.rename(columns={col: '物料号'})

    _ensure_columns(df, required)
    return df


def _to_num(s):
    return pd.to_numeric(s, errors='coerce').fillna(0.0)


def _to_optional_float(val):
    if val is None:
        return None
    try:
        if pd.isna(val):
            return None
    except Exception:
        pass
    if isinstance(val, str):
        s = val.strip()
        if s == '' or s == '-':
            return None
        try:
            if s.endswith('%'):
                return float(s[:-1]) / 100.0
            return float(s.replace(',', ''))
        except Exception:
            return None
    try:
        return float(val)
    except Exception:
        return None


def _is_missing_number(val):
    if val is None:
        return True
    try:
        return bool(pd.isna(val))
    except Exception:
        return False


def _has_tsc_reference_metrics(metrics):
    if not metrics:
        return False
    # A utilization/loss ratio by itself is not proof that historical actual
    # cost exists. New materials are sometimes carried into the reference
    # workbook with current ratios plus notes such as “2607新增”. Require a
    # positive monetary basis before enabling historical differences.
    for key in (
        '修形前原料综合耗用单价',
        '半成品原料成本',
        '半成品总成本',
    ):
        val = metrics.get(key)
        if _is_missing_number(val):
            continue
        try:
            if abs(float(val)) > 1e-12:
                return True
        except Exception:
            continue
    return False


def _tsc_raw_cost_by(unit_price, util_rate, loss_rate, factor):
    if unit_price is None or util_rate in (None, 0) or loss_rate is None:
        return None
    return (unit_price - (1 - util_rate - loss_rate) * unit_price * factor) / util_rate


def _tsc_raw_cost_by_mix(unit_price, util_rate, input_qty, spec_qty,
                         bone_qty, factor_pair, fallback_factor=None):
    """Raw cost using separate specification/blood-bone recovery factors."""
    if unit_price is None or util_rate in (None, 0) or not input_qty:
        return None
    pair = _factor_pair(factor_pair, default=fallback_factor)
    spec_share = (float(spec_qty or 0.0) / float(input_qty))
    bone_share = (float(bone_qty or 0.0) / float(input_qty))
    discount = spec_share * float(pair.get('规格外') or 0.0)
    discount += bone_share * float(pair.get('淤血断骨') or 0.0)
    return unit_price * (1.0 - discount) / util_rate


def _byproduct_bridge(price, util, reference_util, reference_loss,
                      current_cost, reference_cost, current_profile, reference_profile,
                      default_factor=1.0):
    """Match the reference template's price -> utilization -> loss bridge.

    Profiles contain (share of input quantity, valuation coefficient) pairs.
    None means unavailable; [] means a known zero by-product quantity.
    """
    required = (price, util, reference_util, reference_loss, current_cost, reference_cost)
    if any(_is_missing_number(v) for v in required) or util <= 0 or reference_util <= 0:
        return None, None, None, '缺少成本或有效利用率'
    middle_total = 1 - util - reference_loss
    ref_entries = list(reference_profile or [])
    cur_entries = list(current_profile or [])
    ref = [(s, k) for s, k in ref_entries if s > 1e-12]
    cur = [(s, k) for s, k in cur_entries if s > 1e-12]
    ref_discount = sum(s * k for s, k in ref)

    # Template AL/AM: reference mix only when BOTH periods have outputs;
    # otherwise split equally. Keep zero-share entries for their coefficients.
    if ref and cur:
        weighted = ref_discount / sum(s for s, _ in ref)
    else:
        coefficients = [k for _, k in ref_entries]
        weighted = sum(coefficients) / len(coefficients) if coefficients else default_factor
    middle_discount = middle_total * weighted

    cost_a = price * (1 - ref_discount) / reference_util
    cost_b = price * (1 - middle_discount) / util
    return cost_a - reference_cost, cost_b - cost_a, current_cost - cost_b, ''


def _reference_byproduct_profile(df, row_index, default_factor, factor_pair=None):
    """Read template's grouped 原料占比 / 原料折价占比 headers, not fixed letters."""
    groups = {}
    for r in range(min(row_index, 8)):
        parent = ''
        for c in range(df.shape[1]):
            value = df.iat[r, c]
            if not _is_missing_number(value):
                parent = _clean_colname(value)
            if parent not in {'原料占比', '原料折价占比%', '原料折价占比'} or r + 1 >= len(df):
                continue
            subtype = _clean_colname(df.iat[r + 1, c])
            if subtype in {'规格外', '淤血断骨'}:
                groups[(parent, subtype)] = c
    profile = []
    found = False
    for subtype in ('规格外', '淤血断骨'):
        c = groups.get(('原料占比', subtype))
        if c is None or _is_missing_number(df.iat[row_index, c]):
            continue
        found = True
        share = float(df.iat[row_index, c])
        kcol = groups.get(('原料折价占比%', subtype), groups.get(('原料折价占比', subtype)))
        coefficient = default_factor
        if kcol is not None:
            parsed = _coerce_factor_value(df.iat[row_index, kcol])
            if parsed is not None:
                coefficient = parsed
        if factor_pair is not None:
            coefficient = _factor_for_type(factor_pair, subtype, default=coefficient)
        profile.append((share, coefficient))
    return profile if found else None


def _tsc_price_impact(
    month_unit,
    reference_util,
    reference_loss,
    reference_raw_cost,
    factor,
    diff_unit,
):
    """Match the reference workbook's price-first variance bridge."""
    if diff_unit == 0:
        return 0.0
    bridged_cost = _tsc_raw_cost_by(
        month_unit,
        reference_util,
        reference_loss,
        factor,
    )
    if bridged_cost is not None and reference_raw_cost is not None:
        return bridged_cost - reference_raw_cost
    return None


def _recalculate_tsc_reference_metrics(metrics, factor):
    out = dict(metrics or {})
    raw_cost = _tsc_raw_cost_by(
        out.get('修形前原料综合耗用单价'),
        out.get('修形利用率'),
        out.get('损耗率'),
        factor,
    )
    if raw_cost is not None:
        out['半成品原料成本'] = raw_cost
        labor = out.get('半成品修形人工成本')
        if not _is_missing_number(labor):
            try:
                out['半成品总成本'] = raw_cost + float(labor)
            except Exception:
                pass
    return out


def _tsc_reference_diff(current_value, reference_value):
    # Match the manual report's IF(reference > 0, current - reference, 0).
    # The caller still suppresses all comparisons for a missing historical row.
    ref = _to_optional_float(reference_value)
    if _is_missing_number(ref) or ref <= 0:
        return 0.0
    cur = _to_optional_float(current_value)
    return None if _is_missing_number(cur) else cur - ref


def _tsc_loss_diff(month_loss, reference_loss):
    return _tsc_reference_diff(month_loss, reference_loss)


def _tsc_loss_impact_factor(factor):
    try:
        val = float(factor)
    except Exception:
        return factor
    return 1.0 if abs(val) <= 1e-12 else val


def _tsc_loss_impact(
    month_raw_cost,
    month_unit,
    month_util,
    q3_loss_raw,
    factor,
    diff_loss,
    month_loss=None,
    category=None,
):
    if diff_loss == 0:
        return 0.0
    if month_unit is not None and month_util not in (None, 0) and q3_loss_raw is not None:
        rc = _tsc_raw_cost_by(month_unit, month_util, q3_loss_raw, factor)
        if month_raw_cost is not None and rc is not None:
            return month_raw_cost - rc
        return 0
    return None


def _find_tsc_value_in_df(df, material_no, row_label):
    context = _get_tsc_lookup_context(df)
    if context is None:
        return None
    field_cols = context['field_cols']
    key_cols = context['key_cols']
    comp_col = context['comp_col']
    value_col = field_cols.get('综合单价', comp_col)
    if value_col is None:
        return None
    mat_col = field_cols.get('修行后原料', key_cols.get('mat_col', 2))
    label_col = field_cols.get('行类型', key_cols.get('label_col', 4))
    start_row = context['start_row']
    for i in range(start_row, len(df)):
        mat = _normalize_mat(df.iat[i, mat_col]) if mat_col < df.shape[1] else ''
        label = str(df.iat[i, label_col]).strip() if label_col < df.shape[1] else ''
        if mat == material_no and _match_tsc_row_label(label, row_label):
            val = df.iat[i, value_col]
            if _is_missing_number(val):
                return None
            try:
                return float(val)
            except Exception:
                return None
    return None


def _find_tsc_value(tsc_file, sheet_name, material_no, row_label):
    try:
        df = pd.read_excel(_as_bytes_io(tsc_file), sheet_name=sheet_name, header=None)
    except Exception:
        return None
    return _find_tsc_value_in_df(df, material_no, row_label)


def _find_tsc_metrics_in_df(df, material_no, row_label):
    context = _get_tsc_lookup_context(df)
    if context is None:
        return None
    field_cols = context['field_cols']
    if '修形前原料综合耗用单价' not in field_cols:
        return None
    metric_keys = [
        '修形前原料综合耗用单价',
        '修形利用率',
        '损耗率',
        '半成品原料成本',
        '半成品修形人工成本',
        '半成品总成本',
    ]
    cols = {key: field_cols.get(key) for key in metric_keys}
    key_cols = context['key_cols']
    mat_col = field_cols.get('修行后原料', key_cols.get('mat_col', 2))
    label_col = field_cols.get('行类型', key_cols.get('label_col', 4))
    start_row = context['start_row']
    for i in range(start_row, len(df)):
        mat = _normalize_mat(df.iat[i, mat_col]) if mat_col < df.shape[1] else ''
        label = str(df.iat[i, label_col]).strip() if label_col < df.shape[1] else ''
        if mat == material_no and _match_tsc_row_label(label, row_label):
            out = {}
            for k, c in cols.items():
                if c is None:
                    out[k] = None
                    continue
                val = df.iat[i, c]
                if _is_missing_number(val):
                    out[k] = None
                    continue
                try:
                    out[k] = float(val)
                except Exception:
                    out[k] = None
            out['_reference_row_index'] = i
            return out
    return None


def _find_tsc_metrics(tsc_file, sheet_name, material_no, row_label):
    try:
        df = pd.read_excel(_as_bytes_io(tsc_file), sheet_name=sheet_name, header=None)
    except Exception:
        return None
    return _find_tsc_metrics_in_df(df, material_no, row_label)


def _quarter_actual_labels(quarter_label):
    q = str(quarter_label or '').strip().upper()
    if not q:
        return []
    return [f'{q}实际单价', f'25{q}实际单价', f'25年{q}实际单价']


def _quarter_ratio_labels(quarter_label):
    q = str(quarter_label or '').strip().upper()
    if not q:
        return []
    return [f'{q}规格占比', f'25{q}规格占比', f'25年{q}规格占比']


def _find_tsc_reference_metrics(tsc_file, sheet_name, material_no, reference_label, quarter_label, prefer_quarter=True):
    try:
        df = pd.read_excel(_as_bytes_io(tsc_file), sheet_name=sheet_name, header=None)
    except Exception:
        return None
    return _find_tsc_reference_metrics_in_df(df, material_no, reference_label, quarter_label, prefer_quarter=prefer_quarter)


def _find_tsc_reference_metrics_in_df(df, material_no, reference_label, quarter_label, prefer_quarter=True):
    if prefer_quarter:
        for label in _quarter_actual_labels(quarter_label):
            metrics = _find_tsc_metrics_in_df(df, material_no, label)
            if metrics is not None:
                return metrics
    metrics = _find_tsc_metrics_in_df(df, material_no, reference_label)
    if metrics is not None:
        return metrics
    if not prefer_quarter:
        for label in _quarter_actual_labels(quarter_label):
            metrics = _find_tsc_metrics_in_df(df, material_no, label)
            if metrics is not None:
                return metrics
    return None


def _find_tsc_reference_value(tsc_file, sheet_name, material_no, reference_label, quarter_label, prefer_quarter=True):
    try:
        df = pd.read_excel(_as_bytes_io(tsc_file), sheet_name=sheet_name, header=None)
    except Exception:
        return None
    return _find_tsc_reference_value_in_df(df, material_no, reference_label, quarter_label, prefer_quarter=prefer_quarter)


def _find_tsc_reference_value_in_df(df, material_no, reference_label, quarter_label, prefer_quarter=True):
    if prefer_quarter:
        for label in _quarter_ratio_labels(quarter_label):
            value = _find_tsc_value_in_df(df, material_no, label)
            if value is not None:
                return value
    return _find_tsc_value_in_df(df, material_no, reference_label)


def _get_tsc_raw_columns(tsc_file, sheet_name):
    try:
        df = pd.read_excel(_as_bytes_io(tsc_file), sheet_name=sheet_name, header=None)
    except Exception:
        return [], None, None, {}
    raw_row, spec_row, comp_col = _resolve_tsc_raw_layout(df)
    if raw_row is None:
        return [], comp_col, df, {}
    raw_cols = []
    spec_map = {}
    for c in range(df.shape[1]):
        s = _tsc_raw_header_code(df.iat[raw_row, c])
        if s:
            raw_cols.append((c, s))
            if spec_row is not None and spec_row < len(df):
                spec_val = df.iat[spec_row, c]
                spec_map[s] = str(spec_val).strip() if not pd.isna(spec_val) else ''
            else:
                spec_map[s] = ''
    return raw_cols, comp_col, df, spec_map


def _find_tsc_row_values(df, material_no, row_label, raw_cols, comp_col):
    context = _get_tsc_lookup_context(df)
    if context is None:
        return {}
    key_cols = context['key_cols']
    mat_col = key_cols.get('mat_col', 2)
    label_col = key_cols.get('label_col', 4)
    start_row = context['start_row']
    for i in range(start_row, len(df)):
        mat = _normalize_mat(df.iat[i, mat_col]) if mat_col < df.shape[1] else ''
        label = str(df.iat[i, label_col]).strip() if label_col < df.shape[1] else ''
        if mat == material_no and _match_tsc_row_label(label, row_label):
            out = {}
            for c, code in raw_cols:
                try:
                    val = df.iat[i, c]
                    out[code] = None if _is_missing_number(val) else float(val)
                except Exception:
                    out[code] = None
            if comp_col is not None:
                try:
                    val = df.iat[i, comp_col]
                    out['综合单价'] = None if _is_missing_number(val) else float(val)
                except Exception:
                    out['综合单价'] = None
            return out
    return {}


def _find_tsc_reference_row_values(df, material_no, reference_label, quarter_label, raw_cols, comp_col, prefer_quarter=True):
    if prefer_quarter:
        for label in _quarter_actual_labels(quarter_label):
            values = _find_tsc_row_values(df, material_no, label, raw_cols, comp_col)
            if values:
                return values
    return _find_tsc_row_values(df, material_no, reference_label, raw_cols, comp_col)


def _find_tsc_reference_ratio_row_values(df, material_no, reference_label, quarter_label, raw_cols, comp_col, prefer_quarter=True):
    if prefer_quarter:
        for label in _quarter_ratio_labels(quarter_label):
            values = _find_tsc_row_values(df, material_no, label, raw_cols, comp_col)
            if values:
                return values
    return _find_tsc_row_values(df, material_no, reference_label, raw_cols, comp_col)


def _find_tsc_matrix_reference_values(
    df,
    material_no,
    reference_label,
    quarter_label,
    category,
    raw_metadata,
    legacy_raw_cols=None,
    legacy_spec_map=None,
    label_kind='ratio',
):
    """Read matrix values from either the new grouped or legacy raw-code table."""
    if df is None:
        return {}
    context = _get_tsc_lookup_context(df)
    if context is None:
        return {}
    labels = [reference_label]
    quarter_labels = _quarter_ratio_labels(quarter_label) if label_kind == 'ratio' else _quarter_actual_labels(quarter_label)
    labels = quarter_labels + labels
    row_idx = None
    key_cols = context['key_cols']
    mat_col = key_cols.get('mat_col', 2)
    label_col = key_cols.get('label_col', 4)
    for label in labels:
        for r in range(context['start_row'], len(df)):
            mat = _normalize_mat(df.iat[r, mat_col]) if mat_col < df.shape[1] else ''
            row_label = str(df.iat[r, label_col]).strip() if label_col < df.shape[1] else ''
            if mat == _normalize_mat(material_no) and _match_tsc_row_label(row_label, label):
                row_idx = r
                break
        if row_idx is not None:
            break
    if row_idx is None:
        return {}

    specs = TSC_USAGE_SPECS.get(category, [])
    result = {}
    header_limit = min(context['start_row'], 8)
    for r in range(header_limit):
        for c in range(df.shape[1]):
            if _clean_colname(df.iat[r, c]) == SELF_PROCESSED_BUCKET:
                val = df.iat[row_idx, c]
                if not _is_missing_number(val):
                    result[SELF_PROCESSED_BUCKET] = float(val)
    # New format: find each visible spec header and associate it with the nearest
    # fresh/frozen group start to its left.
    group_starts = []
    for r in range(header_limit):
        for c in range(df.shape[1]):
            val = _clean_colname(df.iat[r, c])
            if val in {'鲜品', '冻品'}:
                group_starts.append((c, val))
    group_starts = sorted(set(group_starts))
    if category == '其他':
        for c, kind in group_starts:
            val = df.iat[row_idx, c]
            if not _is_missing_number(val):
                result[kind] = float(val)
        if result:
            return result
    else:
        for c in range(df.shape[1]):
            header_values = [str(df.iat[r, c]).strip() for r in range(header_limit) if not pd.isna(df.iat[r, c])]
            spec = next((s for s in specs if any(_normalize_spec_text(v) == _normalize_spec_text(s) for v in header_values)), None)
            if spec is None:
                continue
            kind = None
            for start_col, candidate in group_starts:
                if start_col <= c:
                    kind = candidate
                elif start_col > c:
                    break
            if kind is None:
                continue
            val = df.iat[row_idx, c]
            if not _is_missing_number(val):
                result[f'{kind}|{spec}'] = float(val)
        if result:
            return result

    # Legacy format: raw material codes are converted through 原料规格 metadata.
    legacy_raw_cols = legacy_raw_cols or []
    legacy_spec_map = legacy_spec_map or {}
    for c, code in legacy_raw_cols:
        val = df.iat[row_idx, c]
        if _is_missing_number(val):
            continue
        meta = raw_metadata.get(code, {})
        desc = meta.get('description') or legacy_spec_map.get(code, '')
        kind = _raw_usage_kind(meta, desc)
        if not kind:
            continue
        if category == '其他' or kind == SELF_PROCESSED_BUCKET:
            key = kind
        else:
            spec = _normalize_spec_bucket(category, meta.get('spec'), desc)
            key = f'{kind}|{spec}'
        result[key] = result.get(key, 0.0) + float(val)
    return result


def _load_compare_df(compare_file, sheet_name=None):
    df = pd.read_excel(compare_file, sheet_name=sheet_name or 0)
    df = _normalize_columns(df)
    if '物料号' in df.columns:
        return df
    raw = pd.read_excel(compare_file, sheet_name=sheet_name or 0, header=None)
    header_row = _find_header_row(raw, '物料号')
    if header_row is None:
        header_row = 0
    header = [_clean_colname(c) for c in raw.iloc[header_row].astype(str).tolist()]
    data = raw.iloc[header_row + 1 :].copy()
    data.columns = header
    data = _normalize_columns(data)
    if '物料号' not in data.columns and data.shape[1] > 0:
        # last resort: treat first column as 物料号
        data = data.rename(columns={data.columns[0]: '物料号'})
    return data


def _drop_hidden_cols(df):
    df = df.drop(columns=[c for c in HIDE_COLS if c in df.columns])
    df = df.drop(columns=['行序'], errors='ignore')
    return df


def _month_label_from_filename(name):
    base = _filename_stem(name)
    # Current-period labels may be monthly (2607) or quarterly (26Q3).
    quarter = re.search(r'(?<!\d)(\d{2})Q([1-4])(?!\d)', base, re.IGNORECASE)
    if quarter:
        return f'Q{quarter.group(2)}'
    if '_' not in base:
        return DEFAULT_MONTH_LABEL
    suffix = base.split('_', 1)[1]
    month_num = _extract_month_number(suffix)
    return f'{month_num}月' if month_num is not None else DEFAULT_MONTH_LABEL


def _quarter_label_from_filename(name):
    base = _filename_stem(name)
    m = QUARTER_PATTERN.search(base)
    if not m:
        return DEFAULT_QUARTER_LABEL
    return m.group(1).upper()


def _market_plant_code_from_filename(name):
    base = _filename_stem(name)
    mapping = [
        ('蚌埠一厂', 'BB1'),
        ('蚌埠二厂', 'BB2'),
        ('大连', 'DL'),
        ('辽阳', 'LY'),
        ('天津', 'TJ'),
        ('兖州', 'YZ'),
    ]
    for keyword, code in mapping:
        if keyword in base:
            return code
    return None


def _market_plant_code_from_filenames(*names):
    for name in names:
        code = _market_plant_code_from_filename(name)
        if code:
            return code
    return None


def _resolve_tsc_quarter_label(tsc_file, preferred='Q3'):
    preferred_q = str(preferred or '').strip().upper()
    if preferred_q not in VALID_QUARTER_LABELS:
        preferred_q = DEFAULT_QUARTER_LABEL

    scores = {q: 0 for q in VALID_QUARTER_LABELS}

    for sn in ['腿肉TSC', '胸肉TSC', '特殊TSC']:
        try:
            df = pd.read_excel(_as_bytes_io(tsc_file), sheet_name=sn, header=None)
        except Exception:
            continue
        if df is None or df.empty:
            continue
        field_cols, _ = _build_tsc_field_col_map(df)
        label_col = field_cols.get('行类型')
        if label_col is None:
            key_cols = _resolve_tsc_key_columns(df)
            label_col = key_cols.get('label_col')
        if label_col is None or label_col >= df.shape[1]:
            continue
        labels = df.iloc[:, label_col].dropna().astype(str).tolist()
        for lab in labels:
            m = TSC_QUARTER_ROW_PATTERN.match(_clean_colname(lab).upper())
            if m:
                scores[m.group(1).upper()] += 1

    if hasattr(tsc_file, 'seek'):
        try:
            tsc_file.seek(0)
        except Exception:
            pass

    if scores.get(preferred_q, 0) > 0:
        return preferred_q
    best_q = max(scores, key=scores.get)
    if scores.get(best_q, 0) > 0:
        return best_q
    return preferred_q


def _plant_name_from_rawlist(name):
    base = _filename_stem(name)
    if '_' not in base:
        return base
    return base.split('_', 1)[1]


def _month_code_from_filename(name):
    base = _filename_stem(name)
    quarter = re.search(r'(?<!\d)(\d{2})Q([1-4])(?!\d)', base, re.IGNORECASE)
    if quarter:
        return f'{quarter.group(1)}Q{quarter.group(2)}'
    m = MONTH_CODE_PATTERN.search(base)
    if m:
        return m.group(1)
    m = MONTH_FALLBACK_PATTERN.search(base)
    if m:
        return str(int(m.group(1)))
    return ''

def _as_bytes_io(file_obj):
    if hasattr(file_obj, 'getvalue'):
        return io.BytesIO(file_obj.getvalue())
    if hasattr(file_obj, 'seek'):
        file_obj.seek(0)
    return file_obj


def _default_byproduct_factor_path():
    return Path(__file__).resolve().with_name(BYPRODUCT_FACTOR_FILE_NAME)


def _coerce_factor_value(val):
    if _is_missing_number(val):
        return None
    if isinstance(val, str):
        s = val.strip()
        if s == '':
            return None
        is_percent = s.endswith('%')
        if is_percent:
            s = s[:-1].strip()
        num = pd.to_numeric(s, errors='coerce')
        if pd.isna(num):
            return None
        num = float(num)
        return num / 100.0 if is_percent else num
    num = pd.to_numeric(val, errors='coerce')
    if pd.isna(num):
        return None
    num = float(num)
    if num > 1 and num <= 100:
        return num / 100.0
    return num


def _load_byproduct_factor_map(source=None, mode='auto', factory=None):
    if source is None:
        default_path = _default_byproduct_factor_path()
        if not default_path.exists():
            return {}
        source = default_path
    try:
        sheets = pd.read_excel(_as_bytes_io(source), sheet_name=None, header=None)
    except Exception:
        return {}

    factors = {}
    for sheet_name, df in sheets.items():
        if df.empty:
            continue
        header_row = None
        mat_col = None
        factor_col = None
        spec_factor_col = None
        bone_factor_col = None
        factory_col = None
        for i in range(min(len(df), 20)):
            row = [_clean_colname(v) for v in df.iloc[i].tolist()]
            for c, name in enumerate(row):
                if mat_col is None and ('物料号' in name or '物料编码' in name or '物料编号' in name):
                    mat_col = c
                if spec_factor_col is None and '规格外' in name and '系数' in name:
                    spec_factor_col = c
                if bone_factor_col is None and ('淤血断骨' in name or '淤血' in name) and '系数' in name:
                    bone_factor_col = c
                if factor_col is None and '系数' in name:
                    factor_col = c
                if factory_col is None and ('适用工厂' in name or name == '工厂'):
                    factory_col = c
            if mat_col is not None and factor_col is not None:
                header_row = i
                break
        if header_row is None:
            # The embedded “副产品计价原则” tab in system-cost workbooks is
            # commonly headerless: material number in col A, coefficient in
            # col C. Read that established layout without treating arbitrary
            # numeric TSC sheets as coefficient tables.
            if '副产品计价原则' in str(sheet_name):
                for _, row in df.iterrows():
                    mat = _normalize_mat(row.iloc[0] if len(row) else '')
                    if not mat or not (mat.startswith('3900') or mat.startswith('3100')):
                        continue
                    spec = _coerce_factor_value(row.iloc[2] if len(row) > 2 else None)
                    bone = _coerce_factor_value(row.iloc[6] if len(row) > 6 else None)
                    if mode == 'fixed':
                        bone = spec
                    elif mode == 'dual' and spec is None and bone is None:
                        continue
                    if mode == 'auto' and spec is None and bone is None:
                        # Legacy four-column tables store one coefficient in C.
                        for c in (2, 1, 3):
                            if c < len(row):
                                spec = _coerce_factor_value(row.iloc[c])
                                if spec is not None:
                                    break
                    if mode == 'dual' and spec is None:
                        continue
                    if mode == 'fixed' and spec is None:
                        continue
                    if spec is not None or bone is not None:
                        factors[mat] = _factor_pair({'规格外': spec, '淤血断骨': bone})
            continue
        for _, row in df.iloc[header_row + 1:].iterrows():
            mat = _normalize_mat(row.iloc[mat_col] if mat_col < len(row) else '')
            if not mat:
                continue
            if factory is not None and factory_col is not None and factory_col < len(row):
                row_factory = str(row.iloc[factory_col]).strip()
                if row_factory and row_factory not in {'所有工厂', '全部工厂', '通用', '不限', '*'} and factory not in row_factory:
                    continue
            factor = _coerce_factor_value(row.iloc[factor_col] if factor_col is not None and factor_col < len(row) else None)
            spec = _coerce_factor_value(row.iloc[spec_factor_col] if spec_factor_col is not None and spec_factor_col < len(row) else None)
            bone = _coerce_factor_value(row.iloc[bone_factor_col] if bone_factor_col is not None and bone_factor_col < len(row) else None)
            if mode == 'dual':
                if spec is None or bone is None:
                    continue
                factors[mat] = _factor_pair({'规格外': spec, '淤血断骨': bone})
                continue
            if mode == 'fixed':
                if factor is None:
                    continue
                factors[mat] = _factor_pair({'规格外': factor, '淤血断骨': factor})
                continue
            if spec is None and bone is None and factor is None:
                continue
            factors[mat] = _factor_pair(
                {'规格外': spec if spec is not None else factor,
                 '淤血断骨': bone if bone is not None else factor}
            )
    return factors


def _current_byproduct_factor_map(factory=None):
    fixed = _load_byproduct_factor_map(
        globals().get('file_byproduct_fixed') or _default_byproduct_factor_path(),
        mode='fixed',
        factory=factory,
    )
    dual_source = globals().get('file_byproduct_dual')
    dual = _load_byproduct_factor_map(dual_source, mode='dual', factory=factory) if dual_source is not None else {}
    fixed.update(dual)
    return fixed


def _merged_byproduct_factor_map(reference_source=None, fixed_source=None, dual_source=None, factory=None):
    """Merge embedded/reference and separately uploaded factor tables.

    A separately uploaded table is the explicit user override. The reference
    workbook fills materials omitted from that table. Conflicts are returned
    for display instead of being silently hidden.
    """
    reference = _load_byproduct_factor_map(reference_source, factory=factory) if reference_source is not None else {}
    fixed = _load_byproduct_factor_map(
        fixed_source or _default_byproduct_factor_path(),
        mode='fixed',
        factory=factory,
    )
    dual = _load_byproduct_factor_map(dual_source, mode='dual', factory=factory) if dual_source is not None else {}
    uploaded = dict(fixed)
    uploaded.update(dual)
    if fixed_source is None:
        # Installed defaults fill gaps; only an actual upload overrides
        # the reference's approved dual coefficients.
        uploaded = {mat: value for mat, value in uploaded.items()
                    if mat not in reference or mat in dual}
    conflicts = []
    for mat in sorted(set(reference) & set(uploaded)):
        ref_pair = _factor_pair(reference[mat])
        up_pair = _factor_pair(uploaded[mat])
        if any(abs(float(ref_pair[k]) - float(up_pair[k])) > 1e-12 for k in ('规格外', '淤血断骨')):
            conflicts.append({
                '物料号': mat,
                '系统成本系数': ref_pair,
                '上传系数': up_pair,
                '采用系数': up_pair,
                '来源': '双系数表' if mat in dual else '单一固定系数表',
            })
    merged = dict(reference)
    merged.update(uploaded)
    return merged, conflicts


def _load_market_price_map(source=None):
    if source is None:
        return {}
    try:
        wb = openpyxl.load_workbook(_as_bytes_io(source), data_only=True, read_only=True)
    except Exception:
        return {}
    sheet_name = MARKET_PRICE_SHEET_NAME if MARKET_PRICE_SHEET_NAME in wb.sheetnames else wb.sheetnames[0]
    ws = wb[sheet_name]
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return {}

    header_row = None
    header_map = {}
    required = {
        '工厂': ['工厂', '厂区'],
        '分类': ['分类', '品类'],
        '基期行情价': ['基期行情价', '基期价格', '季度行情价'],
        '当前行情价': ['当前行情价', '当前价格', '本月行情价'],
    }
    scope_aliases = {'适用范围', '价格类型'}
    for idx, row in enumerate(rows[:20]):
        cleaned = [_clean_colname(v) for v in row]
        candidate = {}
        for field, aliases in required.items():
            alias_clean = {_clean_colname(a) for a in aliases}
            for col_idx, cell in enumerate(cleaned):
                if cell in alias_clean:
                    candidate[field] = col_idx
                    break
        if all(k in candidate for k in required):
            header_row = idx
            header_map = candidate
            header_map['适用范围'] = next(
                (col_idx for col_idx, cell in enumerate(cleaned) if cell in scope_aliases),
                None,
            )
            break
    if header_row is None:
        return {}

    out = {}
    for row in rows[header_row + 1:]:
        plant = str(row[header_map['工厂']] or '').strip()
        category = str(row[header_map['分类']] or '').strip()
        if not plant or not category:
            continue
        scope_col = header_map.get('适用范围')
        scope_value = row[scope_col] if scope_col is not None and scope_col < len(row) else None
        scope = '特殊' if str(scope_value or '').strip() == '特殊' else '普通'
        base_price = _to_optional_float(row[header_map['基期行情价']])
        current_price = _to_optional_float(row[header_map['当前行情价']])
        record = {
            '基期行情价': base_price,
            '当前行情价': current_price,
        }
        out[(plant, category, scope)] = record
        if scope == '普通':
            out[(plant, category)] = record
    return out


def _market_price_pair(market_price_map, plant, category, scope='普通'):
    if not market_price_map:
        return None, None
    plant_key = str(plant or '').strip()
    category_key = str(category or '').strip()
    scope_key = '特殊' if str(scope or '').strip() == '特殊' else '普通'
    rec = market_price_map.get((plant_key, category_key, scope_key))
    if rec is None:
        rec = market_price_map.get((plant_key.upper(), category_key, scope_key))
    # Keep direct callers using the historical two-part map compatible for normal prices only.
    if rec is None and scope_key == '普通':
        rec = market_price_map.get((plant_key, category_key))
    if rec is None and scope_key == '普通':
        rec = market_price_map.get((plant_key.upper(), category_key))
    if rec is None:
        return None, None
    return rec.get('基期行情价'), rec.get('当前行情价')


def _build_market_comparison_sheet(
    tsc_export_df,
    plant,
    category,
    month_label,
    market_price_map,
    quarter_label=DEFAULT_QUARTER_LABEL,
    market_category_by_material=None,
    calculation_category=None,
    factor_by_material=None,
    market_scope='普通',
):
    if tsc_export_df is None or tsc_export_df.empty:
        return None
    market_category_by_material = {
        _normalize_mat(k): str(v or '').strip()
        for k, v in (market_category_by_material or {}).items()
        if _normalize_mat(k)
    }
    factor_by_material = {
        _normalize_mat(k): v
        for k, v in (factor_by_material or {}).items()
        if _normalize_mat(k)
    }
    cost_category = str(calculation_category or category).strip()
    df = tsc_export_df.copy()
    if '基期行情价' not in df.columns:
        df['基期行情价'] = None
    if '当前行情价' not in df.columns:
        df['当前行情价'] = None

    cost_cols = [
        '修形前原料综合耗用单价',
        '修形利用率',
        '损耗率',
        '半成品原料成本',
        '半成品修形人工成本',
        '半成品总成本',
    ]
    if len(df) >= 3:
        for c in cost_cols:
            if c in df.columns:
                df.at[df.index[0], c] = '修形后成本'
        df.at[df.index[0], '基期行情价'] = '行情价'
        df.at[df.index[0], '当前行情价'] = '行情价'
        df.at[df.index[1], '基期行情价'] = '基期行情价'
        df.at[df.index[1], '当前行情价'] = '当前行情价'
        df.at[df.index[2], '基期行情价'] = ''
        df.at[df.index[2], '当前行情价'] = ''

    required_cols = {'修行后原料', '行类型', '修形利用率', '损耗率'}
    if not required_cols.issubset(set(df.columns)):
        return df

    factor_map = _current_byproduct_factor_map()
    data = df.iloc[4:].copy() if len(df) > 4 else df.iloc[0:0].copy()
    if data.empty:
        return df

    def _set_costs(row_idx, price, util, loss, labor, factor, update_composite=True):
        if price is None:
            blank_cols = ['修形前原料综合耗用单价', '半成品原料成本', '半成品修形人工成本', '半成品总成本']
            if update_composite:
                blank_cols.insert(0, '综合单价')
            for col in blank_cols:
                if col in df.columns:
                    df.at[row_idx, col] = None
            return None, None
        raw_cost = _tsc_raw_cost_by(price, util, loss, factor)
        if update_composite and '综合单价' in df.columns:
            df.at[row_idx, '综合单价'] = price
        df.at[row_idx, '修形前原料综合耗用单价'] = price
        df.at[row_idx, '修形利用率'] = util if util is not None else None
        df.at[row_idx, '损耗率'] = loss if loss is not None else None
        df.at[row_idx, '半成品原料成本'] = raw_cost
        df.at[row_idx, '半成品修形人工成本'] = labor if labor is not None else None
        total = raw_cost + labor if raw_cost is not None and labor is not None else None
        df.at[row_idx, '半成品总成本'] = total
        return raw_cost, total

    def _reference_row_has_values(row_idx):
        if row_idx is None:
            return False
        values = {}
        for col in cost_cols:
            if col in df.columns:
                values[col] = df.at[row_idx, col]
        return _has_tsc_reference_metrics(values)

    def _clear_market_calculation_rows(row_indexes):
        calculation_cols = ['综合单价'] + cost_cols
        for row_idx in row_indexes:
            if row_idx is None:
                continue
            for col in calculation_cols:
                if col in df.columns:
                    df.at[row_idx, col] = None

    for mat, group in data.groupby(data['修行后原料'].apply(_normalize_mat), sort=False):
        if not mat:
            continue
        group_idx = list(group.index)
        row_types = group['行类型'].astype(str)
        current_match = row_types.eq(f'{month_label}实际单价')
        current_rows = [group_idx[int(current_match.to_numpy().argmax())]] if current_match.any() else []
        if not current_rows:
            current_rows = [i for i in group_idx if '实际单价' in str(df.at[i, '行类型'])][:1]
        reference_rows = [i for i in group_idx if '实际单价' in str(df.at[i, '行类型']) and i not in current_rows][:1]
        diff_rows = [i for i in group_idx if str(df.at[i, '行类型']).strip() == '差异'][:1]
        unit_impact_rows = [
            i for i in group_idx
            if str(df.at[i, '行类型']).strip() == '对半成品成本的影响'
            and str(df.at[i, '影响口径']).strip() == '单位成本'
        ][:1]
        total_impact_rows = [
            i for i in group_idx
            if str(df.at[i, '行类型']).strip() == '对半成品成本的影响'
            and str(df.at[i, '影响口径']).strip() == '总成本'
        ][:1]
        if not current_rows:
            continue
        cur_idx = current_rows[0]
        ref_idx = reference_rows[0] if reference_rows else None

        util = _to_optional_float(df.at[cur_idx, '修形利用率'])
        loss = _to_optional_float(df.at[cur_idx, '损耗率'])
        labor = _to_optional_float(df.at[cur_idx, '半成品修形人工成本']) if '半成品修形人工成本' in df.columns else None
        in_qty = _to_optional_float(df.at[cur_idx, '半成品入库量']) if '半成品入库量' in df.columns else None
        mat_desc = df.at[cur_idx, '使用半成品规格'] if '使用半成品规格' in df.columns else ''
        market_category = market_category_by_material.get(mat, category)
        base_price, current_price = _market_price_pair(
            market_price_map,
            plant,
            market_category,
            market_scope,
        )
        material_factor = _factor_scalar(factor_by_material.get(mat, factor_map.get(mat)), default=None)
        factor = _scrap_factor_for_category(cost_category, mat_desc, mat, True, None, material_factor)

        df.at[cur_idx, '基期行情价'] = base_price
        df.at[cur_idx, '当前行情价'] = current_price
        if str(market_scope or '').strip() == '特殊' and (base_price is None or current_price is None):
            if ref_idx is not None:
                if '行类型' in df.columns:
                    df.at[ref_idx, '行类型'] = f'25年{quarter_label}实际单价'
                df.at[ref_idx, '基期行情价'] = base_price
                df.at[ref_idx, '当前行情价'] = current_price
            _clear_market_calculation_rows(group_idx)
            continue
        current_raw, current_total = _set_costs(cur_idx, current_price, util, loss, labor, factor)

        ref_raw = ref_total = None
        ref_unit = None
        ref_has_values = _reference_row_has_values(ref_idx)
        if ref_idx is not None:
            if '行类型' in df.columns:
                df.at[ref_idx, '行类型'] = f'25年{quarter_label}实际单价'
            df.at[ref_idx, '基期行情价'] = base_price
            df.at[ref_idx, '当前行情价'] = current_price
            if ref_has_values:
                ref_unit = base_price
                ref_raw, ref_total = _set_costs(ref_idx, base_price, util, loss, labor, factor, update_composite=False)
            else:
                _clear_market_calculation_rows([ref_idx] + diff_rows + unit_impact_rows + total_impact_rows)
                if '影响口径' in df.columns:
                    df.at[ref_idx, '影响口径'] = '新增无基期'
                continue

        has_reference = ref_has_values and current_raw is not None and ref_raw is not None and ref_raw > 1e-12
        raw_diff = (current_raw - ref_raw) if (has_reference and current_raw is not None) else None
        total_diff = (current_total - ref_total) if (has_reference and current_total is not None and ref_total is not None) else None
        price_diff = (current_price - ref_unit) if (has_reference and current_price is not None and ref_unit is not None) else None

        for idx in diff_rows:
            if '综合单价' in df.columns:
                df.at[idx, '综合单价'] = price_diff
            df.at[idx, '修形前原料综合耗用单价'] = price_diff
            df.at[idx, '修形利用率'] = 0.0
            df.at[idx, '损耗率'] = 0.0
            df.at[idx, '半成品原料成本'] = raw_diff
            df.at[idx, '半成品修形人工成本'] = 0.0
            df.at[idx, '半成品总成本'] = total_diff

        for idx in unit_impact_rows:
            df.at[idx, '修形前原料综合耗用单价'] = raw_diff
            df.at[idx, '修形利用率'] = 0.0
            df.at[idx, '损耗率'] = 0.0
            df.at[idx, '半成品原料成本'] = raw_diff
            df.at[idx, '半成品修形人工成本'] = 0.0
            df.at[idx, '半成品总成本'] = raw_diff

        for idx in total_impact_rows:
            multiplier = in_qty if in_qty is not None else None
            total_raw = raw_diff * multiplier if raw_diff is not None and multiplier is not None else None
            df.at[idx, '修形前原料综合耗用单价'] = total_raw
            df.at[idx, '修形利用率'] = 0.0 if multiplier is not None else None
            df.at[idx, '损耗率'] = 0.0 if multiplier is not None else None
            df.at[idx, '半成品原料成本'] = total_raw
            df.at[idx, '半成品修形人工成本'] = 0.0 if multiplier is not None else None
            df.at[idx, '半成品总成本'] = total_raw

    return df


def _load_mapping(map_file, sheet_name=None):
    map_source = _as_bytes_io(map_file)
    if hasattr(map_file, 'seek'):
        map_file.seek(0)
    def _extract(df):
        header_row = None
        cat_col = None
        semi_col = None
        prod_col = None
        for i in range(min(len(df), 20)):
            row = df.iloc[i].astype(str).fillna('').apply(_clean_colname)
            if row.str.contains('半成品').any() and row.str.contains('对应成品').any():
                header_row = i
                semi_col = row[row.str.contains('半成品')].index[0]
                prod_col = row[row.str.contains('对应成品')].index[0]
                if row.str.contains('分类').any():
                    cat_col = row[row.str.contains('分类')].index[0]
                else:
                    cat_col = semi_col - 1 if semi_col is not None and semi_col - 1 >= 0 else None
                break
        if header_row is None:
            return []
        mappings = []
        current_cat = None
        current_semi = None
        current_semi_desc = None
        start = header_row + 1
        for _, row in df.iloc[start:].iterrows():
            cat = row.iloc[cat_col] if cat_col is not None else None
            semi = row.iloc[semi_col] if semi_col is not None else None
            semi_desc = row.iloc[semi_col + 1] if semi_col is not None and semi_col + 1 < len(row) else None
            prod = row.iloc[prod_col] if prod_col is not None else None
            prod_desc = row.iloc[prod_col + 1] if prod_col is not None and prod_col + 1 < len(row) else None
            if pd.notna(cat) and str(cat).strip() != '':
                current_cat = str(cat).strip()
            if pd.notna(semi) and str(semi).strip() != '':
                current_semi = _normalize_mat(semi)
                current_semi_desc = str(semi_desc).strip() if pd.notna(semi_desc) else ''
            if pd.notna(prod) and str(prod).strip() != '':
                mappings.append(
                    (
                        current_cat,
                        current_semi,
                        current_semi_desc,
                        _normalize_mat(prod),
                        str(prod_desc).strip() if pd.notna(prod_desc) else '',
                    )
                )
        return mappings

    def _extract_compact(df):
        # compact plant-sheet layout (no explicit header):
        # col0 分类(可空，向下填充) | col1 半成品 | col2 半成品描述 | col3 对应成品 | col4 成品描述
        mappings = []
        current_cat = None
        for _, row in df.iterrows():
            if len(row) < 4:
                continue
            cat = row.iloc[0] if len(row) > 0 else None
            semi = row.iloc[1] if len(row) > 1 else None
            semi_desc = row.iloc[2] if len(row) > 2 else None
            prod = row.iloc[3] if len(row) > 3 else None
            prod_desc = row.iloc[4] if len(row) > 4 else None
            if pd.notna(cat) and str(cat).strip() != '':
                current_cat = str(cat).strip()
            if pd.isna(semi) or str(semi).strip() == '':
                continue
            if pd.isna(prod) or str(prod).strip() == '':
                continue
            mappings.append(
                (
                    current_cat,
                    _normalize_mat(semi),
                    str(semi_desc).strip() if pd.notna(semi_desc) else '',
                    _normalize_mat(prod),
                    str(prod_desc).strip() if pd.notna(prod_desc) else '',
                )
            )
        return mappings

    # try specified sheet first (if provided)
    if sheet_name:
        try:
            df = pd.read_excel(map_source, sheet_name=sheet_name, header=None)
            mappings = _extract(df)
            if mappings:
                return mappings
            mappings = _extract_compact(df)
            if mappings:
                return mappings
        except Exception:
            pass

    # scan all sheets for headers and merge
    try:
        map_source = _as_bytes_io(map_file)
        sheets = pd.read_excel(map_source, sheet_name=None, header=None)
    except Exception:
        return []
    merged = []
    for df in sheets.values():
        mappings = _extract(df)
        if mappings:
            merged.extend(mappings)
            continue
        mappings = _extract_compact(df)
        if mappings:
            merged.extend(mappings)
    if merged:
        return merged
    return []


def _load_semi_category(map_file, sheet_name=None):
    # prefer openpyxl to handle merged cells reliably
    try:
        wb = openpyxl.load_workbook(_as_bytes_io(map_file), data_only=True)
        # 扫描全部工作表，并优先使用“汇总”页口径（半成品->分类）
        all_names = list(wb.sheetnames)
        ordered_names = []
        if '汇总' in all_names:
            ordered_names.append('汇总')
        if sheet_name and sheet_name in all_names and sheet_name not in ordered_names:
            ordered_names.append(sheet_name)
        for n in all_names:
            if n not in ordered_names:
                ordered_names.append(n)

        merged = {}
        for name in ordered_names:
            ws = wb[name]
            header_row = None
            semi_col = None
            cat_col = None
            for r in range(1, 21):
                for c in range(1, 31):
                    val = ws.cell(r, c).value
                    if val is None:
                        continue
                    s = _clean_colname(str(val))
                    if '半成品' in s:
                        semi_col = c
                    if '分类' in s:
                        cat_col = c
                if semi_col and cat_col:
                    header_row = r
                    break
                semi_col = None
                cat_col = None
            if not header_row:
                # compact plant-sheet layout fallback:
                # col0 分类(可空向下填充), col1 半成品
                current_cat = None
                for r in range(1, ws.max_row + 1):
                    cat = ws.cell(r, 1).value
                    semi = ws.cell(r, 2).value
                    if cat is not None and str(cat).strip() != '':
                        current_cat = str(cat).strip()
                    if semi is not None and str(semi).strip() != '' and current_cat:
                        semi_key = _normalize_mat(semi)
                        if str(semi_key).startswith('3900'):
                            # 汇总页优先；其余页仅在未命中时补充
                            if name == '汇总' or semi_key not in merged:
                                merged[semi_key] = current_cat
                continue
            current_cat = None
            for r in range(header_row + 1, ws.max_row + 1):
                cat = ws.cell(r, cat_col).value
                semi = ws.cell(r, semi_col).value
                if cat is not None and str(cat).strip() != '':
                    current_cat = str(cat).strip()
                if semi is not None and str(semi).strip() != '' and current_cat:
                    semi_key = _normalize_mat(semi)
                    if str(semi_key).startswith('3900'):
                        if name == '汇总' or semi_key not in merged:
                            merged[semi_key] = current_cat
        if merged:
            return merged
    except Exception:
        pass

    return {}


def _load_finished_pairs_from_system(cost_file):
    # supplement mapping pairs from uploaded system-cost workbook (e.g., 成品-Q4)
    try:
        sheets = pd.read_excel(_as_bytes_io(cost_file), sheet_name=None)
    except Exception:
        return []
    pairs = []
    for sname, df in sheets.items():
        if '成品' not in str(sname):
            continue
        if df.shape[1] < 4:
            continue
        prod_col = df.columns[0]
        prod_desc_col = df.columns[1] if df.shape[1] > 1 else None
        semi_col = df.columns[3]
        semi_desc_col = df.columns[4] if df.shape[1] > 4 else None
        for _, row in df.iterrows():
            prod = _normalize_mat(row.get(prod_col))
            semi = _normalize_mat(row.get(semi_col))
            if not prod or not semi:
                continue
            if not str(prod).strip() or not str(semi).startswith('3900'):
                continue
            if not re.match(r'^[A-Za-z]', str(prod)):
                continue
            pairs.append(
                (
                    None,
                    semi,
                    str(row.get(semi_desc_col)).strip() if semi_desc_col is not None and pd.notna(row.get(semi_desc_col)) else '',
                    prod,
                    str(row.get(prod_desc_col)).strip() if prod_desc_col is not None and pd.notna(row.get(prod_desc_col)) else '',
                )
            )
    # deduplicate by (semi, prod)
    dedup = {}
    for rec in pairs:
        dedup[(rec[1], rec[3])] = rec
    return list(dedup.values())


def _build_output_filename(compare_name, rawlist_name):
    plant = _plant_name_from_rawlist(rawlist_name)
    month_code = _month_code_from_filename(compare_name)
    if month_code:
        return f'{plant}系统成本-{month_code}.xlsx'
    month_label = _month_label_from_filename(compare_name)
    return f'{plant}{month_label}系统成本.xlsx'


def compute(compare_file, rawlist_file, q3_file, map_file, sheet_name=None, month_label='11月', quarter_label='Q3', month_code=''):
    df = _load_compare_df(compare_file, sheet_name=sheet_name)
    if '物料号' not in df.columns and df.shape[1] > 0:
        candidates = [c for c in df.columns if '物料' in str(c)]
        if candidates:
            df = df.rename(columns={candidates[0]: '物料号'})
        else:
            df = df.rename(columns={df.columns[0]: '物料号'})

    required = ['物料号', '物料描述', '原料号', '原料描述', '入库数量', '入库金额', '实际数量', '实际金额', '配方数量']
    df = _ensure_and_map_columns(df, required)
    if '物料号' not in df.columns and df.shape[1] > 0:
        df['物料号'] = df.iloc[:, 0]

    rawlist = _load_rawlist(rawlist_file)
    raw_map = dict(zip(rawlist['原料号'], rawlist['部位']))
    raw_special_map = dict(zip(rawlist['原料号'], rawlist['特殊分类']))
    raw_set = set(raw_map.keys())

    df['物料号'] = df['物料号'].apply(_normalize_mat)

    df['原料号'] = df['原料号'].apply(_normalize_mat)
    df['原料描述'] = df['原料描述'].fillna('').astype(str).str.strip()
    df['物料描述'] = df['物料描述'].fillna('').astype(str).str.strip()

    # Support synthetic consolidation keys maintained in 原料清单.  Repeated
    # rows such as 全翅分割 + each exact 半成品描述 are mapped before any
    # aggregation, so detail, TSC and labor all share the same group total.
    df = _apply_rawlist_group_rules(df, rawlist)

    df['入库数量'] = _to_num(df['入库数量'])
    df['入库金额'] = _to_num(df['入库金额'])
    df['实际数量'] = _to_num(df['实际数量'])
    df['实际金额'] = _to_num(df['实际金额'])
    df['配方数量'] = _to_num(df['配方数量'])
    # Fixed business rule: read reference metrics from the uploaded system-cost file
    # using the current labels, while keeping the old Qx labels as fallback.
    reference_price_label = '25年实际单价'
    reference_ratio_label = '规格占比'
    fallback_price_label = f'{quarter_label}实际单价'
    fallback_ratio_label = f'{quarter_label}规格占比'
    plant_name = _plant_name_from_rawlist(rawlist_file.name)
    byproduct_factor_map, factor_conflicts = _merged_byproduct_factor_map(
        q3_file,
        globals().get('file_byproduct_fixed'),
        globals().get('file_byproduct_dual'),
        plant_name,
    )
    # 新增排除规则：物料所有非空非人工费用的原料行，若原料描述都包含"碎肉"，则从所有输出中排除
    _scrap_desc_rows = (
        df[df["原料号"].notna()
           & (df["原料号"].astype(str).str.strip() != "")
           & (df["原料号"].astype(str).str.strip() != "人工费用")]
    )
    excluded_all_scrap_desc_mats = set()
    for mat, grp in _scrap_desc_rows.groupby("物料号"):
        if len(grp) > 0 and grp["原料描述"].apply(lambda x: "碎肉" in str(x)).all():
            excluded_all_scrap_desc_mats.add(mat)

    # 入库数量从物料号主行提取（原料号为空）
    header_in_qty = (
        df[df['原料号'].isna() | (df['原料号'] == '')]
        .groupby('物料号', as_index=False)['入库数量']
        .max()
        .rename(columns={'入库数量': '入库数量_主行'})
    )

    # 成品表：按“成品物料号 + 半成品原料号”明细口径生成（数据来源仅第一个文件）
    finished_df = pd.DataFrame(
        columns=['物料号', '物料描述', '入库数量', '原料号', '原料描述', '实际数量', '实际金额', '配方数量']
    )
    mappings = _load_mapping(map_file, sheet_name=plant_name)
    # supplement missing mapping pairs from uploaded system-cost file
    extra_pairs = _load_finished_pairs_from_system(q3_file)
    if extra_pairs:
        existing = {(m[1], m[3]) for m in mappings}
        for rec in extra_pairs:
            if (rec[1], rec[3]) not in existing:
                mappings.append(rec)
                existing.add((rec[1], rec[3]))
    semi_category = _load_semi_category(map_file, sheet_name=plant_name)
    if mappings:
        map_rows = []
        for cat, semi, semi_desc, prod, prod_desc in mappings:
            if not semi or not prod:
                continue
            map_rows.append(
                {
                    '物料号': prod,
                    '物料描述': prod_desc,
                    '原料号': semi,
                    '原料描述': semi_desc,
                }
            )
            # semi_category 专用于“半成品->分类”映射，来自 _load_semi_category（对应表“半成品/分类”列）
            # 这里不再用 _load_mapping 的 cat 覆盖，避免把口径带偏。
        map_df = pd.DataFrame(map_rows)
        map_df['物料号'] = map_df['物料号'].apply(_normalize_mat)
        map_df['原料号'] = map_df['原料号'].apply(_normalize_mat)

        df_work = df.copy()
        df_work['物料号_norm'] = df_work['物料号'].apply(_normalize_mat)
        df_work['原料号_norm'] = df_work['原料号'].apply(_normalize_mat)

        # 成品主行入库数量（原料号为空）
        in_by_prod = (
            df_work[
                df_work['原料号'].isna()
                | (df_work['原料号'].astype(str).str.strip() == '')
            ]
            .groupby('物料号_norm', as_index=False)['入库数量']
            .sum()
            .rename(columns={'物料号_norm': '物料号', '入库数量': '入库数量'})
        )

        # 成品明细（原料号3900开头）
        pair_sums = (
            df_work[
                df_work['原料号_norm'].astype(str).str.startswith('3900')
                & df_work['物料号_norm'].astype(str).str.match(r'^[A-Za-z]')
            ]
            .groupby(['物料号_norm', '原料号_norm'], as_index=False)[['实际数量', '实际金额', '配方数量']]
            .sum()
            .rename(columns={'物料号_norm': '物料号', '原料号_norm': '原料号'})
        )
        pair_sums['入库数量_回退'] = 0.0
        source_mode = '成品明细'

        # 若第一个文件缺少成品编码，回退到“按半成品汇总后映射”
        if pair_sums.empty:
            source_mode = '半成品回推'
            semi_base = df_work[df_work['物料号_norm'].astype(str).str.startswith('3900')].copy()
            semi_in = (
                semi_base[
                    semi_base['原料号'].isna()
                    | (semi_base['原料号'].astype(str).str.strip() == '')
                ]
                .groupby('物料号_norm', as_index=False)['入库数量']
                .sum()
                .rename(columns={'物料号_norm': '原料号', '入库数量': '入库数量_回退'})
            )
            semi_detail = (
                semi_base[
                    semi_base['原料号'].notna()
                    & (semi_base['原料号'].astype(str).str.strip() != '')
                    & (semi_base['原料号'].astype(str).str.strip() != '人工费用')
                ]
                .groupby('物料号_norm', as_index=False)[['实际数量', '实际金额', '配方数量']]
                .sum()
                .rename(columns={'物料号_norm': '原料号'})
            )
            semi_totals = semi_in.merge(semi_detail, on='原料号', how='outer')
            pair_sums = map_df[['物料号', '原料号']].merge(semi_totals, on='原料号', how='left')

        # Build base pairs:
        # - 成品明细口径: trust compare-file product+3900 pairs directly
        # - 半成品回推口径: use mapped pairs (already expanded above)
        if source_mode == '成品明细':
            finished_df = pair_sums.copy()
            # append mapping-only pairs to keep compatibility, values will be filled below (mostly 0)
            if not map_df.empty:
                map_keys = map_df[['物料号', '原料号']].drop_duplicates()
                cur_keys = finished_df[['物料号', '原料号']].drop_duplicates()
                extra_keys = map_keys.merge(cur_keys, on=['物料号', '原料号'], how='left', indicator=True)
                extra_keys = extra_keys[extra_keys['_merge'] == 'left_only'][['物料号', '原料号']]
                if not extra_keys.empty:
                    extra_keys['实际数量'] = 0.0
                    extra_keys['实际金额'] = 0.0
                    extra_keys['配方数量'] = 0.0
                    extra_keys['入库数量_回退'] = 0.0
                    finished_df = pd.concat([finished_df, extra_keys], ignore_index=True)
        else:
            finished_df = map_df.merge(pair_sums, on=['物料号', '原料号'], how='left')

        # Fill product/raw descriptions from mapping first
        if not map_df.empty:
            finished_df = finished_df.merge(
                map_df[['物料号', '原料号', '物料描述', '原料描述']].drop_duplicates(['物料号', '原料号']),
                on=['物料号', '原料号'],
                how='left',
            )
        else:
            finished_df['物料描述'] = ''
            finished_df['原料描述'] = ''

        # Product description fallback from compare file header rows
        prod_desc_map = (
            df_work[
                (df_work['物料号_norm'].astype(str).str.match(r'^[A-Za-z]'))
                & df_work['物料描述'].notna()
                & (df_work['物料描述'].astype(str).str.strip() != '')
            ][['物料号_norm', '物料描述']]
            .drop_duplicates('物料号_norm')
            .rename(columns={'物料号_norm': '物料号', '物料描述': '物料描述_主行'})
        )
        finished_df = finished_df.merge(prod_desc_map, on='物料号', how='left')
        finished_df['物料描述'] = finished_df.apply(
            lambda r: (
                r['物料描述']
                if (pd.notna(r.get('物料描述')) and str(r.get('物料描述')).strip() != '')
                else r.get('物料描述_主行', '')
            ),
            axis=1,
        )
        finished_df = finished_df.drop(columns=['物料描述_主行'], errors='ignore')

        finished_df = finished_df.merge(
            in_by_prod.rename(columns={'入库数量': '入库数量_成品'}),
            on='物料号',
            how='left',
        )
        finished_df['入库数量'] = finished_df.get('入库数量_成品', 0).fillna(0)
        if '入库数量_回退' in finished_df.columns:
            finished_df['入库数量'] = finished_df['入库数量'].where(
                finished_df['入库数量'] != 0,
                finished_df['入库数量_回退'].fillna(0),
            )
        finished_df = finished_df.drop(columns=['入库数量_成品', '入库数量_回退'], errors='ignore')
        for c in ['入库数量', '实际数量', '实际金额', '配方数量']:
            if c in finished_df.columns:
                finished_df[c] = finished_df[c].fillna(0)

        # keep only produced/used rows to match system-cost finished-sheet granularity
        finished_df = finished_df[
            (finished_df['入库数量'] != 0)
            | (finished_df['实际数量'] != 0)
            | (finished_df['实际金额'] != 0)
            | (finished_df['配方数量'] != 0)
        ].copy()

        # 补齐原料描述（优先映射表，其次第一个文件半成品主行）
        semi_desc = (
            df_work[
                (df_work['原料号'].isna() | (df_work['原料号'].astype(str).str.strip() == ''))
                & df_work['物料号_norm'].astype(str).str.startswith('3900')
            ][['物料号_norm', '物料描述']]
            .dropna(subset=['物料号_norm'])
            .drop_duplicates('物料号_norm')
            .rename(columns={'物料号_norm': '原料号', '物料描述': '原料描述_半成品'})
        )
        finished_df = finished_df.merge(semi_desc, on='原料号', how='left')
        finished_df['原料描述'] = finished_df.apply(
            lambda r: (
                r['原料描述']
                if (pd.notna(r.get('原料描述')) and str(r.get('原料描述')).strip() != '')
                else r.get('原料描述_半成品', '')
            ),
            axis=1,
        )
        finished_df = finished_df.drop(columns=['原料描述_半成品'], errors='ignore')

        # 扩展列：系列 / 实际收得率 / 配方收得率 / 部位 / 月份
        finished_df['系列'] = finished_df['原料号'].apply(lambda x: semi_category.get(_normalize_mat(x), ''))

        def _part_from_raw(raw):
            mat = _normalize_mat(raw)
            return _calculation_category_from_rawlist(
                raw_map.get(mat, ''),
                raw_special_map.get(mat, ''),
            )

        finished_df['部位'] = finished_df['原料号'].apply(_part_from_raw)
        if month_code and str(month_code).strip() != '':
            finished_df['月份'] = str(month_code).strip()
        else:
            m_month = re.search(r'(\d+)', str(month_label))
            finished_df['月份'] = m_month.group(1) if m_month else str(month_label).replace('月', '')
        finished_df['实际收得率'] = finished_df.apply(
            lambda r: (r['实际数量'] / r['入库数量']) if r['入库数量'] else 0,
            axis=1,
        )
        finished_df['配方收得率'] = finished_df.apply(
            lambda r: (r['配方数量'] / r['入库数量']) if r['入库数量'] else 0,
            axis=1,
        )
        finished_df['来源口径'] = source_mode

        # 删除“关键指标全为空/0”的行
        s_actual_qty = pd.to_numeric(finished_df.get('实际数量', 0), errors='coerce').fillna(0)
        s_actual_amt = pd.to_numeric(finished_df.get('实际金额', 0), errors='coerce').fillna(0)
        s_formula_qty = pd.to_numeric(finished_df.get('配方数量', 0), errors='coerce').fillna(0)
        s_actual_yield = pd.to_numeric(finished_df.get('实际收得率', 0), errors='coerce').fillna(0)
        s_formula_yield = pd.to_numeric(finished_df.get('配方收得率', 0), errors='coerce').fillna(0)
        all_empty_mask = (
            (s_actual_qty == 0)
            & (s_actual_amt == 0)
            & (s_formula_qty == 0)
            & (s_actual_yield == 0)
            & (s_formula_yield == 0)
        )
        finished_df = finished_df[~all_empty_mask].copy()

        finished_df = finished_df[
            finished_df['原料号'].astype(str).str.startswith('3900')
            & finished_df['物料号'].astype(str).str.match(r'^[A-Za-z]')
        ].copy()
        part_order_map = {'胸肉': 0, '腿肉': 1, '特殊': 2, '其他': 3}
        finished_df['_part_order'] = finished_df['部位'].apply(
            lambda x: part_order_map.get(str(x).strip(), 2) if pd.notna(x) else 2
        )
        finished_df = finished_df.sort_values(['_part_order', '物料号', '原料号']).reset_index(drop=True)
        finished_df = finished_df.drop(columns=['_part_order'], errors='ignore')
        ordered = [
            '物料号', '物料描述', '入库数量', '原料号', '原料描述',
            '实际数量', '实际金额', '配方数量',
            '系列', '实际收得率', '配方收得率', '部位', '月份',
        ]
        finished_df = finished_df[[c for c in ordered if c in finished_df.columns]]

        # 排除所有原料描述都含"碎肉"的物料
        if not finished_df.empty and excluded_all_scrap_desc_mats:
            finished_df = finished_df[~finished_df["物料号"].astype(str).isin(excluded_all_scrap_desc_mats)].copy()


    # Keep all materials/rows; do not filter by raw list
    df = df.copy()

    # Build material -> category mapping from raw list (by part)
    mapping = {}
    market_category_mapping = {}
    for mat in df['物料号'].unique():
        part = raw_map.get(mat, '')
        source_category = _category_from_part(part)
        market_category_mapping[mat] = source_category
        mapping[mat] = _calculation_category_from_rawlist(part, raw_special_map.get(mat, ''))

    df = df[df['物料号'].isin(mapping.keys())].copy()

    agg = {}
    for _, row in df.iterrows():
        mat = row['物料号']
        if mat not in agg:
            agg[mat] = {
                '物料号': mat,
                '分类': mapping[mat],
                '物料描述': row['物料描述'],
                '入库数量': 0.0,
                '入库金额': 0.0,
                '调整后实际量': 0.0,
                '调整后实际额': 0.0,
                '碎肉量': 0.0,
                '人工费用实际额': 0.0,
                '存在负值实际数量': False,
                '其他负值数量': 0.0,
                '其他负值系数分子': 0.0,
                '规格外数量': 0.0,
                '淤血断骨数量': 0.0,
                '规格外系数分子': 0.0,
                '淤血断骨系数分子': 0.0,
                '无法识别系数原料': [],
                '其他系数': 0.0,
                '计价系数': None,
                '副产品明细': [],
                '副产品计价明细': [],
            }
        if row['物料描述']:
            agg[mat]['物料描述'] = row['物料描述']

        raw = row['原料号']
        raw_desc = row['原料描述']

        if raw == '' or pd.isna(raw):
            agg[mat]['入库数量'] += row['入库数量']
            agg[mat]['入库金额'] += row['入库金额']
            continue

        if raw == '人工费用' or ('人工' in raw_desc):
            agg[mat]['人工费用实际额'] += row['实际金额']
            continue

        if row['实际数量'] < 0:
            agg[mat]['碎肉量'] += row['实际数量']
            agg[mat]['存在负值实际数量'] = True
            neg_qty = abs(float(row['实际数量']))
            agg[mat]['其他负值数量'] += neg_qty
            agg[mat]['副产品明细'].append((neg_qty, raw, raw_desc))
            subtype = _byproduct_type_from_desc(raw_desc, raw, agg[mat].get('物料描述', ''))
            raw_factor = byproduct_factor_map.get(raw)
            desc_factor = _factor_for_type(raw_factor, subtype, default=None) if subtype else None
            if desc_factor is None and raw_factor is not None and not subtype:
                pair = _factor_pair(raw_factor)
                if pair['规格外'] == pair['淤血断骨']:
                    desc_factor = pair['规格外']
            # Coefficient tables are maintained primarily by semi-finished
            # material number. When a negative byproduct line uses a raw
            # material number, inherit the parent material's pair first.
            if desc_factor is None and subtype:
                parent_factor = byproduct_factor_map.get(mat)
                desc_factor = _factor_for_type(parent_factor, subtype, default=None)
            # Full-wing self-splitting has no specification-excess output;
            # its blood/bone byproduct uses the confirmed 0.50 rule.
            if desc_factor is None and subtype and ('全翅自分切' in str(raw_desc) or '全翅分割' in str(mat)):
                desc_factor = 0.0 if subtype == '规格外' else 0.5
            if desc_factor is None:
                desc_factor = _scrap_factor_for_other_desc(raw_desc, raw, default=None)
            if desc_factor is None and not subtype:
                pair = _factor_pair(byproduct_factor_map.get(mat))
                if pair['规格外'] == pair['淤血断骨']:
                    desc_factor = pair['规格外']
            if desc_factor is None:
                agg[mat]['无法识别系数原料'].append((raw, raw_desc))
                if _uses_byproduct_profile_bridge(mapping[mat]):
                    factor_conflicts.append({'类型': '副产品计价缺失', '半成品物料号': mat,
                                            '原料号': raw, '原料描述': raw_desc,
                                            '原因': '分类或计价系数缺失，成本及影响留空'})
                else:
                    desc_factor = 1.0
            agg[mat]['副产品计价明细'].append((neg_qty, desc_factor, subtype, raw))
            agg[mat]['其他负值系数分子'] += neg_qty * (desc_factor or 0.0)
            if subtype == '规格外':
                agg[mat]['规格外数量'] += neg_qty
                agg[mat]['规格外系数分子'] += neg_qty * (desc_factor or 0.0)
            elif subtype == '淤血断骨':
                agg[mat]['淤血断骨数量'] += neg_qty
                agg[mat]['淤血断骨系数分子'] += neg_qty * (desc_factor or 0.0)
            continue

        agg[mat]['调整后实际量'] += row['实际数量']
        agg[mat]['调整后实际额'] += row['实际金额']

    # Fallback for 入库数量:
    # Primary logic uses main/header rows (原料号为空). Some source files may not carry that row clearly.
    # In that case, align with reference BB2 detail behavior by taking max positive 入库数量 per 物料号.
    try:
        in_qty_fallback = (
            df.assign(_inq=pd.to_numeric(df['入库数量'], errors='coerce').fillna(0.0))
              .groupby('物料号', as_index=False)['_inq']
              .max()
        )
        in_qty_map = dict(zip(in_qty_fallback['物料号'], in_qty_fallback['_inq']))
        for mat in agg:
            if float(agg[mat].get('入库数量', 0.0) or 0.0) == 0.0:
                agg[mat]['入库数量'] = float(in_qty_map.get(mat, 0.0) or 0.0)
    except Exception:
        pass

    for mat, v in agg.items():
        table_factor = byproduct_factor_map.get(_normalize_mat(mat))
        if table_factor is not None:
            v['计价系数'] = _factor_scalar(table_factor)
            pair = _factor_pair(table_factor)
            v['规格外系数'] = pair.get('规格外')
            v['淤血断骨系数'] = pair.get('淤血断骨')
        # Leg/chest use their fixed category rules.  Other, special and any
        # user-defined category use the per-material/by-product coefficient.
        if v.get('分类') in {'腿肉', '胸肉'}:
            continue
        neg_qty = float(v.get('其他负值数量', 0.0) or 0.0)
        factor_num = float(v.get('其他负值系数分子', 0.0) or 0.0)
        if neg_qty > 0:
            if (not _uses_byproduct_profile_bridge(v['分类'])
                    and table_factor is None and v.get('无法识别系数原料')):
                for raw, desc in v['无法识别系数原料']:
                    factor_conflicts.append({
                        '类型': '静默使用1.0',
                        '半成品物料号': _normalize_mat(mat),
                        '半成品描述': v.get('物料描述', ''),
                        '原料号': _normalize_mat(raw),
                        '原料描述': desc or '',
                        '采用系数': 1.0,
                    })
            v['其他系数'] = factor_num / neg_qty
        else:
            v['其他系数'] = 0.0
        # 业务口径：副产品计价系数以“副产品计价原则系数表”为准。
        if table_factor is not None and not _uses_byproduct_profile_bridge(v['分类']):
            v['其他系数'] = _factor_scalar(table_factor)

    # 每个半成品的 BOM（完全对齐参考口径）：
    # 1) BOM描述：等价 XLOOKUP(物料号, XX腿肉/胸肉!S:S, XX腿肉/胸肉!R:R) 的首匹配
    # 2) BOM占比：等价 SUMIFS(XX腿肉/胸肉!U:U, XX腿肉/胸肉!A:A, 物料号)
    #    其中 U 列按模型表定义为“人工费用单耗”
    bom_info = {}
    bom_src = df[df['物料号'].astype(str).str.match(r'^390')].copy()
    if not bom_src.empty:
        for mat, sub in bom_src.groupby('物料号'):
            sub = sub.copy()

            # BOM描述：首个“配方数量>0”的配方文本
            sub_pos = sub[pd.to_numeric(sub['配方数量'], errors='coerce').fillna(0) > 0]
            bom_desc = ''
            if not sub_pos.empty:
                first_desc = sub_pos['原料描述'].dropna().astype(str)
                first_desc = first_desc[first_desc.str.strip() != '']
                if not first_desc.empty:
                    bom_desc = first_desc.iloc[0].strip()

            # BOM占比：SUMIFS(U:U, A:A, 物料号) 等价口径
            # 参考表 U 列 = IF(原料号='人工费用', 入库数量/T, 0)
            # 其中 T 来自 IF(H>0,H,0) 的汇总，即“正向配方数量汇总”
            labor_in = float(agg.get(mat, {}).get('入库数量', 0.0))
            formula_total = (
                pd.to_numeric(sub['配方数量'], errors='coerce')
                .fillna(0)
                .where(pd.to_numeric(sub['配方数量'], errors='coerce').fillna(0) > 0, 0)
                .sum()
            )
            bom_pct = (labor_in / formula_total) if formula_total else 0.0

            bom_info[mat] = {
                'BOM': bom_desc,
                'BOM占比': bom_pct,
                '配方汇总量': float(formula_total),
            }

    # Row order for all line types
    row_order = {
        f'{month_label}实际单价': 0,
        reference_price_label: 1,
        f'{month_label}规格占比': 2,
        reference_ratio_label: 3,
        '差异': 4,
        '对半成品成本的影响-单位成本': 5,
        '对半成品成本的影响-总成本': 6,
    }

    def _to_instock_k_no_dec(in_qty):
        if in_qty in (None, ''):
            return None
        try:
            v = float(in_qty)
        except Exception:
            return None
        if v == 0:
            return None
        # Keep raw precision; display format controls visible decimals.
        return v / 1000.0

    # 业务口径：半成品本身是“碎肉”的不带入 TSC 计算；
    # 明细/人工/半成品原始数据仍保留。
    excluded_scrap_tsc_mats = {
        mat for mat, v in agg.items()
        if _is_scrap_semi_material(v.get('物料描述', ''))
    }
    # 新增排除规则：物料所有非空含人工的原料描述都含“碎肉”的也不带入
    excluded_scrap_tsc_mats |= excluded_all_scrap_desc_mats

    records = []
    for mat, v in agg.items():
        if mat in excluded_scrap_tsc_mats:
            continue
        adj_qty = v['调整后实际量']
        adj_amt = v['调整后实际额']
        in_qty = v['入库数量']
        in_qty_k = _to_instock_k_no_dec(in_qty)
        scrap_qty = v['碎肉量']

        auxiliary = adj_qty
        unit = adj_amt / adj_qty if adj_qty != 0 else None
        scrap_ratio = (abs(scrap_qty) / auxiliary) if auxiliary != 0 else None
        util = (in_qty / auxiliary) if auxiliary != 0 else None
        loss = (1 - util - scrap_ratio) if auxiliary != 0 else None
        factor = _scrap_factor_for_category(
            v['分类'],
            v.get('物料描述', ''),
            v.get('物料号', ''),
            v.get('存在负值实际数量', False),
            v.get('其他系数'),
            v.get('计价系数'),
        )
        raw_cost = _current_tsc_raw_cost(v, unit, util, loss, factor)
        v['本月原料成本'] = raw_cost
        labor = (v['人工费用实际额'] / in_qty) if in_qty != 0 else None
        total = (raw_cost + labor) if (raw_cost is not None and labor is not None) else None

        evidence = {}
        if _uses_byproduct_profile_bridge(v['分类']):
            input_qty = v.get('调整后实际量', 0.0)
            for kind in ('规格外', '淤血断骨'):
                quantity = v.get(f'{kind}数量', 0.0)
                evidence[f'{kind}占比'] = quantity / input_qty if input_qty else None
                evidence[f'{kind}系数'] = v.get(f'{kind}系数')

        records.append({
            **evidence,
            '物料号': v['物料号'],
            '分类': v['分类'],
            '物料描述': v['物料描述'],
            '行类型': f'{month_label}实际单价',
            '影响口径': '',
            '行序': row_order[f'{month_label}实际单价'],
            '半成品入库量': in_qty_k,
            'BOM': bom_info.get(mat, {}).get('BOM', ''),
            'BOM占比': bom_info.get(mat, {}).get('BOM占比'),
            '调整后实际量': adj_qty,
            '调整后实际额': adj_amt,
            '碎肉量': scrap_qty,
            '修形前原料综合耗用单价': unit,
            '修形利用率': util,
            '损耗率': loss,
            '半成品原料成本': raw_cost,
            '半成品修形人工成本': labor,
            '半成品总成本': total,
        })

    result = pd.DataFrame(records)
    # Qx/TSC reference sheets are read once and reused, including custom
    # categories supplied through 原料清单. Missing custom sheets are allowed.
    category_order = ['腿肉', '胸肉', '其他', '特殊']
    all_categories = category_order + sorted(set(mapping.values()) - set(category_order))
    reference_layouts = {}
    q3_tsc_df_by_sheet = {}
    for category in all_categories:
        sheet = _tsc_sheet_name_for_category(category)
        layout = _get_tsc_raw_columns(q3_file, sheet)
        reference_layouts[category] = layout
        q3_tsc_df_by_sheet[sheet] = layout[2]
    raw_cols_legs, comp_col_legs, df_q3_legs, spec_map_legs = reference_layouts.get('腿肉', ([], None, None, {}))
    raw_cols_breast, comp_col_breast, df_q3_breast, spec_map_breast = reference_layouts.get('胸肉', ([], None, None, {}))
    raw_cols_other, comp_col_other, df_q3_other, spec_map_other = reference_layouts.get('其他', ([], None, None, {}))
    raw_cols_special, comp_col_special, df_q3_special, spec_map_special = reference_layouts.get('特殊', ([], None, None, {}))
    # Add reference actual price / current ratio / reference ratio rows
    extra_rows = []
    for mat, v in agg.items():
        if mat in excluded_scrap_tsc_mats:
            continue
        tsc_sheet = _tsc_sheet_name_for_category(v['分类'])
        q3_df = q3_tsc_df_by_sheet.get(tsc_sheet)
        q3_ratio = _find_tsc_reference_value_in_df(
            q3_df,
            mat,
            reference_ratio_label,
            quarter_label,
            prefer_quarter=False,
        )
        nov_ratio = None
        q3_metrics = _find_tsc_reference_metrics_in_df(
            q3_df,
            mat,
            reference_price_label,
            quarter_label,
            prefer_quarter=False,
        )
        has_reference_metrics = _has_tsc_reference_metrics(q3_metrics)
        if not has_reference_metrics:
            # Ratios carried on an otherwise empty/new-material row are not a
            # historical actual basis; keep the entire reference block blank.
            q3_ratio = None
        factor = _scrap_factor_for_category(
            v['分类'],
            v.get('物料描述', ''),
            v.get('物料号', ''),
            v.get('存在负值实际数量', False),
            v.get('其他系数'),
            v.get('计价系数'),
        )
        q3_metrics = q3_metrics or {}
        if not has_reference_metrics:
            q3_metrics = {}
        reference_profile = None
        current_profile = []
        if _uses_byproduct_profile_bridge(v['分类']):
            current_profile = _priced_byproduct_profile(v)
            reference_row = q3_metrics.get('_reference_row_index')
            if q3_df is not None and reference_row is not None:
                reference_profile = _reference_byproduct_profile(
                    q3_df, reference_row, factor)
        # Historical metrics are the uploaded actual values for every category.
        # Current valuation factors and historical profiles must not replace
        # those values or fill missing historical costs by calculation.
        in_qty = v.get('入库数量', 0.0)
        in_qty_k = _to_instock_k_no_dec(in_qty)

        for label, val in [
            (f'{month_label}规格占比', nov_ratio),
            (reference_ratio_label, q3_ratio),
        ]:
            extra_rows.append({
                '物料号': mat,
                '分类': v['分类'],
                '物料描述': v['物料描述'],
                '行类型': label,
                '影响口径': '',
                '行序': row_order[label],
                '半成品入库量': in_qty_k,
                'BOM': bom_info.get(mat, {}).get('BOM', ''),
                'BOM占比': bom_info.get(mat, {}).get('BOM占比'),
                '调整后实际量': None,
                '调整后实际额': None,
                '碎肉量': None,
                '修形前原料综合耗用单价': val,
                '修形利用率': None,
                '损耗率': None,
                '半成品原料成本': None,
                '半成品修形人工成本': None,
                '半成品总成本': None,
            })

        if q3_metrics is not None:
            extra_rows.append({
                '物料号': mat,
                '分类': v['分类'],
                '物料描述': v['物料描述'],
                '行类型': reference_price_label,
                '影响口径': '' if has_reference_metrics else '新增无基期',
                '行序': row_order[reference_price_label],
                '半成品入库量': in_qty_k,
                'BOM': bom_info.get(mat, {}).get('BOM', ''),
                'BOM占比': bom_info.get(mat, {}).get('BOM占比'),
                '调整后实际量': None,
                '调整后实际额': None,
                '碎肉量': None,
                '修形前原料综合耗用单价': q3_metrics.get('修形前原料综合耗用单价'),
                '修形利用率': q3_metrics.get('修形利用率'),
                '损耗率': q3_metrics.get('损耗率'),
                '半成品原料成本': q3_metrics.get('半成品原料成本'),
                '半成品修形人工成本': q3_metrics.get('半成品修形人工成本'),
                '半成品总成本': q3_metrics.get('半成品总成本'),
            })

            # 差异 + 对半成品成本的影响（单位成本/总成本）
            in_qty = v.get('入库数量', 0.0)
            in_qty_k = _to_instock_k_no_dec(in_qty)
            adj_qty = v.get('调整后实际量', 0.0)
            adj_amt = v.get('调整后实际额', 0.0)
            scrap_qty = v.get('碎肉量', 0.0)
            month_unit = (adj_amt / adj_qty) if adj_qty else None
            month_util = (in_qty / adj_qty) if adj_qty else None
            month_scrap = (abs(scrap_qty) / adj_qty) if adj_qty else None
            month_loss = (1 - month_util - month_scrap) if adj_qty else None
            month_raw_cost = v.get('本月原料成本')
            month_labor = (v['人工费用实际额'] / in_qty) if in_qty else None
            month_total = (month_raw_cost + month_labor) if (month_raw_cost is not None and month_labor is not None) else None

            if has_reference_metrics:
                diff_unit = _tsc_reference_diff(month_unit, q3_metrics.get('修形前原料综合耗用单价'))
                diff_util = _tsc_reference_diff(month_util, q3_metrics.get('修形利用率'))
                diff_loss = _tsc_loss_diff(month_loss, q3_metrics.get('损耗率'))
                display_diff_loss = diff_loss
                diff_raw_cost = _tsc_reference_diff(month_raw_cost, q3_metrics.get('半成品原料成本'))
                diff_labor = _tsc_reference_diff(month_labor, q3_metrics.get('半成品修形人工成本'))
                diff_total = _tsc_reference_diff(month_total, q3_metrics.get('半成品总成本'))
                diff_ratio = (nov_ratio - q3_ratio) if (nov_ratio is not None and q3_ratio is not None) else None
            else:
                diff_unit = None
                diff_util = None
                diff_loss = None
                display_diff_loss = None
                diff_raw_cost = None
                diff_labor = None
                diff_total = None
                diff_ratio = None

            def _raw_cost_by(unit_price, util_rate, loss_rate, k):
                return _tsc_raw_cost_by(unit_price, util_rate, loss_rate, k)

            extra_rows.append({
                '物料号': mat,
                '分类': v['分类'],
                '物料描述': v['物料描述'],
                '行类型': '差异',
                '影响口径': '',
                '行序': row_order['差异'],
                '半成品入库量': in_qty_k,
                'BOM': bom_info.get(mat, {}).get('BOM', ''),
                'BOM占比': bom_info.get(mat, {}).get('BOM占比'),
                '调整后实际量': None,
                '调整后实际额': None,
                '碎肉量': None,
                # 参考口径：差异首列=当月单价-季度单价
                '修形前原料综合耗用单价': diff_unit,
                '修形利用率': diff_util,
                '损耗率': display_diff_loss,
                '半成品原料成本': diff_raw_cost,
                '半成品修形人工成本': diff_labor,
                '半成品总成本': diff_total,
            })

            # 参考表“对半成品成本的影响-单位成本”分解口径
            # 1) 单价影响：RawCost(月单价, 参考利用率, 参考损耗率) - 参考原料成本。
            # This is the price-first bridge used by the reference workbook.
            if has_reference_metrics:
                unit_impact_price = _tsc_price_impact(
                    month_unit,
                    q3_metrics.get('修形利用率'),
                    q3_metrics.get('损耗率'),
                    q3_metrics.get('半成品原料成本'),
                    factor,
                    diff_unit,
                )

                # 2) 损耗率影响：按参考表公式口径，只有参考损耗率大于 0 时才分解损耗影响。
                unit_impact_loss = _tsc_loss_impact(
                    month_raw_cost,
                    month_unit,
                    month_util,
                    q3_metrics.get('损耗率'),
                    (
                        factor
                        if str(v.get('分类') or '').strip() not in {'腿肉', '胸肉'}
                        else _tsc_loss_impact_factor(factor)
                    ),
                    diff_loss,
                    month_loss=month_loss,
                    category=v.get('分类'),
                )

                # 3) 利用率影响：半成品原料成本差异 - 单价影响 - 损耗率影响
                unit_impact_util = None
                if diff_util not in (None, 0):
                    if diff_raw_cost is not None and unit_impact_price is not None and unit_impact_loss is not None:
                        unit_impact_util = diff_raw_cost - unit_impact_price - unit_impact_loss
                    else:
                        unit_impact_util = 0
                elif diff_util == 0:
                    unit_impact_util = 0.0
                if _should_use_byproduct_profile_bridge(v['分类'], reference_profile):
                    unit_impact_price, unit_impact_util, unit_impact_loss, bridge_error = _byproduct_bridge(
                        month_unit, month_util, q3_metrics.get('修形利用率'),
                        q3_metrics.get('损耗率'), month_raw_cost,
                        q3_metrics.get('半成品原料成本'), current_profile, reference_profile,
                        factor,
                    )
                    if bridge_error:
                        factor_conflicts.append({
                            '类型': '副产品分解不可用', '半成品物料号': mat,
                            '半成品描述': v.get('物料描述', ''), '原因': bridge_error,
                        })
            else:
                unit_impact_price = None
                unit_impact_loss = None
                unit_impact_util = None

            unit_impact_raw_total = None
            if has_reference_metrics and v['分类'] not in {'腿肉', '胸肉'}:
                unit_impact_raw_total = diff_raw_cost
            if (
                unit_impact_price is not None
                and unit_impact_util is not None
                and unit_impact_loss is not None
            ):
                unit_impact_raw_total = unit_impact_price + unit_impact_util + unit_impact_loss

            unit_impact_labor = diff_labor if has_reference_metrics else None
            unit_impact_total = None
            if unit_impact_raw_total is not None and unit_impact_labor is not None:
                unit_impact_total = unit_impact_raw_total + unit_impact_labor

            extra_rows.append({
                '物料号': mat,
                '分类': v['分类'],
                '物料描述': v['物料描述'],
                '行类型': '对半成品成本的影响',
                '影响口径': '单位成本',
                '行序': row_order['对半成品成本的影响-单位成本'],
                '半成品入库量': in_qty_k,
                'BOM': bom_info.get(mat, {}).get('BOM', ''),
                'BOM占比': bom_info.get(mat, {}).get('BOM占比'),
                '调整后实际量': None,
                '调整后实际额': None,
                '碎肉量': None,
                # 参考公式分解
                '修形前原料综合耗用单价': unit_impact_price,
                '修形利用率': unit_impact_util,
                '损耗率': unit_impact_loss,
                '半成品原料成本': unit_impact_raw_total,
                '半成品修形人工成本': unit_impact_labor,
                '半成品总成本': unit_impact_total,
            })
            extra_rows.append({
                '物料号': mat,
                '分类': v['分类'],
                '物料描述': v['物料描述'],
                '行类型': '对半成品成本的影响',
                '影响口径': '总成本',
                '行序': row_order['对半成品成本的影响-总成本'],
                '半成品入库量': in_qty_k,
                'BOM': bom_info.get(mat, {}).get('BOM', ''),
                'BOM占比': bom_info.get(mat, {}).get('BOM占比'),
                '调整后实际量': None,
                '调整后实际额': None,
                '碎肉量': None,
                # 总成本影响口径：单位影响 * 半成品入库量(千kg)
                '修形前原料综合耗用单价': (unit_impact_price * in_qty_k) if (unit_impact_price is not None and in_qty_k is not None) else None,
                '修形利用率': (unit_impact_util * in_qty_k) if (unit_impact_util is not None and in_qty_k is not None) else None,
                '损耗率': (unit_impact_loss * in_qty_k) if (unit_impact_loss is not None and in_qty_k is not None) else None,
                '半成品原料成本': (unit_impact_raw_total * in_qty_k) if (unit_impact_raw_total is not None and in_qty_k is not None) else None,
                '半成品修形人工成本': (unit_impact_labor * in_qty_k) if (unit_impact_labor is not None and in_qty_k is not None) else None,
                '半成品总成本': (unit_impact_total * in_qty_k) if (unit_impact_total is not None and in_qty_k is not None) else None,
            })

    if '行序' not in result.columns:
        result['行序'] = row_order[f'{month_label}实际单价']
    if extra_rows:
        extra_df = pd.DataFrame(extra_rows)
        if not extra_df.dropna(how='all').empty:
            result = pd.concat([result, extra_df], ignore_index=True)
    if '物料号' not in result.columns:
        result['物料号'] = ''
    if '分类' not in result.columns:
        result['分类'] = ''
    if '行序' not in result.columns:
        result['行序'] = 0
    legs = result[result['分类'] == '腿肉'].sort_values(['物料号', '行序'])
    breast = result[result['分类'] == '胸肉'].sort_values(['物料号', '行序'])
    other = result[
        (result['分类'] == '其他') & (result['物料号'].astype(str).str.startswith('390'))
    ].sort_values(['物料号', '行序'])
    special = result[
        (result['分类'] == '特殊') & (result['物料号'].astype(str).str.startswith('390'))
    ].sort_values(['物料号', '行序'])
    custom_categories = [c for c in all_categories if c not in BUILTIN_TSC_CATEGORIES]
    custom_parts = {
        category: result[
            result['分类'] == category
        ].sort_values(['物料号', '行序'])
        for category in custom_categories
    }

    def _drop_excluded_tsc_mats(df_part):
        if not excluded_scrap_tsc_mats or df_part.empty:
            return df_part
        return df_part[~df_part['物料号'].astype(str).isin(excluded_scrap_tsc_mats)].copy()

    legs_for_tsc = _drop_excluded_tsc_mats(legs)
    breast_for_tsc = _drop_excluded_tsc_mats(breast)
    other_for_tsc = _drop_excluded_tsc_mats(other)
    special_for_tsc = _drop_excluded_tsc_mats(special)
    custom_parts_for_tsc = {
        category: _drop_excluded_tsc_mats(part)
        for category, part in custom_parts.items()
    }

    # Build the fresh/frozen × specification usage matrix.
    df_calc = df.copy()
    df_calc = df_calc[df_calc['原料号'] != '']
    df_calc['正向数量'] = df_calc['实际数量'].where(df_calc['实际数量'] > 0, 0)
    df_calc['正向金额'] = df_calc['实际金额'].where(df_calc['实际数量'] > 0, 0)

    grp = (
        df_calc.groupby(['物料号', '原料号'], as_index=False)[['正向数量', '正向金额']]
        .sum()
        .rename(columns={'原料号': '原料号_raw'})
    )

    desc_map = {k: v['物料描述'] for k, v in agg.items()}
    raw_desc_map = {}
    raw_desc_src = df_calc.copy()
    raw_desc_src['原料号_norm'] = raw_desc_src['原料号'].apply(_normalize_mat)
    raw_desc_src = raw_desc_src[
        (raw_desc_src['原料号_norm'] != '')
        & (raw_desc_src['原料号_norm'] != '人工费用')
    ]
    if not raw_desc_src.empty:
        raw_desc_map = (
            raw_desc_src.groupby('原料号_norm')['原料描述']
            .agg(lambda s: next((str(v).strip() for v in s if pd.notna(v) and str(v).strip() != ''), ''))
            .to_dict()
        )

    raw_metadata = _load_raw_spec_metadata(q3_file)

    def build_matrix_rows(materials, legacy_raw_cols, legacy_comp_col, df_q3, legacy_spec_map, category_label):
        rows = []
        base_cols = ['物料号', '物料描述', '行类型', '分类']
        layout_category = _tsc_layout_category(category_label)
        matrix_cols = _tsc_matrix_columns(layout_category)
        for mat in materials:
            mat = _normalize_mat(mat)
            mat_desc = desc_map.get(mat, '')
            mat_rows = grp[grp['物料号'] == mat]
            qty_by_key, amt_by_key = _aggregate_tsc_usage_rows(
                mat_rows,
                category_label,
                raw_metadata,
                raw_desc_map,
            )

            total_qty = sum(qty_by_key.get(k, 0.0) for k in matrix_cols if '合计' not in k and k != '累计')
            total_amt = sum(amt_by_key.get(k, 0.0) for k in matrix_cols if '合计' not in k and k != '累计')

            def _with_summaries(source, value_kind):
                out = dict(source)
                if layout_category == '其他':
                    if value_kind == 'unit':
                        out['鲜冻品合计'] = (total_amt / total_qty) if total_qty else None
                    else:
                        values = [out.get('鲜品'), out.get('冻品'), out.get(SELF_PROCESSED_BUCKET)]
                        present = [v for v in values if not _is_missing_number(v)]
                        out['鲜冻品合计'] = sum(present) if present else None
                    return out
                specs = TSC_USAGE_SPECS[layout_category]
                for kind in ('鲜品', '冻品'):
                    keys = [f'{kind}|{spec}' for spec in specs]
                    if value_kind == 'unit':
                        q = sum(qty_by_key.get(k, 0.0) for k in keys)
                        a = sum(amt_by_key.get(k, 0.0) for k in keys)
                        out[f'{kind}合计'] = (a / q) if q else None
                    else:
                        values = [out.get(k) for k in keys]
                        present = [v for v in values if not _is_missing_number(v)]
                        out[f'{kind}合计'] = sum(present) if present else None
                if value_kind == 'unit':
                    out['累计'] = (total_amt / total_qty) if total_qty else None
                else:
                    values = [out.get('鲜品合计'), out.get('冻品合计'), out.get(SELF_PROCESSED_BUCKET)]
                    present = [v for v in values if not _is_missing_number(v)]
                    out['累计'] = sum(present) if present else None
                return out

            current_qty = {k: v / 1000 for k, v in qty_by_key.items() if '合计' not in k and k != '累计'}
            current_qty = _with_summaries(current_qty, 'sum')
            current_ratio = {
                k: (v / total_qty if total_qty else None)
                for k, v in qty_by_key.items() if '合计' not in k and k != '累计'
            }
            current_ratio = _with_summaries(current_ratio, 'sum')
            current_unit = {
                k: (amt_by_key.get(k, 0.0) / v if v else None)
                for k, v in qty_by_key.items() if '合计' not in k and k != '累计'
            }
            current_unit = _with_summaries(current_unit, 'unit')

            # Reference-period matrix values must come only from the uploaded
            # historical system-cost workbook. Never substitute current-period
            # amounts: doing so made newly introduced materials look as though
            # they had 25Q4 history.
            reference_amount = _find_tsc_matrix_reference_values(
                df_q3,
                mat,
                reference_price_label,
                quarter_label,
                layout_category,
                raw_metadata,
                legacy_raw_cols,
                legacy_spec_map,
                label_kind='amount',
            )
            if reference_amount and any(
                not _is_missing_number(v) and abs(float(v)) > 1e-12
                for v in reference_amount.values()
            ):
                reference_amount = _with_summaries(reference_amount, 'sum')
            else:
                reference_amount = {}
            q3_ratio = _find_tsc_matrix_reference_values(
                df_q3,
                mat,
                reference_ratio_label,
                quarter_label,
                layout_category,
                raw_metadata,
                legacy_raw_cols,
                legacy_spec_map,
                label_kind='ratio',
            )
            q3_ratio = _with_summaries(q3_ratio, 'sum') if q3_ratio else {}
            for label, source in [
                (f'{month_label}实际单价', current_qty),
                (reference_price_label, reference_amount),
                (f'{month_label}规格占比', current_ratio),
                (reference_ratio_label, q3_ratio),
                ('差异', current_unit),
            ]:
                row = {'物料号': mat, '物料描述': mat_desc, '行类型': label, '分类': category_label}
                for key in matrix_cols:
                    row[key] = source.get(key)
                row['综合单价'] = None
                rows.append(row)
        if not rows:
            return pd.DataFrame(columns=base_cols + matrix_cols + ['综合单价'])
        return pd.DataFrame(rows)

    raw_usage_legs = build_matrix_rows(legs_for_tsc['物料号'].unique(), raw_cols_legs, comp_col_legs, df_q3_legs, spec_map_legs, '腿肉')
    raw_usage_breast = build_matrix_rows(breast_for_tsc['物料号'].unique(), raw_cols_breast, comp_col_breast, df_q3_breast, spec_map_breast, '胸肉')
    raw_usage_other = build_matrix_rows(other_for_tsc['物料号'].unique(), raw_cols_other, comp_col_other, df_q3_other, spec_map_other, '其他')
    raw_usage_special = build_matrix_rows(
        special_for_tsc['物料号'].unique(),
        raw_cols_special,
        comp_col_special,
        df_q3_special,
        spec_map_special,
        '特殊',
    )
    spec_map_legs = {key: key.split('|', 1)[-1] for key in _tsc_matrix_columns('腿肉')}
    spec_map_breast = {key: key.split('|', 1)[-1] for key in _tsc_matrix_columns('胸肉')}
    spec_map_other = {key: key for key in _tsc_matrix_columns('其他')}
    spec_map_special = {key: key.split('|', 1)[-1] for key in _tsc_matrix_columns('特殊')}
    custom_raw_usage = {}
    custom_spec_maps = {}
    for category, part in custom_parts_for_tsc.items():
        legacy_raw_cols, legacy_comp_col, q3_df, legacy_spec_map = reference_layouts.get(
            category,
            ([], None, None, {}),
        )
        custom_raw_usage[category] = build_matrix_rows(
            part['物料号'].unique(),
            legacy_raw_cols,
            legacy_comp_col,
            q3_df,
            legacy_spec_map,
            category,
        )
        custom_spec_maps[category] = {key: key for key in _tsc_matrix_columns(category)}

    # Build BB2-style detail sheets
    totals = {}
    for mat, v in agg.items():
        aux = v['调整后实际量']
        unit = v['调整后实际额'] / aux if aux != 0 else 0
        scrap_ratio = abs(v['碎肉量']) / aux if aux != 0 else 0
        totals[mat] = {
            '辅助': aux,
            '总单价': unit,
            '碎肉占比': scrap_ratio,
            '修形利用率': (v['入库数量'] / aux) if aux != 0 else 0,
            '失水率': (1 - (v['入库数量'] / aux) - scrap_ratio) if aux != 0 else 0,
        }

    bb2_rows = []
    for _, row in df.iterrows():
        mat = row['物料号']
        if mat not in totals:
            continue
        total = totals[mat]
        raw = row['原料号']
        raw_desc = row['原料描述']
        is_header = raw == ''
        is_labor = raw == '人工费用' or ('人工' in raw_desc)
        is_scrap = row['实际数量'] < 0

        adj_qty = (
            row['实际数量'] if (not is_header and not is_labor and not is_scrap)
            else (total['辅助'] if is_labor else 0)
        )
        adj_amt = (
            row['实际金额'] if (not is_header and not is_labor and not is_scrap)
            else (agg[mat]['调整后实际额'] if is_labor else 0)
        )
        scrap_qty = row['实际数量'] if is_scrap else (agg[mat]['碎肉量'] if is_labor else 0)

        bb2_rows.append({
            '物料号': mat,
            '分类': mapping.get(mat, '其他'),
            '物料描述(不含琵琶腿/全腿和无抗）': row['物料描述'],
            '入库数量': row['入库数量'] if is_header else (agg[mat]['入库数量'] if is_labor else 0),
            '原料号': raw,
            '原料描述': raw_desc,
            '实际数量': row['实际数量'] if not is_header else 0,
            '实际金额': row['实际金额'] if not is_header else 0,
            '配方数量': row['配方数量'] if not is_header else 0,
            '调整后实际量': adj_qty,
            '辅助': total['辅助'],
            '调整后实际额': adj_amt,
            '碎肉量': scrap_qty,
            '修形前原料占比': (adj_qty / total['辅助']) if total['辅助'] != 0 else 0,
            '修形前原料单价': (adj_amt / adj_qty) if adj_qty != 0 else 0,
            '碎肉占比': (-scrap_qty / total['辅助']) if (is_scrap and total['辅助'] != 0) else (total['碎肉占比'] if is_labor else 0),
            '修形利用率': total['修形利用率'] if is_labor else 0,
            '失水率': total['失水率'] if is_labor else 0,
            '配方': raw_desc if row['配方数量'] > 0 else '',
            '配方物料号': mat if row['配方数量'] > 0 else '',
            '配方数量显示': row['配方数量'] if row['配方数量'] > 0 else 0,
            '配方人工单价': (row['入库数量'] / row['配方数量']) if (raw == '人工费用' and row['配方数量'] > 0) else 0,
            '配方月份': month_code,
        })

    bb2 = pd.DataFrame(bb2_rows)
    if '物料号' not in bb2.columns:
        bb2 = pd.DataFrame(columns=['物料号'])
    if '分类' in bb2.columns:
        bb2 = bb2[
            bb2.apply(
                lambda row: _include_detail_material(row.get('物料号', ''), row.get('分类', '')),
                axis=1,
            )
        ].copy()
    else:
        bb2 = bb2[bb2['物料号'].astype(str).str.startswith('3900')].copy()

    # 排除所有原料描述都含“碎肉”的物料
    if excluded_all_scrap_desc_mats and not bb2.empty:
        bb2 = bb2[~bb2["物料号"].astype(str).isin(excluded_all_scrap_desc_mats)].copy()
    order_map = {'胸肉': 0, '腿肉': 1, '特殊': 2, '其他': 3}
    bb2['分类序'] = bb2['分类'].map(order_map).fillna(2)
    bb2 = bb2.sort_values(['分类序', '物料号'])
    bb2 = bb2.drop(columns=['分类序'])
    if '分类' in bb2.columns:
        cols = ['分类'] + [c for c in bb2.columns if c != '分类']
        bb2 = bb2[cols]
    bb2_legs = bb2[bb2['物料号'].isin(legs['物料号'])].copy()
    bb2_breast = bb2[bb2['物料号'].isin(breast['物料号'])].copy()
    bb2_other = bb2[bb2['物料号'].isin(other['物料号'])].copy()
    bb2_special = bb2[bb2['物料号'].isin(special['物料号'])].copy()
    custom_category_outputs = {
        category: {
            'tsc': part,
            'bb2': bb2[bb2['物料号'].isin(part['物料号'])].copy(),
            'raw_usage': custom_raw_usage[category],
            'spec_map': custom_spec_maps[category],
        }
        for category, part in custom_parts_for_tsc.items()
    }

    labor_records = []
    for mat, v in agg.items():
        mat_norm = _normalize_mat(v.get('物料号', ''))
        if not _include_detail_material(mat_norm, v.get('分类', '')):
            continue
        amt = v.get('人工费用实际额', 0.0)
        in_qty = v.get('入库数量', 0.0)
        if amt == 0 and in_qty == 0:
            continue
        labor_records.append(
            {
                '分类': v.get('分类', ''),
                '物料号': v.get('物料号', ''),
                '物料描述': v.get('物料描述', ''),
                '入库数量': in_qty,
                '原料号': '人工费用',
                '原料描述': '',
                '实际数量': None,
                '实际金额': amt,
                '人工单耗': (amt / in_qty) if in_qty else None,
            }
        )
    labor_df = pd.DataFrame(labor_records)
    if not labor_df.empty:
        labor_df = labor_df.sort_values(['分类', '物料号']).reset_index(drop=True)
        total_in = labor_df['入库数量'].sum()
        total_amt = labor_df['实际金额'].sum()
        total_row = pd.DataFrame(
            [
                {
                    '分类': '合计',
                    '物料号': '',
                    '物料描述': '',
                    '入库数量': total_in,
                    '原料号': '人工费用',
                    '原料描述': '',
                    '实际数量': None,
                    '实际金额': total_amt,
                    '人工单耗': (total_amt / total_in) if total_in else None,
                }
            ]
        )
        labor_df = pd.concat([total_row, labor_df], ignore_index=True)

    special_market_category_map = {
        _normalize_mat(mat): market_category_mapping.get(_normalize_mat(mat), '其他')
        for mat in special_for_tsc['物料号'].unique()
        if _normalize_mat(mat)
    }
    special_factor_map = {
        _normalize_mat(mat): _scrap_factor_for_category(
            '特殊',
            v.get('物料描述', ''),
            v.get('物料号', ''),
            v.get('存在负值实际数量', False),
            v.get('其他系数'),
            v.get('计价系数'),
        )
        for mat, v in agg.items()
        if v.get('分类') == '特殊' and _normalize_mat(mat)
    }

    return (
        legs_for_tsc,
        breast_for_tsc,
        other_for_tsc,
        special_for_tsc,
        bb2,
        bb2_legs,
        bb2_breast,
        bb2_other,
        bb2_special,
        raw_usage_legs,
        raw_usage_breast,
        raw_usage_other,
        raw_usage_special,
        spec_map_legs,
        spec_map_breast,
        spec_map_other,
        spec_map_special,
        finished_df,
        labor_df,
        semi_category,
        special_market_category_map,
        special_factor_map,
        custom_category_outputs,
        byproduct_factor_map,
        factor_conflicts,
    )


def to_excel_bytes(
    legs,
    breast,
    other,
    bb2_all,
    bb2_legs,
    bb2_breast,
    bb2_other,
    raw_usage_legs,
    raw_usage_breast,
    raw_usage_other,
    spec_map_legs,
    spec_map_breast,
    spec_map_other,
    prefix,
    finished_df,
    labor_df,
    month_label,
    semi_category,
    market_price_file=None,
    quarter_label=DEFAULT_QUARTER_LABEL,
    market_plant_code=None,
    special=None,
    bb2_special=None,
    raw_usage_special=None,
    spec_map_special=None,
    special_market_category_map=None,
    special_factor_map=None,
    custom_category_outputs=None,
    byproduct_factor_map_override=None,
):
    output = io.BytesIO()
    fmt_money = '{:,.2f}'
    fmt_pct = '{:.0%}'
    fmt_int = '{:,.0f}'
    byproduct_factor_map = dict(byproduct_factor_map_override or _current_byproduct_factor_map())
    special = special.copy() if isinstance(special, pd.DataFrame) else other.iloc[0:0].copy()
    bb2_special = bb2_special.copy() if isinstance(bb2_special, pd.DataFrame) else bb2_all.iloc[0:0].copy()
    raw_usage_special = (
        raw_usage_special.copy()
        if isinstance(raw_usage_special, pd.DataFrame)
        else raw_usage_other.iloc[0:0].copy()
    )
    spec_map_special = dict(spec_map_special or {})
    special_market_category_map = dict(special_market_category_map or {})
    special_factor_map = dict(special_factor_map or {})
    custom_category_outputs = dict(custom_category_outputs or {})

    def _is_num(x):
        return isinstance(x, (int, float)) and not isinstance(x, bool)

    def _fmt_or_dash(x, fmt):
        if x is None or x == '':
            return ''
        if _is_num(x):
            if pd.isna(x):
                return '-'
            return '-' if x == 0 else fmt.format(x)
        return '-' if str(x).lower() == 'nan%' else x

    def _fmt_keep_zero(x, fmt):
        if x is None or x == '':
            return ''
        if _is_num(x):
            if pd.isna(x):
                return '-'
            return fmt.format(x)
        return '-' if str(x).lower() == 'nan%' else x

    def _fmt_pct_or_dash(x):
        if x is None or x == '':
            return ''
        if _is_num(x):
            if pd.isna(x) or x == 0:
                return '-'
            pct = f'{abs(x):.0%}'
            return f'({pct})' if x < 0 else pct
        sx = str(x).strip()
        if sx.lower() == 'nan%' or sx == '0%':
            return '-'
        return sx

    def _fmt_pct1_or_dash(x):
        if x is None or x == '':
            return ''
        if _is_num(x):
            if pd.isna(x):
                return '-'
            return f'{x:.1%}'
        sx = str(x).strip()
        if sx.lower() == 'nan%' or sx == '0%':
            return '-'
        return sx

    def _numeric_text_to_number(x):
        # Keep non-numeric ids (e.g. CF..., 人工费用) unchanged; only convert pure digit text.
        if x is None:
            return x
        s = str(x).strip()
        if s in ('', '-'):
            return x
        if re.fullmatch(r'\d+', s):
            try:
                return int(s)
            except Exception:
                return x
        return x

    def apply_formats(df):
        df = df.copy()
        df = df.drop(columns=[c for c in HIDE_COLS if c in df.columns])
        df = df.drop(columns=['行序'], errors='ignore')
        format_cols = [
            '修形前原料综合耗用单价', '半成品原料成本', '半成品修形人工成本', '半成品总成本',
            '修形利用率', '损耗率',
        ]
        for col in format_cols:
            if col in df.columns:
                df[col] = df[col].astype(object)
        impact_mask = pd.Series(False, index=df.index)
        total_impact_mask = pd.Series(False, index=df.index)
        diff_mask = pd.Series(False, index=df.index)
        if '行类型' in df.columns:
            impact_mask = df['行类型'].astype(str).eq('对半成品成本的影响')
            diff_mask = df['行类型'].astype(str).eq('差异')
        if impact_mask.any() and '影响口径' in df.columns:
            total_impact_mask = impact_mask & df['影响口径'].astype(str).eq('总成本')
        show_actual_mask = impact_mask | diff_mask

        for col in ['修形前原料综合耗用单价', '半成品原料成本', '半成品修形人工成本', '半成品总成本']:
            if col in df.columns:
                # 常规行与单位成本影响：两位小数；总成本影响：整数
                df.loc[~show_actual_mask & ~total_impact_mask, col] = df.loc[~show_actual_mask & ~total_impact_mask, col].apply(lambda x: _fmt_or_dash(x, fmt_money))
                df.loc[(show_actual_mask | total_impact_mask) & ~total_impact_mask, col] = df.loc[(show_actual_mask | total_impact_mask) & ~total_impact_mask, col].apply(lambda x: _fmt_keep_zero(x, fmt_money))
                df.loc[total_impact_mask, col] = df.loc[total_impact_mask, col].apply(lambda x: _fmt_keep_zero(x, fmt_int))
        for col in ['修形利用率', '损耗率']:
            if col in df.columns:
                # 常规行：百分比；影响行改为数值。
                # 注意：损耗率-差异必须直接基于原始实数做 1 位小数百分比，不能先被 0 位百分比覆盖
                if col == '损耗率':
                    df.loc[~impact_mask & ~diff_mask, col] = df.loc[~impact_mask & ~diff_mask, col].apply(_fmt_pct_or_dash)
                    df.loc[diff_mask, col] = df.loc[diff_mask, col].apply(_fmt_pct1_or_dash)
                else:
                    df.loc[~impact_mask, col] = df.loc[~impact_mask, col].apply(_fmt_pct_or_dash)
                df.loc[impact_mask & ~total_impact_mask, col] = df.loc[impact_mask & ~total_impact_mask, col].apply(lambda x: _fmt_keep_zero(x, fmt_money))
                if col == '损耗率':
                    # 总成本-损耗率按两位小数展示（如 50.15）
                    df.loc[total_impact_mask, col] = df.loc[total_impact_mask, col].apply(lambda x: _fmt_keep_zero(x, fmt_money))
                else:
                    df.loc[total_impact_mask, col] = df.loc[total_impact_mask, col].apply(lambda x: _fmt_keep_zero(x, fmt_int))
        return df

    def apply_bb2_formats(df):
        df = df.copy()
        money_cols = ['入库金额', '配方人工单价']
        money_int_cols = ['实际金额', '调整后实际额']
        qty_cols = ['入库数量', '实际数量', '配方数量', '调整后实际量', '辅助', '碎肉量']
        qty_cols += ['配方数量显示']
        unit_cols = ['修形前原料单价', '总单价', '人工单耗']
        ratio_cols = ['修形前原料占比', '碎肉占比', '修形利用率', '失水率']
        decimal_ratio_cols = ['实际收得率', '配方收得率']

        # Keep numeric columns as true numbers (avoid Excel "number stored as text" warnings)
        for col in money_cols + money_int_cols + qty_cols + unit_cols + ratio_cols + decimal_ratio_cols:
            if col in df.columns:
                df[col] = pd.to_numeric(df[col], errors='coerce')
        # Avoid "number stored as text" warnings in Excel for id columns with pure digits
        for col in ['物料号', '原料号', '配方物料号']:
            if col in df.columns:
                df[col] = df[col].apply(_numeric_text_to_number)
        return df

    def _build_semi_summary(df):
        if df.empty or '物料号' not in df.columns:
            return pd.DataFrame(columns=['物料号', '物料描述', '入库数量', '系列'])
        desc_col = '物料描述(不含琵琶腿/全腿和无抗）'
        if desc_col not in df.columns:
            desc_col = '物料描述'
        grp = df.groupby('物料号', as_index=False).agg(
            物料描述=(desc_col, lambda x: next((v for v in x if str(v).strip() != ''), '')),
            入库数量=('入库数量', 'max'),
        )
        grp['系列'] = grp['物料号'].apply(
            lambda x: semi_category.get(_normalize_mat(x), '')
            if isinstance(semi_category, dict)
            else ''
        )
        return grp[['物料号', '物料描述', '入库数量', '系列']]

    def _fmt_int_or_dash(x):
        if x is None or x == '':
            return ''
        if isinstance(x, (int, float)) and not isinstance(x, bool):
            if pd.isna(x):
                return '-'
            return '-' if x == 0 else fmt_int.format(x)
        return x

    def _drop_scrap_tsc_mats_for_export(df_part):
        if df_part.empty or '物料描述' not in df_part.columns:
            return df_part.copy()
        return df_part[~df_part['物料描述'].apply(_is_scrap_semi_material)].copy()

    # Keep raw numeric values for TSC export (no pre-rounding/string formatting).
    # Use the same exclusion rule as raw_usage so scrap semi-finished materials
    # never remain in the TSC cost area when a category filters down to empty.
    legs_raw_for_tsc = _drop_scrap_tsc_mats_for_export(legs)
    breast_raw_for_tsc = _drop_scrap_tsc_mats_for_export(breast)
    other_raw_for_tsc = _drop_scrap_tsc_mats_for_export(other)
    special_raw_for_tsc = _drop_scrap_tsc_mats_for_export(special)
    # Display/export of non-TSC sections can keep formatted style.
    legs = apply_formats(legs)
    breast = apply_formats(breast)
    other = apply_formats(other)
    special = apply_formats(special)

    def build_tsc_sheet(tsc_df, raw_usage_df, spec_map, category_label):
        tsc_df = tsc_df.copy()
        raw_usage_df = raw_usage_df.copy()
        # raw_usage_df 已按 TSC 展示规则过滤（例如：碎肉半成品不展示）。
        # 这里同步过滤成本行，否则会出现成本区仍残留、左侧原料矩阵为空的半成品。
        if (
            '物料号' in tsc_df.columns
            and '物料号' in raw_usage_df.columns
            and not raw_usage_df.empty
        ):
            allowed_mats = set(raw_usage_df['物料号'].astype(str))
            tsc_df = tsc_df[tsc_df['物料号'].astype(str).isin(allowed_mats)].copy()
        base_cols = ['物料号', '物料描述', '行类型', '影响口径', '分类']
        raw_cols = [c for c in raw_usage_df.columns if c not in base_cols + ['综合单价']]
        raw_cols = [c for c in raw_cols if c != '综合单价']

        merged = tsc_df.merge(
            raw_usage_df,
            on=['物料号', '物料描述', '行类型'],
            how='left',
            suffixes=('', '_raw'),
        )
        # Ensure 半成品入库量 always exists in TSC and can be positioned before BOM.
        if '半成品入库量' not in merged.columns:
            in_qty_map = (
                tsc_df[['物料号', '半成品入库量']]
                .dropna(subset=['物料号'])
                .drop_duplicates(subset=['物料号'])
            ) if '半成品入库量' in tsc_df.columns else pd.DataFrame(columns=['物料号', '半成品入库量'])
            if not in_qty_map.empty:
                merged = merged.merge(in_qty_map, on='物料号', how='left')
            else:
                merged['半成品入库量'] = None
        merged['修行后原料'] = merged['物料号']
        merged['使用半成品规格'] = merged['物料描述']
        if '修行后原料' in merged.columns:
            merged['产品族'] = merged['修行后原料'].apply(_normalize_mat).map(semi_category).fillna('')
        else:
            merged['产品族'] = ''

        ordered_cols = (
            ['产品族', '修行后原料', '使用半成品规格', '行类型', '影响口径']
            + raw_cols
            + ['综合单价']
            + ['修形前原料综合耗用单价', '修形利用率', '损耗率', '半成品原料成本', '半成品修形人工成本', '半成品总成本']
            + ['半成品入库量', 'BOM', 'BOM占比', '折扣比例']
            + TSC_BYPRODUCT_EVIDENCE_COLS
        )
        # Keep only columns that exist
        ordered_cols = [c for c in ordered_cols if c in merged.columns]
        header1 = {c: c for c in ordered_cols}
        header2 = {c: '' for c in ordered_cols}
        for key in raw_cols:
            if '|' in key:
                kind, spec = key.split('|', 1)
                header1[key] = kind
                header2[key] = spec
            else:
                header1[key] = key
                header2[key] = key
        if '综合单价' in ordered_cols:
            header2['综合单价'] = '综合单价'
        if '折扣比例' in ordered_cols:
            header2['折扣比例'] = '折扣比例'
        blank = {c: '' for c in ordered_cols}
        header0 = {c: '' for c in ordered_cols}
        cost_cols = [
            '修形前原料综合耗用单价',
            '修形利用率',
            '损耗率',
            '半成品原料成本',
            '半成品修形人工成本',
            '半成品总成本',
        ]
        for c in cost_cols:
            if c in header0:
                header0[c] = '修形后成本'
        if raw_cols:
            header0[raw_cols[0]] = '修形前原料耗用'
        # Keep numeric values as-is; formatting should be applied at worksheet layer.
        merged_vals = merged[ordered_cols].copy()

        # 综合单价沿用右侧成本口径；矩阵本身按数量/金额/占比/规格单价展示。
        if '行类型' in merged_vals.columns and '综合单价' in merged_vals.columns and '修形前原料综合耗用单价' in merged_vals.columns:
            row_labels = merged_vals['行类型'].astype(str)
            force_mask = row_labels.eq(f'{month_label}实际单价') | row_labels.eq('差异')
            merged_vals.loc[force_mask, '综合单价'] = merged_vals.loc[force_mask, '修形前原料综合耗用单价']
            reference_mask = row_labels.str.contains('实际单价', regex=False) & ~force_mask
            missing_comp = merged_vals['综合单价'].isna()
            fill_mask = reference_mask & missing_comp
            merged_vals.loc[fill_mask, '综合单价'] = merged_vals.loc[fill_mask, '修形前原料综合耗用单价']

        # 右侧增加“折扣比例”：按修行后原料物料号取值，只在每组首行显示，后续样式阶段会随物料组合并。
        if '折扣比例' in ordered_cols:
            merged_vals['折扣比例'] = None
            if '修行后原料' in merged_vals.columns:
                first_mask = ~merged_vals['修行后原料'].astype(str).duplicated()
                merged_vals.loc[first_mask, '折扣比例'] = merged_vals.loc[first_mask, '修行后原料'].apply(_discount_ratio_for_material)

        return pd.concat(
            [pd.DataFrame([header0, header1, header2, blank]), merged_vals],
            ignore_index=True,
        )

    tsc_legs = build_tsc_sheet(legs_raw_for_tsc, raw_usage_legs, spec_map_legs, '腿肉')
    tsc_breast = build_tsc_sheet(breast_raw_for_tsc, raw_usage_breast, spec_map_breast, '胸肉')
    tsc_other = build_tsc_sheet(other_raw_for_tsc, raw_usage_other, spec_map_other, '其他')
    tsc_special = build_tsc_sheet(special_raw_for_tsc, raw_usage_special, spec_map_special, '特殊')
    custom_tsc_frames = {}
    custom_bb2_frames = {}
    for category, payload in custom_category_outputs.items():
        custom_tsc_frames[category] = build_tsc_sheet(
            payload.get('tsc', other_raw_for_tsc.iloc[0:0].copy()),
            payload.get('raw_usage', raw_usage_other.iloc[0:0].copy()),
            payload.get('spec_map', {}),
            category,
        )
        custom_bb2_frames[category] = payload.get('bb2', bb2_all.iloc[0:0].copy())
    all_tsc_items = [
        ('腿肉TSC', tsc_legs),
        ('胸肉TSC', tsc_breast),
        ('其他TSC', tsc_other),
        ('特殊TSC', tsc_special),
    ] + [(f'{category}TSC', frame) for category, frame in custom_tsc_frames.items()]
    all_tsc_with_detail = [
        ('腿肉TSC', tsc_legs, bb2_legs),
        ('胸肉TSC', tsc_breast, bb2_breast),
        ('其他TSC', tsc_other, bb2_other),
        ('特殊TSC', tsc_special, bb2_special),
    ] + [
        (f'{category}TSC', custom_tsc_frames[category], custom_bb2_frames[category])
        for category in custom_tsc_frames
    ]
    custom_detail_items = [
        (category, custom_bb2_frames[category], category)
        for category in custom_bb2_frames
    ]
    market_price_map = _load_market_price_map(market_price_file)
    market_legs = market_breast = market_special = None
    if market_price_file is not None:
        market_plant = market_plant_code or prefix
        market_legs = _build_market_comparison_sheet(tsc_legs, market_plant, '腿肉', month_label, market_price_map, quarter_label)
        market_breast = _build_market_comparison_sheet(tsc_breast, market_plant, '胸肉', month_label, market_price_map, quarter_label)
        market_special = _build_market_comparison_sheet(
            tsc_special,
            market_plant,
            '其他',
            month_label,
            market_price_map,
            quarter_label,
            market_category_by_material=special_market_category_map,
            calculation_category='特殊',
            factor_by_material=special_factor_map,
            market_scope='特殊',
        )
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        apply_bb2_formats(finished_df).to_excel(writer, index=False, sheet_name=f'成品-{month_label}')
        apply_bb2_formats(labor_df).to_excel(writer, index=False, sheet_name='人工')
        apply_bb2_formats(bb2_all).to_excel(writer, index=False, sheet_name='半成品')
        apply_bb2_formats(bb2_legs).to_excel(writer, index=False, sheet_name=f'{prefix}腿肉')
        tsc_legs.to_excel(writer, index=False, sheet_name='腿肉TSC', header=False)
        if market_legs is not None:
            market_legs.to_excel(writer, index=False, sheet_name='腿肉行情-较季度', header=False)
        apply_bb2_formats(bb2_breast).to_excel(writer, index=False, sheet_name=f'{prefix}胸肉')
        tsc_breast.to_excel(writer, index=False, sheet_name='胸肉TSC', header=False)
        if market_breast is not None:
            market_breast.to_excel(writer, index=False, sheet_name='胸肉行情-较季度', header=False)
        apply_bb2_formats(bb2_other).to_excel(writer, index=False, sheet_name=f'{prefix}其他')
        tsc_other.to_excel(writer, index=False, sheet_name='其他TSC', header=False)
        apply_bb2_formats(bb2_special).to_excel(writer, index=False, sheet_name='特殊')
        tsc_special.to_excel(writer, index=False, sheet_name='特殊TSC', header=False)
        for category, detail_df in custom_bb2_frames.items():
            apply_bb2_formats(detail_df).to_excel(writer, index=False, sheet_name=category)
            custom_tsc_frames[category].to_excel(
                writer,
                index=False,
                sheet_name=f'{category}TSC',
                header=False,
            )
        if market_special is not None:
            market_special.to_excel(writer, index=False, sheet_name='特殊行情-较季度', header=False)

        header_fill = PatternFill(fill_type='solid', fgColor='FFFF00')
        header_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
        header_font = Font(bold=True)

        def _style_tsc_headers(ws, tsc_df):
            # header rows are 1..3 (header0, header1, header2)
            for row in range(1, 4):
                for cell in ws[row]:
                    cell.fill = header_fill
                    cell.alignment = header_align
                    cell.font = header_font

            cost_cols = [
                '修形前原料综合耗用单价',
                '修形利用率',
                '损耗率',
                '半成品原料成本',
                '半成品修形人工成本',
                '半成品总成本',
            ]
            cols = list(tsc_df.columns)
            fixed_cols = {
                '产品族', '修行后原料', '使用半成品规格', '行类型', '影响口径', '综合单价',
                '修形前原料综合耗用单价', '修形利用率', '损耗率',
                '半成品原料成本', '半成品修形人工成本', '半成品总成本',
                '半成品入库量', 'BOM', 'BOM占比', '折扣比例',
                '基期行情价', '当前行情价',
            } | set(TSC_BYPRODUCT_EVIDENCE_COLS)
            raw_cols = [c for c in cols if c not in fixed_cols]
            raw_idxs = [cols.index(c) + 1 for c in raw_cols]
            if raw_idxs:
                ws.merge_cells(
                    start_row=1,
                    start_column=min(raw_idxs),
                    end_row=1,
                    end_column=max(raw_idxs),
                )
            for kind in ('鲜品', '冻品'):
                kind_cols = [c for c in raw_cols if c.startswith(f'{kind}|') or c == f'{kind}合计']
                kind_idxs = [cols.index(c) + 1 for c in kind_cols]
                if kind_idxs:
                    ws.merge_cells(
                        start_row=2,
                        start_column=min(kind_idxs),
                        end_row=2,
                        end_column=max(kind_idxs),
                    )
            cost_idxs = [cols.index(c) + 1 for c in cost_cols if c in cols]
            if cost_idxs:
                ws.merge_cells(
                    start_row=1,
                    start_column=min(cost_idxs),
                    end_row=1,
                    end_column=max(cost_idxs),
                )
            green_fill = PatternFill(fill_type='solid', fgColor='92D050')
            total_cols = [c for c in raw_cols if c.endswith('合计') or c == '累计']
            for name in total_cols:
                col = cols.index(name) + 1
                for row in range(3, ws.max_row + 1):
                    ws.cell(row=row, column=col).fill = green_fill
            # set specific column widths for readability
            col_widths = {
                '使用半成品规格': 28,
                '行类型': 13,
            }
            for name, width in col_widths.items():
                if name in cols:
                    col_idx = cols.index(name) + 1
                    ws.column_dimensions[get_column_letter(col_idx)].width = width

        def _display_width(v):
            s = str(v)
            w = 0
            for ch in s:
                w += 2 if unicodedata.east_asian_width(ch) in ('F', 'W') else 1
            return w

        def _autofit(ws, min_width=8, max_width=42, padding=2):
            for col_cells in ws.columns:
                max_len = 0
                col_letter = None
                for cell in col_cells:
                    if cell is not None and hasattr(cell, 'column'):
                        col_letter = getattr(cell, 'column_letter', None) or get_column_letter(cell.column)
                        break
                if not col_letter:
                    continue
                for cell in col_cells:
                    val = cell.value
                    if val is None:
                        continue
                    val_len = _display_width(val)
                    if val_len > max_len:
                        max_len = val_len
                width = min(max_len + padding, max_width)
                width = max(width, min_width)
                ws.column_dimensions[col_letter].width = width

        def _style_bb2_headers(ws):
            # color groups like the reference image
            green_fill = PatternFill(fill_type='solid', fgColor='92D050')
            red_fill = PatternFill(fill_type='solid', fgColor='FFC7CE')
            red_font = Font(color='9C0006', bold=True)
            header_font = Font(bold=True)
            header_align = Alignment(horizontal='center', vertical='center', wrap_text=True)

            yellow_cols = ['实际数量', '实际金额', '配方数量']
            green_cols = ['调整后实际量', '辅助', '调整后实际额', '碎肉量']
            red_cols = ['修形前原料占比', '修形前原料单价', '碎肉占比', '修形利用率', '失水率']

            headers = [cell.value for cell in ws[1]]
            for idx, name in enumerate(headers, start=1):
                cell = ws.cell(row=1, column=idx)
                cell.alignment = header_align
                if name in yellow_cols:
                    cell.fill = PatternFill(fill_type='solid', fgColor='FFFF00')
                    cell.font = header_font
                elif name in green_cols:
                    cell.fill = green_fill
                    cell.font = header_font
                elif name in red_cols:
                    cell.fill = PatternFill(fill_type=None)
                    cell.font = red_font
                else:
                    cell.font = header_font

        def _align_bb2_sheet(ws):
            headers = [cell.value for cell in ws[1]]
            left_cols = {'物料号', '分类', '物料描述(不含琵琶腿/全腿和无抗）', '原料号', '原料描述', '配方'}
            right_cols = {'入库数量', '入库金额', '实际数量', '实际金额', '配方数量', '调整后实际量', '辅助', '调整后实际额', '碎肉量', '配方数量显示'}
            center_cols = {'修形前原料占比', '修形前原料单价', '碎肉占比', '修形利用率', '失水率', '配方人工单价', '配方月份'}
            for idx, name in enumerate(headers, start=1):
                if name in left_cols:
                    align = Alignment(horizontal='left', vertical='center', wrap_text=True)
                elif name in right_cols:
                    align = Alignment(horizontal='right', vertical='center')
                elif name in center_cols:
                    align = Alignment(horizontal='center', vertical='center')
                else:
                    align = Alignment(horizontal='center', vertical='center')
                for r in range(2, ws.max_row + 1):
                    ws.cell(row=r, column=idx).alignment = align
                    if ws.cell(row=r, column=idx).value == '-':
                        ws.cell(row=r, column=idx).alignment = Alignment(horizontal='center', vertical='center')

        def _style_finished_header(ws):
            header_font = Font(bold=True)
            header_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
            for cell in ws[1]:
                cell.font = header_font
                cell.alignment = header_align

        def _style_header_row(ws, header_row=1):
            header_font = Font(bold=True)
            header_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
            for cell in ws[header_row]:
                cell.font = header_font
                cell.alignment = header_align

        def _align_finished_sheet(ws, header_row=1, start_data_row=2):
            headers = [cell.value for cell in ws[header_row]]
            left_cols = {'物料号', '物料描述', '原料号', '原料描述'}
            right_cols = {'入库数量', '实际数量', '实际金额', '配方数量', '实际收得率', '配方收得率'}
            center_cols = {'系列', '部位', '月份'}
            for idx, name in enumerate(headers, start=1):
                if name in left_cols:
                    align = Alignment(horizontal='left', vertical='center', wrap_text=True)
                elif name in right_cols:
                    align = Alignment(horizontal='right', vertical='center')
                elif name in center_cols:
                    align = Alignment(horizontal='center', vertical='center')
                else:
                    align = Alignment(horizontal='center', vertical='center')
                for r in range(start_data_row, ws.max_row + 1):
                    ws.cell(row=r, column=idx).alignment = align
                    if ws.cell(row=r, column=idx).value == '-':
                        ws.cell(row=r, column=idx).alignment = Alignment(horizontal='center', vertical='center')

        def _style_finished_empty_part_raw(ws):
            headers = [cell.value for cell in ws[1]]
            if not headers:
                return
            col_idx = {name: i + 1 for i, name in enumerate(headers)}
            part_col = col_idx.get('部位')
            raw_no_col = col_idx.get('原料号')
            raw_desc_col = col_idx.get('原料描述')
            if not part_col or not raw_no_col or not raw_desc_col:
                return
            blue_fill = PatternFill(fill_type='solid', fgColor='00B0F0')
            for r in range(2, ws.max_row + 1):
                part_val = ws.cell(row=r, column=part_col).value
                if part_val is None or str(part_val).strip() in {'', '-'}:
                    ws.cell(row=r, column=raw_no_col).fill = blue_fill
                    ws.cell(row=r, column=raw_desc_col).fill = blue_fill

        def _align_tsc_sheet(ws, tsc_df):
            cols = list(tsc_df.columns)
            left_cols = {'产品族', '修行后原料', '使用半成品规格', '物料号', '物料描述', '影响口径', 'BOM',
                         '副产品计价明细', '副产品分类来源'}
            center_cols = {
                '行类型', '综合单价',
                '修形前原料综合耗用单价', '修形利用率', '损耗率',
                '半成品原料成本', '半成品修形人工成本', '半成品总成本',
                '半成品入库量', 'BOM占比', '折扣比例',
            }
            for idx, name in enumerate(cols, start=1):
                if name in left_cols:
                    align = Alignment(horizontal='left', vertical='center', wrap_text=True)
                elif name in center_cols:
                    align = Alignment(horizontal='center', vertical='center')
                else:
                    align = Alignment(horizontal='right', vertical='center')
                for r in range(4, ws.max_row + 1):
                    ws.cell(row=r, column=idx).alignment = align
                    if ws.cell(row=r, column=idx).value == '-':
                        ws.cell(row=r, column=idx).alignment = Alignment(horizontal='center', vertical='center')

        def _apply_tsc_number_formats(ws, tsc_df):
            cols = list(tsc_df.columns)
            if not cols:
                return
            col_idx = {name: i + 1 for i, name in enumerate(cols)}

            fixed_cols = {
                '产品族', '修行后原料', '使用半成品规格', '行类型', '影响口径', '综合单价',
                '修形前原料综合耗用单价', '修形利用率', '损耗率',
                '半成品原料成本', '半成品修形人工成本', '半成品总成本',
                '半成品入库量', 'BOM', 'BOM占比', '折扣比例',
                '基期行情价', '当前行情价',
            } | set(TSC_BYPRODUCT_EVIDENCE_COLS)
            raw_cols = [c for c in cols if c not in fixed_cols]

            fmt_unit = '0.00;[Red](0.00);0.00'
            fmt_unit_keep_zero = '0.00;[Red](0.00);0.00'
            fmt_qty = '#,##0;[Red](#,##0);0'
            fmt_pct0 = '0%;[Red](0%);0%'
            fmt_pct0_keep_zero = '0%;[Red](0%);0%'
            fmt_pct1 = '0.0%;[Red](0.0%);0.0%'

            row_type_col = col_idx.get('行类型')
            impact_col = col_idx.get('影响口径')
            start_row = 5  # 1~4 are header/blank rows

            for r in range(start_row, ws.max_row + 1):
                row_type = str(ws.cell(r, row_type_col).value).strip() if row_type_col else ''
                impact_type = str(ws.cell(r, impact_col).value).strip() if impact_col else ''

                is_price_row = ('实际单价' in row_type)
                is_reference_price_row = is_price_row and not row_type.startswith(str(month_label))
                is_ratio_row = ('规格占比' in row_type)
                is_diff_row = (row_type == '差异')
                is_impact_row = (row_type == '对半成品成本的影响')

                # Matrix rows: current quantity (t), reference amount (k CNY),
                # ratios, then current specification unit price.
                for name in raw_cols:
                    c = col_idx.get(name)
                    if not c:
                        continue
                    cell = ws.cell(r, c)
                    if not isinstance(cell.value, (int, float)) or isinstance(cell.value, bool):
                        continue
                    if is_price_row:
                        cell.number_format = fmt_qty
                    elif is_ratio_row:
                        cell.number_format = fmt_pct0
                    elif is_diff_row:
                        cell.number_format = fmt_unit

                c_comp = col_idx.get('综合单价')
                if c_comp:
                    cell = ws.cell(r, c_comp)
                    if isinstance(cell.value, (int, float)) and not isinstance(cell.value, bool):
                        cell.number_format = fmt_unit_keep_zero if is_reference_price_row else fmt_unit

                # Cost block
                for name in ['修形前原料综合耗用单价', '半成品原料成本', '半成品修形人工成本', '半成品总成本']:
                    c = col_idx.get(name)
                    if not c:
                        continue
                    cell = ws.cell(r, c)
                    if isinstance(cell.value, (int, float)) and not isinstance(cell.value, bool):
                        cell.number_format = fmt_unit_keep_zero if is_reference_price_row else fmt_unit

                # Utilization / loss keep raw calc value and show as percent.
                c_util = col_idx.get('修形利用率')
                if c_util:
                    cell = ws.cell(r, c_util)
                    if isinstance(cell.value, (int, float)) and not isinstance(cell.value, bool):
                        if is_impact_row:
                            # 影响行改为数值展示，单位成本/总成本都保留两位小数。
                            cell.number_format = fmt_unit
                        else:
                            cell.number_format = fmt_pct0_keep_zero if is_reference_price_row else fmt_pct0

                c_loss = col_idx.get('损耗率')
                if c_loss:
                    cell = ws.cell(r, c_loss)
                    if isinstance(cell.value, (int, float)) and not isinstance(cell.value, bool):
                        # 影响行（单位/总成本）按两位小数数值显示；其它保持百分比。
                        if is_impact_row:
                            cell.number_format = fmt_unit
                        else:
                            if is_reference_price_row:
                                cell.number_format = fmt_pct0_keep_zero
                            else:
                                cell.number_format = fmt_pct1 if is_diff_row else fmt_pct0

                c_in = col_idx.get('半成品入库量')
                if c_in:
                    cell = ws.cell(r, c_in)
                    if isinstance(cell.value, (int, float)) and not isinstance(cell.value, bool):
                        cell.number_format = fmt_qty

                for pct_name in ['BOM占比', '折扣比例'] + TSC_BYPRODUCT_EVIDENCE_COLS[:4]:
                    c_pct = col_idx.get(pct_name)
                    if c_pct:
                        cell = ws.cell(r, c_pct)
                        if isinstance(cell.value, (int, float)) and not isinstance(cell.value, bool):
                            cell.number_format = fmt_pct1 if pct_name != '折扣比例' else fmt_pct0

                for price_name in ['基期行情价', '当前行情价']:
                    c_price = col_idx.get(price_name)
                    if c_price:
                        cell = ws.cell(r, c_price)
                        if isinstance(cell.value, (int, float)) and not isinstance(cell.value, bool):
                            cell.number_format = fmt_unit

        def _show_tsc_matrix_columns(ws, tsc_df):
            cols = list(tsc_df.columns)
            if not cols:
                return
            fixed_cols = {
                '产品族', '修行后原料', '使用半成品规格', '行类型', '影响口径', '综合单价',
                '修形前原料综合耗用单价', '修形利用率', '损耗率',
                '半成品原料成本', '半成品修形人工成本', '半成品总成本',
                '半成品入库量', 'BOM', 'BOM占比', '折扣比例',
                '基期行情价', '当前行情价',
            } | set(TSC_BYPRODUCT_EVIDENCE_COLS)
            for idx, name in enumerate(cols, start=1):
                if name not in fixed_cols:
                    ws.column_dimensions[get_column_letter(idx)].hidden = False

        def _style_other_rows(ws):
            # apply blue fill for rows where 分类 == '其他' (only selected columns)
            blue_fill = PatternFill(fill_type='solid', fgColor='00B0F0')
            headers = [cell.value for cell in ws[1]]
            if '分类' not in headers:
                return
            cat_col = headers.index('分类') + 1
            target_cols = []
            for name in ['物料号', '分类', '物料描述(不含琵琶腿/全腿和无抗）']:
                if name in headers:
                    target_cols.append(headers.index(name) + 1)
            if not target_cols:
                return
            for r in range(2, ws.max_row + 1):
                val = ws.cell(row=r, column=cat_col).value
                if str(val).strip() == '其他':
                    for c in target_cols:
                        ws.cell(row=r, column=c).fill = blue_fill

        def _style_labor_rows(ws):
            # highlight rows where 原料号 == 人工费用
            yellow_fill = PatternFill(fill_type='solid', fgColor='FFFF00')
            headers = [cell.value for cell in ws[1]]
            if '原料号' not in headers:
                return
            raw_col = headers.index('原料号') + 1
            max_col = ws.max_column
            for r in range(2, ws.max_row + 1):
                val = ws.cell(row=r, column=raw_col).value
                if str(val).strip() == '人工费用':
                    for c in range(1, max_col + 1):
                        ws.cell(row=r, column=c).fill = yellow_fill

        def _style_labor_other_rows(ws):
            # apply blue fill for rows where 分类 == '其他' in 人工 sheet
            blue_fill = PatternFill(fill_type='solid', fgColor='00B0F0')
            header_row = 1
            headers = [cell.value for cell in ws[header_row]]
            if '分类' not in headers and ws.max_row >= 2:
                header_row = 2
                headers = [cell.value for cell in ws[header_row]]
            if '分类' not in headers:
                return
            cat_col = headers.index('分类') + 1
            target_cols = []
            for name in ['分类', '物料号', '物料描述']:
                if name in headers:
                    target_cols.append(headers.index(name) + 1)
            if not target_cols:
                return
            for r in range(header_row + 1, ws.max_row + 1):
                val = ws.cell(row=r, column=cat_col).value
                if str(val).strip() == '其他':
                    for c in target_cols:
                        ws.cell(row=r, column=c).fill = blue_fill

        def _apply_number_formats(ws, header_row=1, start_data_row=2):
            headers = [ws.cell(header_row, c).value for c in range(1, ws.max_column + 1)]
            qty_cols = {'入库数量', '实际数量', '配方数量', '调整后实际量', '辅助', '碎肉量', '配方数量显示', '调整后耗用量', '耗用量', '半成品入库量'}
            amt_cols = {'入库金额', '实际金额', '调整后实际额', '调整后金额', '耗用金额'}
            unit_cols = {'单价', '修形前原料单价', '修形前原料综合耗用单价', '半成品原料成本', '半成品修形人工成本', '半成品总成本', '综合单价', '配方人工单价', '人工单耗'}
            pct_cols = {'修形前原料占比', '碎肉占比', '修形利用率', '失水率', '损耗率', 'BOM占比', '折扣比例'}
            dec_cols = {'实际收得率', '配方收得率'}
            month_cols = {'配方月份', '月份'}

            fmt_num = '#,##0.##;[Red](#,##0.##);-'
            fmt_unit = '0.00;[Red](0.00);-'
            fmt_pct = '0%;[Red]-0%;-'
            fmt_dec = '0.00;[Red](0.00);-'

            for idx, name in enumerate(headers, start=1):
                if name in qty_cols or name in amt_cols:
                    fmt = fmt_num
                elif name in unit_cols:
                    fmt = fmt_unit
                elif name in pct_cols:
                    fmt = fmt_pct
                elif name in dec_cols:
                    fmt = fmt_dec
                elif name in month_cols:
                    fmt = '0'
                else:
                    continue
                for r in range(start_data_row, ws.max_row + 1):
                    cell = ws.cell(row=r, column=idx)
                    if isinstance(cell.value, (int, float)) and not isinstance(cell.value, bool):
                        cell.number_format = fmt

        def _append_labor_summary(ws, labor_src_df):
            if labor_src_df is None or labor_src_df.empty:
                return
            if '分类' not in labor_src_df.columns:
                return

            categories = ['胸肉', '腿肉', '特殊', '其他'] + sorted(custom_bb2_frames)
            src = labor_src_df[labor_src_df['分类'].isin(categories)].copy()
            if src.empty:
                return

            for c in ['入库数量', '实际金额']:
                if c in src.columns:
                    src[c] = pd.to_numeric(src[c], errors='coerce').fillna(0)
                else:
                    src[c] = 0

            quantities = [round(float(src.loc[src['分类'] == cat, '入库数量'].sum()), 2) for cat in categories]
            amounts = [round(float(src.loc[src['分类'] == cat, '实际金额'].sum()), 2) for cat in categories]
            ratios = [(amt / qty) if qty else None for qty, amt in zip(quantities, amounts)]

            start_col = ws.max_column + 2
            start_row = 1
            headers = categories
            data_rows = [
                quantities,
                amounts,
                ratios,
            ]

            thin = Side(border_style='thin', color='000000')
            cell_border = Border(left=thin, right=thin, top=thin, bottom=thin)

            for i, h in enumerate(headers):
                cell = ws.cell(row=start_row, column=start_col + i, value=h)
                cell.font = Font(bold=True)
                cell.alignment = Alignment(horizontal='center', vertical='center')
                cell.border = cell_border

            for r_idx, row_vals in enumerate(data_rows, start=1):
                for c_idx, v in enumerate(row_vals):
                    cell = ws.cell(row=start_row + r_idx, column=start_col + c_idx, value=v)
                    cell.alignment = Alignment(horizontal='center', vertical='center')
                    cell.border = cell_border
                    if r_idx in (1, 2):
                        cell.number_format = '#,##0'
                    else:
                        cell.number_format = '0.00'

            for offset in range(len(categories)):
                ws.column_dimensions[get_column_letter(start_col + offset)].width = 12

        def _fill_desc_blanks(ws):
            # fill blank descriptions by carrying forward within same material
            headers = [cell.value for cell in ws[1]]
            if '物料号' not in headers or '物料描述(不含琵琶腿/全腿和无抗）' not in headers:
                return
            mat_col = headers.index('物料号') + 1
            desc_col = headers.index('物料描述(不含琵琶腿/全腿和无抗）') + 1
            last_desc = {}
            for r in range(2, ws.max_row + 1):
                mat = ws.cell(row=r, column=mat_col).value
                desc_cell = ws.cell(row=r, column=desc_col)
                if mat is None or str(mat).strip() == '':
                    continue
                key = str(mat).strip()
                if desc_cell.value is None or str(desc_cell.value).strip() == '':
                    if key in last_desc:
                        desc_cell.value = last_desc[key]
                else:
                    last_desc[key] = desc_cell.value

        for sheet_name in [
            '半成品', f'{prefix}腿肉', f'{prefix}胸肉', f'{prefix}其他', '特殊',
            *custom_bb2_frames.keys(),
        ]:
            if sheet_name in writer.book.sheetnames:
                _style_bb2_headers(writer.book[sheet_name])
                _align_bb2_sheet(writer.book[sheet_name])
                _style_labor_rows(writer.book[sheet_name])
                _fill_desc_blanks(writer.book[sheet_name])
                _apply_number_formats(writer.book[sheet_name], header_row=1, start_data_row=2)
                if sheet_name in {'半成品', f'{prefix}其他', *custom_bb2_frames.keys()}:
                    _style_other_rows(writer.book[sheet_name])

        finished_sheet = f'成品-{month_label}'
        if finished_sheet in writer.book.sheetnames:
            _style_finished_header(writer.book[finished_sheet])
            _align_finished_sheet(writer.book[finished_sheet])
            _style_finished_empty_part_raw(writer.book[finished_sheet])
            _apply_number_formats(writer.book[finished_sheet], header_row=1, start_data_row=2)
            # 成品表：实际收得率/配方收得率表头留空
            ws_fin = writer.book[finished_sheet]
            for c in range(1, ws_fin.max_column + 1):
                v = ws_fin.cell(row=1, column=c).value
                if str(v).strip() in {'实际收得率', '配方收得率'}:
                    ws_fin.cell(row=1, column=c, value='')
        if '人工' in writer.book.sheetnames:
            ws_labor = writer.book['人工']
            # 调整为：第1行合计，第2行表头，第3行起明细
            ws_labor.insert_rows(1)
            for c in range(1, ws_labor.max_column + 1):
                ws_labor.cell(row=1, column=c, value=ws_labor.cell(row=3, column=c).value)
            for c in range(1, ws_labor.max_column + 1):
                ws_labor.cell(row=3, column=c, value=None)
            # 去掉重复“合计”行（保留第1行合计）
            for r in range(3, ws_labor.max_row + 1):
                if str(ws_labor.cell(row=r, column=1).value).strip() == '合计':
                    ws_labor.delete_rows(r, 1)
                    break
            _style_header_row(ws_labor, header_row=2)
            _align_finished_sheet(ws_labor, header_row=2, start_data_row=1)
            _style_labor_other_rows(ws_labor)
            _append_labor_summary(ws_labor, labor_df)
            _apply_number_formats(ws_labor, header_row=2, start_data_row=1)

        for sheet_name, tsc_df in all_tsc_items:
            _style_tsc_headers(writer.book[sheet_name], tsc_df)
            _align_tsc_sheet(writer.book[sheet_name], tsc_df)
            _apply_tsc_number_formats(writer.book[sheet_name], tsc_df)
            _show_tsc_matrix_columns(writer.book[sheet_name], tsc_df)

        for sheet_name, market_df in [
            ('腿肉行情-较季度', market_legs),
            ('胸肉行情-较季度', market_breast),
            ('特殊行情-较季度', market_special),
        ]:
            if market_df is None or sheet_name not in writer.book.sheetnames:
                continue
            _style_tsc_headers(writer.book[sheet_name], market_df)
            _align_tsc_sheet(writer.book[sheet_name], market_df)
            _apply_tsc_number_formats(writer.book[sheet_name], market_df)
            _show_tsc_matrix_columns(writer.book[sheet_name], market_df)

        def _fill_tsc_instock_qty(ws, tsc_df, bb2_df):
            cols = list(tsc_df.columns)
            if '半成品入库量' not in cols or '修行后原料' not in cols:
                return
            qty_col = cols.index('半成品入库量') + 1
            mat_col = cols.index('修行后原料') + 1

            # 1) from tsc_df itself
            qty_map = {}
            try:
                t = tsc_df[['修行后原料', '半成品入库量']].copy()
                t['修行后原料'] = t['修行后原料'].apply(_normalize_mat)
                t['半成品入库量'] = pd.to_numeric(t['半成品入库量'], errors='coerce')
                t = t.dropna(subset=['修行后原料', '半成品入库量'])
                for _, r in t.iterrows():
                    if r['修行后原料'] and r['修行后原料'] not in qty_map:
                        qty_map[r['修行后原料']] = float(r['半成品入库量'])
            except Exception:
                pass

            # 2) fallback from BB2 sheet: 入库数量 / 1000
            if (not qty_map) and bb2_df is not None and not bb2_df.empty:
                try:
                    b = bb2_df[['物料号', '入库数量']].copy()
                    b['物料号'] = b['物料号'].apply(_normalize_mat)
                    b['入库数量'] = pd.to_numeric(b['入库数量'], errors='coerce').fillna(0.0)
                    b = b.groupby('物料号', as_index=False)['入库数量'].max()
                    for _, r in b.iterrows():
                        if r['物料号']:
                            qty_map[r['物料号']] = float(r['入库数量']) / 1000.0
                except Exception:
                    pass

            if not qty_map:
                return

            qty_fmt = '#,##0;[Red](#,##0);-'
            for r in range(5, ws.max_row + 1):
                mat = _normalize_mat(ws.cell(r, mat_col).value)
                if not mat:
                    continue
                cell = ws.cell(r, qty_col)
                if cell.value in (None, '', '-'):
                    v = qty_map.get(mat)
                    if v is not None:
                        cell.value = v
                if isinstance(cell.value, (int, float)) and not isinstance(cell.value, bool):
                    cell.number_format = qty_fmt
                    cell.alignment = Alignment(horizontal='center', vertical='center')

        for sheet_name, tsc_df, bb2_df in all_tsc_with_detail:
            _fill_tsc_instock_qty(writer.book[sheet_name], tsc_df, bb2_df)

        def _merge_same_spec(ws, tsc_df):
            # merge consecutive rows with same 使用半成品规格 (within same 修行后原料)
            cols = list(tsc_df.columns)
            if '使用半成品规格' not in cols or '修行后原料' not in cols:
                return
            spec_col = cols.index('使用半成品规格') + 1
            mat_col = cols.index('修行后原料') + 1
            merge_cols = [spec_col]
            if '半成品入库量' in cols:
                merge_cols.append(cols.index('半成品入库量') + 1)
            if 'BOM' in cols:
                merge_cols.append(cols.index('BOM') + 1)
            if 'BOM占比' in cols:
                merge_cols.append(cols.index('BOM占比') + 1)
            if '折扣比例' in cols:
                merge_cols.append(cols.index('折扣比例') + 1)
            start_row = 5  # data starts after 4 header rows
            current_val = None
            current_mat = None
            merge_start = None

            def _merge_group(r1, r2):
                if r2 - r1 <= 0:
                    return
                for c in merge_cols:
                    # keep first non-empty value at top cell before merge
                    top_val = ws.cell(row=r1, column=c).value
                    if top_val in (None, ''):
                        for rr in range(r1, r2 + 1):
                            vv = ws.cell(row=rr, column=c).value
                            if vv not in (None, ''):
                                top_val = vv
                                break
                    ws.merge_cells(start_row=r1, start_column=c, end_row=r2, end_column=c)
                    ws.cell(row=r1, column=c, value=top_val)

            for r in range(start_row, ws.max_row + 2):
                val = ws.cell(row=r, column=spec_col).value if r <= ws.max_row else None
                mat = ws.cell(row=r, column=mat_col).value if r <= ws.max_row else None
                key_val = (str(val).strip() if val is not None else '')
                key_mat = (str(mat).strip() if mat is not None else '')
                if merge_start is None:
                    current_val, current_mat = key_val, key_mat
                    merge_start = r
                    continue
                if key_val == current_val and key_mat == current_mat and key_val != '':
                    continue
                # close previous group
                if merge_start is not None and r - merge_start > 1 and current_val != '':
                    _merge_group(merge_start, r - 1)
                current_val, current_mat = key_val, key_mat
                merge_start = r
        def _merge_product_group(ws, tsc_df):
            cols = list(tsc_df.columns)
            if '产品族' not in cols or '修行后原料' not in cols:
                return
            prod_col = cols.index('产品族') + 1
            mat_col = cols.index('修行后原料') + 1
            start_row = 5
            current_mat = None
            merge_start = None
            for r in range(start_row, ws.max_row + 2):
                mat = ws.cell(row=r, column=mat_col).value if r <= ws.max_row else None
                key_mat = (str(mat).strip() if mat is not None else '')
                if merge_start is None:
                    current_mat = key_mat
                    merge_start = r
                    continue
                if key_mat == current_mat and key_mat != '':
                    continue
                if merge_start is not None and r - merge_start > 1 and current_mat != '':
                    ws.merge_cells(start_row=merge_start, start_column=prod_col, end_row=r - 1, end_column=prod_col)
                current_mat = key_mat
                merge_start = r

        for sheet_name, tsc_df in all_tsc_items:
            _merge_same_spec(writer.book[sheet_name], tsc_df)
            _merge_product_group(writer.book[sheet_name], tsc_df)

        for sheet_name, market_df in [
            ('腿肉行情-较季度', market_legs),
            ('胸肉行情-较季度', market_breast),
            ('特殊行情-较季度', market_special),
        ]:
            if market_df is None or sheet_name not in writer.book.sheetnames:
                continue
            _merge_same_spec(writer.book[sheet_name], market_df)
            _merge_product_group(writer.book[sheet_name], market_df)

        def _append_semi_block(ws, df_summary):
            if df_summary.empty:
                return
            start_row = ws.max_row + 2
            green_fill = PatternFill(fill_type='solid', fgColor='92D050')
            yellow_fill = PatternFill(fill_type='solid', fgColor='FFFF00')
            header_align = Alignment(horizontal='center', vertical='center')
            left_align = Alignment(horizontal='left', vertical='center')
            right_align = Alignment(horizontal='right', vertical='center')

            # title row
            ws.cell(row=start_row, column=1, value='半成品').fill = green_fill
            ws.cell(row=start_row, column=1).alignment = header_align
            ws.cell(row=start_row, column=4, value='有#N/A号的是没有生产成品')

            left = df_summary.sort_values('物料号').reset_index(drop=True)
            right = df_summary.sort_values('入库数量', ascending=False).reset_index(drop=True)
            n = max(len(left), len(right))

            def _write_semi_id(row_idx, col_idx, value):
                cell = ws.cell(row_idx, col_idx, value)
                cell.alignment = left_align
                if isinstance(value, (int, float)) and not isinstance(value, bool):
                    cell.number_format = '0'

            for i in range(n):
                r = start_row + 1 + i
                if i < len(left):
                    _write_semi_id(r, 1, left.at[i, '物料号'])
                    ws.cell(r, 2, left.at[i, '物料描述']).alignment = left_align
                    ws.cell(r, 3, _fmt_int_or_dash(left.at[i, '入库数量'])).alignment = right_align
                    ws.cell(r, 4, left.at[i, '系列']).alignment = left_align
                if i < len(right):
                    _write_semi_id(r, 5, right.at[i, '物料号'])
                    ws.cell(r, 6, right.at[i, '物料描述']).alignment = left_align
                    ws.cell(r, 7, _fmt_int_or_dash(right.at[i, '入库数量'])).alignment = right_align
                    ws.cell(r, 8, right.at[i, '系列']).alignment = left_align
                    ws.cell(r, 9, i + 1).alignment = header_align

            total_row = start_row + 1 + n
            ws.cell(row=total_row, column=1, value='半成品合计').fill = yellow_fill
            ws.cell(row=total_row, column=3, value=_fmt_int_or_dash(df_summary['入库数量'].sum())).fill = yellow_fill
            ws.cell(row=total_row, column=7, value=_fmt_int_or_dash(df_summary['入库数量'].sum())).fill = yellow_fill

        def _append_labor_cost_block(ws, bb2_src_df, category_label):
            if bb2_src_df is None or bb2_src_df.empty:
                return

            src = bb2_src_df.copy()
            for c in ['入库数量', '实际数量', '实际金额']:
                if c in src.columns:
                    src[c] = pd.to_numeric(src[c], errors='coerce').fillna(0.0)
                else:
                    src[c] = 0.0

            raw_no = src['原料号'].fillna('').astype(str).str.strip() if '原料号' in src.columns else pd.Series('', index=src.index)
            raw_desc = src['原料描述'].fillna('').astype(str).str.strip() if '原料描述' in src.columns else pd.Series('', index=src.index)

            is_header = raw_no.eq('')
            is_labor = raw_no.eq('人工费用') | raw_desc.str.contains('人工', na=False)
            detail = src[~is_header & ~is_labor].copy()
            if detail.empty:
                return

            # 对齐参考口径（与系统成本表人工费用块一致）：
            # 分割前原料: SUMIFS(调整后实际量/额, 原料号=人工费用)
            # 分割后原料: SUMIFS(入库数量, 原料号=人工费用)
            # 碎肉量: -SUMIFS(碎肉量, 原料号=人工费用)
            if '调整后实际量' in src.columns:
                src['调整后实际量'] = pd.to_numeric(src['调整后实际量'], errors='coerce').fillna(0.0)
            if '调整后实际额' in src.columns:
                src['调整后实际额'] = pd.to_numeric(src['调整后实际额'], errors='coerce').fillna(0.0)
            if '碎肉量' in src.columns:
                src['碎肉量'] = pd.to_numeric(src['碎肉量'], errors='coerce').fillna(0.0)

            labor_rows = src.loc[is_labor].copy()
            if labor_rows.empty:
                return

            # Synthetic custom groups (for example, 全翅分割) can replace
            # several source material ids. Each resulting labor row already
            # carries the complete group totals, so summing all of them would
            # multiply quantity and amount by the number of matched source
            # descriptions. Keep one complete row per synthetic group key.
            labor_rows = _deduplicate_synthetic_labor_rows(labor_rows, category_label)

            before_qty = float(labor_rows['调整后实际量'].sum())
            before_amt = float(labor_rows['调整后实际额'].sum())
            after_qty = float(labor_rows['入库数量'].sum())
            scrap_qty = float(-labor_rows['碎肉量'].sum())
            if scrap_qty < 0:
                scrap_qty = abs(scrap_qty)

            # 参考表：碎肉单价 = 分割前单价 * 系数；其他按物料描述分别取系数后汇总。
            before_unit = (before_amt / before_qty) if before_qty else None
            category_label = str(category_label).strip()
            if category_label not in {'腿肉', '胸肉'}:
                desc_col = '物料描述(不含琵琶腿/全腿和无抗）' if '物料描述(不含琵琶腿/全腿和无抗）' in labor_rows.columns else '物料描述'
                labor_rows[desc_col] = labor_rows[desc_col].fillna('').astype(str).str.strip()
                labor_rows['物料号'] = labor_rows['物料号'].apply(_normalize_mat)
                labor_grp = (
                    labor_rows.groupby(['物料号', desc_col], as_index=False)[['调整后实际量', '调整后实际额', '入库数量', '碎肉量']]
                    .sum()
                )
                neg_detail = detail[detail['实际数量'] < 0].copy()
                neg_detail['原料号'] = neg_detail['原料号'].apply(_normalize_mat)
                neg_detail['原料描述'] = neg_detail['原料描述'].fillna('').astype(str).str.strip()
                other_factor_map = {}
                if not neg_detail.empty:
                    neg_detail['负值数量'] = neg_detail['实际数量'].abs()

                    def _detail_factor(row):
                        subtype = _byproduct_type_from_desc(
                            row['原料描述'], row['原料号'], row.get('物料描述', '')
                        )
                        semi_pair = byproduct_factor_map.get(row['物料号'])
                        if subtype and semi_pair is not None:
                            value = _factor_for_type(semi_pair, subtype, default=None)
                            if value is not None:
                                return value
                        raw_value = byproduct_factor_map.get(row['原料号'])
                        return _factor_scalar(
                            raw_value if raw_value is not None else _scrap_factor_for_other_desc(
                                row['原料描述'], row['原料号']
                            ),
                            default=1.0,
                        )

                    neg_detail['负值系数'] = neg_detail.apply(
                        _detail_factor,
                        axis=1,
                    )
                    neg_detail['系数分子'] = neg_detail['负值数量'] * neg_detail['负值系数']
                    factor_grp = (
                        neg_detail.groupby('物料号', as_index=False)[['负值数量', '系数分子']]
                        .sum()
                    )
                    factor_grp['其他系数'] = factor_grp.apply(
                        lambda r: (float(r['系数分子']) / float(r['负值数量'])) if float(r['负值数量']) else 0.0,
                        axis=1,
                    )
                    other_factor_map = dict(zip(factor_grp['物料号'], factor_grp['其他系数']))
                # 业务口径：副产品计价系数以“副产品计价原则系数表”为准。
                other_factor_map.update({
                    mat: _factor_scalar(value, default=1.0)
                    for mat, value in byproduct_factor_map.items()
                })
                labor_grp['碎肉量_正'] = labor_grp['碎肉量'].apply(lambda x: abs(float(x)))
                labor_grp['分割前单价'] = labor_grp.apply(
                    lambda r: (float(r['调整后实际额']) / float(r['调整后实际量'])) if float(r['调整后实际量']) else None,
                    axis=1,
                )
                labor_grp['系数'] = labor_grp['物料号'].map(other_factor_map).fillna(0.0)
                labor_grp['碎肉金额'] = labor_grp.apply(
                    lambda r: (r['碎肉量_正'] * r['分割前单价'] * r['系数']) if r['分割前单价'] is not None else 0.0,
                    axis=1,
                )
                scrap_amt = float(labor_grp['碎肉金额'].sum())
                scrap_unit = (scrap_amt / scrap_qty) if scrap_qty else None
            else:
                factor = _scrap_factor_for_category(category_label)
                scrap_unit = (before_unit * factor) if before_unit is not None else None
                scrap_amt = (scrap_qty * scrap_unit) if (scrap_qty is not None and scrap_unit is not None) else 0.0

            after_amt = float(before_amt - scrap_amt)
            after_unit = (after_amt / after_qty) if after_qty else None
            util_rate = (after_qty / before_qty) if before_qty else None
            scrap_rate = (scrap_qty / before_qty) if before_qty else None
            water_rate = (1 - util_rate - scrap_rate) if (util_rate is not None and scrap_rate is not None) else None

            start_row = ws.max_row + 2
            green_fill = PatternFill(fill_type='solid', fgColor='92D050')
            red_font = Font(color='FF0000', bold=True)
            header_font = Font(bold=True)
            left_align = Alignment(horizontal='left', vertical='center')
            center_align = Alignment(horizontal='center', vertical='center')
            right_align = Alignment(horizontal='right', vertical='center')

            # block header
            for c in range(1, 6):
                ws.cell(row=start_row, column=c).fill = green_fill
            ws.cell(row=start_row, column=1, value='人工费用').font = red_font
            ws.cell(row=start_row, column=1).alignment = left_align
            ws.cell(row=start_row, column=3, value='量').font = header_font
            ws.cell(row=start_row, column=4, value='金额').font = header_font
            ws.cell(row=start_row, column=5, value='单价').font = header_font
            ws.cell(row=start_row, column=3).alignment = center_align
            ws.cell(row=start_row, column=4).alignment = center_align
            ws.cell(row=start_row, column=5).alignment = center_align

            summary_rows = [
                ('分割前原料', before_qty, before_amt, before_unit),
                ('分割后原料', after_qty, after_amt, after_unit),
                ('碎肉', scrap_qty, scrap_amt, scrap_unit),
                ('原料利用率', util_rate, None, None),
                ('碎肉', scrap_rate, None, None),
                ('失水', water_rate, None, None),
            ]

            num_fmt = '#,##0.##;[Red](#,##0.##);-'
            unit_fmt = '0.00;[Red](0.00);-'
            pct_fmt = '0%'
            for i, (name, v1, v2, v3) in enumerate(summary_rows, start=1):
                r = start_row + i
                ws.cell(row=r, column=1, value=name).alignment = left_align
                c3 = ws.cell(row=r, column=3, value=v1 if v1 is not None else None)
                c3.alignment = right_align
                if i <= 3:
                    c3.number_format = num_fmt
                else:
                    c3.number_format = pct_fmt
                    c3.alignment = center_align
                c4 = ws.cell(row=r, column=4, value=v2 if v2 is not None else None)
                c4.alignment = right_align
                c4.number_format = num_fmt
                c5 = ws.cell(row=r, column=5, value=v3 if v3 is not None else None)
                c5.alignment = right_align
                c5.number_format = unit_fmt

            # detail header
            head_row = start_row + 8
            for c in range(1, 10):
                ws.cell(row=head_row, column=c).fill = green_fill
                ws.cell(row=head_row, column=c).font = header_font
                ws.cell(row=head_row, column=c).alignment = center_align
            ws.cell(row=head_row, column=1, value='不含琵琶腿')
            ws.cell(row=head_row, column=2, value='修形前原料及产出碎肉')
            ws.cell(row=head_row, column=3, value='耗用金额')
            ws.cell(row=head_row, column=4, value='耗用量')
            ws.cell(row=head_row, column=5, value='单价')
            ws.cell(row=head_row, column=6, value='调整后耗用量')
            ws.cell(row=head_row, column=7, value='')
            ws.cell(row=head_row, column=8, value='调整后金额')
            ws.cell(row=head_row, column=9, value='')

            detail_grp = (
                detail.groupby(['原料号', '原料描述'], as_index=False)[['实际金额', '实际数量']]
                .sum()
                .sort_values('原料号')
                .reset_index(drop=True)
            )

            def _write_labor_id(row_idx, col_idx, value):
                cell_value = value
                if isinstance(value, float) and value.is_integer():
                    cell_value = int(value)
                cell = ws.cell(row=row_idx, column=col_idx, value=cell_value)
                cell.alignment = left_align
                if isinstance(cell_value, (int, float)) and not isinstance(cell_value, bool):
                    cell.number_format = '0'

            total_adj_qty = float(detail_grp.loc[detail_grp['实际数量'] > 0, '实际数量'].sum())
            for i, row in detail_grp.iterrows():
                r = head_row + 1 + i
                qty = float(row['实际数量']) if pd.notna(row['实际数量']) else 0.0
                amt = float(row['实际金额']) if pd.notna(row['实际金额']) else 0.0
                unit = (amt / qty) if qty else None
                adj_qty = qty if qty > 0 else None
                adj_amt = amt if amt > 0 else None
                adj_ratio = (adj_qty / total_adj_qty) if (adj_qty is not None and total_adj_qty > 0) else None
                adj_unit = (adj_amt / adj_qty) if (adj_amt is not None and adj_qty not in (None, 0)) else None
                _write_labor_id(r, 1, row['原料号'])
                ws.cell(row=r, column=2, value=row['原料描述']).alignment = left_align
                c3 = ws.cell(row=r, column=3, value=amt)
                c3.alignment = right_align
                c3.number_format = num_fmt
                c4 = ws.cell(row=r, column=4, value=qty)
                c4.alignment = right_align
                c4.number_format = num_fmt
                c5 = ws.cell(row=r, column=5, value=unit if unit is not None else None)
                c5.alignment = right_align
                c5.number_format = unit_fmt
                c6 = ws.cell(row=r, column=6, value=adj_qty)
                c6.alignment = right_align
                c6.number_format = num_fmt
                c7 = ws.cell(row=r, column=7, value=adj_ratio)
                c7.alignment = center_align
                c7.number_format = pct_fmt
                c8 = ws.cell(row=r, column=8, value=adj_amt)
                c8.alignment = right_align
                c8.number_format = num_fmt
                c9 = ws.cell(row=r, column=9, value=adj_unit)
                c9.alignment = right_align
                c9.number_format = unit_fmt
                # 与参考表右侧标记列口径一致：正向耗用标记1
                ws.cell(row=r, column=10, value=1 if qty > 0 else None).alignment = center_align

        def _apply_grid_borders(ws):
            thin = Side(border_style='thin', color='000000')
            border = Border(left=thin, right=thin, top=thin, bottom=thin)
            for r in range(1, ws.max_row + 1):
                for c in range(1, ws.max_column + 1):
                    ws.cell(row=r, column=c).border = border

        def _coerce_numeric_text_cells(ws):
            # Convert numeric-like text to true numeric values to avoid Excel warnings.
            num_re = re.compile(r'^[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?$')
            paren_re = re.compile(r'^\((?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?\)$')
            pct_re = re.compile(r'^[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?%$')
            pct_paren_re = re.compile(r'^\((?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?%\)$')
            for r in range(1, ws.max_row + 1):
                for c in range(1, ws.max_column + 1):
                    cell = ws.cell(row=r, column=c)
                    v = cell.value
                    if not isinstance(v, str):
                        continue
                    s = v.strip()
                    if s in ('', '-', '—'):
                        continue
                    if s.startswith('='):
                        continue

                    is_percent = False
                    neg = False
                    parsed = None

                    if pct_paren_re.fullmatch(s):
                        is_percent = True
                        neg = True
                        s = s[1:-1]  # remove ()
                    elif pct_re.fullmatch(s):
                        is_percent = True
                    elif paren_re.fullmatch(s):
                        neg = True
                        s = s[1:-1]
                    elif not num_re.fullmatch(s):
                        continue

                    if is_percent:
                        s_num = s[:-1]
                    else:
                        s_num = s
                    s_num = s_num.replace(',', '')
                    try:
                        parsed = float(s_num)
                    except Exception:
                        continue
                    if neg:
                        parsed = -parsed
                    if is_percent:
                        parsed = parsed / 100.0
                        # keep minus-sign style for negative percentages (not parentheses)
                        if '.' in s_num:
                            cell.number_format = '0.0%;[Red]-0.0%;-'
                        else:
                            cell.number_format = '0%;[Red]-0%;-'
                    else:
                        if float(parsed).is_integer():
                            cell.number_format = '#,##0;[Red](#,##0);-'
                            parsed = int(parsed)
                        else:
                            cell.number_format = '#,##0.##;[Red](#,##0.##);-'
                    cell.value = parsed

        def _remove_thousand_sep_for_xhyl(ws):
            # TSC: keep "修行后原料" as plain numeric id without thousand separators.
            target_col = None
            for hr in range(1, min(ws.max_row, 6) + 1):
                for c in range(1, ws.max_column + 1):
                    if str(ws.cell(hr, c).value).strip() == '修行后原料':
                        target_col = c
                        break
                if target_col:
                    break
            if not target_col:
                return
            start_row = 5 if (ws.title.endswith('TSC') or '行情-较季度' in ws.title) else 2
            for r in range(start_row, ws.max_row + 1):
                cell = ws.cell(r, target_col)
                if isinstance(cell.value, (int, float)) and not isinstance(cell.value, bool):
                    cell.number_format = '0'

        def _remove_thousand_sep_for_month(ws):
            # Keep 月份/配方月份 as plain integer id without thousand separators.
            target_cols = []
            for hr in range(1, min(ws.max_row, 6) + 1):
                for c in range(1, ws.max_column + 1):
                    if str(ws.cell(hr, c).value).strip() in {'配方月份', '月份'}:
                        target_cols.append(c)
            if not target_cols:
                return
            start_row = 2
            for c in set(target_cols):
                for r in range(start_row, ws.max_row + 1):
                    cell = ws.cell(r, c)
                    if isinstance(cell.value, (int, float)) and not isinstance(cell.value, bool):
                        cell.number_format = '0'

        def _remove_thousand_sep_for_main_ids(ws):
            # XX腿肉/XX胸肉: keep main-table material/raw ids as plain integers without touching appended blocks.
            if ws.title.endswith('TSC') or not (
                ws.title.endswith('腿肉')
                or ws.title.endswith('胸肉')
                or ws.title.endswith('其他')
                or ws.title == '特殊'
                or ws.title in custom_bb2_frames
            ):
                return
            target_cols = []
            for c in range(1, ws.max_column + 1):
                if str(ws.cell(1, c).value).strip() in {'物料号', '原料号'}:
                    target_cols.append(c)
            if not target_cols:
                return
            sample_cols = min(ws.max_column, 6)
            stop_markers = {'人工费用', '不含琵琶腿', '半成品'}
            for r in range(2, ws.max_row + 1):
                row_vals = [ws.cell(r, c).value for c in range(1, sample_cols + 1)]
                if all(v in (None, '') for v in row_vals):
                    break
                first_val = str(ws.cell(r, 1).value).strip()
                if first_val in stop_markers:
                    break
                for c in target_cols:
                    cell = ws.cell(r, c)
                    if isinstance(cell.value, (int, float)) and not isinstance(cell.value, bool):
                        cell.number_format = '0'

        def _remove_thousand_sep_for_append_ids(ws):
            # XX腿肉/XX胸肉: keep appended raw/semi id columns as plain integers without thousand separators.
            if ws.title.endswith('TSC') or not (
                ws.title.endswith('腿肉')
                or ws.title.endswith('胸肉')
                or ws.title.endswith('其他')
                or ws.title == '特殊'
                or ws.title in custom_bb2_frames
            ):
                return
            labor_head = None
            for r in range(1, ws.max_row + 1):
                if str(ws.cell(r, 1).value).strip() == '不含琵琶腿' and str(ws.cell(r, 2).value).strip() == '修形前原料及产出碎肉':
                    labor_head = r
                    break
            if labor_head is not None:
                for r in range(labor_head + 1, ws.max_row + 1):
                    v1 = ws.cell(r, 1).value
                    v2 = ws.cell(r, 2).value
                    if v1 in (None, '') and v2 in (None, ''):
                        break
                    cell = ws.cell(r, 1)
                    if isinstance(cell.value, (int, float)) and not isinstance(cell.value, bool):
                        cell.number_format = '0'
            semi_head = None
            for r in range(1, ws.max_row + 1):
                if str(ws.cell(r, 1).value).strip() == '半成品':
                    semi_head = r
                    break
            if semi_head is not None:
                for r in range(semi_head + 1, ws.max_row + 1):
                    if str(ws.cell(r, 1).value).strip() == '半成品合计':
                        break
                    for c in (1, 5):
                        cell = ws.cell(r, c)
                        if isinstance(cell.value, (int, float)) and not isinstance(cell.value, bool):
                            cell.number_format = '0'

        def _center_dash_cells(ws):
            # Ensure dash placeholders are centered consistently.
            for r in range(1, ws.max_row + 1):
                for c in range(1, ws.max_column + 1):
                    cell = ws.cell(r, c)
                    if isinstance(cell.value, str) and cell.value.strip() == '-':
                        cell.alignment = Alignment(horizontal='center', vertical='center')
                        continue
                    # Some cells render "-" via number format zero-section (e.g. #,##0;(#,##0);-).
                    # Keep numeric value unchanged, only force centered alignment for visual consistency.
                    if isinstance(cell.value, (int, float)) and cell.value == 0:
                        nf = str(cell.number_format or '')
                        parts = nf.split(';')
                        if len(parts) >= 3 and '-' in parts[2]:
                            cell.alignment = Alignment(horizontal='center', vertical='center')

        # append block to category detail sheets
        for sheet_name, bb2_df, category_label in [
            (f'{prefix}腿肉', bb2_legs, '腿肉'),
            (f'{prefix}胸肉', bb2_breast, '胸肉'),
            (f'{prefix}其他', bb2_other, '其他'),
            ('特殊', bb2_special, '特殊'),
        ] + custom_detail_items:
            if sheet_name in writer.book.sheetnames:
                _append_labor_cost_block(writer.book[sheet_name], bb2_df, category_label)
                _append_semi_block(writer.book[sheet_name], _build_semi_summary(bb2_df))

        # 网格线：TSC + XX腿肉/XX胸肉/XX其他
        for sheet_name in [
            f'{prefix}腿肉', f'{prefix}胸肉', f'{prefix}其他', '特殊',
            '腿肉TSC', '胸肉TSC', '其他TSC', '特殊TSC',
            '腿肉行情-较季度', '胸肉行情-较季度', '特殊行情-较季度',
            *custom_bb2_frames.keys(),
            *(f'{category}TSC' for category in custom_tsc_frames),
        ]:
            if sheet_name in writer.book.sheetnames:
                _apply_grid_borders(writer.book[sheet_name])

        # Final safety pass: convert all numeric-like text to real numbers across workbook.
        for ws in writer.book.worksheets:
            _coerce_numeric_text_cells(ws)
            _remove_thousand_sep_for_xhyl(ws)
            _remove_thousand_sep_for_month(ws)
            _remove_thousand_sep_for_main_ids(ws)
            _remove_thousand_sep_for_append_ids(ws)
            _center_dash_cells(ws)

        for ws in writer.book.worksheets:
            if ws.title.endswith('TSC') or '行情-较季度' in ws.title:
                _autofit(ws, min_width=10, max_width=50, padding=4)
            else:
                _autofit(ws)
            # uniform row height
            for r in range(1, ws.max_row + 1):
                ws.row_dimensions[r].height = 18
    return output.getvalue()


if file_compare and file_rawlist and file_q3 and file_map:
    st.session_state.pop('download_data', None)
    st.session_state.pop('cost_calculation_notices', None)
    try:
        month_label = _month_label_from_filename(file_compare.name)
        quarter_label = _quarter_label_from_filename(file_q3.name)
        month_code = _month_code_from_filename(file_compare.name) or _month_code_from_filename(file_q3.name)
        (
            legs_df,
            breast_df,
            other_df,
            special_df,
            bb2_all,
            bb2_legs,
            bb2_breast,
            bb2_other,
            bb2_special,
            raw_usage_legs,
            raw_usage_breast,
            raw_usage_other,
            raw_usage_special,
            spec_map_legs,
            spec_map_breast,
            spec_map_other,
            spec_map_special,
            finished_df,
            labor_df,
            semi_category,
            special_market_category_map,
            special_factor_map,
            custom_category_outputs,
            effective_byproduct_factor_map,
            factor_conflicts,
        ) = compute(
            file_compare,
            file_rawlist,
            file_q3,
            file_map,
            month_label=month_label,
            quarter_label=quarter_label,
            month_code=month_code,
        )
    except Exception as exc:
        st.error(f'计算失败: {exc}')
        # column preview removed per request
    else:
        display_legs = _drop_hidden_cols(legs_df)
        display_breast = _drop_hidden_cols(breast_df)
        display_other = _drop_hidden_cols(other_df)
        display_special = _drop_hidden_cols(special_df)
        display_custom = {
            category: _drop_hidden_cols(payload.get('tsc', pd.DataFrame()))
            for category, payload in custom_category_outputs.items()
        }

        st.success('计算完成')
        st.caption('副产品类别按物料描述识别：出现“淤血”或“断骨”的归淤血断骨；规格不符优先归规格外；带骨产品未明确标注类别的副产品归规格外。')
        factor_conflict_rows = [
            row for row in factor_conflicts
            if not row.get('类型')
        ]
        if factor_conflict_rows:
            st.warning('检测到副产品系数冲突，已优先采用单独上传的系数表。')
            st.dataframe(pd.DataFrame(factor_conflict_rows), use_container_width=True)
        st.session_state['cost_calculation_notices'] = [row for row in factor_conflicts if row.get('类型')]
        if not display_legs.empty:
            st.subheader('腿肉')
            st.dataframe(_format_tsc_display(display_legs), use_container_width=True)
        if not display_breast.empty:
            st.subheader('胸肉')
            st.dataframe(_format_tsc_display(display_breast), use_container_width=True)
        if not display_other.empty:
            st.subheader('其他')
            st.dataframe(_format_tsc_display(display_other), use_container_width=True)
        if not display_special.empty:
            st.subheader('特殊')
            st.dataframe(_format_tsc_display(display_special), use_container_width=True)
        for category, display_df in display_custom.items():
            if not display_df.empty:
                st.subheader(category)
                st.dataframe(_format_tsc_display(display_df), use_container_width=True)
        if (
            display_legs.empty
            and display_breast.empty
            and display_other.empty
            and display_special.empty
            and all(df.empty for df in display_custom.values())
        ):
            st.info('本次计算没有可显示的数据。')

        try:
            prefix = (
                file_compare.name.split('_')[0]
                if '_' in file_compare.name
                else file_compare.name.split('.')[0]
            )
            market_plant_code = _market_plant_code_from_filenames(
                file_compare.name,
                file_rawlist.name,
                file_q3.name,
                file_map.name,
            )
            output_name = _build_output_filename(file_compare.name, file_rawlist.name)
            data = to_excel_bytes(
                legs_df,
                breast_df,
                other_df,
                bb2_all,
                bb2_legs,
                bb2_breast,
                bb2_other,
                raw_usage_legs,
                raw_usage_breast,
                raw_usage_other,
                spec_map_legs,
                spec_map_breast,
                spec_map_other,
                prefix,
                finished_df,
                labor_df,
                month_label,
                semi_category,
                file_market_price,
                quarter_label,
                market_plant_code,
                special=special_df,
                bb2_special=bb2_special,
                raw_usage_special=raw_usage_special,
                spec_map_special=spec_map_special,
                special_market_category_map=special_market_category_map,
                special_factor_map=special_factor_map,
                custom_category_outputs=custom_category_outputs,
                byproduct_factor_map_override=effective_byproduct_factor_map,
            )
            has_any = (
                (not display_legs.empty)
                or (not display_breast.empty)
                or (not display_other.empty)
                or (not display_special.empty)
                or (not bb2_all.empty)
                or (not bb2_legs.empty)
                or (not bb2_breast.empty)
                or (not bb2_other.empty)
                or (not bb2_special.empty)
                or (not labor_df.empty)
                or (not raw_usage_legs.empty)
                or (not raw_usage_breast.empty)
                or (not raw_usage_other.empty)
                or (not raw_usage_special.empty)
                or any(not payload.get('tsc', pd.DataFrame()).empty for payload in custom_category_outputs.values())
            )
            if has_any:
                st.session_state['download_data'] = data
                st.session_state['download_name'] = output_name
        except Exception as exc:
            st.error(f'下载生成失败: {exc}')
else:
    st.info('上传文件')

if 'download_data' in st.session_state:
    st.download_button(
        label='下载结果 Excel',
        data=st.session_state['download_data'],
        file_name=st.session_state.get('download_name', '系统成本.xlsx'),
        mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )

if file_compare and file_rawlist and file_q3 and file_map:
    notices = st.session_state.get('cost_calculation_notices', [])
    for kind, message in (
        ('副产品计价缺失', '以下副产品缺少有效分类或系数，相关成本及影响留空，请补充后重新计算。'),
        ('静默使用1.0', '以下负数量副产品未识别到系数，本次按1.0计算，可正常导出。'),
        ('副产品分解不可用', '以下物料的副产品结构不足，分项影响留空；实际成本和总差异仍保留。'),
    ):
        rows = [row for row in notices if row.get('类型') == kind]
        if rows:
            st.warning(message)
            st.dataframe(pd.DataFrame(rows).drop_duplicates(), use_container_width=True)
