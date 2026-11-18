"""Period validation and batch summaries shared by the two cost applications."""
import io
import re
import zipfile
from pathlib import Path
from datetime import date, datetime
from dataclasses import dataclass

import pandas as pd

PERIOD_COLUMNS = ('年月', '月份', '配方月份', '期间', '会计期间')


def normalize_period(value):
    if value is None or pd.isna(value):
        return None
    if isinstance(value, (date, datetime, pd.Timestamp)):
        return f'{value.year:04d}{value.month:02d}'
    text = str(value).strip().removesuffix('.0')
    match = re.fullmatch(r'(20\d{2}|\d{2})[-/年]?(\d{2}|\d{1,2}月)', text)
    if not match:
        raise ValueError(f'无效年月：{value}，请使用 YYYYMM 或 YYMM')
    year, month = match.groups()
    year = int(year) + (2000 if len(year) == 2 else 0)
    month = int(month.rstrip('月'))
    if not 1 <= month <= 12:
        raise ValueError(f'无效月份：{value}')
    return f'{year:04d}{month:02d}'


def normalize_source_period(value):
    """Accept a source month or a whole quarter without treating Q3 as September."""
    if value is None or pd.isna(value):
        return None
    text = str(value).strip().upper()
    match = re.fullmatch(r'(20\d{2}|\d{2})Q([1-4])', text)
    if match:
        year = int(match.group(1)) + (2000 if len(match.group(1)) == 2 else 0)
        first = (int(match.group(2)) - 1) * 3 + 1
        return f'{year:04d}{first:02d}-{year:04d}{first + 2:02d}'
    if re.fullmatch(r'\d{6}-\d{6}', text):
        return period_range(*text.split('-'))
    return normalize_period(value)


def filename_period(name):
    stem = Path(str(name)).stem
    matches = re.findall(r'(?<!\d)(20\d{4}|\d{4})(?![\dQq])', stem)
    quarter_tokens = re.findall(r'(?<!\d)(?:20\d{2}|\d{2})Q[1-4](?!\d)', stem, flags=re.I)
    if not matches and quarter_tokens:
        periods = {normalize_source_period(token) for token in quarter_tokens}
        if len(periods) != 1:
            raise ValueError(f'文件名包含多个期间：{name}，请在表内提供期间列')
        return periods.pop()
    if not matches:
        return None
    periods = {normalize_period(value) for value in matches}
    if len(periods) != 1:
        raise ValueError(f'文件名包含多个年月：{name}，请在表内提供年月列')
    return periods.pop()


def period_range(start, end):
    start, end = normalize_period(start), normalize_period(end)
    if not start or not end or start > end:
        raise ValueError('累计期间起止年月无效')
    return start if start == end else f'{start}-{end}'


def period_label(period):
    parts = period.split('-')
    if len(parts) == 1:
        return f'{parts[0][:4]}年{int(parts[0][4:])}月'
    start, end = parts
    if start[:4] == end[:4]:
        return f'{start[:4]}年{int(start[4:])}—{int(end[4:])}月'
    return f'{period_label(start)}—{period_label(end)}'


def current_production(df):
    """Only source main rows own production; repeated detail totals are ignored."""
    material = df['物料号'].astype(str).str.strip()
    raw = df['原料号'].fillna('').astype(str).str.strip()
    main = df.loc[raw.eq(''), ['物料号', '入库数量']].copy()
    main['入库数量'] = pd.to_numeric(main['入库数量'], errors='coerce').fillna(0)
    return main.groupby('物料号')['入库数量'].sum()


@dataclass
class TableSource:
    name: str
    frame: pd.DataFrame
    period: str


def split_cost_source(source, loader, declared_period=None):
    """Read only SAP/source-shaped sheets; never concatenate exported summaries."""
    stream = io.BytesIO(source.getvalue()) if hasattr(source, 'getvalue') else source
    xls = pd.ExcelFile(stream)
    groups = {}
    manifest = []
    file_period = filename_period(getattr(source, 'name', str(source)))
    for sheet in xls.sheet_names:
        probe = xls.parse(sheet, header=None, nrows=12)
        headers = None
        for _, row in probe.iterrows():
            values = {str(v).strip() for v in row if pd.notna(v)}
            if {'物料号', '原料号', '入库数量', '实际数量', '实际金额', '配方数量'} <= values:
                headers = values
                break
        if headers is None:
            continue
        # Exported category sheets repeat the source; importing them is unsafe.
        if sheet in ('半成品', '人工', '特殊') or sheet.endswith(('腿肉', '胸肉', '其他', 'TSC')):
            continue
        df = loader(io.BytesIO(source.getvalue()) if hasattr(source, 'getvalue') else source, sheet_name=sheet)
        df = df[df['物料号'].notna() & df['物料号'].astype(str).str.strip().ne('物料号')].copy()
        period_col = next((c for c in PERIOD_COLUMNS if c in df.columns), None)
        if period_col:
            periods = df[period_col].map(normalize_period)
            if periods.isna().any():
                raise ValueError(f'{sheet} 的年月列有空值，请为每条源记录补充年月')
            if declared_period and len(set(periods)) == 1 and '-' not in declared_period and set(periods) != {declared_period}:
                raise ValueError(f'{sheet} 表内年月与指定期间冲突')
            if not declared_period and len(set(periods)) == 1 and file_period and set(periods) != {file_period}:
                raise ValueError(f'{sheet} 表内年月与文件名冲突')
            grouped = df.groupby(periods, sort=True)
        else:
            sheet_period = filename_period(sheet)
            key = sheet_period or declared_period or file_period
            if key is None:
                raise ValueError(f'{sheet} 没有年月列，且无法从文件名/工作表名识别年月，请指定累计期间')
            grouped = [(key, df)]
        for key, frame in grouped:
            if key in groups:
                raise ValueError(f'同一期间 {key} 出现在多个源表，无法判断是否重复：{sheet}')
            if declared_period and '-' in declared_period:
                if key != declared_period:
                    start, end = declared_period.split('-')
                    if not start <= key <= end:
                        raise ValueError(f'{sheet} 含指定累计期间外数据：{key}')
            groups[key] = frame
            manifest.append({'源表': sheet, '年月': key, '期间依据': '表内年月' if period_col else ('指定累计期间' if declared_period else '工作表/文件名'), '行数': len(frame),
                             **{c: pd.to_numeric(frame[c], errors='coerce').fillna(0).sum()
                                for c in ('实际数量', '实际金额', '配方数量') if c in frame}})
    if not groups:
        raise ValueError('没有识别到 SAP 源明细表；请勿将程序输出的分类表作为源数据重复导入')
    if declared_period and '-' in declared_period:
        if declared_period in groups and len(groups) > 1:
            raise ValueError('累计源表与逐月源表同时存在，可能重复计入；请只保留一种源数据')
        if declared_period not in groups:
            first, last = declared_period.split('-')
            expected = {p.strftime('%Y%m') for p in pd.period_range(first[:4]+'-'+first[4:], last[:4]+'-'+last[4:], freq='M')}
            missing = expected - set(groups)
            if missing:
                raise ValueError(f'指定累计期间缺少年月数据：{sorted(missing)}；无生产月份也应明确提供零记录')
        frames = [groups[key] for key in sorted(groups)]
        groups = {declared_period: pd.concat(frames, ignore_index=True)}
    stem = Path(getattr(source, 'name', str(source))).stem.split('_')[0]
    return [(key, TableSource(f'{stem}_{key}.xlsx', frame, key)) for key, frame in sorted(groups.items())], pd.DataFrame(manifest)


def workbook_period(source):
    stream = io.BytesIO(source.getvalue()) if hasattr(source, 'getvalue') else source
    xls = pd.ExcelFile(stream)
    if '期间说明' in xls.sheet_names:
        df = xls.parse('期间说明')
        if '计算期间' in df and not df.empty:
            value = str(df['计算期间'].iloc[0])
            return normalize_source_period(value)
    found = set()
    for sheet in xls.sheet_names:
        if sheet.startswith('成品') or sheet == '半成品':
            df = xls.parse(sheet)
            cols = {str(c).strip(): c for c in df.columns}
            for col in PERIOD_COLUMNS:
                if col in cols:
                    found.update(normalize_source_period(v) for v in df[cols[col]].dropna())
                    break
    if len(found) > 1:
        raise ValueError(f'{getattr(source, "name", source)} 内有多个年月，请先逐月生成系统成本；不能拼接 TSC')
    named = filename_period(getattr(source, 'name', str(source)))
    if found and named and found != {named}:
        raise ValueError(f'{getattr(source, "name", source)} 的表内年月与文件名冲突')
    period = next(iter(found), named)
    if period is None:
        raise ValueError(f'无法识别系统成本期间：{getattr(source, "name", source)}')
    # Detect multiple month blocks even when a filename suggests one month.
    for sheet in xls.sheet_names:
        if sheet.endswith('TSC'):
            df = xls.parse(sheet, header=None)
            months = {int(m.group(1)) for value in df.iloc[:, :5].values.ravel()
                      if (m := re.fullmatch(r'(\d{1,2})月实际(?:单价|价格)', str(value).strip()))}
            start, end = period.split('-') if '-' in period else (period, period)
            if len(months) > 1 or (months and not all(start <= f'{start[:4]}{month:02d}' <= end for month in months)):
                raise ValueError(f'{sheet} 当前月份与文件期间不一致，或拼接了多个 TSC 月份')
    return period


def group_system_uploads(files, plant_fn):
    groups = {}
    for source in files:
        period = workbook_period(source)
        plant = plant_fn(getattr(source, 'name', str(source)))
        bucket = groups.setdefault(period, {})
        if plant in bucket:
            raise ValueError(f'重复上传同厂同期间：{plant}/{period}')
        bucket[plant] = source
    return {key: list(value.values()) for key, value in sorted(groups.items())}


def unique_baselines(files, plant_fn):
    out = {}
    for source in files:
        plant = plant_fn(getattr(source, 'name', str(source)))
        if plant in out:
            raise ValueError(f'同厂上传了多个基期文件：{plant}')
        out[plant] = source
    return out


def filter_period_rows(df, period, require_period=False):
    col = next((c for c in PERIOD_COLUMNS if c in df.columns), None)
    if col is None:
        if require_period and not df.empty:
            raise ValueError('多月行情价必须带年月列，每月分别匹配；不能共用一个未注明期间的价格表')
        return df
    def normalize_key(value):
        text = str(value).strip()
        return period_range(*text.split('-')) if re.fullmatch(r'\d{4,6}-\d{4,6}', text) else normalize_source_period(value)
    keys = df[col].map(normalize_key)
    if keys.isna().any():
        raise ValueError('行情/期间资料的年月列存在空值')
    if period is None and len(set(keys)) > 1:
        raise ValueError('包含多个月行情价，请指定计算年月')
    result = df.loc[keys == period] if period else df
    if not df.empty and result.empty:
        raise ValueError(f'行情表缺少期间 {period} 的数据')
    return result


def cumulative_performance(frames):
    frames = [frame for frame in frames if frame is not None and not frame.empty]
    if not frames:
        return pd.DataFrame()
    data = pd.concat(frames, ignore_index=True)
    identifiers = [c for c in ('分类', '工厂', '产品族') if c in data]
    money = [c for c in data if '影响' in c or c == '扣除行情后采购绩效' or c == '行情差异']
    money = [c for c in money if c not in ('影响口径', '是否纳入综合影响')]
    for c in money:
        data[c] = pd.to_numeric(data[c], errors='coerce')
    return data.groupby(identifiers, dropna=False, as_index=False)[money].agg(lambda s: s.sum(min_count=len(s)))


def cumulative_ratios(amount_rows):
    df = pd.DataFrame(amount_rows)
    if df.empty:
        return df
    out = df.groupby(['分类', '工厂'], as_index=False)[['冻品耗用量', '鲜品耗用量']].sum()
    totals = out.groupby('分类', as_index=False)[['冻品耗用量', '鲜品耗用量']].sum()
    totals['工厂'] = '合计'
    out = pd.concat([out, totals], ignore_index=True)
    denominator = out['冻品耗用量'] + out['鲜品耗用量']
    out['冻品占比'] = out['冻品耗用量'] / denominator.where(denominator.ne(0))
    out['鲜品占比'] = out['鲜品耗用量'] / denominator.where(denominator.ne(0))
    return out


def cumulative_spec_ratios(rows):
    df = pd.DataFrame(rows)
    if df.empty:
        return df
    out = df.groupby(['分类', '工厂', '规格'], as_index=False)['耗用量'].sum()
    totals = out.groupby(['分类', '规格'], as_index=False)['耗用量'].sum()
    totals['工厂'] = '合计'
    out = pd.concat([out, totals], ignore_index=True)
    denominator = out.groupby(['分类', '工厂'])['耗用量'].transform('sum')
    out['规格占比'] = out['耗用量'] / denominator.where(denominator.ne(0))
    return out


def batch_archive(outputs, tables):
    """The applications already use pandas/openpyxl for their download exports."""
    summary = io.BytesIO()
    with pd.ExcelWriter(summary, engine='openpyxl') as writer:
        for name, table in tables.items():
            table.to_excel(writer, sheet_name=name[:31], index=False)
            ws = writer.book[name[:31]]
            ws.freeze_panes = 'A2'
            for column in ws.columns:
                ws.column_dimensions[column[0].column_letter].width = min(42, max(14, max(len(str(c.value or '')) for c in column) + 2))
            for row in ws.iter_rows(min_row=2):
                for cell in row:
                    if isinstance(cell.value, (int, float)):
                        cell.number_format = '0.00%' if '占比' in str(ws.cell(1, cell.column).value) else '#,##0.000'
    out = io.BytesIO()
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as archive:
        for name, data in outputs:
            archive.writestr(name, data)
        archive.writestr('累计汇总.xlsx', summary.getvalue())
    return out.getvalue()
