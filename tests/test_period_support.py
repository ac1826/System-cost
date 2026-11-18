import io
import importlib.util
import os
import sys
from pathlib import Path

import pandas as pd
import pytest
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from period_support import (normalize_period, normalize_source_period, filename_period, period_range, period_label, split_cost_source,
                            workbook_period, group_system_uploads, unique_baselines, filter_period_rows,
                            cumulative_performance, cumulative_ratios, batch_archive)


def upload(name, sheets):
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine='openpyxl') as writer:
        for key, frame in sheets.items():
            frame.to_excel(writer, index=False, sheet_name=key)
    out.name = name
    return out


def source_frame():
    return pd.DataFrame({'物料号': ['39000128'] * 4, '原料号': ['', '31000001', '', '31000001'],
                         '入库数量': [100, 0, 200, 0], '实际数量': [0, 120, 0, 240],
                         '实际金额': [0, 1200, 0, 2640], '配方数量': [0, 125, 0, 250],
                         '年月': [2601, 2601, 2602, 2602]})


def loader(source, sheet_name=None):
    return pd.read_excel(source, sheet_name=sheet_name or 0)


def test_period_validation_and_no_eleven_fallback():
    assert normalize_period(2601) == '202601'
    assert normalize_period('2026年1月') == '202601'
    assert filename_period('辽阳系统成本-202601.xlsx') == '202601'
    assert filename_period('各厂原料比较表2601VSQ4.xlsx') == '202601'
    assert filename_period('各厂原料比较表2025Q4.xlsx') == '202510-202512'
    assert filename_period('no-month.xlsx') is None
    assert period_label(period_range(2601, 2608)) == '2026年1—8月'
    with pytest.raises(ValueError):
        normalize_period(2613)
    with pytest.raises(ValueError):
        period_range(2608, 2601)


def test_quarter_source_period_is_not_reduced_to_last_month():
    assert normalize_source_period('26Q3') == '202607-202609'
    assert normalize_source_period('2026q3') == '202607-202609'
    assert filename_period('辽阳系统成本-26Q3.xlsx') == '202607-202609'
    assert period_label('202607-202609') == '2026年7—9月'
    source = upload('辽阳系统成本-26Q3.xlsx', {
        '成品-Q3': pd.DataFrame({'月份': ['26Q3']}),
        '半成品': pd.DataFrame({'配方月份': ['26Q3']}),
        '腿肉TSC': pd.DataFrame({'行类型': ['Q3实际单价', '25年实际单价']}),
    })
    assert workbook_period(source) == '202607-202609'


def test_source_split_and_control_totals_preserved():
    source = upload('LY_2601.xlsx', {'Sheet1': source_frame()})
    periods, manifest = split_cost_source(source, loader)
    assert [key for key, _ in periods] == ['202601', '202602']
    assert [table.frame['入库数量'].sum() for _, table in periods] == [100, 200]
    assert sum(table.frame['实际金额'].sum() for _, table in periods) == 3840
    assert manifest['实际金额'].sum() == 3840


def test_undated_cumulative_source_is_not_falsely_split():
    frame = source_frame().drop(columns='年月')
    source = upload('LY_2601.xlsx', {'Sheet1': frame})
    periods, _ = split_cost_source(source, loader, '202601-202608')
    assert len(periods) == 1 and periods[0][0] == '202601-202608'
    assert periods[0][1].frame['入库数量'].sum() == 300
    dated = upload('LY_2601.xlsx', {'Sheet1': source_frame()})
    with pytest.raises(ValueError, match='缺少年月'):
        split_cost_source(dated, loader, '202601-202608')
    periods, _ = split_cost_source(dated, loader, '202601-202602')
    assert periods[0][1].frame['入库数量'].sum() == 300


def test_month_sheets_are_read_and_duplicate_months_rejected():
    frame = source_frame().drop(columns='年月')
    source = upload('LY.xlsx', {'202601': frame, '202602': frame})
    periods, _ = split_cost_source(source, loader)
    assert [key for key, _ in periods] == ['202601', '202602']
    source = upload('LY.xlsx', {'first': source_frame(), 'second': source_frame()})
    with pytest.raises(ValueError, match='多个源表'):
        split_cost_source(source, loader)


def test_upload_order_independent_and_duplicate_baseline_rejected():
    files = [upload(f'LY系统成本-{key}.xlsx', {'成品': pd.DataFrame({'月份': [key]})}) for key in ['2601', '2602']]
    groups = group_system_uploads(files, lambda _: 'LY')
    reverse = group_system_uploads(list(reversed(files)), lambda _: 'LY')
    assert {key: f[0].name for key, f in groups.items()} == {key: f[0].name for key, f in reverse.items()}
    assert len(groups) == 2
    with pytest.raises(ValueError, match='重复'):
        group_system_uploads(files + files[:1], lambda _: 'LY')
    with pytest.raises(ValueError, match='多个基期'):
        unique_baselines(files, lambda _: 'LY')


def test_period_metadata_overrides_old_filename_for_cumulative():
    source = upload('LY系统成本-2601.xlsx', {'期间说明': pd.DataFrame({'计算期间': ['202601-202608']}),
                                                   '成品': pd.DataFrame({'月份': ['202601-202608']})})
    assert workbook_period(source) == '202601-202608'


def test_tsc_multiple_month_blocks_rejected():
    source = upload('LY系统成本-2601.xlsx', {'腿肉TSC': pd.DataFrame({'行类型': ['1月实际单价', '2月实际单价']})})
    with pytest.raises(ValueError, match='TSC'):
        workbook_period(source)


def test_market_matches_month_and_never_reuses_undated_batch_price():
    prices = pd.DataFrame({'年月': [2601, 2602], '工厂': ['LY', 'LY'], '当前行情价': [10, 20]})
    assert filter_period_rows(prices, '202601', True)['当前行情价'].iloc[0] == 10
    assert filter_period_rows(prices, '202602', True)['当前行情价'].iloc[0] == 20
    with pytest.raises(ValueError, match='缺少期间'):
        filter_period_rows(prices, '202603', True)
    with pytest.raises(ValueError, match='必须带年月'):
        filter_period_rows(prices.drop(columns='年月'), '202601', True)


def test_cumulative_ratios_weight_quantities_not_month_percentages():
    ratios = cumulative_ratios([{'分类': '腿肉', '工厂': 'LY', '冻品耗用量': 10, '鲜品耗用量': 90},
                               {'分类': '腿肉', '工厂': 'LY', '冻品耗用量': 90, '鲜品耗用量': 10},
                               {'分类': '腿肉', '工厂': 'LY', '冻品耗用量': 900, '鲜品耗用量': 100}])
    assert ratios.loc[ratios['工厂'] == 'LY', '冻品占比'].iloc[0] == pytest.approx(1000 / 1200)
    assert ratios.loc[ratios['工厂'] == '合计', '鲜品占比'].iloc[0] == pytest.approx(200 / 1200)


def test_missing_month_performance_stays_unavailable():
    frames = [pd.DataFrame({'分类': ['腿肉'], '工厂': ['LY'], '原料采购单价影响': [10.]}),
              pd.DataFrame({'分类': ['腿肉'], '工厂': ['LY'], '原料采购单价影响': [float('nan')]})]
    assert pd.isna(cumulative_performance(frames)['原料采购单价影响'].iloc[0])


def test_archive_contains_all_periods_and_weighted_summary():
    import zipfile
    data = batch_archive([('202601.xlsx', b'first'), ('202602.xlsx', b'second')], {'导入清单': pd.DataFrame({'年月': ['202601', '202602']})})
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        assert set(archive.namelist()) == {'202601.xlsx', '202602.xlsx', '累计汇总.xlsx'}
        wb = load_workbook(io.BytesIO(archive.read('累计汇总.xlsx')), data_only=True)
        assert wb['导入清单']['A3'].value == '202602'


def fresh_app():
    os.environ['FRESH_FROZEN_SKIP_UI'] = '1'
    spec = importlib.util.spec_from_file_location('fresh_period_tests', ROOT / 'app_鲜冻品占比.py')
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def test_complete_batch_dispatches_every_month_and_sums_money(monkeypatch):
    app = fresh_app()
    files = [upload(f'辽阳系统成本-{key}.xlsx', {'成品': pd.DataFrame({'月份': [key]})}) for key in ['2602', '2601']]
    comparisons = [upload(f'各厂原料比较表{key}VSQ4.xlsx', {'汇总': pd.DataFrame()}) for key in ['2601', '2602']]
    baseline = upload('辽阳系统成本-Q4.xlsx', {'Sheet1': pd.DataFrame()})
    called = []
    def calculate(files, q_files, spec, comparison, market, **options):
        period = options['period']
        called.append((period, files[0].name, comparison.name, options['use_reference_impacts']))
        values = (10000, 90000, 10) if period == '202601' else (900000, 100000, 20)
        audit = pd.DataFrame({'工厂': ['LY'], '修行后原料': ['39000128'], '产品族': ['WOW'],
                              '是否纳入综合影响': ['是'], '原料采购单价影响': [values[2]], '综合影响': [values[2]]})
        result = {'period': period, 'out_name': period+'.xlsx', 'out_bytes': b'output', 'material_spec_profile': {}}
        for name in ['leg', 'bre', 'other', 'special']:
            result[name+'_audit'] = audit if name == 'leg' else pd.DataFrame()
            result[name+'_records'] = [{'plant': 'LY', 'month_part_rows': [{'鲜冻': '冻品', '数量': values[0]}, {'鲜冻': '鲜品', '数量': values[1]}]}] if name == 'leg' else []
        return result
    monkeypatch.setattr(app, 'calculate_period', calculate)
    monkeypatch.setattr(app, '_build_spec_amounts', lambda *a, **kw: ({}, {}))
    result = app.calculate_batch(files, [baseline], None, comparisons)
    assert [row[0] for row in called] == ['202601', '202602']
    assert all(not row[3] for row in called)
    assert result['cumulative']['综合影响'].iloc[0] == 30
    ratios = result['ratios']
    assert ratios.loc[ratios['工厂'] == 'LY', '冻品占比'].iloc[0] == pytest.approx(910/1100)
    assert result['archive']


def test_special_missing_one_material_does_not_drop_whole_factory():
    app = fresh_app()
    rows = []
    for material in ['39001001', '39001002']:
        base = {'修行后原料': material, '产品族': material, '使用半成品规格': '自修形', '半成品入库量': 100.,
                '修形前原料综合耗用单价': 10., '修形利用率': 3., '损耗率': 4.,
                '半成品原料成本': 17., '半成品修形人工成本': 2., '半成品总成本': 19.}
        rows += [{**base, '行类型': '1月实际单价', '影响口径': ''},
                 {**base, '行类型': '对半成品成本的影响', '影响口径': '总成本'}]
    rec = {'plant': 'LY', 'month_tsc_rows': rows, 'q_tsc_rows': [], 'code_to_spec': {},
           'month_part_rows': [], 'q_part_rows': [],
           'market_impact_map': {'39001001': {'market_total_impact': 5.}},
           'calculation_kind_map': {'39001001': '胸肉', '39001002': '胸肉'}}
    audit = app.build_audit_detail([rec], '1', 'Q4', '特殊')
    assert len(audit) == 2
    assert audit.loc[audit['修行后原料'] == '39001001', '是否纳入综合影响'].iloc[0] == '是'
    # 模拟一条确实无法重建的物料；汇总应忽略它，而不是让整表失效。
    missing_mask = audit['修行后原料'] == '39001002'
    audit.loc[missing_mask, '是否纳入综合影响'] = '否'
    audit.loc[missing_mask, '未纳入原因'] = '实际行不足，无法重建成本影响'
    summary = app.build_special_product_family_summary(audit, '1', 'Q4')
    assert '39001002' in summary['产品族'].values
    assert summary.loc[summary['产品族'] == '合计', '综合影响'].iloc[0] == pytest.approx(
        audit.loc[audit['是否纳入综合影响'] == '是', '综合影响'].sum()
    )
    assert summary.loc[summary['产品族'] == '39001002', '数据状态'].iloc[0].startswith('已忽略：')


def test_missing_baseline_ratio_is_not_claimed_as_improvement():
    app = fresh_app()
    assert app._diff_ratio(1., None) is None
    assert app._diff_ratio(0., 0.) == 0.
    assert app._diff_ratio(.25, .4) == pytest.approx(-.15)


def test_both_apps_match_monthly_market_prices_and_reject_alias_duplicates():
    import app as cost
    fresh = fresh_app()
    frame = pd.DataFrame({'年月': [2601, 2602], '工厂': ['LY', 'LY'], '分类': ['胸肉', '胸肉'],
                          '适用范围': ['普通', '普通'], '基期行情价': [7., 7.], '当前行情价': [10., 20.]})
    source = upload('prices.xlsx', {'行情价覆盖': frame})
    prices = cost._load_market_price_map(source, '202602', True)
    assert cost._market_price_pair(prices, 'LY', '胸肉') == (7., 20.)
    prices = fresh._load_market_price_profile(source, '202601', True)
    assert prices['lookup'][('LY', '胸肉', '普通')]['current_pre'] == 10.
    duplicate = pd.concat([frame.iloc[:1], frame.iloc[:1]], ignore_index=True)
    duplicate.loc[1, '工厂'] = '辽阳'
    source = upload('prices.xlsx', {'行情价覆盖': duplicate})
    with pytest.raises(ValueError, match='重复'):
        fresh._load_market_price_profile(source, '202601', True)
    with pytest.raises(ValueError, match='重复'):
        cost._load_market_price_map(source, '202601', True)
