import importlib.util
import io
import os
import unittest
from pathlib import Path

import pandas as pd
from openpyxl import Workbook


ROOT = Path(__file__).resolve().parents[1]
MODULE_PATH = next(path for path in ROOT.glob("app_*.py") if path.name != "app.py")

os.environ["FRESH_FROZEN_SKIP_UI"] = "1"
SPEC = importlib.util.spec_from_file_location("fresh_frozen_app_under_test", MODULE_PATH)
APP = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(APP)


class FreshFrozenExportHelperTests(unittest.TestCase):
    def test_current_quarter_cost_survives_missing_baseline_part_detail(self):
        mat = "39000441"
        month_actual = {"修行后原料": mat, "行类型": "Q3实际单价", "半成品入库量": 15,
                        "使用半成品规格": "鸡去皮修型腿排/77-87g"}
        baseline_actual = {"修行后原料": mat, "行类型": "Q4实际单价", "半成品入库量": 10}
        total = {"修行后原料": mat, "行类型": "对半成品成本的影响", "影响口径": "总成本",
                 "修形前原料综合耗用单价": -2, "修形利用率": 1, "损耗率": 0,
                 "半成品修形人工成本": 1, "半成品总成本": 0, "半成品入库量": 15}
        record = {
            "plant": "BB2", "q_label": "Q4", "month_tsc_rows": [month_actual, total],
            "q_tsc_rows": [baseline_actual], "month_part_rows": [{"修行后原料": mat}],
            "q_part_rows": [], "allowed_mats": {mat}, "market_impact_map": {},
            "fallback_actual_map": {}, "calculation_kind_map": {}, "product_family_map": {},
            "month_total_impact_map": {mat: total},
        }

        APP._validate_part_material_coverage([record], "Q4", "腿肉")
        audit = APP.build_audit_detail([record], "26Q3", "Q4", "腿肉")

        self.assertEqual(record["allowed_mats"], {mat})
        self.assertEqual(audit["修行后原料"].tolist(), [mat])
        self.assertEqual(audit["是否纳入综合影响"].tolist(), ["是"])
        self.assertEqual(audit["26Q3月产量"].tolist(), [15.0])

    def test_zero_cost_impact_keeps_valid_market_gap(self):
        impact = {key: 0.0 for key in APP.TOTAL_IMPACT_METRIC_KEYS}
        market = {"39000441": {"market_unit_impact": -1.25}}

        self.assertAlmostEqual(
            APP._calc_market_gap("腿肉", 0.0, market, "39000441", 15.0, 0.0, impact),
            -18.75,
        )
        self.assertEqual(
            APP._calc_market_gap("腿肉", 0.0, market, "39000441", 15.0, 0.0,
                                 {**impact, "新增无基期": True}),
            0.0,
        )

    def test_quarter_current_actual_row_is_selected_before_25_year_baseline(self):
        md = {
            "25年实际单价": [{"行类型": "25年实际单价", "综合单价": 25.0}],
            "Q3实际单价": [{"行类型": "Q3实际单价", "综合单价": 3.0}],
        }
        qd = {"Q4实际单价": [{"行类型": "Q4实际单价", "综合单价": 4.0}]}
        current, previous = APP.select_actual_rows(md, qd, "Q4")
        material, _, _ = APP.select_material_rows(md, qd, "Q4")
        self.assertEqual(current["综合单价"], 3.0)
        self.assertEqual(material["综合单价"], 3.0)
        self.assertEqual(previous["综合单价"], 4.0)
        self.assertTrue(APP._has_month_actual_rows(md["Q3实际单价"]))

    def test_leg_factory_ratios_exclude_80g_from_month_and_baseline_denominators(self):
        headers = ["无规格", "110G", "120g以上", "120-170g", "170-220"]
        month = {"BB2": {"80g": 100.0, "无规格": 20.0, "120g以上": 30.0, "120-170g": 40.0, "170-220": 10.0}}
        baseline = {"BB2": {"80g": 50.0, "无规格": 10.0, "120g以上": 20.0, "120-170g": 30.0, "170-220": 40.0}}

        month_ratios, baseline_ratios = APP._leg_ratio_maps(month, baseline, headers)

        self.assertAlmostEqual(month_ratios["BB2"]["无规格"], 20 / 100)
        self.assertAlmostEqual(baseline_ratios["BB2"]["无规格"], 10 / 100)
        self.assertAlmostEqual(sum(baseline_ratios["BB2"][h] for h in headers), 1.0)

    def test_leg_factory_ratios_keep_visible_total_at_100_when_source_has_unlisted_bucket(self):
        headers = ["无规格", "110G", "120g以上", "120-170g", "170-220"]
        baseline = {
            "BB2": {
                "80g": 1304.3077,
                "无规格": 80.587,
                "110G": 618.377,
                "120g以上": 5090.851,
                "120-170g": 2995.8145,
                "170-220": 2292.326,
                # A source-only bucket must not dilute the displayed ratios.
                "150g以上": 4.0,
            }
        }

        _, ratios = APP._leg_ratio_maps(baseline, baseline, headers)

        visible_total = 80.587 + 618.377 + 5090.851 + 2995.8145 + 2292.326
        denominator = visible_total + 4.0
        self.assertAlmostEqual(sum(ratios["BB2"][h] for h in headers), visible_total / denominator)
        self.assertAlmostEqual(ratios["BB2"]["无规格"], 80.587 / denominator)
        self.assertAlmostEqual(ratios["BB2"]["合计"], visible_total / denominator)

    def _factory_material_workbook(self, *, include_exact_summary=True, invalid_cell=None):
        buf = io.BytesIO()
        wb = Workbook()
        factory_ws = wb.active
        factory_ws.title = "BB09汇总"
        for coord, value in {
            "C21": 999.0,
            "D21": 999.0,
            "E21": 999.0,
            "I21": 999.0,
            "J21": 999.0,
        }.items():
            factory_ws[coord] = value
        if include_exact_summary:
            ws = wb.create_sheet("汇总")
            for coord, value in {
                "C21": 146.3898490478373,
                "D21": -354.42436693905614,
                "E21": 13.012492552013335,
                "I21": 279.9600030468097,
                "J21": -150.7819150511952,
            }.items():
                ws[coord] = value
            if invalid_cell:
                ws[invalid_cell] = None
        detail = wb.create_sheet("BB09")
        detail.append(["物料号", "原料号", "原料描述", "实际数量"])
        detail.append(["39000102", "31000011", "鸡带皮上腿肉/120g/鲜品", 1200.0])
        detail.append([None, "31001357", "鸡去皮大胸/200-300g/冻品", 300.0])
        wb.save(buf)
        buf.seek(0)
        return buf

    def test_factory_material_profile_uses_exact_summary_sheet_and_new_cells(self):
        profile = APP._load_factory_material_comparison_profile(self._factory_material_workbook())

        self.assertEqual(profile["sheet_name"], "汇总")
        self.assertAlmostEqual(profile["raw_quantity_impact"], 146.3898490478373)
        self.assertAlmostEqual(profile["palm_quantity_impact"], -354.42436693905614)
        self.assertAlmostEqual(profile["non_palm_quantity_impact"], 13.012492552013335)
        self.assertAlmostEqual(profile["palm_purchase_performance"], 279.9600030468097)
        self.assertAlmostEqual(profile["non_palm_purchase_performance"], -150.7819150511952)
        rows = profile["part_rows_by_plant"]["BB1"]
        self.assertEqual([row["修行后原料"] for row in rows], ["39000102", "39000102"])
        self.assertEqual([row["数量"] for row in rows], [1200.0, 300.0])
        self.assertEqual([row["鲜冻"] for row in rows], ["鲜品", "冻品"])

    def test_factory_material_profile_requires_exact_summary_sheet(self):
        with self.assertRaisesRegex(ValueError, "名称完全等于.*汇总"):
            APP._load_factory_material_comparison_profile(
                self._factory_material_workbook(include_exact_summary=False)
            )

    def test_factory_material_profile_rejects_missing_required_value(self):
        with self.assertRaisesRegex(ValueError, "汇总!D21"):
            APP._load_factory_material_comparison_profile(
                self._factory_material_workbook(invalid_cell="D21")
            )

    def test_sheet1_matches_latest_twelve_row_layout(self):
        def summary(purchase, utilization, loss, labor, market):
            return pd.DataFrame(
                [
                    {
                        "工厂": "合计",
                        "扣除行情后采购绩效": purchase,
                        "修形利用率影响": utilization,
                        "损耗率影响": loss,
                        "修形人工成本影响": labor,
                        "行情影响": market,
                    }
                ]
            )

        profile = APP._load_factory_material_comparison_profile(self._factory_material_workbook())
        overview = APP.build_overview_sheet_df(
            [
                ("腿肉", summary(10, 20, 30, 40, 7)),
                ("胸肉", summary(-2, 3, 4, 5, 11)),
                ("其他原料", summary(1, 2, 3, 4, 13)),
            ],
            factory_material_profile=profile,
        )
        wb = Workbook()
        ws = wb.active
        ws.title = "Sheet1"

        APP._fill_overview_sheet(ws, overview, "6", "Q4", "Q4")

        self.assertEqual(ws["A1"].value, "系统成本的综合影响（6月VS25年Q4）")
        self.assertEqual(ws["I1"].value, "正数是增加，负数是节约")
        self.assertEqual(str(next(iter(ws.merged_cells.ranges))), "A1:F1")
        self.assertEqual([ws[f"A{row}"].value for row in range(3, 6)], ["腿肉", "胸肉", "其他原料"])
        self.assertEqual([ws[f"A{row}"].value for row in range(8, 11)], ["原料", "棕榈油", "辅料（不含棕榈）"])
        self.assertAlmostEqual(ws["C8"].value, 146.3898490478373)
        self.assertAlmostEqual(ws["B9"].value, 279.9600030468097)
        self.assertAlmostEqual(ws["C9"].value, -354.42436693905614)
        self.assertAlmostEqual(ws["B10"].value, -150.7819150511952)
        self.assertAlmostEqual(ws["C10"].value, 13.012492552013335)
        self.assertAlmostEqual(ws["F11"].value, -65.84393739159195)
        self.assertAlmostEqual(ws["F12"].value, 54.156062656409006)
        self.assertEqual(ws["G3"].value, 7)
        self.assertEqual(ws["G4"].value, 11)
        self.assertEqual(ws["H4"].value, 26)

    def _market_source_workbook(self, sheet_name: str, total_impact: float):
        buf = io.BytesIO()
        wb = Workbook()
        ws = wb.active
        ws.title = sheet_name
        ws.append([""] * 14 + ["\u4fee\u5f62\u540e\u6210\u672c", "", "", "", "", "\u884c\u60c5\u4ef7", "\u884c\u60c5\u4ef7"])
        ws.append(
            [
                "\u4ea7\u54c1\u65cf",
                "\u4fee\u884c\u540e\u539f\u6599",
                "\u4f7f\u7528\u534a\u6210\u54c1\u89c4\u683c",
                "\u884c\u7c7b\u578b",
                "\u5f71\u54cd\u53e3\u5f84",
                "\u7efc\u5408\u5355\u4ef7",
                "\u4fee\u5f62\u524d\u539f\u6599\u7efc\u5408\u8017\u7528\u5355\u4ef7",
                "\u4fee\u5f62\u5229\u7528\u7387",
                "\u635f\u8017\u7387",
                "\u534a\u6210\u54c1\u539f\u6599\u6210\u672c",
                "\u534a\u6210\u54c1\u4fee\u5f62\u4eba\u5de5\u6210\u672c",
                "\u534a\u6210\u54c1\u603b\u6210\u672c",
                "\u534a\u6210\u54c1\u5165\u5e93\u91cf",
                "BOM",
                "BOM\u5360\u6bd4",
                "\u57fa\u671f\u884c\u60c5\u4ef7",
                "\u5f53\u524d\u884c\u60c5\u4ef7",
            ]
        )
        ws.append([""] * 17)
        ws.append([""] * 17)
        ws.append(["A", "39000181", "\u89c4\u683c", "4\u6708\u5b9e\u9645\u5355\u4ef7", "", 10, 10, 0.6, 0.05, 12, 1, 13, 4, "", "", 9, 10])
        ws.append(["", "39000181", "", "25\u5e74Q4\u5b9e\u9645\u5355\u4ef7", "", 9, 9, 0.6, 0.05, 11, 1, 12, "", "", "", 9, 10])
        ws.append(["", "39000181", "", "4\u6708\u89c4\u683c\u5360\u6bd4", "", "", "", "", "", "", "", "", "", "", "", "", ""])
        ws.append(["", "39000181", "", "\u89c4\u683c\u5360\u6bd4", "", "", "", "", "", "", "", "", "", "", "", "", ""])
        ws.append(["", "39000181", "", "\u5dee\u5f02", "", "", "", "", "", "", "", "", "", "", "", "", ""])
        ws.append(["", "39000181", "", "\u5bf9\u534a\u6210\u54c1\u6210\u672c\u7684\u5f71\u54cd", "\u5355\u4f4d\u6210\u672c", "", 1, 0, 0, 1, 0, 1, "", "", "", "", ""])
        ws.append(["", "39000181", "", "\u5bf9\u534a\u6210\u54c1\u6210\u672c\u7684\u5f71\u54cd", "\u603b\u6210\u672c", "", total_impact, 0, 0, total_impact, 0, total_impact, "", "", "", "", ""])
        wb.save(buf)
        buf.seek(0)
        return buf

    def test_leg_and_breast_market_maps_are_extracted_from_month_source(self):
        for kind, sheet_name in [
            ("\u817f\u8089", "\u817f\u8089\u884c\u60c5-\u8f83\u5b63\u5ea6"),
            ("\u80f8\u8089", "\u80f8\u8089\u884c\u60c5-\u8f83\u5b63\u5ea6"),
        ]:
            with self.subTest(kind=kind):
                month_source = self._market_source_workbook(sheet_name, 11.0)
                q_source = self._market_source_workbook(sheet_name, 99.0)

                market_map = APP._extract_kind_market_impact_map(kind, month_source, q_source)

                self.assertEqual(market_map["39000181"]["market_total_impact"], 11.0)

    def test_other_market_map_still_uses_quarter_source(self):
        month_source = self._market_source_workbook("\u5176\u4ed6\u884c\u60c5", 11.0)
        q_source = self._market_source_workbook("\u5176\u4ed6\u884c\u60c5", 99.0)

        market_map = APP._extract_kind_market_impact_map("\u5176\u4ed6", month_source, q_source)

        self.assertEqual(market_map["39000181"]["market_total_impact"], 99.0)

    def test_special_market_map_uses_exact_month_sheet(self):
        month_source = self._market_source_workbook("\u7279\u6b8a\u884c\u60c5-\u8f83\u5b63\u5ea6", 12.0)
        q_source = self._market_source_workbook("\u7279\u6b8a\u884c\u60c5-\u8f83\u5b63\u5ea6", 99.0)

        market_map = APP._extract_kind_market_impact_map("\u7279\u6b8a", month_source, q_source)

        self.assertEqual(market_map["39000181"]["market_total_impact"], 12.0)

    def test_special_uses_precomputed_market_total_and_keeps_zero_q_quantity(self):
        current = {
            "\u4ea7\u54c1\u65cf": "\u4e1c\u65b9\u7504\u9009\u9e21\u6392",
            "\u4fee\u884c\u540e\u539f\u6599": "39001131",
            "\u4f7f\u7528\u534a\u6210\u54c1\u89c4\u683c": "spec",
            "\u884c\u7c7b\u578b": "6\u6708\u5b9e\u9645\u5355\u4ef7",
            "\u5f71\u54cd\u53e3\u5f84": "",
            "\u534a\u6210\u54c1\u5165\u5e93\u91cf": 10.0,
        }
        total = {
            **current,
            "\u884c\u7c7b\u578b": "\u5bf9\u534a\u6210\u54c1\u6210\u672c\u7684\u5f71\u54cd",
            "\u5f71\u54cd\u53e3\u5f84": "\u603b\u6210\u672c",
            "\u4fee\u5f62\u524d\u539f\u6599\u7efc\u5408\u8017\u7528\u5355\u4ef7": 50.0,
            "\u4fee\u5f62\u5229\u7528\u7387": 2.0,
            "\u635f\u8017\u7387": -1.0,
            "\u534a\u6210\u54c1\u4fee\u5f62\u4eba\u5de5\u6210\u672c": 3.0,
            "\u534a\u6210\u54c1\u603b\u6210\u672c": 54.0,
        }
        records = [
            {
                "plant": "BB2",
                "month_tsc_rows": [current, total],
                "q_tsc_rows": [],
                "month_part_rows": [{"修行后原料": "39001131"}],
                "q_part_rows": [],
                "allowed_mats": None,
                "q_label": "Q4",
                "market_impact_map": {
                    "39001131": {"market_unit_impact": 99.0, "market_total_impact": 12.0}
                },
                "fallback_actual_map": {},
                "product_family_map": {"39001131": "\u4e1c\u65b9\u7504\u9009\u9e21\u6392"},
            }
        ]

        self.assertTrue(APP._is_complete_special_record(records[0], "Q4"))
        audit = APP.build_audit_detail(records, "6", "Q4", "\u7279\u6b8a")

        self.assertEqual(audit.iloc[0]["Q4\u6708\u5747\u4ea7\u91cf"], 0.0)
        self.assertEqual(audit.iloc[0]["\u884c\u60c5\u5f71\u54cd"], 12.0)
        self.assertEqual(audit.iloc[0]["\u7efc\u5408\u5f71\u54cd"], 42.0)

    def test_special_summary_groups_by_product_family(self):
        audit = pd.DataFrame(
            [
                {
                    "\u5de5\u5382": "BB2",
                    "\u4fee\u884c\u540e\u539f\u6599": "39001131",
                    "\u4ea7\u54c1\u65cf": "\u4e1c\u65b9\u7504\u9009\u9e21\u6392",
                    "\u662f\u5426\u7eb3\u5165\u7efc\u5408\u5f71\u54cd": "\u662f",
                    "\u539f\u6599\u91c7\u8d2d\u5355\u4ef7\u5f71\u54cd": 100.0,
                    "\u884c\u60c5\u5dee\u5f02": 80.0,
                    "\u6263\u9664\u884c\u60c5\u540e\u91c7\u8d2d\u7ee9\u6548": 20.0,
                    "\u4fee\u5f62\u5229\u7528\u7387\u5f71\u54cd": 2.0,
                    "\u635f\u8017\u7387\u5f71\u54cd": -1.0,
                    "\u4fee\u5f62\u4eba\u5de5\u6210\u672c\u5f71\u54cd": 3.0,
                    "\u7efc\u5408\u5f71\u54cd": 24.0,
                    "6\u6708\u4ea7\u91cf": 10.0,
                    "Q4\u6708\u5747\u4ea7\u91cf": 0.0,
                },
                {
                    "\u5de5\u5382": "TJ",
                    "\u4fee\u884c\u540e\u539f\u6599": "39000400",
                    "\u4ea7\u54c1\u65cf": "\u5fb7\u514b\u58eb\u9e21\u5757",
                    "\u662f\u5426\u7eb3\u5165\u7efc\u5408\u5f71\u54cd": "\u662f",
                    "\u539f\u6599\u91c7\u8d2d\u5355\u4ef7\u5f71\u54cd": 10.0,
                    "\u884c\u60c5\u5dee\u5f02": 6.0,
                    "\u6263\u9664\u884c\u60c5\u540e\u91c7\u8d2d\u7ee9\u6548": 4.0,
                    "\u4fee\u5f62\u5229\u7528\u7387\u5f71\u54cd": 1.0,
                    "\u635f\u8017\u7387\u5f71\u54cd": 0.0,
                    "\u4fee\u5f62\u4eba\u5de5\u6210\u672c\u5f71\u54cd": 1.0,
                    "\u7efc\u5408\u5f71\u54cd": 6.0,
                    "6\u6708\u4ea7\u91cf": 5.0,
                    "Q4\u6708\u5747\u4ea7\u91cf": 7.0,
                },
            ]
        )

        summary = APP.build_special_product_family_summary(audit, "6", "Q4")

        self.assertEqual(summary.iloc[0]["\u4ea7\u54c1\u65cf"], "\u4e1c\u65b9\u7504\u9009\u9e21\u6392")
        self.assertEqual(summary.iloc[1]["\u4ea7\u54c1\u65cf"], "\u5fb7\u514b\u58eb\u9e21\u5757")
        total = summary[summary["\u4ea7\u54c1\u65cf"] == "\u5408\u8ba1"].iloc[0]
        self.assertEqual(total["\u884c\u60c5\u5dee\u5f02"], 86.0)
        self.assertEqual(total["6\u6708\u4ea7\u91cf"], 15.0)

    def test_special_missing_total_rebuilds_and_missing_market_does_not_exclude(self):
        current = {
            "修行后原料": "39000400", "产品族": "#N/A", "使用半成品规格": "特殊规格",
            "行类型": "8月实际单价", "半成品入库量": 10.0,
            "修形前原料综合耗用单价": 10.0, "修形利用率": 0.6, "损耗率": 0.1,
            "半成品原料成本": 6.0, "半成品修形人工成本": 2.0,
        }
        previous = {
            "修行后原料": "39000400", "产品族": "德克士鸡块", "使用半成品规格": "特殊规格",
            "行类型": "25年实际单价", "半成品入库量": 10.0,
            "修形前原料综合耗用单价": 8.0, "修形利用率": 0.5, "损耗率": 0.1,
            "半成品原料成本": 4.0, "半成品修形人工成本": 1.0,
        }
        records = [{
            "plant": "TJ", "month_tsc_rows": [current], "q_tsc_rows": [previous],
            "month_part_rows": [{"修行后原料": "39000400"}],
            "q_part_rows": [{"修行后原料": "39000400"}],
            "market_impact_map": {}, "product_family_map": {"39000400": "#N/A"}, "q_label": "Q4",
        }]
        audit = APP.build_audit_detail(records, "8", "Q4", "特殊")
        self.assertEqual(audit.iloc[0]["是否纳入综合影响"], "是")
        self.assertNotEqual(audit.iloc[0]["产品族"], "#N/A")
        self.assertAlmostEqual(audit.iloc[0]["综合影响"], sum(
            audit.iloc[0][col] for col in ("原料采购单价影响", "修形利用率影响", "损耗率影响", "修形人工成本影响")
        ))

    def test_incomplete_special_record_is_skipped(self):
        records = [
            {
                "plant": "TJ",
                "month_tsc_rows": [
                    {
                        "\u4fee\u884c\u540e\u539f\u6599": "39000400",
                        "\u884c\u7c7b\u578b": "6\u6708\u5b9e\u9645\u5355\u4ef7",
                        "\u534a\u6210\u54c1\u5165\u5e93\u91cf": 10.0,
                    }
                ],
                "market_impact_map": {},
            }
        ]

        self.assertFalse(APP._is_complete_special_record(records[0], "Q4"))

    def test_empty_special_record_is_skipped(self):
        record = {
            "plant": "YZ",
            "month_tsc_rows": [],
            "month_part_rows": [],
            "market_impact_map": {},
            "q_label": "Q4",
        }

        self.assertFalse(APP._is_complete_special_record(record, "Q4"))

    def test_special_record_is_skipped_when_any_positive_material_is_incomplete(self):
        def rows(mat, qty, *, include_total=True):
            current = {
                "修行后原料": mat,
                "行类型": "6月实际单价",
                "半成品入库量": qty,
            }
            if not include_total:
                return [current]
            return [
                current,
                {
                    **current,
                    "行类型": "对半成品成本的影响",
                    "影响口径": "总成本",
                    "修形前原料综合耗用单价": 1.0,
                    "修形利用率": 1.0,
                    "损耗率": 1.0,
                    "半成品修形人工成本": 1.0,
                    "半成品总成本": 4.0,
                },
            ]

        record = {
            "plant": "DL",
            "month_tsc_rows": rows("39000001", 10.0) + rows("39000002", 5.0, include_total=False),
            "month_part_rows": [
                {"修行后原料": "39000001"},
                {"修行后原料": "39000002"},
            ],
            "market_impact_map": {
                "39000001": {"market_total_impact": 2.0},
                "39000002": {"market_total_impact": 1.0},
            },
            "q_label": "Q4",
        }

        self.assertFalse(APP._is_complete_special_record(record, "Q4"))

    def test_special_export_visibility_and_sheet1_exclusion(self):
        month_qty_col = "6\u6708\u4ea7\u91cf"
        q_qty_col = "Q4\u6708\u5747\u4ea7\u91cf"
        standard_summary = pd.DataFrame(
            [
                {
                    "\u5de5\u5382": "\u5408\u8ba1",
                    "\u539f\u6599\u91c7\u8d2d\u5355\u4ef7\u5f71\u54cd": 0.0,
                    "\u884c\u60c5\u5f71\u54cd": 0.0,
                    "\u6263\u9664\u884c\u60c5\u540e\u91c7\u8d2d\u7ee9\u6548": 0.0,
                    "\u4fee\u5f62\u5229\u7528\u7387\u5f71\u54cd": 0.0,
                    "\u635f\u8017\u7387\u5f71\u54cd": 0.0,
                    "\u4fee\u5f62\u4eba\u5de5\u6210\u672c\u5f71\u54cd": 0.0,
                    "\u7efc\u5408\u5f71\u54cd": 0.0,
                    month_qty_col: 0.0,
                    q_qty_col: 0.0,
                }
            ]
        )
        special_summary = pd.DataFrame(
            [
                {
                    "\u4ea7\u54c1\u65cf": "\u5408\u8ba1",
                    "\u539f\u6599\u91c7\u8d2d\u5355\u4ef7\u5f71\u54cd": 999.0,
                    "\u884c\u60c5\u5dee\u5f02": 800.0,
                    "\u6263\u9664\u884c\u60c5\u540e\u91c7\u8d2d\u7ee9\u6548": 199.0,
                    "\u4fee\u5f62\u5229\u7528\u7387\u5f71\u54cd": 0.0,
                    "\u635f\u8017\u7387\u5f71\u54cd": 0.0,
                    "\u4fee\u5f62\u4eba\u5de5\u6210\u672c\u5f71\u54cd": 0.0,
                    "\u7efc\u5408\u5f71\u54cd": 199.0,
                    month_qty_col: 10.0,
                    q_qty_col: 0.0,
                }
            ]
        )
        ratio = pd.DataFrame(columns=["\u5de5\u5382", "\u6708\u4efd", "\u51bb\u54c1", "\u9c9c\u54c1", "\u5408\u8ba1"])
        plant = pd.DataFrame(columns=["\u5de5\u5382", "\u6708\u4efd", "\u5408\u8ba1"])
        audit = APP.build_audit_detail([], "6", "Q4", "\u5176\u4ed6")
        special_audit = APP.build_audit_detail([], "6", "Q4", "\u7279\u6b8a").rename(
            columns={"\u884c\u60c5\u5f71\u54cd": "\u884c\u60c5\u5dee\u5f02"}
        )
        output = io.BytesIO()

        APP.export_calculated_workbook(
            output,
            "6",
            "Q4",
            "Q4",
            [],
            [],
            [],
            standard_summary,
            standard_summary,
            standard_summary,
            ratio,
            ratio,
            ratio,
            plant,
            plant,
            plant,
            audit,
            audit,
            audit,
            factory_material_profile={
                "raw_quantity_impact": 0.0,
                "palm_quantity_impact": 0.0,
                "non_palm_quantity_impact": 0.0,
                "palm_purchase_performance": 0.0,
                "non_palm_purchase_performance": 0.0,
            },
            special_records=[],
            special_s1=special_summary,
            special_audit=special_audit,
        )
        output.seek(0)
        from openpyxl import load_workbook

        wb = load_workbook(output, data_only=True)
        self.assertEqual(wb["\u7279\u6b8a"].sheet_state, "visible")
        for name in ("\u7279\u6b8a\u660e\u7ec6", "\u7279\u6b8a\u4ea7\u54c1\u65cf\u6c47\u603b", "\u7279\u6b8a\u6838\u5bf9", "\u7279\u6b8a\u539f\u6599\u660e\u7ec6"):
            self.assertEqual(wb[name].sheet_state, "visible" if name == "特殊核对" else "hidden")
        self.assertEqual(wb["Sheet1"]["F12"].value, 0.0)

    def test_baseline_actual_rows_prefer_quarter_label_over_25_year_rows(self):
        md = {
            "25\u5e74\u5b9e\u9645\u4ef7\u683c": [{"\u884c\u7c7b\u578b": "25\u5e74\u5b9e\u9645\u4ef7\u683c", "\u7efc\u5408\u5355\u4ef7": 25.0}],
            "25Q4\u5b9e\u9645\u4ef7\u683c": [{"\u884c\u7c7b\u578b": "25Q4\u5b9e\u9645\u4ef7\u683c", "\u7efc\u5408\u5355\u4ef7": 4.0}],
        }
        _, previous = APP.select_actual_rows(md, {}, "Q4")
        _, qrow, _ = APP.select_material_rows(md, {}, "Q4")

        self.assertEqual(previous["\u7efc\u5408\u5355\u4ef7"], 4.0)
        self.assertEqual(qrow["\u7efc\u5408\u5355\u4ef7"], 4.0)

    def test_baseline_actual_rows_prefer_25q_unit_price_over_25_year_rows(self):
        md = {
            "25\u5e74\u5b9e\u9645\u5355\u4ef7": [{"\u884c\u7c7b\u578b": "25\u5e74\u5b9e\u9645\u5355\u4ef7", "\u7efc\u5408\u5355\u4ef7": 25.0}],
            "25Q4\u5b9e\u9645\u5355\u4ef7": [{"\u884c\u7c7b\u578b": "25Q4\u5b9e\u9645\u5355\u4ef7", "\u7efc\u5408\u5355\u4ef7": 4.0}],
        }
        _, previous = APP.select_actual_rows(md, {}, "Q4")
        _, qrow, _ = APP.select_material_rows(md, {}, "Q4")

        self.assertEqual(previous["\u7efc\u5408\u5355\u4ef7"], 4.0)
        self.assertEqual(qrow["\u7efc\u5408\u5355\u4ef7"], 4.0)

    def test_baseline_actual_rows_fall_back_to_any_q_before_25_year(self):
        md = {
            "25\u5e74\u5b9e\u9645\u4ef7\u683c": [{"\u884c\u7c7b\u578b": "25\u5e74\u5b9e\u9645\u4ef7\u683c", "\u7efc\u5408\u5355\u4ef7": 25.0}],
            "Q3\u5b9e\u9645\u4ef7\u683c": [{"\u884c\u7c7b\u578b": "Q3\u5b9e\u9645\u4ef7\u683c", "\u7efc\u5408\u5355\u4ef7": 3.0}],
        }
        _, previous = APP.select_actual_rows(md, {}, "Q4")
        _, qrow, _ = APP.select_material_rows(md, {}, "Q4")

        self.assertEqual(previous["\u7efc\u5408\u5355\u4ef7"], 3.0)
        self.assertEqual(qrow["\u7efc\u5408\u5355\u4ef7"], 3.0)

    def test_baseline_actual_rows_fall_back_to_25_year_when_quarter_missing(self):
        md = {
            "25\u5e74\u5b9e\u9645\u5355\u4ef7": [{"\u884c\u7c7b\u578b": "25\u5e74\u5b9e\u9645\u5355\u4ef7", "\u7efc\u5408\u5355\u4ef7": 25.0}],
        }
        _, previous = APP.select_actual_rows(md, {}, "Q4")
        _, qrow, _ = APP.select_material_rows(md, {}, "Q4")

        self.assertEqual(previous["\u7efc\u5408\u5355\u4ef7"], 25.0)
        self.assertEqual(qrow["\u7efc\u5408\u5355\u4ef7"], 25.0)

    def test_baseline_actual_rows_accept_price_and_unit_price_labels_from_quarter_source(self):
        for label in ("Q4\u5b9e\u9645\u4ef7\u683c", "Q4\u5b9e\u9645\u5355\u4ef7"):
            with self.subTest(label=label):
                qd = {
                    "25\u5e74\u5b9e\u9645\u4ef7\u683c": [{"\u884c\u7c7b\u578b": "25\u5e74\u5b9e\u9645\u4ef7\u683c", "\u7efc\u5408\u5355\u4ef7": 25.0}],
                    label: [{"\u884c\u7c7b\u578b": label, "\u7efc\u5408\u5355\u4ef7": 4.0}],
                }
                _, previous = APP.select_actual_rows({}, qd, "Q4")
                _, qrow, _ = APP.select_material_rows({}, qd, "Q4")

                self.assertEqual(previous["\u7efc\u5408\u5355\u4ef7"], 4.0)
                self.assertEqual(qrow["\u7efc\u5408\u5355\u4ef7"], 4.0)

    def test_ordered_actual_rows_uses_same_baseline_priority(self):
        rows = [
            {"\u884c\u7c7b\u578b": "4\u6708\u5b9e\u9645\u5355\u4ef7", "\u7efc\u5408\u5355\u4ef7": 10.0},
            {"\u884c\u7c7b\u578b": "25\u5e74\u5b9e\u9645\u4ef7\u683c", "\u7efc\u5408\u5355\u4ef7": 25.0},
            {"\u884c\u7c7b\u578b": "25Q4\u5b9e\u9645\u4ef7\u683c", "\u7efc\u5408\u5355\u4ef7": 4.0},
        ]

        current, previous = APP._ordered_actual_rows(rows, "Q4")

        self.assertEqual(current["\u7efc\u5408\u5355\u4ef7"], 10.0)
        self.assertEqual(previous["\u7efc\u5408\u5355\u4ef7"], 4.0)

    def test_leg_and_breast_market_sheet_names_must_match_exact_quarter_compare_sheet(self):
        self.assertEqual(
            APP._pick_market_sheet_name(
                ["\u817f\u8089\u884c\u60c5", "\u817f\u8089\u884c\u60c5-\u5b63\u5ea6"],
                "\u817f\u8089",
            ),
            None,
        )
        self.assertEqual(
            APP._pick_market_sheet_name(
                ["\u80f8\u8089\u884c\u60c5", "\u80f8\u8089\u884c\u60c5-\u5b63\u5ea6"],
                "\u80f8\u8089",
            ),
            None,
        )
        self.assertEqual(
            APP._pick_market_sheet_name(["\u817f\u8089\u884c\u60c5-\u8f83\u5b63\u5ea6"], "\u817f\u8089"),
            "\u817f\u8089\u884c\u60c5-\u8f83\u5b63\u5ea6",
        )

    def test_leg_and_breast_detail_exports_frontload_market_impact(self):
        detail = pd.DataFrame(
            [
                {
                    "\u5de5\u5382": "BB2",
                    "\u4ea7\u54c1\u65cf": "\u7c73\u6751\u817f\u8089\u5757",
                    "\u4f7f\u7528\u534a\u6210\u54c1\u89c4\u683c": "\u9e21\u53bb\u76ae\u817f\u8089\u5757/7-15g/\u81ea\u4fee\u5f62",
                    "4\u6708\u4ea7\u91cf": 295.532,
                    "Q4\u6708\u5747\u4ea7\u91cf": 992.368,
                    "\u539f\u6599\u91c7\u8d2d\u5355\u4ef7\u5f71\u54cd": -142.102892472746,
                    "\u4fee\u5f62\u5229\u7528\u7387\u5f71\u54cd": -2.055105745941991,
                    "\u635f\u8017\u7387\u5f71\u54cd": -0.03307565489866227,
                    "\u534a\u6210\u54c1\u539f\u6599\u6210\u672c": -144.1910738735866,
                    "\u4fee\u5f62\u4eba\u5de5\u6210\u672c\u5f71\u54cd": -3.792534525539016,
                    "\u534a\u6210\u54c1\u603b\u6210\u672c": -147.9836083991257,
                    "\u884c\u60c5\u5f71\u54cd": -160.0262507645254,
                    "\u7efc\u5408\u5f71\u54cd": 12.04264236539977,
                }
            ]
        )

        for kind in ("\u817f\u8089", "\u80f8\u8089"):
            with self.subTest(kind=kind):
                out = APP._prepare_detail_export_df(detail, "Q4", "Q4", "\u884c\u60c5\u5f71\u54cd", kind)

                self.assertEqual(list(out.columns)[5], "\u884c\u60c5\u5f71\u54cd")
                self.assertNotIn("\u539f\u6599\u91c7\u8d2d\u5355\u4ef7\u5f71\u54cd", out.columns)
                self.assertEqual(list(out.columns).count("\u884c\u60c5\u5f71\u54cd"), 1)
                self.assertAlmostEqual(out.iloc[0, 5], -160.0262507645254)
                self.assertAlmostEqual(out.iloc[0]["\u534a\u6210\u54c1\u603b\u6210\u672c"], -160.0262507645254)

    def test_breast_detail_export_uses_market_difference_for_total_cost_display(self):
        detail = pd.DataFrame(
            [
                {
                    "\u5de5\u5382": "BB2",
                    "\u4ea7\u54c1\u65cf": "\u4e1c\u65b9\u7504\u9009\u9e21\u6392",
                    "\u4f7f\u7528\u534a\u6210\u54c1\u89c4\u683c": "\u9e21\u5f00\u7247\u5927\u80f8/65-78g/\u81ea\u4fee\u5f62",
                    "4\u6708\u4ea7\u91cf": 487.01,
                    "Q4\u6708\u5747\u4ea7\u91cf": 258.07,
                    "\u539f\u6599\u91c7\u8d2d\u5355\u4ef7\u5f71\u54cd": 522.462019213437,
                    "\u4fee\u5f62\u5229\u7528\u7387\u5f71\u54cd": 108.338723671265,
                    "\u635f\u8017\u7387\u5f71\u54cd": -74.2096212803364,
                    "\u534a\u6210\u54c1\u539f\u6599\u6210\u672c": 556.591121604366,
                    "\u4fee\u5f62\u4eba\u5de5\u6210\u672c\u5f71\u54cd": 36.0661343685807,
                    "\u534a\u6210\u54c1\u603b\u6210\u672c": 592.657255972947,
                    "\u884c\u60c5\u5dee\u5f02": 421.750260152972,
                    "\u7efc\u5408\u5f71\u54cd": 170.906995819975,
                }
            ]
        )

        out = APP._prepare_detail_export_df(detail, "Q4", "Q4", "\u884c\u60c5\u5dee\u5f02", "\u80f8\u8089")

        self.assertEqual(list(out.columns)[5], "\u884c\u60c5\u5dee\u5f02")
        self.assertAlmostEqual(out.iloc[0, 5], 421.750260152972)
        self.assertAlmostEqual(out.iloc[0]["\u534a\u6210\u54c1\u603b\u6210\u672c"], 421.750260152972)
        self.assertAlmostEqual(detail.iloc[0]["\u534a\u6210\u54c1\u603b\u6210\u672c"], 592.657255972947)

    def test_other_detail_export_keeps_purchase_impact_front_column(self):
        detail = pd.DataFrame(
            [
                {
                    "\u5de5\u5382": "BB2",
                    "\u4ea7\u54c1\u65cf": "\u5176\u4ed6",
                    "\u4f7f\u7528\u534a\u6210\u54c1\u89c4\u683c": "\u89c4\u683c",
                    "4\u6708\u4ea7\u91cf": 10,
                    "Q4\u6708\u5747\u4ea7\u91cf": 20,
                    "\u539f\u6599\u91c7\u8d2d\u5355\u4ef7\u5f71\u54cd": 12.0,
                    "\u534a\u6210\u54c1\u603b\u6210\u672c": 19.0,
                    "\u884c\u60c5\u5f71\u54cd": 7.0,
                    "\u7efc\u5408\u5f71\u54cd": 5.0,
                }
            ]
        )

        out = APP._prepare_detail_export_df(detail, "Q4", "Q4", "\u884c\u60c5\u5f71\u54cd", "\u5176\u4ed6")

        self.assertEqual(list(out.columns)[5], "\u539f\u6599\u91c7\u8d2d\u5355\u4ef7\u5f71\u54cd")
        self.assertEqual(out.iloc[0, 5], 12.0)
        self.assertIn("\u884c\u60c5\u5f71\u54cd", out.columns)
        self.assertAlmostEqual(out.iloc[0]["\u534a\u6210\u54c1\u603b\u6210\u672c"], 7.0)
        self.assertAlmostEqual(detail.iloc[0]["\u534a\u6210\u54c1\u603b\u6210\u672c"], 19.0)

    def test_template_kind_sheets_display_market_impact_in_total_cost_cells(self):
        for kind, market_col in [
            ("\u817f\u8089", "\u884c\u60c5\u5f71\u54cd"),
            ("\u80f8\u8089", "\u884c\u60c5\u5dee\u5f02"),
            ("\u5176\u4ed6", "\u884c\u60c5\u5f71\u54cd"),
        ]:
            with self.subTest(kind=kind):
                detail = pd.DataFrame(
                    [
                        {
                            "\u5de5\u5382": "BB2",
                            "\u4ea7\u54c1\u65cf": "\u4e1c\u65b9\u7504\u9009\u9e21\u6392",
                            "\u4f7f\u7528\u534a\u6210\u54c1\u89c4\u683c": "\u9e21\u5f00\u7247\u5927\u80f8/65-78g/\u81ea\u4fee\u5f62",
                            "4\u6708\u4ea7\u91cf": 487.01,
                            "Q4\u6708\u5747\u4ea7\u91cf": 258.07,
                            "\u539f\u6599\u91c7\u8d2d\u5355\u4ef7\u5f71\u54cd": 522.462019213437,
                            "\u4fee\u5f62\u5229\u7528\u7387\u5f71\u54cd": 108.338723671265,
                            "\u635f\u8017\u7387\u5f71\u54cd": -74.2096212803364,
                            "\u534a\u6210\u54c1\u539f\u6599\u6210\u672c": 556.591121604366,
                            "\u4fee\u5f62\u4eba\u5de5\u6210\u672c\u5f71\u54cd": 36.0661343685807,
                            "\u534a\u6210\u54c1\u603b\u6210\u672c": 592.657255972947,
                            market_col: 421.750260152972,
                            "\u7efc\u5408\u5f71\u54cd": 170.906995819975,
                        }
                    ]
                )
                grouped = pd.DataFrame(
                    [
                        {
                            "\u4ea7\u54c1\u65cf": "\u4e1c\u65b9\u7504\u9009\u9e21\u6392",
                            "\u4f7f\u7528\u534a\u6210\u54c1\u89c4\u683c": "\u9e21\u5f00\u7247\u5927\u80f8/65-78g/\u81ea\u4fee\u5f62",
                            "\u539f\u6599\u91c7\u8d2d\u5355\u4ef7\u5f71\u54cd": 90.0,
                            "\u4fee\u5f62\u5229\u7528\u7387\u5f71\u54cd": 5.0,
                            "\u635f\u8017\u7387\u5f71\u54cd": 4.0,
                            "\u4fee\u5f62\u4eba\u5de5\u6210\u672c\u5f71\u54cd": 3.0,
                            "\u534a\u6210\u54c1\u603b\u6210\u672c": 102.0,
                            market_col: 70.0,
                            "4\u6708\u4ea7\u91cf": 10.0,
                            "Q4\u6708\u5747\u4ea7\u91cf": 20.0,
                        }
                    ]
                )
                summary = pd.DataFrame(
                    [
                        {
                            "\u5de5\u5382": "BB2",
                            "\u539f\u6599\u91c7\u8d2d\u5355\u4ef7\u5f71\u54cd": 90.0,
                            market_col: 70.0,
                            "\u6263\u9664\u884c\u60c5\u540e\u91c7\u8d2d\u7ee9\u6548": 20.0,
                            "\u4fee\u5f62\u5229\u7528\u7387\u5f71\u54cd": 5.0,
                            "\u635f\u8017\u7387\u5f71\u54cd": 4.0,
                            "\u4fee\u5f62\u4eba\u5de5\u6210\u672c\u5f71\u54cd": 3.0,
                            "\u7efc\u5408\u5f71\u54cd": 32.0,
                            "4\u6708\u4ea7\u91cf": 10.0,
                            "Q4\u6708\u5747\u4ea7\u91cf": 20.0,
                        }
                    ]
                )
                ws = Workbook().active
                ws["AZ50"] = "size marker"

                APP._fill_kind_sheet(ws, detail, grouped, summary, "4", "Q4", "Q4", kind)

                self.assertAlmostEqual(ws["K5"].value, 421.750260152972)
                self.assertAlmostEqual(ws["T3"].value, 70.0)
                self.assertAlmostEqual(ws["AC3"].value, 70.0)
                self.assertAlmostEqual(detail.iloc[0]["\u534a\u6210\u54c1\u603b\u6210\u672c"], 592.657255972947)
                self.assertAlmostEqual(grouped.iloc[0]["\u534a\u6210\u54c1\u603b\u6210\u672c"], 102.0)

    def assertCellFloat(self, ws, coord: str, expected: float):
        self.assertIsNotNone(ws[coord].value, coord)
        self.assertAlmostEqual(ws[coord].value, expected, places=6, msg=coord)

    def test_fill_leg_ratio_sheet_preserves_sorting_and_summary_blocks(self):
        part_df = pd.DataFrame(
            [
                {"工厂": "LY", "原料号": "M3", "原料描述": "d3", "数量": 5, "鲜冻": "鲜品", "规格": " 200-300 "},
                {"工厂": "BB2", "原料号": "M1", "原料描述": "d1", "数量": 10, "鲜冻": "冻品", "规格": None},
                {"工厂": "BB1", "原料号": "M2", "原料描述": "d2", "数量": -2, "鲜冻": "鲜品", "规格": "80g"},
            ]
        )
        month_amounts = {
            "BB2": {"鲜品": 30, "冻品": 70},
            "BB1": {"鲜品": 100, "冻品": 0},
            "LY": {"鲜品": 10, "冻品": 10},
            "DL": {"鲜品": 0, "冻品": 0},
            "合计": {"鲜品": 140, "冻品": 80},
        }
        q_amounts = {
            "BB2": {"鲜品": 40, "冻品": 60},
            "BB1": {"鲜品": 50, "冻品": 50},
            "LY": {"鲜品": 5, "冻品": 15},
            "DL": {"鲜品": 20, "冻品": 0},
            "合计": {"鲜品": 115, "冻品": 125},
        }

        ws = Workbook().active
        ws["U200"] = "stale"

        APP._fill_leg_ratio_sheet(ws, part_df, month_amounts, q_amounts, "3", "Q1")

        self.assertEqual(ws["K1"].value, "3月")
        self.assertEqual(ws["K2"].value, "Q1")
        self.assertEqual(ws["B3"].value, "BB2")
        self.assertEqual(ws["C3"].value, "M1")
        self.assertCellFloat(ws, "E3", 10.0)
        self.assertCellFloat(ws, "F3", 10.0)
        self.assertCellFloat(ws, "G3", 10.0)
        self.assertEqual(ws["H3"].value, "冻品")
        self.assertCellFloat(ws, "I3", 10.0)
        self.assertEqual(ws["J3"].value, "")

        self.assertEqual(ws["B4"].value, "BB1")
        self.assertCellFloat(ws, "E4", -2.0)
        self.assertIsNone(ws["F4"].value)
        self.assertIsNone(ws["I4"].value)
        self.assertEqual(ws["J4"].value, "80g")

        self.assertEqual(ws["B5"].value, "LY")
        self.assertEqual(ws["J5"].value, "200-300")

        self.assertEqual(ws["K4"].value, "BB2")
        self.assertCellFloat(ws, "L4", 70.0)
        self.assertCellFloat(ws, "M4", 30.0)
        self.assertCellFloat(ws, "N4", 100.0)
        self.assertEqual(ws["P4"].value, "BB2")
        self.assertCellFloat(ws, "Q4", 0.7)
        self.assertCellFloat(ws, "R4", 0.3)
        self.assertCellFloat(ws, "S4", 1.0)

        self.assertEqual(ws["K16"].value, "BB2")
        self.assertEqual(ws["L16"].value, "3月")
        self.assertCellFloat(ws, "M16", 0.7)
        self.assertCellFloat(ws, "N16", 0.3)
        self.assertCellFloat(ws, "O16", 1.0)
        self.assertEqual(ws["Q15"].value, "BB2")
        self.assertEqual(ws["R15"].value, "3月")
        self.assertCellFloat(ws, "S15", 0.7)
        self.assertCellFloat(ws, "T15", 0.3)
        self.assertCellFloat(ws, "U15", 1.0)
        self.assertIsNone(ws["U200"].value)

    def test_fill_bre_ratio_sheet_preserves_sorting_and_compare_blocks(self):
        part_df = pd.DataFrame(
            [
                {"工厂": "YZ", "原料号": "M5", "原料描述": "d5", "数量": 3, "鲜冻": "鲜品", "规格": "300g"},
                {"工厂": "BB2", "原料号": "M1", "原料描述": "d1", "数量": 10, "鲜冻": "冻品", "规格": None},
                {"工厂": "TJ", "原料号": "M2", "原料描述": "d2", "数量": -2, "鲜冻": "鲜品", "规格": "220-260g"},
            ]
        )
        month_amounts = {
            "BB2": {"鲜品": 30, "冻品": 70},
            "TJ": {"鲜品": 100, "冻品": 0},
            "YZ": {"鲜品": 10, "冻品": 10},
            "合计": {"鲜品": 140, "冻品": 80},
        }
        q_amounts = {
            "BB2": {"鲜品": 40, "冻品": 60},
            "TJ": {"鲜品": 50, "冻品": 50},
            "YZ": {"鲜品": 5, "冻品": 15},
            "合计": {"鲜品": 115, "冻品": 125},
        }

        ws = Workbook().active
        ws["X250"] = "stale"

        APP._fill_bre_ratio_sheet(ws, part_df, month_amounts, q_amounts, "4", "Q2")

        self.assertEqual(ws["B4"].value, "BB2")
        self.assertEqual(ws["C4"].value, "M1")
        self.assertCellFloat(ws, "E4", 10.0)
        self.assertEqual(ws["F4"].value, "冻品")
        self.assertCellFloat(ws, "G4", 10.0)
        self.assertEqual(ws["H4"].value, "")

        self.assertEqual(ws["B5"].value, "TJ")
        self.assertCellFloat(ws, "E5", -2.0)
        self.assertIsNone(ws["G5"].value)
        self.assertEqual(ws["H5"].value, "220-260g")

        self.assertEqual(ws["I4"].value, "BB2")
        self.assertCellFloat(ws, "J4", 70.0)
        self.assertCellFloat(ws, "K4", 30.0)
        self.assertCellFloat(ws, "L4", 100.0)

        self.assertEqual(ws["N4"].value, "BB2")
        self.assertEqual(ws["O4"].value, "4月")
        self.assertCellFloat(ws, "P4", 0.7)
        self.assertCellFloat(ws, "Q4", 0.3)
        self.assertCellFloat(ws, "R4", 1.0)

        self.assertEqual(ws["T4"].value, "BB2")
        self.assertEqual(ws["U4"].value, "4月")
        self.assertCellFloat(ws, "V4", 0.7)
        self.assertCellFloat(ws, "W4", 0.3)
        self.assertCellFloat(ws, "X4", 1.0)
        self.assertIsNone(ws["X250"].value)

    def test_fill_leg_plant_sheet_preserves_amount_and_diff_sections(self):
        month_spec_amounts = {
            "BB2": {"无规格": 2, "120g以上": 7, "120-170g": 43, "170-220": 48},
            "BB1": {"无规格": 21, "120g以上": 79},
            "LY": {"120g以上": 7, "120-170g": 4, "170-220": 89},
            "DL": {"120g以上": 66, "170-220": 34},
        }
        q_spec_amounts = {
            "BB2": {"无规格": 112.382, "110G": 604.517, "120g以上": 5090.851, "120-170g": 2995.8145, "170-220": 2292.326, "200-300": 0.2, "80g": 1304.3077},
            "BB1": {"无规格": 0.1, "110G": 6.54, "120g以上": 390.82, "120-170g": 12.19, "170-220": 13.56, "80g": 1778.68},
            "LY": {"110G": 63.76, "120g以上": 3305.53735},
            "DL": {"110G": 126.14, "120g以上": 733.09},
        }

        ws = Workbook().active
        ws["AD100"] = "stale"

        APP._fill_leg_plant_sheet(ws, month_spec_amounts, q_spec_amounts, "3", "Q1")

        self.assertEqual(ws["L1"].value, "3月")
        self.assertEqual(ws["N1"].value, "Q1")
        self.assertEqual([ws.cell(2, col).value for col in range(3, 9)], ["无规格", "110G", "120g以上", "120-170g", "170-220", "合计"])
        self.assertEqual(ws["B3"].value, "BB2")
        self.assertCellFloat(ws, "C3", 2.0)
        self.assertCellFloat(ws, "H3", 100.0)

        self.assertEqual(ws["J3"].value, "BB2")
        self.assertEqual(ws["K3"].value, "3月")
        self.assertCellFloat(ws, "L3", 0.02)
        self.assertCellFloat(ws, "Q3", 1.0)
        self.assertEqual(ws["K4"].value, "Q1")
        # Baseline ratios use the displayed leg buckets after excluding 80g;
        # the visible total therefore remains 100% even when the source has a
        # non-reporting bucket.
        self.assertAlmostEqual(ws["Q4"].value, 0.9999819756336702)
        self.assertEqual(ws["J12"].value, "DL")
        self.assertEqual(ws["K13"].value, "Q1")
        self.assertCellFloat(ws, "Q13", 1.0)
        self.assertCellFloat(ws, "N14", -0.1931941389383518)
        self.assertCellFloat(ws, "P14", 0.34)
        self.assertCellFloat(ws, "Q14", 0.0)

        self.assertEqual(ws["S15"].value, "合计")
        self.assertEqual(ws["T16"].value, "Q1")
        self.assertAlmostEqual(ws["Z16"].value, 0.9999872998357675)
        self.assertIsNone(ws["AD100"].value)

    def test_leg_headers_are_fixed_and_material_mapping_has_priority(self):
        self.assertEqual(APP._spec_headers_for_export("腿肉", {"headers": {"腿肉": ["150g以上", "200-300"]}}), ["无规格", "110G", "120g以上", "120-170g", "170-220"])
        profile = {"lookup": {"腿肉": {"A": "120g以上"}}}
        resolved = APP._resolve_spec_bucket("腿肉", "A", "120g以上", "鸡带皮上腿肉/110g/鲜品", APP._leg_spec_group, profile)
        self.assertEqual(resolved, "120g以上")
        profile_150 = {"lookup": {"腿肉": {"B": "150g以上"}}}
        self.assertEqual(
            APP._resolve_spec_bucket("腿肉", "B", "150g以上", "鸡带皮上腿肉/120-170g/鲜品", APP._leg_spec_group, profile_150),
            "150g以上",
        )

    def test_leg_reference_amounts_do_not_override_source_quantities(self):
        month = {"BB2": {"无规格": 2}, "LY": {"120g以上": 75}, "合计": {"无规格": 2, "120g以上": 75}}
        profile = {"leg_reference_current_amounts": {"LY": {"120g以上": 24.182, "120-170g": 15.4029, "170-220": 328.6256}}}
        result = APP._apply_leg_reference_amounts([{"plant": "BB2"}, {"plant": "LY"}], month, profile)
        self.assertEqual(result["LY"], month["LY"])
        self.assertAlmostEqual(result["合计"]["无规格"], 2.0)
        self.assertAlmostEqual(result["合计"]["120g以上"], 75.0)

    def test_leg_build_kind_uses_visible_columns_and_baseline_80g_denominator(self):
        records = [{
            "plant": "BB1", "month_tsc_rows": [], "q_tsc_rows": [], "code_to_spec": {},
            "month_part_rows": [{"原料号": "A", "原料描述": "鸡腿肉/120g以上", "数量": 100, "鲜冻": "鲜品"}],
            "q_part_rows": [
                {"原料号": "A", "原料描述": "鸡腿肉/110g", "数量": 20, "鲜冻": "鲜品"},
                {"原料号": "B", "原料描述": "鸡腿肉/120g以上", "数量": 60, "鲜冻": "鲜品"},
                {"原料号": "C", "原料描述": "鸡腿肉/80g", "数量": 20, "鲜冻": "鲜品"},
            ],
        }]
        _, _, plant = APP.build_kind(records, "3", "Q1", "腿肉")
        self.assertEqual(list(plant.columns), ["工厂", "月份", "无规格", "110G", "120g以上", "120-170g", "170-220", "合计"])
        bb1_start = plant.index[plant["工厂"].eq("BB1")][0]
        bb1 = plant.loc[bb1_start:bb1_start + 2]
        self.assertAlmostEqual(bb1.iloc[1]["110G"], 0.25)
        self.assertAlmostEqual(bb1.iloc[1]["120g以上"], 0.75)
        self.assertAlmostEqual(bb1.iloc[1]["合计"], 1.0)
        self.assertEqual(bb1["月份"].tolist(), ["3月", "Q1", "差异"])

    def test_leg_150g_is_in_denominator_but_not_120_170g(self):
        values = {"无规格": 0, "80g": 10, "110G": 0, "120g以上": 0, "150g以上": 4, "120-170g": 6, "170-220": 0, "200-300": 0}
        ratios = APP._ratio_from_amounts(
            {"BB2": values},
            ["无规格", "110G", "120g以上", "120-170g", "170-220"],
            excluded_headers=("80g",),
            include_unlisted_in_denominator=True,
            total_from_visible=True,
        )["BB2"]
        self.assertAlmostEqual(ratios["120-170g"], 6 / 10)
        self.assertAlmostEqual(ratios["合计"], 6 / 10)

    def test_leg_ratio_reconciliation_reports_source_difference_without_override(self):
        frame = pd.DataFrame([
            {"工厂": "合计", "月份": "26年1-8月", "无规格": 0.01, "110G": 0.0, "120g以上": 0.33, "120-170g": 0.2655101117068196, "170-220": 0.39, "合计": 1.0},
            {"工厂": "", "月份": "Q2-Q4", "无规格": 0.0071, "110G": 0.0534, "120g以上": 0.6029, "120-170g": 0.1905020029643853, "170-220": 0.1460, "合计": 1.0},
            {"工厂": "", "月份": "差异", "无规格": 0.0029, "110G": -0.0534, "120g以上": -0.2729, "120-170g": 0.0750081087424343, "170-220": 0.2440, "合计": 0.0},
        ])
        reference = {"120-170g": 0.19088637769674718, "来源": "腿肉分工厂!V15"}
        warnings = APP._leg_ratio_reconciliation_warnings(frame, reference)
        self.assertEqual(len(warnings), 1)
        self.assertIn("保留当前Q源文件重建结果", warnings[0])
        self.assertAlmostEqual(frame.iloc[2]["120-170g"], 0.0750081087424343)

    def test_leg_build_kind_uses_accepted_1_to_8_aggregate_difference_and_labels(self):
        records = [{
            "plant": "BB2", "month_tsc_rows": [], "q_tsc_rows": [], "code_to_spec": {},
            "month_part_rows": [{"原料号": "A", "原料描述": "鸡腿肉/120-170g", "数量": 100, "鲜冻": "鲜品"}],
            "q_part_rows": [{"原料号": "A", "原料描述": "鸡腿肉/120-170g", "数量": 100, "鲜冻": "鲜品"}],
        }]
        _, _, plant = APP.build_kind(records, "26年1-8", "Q2-Q4", "腿肉")
        total_start = plant.index[plant["工厂"].eq("合计")][0]
        total = plant.loc[total_start:total_start + 2]
        self.assertEqual(total["月份"].tolist(), ["26年1-8月", "Q2-Q4", "差异"])
        self.assertAlmostEqual(total.iloc[2]["120-170g"], 0.0)

    def test_fill_bre_plant_sheet_preserves_amount_and_diff_sections(self):
        month_spec_amounts = {
            "BB1": {"120G以上": 3, "300g": 2},
            "BB2": {"无规格": 1},
            "TJ": {"200g": 4},
            "LY": {},
            "YZ": {"220-300": 2},
            "合计": {"无规格": 1, "120G以上": 3, "200g": 4, "220-300": 2, "300g": 2},
        }
        q_spec_amounts = {
            "BB1": {"120G以上": 1, "300g": 4},
            "BB2": {"无规格": 1, "200g": 1},
            "TJ": {"200g": 2},
            "LY": {},
            "YZ": {"220-300": 1},
            "合计": {"无规格": 1, "120G以上": 1, "200g": 3, "220-300": 1, "300g": 4},
        }

        ws = Workbook().active
        ws["AR100"] = "stale"

        APP._fill_bre_plant_sheet(ws, month_spec_amounts, q_spec_amounts, "4", "Q2")

        self.assertEqual(ws["B3"].value, "BB1")
        self.assertIsNone(ws["C3"].value)
        self.assertCellFloat(ws, "D3", 3.0)
        self.assertCellFloat(ws, "M3", 2.0)
        self.assertCellFloat(ws, "N3", 5.0)

        self.assertEqual(ws["P3"].value, "BB1")
        self.assertEqual(ws["Q3"].value, "4月")
        self.assertCellFloat(ws, "R3", 0.0)
        self.assertCellFloat(ws, "S3", 0.6)
        self.assertCellFloat(ws, "AC3", 1.0)

        self.assertEqual(ws["Q4"].value, "Q2")
        self.assertCellFloat(ws, "S4", 0.2)
        self.assertCellFloat(ws, "AC4", 1.0)

        self.assertEqual(ws["Q5"].value, "差异")
        self.assertCellFloat(ws, "S5", 0.4)
        self.assertCellFloat(ws, "AC5", 0.0)

        self.assertEqual(ws["AE3"].value, "BB1")
        self.assertEqual(ws["AF3"].value, "4月")
        self.assertCellFloat(ws, "AG3", 0.0)
        self.assertCellFloat(ws, "AH3", 0.6)
        self.assertCellFloat(ws, "AR3", 1.0)
        self.assertIsNone(ws["AR100"].value)

    def test_month_total_impact_is_authoritative_over_q_manual_fallback(self):
        current = {
            "修行后原料": "39000182",
            "行类型": "8月实际单价",
            "半成品入库量": 10.0,
        }
        total = {
            **current,
            "行类型": "对半成品成本的影响",
            "影响口径": "总成本",
            "修形前原料综合耗用单价": 1.0,
            "修形利用率": 2.0,
            "损耗率": 3.0,
            "半成品修形人工成本": 5.0,
            "半成品总成本": 11.0,
        }
        md = {
            "8月实际单价": [current],
            "对半成品成本的影响": [total],
        }

        result = APP.resolve_material_impact(
            "腿肉",
            md,
            {},
            "Q4",
            fallback_actual_map={"39000182": {"lab": 99.0}},
        )

        self.assertEqual(result["半成品修形人工成本"], 5.0)
        self.assertEqual(result["半成品总成本"], 11.0)

    def test_audit_keeps_workbook_total_split_over_parsed_rebuild(self):
        current = {
            "产品族": "带骨翅根",
            "修行后原料": "39001154",
            "使用半成品规格": "鸡翅根/50-65g/自修形",
            "行类型": "8月实际单价",
            "半成品入库量": 202.326,
        }
        rebuilt = {
            **current,
            "行类型": "对半成品成本的影响",
            "影响口径": "总成本",
            "修形前原料综合耗用单价": -216.1107011324,
            "修形利用率": 3.3478237731,
            "损耗率": 80.3572819724,
            "半成品修形人工成本": 4.9319010052,
            "半成品总成本": -127.4736943817,
        }
        workbook_total = {
            **rebuilt,
            "修形利用率": 31.4728724635,
            "损耗率": 52.2322332821,
        }
        record = {
            "plant": "BB2",
            "month_tsc_rows": [current, rebuilt],
            "q_tsc_rows": [],
            "month_part_rows": [],
            "q_part_rows": [],
            "allowed_mats": {"39001154"},
            "q_label": "Q4",
            "month_total_impact_map": {"39001154": workbook_total},
        }

        audit = APP.build_audit_detail([record], "8", "Q4", "其他")

        row = audit.iloc[0]
        self.assertAlmostEqual(row["修形利用率影响"], 31.4728724635)
        self.assertAlmostEqual(row["损耗率影响"], 52.2322332821)

    def test_zero_special_total_is_rebuilt_using_material_subtype(self):
        current = {
            "产品族": "德克士鸡块",
            "修行后原料": "39000400",
            "使用半成品规格": "spec",
            "行类型": "8月实际单价",
            "修形前原料综合耗用单价": 10.0,
            "修形利用率": 0.5,
            "损耗率": 0.1,
            "半成品原料成本": 15.0,
            "半成品修形人工成本": 2.0,
            "半成品入库量": 10.0,
        }
        previous = {
            **current,
            "行类型": "25年Q4实际单价",
            "修形前原料综合耗用单价": 9.0,
            "半成品原料成本": 13.0,
            "半成品修形人工成本": 1.0,
            "半成品入库量": None,
        }
        total = {
            **current,
            "行类型": "对半成品成本的影响",
            "影响口径": "总成本",
            "修形前原料综合耗用单价": 0.0,
            "修形利用率": 0.0,
            "损耗率": 0.0,
            "半成品原料成本": 0.0,
            "半成品修形人工成本": 0.0,
            "半成品总成本": 0.0,
        }
        md = {
            "8月实际单价": [current],
            "25年Q4实际单价": [previous],
            "对半成品成本的影响": [total],
        }

        result = APP.resolve_material_impact(
            "特殊",
            md,
            {},
            "Q4",
            calculation_kind_map={"39000400": "胸肉"},
        )

        self.assertAlmostEqual(result["修形前原料综合耗用单价"], 20.4)
        self.assertAlmostEqual(result["修形利用率"], -6.4)
        self.assertAlmostEqual(result["损耗率"], 6.0)
        self.assertAlmostEqual(result["半成品修形人工成本"], 10.0)
        self.assertAlmostEqual(result["半成品总成本"], 30.0)

    def test_full_wing_child_codes_are_discovered_from_group_sheet(self):
        buf = io.BytesIO()
        wb = Workbook()
        ws = wb.active
        ws.title = "其他-全翅"
        ws.append(["物料号", "输出物料"])
        ws.append(["全翅分割", 39000433])
        ws.append(["全翅分割", "39000467"])
        wb.save(buf)
        buf.seek(0)

        self.assertEqual(
            APP._extract_full_wing_child_materials(buf),
            {"39000433", "39000467"},
        )

    def test_group_level_q_quantity_does_not_fall_back_to_month_quantity(self):
        impact = {"半成品入库量": 26.174, "组级记录": True}

        self.assertEqual(APP._resolve_effective_q_qty(None, impact, "其他"), 0.0)

    def test_full_wing_group_is_rebuilt_with_source_formula(self):
        current = {
            "产品族": "全翅分割",
            "修行后原料": "全翅分割",
            "使用半成品规格": "全翅",
            "行类型": "8月实际单价",
            "修形前原料综合耗用单价": 21.511748053137886,
            "修形利用率": 0.799328141701023,
            "损耗率": 0.1525930676439152,
            "半成品原料成本": 26.07124499390674,
            "半成品修形人工成本": 3.8960586841904177,
            "半成品入库量": 26.174,
        }
        previous = {
            **current,
            "行类型": "25年实际单价",
            "修形前原料综合耗用单价": 22.935779699590356,
            "修形利用率": 0.7252908511606738,
            "损耗率": 0.10754264906690922,
            "半成品原料成本": 28.97972952504289,
            "半成品修形人工成本": 1.9922144460119593,
            "半成品入库量": None,
        }

        result = APP._rebuild_full_wing_group_total([current, previous], [], "Q4")

        self.assertAlmostEqual(result["修形前原料综合耗用单价"], -66.56042292114626)
        self.assertAlmostEqual(result["修形利用率"], -30.193099975750147)
        self.assertAlmostEqual(result["损耗率"], 20.626848778938726)
        self.assertAlmostEqual(result["半成品修形人工成本"], 49.83121909008297)
        self.assertAlmostEqual(result["半成品总成本"], -26.29545502787471)
        self.assertAlmostEqual(result["行情影响"], -66.56042292114626)

    def test_old_reference_zero_does_not_override_monthly_metrics(self):
        current = {
            "产品族": "鸡米花",
            "修行后原料": "39000134",
            "使用半成品规格": "spec",
            "行类型": "8月实际单价",
            "修形前原料综合耗用单价": 10.79,
            "半成品入库量": 10.0,
        }
        parsed = {
            **current,
            "行类型": "对半成品成本的影响",
            "影响口径": "总成本",
            "修形前原料综合耗用单价": 5.0,
            "修形利用率": 2.0,
            "损耗率": 1.0,
            "半成品修形人工成本": 1.0,
            "半成品总成本": 9.0,
        }
        calibrated = {
            **parsed,
            "修形利用率": 0.0,
            "半成品总成本": 7.0,
            "行情影响": 0.0,
        }
        record = {
            "plant": "BB1",
            "month_tsc_rows": [current, parsed],
            "q_tsc_rows": [],
            "allowed_mats": {"39000134"},
            "authoritative_impact_map": {"39000134": calibrated},
            "month_total_impact_map": {"39000134": parsed},
        }

        audit = APP.build_audit_detail([record], "8", "Q4", "胸肉")
        detail, _ = APP._build_kind_detail_df(audit, "8", "Q4")

        self.assertEqual(audit.iloc[0]["修形利用率影响"], 2.0)
        self.assertEqual(audit.iloc[0]["行情影响"], 0.0)
        self.assertEqual(audit.iloc[0]["耗用单价"], 10.79)
        self.assertEqual(detail.iloc[0]["耗用单价"], 10.79)
        self.assertEqual(list(detail.columns)[3], "耗用单价")

    def test_tj_monthly_market_survives_old_reference_zero(self):
        mat = "39000401"
        current = {
            "产品族": "脆鸡排", "修行后原料": mat,
            "使用半成品规格": "鸡大胸排/45-55g/自修形",
            "行类型": "8月实际单价", "半成品入库量": 68.842,
        }
        previous = {**current, "行类型": "Q4实际单价", "半成品入库量": 30.0}
        monthly = {
            **current, "行类型": "对半成品成本的影响", "影响口径": "总成本",
            "修形前原料综合耗用单价": 40.0, "修形利用率": 2.0,
            "损耗率": 1.0, "半成品修形人工成本": 3.0, "半成品总成本": 46.0,
        }
        old = {**monthly, "行情影响": 0.0, "校准来源": "胸肉!36",
               "权威本月产量": 1.0, "权威基期产量": 0.0}
        rec = {
            "plant": "TJ", "month_tsc_rows": [current, monthly], "q_tsc_rows": [previous],
            "month_total_impact_map": {mat: monthly}, "authoritative_impact_map": {mat: old},
            "reference_period_qty_zero": True,
            "market_impact_map": {mat: {"market_unit_impact": 0.479821412343}},
            "code_to_spec": {}, "month_part_rows": [], "q_part_rows": [],
        }
        for kind in ("腿肉", "胸肉", "其他", "特殊"):
            with self.subTest(kind=kind):
                audit = APP.build_audit_detail([rec], "8", "Q4", kind)
                self.assertEqual(audit.iloc[0]["8月产量"], 68.842)
                self.assertEqual(audit.iloc[0]["Q4月均产量"], 30.0)
                self.assertEqual(audit.iloc[0]["修形人工成本影响"], 3.0)
                expected_market = 40.0 if kind == "其他" else 33.03186566851441
                self.assertAlmostEqual(audit.iloc[0]["行情影响"], expected_market)
                summary, _, _ = APP.build_kind([rec], "8", "Q4", kind)
                self.assertAlmostEqual(summary.iloc[0]["综合影响"], 46.0 - expected_market)

    def test_explicit_new_material_zero_is_preserved_for_all_categories(self):
        zero = {
            "修行后原料": "39000429", "行类型": "对半成品成本的影响",
            "影响口径": "总成本", "新增无基期": True, "行情影响": 0.0,
            **{key: 0.0 for key in APP.TOTAL_IMPACT_METRIC_KEYS},
        }
        old = {**zero, "新增无基期": False, "修形前原料综合耗用单价": 8.729466,
               "半成品总成本": 8.729466}
        for kind in ("腿肉", "胸肉", "其他", "特殊"):
            result = APP.resolve_material_impact(kind, {}, {"对半成品成本的影响": [old]},
                "Q4", authoritative_month_impact=zero)
            self.assertEqual(result["半成品总成本"], 0.0)
            self.assertEqual(APP._calc_market_gap(kind, 0, {"39000429": {"market_total_impact": 9}},
                "39000429", 1, 1, result), 0.0)

    def test_extract_new_material_marker_prevents_blank_impact_rebuild(self):
        wb = Workbook()
        ws = wb.active
        ws.title = "腿肉TSC"
        ws.append(["产品族", "修行后原料", "使用半成品规格", "行类型", "影响口径",
            "修形前原料综合耗用单价", "修形利用率", "损耗率", "半成品原料成本",
            "半成品修形人工成本", "半成品总成本", "半成品入库量"])
        ws.append(["腿排", "39000429", "58-65g", "8月实际单价", None,
            9.0, 0.6, 0.02, 10.0, 1.5, 11.5, 0.908])
        ws.append([None, "39000429", None, "25年实际单价", "新增无基期",
            0, 0.6, 0, 0, 0, 0, None])
        ws.append([None, "39000429", None, "对半成品成本的影响", "单位成本"])
        ws.append([None, "39000429", None, "对半成品成本的影响", "总成本"])
        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)
        rows = APP._extract_total_impact_rows(buf, "腿肉")
        self.assertEqual(len(rows), 1)
        self.assertTrue(rows[0]["新增无基期"])
        self.assertEqual(rows[0]["半成品入库量"], 0.908)
        self.assertTrue(all(rows[0][key] == 0 for key in APP.TOTAL_IMPACT_METRIC_KEYS))

    def test_full_wing_market_uses_explicit_other_category_value(self):
        impact = {"组级记录": True, "行情影响": -66.56042292114626}

        result = APP._calc_market_gap("其他", -66.56042292114626, {}, "全翅分割", 26.174, 0.0, impact)

        self.assertAlmostEqual(result, -66.56042292114626)


if __name__ == "__main__":
    unittest.main()
