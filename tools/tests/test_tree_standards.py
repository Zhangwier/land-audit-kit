"""Synthetic tests for tree price tiers / density caps without default fallbacks (A2).

全部树种、档位名称与数字均为虚构的合成数据（甲树/乙果/丁竹……），不含任何本机已录入
的地方政策数值；真实政策档位只在私有验收里逐档核对。
"""
from __future__ import annotations

import json
import os
from pathlib import Path
import re
import sys
import tempfile
import unittest

from openpyxl import Workbook

TOOLS = Path(__file__).resolve().parents[1]
ROOT = TOOLS.parent
sys.path.insert(0, str(TOOLS))

import fact_audit  # noqa: E402

TREE_HEADER = (
    "土地测量地号", "土地面积（亩）", "姓名", "品名", "规格",
    "单价（元）", "数量", "单位", "补偿金额（元）",
)


def _write_tree_sheet(path: Path, rows: list[tuple]) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "合成组集体"
    for i, head in enumerate(TREE_HEADER, start=1):
        ws.cell(4, i).value = head
    total = 0.0
    for r, row in enumerate(rows, start=5):
        for i, v in enumerate(row, start=1):
            ws.cell(r, i).value = v
        total += float(row[8])
    ws.cell(5 + len(rows), 1).value = "合计"
    ws.cell(5 + len(rows), 9).value = total
    wb.save(path)
    wb.close()


def _tier(name, item_keywords, unit_keywords, prices, *, spec_keywords=None,
          spec_conditions=None, density_cap=None, density_group=None,
          density_applies="always", density_only=False, exclude=None):
    tier = {
        "name": name,
        "item_keywords": item_keywords,
        "unit_keywords": unit_keywords,
        "source": "合成测试标准（虚构数值）",
    }
    if spec_keywords:
        tier["spec_keywords"] = spec_keywords
    if spec_conditions:
        tier["spec_conditions"] = spec_conditions
    if prices is not None:
        tier["allowed_prices"] = prices
    if density_only:
        tier["density_only"] = True
    if density_cap is not None:
        tier["density_cap"] = density_cap
        tier["density_applies"] = density_applies
    if density_group:
        tier["density_group"] = density_group
        tier["density_group_source"] = "合成说明：该组共用同一每亩上限"
    if exclude:
        tier["spec_exclude_keywords"] = exclude
    return tier


CROWN_TIERS = [
    _tier("合成甲树 冠幅1.5米以下", ["甲树"], ["棵"], [11.0],
          spec_conditions=[{"dimension": "crown", "unit": "米", "max": 1.5}],
          density_cap=7, density_group="jia_crown_7",
          exclude=["树高", "高度", "米高围"]),
    _tier("合成甲树 冠幅1.51—3米", ["甲树"], ["棵"], [22.0],
          spec_conditions=[{"dimension": "crown", "unit": "米", "min": 1.51, "max": 3}],
          density_cap=7, density_group="jia_crown_7",
          exclude=["树高", "高度", "米高围"]),
    _tier("合成甲树 冠幅3.01—5米", ["甲树"], ["棵"], [33.0],
          spec_conditions=[{"dimension": "crown", "unit": "米", "min": 3.01, "max": 5}],
          density_cap=7, density_group="jia_crown_7",
          exclude=["树高", "高度", "米高围"]),
    _tier("合成甲树 冠幅5.01米以上", ["甲树"], ["棵"], [44.0],
          spec_conditions=[{"dimension": "crown", "unit": "米", "min": 5.01}],
          density_cap=7, density_group="jia_crown_7",
          exclude=["树高", "高度", "米高围"]),
]

JIA_ONLY = {
    "note": "合成测试用（虚构数值），仅含甲树档位",
    "source_basis": "合成测试标准（非真实政策）",
    "price_tiers": CROWN_TIERS,
}

OTHER_TIERS = [
    _tier("合成乙果 小棵", ["乙果"], ["棵"], [12.0],
          spec_keywords=["小棵"], density_cap=13, density_applies="contiguous",
          density_group="yi_contiguous_13"),
    _tier("合成乙果 大棵", ["乙果"], ["棵"], [24.0],
          spec_keywords=["大棵"], density_cap=13, density_applies="contiguous",
          density_group="yi_contiguous_13"),
    _tier("合成乙果 说明另给密度", ["乙果"], ["棵"], None,
          density_only=True, density_cap=9, density_group="yi_note_9"),
    _tier("合成戊树苗 高度1米以下", ["戊树苗"], ["棵"], [4.0],
          spec_conditions=[{"dimension": "height", "unit": "米", "max": 1}],
          density_cap=19, density_applies="contiguous", density_group="wu_19"),
    _tier("合成戊树苗 高度1.01—2米", ["戊树苗"], ["棵"], [8.0],
          spec_conditions=[{"dimension": "height", "unit": "米", "min": 1.01, "max": 2}],
          density_cap=19, density_applies="contiguous", density_group="wu_19"),
    _tier("合成丁竹 按簇占地2—4平方米", ["丁竹"], ["簇"], [21.0],
          spec_conditions=[{"dimension": "occupied_area", "unit": "平方米", "min": 2, "max": 4}]),
    _tier("合成丁竹 按簇占地4.1—6平方米", ["丁竹"], ["簇"], [42.0],
          spec_conditions=[{"dimension": "occupied_area", "unit": "平方米", "min": 4.1, "max": 6}]),
    _tier("合成丁竹 零星按条米高围10厘米以下", ["丁竹"], ["条"], [2.0],
          spec_conditions=[{"dimension": "girth", "unit": "厘米", "max": 10}]),
    _tier("合成己木 米高围5—15厘米", ["己木"], ["条"], [6.0],
          spec_conditions=[{"dimension": "girth", "unit": "厘米", "min": 5, "max": 15}]),
    _tier("合成庚林 成片按亩", ["庚林"], ["亩"], [900.0], spec_keywords=["成片"]),
]


class TreeStandardTests(unittest.TestCase):
    def setUp(self):
        parent = os.environ.get("LAND_AUDIT_TEST_DIR")
        if not parent:
            raise RuntimeError("Set LAND_AUDIT_TEST_DIR to session scratch dir")
        self.tmp = tempfile.TemporaryDirectory(dir=parent)
        self.root = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def _standards(self, name: str, data: dict) -> Path:
        p = self.root / name
        p.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
        return p

    def _source(self, name: str, rows: list[tuple]) -> Path:
        src = self.root / name
        src.mkdir(exist_ok=True)
        _write_tree_sheet(src / "合成竹果木明细表.xlsx", rows)
        return src

    def _codes(self, rep: dict) -> set[str]:
        return {f["code"] for f in rep["findings"]}

    # 1) 无标准：明确“标准待核”，仍做表内算术，不回落 100/200
    def test_no_standard_marks_pending_and_keeps_arithmetic(self) -> None:
        # 250 棵/亩 若套用 200/亩 默认值就会被判超限；无标准时不得报超限。
        src = self._source("no_std", [
            ("SYN-A", 1.0, "甲", "己木", "成片栽种", 900.0, 1.0, "亩", 900.0),
            ("SYN-B", 1.0, "乙", "己木", "米高围5—15厘米", 6.0, 250, "条", 1510.0),  # 6*250=1500 -> mismatch 10
            ("SYN-C", 1.0, "丙", "甲树", "冠幅3.01—5米", 33.0, 60, "棵", 1980.0),   # would exceed 7/亩
        ])
        rep = fact_audit.audit_batch(src)
        codes = self._codes(rep)
        self.assertIn("TREE_STANDARD_MISSING", codes)
        self.assertIn("TREE_DENSITY_STANDARD_PENDING", codes)
        self.assertNotIn("TREE_DENSITY_OVER_CAP", codes)
        self.assertNotIn("TREE_PRICE_OUT_OF_TIER", codes)
        self.assertIn("TREE_AMT_MISMATCH", codes)
        self.assertEqual(rep["standards"]["price_tiers"], [])

    # 2) 缺某类标准：只有甲树档位时其余树种待核
    def test_partial_standard_marks_only_the_missing_class(self) -> None:
        stds = self._standards("jia_only.json", JIA_ONLY)
        src = self._source("partial_std", [
            ("SYN-A", 1.0, "甲", "甲树", "冠幅3.01—5米", 33.0, 1, "棵", 33.0),
            ("SYN-A", 1.0, "甲", "己木", "米高围5—15厘米", 6.0, 1, "条", 6.0),
        ])
        rep = fact_audit.audit_batch(src, standards_path=stds)
        codes = self._codes(rep)
        self.assertNotIn("TREE_STANDARD_MISSING", codes)
        self.assertNotIn("TREE_PRICE_OUT_OF_TIER", codes)
        pending = [f for f in rep["findings"] if f["code"] == "TREE_PRICE_STANDARD_PENDING"]
        self.assertEqual(len(pending), 1, msg=json.dumps(rep["findings"], ensure_ascii=False))
        self.assertIn("己木", pending[0]["message"])
        self.assertFalse(any("甲树" in f["message"] for f in pending))

    # 3) 明确标准：匹配规格的价格不误报；同金额用于错误规格仍提示
    def test_explicit_standard_matches_spec_and_flags_wrong_spec(self) -> None:
        stds = self._standards("jia.json", JIA_ONLY)
        src = self._source("explicit_std", [
            ("SYN-A", 1.0, "甲", "甲树", "冠幅3.01—5米", 33.0, 1, "棵", 33.0),
            ("SYN-B", 1.0, "乙", "甲树", "冠幅5.01米以上", 44.0, 1, "棵", 44.0),
            ("SYN-C", 1.0, "丙", "甲树", "冠幅1.5米以下", 33.0, 1, "棵", 33.0),
        ])
        rep = fact_audit.audit_batch(src, standards_path=stds)
        out_of_tier = [f for f in rep["findings"] if f["code"] == "TREE_PRICE_OUT_OF_TIER"]
        self.assertEqual(len(out_of_tier), 1, msg=json.dumps(rep["findings"], ensure_ascii=False))
        self.assertIn("SYN-C", out_of_tier[0]["message"])

    # 4) 标准切换：同一批数据换标准后判定随之变化
    def test_standard_switch_changes_verdict(self) -> None:
        src = self._source("switch_std", [
            ("SYN-A", 1.0, "甲", "甲树", "冠幅3.01—5米", 55.0, 1, "棵", 55.0),
        ])
        std_a = self._standards("a.json", JIA_ONLY)
        self.assertIn("TREE_PRICE_OUT_OF_TIER",
                      self._codes(fact_audit.audit_batch(src, standards_path=std_a)))

        alt = json.loads(json.dumps(JIA_ONLY))
        alt["price_tiers"][2]["allowed_prices"] = [55.0]
        std_b = self._standards("b.json", alt)
        self.assertNotIn("TREE_PRICE_OUT_OF_TIER",
                         self._codes(fact_audit.audit_batch(src, standards_path=std_b)))

    # 5) 不同档位上限能区分（7 / 13 / 19 棵每亩分别适用不同树种规格）
    def test_density_tiers_are_distinguished(self) -> None:
        stds = self._standards("tiers.json", {
            "note": "合成测试用（虚构数值）",
            "price_tiers": CROWN_TIERS + OTHER_TIERS,
        })
        src = self._source("density_tiers", [
            ("SYN-A", 1.0, "甲", "甲树", "冠幅3.01—5米", 33.0, 8, "棵", 264.0),      # 8 > 7/亩
            ("SYN-B", 1.0, "乙", "乙果", "成片栽种小棵", 12.0, 12, "棵", 144.0),      # 12 <= 13/亩
            ("SYN-C", 1.0, "丙", "戊树苗", "成片栽种 高度1.01—2米", 8.0, 20, "棵", 160.0),  # 20 > 19/亩
        ])
        rep = fact_audit.audit_batch(src, standards_path=stds)
        over = [f for f in rep["findings"] if f["code"] == "TREE_DENSITY_OVER_CAP"]
        msgs = "\n".join(f["message"] for f in over)
        self.assertIn("SYN-A", msgs)
        self.assertIn("SYN-C", msgs)
        self.assertNotIn("SYN-B", msgs)
        self.assertTrue(any("7 棵/亩" in f["message"] for f in over))
        self.assertTrue(any("19 棵/亩" in f["message"] for f in over))

    # 6) 亩 / 棵 / 簇 / 条 边界：簇与条不入“棵/亩”上限
    def test_cluster_and_stem_units_are_not_density_bucketed(self) -> None:
        stds = self._standards("units.json", {"note": "合成测试用", "price_tiers": OTHER_TIERS})
        src = self._source("unit_edges", [
            ("SYN-A", 1.0, "甲", "丁竹", "占地2—4平方米", 21.0, 20, "簇", 420.0),
            ("SYN-A", 1.0, "甲", "丁竹", "米高围10厘米以下", 2.0, 120, "条", 240.0),
            ("SYN-B", 2.0, "乙", "庚林", "成片栽种", 900.0, 2.0, "亩", 1800.0),
        ])
        rep = fact_audit.audit_batch(src, standards_path=stds)
        codes = self._codes(rep)
        self.assertNotIn("TREE_DENSITY_OVER_CAP", codes)
        self.assertNotIn("TREE_DENSITY_STANDARD_PENDING", codes)
        self.assertNotIn("TREE_AREA_OVER_PARCEL", codes)
        self.assertNotIn("TREE_PRICE_OUT_OF_TIER", codes)

    # 7) 成片才适用的上限：未标成片不硬套，记待核
    def test_contiguous_only_cap_is_not_applied_to_scattered_rows(self) -> None:
        stds = self._standards("contig.json", {"note": "合成测试用", "price_tiers": OTHER_TIERS})
        src = self._source("contiguous_only", [
            ("SYN-A", 1.0, "甲", "乙果", "小棵（米高围8厘米以下）", 12.0, 50, "棵", 600.0),
        ])
        rep = fact_audit.audit_batch(src, standards_path=stds)
        codes = self._codes(rep)
        self.assertNotIn("TREE_DENSITY_OVER_CAP", codes)
        self.assertIn("TREE_DENSITY_STANDARD_PENDING", codes)

    # 8) 共用面积：不同上限不得混算；同上限但未声明共同计数口径记待核；
    #    政策明确同一口径（density_group）时才合并核算
    def test_shared_area_handling_depends_on_declared_counting_basis(self) -> None:
        mixed = self._standards("mixed.json", {"note": "合成测试用", "price_tiers": CROWN_TIERS + OTHER_TIERS})
        src = self._source("mixed_caps", [
            ("SYN-A", 1.0, "甲", "甲树", "冠幅3.01—5米", 33.0, 3, "棵", 99.0),
            ("SYN-A", 1.0, "甲", "乙果", "成片", 12.0, 5, "棵", 60.0),
        ])
        codes = self._codes(fact_audit.audit_batch(src, standards_path=mixed))
        self.assertNotIn("TREE_DENSITY_OVER_CAP", codes)
        self.assertIn("TREE_DENSITY_MIXED_AREA", codes)

        same_cap_no_group = {
            "note": "合成测试用：两个档位同为 7 棵/亩但未声明共同计数口径",
            "price_tiers": [
                _tier("合成辛木 冠幅1米以下", ["辛木"], ["棵"], [11.0],
                      spec_conditions=[{"dimension": "crown", "unit": "米", "max": 1}],
                      density_cap=7),
                _tier("合成辛木 冠幅1.01—2米", ["辛木"], ["棵"], [22.0],
                      spec_conditions=[{"dimension": "crown", "unit": "米", "min": 1.01, "max": 2}],
                      density_cap=7),
            ],
        }
        stds = self._standards("shared_no_group.json", same_cap_no_group)
        src2 = self._source("shared_no_group", [
            ("SYN-D", 1.0, "丁", "辛木", "冠幅1米以下", 11.0, 4, "棵", 44.0),
            ("SYN-D", 1.0, "丁", "辛木", "冠幅1.01—2米", 22.0, 4, "棵", 88.0),
        ])
        rep = fact_audit.audit_batch(src2, standards_path=stds)
        codes = self._codes(rep)
        self.assertNotIn("TREE_DENSITY_OVER_CAP", codes)
        self.assertIn("TREE_DENSITY_SHARED_AREA_PENDING", codes)

        grouped = json.loads(json.dumps(same_cap_no_group))
        for tier in grouped["price_tiers"]:
            tier["density_group"] = "xin_7"
        stds_g = self._standards("shared_group.json", grouped)
        rep_g = fact_audit.audit_batch(src2, standards_path=stds_g)
        self.assertIn("TREE_DENSITY_OVER_CAP", self._codes(rep_g))

    # 9) 具体规则优先于宽泛规则
    def test_specific_tier_outranks_broad_tier(self) -> None:
        broad = _tier("宽泛甲树", ["甲树"], ["棵"], [11.0, 22.0], density_cap=20)
        stds = self._standards("broad_plus_specific.json",
                               {"note": "合成测试用", "price_tiers": [broad] + CROWN_TIERS})
        src = self._source("specific_wins", [
            ("SYN-A", 1.0, "甲", "甲树", "冠幅3.01—5米", 33.0, 1, "棵", 33.0),
        ])
        self.assertNotIn("TREE_PRICE_OUT_OF_TIER",
                         self._codes(fact_audit.audit_batch(src, standards_path=stds)))
        src2 = self._source("specific_cap", [
            ("SYN-A", 1.0, "甲", "甲树", "冠幅3.01—5米", 33.0, 8, "棵", 264.0),
        ])
        rep2 = fact_audit.audit_batch(src2, standards_path=stds)
        over = [f for f in rep2["findings"] if f["code"] == "TREE_DENSITY_OVER_CAP"]
        self.assertEqual(len(over), 1, msg=json.dumps(rep2["findings"], ensure_ascii=False))
        self.assertIn("7 棵/亩", over[0]["message"])

    # 10) 完整规格条件：范围上界、比较方向、度量维度、单位都必须对得上
    def test_spec_conditions_need_range_comparator_dimension_and_unit(self) -> None:
        stds = self._standards("jia.json", JIA_ONLY)
        cases = [
            ("冠幅3.01—9米", 33.0, "范围上界超出该档"),          # 3.01—9 不是 3.01—5
            ("冠幅5.01米以下", 44.0, "比较方向相反"),            # 以下 ≠ 以上
            ("树高3.01—5米", 33.0, "树高不是冠幅"),              # 维度不同
            ("冠幅301—500厘米", 33.0, "同一量测换成厘米应仍可读"),  # 单位换算后匹配 -> 不报
        ]
        for i, (spec, price, why) in enumerate(cases):
            src = self._source(f"cond_{i}", [("SYN-Z", 1.0, "子", "甲树", spec, price, 1, "棵", price)])
            codes = self._codes(fact_audit.audit_batch(src, standards_path=stds))
            if i < 3:
                self.assertTrue(codes & {"TREE_PRICE_STANDARD_PENDING", "TREE_PRICE_OUT_OF_TIER"},
                                msg=f"{why}: {sorted(codes)}")
            else:
                self.assertFalse(codes & {"TREE_PRICE_STANDARD_PENDING", "TREE_PRICE_OUT_OF_TIER"},
                                 msg=f"{why}: {sorted(codes)}")

    # 11) 否定词不算命中：'非新种' 不等于 '新种'
    def test_negated_keyword_does_not_match(self) -> None:
        stds = self._standards("new_plant.json", {
            "note": "合成测试用",
            "price_tiers": [
                _tier("合成一年内新种", ["甲树"], ["棵"], [9.0], spec_keywords=["新种"]),
            ],
        })
        src_ok = self._source("neg_ok", [("SYN-A", 1.0, "甲", "甲树", "一年内新种", 9.0, 1, "棵", 9.0)])
        self.assertNotIn("TREE_PRICE_STANDARD_PENDING",
                         self._codes(fact_audit.audit_batch(src_ok, standards_path=stds)))
        src_neg = self._source("neg_bad", [("SYN-B", 1.0, "乙", "甲树", "栽植2年，非新种", 9.0, 1, "棵", 9.0)])
        self.assertIn("TREE_PRICE_STANDARD_PENDING",
                      self._codes(fact_audit.audit_batch(src_neg, standards_path=stds)))

    # 12) 密度专用档不得被当成“未标规格也允许所有价格”
    def test_density_only_tier_grants_no_price(self) -> None:
        stds = self._standards("density_only.json", {"note": "合成测试用", "price_tiers": OTHER_TIERS})
        src = self._source("density_only", [("SYN-A", 1.0, "甲", "乙果", "未标规格", 24.0, 1, "棵", 24.0)])
        codes = self._codes(fact_audit.audit_batch(src, standards_path=stds))
        self.assertIn("TREE_PRICE_STANDARD_PENDING", codes)

    # 13) 公开库合成示例可直接加载，并按示例档位判定；同时确认已脱敏
    def test_public_example_standards_loads_and_matches_demo_tiers(self) -> None:
        example = ROOT / "examples" / "tree_standards.example.json"
        self.assertTrue(example.is_file(), msg="缺少公开合成示例 examples/tree_standards.example.json")
        raw = example.read_text(encoding="utf-8")
        stds = json.loads(raw)

        # 结构：维度契约与“不设全局兜底”的设计必须保留
        self.assertIn("spec_condition_contract", stds)
        for dim in ("crown", "height", "girth", "occupied_area"):
            self.assertIn(dim, stds["spec_condition_contract"])
        self.assertEqual(stds["density_caps"], {})
        self.assertGreaterEqual(len(stds["price_tiers"]), 4)
        self.assertTrue(stds["fruit_keywords"] and stds["misc_keywords"] and stds["bamboo_keywords"])

        # 脱敏：不得出现本机路径、真实项目/地名与真实政策文号
        for pattern in (r"[A-Za-z]:[\\/]", r"茂名", r"化州", r"化北", r"茂府", r"粤桂", r"荔枝", r"龙眼"):
            self.assertIsNone(re.search(pattern, raw), msg=f"示例含敏感内容: {pattern}")

        # 可被标准加载逻辑直接读取，并按示例档位匹配合成数值
        src = self._source("public_example", [
            ("SYN-A", 1.0, "甲", "甲果", "树冠1.2米", 100.0, 10, "棵", 1000.0),
            ("SYN-B", 1.0, "乙", "甲果", "树冠2米", 200.0, 10, "棵", 2000.0),
            ("SYN-C", 1.0, "丙", "丙果", "成片栽种大棵", 300.0, 10, "棵", 3000.0),
            ("SYN-D", 1.0, "丁", "丁竹", "占地3平方米", 100.0, 2, "簇", 200.0),
            ("SYN-E", 1.0, "戊", "丁竹", "米高围8厘米", 3.0, 40, "条", 120.0),
            ("SYN-F", 2.0, "己", "乙木", "成片栽种", 2000.0, 2.0, "亩", 4000.0),
        ])
        rep = fact_audit.audit_batch(src, standards_path=example)
        codes = self._codes(rep)
        self.assertNotIn("TREE_STANDARD_MISSING", codes, msg=json.dumps(rep["findings"], ensure_ascii=False))
        self.assertNotIn("TREE_PRICE_OUT_OF_TIER", codes, msg=json.dumps(rep["findings"], ensure_ascii=False))
        self.assertNotIn("TREE_PRICE_STANDARD_PENDING", codes, msg=json.dumps(rep["findings"], ensure_ascii=False))
        self.assertNotIn("TREE_DENSITY_OVER_CAP", codes, msg=json.dumps(rep["findings"], ensure_ascii=False))
        # 密度上限来自档位而非全局兜底：甲果 10 棵 ≤ 1.0 亩 × 34
        self.assertEqual(rep["standards"]["density_caps"], {})
        self.assertTrue(any(t["density_cap"] == 34 for t in rep["standards"]["price_tiers"]))

        # 超出示例上限仍会报超限（证明上限真的生效，不是“不检查”）
        over_src = self._source("public_example_over", [
            ("SYN-G", 1.0, "庚", "甲果", "树冠1.2米", 100.0, 40, "棵", 4000.0),
        ])
        over_codes = self._codes(fact_audit.audit_batch(over_src, standards_path=example))
        self.assertIn("TREE_DENSITY_OVER_CAP", over_codes)


if __name__ == "__main__":
    unittest.main()
