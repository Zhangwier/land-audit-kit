"""Synthetic tests for the two conservative repair tools (R2-5).

Every workbook here is built in the test itself: a fake 汇总/明细 pair with a deleted block,
an unrecognised detail layout, a still-present block, an active external amount reference,
a hand-typed literal inside the block, and a mixed A-empty row for the recalc blank-row check.
"""
from __future__ import annotations

import os
from pathlib import Path
import sys
import tempfile
import unittest

from openpyxl import Workbook, load_workbook

TOOLS = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(TOOLS))

import audit_ref_repair  # noqa: E402
import wps_recalc  # noqa: E402

SUMMARY_HEADERS = {
    "B6": "土地测量地号",
    "C6": "户主",
    "D6": "征地面积",
    "E6": "补偿金额",
    "X6": "基础青苗补偿/送审/面积（亩）",
    "Z6": "基础青苗补偿/送审/金额（元）",
    "AA6": "基础青苗补偿/审核/面积（亩）",
    "AC6": "基础青苗补偿/审核/金额（元）",
    "AD6": "合计金额",
}
DETAIL_HEADERS_WITH_BLOCK = {
    "A5": "土地测量地号",
    "B5": "户主",
    "AX5": "基础青苗/面积",
    "AY5": "基础青苗/金额",
}
DETAIL_HEADERS_WITHOUT_BLOCK = {
    "A5": "土地测量地号",
    "B5": "户主",
    "AX5": "竹果木/面积",
    "AY5": "竹果木/金额",
}


def _summary_book(path: Path, *, detail_headers: dict, block_formulas: dict[str, str] | None = None,
                  literals: dict[str, object] | None = None) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "补偿审核汇总表"
    ws["A1"] = "示例高速东段第一批土地、青苗及竹果木补偿审核表"
    for cell, text in SUMMARY_HEADERS.items():
        ws[cell] = text
    ws["B7"], ws["C7"], ws["D7"], ws["E7"] = "SYN-A", "甲", 1.0, 1000.0
    ws["AD9"] = "合计"
    formulas = block_formulas or {}
    for cell, formula in formulas.items():
        ws[cell] = formula
    for cell, value in (literals or {}).items():
        ws[cell] = value
    detail = wb.create_sheet("补偿审核明细表")
    detail["A1"] = "示例高速东段第一批土地及地上附着物补偿审核明细表"
    for cell, text in detail_headers.items():
        detail[cell] = text
    detail["A6"], detail["B6"] = "SYN-A", "甲"
    wb.save(path)
    wb.close()
    return path


BROKEN = "=SUMIFS(补偿审核明细表!#REF!,补偿审核明细表!$A$6:$A$9,$B7)"
SELF_TOTAL = '=IF(OR(COUNTA($B7)=0),"",SUM(X7:X8))'
EXTERNAL = "=SUM(X7:X8)+E7"
OTHER_SHEET = "=SUM(补偿审核明细表!X6:X8)"


class AuditRefRepairTests(unittest.TestCase):
    def setUp(self):
        parent = os.environ.get("LAND_AUDIT_TEST_DIR")
        if not parent:
            raise RuntimeError("Set LAND_AUDIT_TEST_DIR to session scratch dir")
        self.tmp = tempfile.TemporaryDirectory(dir=parent)
        self.root = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def _book(self, name: str, **kw) -> Path:
        return _summary_book(self.root / name, **kw)

    def _repair(self, source: Path, block: str = "基础青苗"):
        out = self.root / f"{source.stem}.repaired.xlsx"
        return audit_ref_repair.repair(source, out, block)

    # 1) 明细表 layout 未识别：不得当成“板块已删除”，必须拒绝
    def test_unknown_detail_layout_is_refused(self) -> None:
        src = self._book("unknown_detail.xlsx", detail_headers={"A1": "明细"},
                         block_formulas={"X7": BROKEN})
        with self.assertRaises(ValueError) as ctx:
            self._repair(src)
        self.assertIn("未识别", str(ctx.exception))
        self.assertIn("不能当成板块已删除", str(ctx.exception))

    # 2) 明细表仍有该板块：拒绝，且不删除任何可用公式
    def test_block_still_present_in_detail_is_refused(self) -> None:
        src = self._book("still_present.xlsx", detail_headers=DETAIL_HEADERS_WITH_BLOCK,
                         block_formulas={"X7": BROKEN})
        with self.assertRaises(ValueError) as ctx:
            self._repair(src)
        self.assertIn("仍存在", str(ctx.exception))

    # 3) 板块内活跃外部金额引用：保留不删，并记录原因
    def test_active_external_reference_is_kept(self) -> None:
        src = self._book("external.xlsx", detail_headers=DETAIL_HEADERS_WITHOUT_BLOCK,
                         block_formulas={"X7": BROKEN, "Z7": EXTERNAL})
        report = self._repair(src)
        cleared = {c["cell"] for c in report["cells_cleared"]}
        self.assertIn("X7", cleared)
        self.assertNotIn("Z7", cleared)
        kept = {k["cell"]: k for k in report["kept_active_formulas"]}
        self.assertIn("Z7", kept)
        self.assertIn("E7", kept["Z7"]["external_refs"])
        wb = load_workbook(self.root / "external.repaired.xlsx", data_only=False)
        try:
            self.assertEqual(wb["补偿审核汇总表"]["Z7"].value, EXTERNAL)
            self.assertIsNone(wb["补偿审核汇总表"]["X7"].value)
        finally:
            wb.close()

    # 4) 跨表引用（明细表）不是“只依赖已删板块”，保留
    def test_cross_sheet_reference_is_kept(self) -> None:
        src = self._book("cross_sheet.xlsx", detail_headers=DETAIL_HEADERS_WITHOUT_BLOCK,
                         block_formulas={"X7": OTHER_SHEET})
        report = self._repair(src)
        self.assertEqual(report["cells_cleared"], [])
        self.assertEqual(report["kept_active_formulas"][0]["cell"], "X7")
        self.assertIn("补偿审核明细表", report["kept_active_formulas"][0]["other_sheets"])

    # 5) 只依赖板块自身的派生合计：可清除
    def test_self_contained_derived_total_is_cleared(self) -> None:
        src = self._book("self_total.xlsx", detail_headers=DETAIL_HEADERS_WITHOUT_BLOCK,
                         block_formulas={"X7": BROKEN, "X8": BROKEN, "X9": SELF_TOTAL})
        report = self._repair(src)
        cleared = {c["cell"]: c["kind"] for c in report["cells_cleared"]}
        self.assertEqual(cleared.get("X9"), "derived_total_of_removed_block")
        self.assertEqual(report["remaining_error_values"], [])
        self.assertEqual(report["kept_active_formulas"], [])

    # 6) 板块内手打值：拒绝，不删
    def test_literal_inside_block_is_refused(self) -> None:
        src = self._book("literal.xlsx", detail_headers=DETAIL_HEADERS_WITHOUT_BLOCK,
                         block_formulas={"X7": BROKEN}, literals={"Z7": 12345})
        with self.assertRaises(ValueError) as ctx:
            self._repair(src)
        self.assertIn("手工录入值", str(ctx.exception))

    # 7) 输出必须新文件，原件不动
    def test_source_is_never_edited(self) -> None:
        src = self._book("immutable.xlsx", detail_headers=DETAIL_HEADERS_WITHOUT_BLOCK,
                         block_formulas={"X7": BROKEN})
        before = src.read_bytes()
        self._repair(src)
        self.assertEqual(src.read_bytes(), before)
        with self.assertRaises(ValueError):
            audit_ref_repair.repair(src, src, "基础青苗")


class WpsRecalcBlankRowTests(unittest.TestCase):
    """空行判断不能仅凭 A 列空：合并地号、A 空但其他栏有数据都不是空白行。"""

    def setUp(self):
        parent = os.environ.get("LAND_AUDIT_TEST_DIR")
        if not parent:
            raise RuntimeError("Set LAND_AUDIT_TEST_DIR to session scratch dir")
        self.tmp = tempfile.TemporaryDirectory(dir=parent)
        self.root = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def _book(self, name: str, rows: list[dict]) -> Path:
        wb = Workbook()
        ws = wb.active
        ws["A1"] = "示例明细表"
        for idx, row in enumerate(rows, start=3):
            for col, value in row.items():
                ws[f"{col}{idx}"] = value
        path = self.root / name
        wb.save(path)
        wb.close()
        return path

    def test_merged_parcel_row_is_not_blank(self) -> None:
        # A 列空但 B 列有户主（合并地号 / 续行）：不是空白行
        path = self._book("merged.xlsx", [
            {"A": "SYN-A", "B": "甲", "C": "=1+1"},
            {"A": None, "B": "乙", "C": "=2+2"},
        ])
        blank = wps_recalc._blank_rows(path)
        self.assertNotIn(4, blank["Sheet"])

    def test_truly_empty_row_is_blank(self) -> None:
        # 中间夹一整行空行（两列都没有内容）：只有这种行才算空白行
        path = self._book("empty.xlsx", [
            {"A": "SYN-A", "B": "甲"},
            {"A": None, "B": None},
            {"A": "SYN-B", "B": "乙"},
        ])
        blank = wps_recalc._blank_rows(path)
        self.assertIn(4, blank["Sheet"])
        self.assertNotIn(3, blank["Sheet"])
        self.assertNotIn(5, blank["Sheet"])

    def test_row_with_any_data_is_not_blank(self) -> None:
        path = self._book("data_in_far_column.xlsx", [
            {"A": "SYN-A", "B": "甲"},
            {"A": None, "Z": "备注"},
        ])
        blank = wps_recalc._blank_rows(path)
        self.assertNotIn(4, blank["Sheet"])


if __name__ == "__main__":
    unittest.main()
