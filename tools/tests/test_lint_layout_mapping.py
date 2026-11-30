"""Synthetic counter-examples for audit-table layout recognition and × mapping (A3)."""
from __future__ import annotations

import json
import os
from pathlib import Path
import sys
import tempfile
import unittest

from openpyxl import Workbook, load_workbook

TOOLS = Path(__file__).resolve().parents[1]
ROOT = TOOLS.parent
sys.path.insert(0, str(TOOLS))

import batch_lint  # noqa: E402
import run_batch  # noqa: E402

EXAMPLE_PROFILE = ROOT / "examples" / "project_profile.example.json"


def _money(cell, fmt="0.00"):
    cell.number_format = fmt


class AuditLayoutTests(unittest.TestCase):
    def setUp(self):
        parent = os.environ.get("LAND_AUDIT_TEST_DIR")
        if not parent:
            raise RuntimeError("Set LAND_AUDIT_TEST_DIR to session scratch dir")
        self.tmp = tempfile.TemporaryDirectory(dir=parent)
        self.root = Path(self.tmp.name)
        self.profile = batch_lint.load_profile(EXAMPLE_PROFILE)

    def tearDown(self):
        self.tmp.cleanup()

    def _inspect(self, path: Path):
        lc = batch_lint.LintCollector("synthetic")
        info = batch_lint._inspect_audit_workbook(lc, path, self.profile)
        return info, lc.items

    def _codes(self, items) -> set[str]:
        return {i["code"] for i in items}

    # 1) 旧坟墓版：D 是穴数、F 送审金额、I 审核金额
    def test_legacy_grave_layout_reads_submitted_and_audited_amounts(self) -> None:
        wb = Workbook()
        ws = wb.active
        ws.title = "坟墓审核汇总表"
        ws["A1"] = "示例段第一批坟墓迁移补偿审核汇总表"
        ws["A2"], ws["B2"], ws["C2"], ws["D2"] = "序号", "行政村", "墓穴规格", "穴数"
        ws["E2"], ws["F2"], ws["G2"], ws["H2"], ws["I2"] = "备注", "送审金额（元）", "", "", "审核金额（元）"
        ws["A3"], ws["B3"], ws["D3"] = 1, "示例村委会", 10
        _money(ws["F3"])
        ws["F3"] = 40000.0
        _money(ws["I3"])
        ws["I3"] = 39000.0
        ws["A4"], ws["D4"] = "合计", 10
        _money(ws["F4"])
        ws["F4"] = 40000.0
        _money(ws["I4"])
        ws["I4"] = 39000.0
        ws.print_area = "A2:I4"
        p = self.root / "坟墓迁移补偿审核表.xlsx"
        wb.save(p)
        wb.close()

        info, items = self._inspect(p)
        self.assertEqual(info["kind"], "grave")
        self.assertEqual(info["submitted"], 40000)
        self.assertEqual(info["audited"], 39000)
        self.assertNotIn("MONEY_NUMBER_FORMAT", self._codes(items))
        self.assertNotIn("UNKNOWN_AUDIT_LAYOUT", self._codes(items))

    # 2) 删除青苗块后竹果木移列 + 辅助列真实隐藏
    def _land_after_crop_block_removed(self) -> Path:
        wb = Workbook()
        s = wb.active
        s.title = "补偿审核汇总表"
        s["A1"] = "示例段第一批征收土地及地上竹果木补偿审核汇总表"
        s["A2"], s["B2"], s["C2"] = "序号", "行政村", "名称"
        s["D2"], s["R2"], s["AD2"] = "征地及留用地补偿", "竹果木补偿", "合计"
        s["D3"], s["K3"], s["R3"], s["U3"] = "送审", "审核", "送审", "审核"
        s["AD3"], s["AE3"], s["AF3"] = "送审金额(元)", "审核金额(元)", "核增减(元)"
        s["D4"], s["E4"], s["F4"] = "面积（亩）", "标准（元/亩）", "金额(元)"
        s["J4"], s["R4"], s["S4"], s["T4"] = "总金额(元)", "面积（亩）", "数量", "金额（元）"
        s["U4"], s["V4"], s["W4"] = "面积（亩）", "数量", "金额（元）"
        s.merge_cells("D3:J3")
        s.merge_cells("K3:Q3")
        s.merge_cells("R3:T3")
        s.merge_cells("U3:W3")
        s["A6"], s["B6"], s["C6"] = 1, "示例村委会", "林地"
        s["D6"], s["E6"], s["F6"], s["J6"] = 1.0, 28000, 28000.0, 28000.0
        s["R6"], s["S6"], s["T6"] = 1.0, 1.0, 2000.0
        s["AD6"], s["AE6"], s["AF6"] = 30000.0, 30000.0, 0.0
        for col in ("F", "J", "T", "AD", "AE", "AF"):
            _money(s[f"{col}6"])
            _money(s[f"{col}9"])
        s["A9"] = "合计"
        s["D9"], s["F9"], s["J9"], s["R9"], s["S9"], s["T9"] = 1.0, 28000.0, 28000.0, 1.0, 1.0, 2000.0
        s["AD9"], s["AE9"], s["AF9"] = 30000.0, 30000.0, 0.0
        s.print_area = "A2:AF9"

        d = wb.create_sheet("补偿审核明细表")
        d["A1"] = "示例段第一批征收土地及地上竹果木补偿审核明细表"
        d["A2"], d["B2"], d["C2"] = "土地测量地号", "土地权利人/户主", "征地及留用地补偿"
        d["C3"], d["P3"], d["AD2"], d["AJ2"], d["AQ2"], d["AT2"] = "送审", "审核", "竹果木补偿", "审核", "补偿金额合计", "备注"
        d["C4"], d["J4"], d["L4"], d["O4"] = "征地面积（亩）", "土地补偿", "留用地补偿", "金额（元）"
        d["J5"], d["K5"] = "标准（元/亩）", "金额（元）"
        d["AD4"], d["AE4"], d["AF4"], d["AG4"], d["AH4"], d["AI4"] = (
            "面积（亩）", "品名", "规格", "标准（元/单位）", "数量", "金额（元）")
        d["AU5"], d["AV5"], d["AW2"], d["AX5"], d["AY5"] = (
            "林木送审地类归属", "林木审核地类归属", "留用地比例（据本批依据填写）", "行政村（汇总对应）", "地类/汇总类别（依据明细）")
        d["A6"], d["B6"], d["C6"], d["H6"] = "SYN1", "甲", 1.0, 1.0
        d["J6"], d["K6"], d["L6"], d["M6"], d["N6"], d["O6"] = 28000, 28000.0, 0.1, 161334, 16133.4, 44133.4
        d["AD6"], d["AE6"], d["AF6"], d["AG6"], d["AH6"], d["AI6"] = (
            1.0, "杂木", "成片栽种", 2000, 1.0, 2000.0)
        d["AU6"], d["AV6"], d["AX6"], d["AY6"] = "林地", "林地", "示例村委会", "林地"
        for col in ("K", "O", "AI"):
            _money(d[f"{col}6"])
        d["A9"] = "合计"
        d.print_area = "A2:AS9"
        for col in ("D", "I", "Q", "V", "AT", "AU", "AV", "AW", "AX", "AY"):
            d.column_dimensions[col].hidden = True
        p = self.root / "示例段第一批征收土地及地上竹果木补偿审核表.xlsx"
        wb.save(p)
        wb.close()
        return p

    def test_moved_tree_block_is_recognised_and_crop_is_not_invented(self) -> None:
        p = self._land_after_crop_block_removed()
        info, items = self._inspect(p)
        self.assertEqual(info["kind"], "land")
        self.assertTrue(info["has_tree"], msg="移列后的竹果木必须识别")
        self.assertFalse(info["has_land_crop"])
        self.assertFalse(info["has_pond"])
        self.assertEqual(info["submitted"], 30000)
        self.assertEqual(info["audited"], 30000)
        self.assertNotIn("AUX_COL_VISIBLE", self._codes(items))
        self.assertNotIn("UNKNOWN_AUDIT_LAYOUT", self._codes(items))

    def test_missing_aux_columns_is_a_hint_not_an_error(self) -> None:
        p = self._land_after_crop_block_removed()
        wb = load_workbook(p)
        d = wb["补偿审核明细表"]
        for col in ("AU", "AV", "AW", "AX", "AY"):
            d[f"{col}2"] = None
            d[f"{col}4"] = None
            d[f"{col}5"] = None
        wb.save(p)
        wb.close()
        info, items = self._inspect(p)
        codes = self._codes(items)
        self.assertIn("AUX_COLUMNS_NOT_FOUND", codes)
        self.assertNotIn("AUX_COL_VISIBLE", codes)

    # 3) 隐藏栏的 #REF! 仍被抓到；标准栏 General 不误报金额格式
    def test_hidden_broken_reference_and_standard_column(self) -> None:
        p = self._land_after_crop_block_removed()
        wb = load_workbook(p)
        s = wb["补偿审核汇总表"]
        s["Z6"] = "=SUMIFS(补偿审核明细表!#REF!)"
        s["Z9"] = "=SUM(Z6:Z8)"
        s["Z9"] = "#REF!"
        wb.save(p)
        wb.close()
        info, items = self._inspect(p)
        codes = self._codes(items)
        self.assertIn("EXCEL_ERROR_VAL", codes)
        self.assertIn("BROKEN_FORMULA_REFERENCE", codes)
        self.assertNotIn("MONEY_NUMBER_FORMAT", codes, msg="标准栏为 General 时不得当金额误报")

    # 4) 真实辅助列未隐藏 -> ERROR
    def test_real_aux_column_visible_is_an_error(self) -> None:
        p = self._land_after_crop_block_removed()
        wb = load_workbook(p)
        d = wb["补偿审核明细表"]
        d.column_dimensions["AX"].hidden = False
        wb.save(p)
        wb.close()
        info, items = self._inspect(p)
        self.assertIn("AUX_COL_VISIBLE", self._codes(items))

    # 5) 布局完全无法识别 -> 明确失败，不默认“无该类”
    def test_unrecognised_layout_fails_explicitly(self) -> None:
        wb = Workbook()
        ws = wb.active
        ws.title = "补偿审核汇总表"
        ws["A1"] = "未知版式表"
        ws["A5"] = "甲"
        ws["B5"] = "乙"
        wb.create_sheet("补偿审核明细表")
        p = self.root / "未知版式审核表.xlsx"
        wb.save(p)
        wb.close()
        info, items = self._inspect(p)
        self.assertIn("UNKNOWN_AUDIT_LAYOUT", self._codes(items))
        self.assertFalse(info.get("categories_known", False))

    # 6) 主屋资格材料内部映射：出现安置计价事项才点名
    def test_house_requirements_only_triggered_by_resettlement_items(self) -> None:
        prof = json.loads(EXAMPLE_PROFILE.read_text(encoding="utf-8"))
        prof["checklist"]["house_requirements"] = [
            {"id": "a", "label": "主屋户主身份证", "patterns": ["户主身份证"], "evidence": "身份证扫描件"},
            {"id": "b", "label": "所有家庭成员户口簿", "patterns": ["户口簿"], "evidence": "户口簿扫描件"},
        ]
        self.assertEqual(batch_lint.house_requirement_gaps(prof, ["普通附着物补偿"]), [])
        gaps = batch_lint.house_requirement_gaps(prof, ["房屋货币式安置，搬迁费按户计"])
        self.assertEqual([g["label"] for g in gaps], ["主屋户主身份证", "所有家庭成员户口簿"])
        self.assertFalse(any(g["named"] for g in gaps))
        gaps2 = batch_lint.house_requirement_gaps(prof, ["房屋货币式安置", "已收户主身份证、户口簿"])
        self.assertTrue(all(g["named"] for g in gaps2))


class CrossRowMappingTests(unittest.TestCase):
    """× 与意见的覆盖联动：说明列条号或 Profile 内部映射，二者必居其一。"""

    def setUp(self):
        parent = os.environ.get("LAND_AUDIT_TEST_DIR")
        if not parent:
            raise RuntimeError("Set LAND_AUDIT_TEST_DIR to session scratch dir")
        self.tmp = tempfile.TemporaryDirectory(dir=parent)
        self.root = Path(self.tmp.name)
        self.profile = json.loads(EXAMPLE_PROFILE.read_text(encoding="utf-8"))
        self.profile["checklist"]["cross_row_map"] = [
            {
                "rows": [38],
                "row_match": ["征地补偿安置协议书"],
                "anchor_any": ["协议书"],
                "scope": "协议整卷未报送",
            }
        ]
        self.profile_p = self.root / "profile.json"
        self.profile_p.write_text(json.dumps(self.profile, ensure_ascii=False), encoding="utf-8")

    def tearDown(self):
        self.tmp.cleanup()

    def test_cross_row_mapping_variants(self) -> None:
        from docx import Document

        profile = json.loads(self.profile_p.read_text(encoding="utf-8"))
        batch = self.root / "batch"
        batch.mkdir()
        (batch / "示例段第一批征收土地补偿审核表.xlsx").write_bytes(b"")
        # 需要一个真实可过 lint 的三件套：直接用最小合成批次
        src = self.root / "src"
        src.mkdir()
        wb = Workbook()
        ws = wb.active
        ws["A1"] = "示例高速东段第一批土地补偿统计表"
        ws["A3"] = "村（居）委会：示例村委会"
        ws["A4"], ws["B4"] = "土地测量地号", "户主"
        ws["C6"], ws["D6"], ws["J6"], ws["K6"] = "合计面积", "农用地", "补偿标准", "补偿金额"
        ws["L6"], ws["M6"], ws["N6"], ws["O6"] = "留用地面积", "留用地标准", "留用地金额", "小计"
        ws["AC6"] = "合计金额"
        ws.merge_cells("A4:A6")
        ws["A7"], ws["B7"], ws["C7"], ws["D7"] = "SYN1", "示例户", 1.0, 1.0
        ws["J7"], ws["K7"], ws["L7"], ws["M7"], ws["N7"], ws["O7"] = 10000.0, 10000.0, 0.15, 20000.0, 3000.0, 13000.0
        ws["AC7"] = 13000.0
        ws["A8"], ws["AC8"] = "合计", 13000.0
        wb.save(src / "示例高速东段第一批土地补偿汇总表.xlsx")
        wb.close()
        shutil = __import__("shutil")
        shutil.rmtree(batch)

        work, out = self.root / "work", self.root / "out"
        rc = run_batch.main([
            "stage1", "--source", str(src), "--out", str(out), "--work", str(work),
            "--profile", str(EXAMPLE_PROFILE), "--recalc", "none",
        ])
        self.assertEqual(rc, 0)
        chk = out / "征地拆迁资料符合性核查表（改）.xlsx"

        def set_marks(row_d, note):
            from openpyxl import load_workbook as lw

            wb2 = lw(chk)
            wb2["资料符合性核查表"][f"E{row_d}"] = "×"
            wb2["资料符合性核查表"][f"F{row_d}"] = note
            wb2.save(chk)
            wb2.close()

        md = self.root / "f.md"
        md.write_text("## 合规性审查\n1.未附征地补偿安置协议书，请补充完善。\n", encoding="utf-8")
        self.assertEqual(run_batch.main([
            "stage2", "--work", str(work), "--out", str(out), "--findings", str(md),
            "--profile", str(self.profile_p), "--recalc", "none", "--force",
        ]), 0)

        # a) 无说明、Profile 无内部映射 -> 必须报缺映射
        set_marks(38, None)
        codes = {x["code"] for x in batch_lint.lint_target(out, EXAMPLE_PROFILE)["findings"]}
        self.assertIn("CROSS_ROW_WITHOUT_MAPPING", codes)

        # b) 命中 Profile 内部映射 -> 不报缺映射
        res = batch_lint.lint_target(out, self.profile_p)
        codes = {x["code"] for x in res["findings"]}
        self.assertNotIn("CROSS_ROW_WITHOUT_MAPPING", codes)

        # c) 内部映射指向的意见里没有对应锚点 -> 报不一致（换新 --out，避免覆盖被人工改过的核查表）
        bad_md = self.root / "bad.md"
        bad_md.write_text("## 合规性审查\n1.红线图未加盖测绘公司公章，请完善。\n", encoding="utf-8")
        out2 = self.root / "out2"
        self.assertEqual(run_batch.main([
            "stage2", "--work", str(work), "--out", str(out2), "--findings", str(bad_md),
            "--profile", str(self.profile_p), "--recalc", "none", "--force",
        ]), 0)
        chk2 = out2 / "征地拆迁资料符合性核查表（改）.xlsx"
        from openpyxl import load_workbook as lw

        wb2 = lw(chk2)
        wb2["资料符合性核查表"]["E38"] = "×"
        wb2["资料符合性核查表"]["F38"] = None
        wb2.save(chk2)
        wb2.close()
        codes = {x["code"] for x in batch_lint.lint_target(out2, self.profile_p)["findings"]}
        self.assertIn("CROSS_ROW_MAPPING_UNMATCHED", codes)

        # d) 说明列写明条号 -> 通过
        wb2 = lw(chk2)
        wb2["资料符合性核查表"]["F38"] = "（见意见第1条）"
        wb2.save(chk2)
        wb2.close()
        codes = {x["code"] for x in batch_lint.lint_target(out2, self.profile_p)["findings"]}
        self.assertNotIn("CROSS_ROW_WITHOUT_MAPPING", codes)
        self.assertNotIn("CROSS_ROW_MAPPING_UNMATCHED", codes)


if __name__ == "__main__":
    unittest.main()
