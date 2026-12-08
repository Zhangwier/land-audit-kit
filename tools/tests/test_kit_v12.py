"""Synthetic regressions for project profiles, generators, batch_lint, and v1.2 enhancements."""
from __future__ import annotations

from decimal import Decimal
import json
import os
from pathlib import Path
import re
import sys
import tempfile
import unittest

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

TOOLS = Path(__file__).resolve().parents[1]
ROOT = TOOLS.parent
sys.path.insert(0, str(TOOLS))

import batch_lint
import build_audit_table
import fill_checklist
import land_summary
import print_layout
import public_check
import render_opinion
import run_batch

EXAMPLE_PROFILE = ROOT / "examples" / "project_profile.example.json"
W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def make_synthetic_land_table(
    path: Path,
    title_prefix: str,
    table_category: str,
    *,
    crop_amt: float = 0.0,
    pond_amt: float = 0.0,
    tree_amt: float = 0.0,
    land_amt: float = 1000.0,
    res_amt: float = 200.0,
) -> Path:
    """Create a minimal synthetic land workbook with cached numeric outputs for lint tests."""
    wb = load_workbook(ROOT / "templates" / "土地_青苗竹果木.xlsx")
    det = wb["补偿审核明细表"]
    sum_ws = wb["补偿审核汇总表"]
    total = round(land_amt + res_amt + crop_amt + pond_amt + tree_amt, 2)

    det["A6"] = "SYN001"
    det["B6"] = "合成权利人"
    det["C6"] = 1.0
    det["K6"] = land_amt
    det["N6"] = res_amt
    det["O6"] = round(land_amt + res_amt, 2)
    det["P6"] = 1.0
    det["X6"] = land_amt
    det["AA6"] = res_amt
    det["AB6"] = round(land_amt + res_amt, 2)
    det["AC6"] = 0.0
    if crop_amt > 0:
        det["AD6"] = 0.5
        det["AG6"] = crop_amt
        det["AO6"] = crop_amt
    if pond_amt > 0:
        det["AH6"] = 0.2
        det["AJ6"] = pond_amt
        det["AR6"] = pond_amt
    if tree_amt > 0:
        det["AU6"] = 0.1
        det["AY6"] = 5
        det["AZ6"] = tree_amt
        det["BF6"] = tree_amt
    det["AS6"] = round(crop_amt + pond_amt, 2)
    det["BH6"] = total
    det["BI6"] = total
    det["BJ6"] = 0.0
    det["BO6"] = "合成村"
    det["BP6"] = "农用地"
    for col in ("BL", "BM", "BN", "BO", "BP"):
        det.column_dimensions[col].hidden = True
    # 与制表器输出保持一致：手动分列符清空、打印区域按可见大分区多段。
    # （单段整表会被 Excel 自动横切大分区，正是 DETAIL_SINGLE_PRINT_RUN 要拦的退化解。）
    det.col_breaks.brk = []
    det_runs = build_audit_table._section_print_runs(
        [c for c in build_audit_table._col_span("A", "BK") if not det.column_dimensions[c].hidden],
        build_audit_table.LAND_DET_PRINT_SECTIONS,
        tail_section=build_audit_table.LAND_DET_TAIL,
    )
    det.print_area = ",".join(
        f"'补偿审核明细表'!${first}$2:${last}$9" for first, last in det_runs
    )

    sum_ws["B6"] = "合成村"
    sum_ws["C6"] = "农用地"
    sum_ws["AD6"] = total
    sum_ws["AE6"] = total
    sum_ws["AF6"] = 0.0
    sum_ws["AD9"] = total
    sum_ws["AE9"] = total
    sum_ws["AF9"] = 0.0
    sum_ws.print_area = "'补偿审核汇总表'!$A$2:$AF$9"

    for ws, suffix in ((sum_ws, "审核汇总表"), (det, "审核明细表")):
        heading = f"{title_prefix}{table_category}{suffix}"
        ws["A1"] = heading
        ws["A1"].font = Font(name="宋体", size=22, bold=True)
        ws.oddHeader.center.text = heading
        ws.oddHeader.center.font = "宋体,Bold"
        ws.oddHeader.center.size = 22
    wb.save(path)
    wb.close()
    return path


class KitV12Tests(unittest.TestCase):
    def setUp(self):
        parent = os.environ.get("LAND_AUDIT_TEST_DIR")
        if not parent:
            raise RuntimeError("Set LAND_AUDIT_TEST_DIR to session scratch dir")
        self.tmp = tempfile.TemporaryDirectory(dir=parent)
        self.root = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def _base_payment_spec(self, categories, batch="东段第一批", submitted="1200.00", findings=None):
        return {
            "stage": "PAYMENT",
            "categories": categories,
            "batch": batch,
            "audit_date": "2026-11-24",
            "amounts": {"submitted": submitted, "audited": submitted, "delta": "0.00"},
            "overview_summary": f"根据本批送审资料，{batch}已完成征地面积1.0000亩，送审补偿金额为{submitted}元，其中：",
            "overview_items": [
                {"text": f"（一）征收土地1.0000亩，土地补偿1000.00元，留用地补偿200.00元，合计{submitted}元。", "amount": submitted},
            ],
            "bases": [
                "《示例补偿标准》（示政〔2024〕1号）",
                "《征地补偿安置协议书》",
                "《地上青苗征收补偿协议》",
            ],
            "findings": findings if findings is not None else [],
        }

    def test_render_opinion_two_item_and_three_item_and_pure_land(self):
        # 1) 2-item (land + pond)
        out2 = self.root / "two.docx"
        spec2 = self._base_payment_spec(["land", "pond"], batch="东段第一批", submitted="1500.00")
        spec2["overview_items"] = [
            {"text": "（一）征收土地1.0000亩，合计1200.00元。", "amount": "1200.00"},
            {"text": "（二）鱼塘水面0.2000亩，补偿300.00元。", "amount": "300.00"},
        ]
        res2 = render_opinion.build_opinion(spec2, out2, EXAMPLE_PROFILE)
        self.assertEqual(res2["opinion_category"], "征收土地及基础青苗补偿")
        d2 = Document(str(out2))
        self.assertEqual(d2.paragraphs[2].text, "东段第一批征收土地")
        self.assertEqual(d2.paragraphs[3].text, "及基础青苗补偿")
        self.assertEqual(d2.paragraphs[23].text, "东段第一批征收土地及基础青苗补偿")
        self.assertEqual(d2.paragraphs[24].text, "的审核意见")
        # 封面日期前统一补了第二个 2.0 倍行距空段（与用户手工调整的第五十四批一致），
        # 日期之后的段落索引整体 +1（日期 42→43、正文标题 44/45→45/46、委托句 48→49）。
        self.assertEqual(d2.paragraphs[45].text, "东段第一批征收土地及基础青苗补偿")
        self.assertEqual(d2.paragraphs[46].text, "的审核意见")
        self.assertEqual(d2.paragraphs[43].text, "二○二六年十一月二十四日")
        self.assertEqual(d2.paragraphs[43].alignment, WD_ALIGN_PARAGRAPH.RIGHT)
        self.assertNotIn("鱼塘搬迁", "\n".join(p.text for p in d2.paragraphs))

        # Check underlines & eastAsia on entrust sentence and amounts
        p29_ul = [r.text for r in d2.paragraphs[29].runs if r.font.underline]
        self.assertEqual(p29_ul, ["壹仟伍佰元整", "1500.00"])
        p_entrust = d2.paragraphs[49]
        self.assertEqual([r.text for r in p_entrust.runs if r.font.underline], ["东段第一批征收土地及基础青苗补偿请款资料"])
        for r in p_entrust.runs:
            rfonts = r._element.rPr.find(f"{W_NS}rFonts")
            self.assertIsNotNone(rfonts)
            self.assertEqual(rfonts.get(f"{W_NS}eastAsia"), "仿宋")
        _, issues = public_check.office_text(out2)
        self.assertEqual(issues, [])

        # 2) 3-item (land + crop + tree)
        out3 = self.root / "three.docx"
        spec3 = self._base_payment_spec(["land", "crop", "tree"], batch="东段第二批", submitted="1200.00")
        res3 = render_opinion.build_opinion(spec3, out3, EXAMPLE_PROFILE)
        self.assertEqual(res3["opinion_category"], "征收土地、基础青苗及地上竹果木补偿")
        d3 = Document(str(out3))
        self.assertEqual(d3.paragraphs[2].text, "东段第二批征收土地、基础青苗")
        self.assertEqual(d3.paragraphs[3].text, "及地上竹果木补偿")
        self.assertEqual(d3.paragraphs[23].text, "东段第二批征收土地、基础青苗")
        self.assertEqual(d3.paragraphs[24].text, "及地上竹果木补偿的审核意见")

        # 3) Pure land drops crop basis automatically
        out1 = self.root / "pure_land.docx"
        spec1 = self._base_payment_spec(["land"], batch="东段第三批", submitted="1200.00")
        render_opinion.build_opinion(spec1, out1, EXAMPLE_PROFILE)
        d1 = Document(str(out1))
        full1 = "\n".join(p.text for p in d1.paragraphs)
        self.assertNotIn("基础青苗", full1)
        self.assertNotIn("地上青苗征收补偿协议", full1)
        self.assertIn("2.《征地补偿安置协议书》", full1)

        # 4) Grave
        out_g = self.root / "grave.docx"
        spec_g = self._base_payment_spec(["grave"], batch="东段第四批", submitted="1200.00")
        res_g = render_opinion.build_opinion(spec_g, out_g, EXAMPLE_PROFILE)
        self.assertEqual(res_g["opinion_category"], "坟墓迁移补偿")
        dg = Document(str(out_g))
        # 坟墓封面：第 2 行「批次 + 坟墓迁移补偿」，第 3 行为空段落（2026-12 口径）。
        self.assertEqual(dg.paragraphs[2].text, "东段第四批坟墓迁移补偿")
        self.assertEqual(dg.paragraphs[3].text, "")
        self.assertEqual(dg.paragraphs[23].text, "东段第四批坟墓迁移补偿")
        self.assertEqual(dg.paragraphs[24].text, "的审核意见")

    def test_render_opinion_sorting_suppression_overview_mismatch_and_initial(self):
        out = self.root / "sorted.docx"
        spec = self._base_payment_spec(
            ["land", "crop"],
            findings=[
                {"text": "土地测绘拼图（红线图）未加盖测绘公司的公章，请完善"},
                {"text": "青苗现场照片不清晰（扫描件P8），请补充"},
                {"text": "张三身份证有效期已过期，请核实"},
                {"text": "与李四签订的地上青苗补偿协议（扫描件P11）金额不一致，请核实"},
                {"text": "征地补偿安置协议书（扫描件P2）收款户名不一致，请核实"},
                {"text": "协议签署日期空白未填，请补充"},
                {"text": "王五银行卡附件缺失（扫描件P15），请补充"},
            ],
        )
        res = render_opinion.build_opinion(spec, out, EXAMPLE_PROFILE)
        self.assertEqual(res["suppressed_count"], 2)
        self.assertEqual(res["findings_count"], 5)
        doc = Document(str(out))
        txt = "\n".join(p.text for p in doc.paragraphs)
        self.assertNotIn("身份证有效期", txt)
        self.assertNotIn("签署日期空白", txt)
        i_s = next(i for i, p in enumerate(doc.paragraphs) if p.text.strip() == "（一）合规性审查")
        i_e = next(i for i, p in enumerate(doc.paragraphs) if p.text.strip() == "（二）补偿费用审核")
        items = [p.text for p in doc.paragraphs[i_s + 1 : i_e] if p.text.strip()]
        self.assertTrue(items[0].startswith("1.征地补偿安置协议书（扫描件P2）"))
        self.assertTrue(items[1].startswith("2.与李四签订的地上青苗补偿协议（扫描件P11）"))
        self.assertTrue(items[2].startswith("3.青苗现场照片"))
        self.assertTrue(items[3].startswith("4.王五银行卡"))
        self.assertTrue(items[4].startswith("5.土地测绘拼图"))
        for it in items:
            self.assertTrue(it.endswith("。"))

        # Overview breakdown sum mismatch raises ValueError
        bad_spec = self._base_payment_spec(["land", "crop"], submitted="1200.00")
        bad_spec["overview_items"][0]["amount"] = "999.00"
        with self.assertRaises(ValueError):
            render_opinion.build_opinion(bad_spec, self.root / "bad.docx", EXAMPLE_PROFILE)

        # INITIAL stage rendering
        init_out = self.root / "init.docx"
        init_spec = {
            "stage": "INITIAL",
            "categories": ["land", "crop"],
            "batch": "东段第五批",
            "audit_date": "2026-11-24",
            "findings": ["与王五登记面积不一致（0.1000亩与0.2000亩），两者不一致，请核实"],
        }
        render_opinion.build_opinion(init_spec, init_out, EXAMPLE_PROFILE)
        di = Document(str(init_out))
        self.assertEqual(di.paragraphs[0].text, "示例高速东段第五批征收土地及基础青苗补偿初审意见")
        self.assertEqual(di.paragraphs[-1].text, "2026年11月24日")

    def test_fill_checklist_grave_pond_and_validations(self):
        # 1) Grave PAYMENT checklist
        grave_out = self.root / "grave_chk.xlsx"
        res_g = fill_checklist.fill_checklist(
            {
                "stage": "PAYMENT",
                "categories": ["grave"],
                "batch": "东段第四批",
                "rows": {
                    "68": {"scan": "√"},
                    "69": {"scan": "√"},
                    "70": {"scan": "√"},
                    "71": {"scan": "√"},
                    "72": {"scan": "√"},
                    "73": {"scan": "√"},
                    "74": {"electronic": "√"},
                },
            },
            grave_out,
            EXAMPLE_PROFILE,
        )
        self.assertEqual(res_g["visible_rows"], list(range(67, 75)))
        wb = load_workbook(grave_out)
        self.assertEqual(wb.sheetnames, ["资料符合性核查表"])
        self.assertEqual(wb.active.title, "资料符合性核查表")
        ws = wb["资料符合性核查表"]
        for r in range(7, 67):
            self.assertTrue(ws.row_dimensions[r].hidden)
        for r in range(67, 75):
            self.assertFalse(ws.row_dimensions[r].hidden)
        self.assertEqual(ws["A67"].value, "征地拆迁审核\n资料")
        self.assertIn("A67:A74", {str(m) for m in ws.merged_cells.ranges})
        for hr in (22, 28, 35, 58, 66):
            self.assertNotIn("【批次】", str(ws.cell(hr, 3).value or ""))
        wb.close()
        _, issues = public_check.office_text(grave_out)
        self.assertEqual(issues, [])

        # 2) Land + pond (no land crop) hides row 39 and tree rows 44..50
        pond_out = self.root / "pond_chk.xlsx"
        res_p = fill_checklist.fill_checklist(
            {
                "stage": "PAYMENT",
                "categories": ["land", "pond"],
                "has_land_crop": False,
                "batch": "东段第一批",
                "rows": {
                    "38": {"scan": "√"},
                    "40": {"electronic": "√", "scan": "√"},
                    "41": {"scan": "√"},
                    "42": {"scan": "√"},
                    "43": {"scan": "√"},
                    "52": {"scan": "√"},
                    "53": {"electronic": "√", "scan": "√"},
                    "54": {"scan": "√"},
                    "55": {"scan": "√"},
                    "56": {"scan": "√"},
                    "58": {"electronic": "√"},
                },
            },
            pond_out,
            EXAMPLE_PROFILE,
        )
        self.assertNotIn(39, res_p["visible_rows"])
        self.assertIn(52, res_p["visible_rows"])
        wb_p = load_workbook(pond_out)
        self.assertTrue(wb_p["资料符合性核查表"].row_dimensions[39].hidden)
        wb_p.close()

        # 3) Reject scan-only row ticked in electronic col, and hidden row ticked
        with self.assertRaises(ValueError):
            fill_checklist.fill_checklist(
                {"stage": "PAYMENT", "categories": ["land", "pond"], "has_land_crop": False,
                 "batch": "东段第一批", "rows": {"41": {"electronic": "√"}}},
                self.root / "bad_scan.xlsx",
                EXAMPLE_PROFILE,
            )
        with self.assertRaises(ValueError):
            fill_checklist.fill_checklist(
                {"stage": "PAYMENT", "categories": ["land", "pond"], "has_land_crop": False,
                 "batch": "东段第一批", "rows": {"39": {"scan": "√"}}},
                self.root / "bad_hidden.xlsx",
                EXAMPLE_PROFILE,
            )

    def _build_clean_batch(self, folder: Path, categories=("land", "pond"), has_land_crop=False) -> tuple[Path, Path, Path]:
        folder.mkdir(parents=True, exist_ok=True)
        batch = "东段第一批"
        cat_meta = render_opinion.resolve_category_meta(list(categories), render_opinion.load_profile(EXAMPLE_PROFILE))
        pond_amt = 300.0 if "pond" in categories else 0.0
        crop_amt = 200.0 if has_land_crop else 0.0
        tree_amt = 100.0 if "tree" in categories else 0.0
        total = round(1200.0 + pond_amt + crop_amt + tree_amt, 2)
        total_str = f"{total:.2f}"

        audit_p = make_synthetic_land_table(
            folder / f"示例高速{batch}{cat_meta['table_category']}审核表.xlsx",
            f"示例高速{batch}",
            cat_meta["table_category"],
            crop_amt=crop_amt,
            pond_amt=pond_amt,
            tree_amt=tree_amt,
        )

        items = [{"text": "（一）征收土地1.0000亩，土地补偿1000.00元，留用地补偿200.00元，合计1200.00元。", "amount": "1200.00"}]
        if has_land_crop:
            items.append({"text": f"（二）基础青苗0.5000亩，补偿{crop_amt:.2f}元。", "amount": f"{crop_amt:.2f}"})
        if "pond" in categories:
            idx_lbl = "（三）" if has_land_crop else "（二）"
            items.append({"text": f"{idx_lbl}鱼塘水面0.2000亩，补偿{pond_amt:.2f}元。", "amount": f"{pond_amt:.2f}"})
        if "tree" in categories:
            items.append({"text": f"（四）竹果木0.1000亩，补偿{tree_amt:.2f}元。", "amount": f"{tree_amt:.2f}"})

        opinion_p = folder / f"示例高速{batch}{cat_meta['opinion_category']}的审核意见.docx"
        render_opinion.build_opinion(
            {
                "stage": "PAYMENT",
                "categories": list(categories),
                "batch": batch,
                "audit_date": "2026-11-24",
                "amounts": {"submitted": total_str, "audited": total_str, "delta": "0.00"},
                "overview_summary": f"根据本批送审资料，{batch}已完成征地面积1.0000亩，送审补偿金额为{total_str}元，其中：",
                "overview_items": items,
                "bases": ["《示例补偿标准》（示政〔2024〕1号）", "《征地补偿安置协议书》", "《地上青苗征收补偿协议》"],
                "findings": ["征收土地红线图未加盖测绘公司的公章，请完善。"],
            },
            opinion_p,
            EXAMPLE_PROFILE,
        )

        rows = {
            "38": {"scan": "√"},
            "40": {"electronic": "√", "scan": "√"},
            "41": {"scan": "√"},
            "42": {"scan": "√"},
            "43": {"scan": "√"},
            "58": {"electronic": "√"},
        }
        if has_land_crop:
            rows["39"] = {"scan": "√"}
        if "pond" in categories:
            for r in ("52", "53", "54", "55", "56"):
                rows[r] = {"scan": "√"}
        if "tree" in categories:
            for r in ("45", "46", "47", "48", "49"):
                rows[r] = {"scan": "√"}
            # 竹果木补偿协议书（第50行）在含竹果木批次同样可见，必须勾选
            rows["50"] = {"scan": "√"}
        chk_p = folder / "征地拆迁资料符合性核查表（改）.xlsx"
        fill_checklist.fill_checklist(
            {
                "stage": "PAYMENT",
                "categories": list(categories),
                "has_land_crop": has_land_crop,
                "batch": batch,
                "rows": rows,
            },
            chk_p,
            EXAMPLE_PROFILE,
        )
        return opinion_p, audit_p, chk_p

    def test_batch_lint_passes_clean_batch_and_catches_all_traps(self):
        clean_dir = self.root / "clean_batch"
        self._build_clean_batch(clean_dir, categories=("land", "pond"), has_land_crop=False)
        res = batch_lint.lint_target(clean_dir, EXAMPLE_PROFILE)
        self.assertEqual(res["errors"], 0, msg=json.dumps(res["findings"], ensure_ascii=False))
        self.assertEqual(res["overall"], "pass")
        self.assertEqual(batch_lint.main([str(clean_dir), "--profile", str(EXAMPLE_PROFILE)]), 0)

        # Case 1: Missing underline on amount & entrust sentence + missing eastAsia
        d1 = self.root / "bad_underline"
        op1, _, _ = self._build_clean_batch(d1)
        doc = Document(str(op1))
        for r in doc.paragraphs[29].runs:
            r.font.underline = False
        # 封面日期前多了一个空段，正文索引整体 +1；按文本定位委托句，不再写死索引
        entrust_p = next(p for p in doc.paragraphs if p.text.startswith("受贵单位委托"))
        for r in entrust_p.runs:
            r.font.underline = False
            rf = r._element.rPr.find(f"{W_NS}rFonts")
            if rf is not None:
                rf.attrib.pop(f"{W_NS}eastAsia", None)
        doc.save(str(op1))
        codes1 = {x["code"] for x in batch_lint.lint_target(d1, EXAMPLE_PROFILE)["findings"]}
        self.assertIn("MISSING_AMOUNT_UNDERLINE", codes1)
        self.assertIn("MISSING_ENTRUST_UNDERLINE", codes1)
        self.assertIn("MISSING_EASTASIA_FONT", codes1)

        # Case 2: Wrong 2-item '、' and wrong title split
        d2 = self.root / "bad_conjunction"
        op2, _, _ = self._build_clean_batch(d2)
        doc = Document(str(op2))
        doc.paragraphs[23].runs[0].text = "东段第一批征收土地、基础青苗"
        doc.paragraphs[24].runs[0].text = "补偿的审核意见"
        doc.save(str(op2))
        codes2 = {x["code"] for x in batch_lint.lint_target(d2, EXAMPLE_PROFILE)["findings"]}
        self.assertIn("BAD_TITLE_SPLIT_2", codes2)
        op2.rename(d2 / "示例高速东段第一批征收土地、基础青苗补偿的审核意见.docx")
        codes2b = {x["code"] for x in batch_lint.lint_target(d2, EXAMPLE_PROFILE)["findings"]}
        self.assertIn("BAD_CONJUNCTION_2", codes2b)

        # Case 3: Checklist initial visible, stale batch in row 74, scan-only in electronic, row 39 not hidden, row 48 ticked
        d3 = self.root / "bad_checklist"
        _, _, chk3 = self._build_clean_batch(d3)
        wb = load_workbook(chk3)
        ws = wb["资料符合性核查表"]
        ws.row_dimensions[7].hidden = False
        ws.row_dimensions[39].hidden = False
        ws["E39"] = "√"
        ws["E48"] = "√"
        ws["D41"] = "√"
        ws["E41"] = None
        ws["C74"] = "东段第九十九批坟墓迁移补偿统计表"
        wb.save(chk3)
        wb.close()
        codes3 = {x["code"] for x in batch_lint.lint_target(d3, EXAMPLE_PROFILE)["findings"]}
        self.assertTrue({"INITIAL_BLOCK_VISIBLE", "ROW39_NOT_HIDDEN", "TREE_ROW_ON_NO_TREE",
                         "SCAN_ROW_IN_ELECTRONIC", "CROSS_BATCH"} <= codes3)

        # Case 4: Suppressed findings, forbidden text, uppercase mismatch, overview sum mismatch, '×' with '无'
        d4 = self.root / "bad_opinion_text"
        op4, _, chk4 = self._build_clean_batch(d4)
        doc = Document(str(op4))
        doc.paragraphs[29].runs[1].text = "玖佰元整"
        i_ov = next(i for i, p in enumerate(doc.paragraphs) if p.text.startswith("（一）征收土地"))
        doc.paragraphs[i_ov].runs[0].text = "（一）征收土地1.0000亩，合计999.00元。"
        i_comp = next(i for i, p in enumerate(doc.paragraphs) if p.text.strip() == "（一）合规性审查")
        doc.paragraphs[i_comp + 1].runs[0].text = "1.青苗卷P3金额低于此数，且身份证有效期已过期，审核无核减。"
        doc.save(str(op4))
        codes4 = {x["code"] for x in batch_lint.lint_target(d4, EXAMPLE_PROFILE)["findings"]}
        self.assertTrue({"UPPERCASE_MISMATCH", "OVERVIEW_SUM_MISMATCH", "FORBIDDEN_TEXT", "SUPPRESSED_FINDING"} <= codes4)

        # Also test '×' with '无' in compliance section
        d5 = self.root / "bad_cross"
        op5, _, chk5 = self._build_clean_batch(d5)
        doc = Document(str(op5))
        i_comp = next(i for i, p in enumerate(doc.paragraphs) if p.text.strip() == "（一）合规性审查")
        doc.paragraphs[i_comp + 1].runs[0].text = "无"
        doc.save(str(op5))
        wb = load_workbook(chk5)
        wb["资料符合性核查表"]["E38"] = "×"
        wb.save(chk5)
        wb.close()
        codes5 = {x["code"] for x in batch_lint.lint_target(d5, EXAMPLE_PROFILE)["findings"]}
        self.assertIn("CROSS_WITHOUT_OPINION", codes5)

        # Case 5: Pure land batch with 基础青苗 title & crop basis
        d6 = self.root / "bad_pure_land"
        op6, aud6, _ = self._build_clean_batch(d6, categories=("land",), has_land_crop=False)
        doc = Document(str(op6))
        doc.paragraphs[23].runs[0].text = "东段第一批征收土地及基础青苗补偿"
        i_b = next(i for i, p in enumerate(doc.paragraphs) if p.text.strip() == "二、审核依据")
        doc.paragraphs[i_b + 1].runs[0].text = "1.《地上青苗征收补偿协议》"
        doc.save(str(op6))
        codes6 = {x["code"] for x in batch_lint.lint_target(d6, EXAMPLE_PROFILE)["findings"]}
        self.assertTrue({"CROP_TITLE_ON_PURE_LAND", "CROP_BASIS_ON_PURE_LAND"} <= codes6)

    def test_land_summary_merge_village_and_row_height(self):
        wb = load_workbook(ROOT / "templates" / "土地_青苗竹果木.xlsx")
        det = wb["补偿审核明细表"]
        det.insert_rows(9, 1)
        for col in range(1, 70):
            v = det.cell(8, col).value
            if isinstance(v, str) and v.startswith("="):
                det.cell(9, col).value = v.replace("8", "9")
        det["A10"] = "合计"
        for i, key in enumerate([("合成村A", "农用地"), ("合成村A", "林地"), ("合成村B", "农用地"), ("合成村A", "未利用地")], 6):
            det[f"A{i}"] = f"P-{i}"
            det[f"BO{i}"], det[f"BP{i}"] = key
        res = land_summary.install(wb, 9, True, merge_village=True, row_height=40)
        self.assertEqual(res["summary_total_row"], 10)
        ws = wb["补偿审核汇总表"]
        self.assertIn("B6:B7", {str(m) for m in ws.merged_cells.ranges})
        self.assertEqual(ws["B6"].value, "合成村A")
        self.assertIsNone(ws["B7"].value)
        self.assertEqual(ws["A7"].value, '=IF(C7="","",ROW()-5)')
        self.assertIn("$B$6", ws["D7"].value)
        self.assertIn("COUNTA(C6:C9)", ws["AD10"].value)
        for r in range(6, 11):
            self.assertEqual(ws.row_dimensions[r].height, 40.0)
        wb.close()

    def test_print_layout_direct_print_materials(self):
        out = self.root / "direct_materials.xlsx"
        res = print_layout.build(
            ROOT / "templates" / "资料符合性核查表.xlsx",
            out,
            {
                "template_category": "materials",
                "stage": "PAYMENT",
                "categories": ["land", "pond"],
                "project_name": "示例高速项目",
                "batch": "东段第一批",
                "compensation_name": "东段第一批征收土地及基础青苗补偿",
                "direct_print": True,
                "hide_row39_when_no_land_crop": True,
            },
        )
        self.assertTrue(res["sheets"][0]["direct_print"])
        self.assertNotIn(39, res["sheets"][0]["source_rows"])
        wb = load_workbook(out)
        self.assertEqual(wb.sheetnames, ["资料符合性核查表"])
        ws = wb["资料符合性核查表"]
        self.assertTrue(ws.row_dimensions[39].hidden)
        self.assertEqual(ws["A36"].value, "征地拆迁审核\n资料")
        self.assertIn("A36:A58", {str(m) for m in ws.merged_cells.ranges})
        wb.close()

    def test_batch_lint_discovery_uppercase_jiao_forbidden_and_fixed_clause(self):
        # 1) discover_batches skips loose top-level review docx when child batch dirs exist
        parent = self.root / "parent_with_loose_doc"
        b1 = parent / "东段第一批"
        b2 = parent / "东段第二批"
        self._build_clean_batch(b1, categories=("land", "pond"), has_land_crop=False)
        op2, aud2, chk2 = self._build_clean_batch(b2, categories=("land", "pond"), has_land_crop=False)
        # Update b2 batch name to 东段第二批 so CROSS_BATCH stays clean
        for f in (op2, aud2, chk2):
            f.unlink()
        render_opinion.build_opinion(
            {
                "stage": "PAYMENT",
                "categories": ["land", "pond"],
                "batch": "东段第二批",
                "audit_date": "2026-11-24",
                "amounts": {"submitted": "1500.00", "audited": "1500.00", "delta": "0.00"},
                "overview_summary": "根据本批送审资料，东段第二批已完成征地面积1.0000亩，送审补偿金额为1500.00元，其中：",
                "overview_items": [
                    {"text": "（一）征收土地1.0000亩，土地补偿1000.00元，留用地补偿200.00元，合计1200.00元。", "amount": "1200.00"},
                    {"text": "（二）鱼塘水面0.2000亩，补偿300.00元。", "amount": "300.00"},
                ],
                "bases": ["《示例补偿标准》（示政〔2024〕1号）", "《征地补偿安置协议书》"],
                "findings": ["征收土地红线图未加盖测绘公司的公章，请完善。"],
            },
            parent / "东段第二批" / "示例高速东段第二批征收土地及基础青苗补偿的审核意见.docx",
            EXAMPLE_PROFILE,
        )
        make_synthetic_land_table(
            parent / "东段第二批" / "示例高速东段第二批征收土地及基础青苗补偿审核表.xlsx",
            "示例高速东段第二批",
            "征收土地及基础青苗补偿",
            pond_amt=300.0,
        )
        fill_checklist.fill_checklist(
            {
                "stage": "PAYMENT",
                "categories": ["land", "pond"],
                "has_land_crop": False,
                "batch": "东段第二批",
                "rows": {
                    "38": {"scan": "√"},
                    "40": {"electronic": "√", "scan": "√"},
                    "41": {"scan": "√"},
                    "42": {"scan": "√"},
                    "43": {"scan": "√"},
                    "52": {"scan": "√"},
                    "53": {"electronic": "√", "scan": "√"},
                    "54": {"scan": "√"},
                    "55": {"scan": "√"},
                    "56": {"scan": "√"},
                    "58": {"electronic": "√"},
                },
            },
            parent / "东段第二批" / "征地拆迁资料符合性核查表（改）.xlsx",
            EXAMPLE_PROFILE,
        )
        loose = Document()
        loose.add_paragraph("顶层复核备忘录")
        loose.save(str(parent / "复核记录.docx"))
        res_parent = batch_lint.lint_target(parent, EXAMPLE_PROFILE)
        self.assertEqual(res_parent["batches_checked"], 2)
        self.assertEqual(res_parent["errors"], 0, msg=json.dumps(res_parent["findings"], ensure_ascii=False))

        # 2) Uppercase RMB: accept both '角' and '角整' for .40; reject missing '零'
        d_jiao = self.root / "jiao_zheng"
        op_j, _, _ = self._build_clean_batch(d_jiao, categories=("land",), has_land_crop=False)
        for f in d_jiao.glob("*审核表.xlsx"):
            f.unlink()
        make_synthetic_land_table(
            d_jiao / "示例高速东段第一批征收土地补偿审核表.xlsx",
            "示例高速东段第一批",
            "征收土地补偿",
            land_amt=1202487.40,
            res_amt=200.0,
        )
        op_j.unlink()
        op_j_new = d_jiao / "示例高速东段第一批征收土地补偿的审核意见.docx"
        render_opinion.build_opinion(
            {
                "stage": "PAYMENT",
                "categories": ["land"],
                "batch": "东段第一批",
                "audit_date": "2026-11-24",
                "amounts": {"submitted": "1202687.40", "audited": "1202687.40", "delta": "0.00"},
                "overview_summary": "根据本批送审资料，东段第一批已完成征地面积1.0000亩，送审补偿金额为1202687.40元，其中：",
                "overview_items": [
                    {"text": "（一）征收土地1.0000亩，土地补偿1202487.40元，留用地补偿200.00元，合计1202687.40元。", "amount": "1202687.40"},
                ],
                "bases": ["《示例补偿标准》（示政〔2024〕1号）", "《征地补偿安置协议书》"],
                "findings": ["征收土地红线图未加盖测绘公司的公章，请完善。"],
            },
            op_j_new,
            EXAMPLE_PROFILE,
        )
        doc_j = Document(str(op_j_new))
        doc_j.paragraphs[29].runs[1].text = "壹佰贰拾万贰仟陆佰捌拾柒元肆角整"
        doc_j.paragraphs[31].runs[1].text = "壹佰贰拾万贰仟陆佰捌拾柒元肆角整"
        doc_j.save(str(op_j_new))
        res_j = batch_lint.lint_target(d_jiao, EXAMPLE_PROFILE)
        self.assertEqual(res_j["errors"], 0, msg=json.dumps(res_j["findings"], ensure_ascii=False))
        self.assertNotIn("FIXED_CLAUSE_VERIFY", {x["code"] for x in res_j["findings"]})

        # Missing '零' still fails
        d_zero = self.root / "missing_zero"
        op_z, _, _ = self._build_clean_batch(d_zero, categories=("land",), has_land_crop=False)
        for f in d_zero.glob("*审核表.xlsx"):
            f.unlink()
        make_synthetic_land_table(
            d_zero / "示例高速东段第一批征收土地补偿审核表.xlsx",
            "示例高速东段第一批",
            "征收土地补偿",
            land_amt=300085.18,
            res_amt=200.0,
        )
        op_z.unlink()
        op_z_new = d_zero / "示例高速东段第一批征收土地补偿的审核意见.docx"
        render_opinion.build_opinion(
            {
                "stage": "PAYMENT",
                "categories": ["land"],
                "batch": "东段第一批",
                "audit_date": "2026-11-24",
                "amounts": {"submitted": "300285.18", "audited": "300285.18", "delta": "0.00"},
                "overview_summary": "根据本批送审资料，东段第一批已完成征地面积1.0000亩，送审补偿金额为300285.18元，其中：",
                "overview_items": [
                    {"text": "（一）征收土地1.0000亩，土地补偿300085.18元，留用地补偿200.00元，合计300285.18元。", "amount": "300285.18"},
                ],
                "bases": ["《示例补偿标准》（示政〔2024〕1号）", "《征地补偿安置协议书》"],
                "findings": [],
            },
            op_z_new,
            EXAMPLE_PROFILE,
        )
        doc_z = Document(str(op_z_new))
        doc_z.paragraphs[29].runs[1].text = "叁拾万贰佰捌拾伍元壹角捌分"
        doc_z.save(str(op_z_new))
        codes_z = {x["code"] for x in batch_lint.lint_target(d_zero, EXAMPLE_PROFILE)["findings"]}
        self.assertIn("UPPERCASE_MISMATCH", codes_z)
        self.assertIn("FIXED_CLAUSE_VERIFY", codes_z)

        # 3) Forbidden endings & custom protocol name pattern
        custom_profile = self.root / "custom_profile.json"
        prof_data = json.loads(EXAMPLE_PROFILE.read_text(encoding="utf-8"))
        prof_data["opinion"]["forbidden_text_patterns"]["项目协议错名"] = "征收土地协议书"
        custom_profile.write_text(json.dumps(prof_data, ensure_ascii=False, indent=2), encoding="utf-8")

        for bad_line in (
            "1.明细金额填写有误，请修正。",
            "1.明细栏目空白，请核实补充。",
            "1.明细与协议不一致，请核实更正。",
            "1.征收土地协议书附件缺少开户证明，请补充完善。",
        ):
            d_bad = self.root / f"bad_phrase_{abs(hash(bad_line))}"
            op_b, _, _ = self._build_clean_batch(d_bad, categories=("land", "pond"), has_land_crop=False)
            doc_b = Document(str(op_b))
            i_c = next(i for i, p in enumerate(doc_b.paragraphs) if p.text.strip() == "（一）合规性审查")
            doc_b.paragraphs[i_c + 1].runs[0].text = bad_line
            doc_b.save(str(op_b))
            codes_b = {x["code"] for x in batch_lint.lint_target(d_bad, custom_profile)["findings"]}
            self.assertIn("FORBIDDEN_TEXT", codes_b, msg=bad_line)

    def test_batch_lint_coalesced_hidden_cols_and_cached_empty_string_formulas(self):
        import re as _re
        import zipfile as _zipfile

        d = self.root / "coalesced_and_empty_cache"
        _, aud_p, _ = self._build_clean_batch(d, categories=("land", "pond"), has_land_crop=False)

        # Simulate WPS-style coalesced <col min="65" max="66" hidden="1"/> (BM:BN)
        # and a sheet with only cached empty-string formulas (t="str" + <v></v>).
        wb = load_workbook(aud_p)
        det = wb["补偿审核明细表"]
        det.column_dimensions.pop("BN", None)
        bm = det.column_dimensions["BM"]
        bm.min = 65
        bm.max = 66
        bm.hidden = True
        wb.save(aud_p)
        wb.close()

        tmp_zip = aud_p.with_suffix(".tmp.xlsx")
        with _zipfile.ZipFile(aud_p, "r") as zin, _zipfile.ZipFile(tmp_zip, "w", _zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename in ("xl/worksheets/sheet1.xml", "xl/worksheets/sheet2.xml"):
                    txt = data.decode("utf-8")
                    # Convert formula cells to cached empty string t="str" with <v></v>
                    txt = _re.sub(
                        r'<c r="([A-Z]+\d+)"([^>]*)><f([^>]*)>(.*?)</f>(?:<v>.*?</v>)?</c>',
                        lambda m: (
                            f'<c r="{m.group(1)}"'
                            + (_re.sub(r'\s*t="[^"]*"', '', m.group(2)))
                            + f' t="str"><f{m.group(3)}>{m.group(4)}</f><v></v></c>'
                        ),
                        txt,
                        flags=_re.S,
                    )
                    data = txt.encode("utf-8")
                zout.writestr(item, data)
        tmp_zip.replace(aud_p)

        res = batch_lint.lint_target(d, EXAMPLE_PROFILE)
        codes = {x["code"] for x in res["findings"]}
        self.assertEqual(res["errors"], 0, msg=json.dumps(res["findings"], ensure_ascii=False))
        self.assertNotIn("AUX_COL_VISIBLE", codes)
        self.assertNotIn("MISSING_FORMULA_CACHE", codes)

        # Unhidden BN must still raise AUX_COL_VISIBLE, and uncached formula without t="str" must still warn
        wb2 = load_workbook(aud_p)
        det2 = wb2["补偿审核明细表"]
        det2.column_dimensions["BM"].max = 65
        det2.column_dimensions["BN"].hidden = False
        det2["AC6"] = "=1+1"
        wb2.save(aud_p)
        wb2.close()
        codes2 = {x["code"] for x in batch_lint.lint_target(d, EXAMPLE_PROFILE)["findings"]}
        self.assertIn("AUX_COL_VISIBLE", codes2)
        self.assertIn("MISSING_FORMULA_CACHE", codes2)

    def test_render_opinion_blank_findings_and_batch_lint_pending(self):
        # 1) PAYMENT + blank_findings=True + include_fixed_clauses=True -> pending placeholder, no '无', no fixed clause
        b_pending = self.root / "stage1_pending"
        op_p, _, chk_p = self._build_clean_batch(b_pending, categories=("land", "pond"), has_land_crop=False)
        op_p.unlink()
        spec_p = {
            "stage": "PAYMENT",
            "categories": ["land", "pond"],
            "batch": "东段第一批",
            "audit_date": "2026-11-24",
            "amounts": {"submitted": "1500.00", "audited": "1500.00", "delta": "0.00"},
            "overview_summary": "根据本批送审资料，东段第一批已完成征地面积1.0000亩，送审补偿金额为1500.00元，其中：",
            "overview_items": [
                {"text": "（一）征收土地1.0000亩，土地补偿1000.00元，留用地补偿200.00元，合计1200.00元。", "amount": "1200.00"},
                {"text": "（二）鱼塘水面0.2000亩，补偿300.00元。", "amount": "300.00"},
            ],
            "bases": ["《示例补偿标准》（示政〔2024〕1号）", "《征地补偿安置协议书》", "《地上青苗征收补偿协议》"],
            "include_fixed_clauses": True,
            "findings": [],
        }
        spec_file = self.root / "pending_spec.json"
        spec_file.write_text(json.dumps(spec_p, ensure_ascii=False, indent=2), encoding="utf-8")
        self.assertIsNone(
            render_opinion.main([
                "--input", str(spec_file),
                "--output", str(op_p),
                "--profile", str(EXAMPLE_PROFILE),
                "--blank-findings",
            ])
        )
        doc_p = Document(str(op_p))
        i_s = next(i for i, p in enumerate(doc_p.paragraphs) if p.text.strip() == "（一）合规性审查")
        i_e = next(i for i, p in enumerate(doc_p.paragraphs) if p.text.strip() == "（二）补偿费用审核")
        comp_texts = [p.text for p in doc_p.paragraphs[i_s + 1 : i_e]]
        self.assertEqual(comp_texts, ["（合规性审查意见待补充）"])
        self.assertNotIn("测绘", "\n".join(comp_texts))
        for r in doc_p.paragraphs[i_s + 1].runs:
            rfonts = r._element.rPr.find(f"{W_NS}rFonts")
            self.assertIsNotNone(rfonts)
            self.assertEqual(rfonts.get(f"{W_NS}eastAsia"), "仿宋")
        _, issues_p = public_check.office_text(op_p)
        self.assertEqual(issues_p, [])

        lint_p = batch_lint.lint_target(b_pending, EXAMPLE_PROFILE)
        self.assertEqual(lint_p["errors"], 0, msg=json.dumps(lint_p["findings"], ensure_ascii=False))
        self.assertEqual(lint_p["overall"], "pass")
        blank_warns = [x for x in lint_p["findings"] if x["code"] == "BLANK_COMPLIANCE_SECTION"]
        self.assertEqual(len(blank_warns), 1)
        self.assertEqual(blank_warns[0]["severity"], "WARN")

        # 2) PAYMENT + findings_mode='blank' (preserved even with blank_findings=True)
        b_blank = self.root / "stage1_blank"
        op_b, _, _ = self._build_clean_batch(b_blank, categories=("land", "pond"), has_land_crop=False)
        spec_b = dict(spec_p)
        spec_b["findings_mode"] = "blank"
        res_b = render_opinion.build_opinion(spec_b, op_b, EXAMPLE_PROFILE, force=True, blank_findings=True)
        self.assertEqual(res_b["findings_mode"], "blank")
        doc_b = Document(str(op_b))
        i_sb = next(i for i, p in enumerate(doc_b.paragraphs) if p.text.strip() == "（一）合规性审查")
        i_eb = next(i for i, p in enumerate(doc_b.paragraphs) if p.text.strip() == "（二）补偿费用审核")
        self.assertEqual([p.text.strip() for p in doc_b.paragraphs[i_sb + 1 : i_eb] if p.text.strip()], [])
        lint_b = batch_lint.lint_target(b_blank, EXAMPLE_PROFILE)
        self.assertEqual(lint_b["errors"], 0, msg=json.dumps(lint_b["findings"], ensure_ascii=False))
        self.assertIn("BLANK_COMPLIANCE_SECTION", {x["code"] for x in lint_b["findings"]})

        # 3) INITIAL + blank_findings=True vs normal '无。' vs lint_review prose report
        init_pending = self.root / "示例高速东段第五批征收土地补偿初审意见.docx"
        res_i = render_opinion.build_opinion(
            {
                "stage": "INITIAL",
                "categories": ["land"],
                "batch": "东段第五批",
                "audit_date": "2026-11-24",
                "findings": [],
            },
            init_pending,
            EXAMPLE_PROFILE,
            blank_findings=True,
        )
        self.assertEqual(res_i["findings_mode"], "pending")
        di = Document(str(init_pending))
        self.assertEqual(di.paragraphs[1].text, "（初审意见待补充）")
        _, issues_i = public_check.office_text(init_pending)
        self.assertEqual(issues_i, [])

        lc_i = batch_lint.LintCollector("init_pending")
        batch_lint._check_opinion(lc_i, init_pending, "INITIAL", {"kind": "unknown"}, [], render_opinion.load_profile(EXAMPLE_PROFILE), [], [])
        self.assertIn("BLANK_COMPLIANCE_SECTION", {x["code"] for x in lc_i.items})
        self.assertEqual(sum(1 for x in lc_i.items if x["severity"] == "ERROR"), 0)

        init_wu = self.root / "示例高速东段第五批征收土地补偿初审意见_wu.docx"
        render_opinion.build_opinion(
            {"stage": "INITIAL", "categories": ["land"], "batch": "东段第五批", "audit_date": "2026-11-24", "findings": []},
            init_wu,
            EXAMPLE_PROFILE,
        )
        lc_wu = batch_lint.LintCollector("init_wu")
        batch_lint._check_opinion(lc_wu, init_wu, "INITIAL", {"kind": "unknown"}, [], render_opinion.load_profile(EXAMPLE_PROFILE), [], [])
        self.assertNotIn("BLANK_COMPLIANCE_SECTION", {x["code"] for x in lc_wu.items})

        rev_dir = self.root / "review_prose"
        rev_dir.mkdir(parents=True, exist_ok=True)
        rev_doc = Document()
        for text in ("专项复核报告", "经逐项核查，各批次数据与台账一致。", "二○二六年十一月二十四日"):
            p = rev_doc.add_paragraph()
            render_opinion.set_runs(p, [(text, False)], "仿宋", 14.0)
        rev_doc.save(str(rev_dir / "专项复核报告.docx"))
        lint_rev = batch_lint.lint_target(rev_dir, EXAMPLE_PROFILE, scope="review")
        self.assertEqual(lint_rev["errors"], 0, msg=json.dumps(lint_rev["findings"], ensure_ascii=False))
        self.assertNotIn("BLANK_COMPLIANCE_SECTION", {x["code"] for x in lint_rev["findings"]})

        # 4) Pending/blank mode with non-empty findings raises ValueError
        bad_spec = dict(spec_p)
        bad_spec["findings"] = ["征收土地红线图未加盖测绘公司的公章，请完善。"]
        with self.assertRaises(ValueError):
            render_opinion.build_opinion(bad_spec, self.root / "bad_pending.docx", EXAMPLE_PROFILE, blank_findings=True)

        # 5) Checklist '×' + pending opinion still raises ERROR: CROSS_WITHOUT_OPINION
        wb_c = load_workbook(chk_p)
        wb_c["资料符合性核查表"]["E38"] = "×"
        wb_c.save(chk_p)
        wb_c.close()
        lint_cross = batch_lint.lint_target(b_pending, EXAMPLE_PROFILE)
        self.assertGreater(lint_cross["errors"], 0)
        self.assertIn("CROSS_WITHOUT_OPINION", {x["code"] for x in lint_cross["findings"]})

        # 6) Stage 2 overwrite removes BLANK_COMPLIANCE_SECTION and passes with 0 errors
        wb_c2 = load_workbook(chk_p)
        wb_c2["资料符合性核查表"]["E38"] = "√"
        wb_c2.save(chk_p)
        wb_c2.close()
        spec_stage2 = dict(spec_p)
        spec_stage2["findings"] = ["征收土地红线图未加盖测绘公司的公章，请完善。"]
        render_opinion.build_opinion(spec_stage2, op_p, EXAMPLE_PROFILE, force=True)
        lint_stage2 = batch_lint.lint_target(b_pending, EXAMPLE_PROFILE)
        self.assertEqual(lint_stage2["errors"], 0, msg=json.dumps(lint_stage2["findings"], ensure_ascii=False))
        self.assertNotIn("BLANK_COMPLIANCE_SECTION", {x["code"] for x in lint_stage2["findings"]})

    def test_strip_project_prefix_helper_cases(self):
        short, full = "示例高速", "示例高速公路项目"
        # 普通带简称前缀
        self.assertEqual(render_opinion.strip_project_prefix("示例高速东段第一批", full, short), "东段第一批")
        # 简称后紧跟「公路」（“示例高速公路东段第一批”不能被截成“公路东段第一批”）
        self.assertEqual(render_opinion.strip_project_prefix("示例高速公路东段第一批", full, short), "东段第一批")
        # 简称后紧跟「项目」
        self.assertEqual(render_opinion.strip_project_prefix("示例高速项目东段第一批", full, short), "东段第一批")
        # 全称 + 简称叠加前缀
        self.assertEqual(
            render_opinion.strip_project_prefix("示例高速公路项目示例高速东段第一批", full, short),
            "东段第一批",
        )
        self.assertEqual(render_opinion.strip_project_prefix("示例高速公路项目东段第一批", full, short), "东段第一批")
        # 仅简称本身：绝不返回空串
        self.assertEqual(render_opinion.strip_project_prefix("示例高速", full, short), "示例高速")
        self.assertEqual(render_opinion.strip_project_prefix("示例高速公路项目", full, short), "示例高速公路项目")
        # 不含前缀 / 空输入
        self.assertEqual(render_opinion.strip_project_prefix("东段第一批", full, short), "东段第一批")
        self.assertEqual(render_opinion.strip_project_prefix("", full, short), "")
        # 含【】的占位符不参与剥离
        self.assertEqual(
            render_opinion.strip_project_prefix("【项目简称】东段第一批", "【项目名称】", "【项目简称】"),
            "【项目简称】东段第一批",
        )

    def test_render_opinion_keeps_project_short_once_with_prefixed_batch(self):
        # spec['batch'] 带项目简称前缀：封面/金额页标题/正文标题/委托句/费用句只保留一次简称
        out = self.root / "prefix_payment.docx"
        spec = self._base_payment_spec(["land", "crop"], batch="示例高速东段第一批", submitted="1200.00")
        # 基本情况句由调用方（run_batch）以剥离后的 batch 生成，这里同样先归一化
        spec["overview_summary"] = spec["overview_summary"].replace("示例高速东段第一批", "东段第一批")
        render_opinion.build_opinion(spec, out, EXAMPLE_PROFILE)
        doc = Document(str(out))
        texts = [p.text for p in doc.paragraphs]
        self.assertEqual(texts[1], "示例高速公路项目")
        self.assertEqual(texts[2], "东段第一批征收土地")
        self.assertEqual(texts[3], "及基础青苗补偿")
        self.assertEqual(texts[22], "示例高速公路项目")
        self.assertEqual(texts[23], "东段第一批征收土地及基础青苗补偿")
        # 金额页标题与正文标题各一次，合计两次，且都不带重复前缀
        self.assertEqual(texts.count("东段第一批征收土地及基础青苗补偿"), 2)

        entrust = next(p for p in doc.paragraphs if p.text.startswith("受贵单位委托"))
        self.assertEqual(
            entrust.text,
            "受贵单位委托，我公司对示例高速公路项目东段第一批征收土地及基础青苗补偿请款资料进行了审核，"
            "审核情况如下：",
        )
        self.assertEqual(
            [r.text for r in entrust.runs if r.font.underline],
            ["东段第一批征收土地及基础青苗补偿请款资料"],
        )

        i_fee = next(i for i, t in enumerate(texts) if t.strip() == "（二）补偿费用审核")
        fee_text = texts[i_fee + 1]
        self.assertTrue(
            fee_text.startswith("示例高速公路项目东段第一批征收土地及基础青苗补偿送审金额为"),
            fee_text,
        )
        self.assertNotIn("项目示例高速", fee_text)

        # 附表名仍正常补一次 project_short
        i_att = next(i for i, t in enumerate(texts) if t.strip() == "附表：")
        atts = [t for t in texts[i_att + 1 :] if t.strip()]
        self.assertEqual(atts[0], "1.示例高速东段第一批征收土地及基础青苗补偿审核汇总表")
        self.assertEqual(atts[1], "2.示例高速东段第一批征收土地及基础青苗补偿审核明细表")
        self.assertEqual(sum(1 for t in texts if "示例高速东段第一批" in t), 2)
        _, issues = public_check.office_text(out)
        self.assertEqual(issues, [])

        # 初审：title_prefix 精确保留一次 project_short（不出现全称+简称或双简称）
        init_out = self.root / "prefix_initial.docx"
        render_opinion.build_opinion(
            {
                "stage": "INITIAL",
                "categories": ["land", "crop"],
                "batch": "示例高速东段第一批",
                "audit_date": "2026-11-24",
                "findings": ["征收土地红线图未加盖测绘公司的公章，请完善。"],
            },
            init_out,
            EXAMPLE_PROFILE,
        )
        di = Document(str(init_out))
        self.assertEqual(di.paragraphs[0].text, "示例高速东段第一批征收土地及基础青苗补偿初审意见")

    def test_run_batch_stage1_strips_prefixed_batch(self):
        src = self.root / "stage1_prefix_src"
        src.mkdir()
        wb = Workbook()
        ws = wb.active
        ws["A1"] = "示例高速东段第一批土地补偿统计表"
        ws["A3"] = "村（居）委会：示例村委会"
        ws["A4"], ws["B4"] = "土地测量地号", "户主"
        ws["C6"], ws["D6"], ws["J6"], ws["K6"] = "合计面积", "农用地", "补偿标准", "补偿金额"
        ws["L6"], ws["M6"], ws["N6"], ws["O6"] = "留用地面积", "留用地标准", "留用地金额", "小计"
        ws["P6"], ws["Q6"], ws["R6"], ws["AC6"] = "青苗面积", "青苗标准", "青苗金额", "合计金额"
        ws.merge_cells("A4:A6")
        ws["A7"], ws["B7"], ws["C7"], ws["D7"] = "SYN601", "示例户", 1.0, 1.0
        ws["J7"], ws["K7"] = 10000.0, 10000.0
        ws["L7"], ws["M7"], ws["N7"], ws["O7"] = 0.15, 20000.0, 3000.0, 13000.0
        ws["P7"], ws["Q7"], ws["R7"] = 1.0, 2000.0, 2000.0
        ws["AC7"] = 15000.0
        ws["A8"], ws["AC8"] = "合计", 15000.0
        wb.save(src / "示例高速东段第一批土地、青苗补偿汇总表.xlsx")
        wb.close()
        (src / "1.土地补偿协议书.pdf").write_bytes(b"%PDF-1.4")
        (src / "2.八方签字明细表.pdf").write_bytes(b"%PDF-1.4")

        work = self.root / "stage1_prefix_work"
        out = self.root / "stage1_prefix_out"
        rc = run_batch.main([
            "stage1", "--source", str(src), "--out", str(out), "--work", str(work),
            "--profile", str(EXAMPLE_PROFILE), "--recalc", "none",
            "--batch", "示例高速东段第一批",
        ])
        self.assertEqual(rc, 0)
        meta = json.loads((work / "run_meta.json").read_text(encoding="utf-8"))
        op_spec = json.loads((work / "opinion_spec.json").read_text(encoding="utf-8"))
        table_spec = json.loads((work / "table_spec.json").read_text(encoding="utf-8"))
        chk_spec = json.loads((work / "checklist_spec.json").read_text(encoding="utf-8"))
        for spec in (meta, op_spec, table_spec, chk_spec):
            self.assertEqual(spec["batch"], "东段第一批")
        self.assertNotIn("示例高速", op_spec["overview_summary"])
        self.assertNotIn("示例高速公路项目", op_spec["overview_summary"])

        # 文件名与审核表标题仍正常带一次 short_name，不出现双简称
        audit_name = Path(meta["audit_xlsx"]).name
        opinion_name = Path(meta["opinion_docx"]).name
        self.assertEqual(audit_name.count("示例高速"), 1, audit_name)
        self.assertEqual(opinion_name.count("示例高速"), 1, opinion_name)
        self.assertTrue(audit_name.startswith("示例高速东段第一批"), audit_name)
        self.assertTrue(opinion_name.startswith("示例高速东段第一批"), opinion_name)

        op_doc = Document(str(Path(meta["opinion_docx"])))
        self.assertEqual(op_doc.paragraphs[2].text, "东段第一批征收土地")
        self.assertEqual(op_doc.paragraphs[3].text, "及基础青苗补偿")
        op_text = "\n".join(p.text for p in op_doc.paragraphs)
        self.assertNotIn("示例高速公路项目示例高速", op_text)

        lint = batch_lint.lint_target(out, EXAMPLE_PROFILE)
        self.assertEqual(lint["errors"], 0, msg=json.dumps(lint["findings"], ensure_ascii=False))

    def test_batch_lint_flags_duplicate_project_short(self):
        short, full = "示例高速", "示例高速公路项目"

        # 1) 封面/标题相邻段：前段恰为全称、后段以简称开头
        d_title = self.root / "dup_title"
        op_t, _, _ = self._build_clean_batch(d_title, categories=("land", "pond"), has_land_crop=False)
        doc_t = Document(str(op_t))
        doc_t.paragraphs[2].runs[0].text = short + "东段第一批"
        doc_t.save(str(op_t))
        res_t = batch_lint.lint_target(d_title, EXAMPLE_PROFILE)
        dup_t = [x for x in res_t["findings"] if x["code"] == "DUPLICATE_PROJECT_SHORT_IN_OPINION"]
        self.assertTrue(dup_t, json.dumps(res_t["findings"], ensure_ascii=False))
        self.assertEqual({x["severity"] for x in dup_t}, {"ERROR"})
        self.assertEqual({x["area"] for x in dup_t}, {"names"})
        self.assertTrue(any(x["location"] == "Word!P2" for x in dup_t))
        self.assertIn(full, doc_t.paragraphs[1].text)

        # 2) 正文段内：全称后紧跟（可选空白）简称
        d_body = self.root / "dup_body"
        op_b, _, _ = self._build_clean_batch(d_body, categories=("land", "pond"), has_land_crop=False)
        doc_b = Document(str(op_b))
        i_fee = next(i for i, p in enumerate(doc_b.paragraphs) if p.text.strip() == "（二）补偿费用审核")
        fee_par = doc_b.paragraphs[i_fee + 1]
        fee_par.runs[0].text = fee_par.runs[0].text.replace(full, full + short, 1)
        doc_b.save(str(op_b))
        res_b = batch_lint.lint_target(d_body, EXAMPLE_PROFILE)
        dup_b = [x for x in res_b["findings"] if x["code"] == "DUPLICATE_PROJECT_SHORT_IN_OPINION"]
        self.assertTrue(dup_b, json.dumps(res_b["findings"], ensure_ascii=False))
        self.assertEqual({x["severity"] for x in dup_b}, {"ERROR"})
        self.assertTrue(any(x["location"] == f"Word!P{i_fee + 1}" for x in dup_b), dup_b)

        # 3) 正常（batch 已剥离）的干净批次不误报
        d_clean = self.root / "dup_clean"
        self._build_clean_batch(d_clean, categories=("land", "pond"), has_land_crop=False)
        res_clean = batch_lint.lint_target(d_clean, EXAMPLE_PROFILE)
        self.assertNotIn(
            "DUPLICATE_PROJECT_SHORT_IN_OPINION",
            {x["code"] for x in res_clean["findings"]},
            msg=json.dumps(res_clean["findings"], ensure_ascii=False),
        )
        self.assertEqual(res_clean["errors"], 0, msg=json.dumps(res_clean["findings"], ensure_ascii=False))

    def test_pond_basis_auto_strip_and_opinion_style_lints(self) -> None:
        # 1) land+crop+tree without pond auto-strips 《鱼塘补偿协议书》 from combined basis line
        spec_no_pond = {
            "stage": "PAYMENT",
            "categories": ["land", "crop", "tree"],
            "batch": "西段第十批",
            "audit_date": "2026-11-25",
            "amounts": {"submitted": "1350.00", "audited": "1350.00", "delta": "0.00"},
            "overview_summary": "根据本批送审资料，西段第十批已完成征地面积1.0000亩，送审补偿金额为1350.00元，其中：",
            "overview_items": [
                {"text": "（一）征收土地1.0000亩，补偿1000.00元。", "amount": "1000.00"},
                {"text": "（二）基础青苗0.5000亩，补偿200.00元。", "amount": "200.00"},
                {"text": "（三）竹果木3棵，补偿150.00元。", "amount": "150.00"},
                {"text": "（四）上述土地、基础青苗及地上竹果木补偿合计1350.00元。", "amount": "1350.00", "is_total": True},
            ],
            "bases": [
                "《示例补偿标准》（示政〔2024〕1号）；",
                "《征地补偿安置协议书》《地上青苗、竹、果、木征收补偿协议》《鱼塘补偿协议书》等。",
            ],
            "findings": [
                "竹果木请款资料所附“1.原始表.pdf”实为《征收土地补偿登记明细表》（八方签字，扫描件），请核实。",
            ],
        }
        out_no_pond = self.root / "no_pond.docx"
        render_opinion.build_opinion(spec_no_pond, out_no_pond, EXAMPLE_PROFILE, force=True)
        txt_no_pond = "\n".join(p.text for p in Document(str(out_no_pond)).paragraphs)
        self.assertNotIn("鱼塘补偿协议书", txt_no_pond)
        self.assertIn("《征地补偿安置协议书》《地上青苗、竹、果、木征收补偿协议》等。", txt_no_pond)

        # 2) batch with pond preserves 《鱼塘补偿协议书》
        spec_with_pond = dict(spec_no_pond)
        spec_with_pond["categories"] = ["land", "crop", "pond", "tree"]
        out_with_pond = self.root / "with_pond.docx"
        render_opinion.build_opinion(spec_with_pond, out_with_pond, EXAMPLE_PROFILE, force=True)
        txt_with_pond = "\n".join(p.text for p in Document(str(out_with_pond)).paragraphs)
        self.assertIn("《鱼塘补偿协议书》", txt_with_pond)

        # 3) batch_lint warns on style issues and errors on POND_BASIS_ON_NO_POND
        lc = batch_lint.LintCollector("style_test")
        prof = render_opinion.load_profile(EXAMPLE_PROFILE)
        batch_lint._check_opinion(
            lc,
            out_with_pond,
            "PAYMENT",
            {"kind": "land", "has_land_crop": True, "has_pond": False, "has_tree": True, "submitted": Decimal("1350.00"), "audited": Decimal("1350.00"), "sheet_headers": set(), "sheet_titles": set()},
            [],
            prof,
            [],
            [],
        )
        codes = {x["code"]: x["severity"] for x in lc.items}
        self.assertEqual(codes.get("POND_BASIS_ON_NO_POND"), "ERROR")
        self.assertEqual(codes.get("OPINION_STYLE_FILE_EXT"), "WARN")
        self.assertEqual(codes.get("OPINION_STYLE_COMMA_SCAN"), "WARN")
        self.assertEqual(codes.get("OPINION_STYLE_TABLE_BOOK_TITLE"), "WARN")

    def test_forbidden_bureaucratic_phrases_and_parcel_tag_style(self) -> None:
        # 1) 公文腔禁词与照抄原件扫描文件名 -> FORBIDDEN_TEXT (ERROR)
        prof = render_opinion.load_profile(EXAMPLE_PROFILE)
        forbidden_doc = self.root / "forbidden_phrases.docx"
        d = Document()
        for line in (
            "示例高速东段第一批补偿审核意见",
            "三、审核意见",
            "（一）合规性审查",
            "1. 土地补偿登记明细表（扫描件P3）中，卷内附件未见签章，请核实。",
            "2. 土地补偿登记明细表（扫描件P3）中，登记面积载明为1.0000亩，请核实。",
            "3. 补偿登记资料所载金额为1000.00元，请核实。",
            "4. 请核对按顺序扫描件中的签字页，请核实。",
            "二○二六年十一月二十四日",
        ):
            p = d.add_paragraph()
            render_opinion.set_runs(p, [(line, False)], "仿宋", 14.0)
        d.save(str(forbidden_doc))
        lc_forbidden = batch_lint.LintCollector("forbidden_phrases")
        batch_lint._check_opinion(lc_forbidden, forbidden_doc, "PAYMENT", {"kind": "unknown"}, [], prof, [], [])
        forbidden_items = [x for x in lc_forbidden.items if x["code"] == "FORBIDDEN_TEXT"]
        self.assertGreaterEqual(len(forbidden_items), 4)
        self.assertTrue(all(x["severity"] == "ERROR" for x in forbidden_items))

        # 2) 测量地号后人名/金额括注 -> OPINION_STYLE_PARCEL_PERSON_AMOUNT_TAG (WARN)
        self.assertTrue(batch_lint._parcel_tag_has_person_or_amount("测量地号A001（张三）的登记面积有误，请核实。"))
        self.assertTrue(batch_lint._parcel_tag_has_person_or_amount("测量地号A002（张三，基础青苗866.80元）的补偿有误，请核实。"))
        self.assertFalse(batch_lint._parcel_tag_has_person_or_amount("测量地号A003（0.0458亩）的青苗计补依据不足，请核实。"))
        self.assertFalse(batch_lint._parcel_tag_has_person_or_amount("测量地号A004（0.12亩、0.05亩）的青苗计补依据不足，请核实。"))

        tag_doc = self.root / "parcel_tag.docx"
        d_tag = Document()
        for line in (
            "示例高速东段第一批补偿审核意见",
            "三、审核意见",
            "（一）合规性审查",
            "1. 测量地号A001（张三）的登记面积有误，请核实。",
            "2. 测量地号A002（张三，基础青苗866.80元）的补偿有误，请核实。",
            "二○二六年十一月二十四日",
        ):
            p = d_tag.add_paragraph()
            render_opinion.set_runs(p, [(line, False)], "仿宋", 14.0)
        d_tag.save(str(tag_doc))
        lc_tag = batch_lint.LintCollector("parcel_tag")
        batch_lint._check_opinion(lc_tag, tag_doc, "PAYMENT", {"kind": "unknown"}, [], prof, [], [])
        tag_items = [x for x in lc_tag.items if x["code"] == "OPINION_STYLE_PARCEL_PERSON_AMOUNT_TAG"]
        self.assertTrue(tag_items)
        self.assertTrue(all(x["severity"] == "WARN" for x in tag_items))

        area_doc = self.root / "parcel_area_only.docx"
        d_area = Document()
        for line in (
            "示例高速东段第一批补偿审核意见",
            "三、审核意见",
            "（一）合规性审查",
            "1. 测量地号A003（0.0458亩）的青苗计补依据不足，请核实。",
            "2. 测量地号A004（0.12亩、0.05亩）的青苗计补依据不足，请核实。",
            "二○二六年十一月二十四日",
        ):
            p = d_area.add_paragraph()
            render_opinion.set_runs(p, [(line, False)], "仿宋", 14.0)
        d_area.save(str(area_doc))
        lc_area = batch_lint.LintCollector("parcel_area_only")
        batch_lint._check_opinion(lc_area, area_doc, "PAYMENT", {"kind": "unknown"}, [], prof, [], [])
        self.assertNotIn("OPINION_STYLE_PARCEL_PERSON_AMOUNT_TAG", {x["code"] for x in lc_area.items})

        # 3) 句式目录所有 template 不含公文腔禁词
        catalog = json.loads((ROOT / "catalog" / "opinions_catalog.json").read_text(encoding="utf-8"))
        offenders = [row["id"] for row in catalog if re.search(r"卷内|载明|所载", row["template"])]
        self.assertEqual(offenders, [])

    def test_example_profile_suppression_and_forbidden_patterns(self) -> None:
        """公开示例 Profile 的 11 条抑制项与新增禁词必须被 batch_lint 真正拦截。"""
        prof = render_opinion.load_profile(EXAMPLE_PROFILE)
        rules = prof["opinion"]["suppressed_findings"]
        # 2 条原有 + 8 条通用 + 1 条整改说明未见单位签章，共 11 条，且不含任何地方单位名
        self.assertEqual(len(rules), 11)
        self.assertEqual(
            [r["id"] for r in rules],
            [
                "id_expiry", "blank_sign_date", "party_b_stamp_with_sig", "minor_typo",
                "raw_form_8party", "prelude_blank_area", "uppercase_amount_blank",
                "no_bank_branch", "protocol_number_blank", "raw_form_blank_price",
                "rectification_no_stamp",
            ],
        )
        raw = EXAMPLE_PROFILE.read_text(encoding="utf-8")
        for term in ("茂名", "化州", "化北", "指挥部办公室"):
            self.assertNotIn(term, raw, msg=f"示例 Profile 含地方单位名: {term}")

        # 每条抑制项给出一句会命中它的意见，均须报 SUPPRESSED_FINDING（ERROR）
        cases = {
            "id_expiry": "身份证有效期已过期，请核实。",
            "blank_sign_date": "协议书签署日期空白，请核实。",
            "party_b_stamp_with_sig": "协议书乙方（盖章）栏空白，请核实。",
            "minor_typo": "登记表存在不影响理解的文字瑕疵，请核实。",
            "raw_form_8party": "原始登记表缺八方签章，请补充完善。",
            "prelude_blank_area": "协议书前言需征收乙方集体所有土地未填，请核实。",
            "uppercase_amount_blank": "协议书未填写大写金额，请补充完善。",
            "no_bank_branch": "协议书未填列具体开户支行，请补充完善。",
            "protocol_number_blank": "协议书编号空白，请补充完善。",
            "raw_form_blank_price": "原始登记表单价栏空白，请补充完善。",
            "rectification_no_stamp": "整改情况说明未加盖公章，请补充完善。",
        }
        self.assertEqual(set(cases), {r["id"] for r in rules})
        for rid, line in cases.items():
            doc_path = self.root / f"suppressed_{rid}.docx"
            d = Document()
            for text in (
                "示例高速东段第一批征收土地及基础青苗补偿的审核意见",
                "三、审核意见",
                "（一）合规性审查",
                f"1. {line}",
                "二○二六年十一月二十四日",
            ):
                p = d.add_paragraph()
                render_opinion.set_runs(p, [(text, False)], "仿宋", 14.0)
            d.save(str(doc_path))
            lc = batch_lint.LintCollector(f"suppressed_{rid}")
            batch_lint._check_opinion(lc, doc_path, "PAYMENT", {"kind": "unknown"}, [], prof, [], [])
            hits = [x for x in lc.items if x["code"] == "SUPPRESSED_FINDING"]
            self.assertEqual(len(hits), 1, msg=f"{rid}: {json.dumps(lc.items, ensure_ascii=False)}")
            self.assertEqual(hits[0]["severity"], "ERROR")

        # 新增禁词：不具名指代与扩后的不规范结尾词都须命中 FORBIDDEN_TEXT
        self.assertIn("上述补偿协议|上述协议", prof["opinion"]["forbidden_text_patterns"]["指代前文不具名"])
        endings = prof["opinion"]["forbidden_text_patterns"]["不规范结尾词"]
        for ending in ("请修正", "请核实补充", "请核实更正", "请核实更新", "请重新打印报送", "请核实并剔除后重新报送"):
            self.assertIn(ending, endings)

        forbidden_lines = (
            "上述补偿协议金额为1000.00元，请核实。",
            "上述协议附件缺少开户证明，请补充完善。",
            "登记面积与协议不一致，请核实更新。",
            "请重新打印报送。",
            "请核实并剔除后重新报送。",
        )
        for i, line in enumerate(forbidden_lines):
            doc_path = self.root / f"forbidden_new_{i}.docx"
            d = Document()
            for text in (
                "示例高速东段第一批征收土地及基础青苗补偿的审核意见",
                "三、审核意见",
                "（一）合规性审查",
                f"1. {line}",
                "二○二六年十一月二十四日",
            ):
                p = d.add_paragraph()
                render_opinion.set_runs(p, [(text, False)], "仿宋", 14.0)
            d.save(str(doc_path))
            lc = batch_lint.LintCollector(f"forbidden_new_{i}")
            batch_lint._check_opinion(lc, doc_path, "PAYMENT", {"kind": "unknown"}, [], prof, [], [])
            codes = {x["code"] for x in lc.items}
            self.assertIn("FORBIDDEN_TEXT", codes, msg=f"{line}: {json.dumps(lc.items, ensure_ascii=False)}")

        # 内置默认 Profile 与示例保持一致（工具不传 --profile 时同样拦截）
        default_forbidden = render_opinion.DEFAULT_PROFILE["opinion"]["forbidden_text_patterns"]
        self.assertIn("上述补偿协议|上述协议", default_forbidden["指代前文不具名"])
        self.assertIn("请核实更新", default_forbidden["不规范结尾词"])
        self.assertIn("请核实并剔除后重新报送", default_forbidden["不规范结尾词"])

    def test_build_audit_table_land_n1_road_and_extract(self) -> None:
        # 1) Single-row land batch with zero-comp road row and crop compensation
        out = self.root / "land_n1.xlsx"
        res = build_audit_table.build_audit_table(
            {
                "kind": "land",
                "categories": ["land", "crop"],
                "batch": "东段第一批",
                "village": "示例村",
                "reserve_ratio": 0.15,
                "rows": [
                    {
                        "id": "SYN101",
                        "name": "示例组",
                        "category": "其他农用地",
                        "areas": {"其他农用地": 0.5},
                        "land_std": None,
                        "land_amt": 0.0,
                        "res_area": 0.0,
                        "res_std": 0.0,
                        "res_amt": 0.0,
                        "crop_area": 0.5,
                        "crop_type": "一般青苗",
                        "crop_std": 3000.0,
                        "crop_amt": 1500.0,
                    }
                ],
            },
            out,
            EXAMPLE_PROFILE,
        )
        self.assertEqual(res["kind"], "land")
        self.assertEqual(res["detail_rows"], 1)
        wb = load_workbook(out)
        det = wb["补偿审核明细表"]
        sm = wb["补偿审核汇总表"]
        self.assertEqual(det["J6"].value, 0)
        self.assertIn("$A$2", det.print_area)
        self.assertIn("$A$2", sm.print_area)
        self.assertTrue(bool(det.oddHeader.center.text))
        self.assertTrue(bool(sm.oddHeader.center.text))
        self.assertEqual(det["AG6"].number_format, "0.00")
        self.assertEqual(det["AD6"].number_format, "0.0000")
        self.assertEqual(sm["AD6"].number_format, "0.00")
        wb.close()
        _, issues = public_check.office_text(out)
        self.assertEqual(issues, [])

        # 2) Extract spec from a synthetic submitted land summary and rebuild
        src_sum = self.root / "submitted_land_summary.xlsx"
        wb_src = Workbook()
        ws_src = wb_src.active
        ws_src["A1"] = "示例村委会征地汇总表"
        ws_src["A2"] = "地号"
        ws_src["B2"] = "权属人"
        ws_src["C2"] = "征地总面积"
        ws_src["D2"] = "农用地"
        ws_src["A3"] = "SYN201"
        ws_src["B3"] = "示例小组"
        ws_src["C3"] = 1.0
        ws_src["D3"] = 1.0
        ws_src["J3"] = 40000.0
        ws_src["K3"] = 40000.0
        ws_src["L3"] = 0.15
        ws_src["M3"] = 40000.0
        ws_src["N3"] = 6000.0
        ws_src["P3"] = 1.0
        ws_src["Q3"] = 3000.0
        ws_src["R3"] = 3000.0
        ws_src["A4"] = "合计"
        wb_src.save(src_sum)
        wb_src.close()

        extracted = build_audit_table.extract_land_summary_spec(
            src_sum,
            batch="东段第二批",
            village_override="示例村委会",
            reserve_ratio=0.15,
        )
        self.assertEqual(extracted["kind"], "land")
        self.assertEqual(extracted["categories"], ["land", "crop"])
        rebuilt = self.root / "land_rebuilt.xlsx"
        res2 = build_audit_table.build_audit_table(extracted, rebuilt, EXAMPLE_PROFILE)
        self.assertEqual(res2["detail_rows"], 1)
        _, issues2 = public_check.office_text(rebuilt)
        self.assertEqual(issues2, [])

    def test_build_audit_table_building_n1_and_grave_multi_village(self) -> None:
        # 1) Building with n=1 row (no double title, SUM(K4:K4), 0.00 format)
        bld_out = self.root / "bld_n1.xlsx"
        res_b = build_audit_table.build_audit_table(
            {
                "kind": "building",
                "categories": ["building"],
                "batch": "东段第三批",
                "village": "示例村",
                "rows": [
                    {
                        "id": "SYN_B01",
                        "name": "示例户",
                        "item": "砖墙",
                        "unit": "㎡",
                        "qty": 10.0,
                        "std": 100.0,
                        "amt": 1000.0,
                    }
                ],
            },
            bld_out,
            EXAMPLE_PROFILE,
        )
        self.assertEqual(res_b["detail_total_row"], 5)
        wb_b = load_workbook(bld_out)
        det_b = next(wb_b[s] for s in wb_b.sheetnames if s.endswith("审核明细表"))
        sm_b = next(wb_b[s] for s in wb_b.sheetnames if s.endswith("审核汇总表"))
        self.assertEqual(sm_b.oddHeader.center.text, "")
        self.assertTrue(bool(sm_b["A1"].value))
        self.assertIn("$A$1", sm_b.print_area)
        self.assertTrue(bool(det_b.oddHeader.center.text))
        self.assertIn("$A$2", det_b.print_area)
        self.assertEqual(det_b["K4"].number_format, "0.00")
        self.assertIn("SUM(K4:K4)", det_b["K5"].value)
        wb_b.close()
        _, issues_b = public_check.office_text(bld_out)
        self.assertEqual(issues_b, [])

        # 2) Grave multi-village SUMIFS summary
        grv_out = self.root / "grave_multi.xlsx"
        res_g = build_audit_table.build_audit_table(
            {
                "kind": "grave",
                "categories": ["grave"],
                "batch": "东段第四批",
                "rows": [
                    {
                        "grave_id": "M01",
                        "land_id": "SYN01",
                        "name": "示例户甲",
                        "village": "示例一村",
                        "place": "山坡",
                        "grave_type": "单穴",
                        "qty": 1,
                        "std": 2000.0,
                        "amt": 2000.0,
                    },
                    {
                        "grave_id": "M02",
                        "land_id": "SYN02",
                        "name": "示例户乙",
                        "village": "示例一村",
                        "place": "山坡",
                        "grave_type": "双穴",
                        "qty": 2,
                        "std": 2000.0,
                        "amt": 4000.0,
                    },
                    {
                        "grave_id": "M03",
                        "land_id": "SYN03",
                        "name": "示例户丙",
                        "village": "示例二村",
                        "place": "山岭",
                        "grave_type": "单穴",
                        "qty": 1,
                        "std": 2000.0,
                        "amt": 2000.0,
                    },
                ],
            },
            grv_out,
            EXAMPLE_PROFILE,
        )
        self.assertEqual(res_g["villages"], ["示例一村", "示例二村"])
        self.assertEqual(res_g["summary_total_row"], 6)
        wb_g = load_workbook(grv_out)
        det_g = wb_g["坟墓审核明细表"]
        sm_g = wb_g["坟墓审核汇总表"]
        self.assertEqual(sm_g.oddHeader.center.text, "")
        self.assertIn("SUMIFS(", sm_g["D3"].value)
        self.assertIn("SUMIFS(", sm_g["D4"].value)
        self.assertTrue(sm_g.row_dimensions[5].hidden)
        self.assertEqual(sm_g["A6"].value, "合计")
        self.assertEqual(det_g["G4"].number_format, "0")
        self.assertEqual(det_g["I4"].number_format, "0.00")
        wb_g.close()
        _, issues_g = public_check.office_text(grv_out)
        self.assertEqual(issues_g, [])

    def test_fill_checklist_clears_notes_and_flags_blank_rows(self) -> None:
        sparse_spec = {
            "stage": "PAYMENT",
            "categories": ["land", "pond"],
            "has_land_crop": False,
            "batch": "东段第一批",
            "rows": {"38": {"scan": "√"}, "40": {"electronic": "√", "scan": "√"}, "58": {"electronic": "√"}},
        }
        out_warn = self.root / "sparse_warn.xlsx"
        res_w = fill_checklist.fill_checklist(sparse_spec, out_warn, EXAMPLE_PROFILE)
        self.assertIn(42, res_w["blank_item_rows"])
        self.assertTrue(len(res_w["warnings"]) >= 1)
        wb_w = load_workbook(out_warn)
        ws_w = wb_w["资料符合性核查表"]
        self.assertIsNone(ws_w["F50"].value)
        self.assertIsNone(ws_w["F42"].value)
        wb_w.close()

        with self.assertRaises(ValueError):
            fill_checklist.fill_checklist(sparse_spec, self.root / "sparse_strict.xlsx", EXAMPLE_PROFILE, strict=True)

        keep_prof = json.loads(EXAMPLE_PROFILE.read_text(encoding="utf-8"))
        keep_prof["checklist"]["clear_template_notes"] = False
        keep_prof_path = self.root / "keep_notes_profile.json"
        keep_prof_path.write_text(json.dumps(keep_prof, ensure_ascii=False, indent=2), encoding="utf-8")
        out_keep = self.root / "keep_notes.xlsx"
        fill_checklist.fill_checklist(sparse_spec, out_keep, keep_prof_path)
        wb_k = load_workbook(out_keep)
        # Template remarks on row 50 stay when clear_template_notes=False
        self.assertIsNotNone(wb_k["资料符合性核查表"]["F50"].value)
        wb_k.close()

    def test_render_opinion_keep_together_and_delta_warning(self) -> None:
        out_pay = self.root / "delta_warn.docx"
        res = render_opinion.build_opinion(
            {
                "stage": "PAYMENT",
                "categories": ["land", "pond"],
                "batch": "东段第一批",
                "audit_date": "2026-11-24",
                "amounts": {"submitted": "1500.00", "audited": "1400.00", "delta": "-100.00"},
                "overview_summary": "根据本批送审资料，东段第一批已完成征地面积1.0000亩，送审补偿金额为1500.00元，其中：",
                "overview_items": [
                    {"text": "（一）征收土地1.0000亩，土地补偿1000.00元，留用地补偿200.00元，合计1200.00元。", "amount": "1200.00"},
                    {"text": "（二）鱼塘水面0.2000亩，补偿300.00元。", "amount": "300.00"},
                ],
                "bases": ["《示例补偿标准》（示政〔2024〕1号）", "《征地补偿安置协议书》"],
                "findings": ["征收土地红线图未加盖测绘公司的公章，请完善。"],
            },
            out_pay,
            EXAMPLE_PROFILE,
        )
        self.assertTrue(any("amount_findings" in w for w in res["warnings"]))
        doc = Document(str(out_pay))
        body_idx = next(i for i, p in enumerate(doc.paragraphs) if p.text.strip().startswith("一、项目基本情况"))
        att_idx = next(i for i, p in enumerate(doc.paragraphs) if p.text.strip().startswith("附表："))
        self.assertTrue(all(p.paragraph_format.keep_together for p in doc.paragraphs[body_idx:]))
        self.assertTrue(all(doc.paragraphs[i].paragraph_format.keep_with_next for i in range(att_idx, len(doc.paragraphs) - 1)))
        self.assertFalse(all(p.paragraph_format.keep_together for p in doc.paragraphs[:body_idx]))

        out_init = self.root / "init_keep.docx"
        render_opinion.build_opinion(
            {
                "stage": "INITIAL",
                "categories": ["land"],
                "batch": "东段第一批",
                "audit_date": "2026-11-24",
                "findings": ["测量地号 SYN01 面积不一致，请核实。"],
            },
            out_init,
            EXAMPLE_PROFILE,
        )
        di = Document(str(out_init))
        self.assertTrue(di.paragraphs[1].paragraph_format.keep_together)

    def test_batch_lint_new_guards_double_title_money_fmt_checklist_refs_fee_and_style(self) -> None:
        # 1) DOUBLE_TITLE and MISSING_HEADER
        d_title = self.root / "guard_titles"
        _, aud_t, _ = self._build_clean_batch(d_title)
        wb_t = load_workbook(aud_t)
        wb_t["补偿审核汇总表"].print_area = "'补偿审核汇总表'!$A$1:$AF$9"
        wb_t.save(aud_t)
        wb_t.close()
        self.assertIn("DOUBLE_TITLE", {x["code"] for x in batch_lint.lint_target(d_title, EXAMPLE_PROFILE)["findings"]})

        wb_t2 = load_workbook(aud_t)
        wb_t2["补偿审核汇总表"].print_area = "'补偿审核汇总表'!$A$2:$AF$9"
        wb_t2["补偿审核汇总表"].oddHeader.center.text = ""
        wb_t2.save(aud_t)
        wb_t2.close()
        self.assertIn("MISSING_HEADER", {x["code"] for x in batch_lint.lint_target(d_title, EXAMPLE_PROFILE)["findings"]})

        # 2) MONEY_NUMBER_FORMAT
        d_fmt = self.root / "guard_money_fmt"
        _, aud_f, _ = self._build_clean_batch(d_fmt)
        wb_f = load_workbook(aud_f)
        wb_f["补偿审核明细表"]["K6"].number_format = "General"
        wb_f.save(aud_f)
        wb_f.close()
        self.assertIn("MONEY_NUMBER_FORMAT", {x["code"] for x in batch_lint.lint_target(d_fmt, EXAMPLE_PROFILE)["findings"]})

        # 3) CHECKLIST_BLANK_ITEM_ROW
        d_blk = self.root / "guard_chk_blank"
        _, _, chk_b = self._build_clean_batch(d_blk)
        wb_cb = load_workbook(chk_b)
        wb_cb["资料符合性核查表"]["D42"] = None
        wb_cb["资料符合性核查表"]["E42"] = None
        wb_cb.save(chk_b)
        wb_cb.close()
        self.assertIn("CHECKLIST_BLANK_ITEM_ROW", {x["code"] for x in batch_lint.lint_target(d_blk, EXAMPLE_PROFILE)["findings"]})

        # 4) CHECKLIST_OPINION_REF_INVALID, CHECKLIST_OPINION_REF_MISMATCH, and clean ref match
        d_ref = self.root / "guard_chk_ref"
        op_r, _, chk_r = self._build_clean_batch(d_ref)
        wb_cr = load_workbook(chk_r)
        wb_cr["资料符合性核查表"]["E38"] = "×"
        wb_cr["资料符合性核查表"]["F38"] = "（见意见第9条）"
        wb_cr.save(chk_r)
        wb_cr.close()
        self.assertIn("CHECKLIST_OPINION_REF_INVALID", {x["code"] for x in batch_lint.lint_target(d_ref, EXAMPLE_PROFILE)["findings"]})

        wb_cr2 = load_workbook(chk_r)
        wb_cr2["资料符合性核查表"]["F38"] = "SYN999 协议缺失（见意见第2条）"
        wb_cr2.save(chk_r)
        wb_cr2.close()
        op_r.unlink()
        render_opinion.build_opinion(
            {
                "stage": "PAYMENT",
                "categories": ["land", "pond"],
                "batch": "东段第一批",
                "audit_date": "2026-11-24",
                "amounts": {"submitted": "1500.00", "audited": "1500.00", "delta": "0.00"},
                "overview_summary": "根据本批送审资料，东段第一批已完成征地面积1.0000亩，送审补偿金额为1500.00元，其中：",
                "overview_items": [
                    {"text": "（一）征收土地1.0000亩，土地补偿1000.00元，留用地补偿200.00元，合计1200.00元。", "amount": "1200.00"},
                    {"text": "（二）鱼塘水面0.2000亩，补偿300.00元。", "amount": "300.00"},
                ],
                "bases": ["《示例补偿标准》（示政〔2024〕1号）", "《征地补偿安置协议书》"],
                "findings": [
                    "征收土地红线图未加盖测绘公司的公章，请完善。",
                    "测量地号 SYN999 缺少征地补偿安置协议书，请补充完善。",
                ],
            },
            op_r,
            EXAMPLE_PROFILE,
        )
        self.assertIn("CHECKLIST_OPINION_REF_MISMATCH", {x["code"] for x in batch_lint.lint_target(d_ref, EXAMPLE_PROFILE)["findings"]})

        wb_cr3 = load_workbook(chk_r)
        wb_cr3["资料符合性核查表"]["F38"] = "SYN999 协议缺失（见意见第1条）"
        wb_cr3.save(chk_r)
        wb_cr3.close()
        res_ref_ok = batch_lint.lint_target(d_ref, EXAMPLE_PROFILE)
        self.assertEqual(res_ref_ok["errors"], 0, msg=json.dumps(res_ref_ok["findings"], ensure_ascii=False))

        # 5) FEE_DELTA_MISSING_REASON and OPINION_STYLE_DIGIT_COUNT_TAG / OPINION_STYLE_QUOTED_VALUE
        d_fee = self.root / "guard_fee_and_style"
        op_df, aud_df, _ = self._build_clean_batch(d_fee, categories=("land", "pond"), has_land_crop=False)
        wb_df = load_workbook(aud_df)
        wb_df["补偿审核汇总表"]["AE6"] = 1400.0
        wb_df["补偿审核汇总表"]["AF6"] = -100.0
        wb_df["补偿审核汇总表"]["AE9"] = 1400.0
        wb_df["补偿审核汇总表"]["AF9"] = -100.0
        wb_df.save(aud_df)
        wb_df.close()
        op_df.unlink()
        render_opinion.build_opinion(
            {
                "stage": "PAYMENT",
                "categories": ["land", "pond"],
                "batch": "东段第一批",
                "audit_date": "2026-11-24",
                "amounts": {"submitted": "1500.00", "audited": "1400.00", "delta": "-100.00"},
                "overview_summary": "根据本批送审资料，东段第一批已完成征地面积1.0000亩，送审补偿金额为1500.00元，其中：",
                "overview_items": [
                    {"text": "（一）征收土地1.0000亩，土地补偿1000.00元，留用地补偿200.00元，合计1200.00元。", "amount": "1200.00"},
                    {"text": "（二）鱼塘水面0.2000亩，补偿300.00元。", "amount": "300.00"},
                ],
                "bases": ["《示例补偿标准》（示政〔2024〕1号）", "《征地补偿安置协议书》"],
                "findings": [
                    "征收土地红线图未加盖测绘公司的公章，请完善。",
                    "测量地号 SYN001 所附账户“123456”（18位）与协议不一致，请核实。",
                ],
            },
            op_df,
            EXAMPLE_PROFILE,
        )
        codes_fs = {x["code"]: x["severity"] for x in batch_lint.lint_target(d_fee, EXAMPLE_PROFILE)["findings"]}
        self.assertEqual(codes_fs.get("FEE_DELTA_MISSING_REASON"), "ERROR")
        self.assertEqual(codes_fs.get("OPINION_STYLE_DIGIT_COUNT_TAG"), "WARN")
        self.assertEqual(codes_fs.get("OPINION_STYLE_QUOTED_VALUE"), "WARN")

    def test_profiles_conform_to_schema(self) -> None:
        schema = json.loads((ROOT / "contracts" / "project_profile.schema.json").read_text(encoding="utf-8"))
        targets = [EXAMPLE_PROFILE]
        local_prof = ROOT / ".local" / "project_profile.json"
        if local_prof.is_file():
            targets.append(local_prof)

        try:
            import jsonschema  # type: ignore
        except ImportError:
            jsonschema = None

        for ppath in targets:
            data = json.loads(ppath.read_text(encoding="utf-8"))
            if jsonschema is not None:
                jsonschema.validate(instance=data, schema=schema)
            # Structural fallback check (verifies additionalProperties=false even without jsonschema package)
            self.assertTrue(set(schema["required"]) <= set(data.keys()), msg=ppath.name)
            self.assertEqual(set(data["opinion"].keys()) - set(schema["properties"]["opinion"]["properties"].keys()), set(), msg=ppath.name)
            self.assertEqual(set(data["checklist"].keys()) - set(schema["properties"]["checklist"]["properties"].keys()), set(), msg=ppath.name)

    def test_codex_review_p0_p1_builder_and_extractor_fixes(self) -> None:
        # 1) P0-1: Building & grave pending_amt=True propagates IF=""/COUNTIFS guards into summary (never 0)
        bld_pending = self.root / "bld_pending.xlsx"
        build_audit_table.build_audit_table(
            {
                "kind": "building",
                "categories": ["building"],
                "batch": "东段第三批",
                "village": "示例村",
                "rows": [
                    {"id": "B01", "name": "", "item": "集体围墙", "unit": "㎡", "qty": 1.0, "std": 1.005},
                    {"id": "B02", "name": "示例户", "item": "待核雨棚", "unit": "㎡", "qty": 2.0, "std": 50.0, "amt": 100.0, "pending_amt": True},
                ],
            },
            bld_pending,
            EXAMPLE_PROFILE,
        )
        wb_bp = load_workbook(bld_pending)
        det_bp = next(wb_bp[s] for s in wb_bp.sheetnames if s.endswith("审核明细表"))
        sm_bp = next(wb_bp[s] for s in wb_bp.sheetnames if s.endswith("审核汇总表"))
        self.assertAlmostEqual(det_bp["K4"].value, 1.01)  # P1-8 ROUND_HALF_UP
        self.assertIsNone(det_bp["N5"].value)
        self.assertIn('=IF(', sm_bp["F5"].value)
        self.assertIn('COUNTIFS(A4:A5', sm_bp["F6"].value)  # P1-7 keyed on col A, not name col C
        wb_bp.close()

        # Building audit_amt + audit_qty conflict raises ValueError (P1-6)
        with self.assertRaises(ValueError):
            build_audit_table.build_audit_table(
                {
                    "kind": "building",
                    "categories": ["building"],
                    "batch": "东段第三批",
                    "village": "示例村",
                    "rows": [{"id": "B01", "item": "墙", "qty": 1, "std": 10, "audit_amt": 8, "audit_qty": 1}],
                },
                self.root / "bad_bld.xlsx",
                EXAMPLE_PROFILE,
            )

        # Building n=2 & n=4 matrix + grave n=1 & n=4 matrix (with pending_amt=True)
        for nrows in (2, 4):
            out_bn = self.root / f"bld_n{nrows}.xlsx"
            rows_bn = [{"id": f"B{i}", "item": "构筑物", "unit": "项", "qty": 1, "std": 100} for i in range(1, nrows + 1)]
            res_bn = build_audit_table.build_audit_table(
                {"kind": "building", "categories": ["building"], "batch": "东段第三批", "village": "示例村", "rows": rows_bn},
                out_bn,
                EXAMPLE_PROFILE,
            )
            self.assertEqual(res_bn["detail_total_row"], 4 + nrows)

        grv_pend = self.root / "grave_pending_n4.xlsx"
        res_gp = build_audit_table.build_audit_table(
            {
                "kind": "grave",
                "categories": ["grave"],
                "batch": "东段第四批",
                "rows": [
                    {"grave_id": "M1", "land_id": "S1", "name": "甲", "village": "一村", "qty": 1, "std": 2000, "amt": 2000},
                    {"grave_id": "M2", "land_id": "S2", "name": "乙", "village": "一村", "qty": 1, "std": 2000, "amt": 2000, "pending_amt": True},
                    {"grave_id": "M3", "land_id": "S3", "name": "丙", "village": "二村", "qty": 1, "std": 2000, "amt": 2000},
                    {"grave_id": "M4", "land_id": "S4", "name": "丁", "village": "三村", "qty": 1, "std": 2000, "amt": 2000},
                    {"grave_id": "M5", "land_id": "S5", "name": "戊", "village": "四村", "qty": 1, "std": 2000, "amt": 2000},
                ],
            },
            grv_pend,
            EXAMPLE_PROFILE,
        )
        self.assertEqual(res_gp["summary_total_row"], 7)
        wb_gp = load_workbook(grv_pend)
        sm_gp = wb_gp["坟墓审核汇总表"]
        self.assertIn("COUNTIFS(", sm_gp["F3"].value)
        self.assertNotIn("COUNTIFS(", sm_gp["D3"].value)
        wb_gp.close()

        # 2) P0-2, P1-3, P1-4, P1-5, P1-9, P1-10: Land missing stays pending, mixed class raises,
        # no cross-parcel name inherit, overrides update summary rates, notes print to BK
        with self.assertRaises(ValueError):
            build_audit_table.build_audit_table(
                {
                    "kind": "land",
                    "categories": ["land"],
                    "batch": "东段第一批",
                    "village": "示例村",
                    "rows": [{"id": "Z1", "name": "甲", "areas": {"农用地": 1.0, "林地": 2.0}, "land_std": 40000, "land_amt": 120000}],
                },
                self.root / "bad_mixed.xlsx",
                EXAMPLE_PROFILE,
            )

        land_edge = self.root / "land_edge.xlsx"
        res_le = build_audit_table.build_audit_table(
            {
                "kind": "land",
                "categories": ["land"],
                "batch": "东段第一批",
                "village": "示例村",
                "reserve_ratio": 0.15,
                "rows": [
                    # Missing land_std & land_amt stays None; res_area=None with non-zero res_amt stays L=None, Y=None
                    {"id": "Z1", "name": "甲", "areas": {"农用地": 1.0}, "land_std": None, "land_amt": None, "res_area": None, "res_std": 40000, "res_amt": 6000},
                    # New parcel ID with empty name must NOT inherit "甲"; audit_overrides updates summary L; note goes into BK print_area
                    {"id": "Z2", "name": "", "areas": {"农用地": 1.0}, "land_std": 100.0, "land_amt": 100.0, "audit_overrides": {"W": 80.0}, "note": "核减单价测试备注"},
                ],
            },
            land_edge,
            EXAMPLE_PROFILE,
        )
        self.assertTrue(any("missing owner name" in w for w in res_le["warnings"]))
        wb_le = load_workbook(land_edge)
        det_le = wb_le["补偿审核明细表"]
        sm_le = wb_le["补偿审核汇总表"]
        self.assertIsNone(det_le["J6"].value)
        self.assertIsNone(det_le["L6"].value)
        self.assertIsNone(det_le["Y6"].value)
        self.assertIsNone(det_le["B7"].value)  # did NOT inherit "甲" from Z1
        self.assertIn("$BK$8", det_le.print_area)  # P1-10 note column included
        wb_le.close()

        # Separate single-class table verifies audit_overrides W=80 propagates to sm["L6"] and E6=100
        land_rate = self.root / "land_rate.xlsx"
        build_audit_table.build_audit_table(
            {
                "kind": "land",
                "categories": ["land"],
                "batch": "东段第一批",
                "village": "示例村",
                "rounding": "exact",
                "reserve_land_rounding": "exact",
                "rows": [{"id": "Z1", "name": "甲", "areas": {"农用地": 1.0}, "land_std": 100.0, "land_amt": 100.0, "res_area": 0.0, "res_amt": 0.0, "audit_overrides": {"W": 80.0}}],
            },
            land_rate,
            EXAMPLE_PROFILE,
        )
        wb_lr = load_workbook(land_rate)
        self.assertEqual(wb_lr["补偿审核汇总表"]["E6"].value, 100.0)
        self.assertEqual(wb_lr["补偿审核汇总表"]["L6"].value, 80.0)
        self.assertNotEqual(wb_lr["补偿审核明细表"]["Y6"].value, 0)  # P1-9 exact not overridden by res_area=0.0
        wb_lr.close()

        # 3) P1-1, P1-2: extractor keeps blank-B/C=0 row with AB>0 and reports AC mismatch
        src_edge = self.root / "src_extract_edge.xlsx"
        wb_se = Workbook()
        ws_se = wb_se.active
        ws_se["A2"] = "地号"
        ws_se["B2"] = "权属人"
        ws_se["C2"] = "征地总面积"
        ws_se["A3"] = "SYN301"
        ws_se["C3"] = 0.0
        ws_se["AB3"] = 500.0
        ws_se["AC3"] = 999.0
        ws_se["A4"] = "合计"
        wb_se.save(src_edge)
        wb_se.close()
        ext = build_audit_table.extract_land_summary_spec(src_edge, batch="东段第一批", village_override="示例村")
        self.assertEqual(len(ext["rows"]), 1)
        self.assertEqual(ext["rows"][0]["submitted_total"], 999.0)
        self.assertTrue(any("AC列送审总额" in w for w in ext.get("extraction_warnings", [])))

        # 4) P1-12 & P1-17: fill_checklist writes opinion_ref into col F; render_opinion appends adjustment_reason
        chk_ref_out = self.root / "chk_opinion_ref.xlsx"
        fill_checklist.fill_checklist(
            {
                "stage": "PAYMENT",
                "categories": ["land"],
                "has_land_crop": False,
                "batch": "东段第一批",
                "rows": {
                    "38": {"scan": "×", "opinion_ref": 1},
                    "40": {"electronic": "√", "scan": "√"},
                    "41": {"scan": "√"},
                    "42": {"scan": "√"},
                    "43": {"scan": "√"},
                    "58": {"electronic": "√"},
                },
            },
            chk_ref_out,
            EXAMPLE_PROFILE,
            strict=True,
        )
        wb_cr = load_workbook(chk_ref_out)
        self.assertIn("见意见第1条", str(wb_cr["资料符合性核查表"]["F38"].value))
        wb_cr.close()

        op_cust = self.root / "op_custom_reason.docx"
        res_oc = render_opinion.build_opinion(
            {
                "stage": "PAYMENT",
                "categories": ["land"],
                "batch": "东段第一批",
                "audit_date": "2026-11-24",
                "amounts": {"submitted": "1200.00", "audited": "1100.00", "delta": "-100.00"},
                "amount_conclusion": "核减100.00元",
                "adjustment_reason": "按实测扣除道路面积核减100.00元",
                "overview_summary": "根据本批送审资料，东段第一批已完成征地面积1.0000亩，送审补偿金额为1200.00元，其中：",
                "overview_items": [{"text": "（一）征收土地1.0000亩，土地补偿1000.00元，留用地补偿200.00元，合计1200.00元。", "amount": "1200.00"}],
                "bases": ["《征地补偿安置协议书》"],
                "findings": ["征收土地红线图未加盖测绘公司的公章，请完善。"],
            },
            op_cust,
            EXAMPLE_PROFILE,
        )
        self.assertEqual(res_oc["warnings"], [])
        self.assertIn("按实测扣除道路面积核减100.00元", "\n".join(p.text for p in Document(str(op_cust)).paragraphs))

    def test_codex_review_batch_lint_counterexamples(self) -> None:
        # 1) Quoted comma sheet name print_area, hidden row 1 (not double title), print_title_rows 1:3 (double title)
        d = self.root / "lint_counterexamples"
        op_p, aud_p, chk_p = self._build_clean_batch(d)
        wb = load_workbook(aud_p)
        sm = wb["补偿审核汇总表"]
        sm.title = "示例,村审核汇总表"
        sm.print_area = "'示例,村审核汇总表'!$A$2:$K$9,'示例,村审核汇总表'!$L$2:$AF$9"
        sm["A1"] = "示例高速东段第一批征收土地及基础青苗补偿审核汇总表"
        wb["补偿审核明细表"].row_dimensions[1].hidden = True
        wb["补偿审核明细表"].print_area = "'补偿审核明细表'!$A$1:$BK$9"
        wb.save(aud_p)
        wb.close()
        # Rename A1 & oddHeader to match renamed sheet? Sheet title != header is fine (ATTACHMENT checks only), check DOUBLE_TITLE false positive absent
        res1 = batch_lint.lint_target(d, EXAMPLE_PROFILE)
        codes1 = {x["code"] for x in res1["findings"]}
        self.assertNotIn("DOUBLE_TITLE", codes1)
        self.assertNotIn("PRINT_AREA_SHORT", codes1)

        # print_title_rows="1:3" with visible row 1 triggers DOUBLE_TITLE even if print_area starts at A2
        wb2 = load_workbook(aud_p)
        wb2["补偿审核明细表"].row_dimensions[1].hidden = False
        wb2["补偿审核明细表"].print_area = "'补偿审核明细表'!$A$2:$BK$9"
        wb2["补偿审核明细表"].print_title_rows = "1:3"
        wb2.save(aud_p)
        wb2.close()
        self.assertIn("DOUBLE_TITLE", {x["code"] for x in batch_lint.lint_target(d, EXAMPLE_PROFILE)["findings"]})

        # 2) MONEY_NUMBER_FORMAT rejects 0.000, 0.00;0, text "100"; accepts #,##0.00
        self.assertTrue(batch_lint._is_valid_money_format("#,##0.00;(#,##0.00);\"-\"", {2}))
        self.assertFalse(batch_lint._is_valid_money_format("0.000", {2}))
        self.assertFalse(batch_lint._is_valid_money_format("0.00;0", {2}))
        self.assertFalse(batch_lint._is_valid_money_format("General", {2}))

        d2 = self.root / "lint_money_text"
        _, aud2, _ = self._build_clean_batch(d2)
        wb_m = load_workbook(aud2)
        wb_m["补偿审核明细表"]["K6"] = "1000.00"
        wb_m.save(aud2)
        wb_m.close()
        self.assertIn("MONEY_NUMBER_FORMAT", {x["code"] for x in batch_lint.lint_target(d2, EXAMPLE_PROFILE)["findings"]})

        # 3) CHECKLIST_INVALID_MARK & section-keyed fee_map & exact OBJ matching & reversed range
        d3 = self.root / "lint_refs_and_marks"
        op3, _, chk3 = self._build_clean_batch(d3)
        wb_c = load_workbook(chk3)
        wb_c["资料符合性核查表"]["D42"] = "待核"
        wb_c["资料符合性核查表"]["E38"] = "×"
        wb_c["资料符合性核查表"]["F38"] = "（见补偿费用审核第1条）"
        wb_c.save(chk3)
        wb_c.close()
        op3.unlink()
        render_opinion.build_opinion(
            {
                "stage": "PAYMENT",
                "categories": ["land", "pond"],
                "batch": "东段第一批",
                "audit_date": "2026-11-24",
                "amounts": {"submitted": "1500.00", "audited": "1500.00", "delta": "0.00"},
                "overview_summary": "根据本批送审资料，东段第一批已完成征地面积1.0000亩，送审补偿金额为1500.00元，其中：",
                "overview_items": [
                    {"text": "（一）征收土地1.0000亩，土地补偿1000.00元，留用地补偿200.00元，合计1200.00元。", "amount": "1200.00"},
                    {"text": "（二）鱼塘水面0.2000亩，补偿300.00元。", "amount": "300.00"},
                ],
                "bases": ["《征地补偿安置协议书》"],
                "findings": [],
            },
            op3,
            EXAMPLE_PROFILE,
        )
        # Inject a numbered item inside （二）补偿费用审核 while （一）合规性审查 is "无。"
        doc3 = Document(str(op3))
        i_fee = next(i for i, p in enumerate(doc3.paragraphs) if p.text.strip().startswith("（二）补偿费用审核"))
        p_extra = doc3.paragraphs[i_fee + 1]._p
        from copy import deepcopy as _dc
        new_p = _dc(p_extra)
        p_extra.addnext(new_p)
        render_opinion.set_runs(doc3.paragraphs[i_fee + 2], [("1.说明事项测试。", False)], "仿宋", 16.0)
        doc3.save(str(op3))
        codes3 = {x["code"] for x in batch_lint.lint_target(d3, EXAMPLE_PROFILE)["findings"]}
        self.assertIn("CHECKLIST_INVALID_MARK", codes3)
        self.assertNotIn("CHECKLIST_OPINION_REF_INVALID", codes3)  # P1-14 fee_map resolves even with "无。"

        # Reversed range & SYN01 vs SYN010 exact match
        wb_c2 = load_workbook(chk3)
        wb_c2["资料符合性核查表"]["D42"] = "√"
        wb_c2["资料符合性核查表"]["F38"] = "（第3至1条）"
        wb_c2.save(chk3)
        wb_c2.close()
        self.assertIn("CHECKLIST_OPINION_REF_INVALID", {x["code"] for x in batch_lint.lint_target(d3, EXAMPLE_PROFILE)["findings"]})

        # 4) FEE_DELTA_MISSING_REASON accepts "已扣除道路面积，核减100.00元。" & rejects "原因待核实"
        d4 = self.root / "lint_fee_counterexamples"
        op4, aud4, _ = self._build_clean_batch(d4)
        wb_f4 = load_workbook(aud4)
        wb_f4["补偿审核汇总表"]["AE6"] = 1400.0
        wb_f4["补偿审核汇总表"]["AF6"] = -100.0
        wb_f4["补偿审核汇总表"]["AE9"] = 1400.0
        wb_f4["补偿审核汇总表"]["AF9"] = -100.0
        wb_f4.save(aud4)
        wb_f4.close()
        doc4 = Document(str(op4))
        for p in doc4.paragraphs:
            if "审核金额：壹仟伍佰元整" in p.text:
                render_opinion.set_runs(p, [("审核金额：壹仟肆佰元整（￥1400.00）", True)], "仿宋", 16.0)
            elif "核减金额：零元整" in p.text:
                render_opinion.set_runs(p, [("核减金额：壹佰元整（￥100.00）", True)], "仿宋", 16.0)
            elif "送审金额为1500.00元" in p.text:
                render_opinion.set_runs(p, [("已扣除道路面积，送审金额为1500.00元，审核金额为1400.00元，核减100.00元。", False)], "仿宋", 16.0)
        doc4.save(str(op4))
        self.assertNotIn("FEE_DELTA_MISSING_REASON", {x["code"] for x in batch_lint.lint_target(d4, EXAMPLE_PROFILE)["findings"]})

        doc4b = Document(str(op4))
        for p in doc4b.paragraphs:
            if "已扣除道路面积" in p.text:
                render_opinion.set_runs(p, [("送审金额为1500.00元，审核金额为1400.00元，核减100.00元（原因待核实）。", False)], "仿宋", 16.0)
        doc4b.save(str(op4))
        self.assertIn("FEE_DELTA_MISSING_REASON", {x["code"] for x in batch_lint.lint_target(d4, EXAMPLE_PROFILE)["findings"]})


    def test_protocol_basis_switch_by_kind(self) -> None:
        """纯坟墓/纯房屋批次第 10 条按类别切换；混合类别与显式依据不改写。"""
        profile = render_opinion.load_profile(EXAMPLE_PROFILE)
        land_protocols = [
            "《示例补偿标准》（示政〔2024〕1号）",
            "《征地补偿安置协议书》",
            "《地上青苗征收补偿协议》",
        ]

        # 1) 类别判定：只有纯坟墓/纯房屋（不含 land）才切换
        self.assertEqual(render_opinion.protocol_basis_kind(["grave"]), "grave")
        self.assertEqual(render_opinion.protocol_basis_kind(["building"]), "building")
        self.assertEqual(render_opinion.protocol_basis_kind(["GRAVE"]), "grave")
        self.assertIsNone(render_opinion.protocol_basis_kind(["land", "grave"]))
        self.assertIsNone(render_opinion.protocol_basis_kind(["land"]))
        self.assertIsNone(render_opinion.protocol_basis_kind([]))
        self.assertEqual(render_opinion.protocol_basis_kind([], "grave"), "grave")
        self.assertIsNone(render_opinion.protocol_basis_kind(["land"], "grave"))

        # 2) 只替换土地/青苗主协议；其余条目原样保留，重复条目去重
        self.assertEqual(
            render_opinion.switch_protocol_basis(land_protocols, "grave", profile),
            ["《示例补偿标准》（示政〔2024〕1号）", "《坟墓迁移补偿协议书》等。"],
        )
        self.assertEqual(
            render_opinion.switch_protocol_basis(land_protocols, "building", profile),
            [
                "《示例补偿标准》（示政〔2024〕1号）",
                "《房屋征收补偿安置协议书》《征收地上构建物补偿协议书》等。",
            ],
        )
        # 已是定制非土地协议的依据原样保留
        self.assertEqual(
            render_opinion.switch_protocol_basis(["《坟墓迁移补偿协议书》等。"], "grave", profile),
            ["《坟墓迁移补偿协议书》等。"],
        )
        # 无类别（混合/土地批次）不改写
        self.assertEqual(
            render_opinion.switch_protocol_basis(land_protocols, None, profile), land_protocols
        )

        # 3) Profile 的 protocol_basis_by_kind 可覆盖内置默认值
        custom = json.loads(EXAMPLE_PROFILE.read_text(encoding="utf-8"))
        custom.setdefault("opinion", {})["protocol_basis_by_kind"] = {"grave": "《示例坟墓协议》等。"}
        self.assertEqual(
            render_opinion.switch_protocol_basis(land_protocols, "grave", custom)[-1],
            "《示例坟墓协议》等。",
        )

        # 4) run_batch 取依据：未显式给 --bases/table_spec["bases"] 时按类别切换
        resolved = run_batch._resolve_bases(
            None, None, EXAMPLE_PROFILE, {"kind": "grave", "categories": ["grave"]}
        )
        self.assertNotIn("《征地补偿安置协议书》", resolved)
        self.assertIn("《坟墓迁移补偿协议书》等。", resolved)
        resolved_b = run_batch._resolve_bases(
            None, None, EXAMPLE_PROFILE, {"kind": "building", "categories": ["building"]}
        )
        self.assertIn("《房屋征收补偿安置协议书》《征收地上构建物补偿协议书》等。", resolved_b)
        # 显式 table_spec["bases"] 一律原样返回（人工已定的依据不再改写）
        explicit = ["《征地补偿安置协议书》"]
        self.assertEqual(
            run_batch._resolve_bases(None, None, EXAMPLE_PROFILE, {"kind": "grave", "bases": explicit}),
            explicit,
        )

        # 5) render_payment：二、审核依据 里的土地协议被替换，且不出现两条重复协议
        out = self.root / "grave_basis.docx"
        spec = {
            "stage": "PAYMENT",
            "categories": ["grave"],
            "batch": "东段第九批",
            "audit_date": "2026-11-24",
            "amounts": {"submitted": "2000.00", "audited": "2000.00", "delta": "0.00"},
            "overview_summary": "根据本批送审资料，东段第九批送审补偿金额为2000.00元，其中：",
            "overview_items": [{"text": "（一）迁移坟墓1穴，补偿2000.00元。", "amount": "2000.00"}],
            "bases": land_protocols,
            "findings": [],
        }
        render_opinion.build_opinion(spec, out, EXAMPLE_PROFILE)
        paras = [p.text for p in Document(str(out)).paragraphs]
        i1 = next(i for i, t in enumerate(paras) if t.strip().startswith("二、审核依据"))
        i2 = next(i for i, t in enumerate(paras) if i > i1 and t.strip().startswith("三、审核意见"))
        bases = [t for t in paras[i1 + 1: i2] if t.strip()]
        self.assertEqual(sum("坟墓迁移补偿协议书" in t for t in bases), 1, msg=bases)
        self.assertFalse(any("征地补偿安置协议书" in t or "青苗征收补偿协议" in t for t in bases), msg=bases)
        self.assertTrue(any("示例补偿标准" in t for t in bases), msg=bases)

    def test_page_setup_helpers_keep_single_scale_mode(self) -> None:
        """百分比 scale 与 fitToPage 互斥；期望段数按生成器同一套分区规则计算。"""
        from openpyxl import Workbook as _Workbook
        from openpyxl.worksheet.properties import PageSetupProperties

        ws = _Workbook().active
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 1
        ws.col_breaks.brk = [1, 2]
        build_audit_table.set_percent_scale(ws, 42)
        self.assertFalse(ws.sheet_properties.pageSetUpPr.fitToPage)
        self.assertEqual(ws.page_setup.scale, 42)
        self.assertIsNone(ws.page_setup.fitToWidth)
        self.assertIsNone(ws.page_setup.fitToHeight)

        build_audit_table.set_fit_to_page(ws, fit_to_height=0)
        self.assertTrue(ws.sheet_properties.pageSetUpPr.fitToPage)
        self.assertIsNone(ws.page_setup.scale)
        self.assertEqual((ws.page_setup.fitToWidth, ws.page_setup.fitToHeight), (1, 0))
        self.assertEqual(list(ws.col_breaks.brk), [])

        # scale=None 时不得改动 fitToPage 态（不误清合法单页宽设置）
        ws2 = _Workbook().active
        ws2.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        build_audit_table.set_percent_scale(ws2, None)
        self.assertTrue(ws2.sheet_properties.pageSetUpPr.fitToPage)
        self.assertIsNone(ws2.page_setup.scale)

        # 期望打印段数：三个大分区整块可见 -> 3 段；中间分区整块隐藏 -> 相邻合并成 1 段
        blank = _Workbook().active
        self.assertEqual(batch_lint._expected_detail_print_runs(blank), 3)
        for col in build_audit_table._col_span("AD", "AT"):
            blank.column_dimensions[col].hidden = True
        self.assertEqual(batch_lint._expected_detail_print_runs(blank), 1)

    def test_restore_page_setup_after_external_save(self) -> None:
        """重算软件会省略等于 OOXML 默认值的 fitToWidth/fitToHeight，回写后必须显式存在。"""
        from openpyxl.worksheet.properties import PageSetupProperties

        path = self.root / "ps_restore.xlsx"
        wb = Workbook()
        ws = wb.active
        ws.title = "示例明细表"
        ws["A1"] = "示例"
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        ws.page_setup.fitToWidth = None
        ws.page_setup.fitToHeight = None
        wb.save(path)
        wb.close()

        fit_state = {"fit_to_page": True, "scale": None, "fit_to_width": 1, "fit_to_height": 0}
        build_audit_table.restore_page_setup(path, {"示例明细表": fit_state})
        wb2 = load_workbook(path)
        ws2 = wb2["示例明细表"]
        self.assertTrue(ws2.sheet_properties.pageSetUpPr.fitToPage)
        self.assertIsNone(ws2.page_setup.scale)
        self.assertEqual(ws2.page_setup.fitToWidth, 1)
        self.assertEqual(ws2.page_setup.fitToHeight, 0)
        wb2.close()

        # 幂等：口径已正确时不再改写文件
        before = path.read_bytes()
        build_audit_table.restore_page_setup(path, {"示例明细表": fit_state})
        self.assertEqual(path.read_bytes(), before)

        # 百分比缩放表：写回 scale 并清掉 fitToWidth/fitToHeight（保留唯一口径）
        pct_state = {"fit_to_page": False, "scale": 42, "fit_to_width": None, "fit_to_height": None}
        build_audit_table.restore_page_setup(path, {"示例明细表": pct_state})
        wb3 = load_workbook(path)
        ws3 = wb3["示例明细表"]
        self.assertFalse(bool(getattr(ws3.sheet_properties.pageSetUpPr, "fitToPage", False)))
        self.assertEqual(ws3.page_setup.scale, 42)
        self.assertIsNone(ws3.page_setup.fitToWidth)
        self.assertIsNone(ws3.page_setup.fitToHeight)
        wb3.close()

    def test_build_audit_table_page_setup_is_single_valued(self) -> None:
        """制表器落盘只有一种缩放口径；土地明细多分区必须多段打印区域。"""
        land_out = self.root / "ps_land.xlsx"
        build_audit_table.build_audit_table(
            {
                "kind": "land",
                "categories": ["land", "crop"],
                "batch": "东段第一批",
                "village": "示例村",
                "reserve_ratio": 0.15,
                "rows": [
                    {
                        "id": "SYN301",
                        "name": "示例组",
                        "category": "其他农用地",
                        "areas": {"其他农用地": 0.5},
                        "land_std": None,
                        "land_amt": 0.0,
                        "res_area": 0.0,
                        "res_std": 0.0,
                        "res_amt": 0.0,
                        "crop_area": 0.5,
                        "crop_type": "一般青苗",
                        "crop_std": 3000.0,
                        "crop_amt": 1500.0,
                    }
                ],
            },
            land_out,
            EXAMPLE_PROFILE,
        )
        wb = load_workbook(land_out)
        det = wb["补偿审核明细表"]
        sm = wb["补偿审核汇总表"]
        for ws in (det, sm):
            fit = bool(getattr(ws.sheet_properties.pageSetUpPr, "fitToPage", False))
            if fit:
                self.assertIsNone(ws.page_setup.scale, msg=f"{ws.title} fitToPage 与 scale 并存")
                self.assertGreaterEqual(int(ws.page_setup.fitToWidth or 0), 1, msg=ws.title)
            else:
                self.assertIsNotNone(ws.page_setup.scale, msg=f"{ws.title} 两种缩放口径都没有")
        self.assertEqual(list(det.col_breaks.brk), [])
        raw = det.print_area if isinstance(det.print_area, list) else [str(det.print_area)]
        areas: list[str] = []
        for entry in raw:
            areas.extend(batch_lint._split_print_areas(str(entry)))
        self.assertGreaterEqual(len(areas), 2, msg=f"土地明细多分区却只有 {len(areas)} 段: {areas}")
        self.assertEqual(len(areas), batch_lint._expected_detail_print_runs(det))
        wb.close()

        for kind, spec, output in (
            (
                "building",
                {
                    "kind": "building",
                    "categories": ["building"],
                    "batch": "东段第三批",
                    "village": "示例村",
                    "rows": [
                        {
                            "id": "SYN_B11",
                            "name": "示例户",
                            "item": "砖墙",
                            "unit": "㎡",
                            "qty": 10.0,
                            "std": 100.0,
                            "amt": 1000.0,
                        }
                    ],
                },
                self.root / "ps_building.xlsx",
            ),
            (
                "grave",
                {
                    "kind": "grave",
                    "categories": ["grave"],
                    "batch": "东段第四批",
                    "rows": [
                        {
                            "grave_id": "M11",
                            "land_id": "SYN11",
                            "name": "示例户甲",
                            "village": "示例一村",
                            "place": "山坡",
                            "grave_type": "单穴",
                            "qty": 1,
                            "std": 2000.0,
                            "amt": 2000.0,
                        }
                    ],
                },
                self.root / "ps_grave.xlsx",
            ),
        ):
            build_audit_table.build_audit_table(spec, output, EXAMPLE_PROFILE)
            wb_k = load_workbook(output)
            det_k = next(wb_k[s] for s in wb_k.sheetnames if s.endswith("审核明细表"))
            sm_k = next(wb_k[s] for s in wb_k.sheetnames if s.endswith("审核汇总表"))
            for ws_k, expected_height in ((det_k, 0), (sm_k, 1)):
                self.assertTrue(
                    ws_k.sheet_properties.pageSetUpPr.fitToPage, msg=f"{kind}/{ws_k.title} 应 fitToPage=True"
                )
                self.assertIsNone(ws_k.page_setup.scale, msg=f"{kind}/{ws_k.title} 仍残留 scale")
                self.assertEqual(ws_k.page_setup.fitToWidth, 1, msg=f"{kind}/{ws_k.title}")
                self.assertEqual(ws_k.page_setup.fitToHeight, expected_height, msg=f"{kind}/{ws_k.title}")
                self.assertEqual(list(ws_k.col_breaks.brk), [], msg=f"{kind}/{ws_k.title} 仍有手动分列符")
            wb_k.close()

    def test_batch_lint_page_setup_and_multi_run_gates(self) -> None:
        """分页/fitToPage 门禁：冲突态、缺单页宽、残留分列符、退化单段都要报错。"""
        from openpyxl.worksheet.pagebreak import Break
        from openpyxl.worksheet.properties import PageSetupProperties

        d = self.root / "guard_page_setup"
        _, aud, _ = self._build_clean_batch(d, categories=("land", "pond"), has_land_crop=False)
        page_codes = {
            "CONFLICTING_PAGE_SETUP",
            "MISSING_FIT_TO_WIDTH",
            "UNEXPECTED_COL_BREAKS",
            "DETAIL_SINGLE_PRINT_RUN",
        }
        base = batch_lint.lint_target(d, EXAMPLE_PROFILE)
        self.assertEqual(base["errors"], 0, msg=json.dumps(base["findings"], ensure_ascii=False))
        self.assertFalse(page_codes & {x["code"] for x in base["findings"]})

        # 1) fitToPage=True + 百分比 scale -> CONFLICTING_PAGE_SETUP（并带出 MISSING_FIT_TO_WIDTH）
        wb = load_workbook(aud)
        det = wb["补偿审核明细表"]
        det.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        det.page_setup.scale = 60
        aux = wb.create_sheet("打印_辅助")
        aux.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        aux.page_setup.scale = 50
        aux.print_area = "'打印_辅助'!$A$1:$C$3"
        wb.save(aud)
        wb.close()
        items1 = batch_lint.lint_target(d, EXAMPLE_PROFILE)["findings"]
        codes1 = {x["code"] for x in items1}
        self.assertIn("CONFLICTING_PAGE_SETUP", codes1)
        self.assertIn("MISSING_FIT_TO_WIDTH", codes1)
        conflicts = [x for x in items1 if x["code"] == "CONFLICTING_PAGE_SETUP"]
        self.assertTrue(conflicts)
        self.assertTrue(
            all("补偿审核明细表" in x["message"] for x in conflicts), msg="打印_ 辅助表必须跳过不参与门禁"
        )

        # 2) fitToPage=True + fitToWidth=1 + 无 scale -> 合规
        wb = load_workbook(aud)
        det = wb["补偿审核明细表"]
        det.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        det.page_setup.scale = None
        det.page_setup.fitToWidth = 1
        det.page_setup.fitToHeight = 0
        wb.save(aud)
        wb.close()
        codes2 = {x["code"] for x in batch_lint.lint_target(d, EXAMPLE_PROFILE)["findings"]}
        self.assertNotIn("CONFLICTING_PAGE_SETUP", codes2)
        self.assertNotIn("MISSING_FIT_TO_WIDTH", codes2)

        # 3) 多分区明细表残留手动分列符 -> UNEXPECTED_COL_BREAKS
        wb = load_workbook(aud)
        det = wb["补偿审核明细表"]
        det.col_breaks.brk = [Break(id=21)]
        wb.save(aud)
        wb.close()
        self.assertIn(
            "UNEXPECTED_COL_BREAKS",
            {x["code"] for x in batch_lint.lint_target(d, EXAMPLE_PROFILE)["findings"]},
        )

        # 4) 打印区域退化成单段整表 -> DETAIL_SINGLE_PRINT_RUN
        wb = load_workbook(aud)
        det = wb["补偿审核明细表"]
        det.col_breaks.brk = []
        det.print_area = "'补偿审核明细表'!$A$2:$BK$9"
        wb.save(aud)
        wb.close()
        codes4 = {x["code"] for x in batch_lint.lint_target(d, EXAMPLE_PROFILE)["findings"]}
        self.assertIn("DETAIL_SINGLE_PRINT_RUN", codes4)
        self.assertNotIn("UNEXPECTED_COL_BREAKS", codes4)

    def test_batch_lint_title_split_3_regression(self) -> None:
        """三项（含竹果木）标题第 3 行必须单独为'及地上竹果木补偿的审核意见'。"""
        d = self.root / "guard_title_split_3"
        op, _, _ = self._build_clean_batch(d, categories=("land", "crop", "tree"), has_land_crop=True)
        res = batch_lint.lint_target(d, EXAMPLE_PROFILE)
        self.assertEqual(res["errors"], 0, msg=json.dumps(res["findings"], ensure_ascii=False))
        doc = Document(str(op))
        line3 = next(p for p in doc.paragraphs if p.text.strip().endswith("的审核意见"))
        self.assertEqual(line3.text.strip(), "及地上竹果木补偿的审核意见")
        line3.runs[0].text = "补偿的审核意见"
        doc.save(str(op))
        codes = {x["code"] for x in batch_lint.lint_target(d, EXAMPLE_PROFILE)["findings"]}
        self.assertIn("BAD_TITLE_SPLIT_3", codes)


if __name__ == "__main__":
    unittest.main()
