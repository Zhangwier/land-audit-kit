"""Synthetic tests for fact_audit, run_batch (stage1/stage2), and multi-row merged headers."""
from __future__ import annotations

import json
import os
from pathlib import Path
import sys
import tempfile
import unittest

from docx import Document
from openpyxl import Workbook, load_workbook

TOOLS = Path(__file__).resolve().parents[1]
ROOT = TOOLS.parent
sys.path.insert(0, str(TOOLS))

import batch_lint  # noqa: E402
import build_audit_table  # noqa: E402
import fact_audit  # noqa: E402
import run_batch  # noqa: E402

EXAMPLE_PROFILE = ROOT / "examples" / "project_profile.example.json"


def _make_valid_id(prefix17: str) -> str:
    s = sum(int(prefix17[i]) * fact_audit.RESIDENT_ID_WEIGHTS[i] for i in range(17))
    return prefix17 + fact_audit.RESIDENT_ID_CHECK[s % 11]


class PipelineV2Tests(unittest.TestCase):
    def setUp(self):
        parent = os.environ.get("LAND_AUDIT_TEST_DIR")
        if not parent:
            raise RuntimeError("Set LAND_AUDIT_TEST_DIR to session scratch dir")
        self.tmp = tempfile.TemporaryDirectory(dir=parent)
        self.root = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def test_extract_land_summary_multi_row_merged_header(self) -> None:
        wb = Workbook()
        ws = wb.active
        ws["A1"] = "示例村土地、青苗补偿统计表"
        ws["A3"] = "村（居）委会：示例村委会"
        ws["A4"] = "土地测量地号"
        ws["B4"] = "户主"
        ws["C4"] = "征地及留用地补偿"
        ws["C5"] = "征地面积（亩）"
        ws["C6"] = "合计面积"
        ws["D6"] = "农用地"
        ws["J6"] = "补偿标准"
        ws["K6"] = "补偿金额"
        ws["L6"] = "留用地面积"
        ws["M6"] = "留用地标准"
        ws["N6"] = "留用地金额"
        ws["O6"] = "小计"
        ws["AC4"] = "合计金额"
        ws.merge_cells("A4:A6")
        ws.merge_cells("B4:B6")
        ws["A7"] = "SYN401"
        ws["B7"] = "合成户主"
        ws["C7"] = 1.0
        ws["D7"] = 1.0
        ws["J7"] = 10000.0
        ws["K7"] = 10000.0
        ws["L7"] = 0.15
        ws["M7"] = 20000.0
        ws["N7"] = 3000.0
        ws["O7"] = 13000.0
        ws["AC7"] = 13000.0
        ws["A8"] = "合计"
        ws["AC8"] = 13000.0
        p = self.root / "merged_summary.xlsx"
        wb.save(p)
        wb.close()

        spec = build_audit_table.extract_land_summary_spec(p, batch="东段第一批")
        self.assertEqual(len(spec["rows"]), 1)
        self.assertEqual(spec["rows"][0]["id"], "SYN401")
        self.assertEqual(spec["village"], "示例村委会")
        self.assertFalse(spec.get("extraction_warnings"))

    def test_fact_audit_catches_arith_cross_tree_crop_and_id_bank_phone(self) -> None:
        src = self.root / "batch_src"
        src.mkdir()

        stds_p = self.root / "stds.json"
        stds_p.write_text(
            json.dumps(
                {
                    "density_caps": {"fruit": 100, "misc": 200},
                    "fruit_keywords": ["荔枝"],
                    "misc_keywords": ["杂木"],
                    "bamboo_keywords": ["竹"],
                    "price_tiers": [
                        {
                            "name": "杂木按株",
                            "item_keywords": ["杂木"],
                            "spec_exclude_keywords": ["成片"],
                            "unit_keywords": ["棵"],
                            "allowed_prices": [13.0, 20.0, 50.0],
                        },
                        {
                            "name": "杂木成片按亩",
                            "item_keywords": ["杂木"],
                            "spec_keywords": ["成片"],
                            "unit_keywords": ["亩"],
                            "allowed_prices": [2000.0],
                        },
                    ],
                },
                ensure_ascii=False,
            ),
            encoding="utf-8",
        )

        # 1) 汇总表.xlsx (merged multi-row header, arith error + CROP_ON_NON_FARM + uncached formula + total mismatch)
        wb_sum = Workbook()
        ws_s = wb_sum.active
        ws_s["A4"], ws_s["B4"] = "测量地号", "户主"
        ws_s["C5"] = "征地面积"
        ws_s["C6"], ws_s["D6"], ws_s["E6"], ws_s["H6"], ws_s["I6"] = "合计面积", "农用地", "建设用地", "林地", "其他农用地"
        ws_s["J5"] = "土地补偿"
        ws_s["J6"], ws_s["K6"] = "补偿标准", "补偿金额"
        ws_s["L5"] = "留用地补偿"
        ws_s["L6"], ws_s["M6"], ws_s["N6"], ws_s["O6"] = "补偿面积", "补偿标准", "补偿金额", "小计"
        ws_s["P5"] = "土地部分"
        ws_s["P6"], ws_s["Q6"], ws_s["R6"] = "面积", "标准", "金额"
        ws_s["W5"] = "竹果木"
        ws_s["AB6"], ws_s["AC6"] = "金额", "合计金额"
        ws_s.merge_cells("A4:A6")
        ws_s.merge_cells("B4:B6")
        ws_s.merge_cells("C5:I5")
        ws_s.merge_cells("J5:K5")
        ws_s.merge_cells("L5:N5")
        ws_s.merge_cells("P5:R5")
        ws_s.merge_cells("W5:AB5")

        ws_s["A7"], ws_s["B7"] = "SYN01", "甲"
        ws_s["C7"], ws_s["E7"] = 1.0, 1.0  # construction land claiming crop -> CROP_ON_NON_FARM
        ws_s["J7"], ws_s["K7"] = 1000.0, 999.0  # arith mismatch (1000 vs 999)
        ws_s["P7"], ws_s["Q7"], ws_s["R7"] = 1.0, 200.0, 200.0
        ws_s["AB7"], ws_s["AC7"] = 4750.0, 6000.0  # grand total mismatch

        ws_s["A8"], ws_s["B8"] = "SYN02", "乙"
        ws_s["C8"], ws_s["H8"] = 1.0, 1.0
        ws_s["K8"] = "=C8*1000"  # uncached formula
        ws_s["AC8"] = 2000.0

        ws_s["A9"], ws_s["AC9"] = "合计", 9999.0  # total mismatch
        wb_sum.save(src / "土地补偿汇总表.xlsx")
        wb_sum.close()

        # 2) 土地明细表.xlsx (area diff on SYN01, ID/Phone/Bank checks including USCC pass vs 20-digit fail)
        valid_id = _make_valid_id("440924" + "19850101" + "123")
        bad_id_20 = "4409" + "8223" + "1977" + "1001" + "0337"
        uscc_code = "N1" + "440982" + "MF2483397G"
        valid_phone = "1" + "38" + "1234" + "5678"
        other_phone = "1" + "39" + "1234" + "5678"

        wb_det = Workbook()
        ws_d = wb_det.active
        ws_d["A3"], ws_d["B3"], ws_d["C3"] = "测量地号", "姓名", "征地面积（亩）"
        ws_d["D5"], ws_d["E5"], ws_d["H5"], ws_d["J5"] = "农用地", "建设用地", "林地", "补偿标准"
        ws_d["K5"], ws_d["P5"], ws_d["Q5"], ws_d["R5"] = "补偿金额", "青苗面积", "标准", "金额"
        ws_d["S5"], ws_d["T5"], ws_d["U5"] = "身份证号", "联系电话", "银行账号"
        ws_d.merge_cells("A3:A5")
        ws_d.merge_cells("B3:B5")
        ws_d.merge_cells("C3:I4")
        ws_d["A6"], ws_d["B6"], ws_d["C6"], ws_d["E6"] = "SYN01", "甲改名", 1.5, 1.5
        ws_d["J6"], ws_d["K6"] = 1000.0, 1500.0
        ws_d["S6"] = f"{uscc_code}/{bad_id_20}"
        ws_d["T6"] = valid_phone
        ws_d["U6"] = float("6" + "228" + "4800" + "1234" + "5678" + "90")
        ws_d["A7"], ws_d["B7"], ws_d["C7"], ws_d["D7"] = "SYN01_B", "甲改名", 0.5, 0.5
        ws_d["S7"] = valid_id
        ws_d["T7"] = other_phone  # conflict for same owner 甲改名
        wb_det.save(src / "土地登记明细表.xlsx")
        wb_det.close()

        # 3) 果树林木竹明细表.xlsx (SYN02 exceeds 200 cap & out-of-tier price; SYN01 mu-mode passes cleanly)
        wb_tr = Workbook()
        ws_t = wb_tr.active
        ws_t["A4"], ws_t["B4"], ws_t["C4"], ws_t["D4"], ws_t["E4"], ws_t["F4"], ws_t["G4"], ws_t["H4"], ws_t["I4"] = (
            "土地测量地号", "土地面积（亩）", "姓名", "品名", "规格", "单价（元）", "数量", "单位", "补偿金额（元）"
        )
        ws_t["A5"], ws_t["B5"], ws_t["C5"], ws_t["D5"], ws_t["E5"], ws_t["F5"], ws_t["G5"], ws_t["H5"], ws_t["I5"] = (
            "SYN01", 1.0, "甲", "杂木", "成片栽种", 2000.0, 1.0, "亩", 2000.0
        )
        ws_t["A6"], ws_t["B6"], ws_t["C6"], ws_t["D6"], ws_t["E6"], ws_t["F6"], ws_t["G6"], ws_t["H6"], ws_t["I6"] = (
            "SYN02", 1.0, "乙", "杂木", "胸径3cm", 19.0, 250, "棵", 4750.0
        )
        ws_t["A7"], ws_t["I7"] = "合计", 6750.0
        wb_tr.save(src / "果树林木竹登记明细表.xlsx")
        wb_tr.close()

        rep = fact_audit.audit_batch(src, standards_path=stds_p)
        codes = {f["code"] for f in rep["findings"]}
        self.assertTrue(
            {
                "LAND_AMT_MISMATCH",
                "GRAND_TOTAL_MISMATCH",
                "UNCACHED_FORMULA",
                "TOTAL_ROW_MISMATCH",
                "CROP_ON_NON_FARM",
                "PARCEL_ONLY_IN_SUMMARY",
                "CROSS_AREA_MISMATCH",
                "CROSS_OWNER_MISMATCH",
                "INVALID_ID_NUMBER",
                "BANK_ACCOUNT_PRECISION_RISK",
                "CROSS_CONFLICT_PHONE",
                "TREE_DENSITY_OVER_CAP",
                "TREE_PRICE_OUT_OF_TIER",
            } <= codes,
            msg=json.dumps(sorted(codes), ensure_ascii=False),
        )
        # Ensure USCC N1... did NOT falsely fail INVALID_ID_NUMBER
        id_msgs = [f["message"] for f in rep["findings"] if f["code"] == "INVALID_ID_NUMBER"]
        self.assertTrue(all(uscc_code not in m for m in id_msgs))
        self.assertTrue(any(bad_id_20 in m for m in id_msgs))
        # Ensure valid mu-mode SYN01 did NOT trigger TREE_DENSITY_OVER_CAP or TREE_PRICE_OUT_OF_TIER
        self.assertFalse(any("SYN01 " in f["message"] and f["code"] in {"TREE_DENSITY_OVER_CAP", "TREE_PRICE_OUT_OF_TIER"} for f in rep["findings"]))

    def test_fact_audit_merged_parent_header_and_duplicate_tree_attachment(self) -> None:
        src = self.root / "batch_dup_tree"
        src.mkdir()

        stds_p = self.root / "stds.json"
        stds_p.write_text(
            json.dumps(
                {
                    "density_caps": {"fruit": 100, "misc": 200},
                    "fruit_keywords": ["荔枝"],
                    "misc_keywords": ["杂木"],
                    "bamboo_keywords": ["竹"],
                    "price_tiers": [
                        {
                            "name": "杂木按株",
                            "item_keywords": ["杂木"],
                            "spec_exclude_keywords": ["成片"],
                            "unit_keywords": ["棵"],
                            "allowed_prices": [13.0, 20.0, 50.0],
                        }
                    ],
                },
                ensure_ascii=False,
            ),
            encoding="utf-8",
        )

        # Summary with real merged header: C4:O4="征地及留用地补偿", J5:K5="土地补偿", L5:N5="留用地补偿", O5:O6="补偿金额\n合计（元）"
        wb_sum = Workbook()
        ws_s = wb_sum.active
        ws_s["A4"], ws_s["B4"] = "测量地号", "户主"
        ws_s["C4"] = "征地及留用地补偿"
        ws_s["C5"] = "征地面积（亩）"
        ws_s["C6"], ws_s["D6"], ws_s["H6"] = "合计面积", "农用地", "林地"
        ws_s["J5"] = "土地补偿"
        ws_s["J6"], ws_s["K6"] = "补偿标准（元/亩）", "补偿金额（元）"
        ws_s["L5"] = "留用地补偿"
        ws_s["L6"], ws_s["M6"], ws_s["N6"] = "面积（亩）", "补偿标准（元/亩）", "补偿金额（元）"
        ws_s["O5"] = "补偿金额\n合计（元）"
        ws_s["W4"] = "竹果木"
        ws_s["AB6"], ws_s["AC4"] = "金额（元）", "合计金额（元）"
        ws_s.merge_cells("A4:A6")
        ws_s.merge_cells("B4:B6")
        ws_s.merge_cells("C5:I5")
        ws_s.merge_cells("J5:K5")
        ws_s.merge_cells("L5:N5")
        ws_s.merge_cells("P5:R5")
        ws_s.merge_cells("W5:AB5")
        ws_s.merge_cells("C4:O4")
        ws_s.merge_cells("J5:K5")
        ws_s.merge_cells("L5:N5")
        ws_s.merge_cells("O5:O6")
        ws_s.merge_cells("W4:AB5")
        ws_s.merge_cells("AC4:AC6")

        ws_s["A7"], ws_s["B7"], ws_s["C7"], ws_s["D7"] = "SYN101", "丙", 1.0, 1.0
        ws_s["J7"], ws_s["K7"] = 10000.0, 10000.0
        ws_s["L7"], ws_s["M7"], ws_s["N7"] = 0.15, 20000.0, 3000.0
        ws_s["O7"] = 13000.0
        ws_s["AB7"], ws_s["AC7"] = 3000.0, 16000.0
        ws_s["A8"], ws_s["C8"], ws_s["K8"], ws_s["N8"], ws_s["O8"], ws_s["AB8"], ws_s["AC8"] = (
            "合计", 1.0, 10000.0, 3000.0, 13000.0, 3000.0, 16000.0
        )
        wb_sum.save(src / "土地、青苗、果树林木竹补偿汇总表.xlsx")
        wb_sum.close()

        def write_tree(path: Path, qty: int, amt: float) -> None:
            wb_t = Workbook()
            ws_t = wb_t.active
            ws_t["A4"], ws_t["B4"], ws_t["C4"], ws_t["D4"], ws_t["E4"], ws_t["F4"], ws_t["G4"], ws_t["H4"], ws_t["I4"] = (
                "土地测量地号", "土地面积（亩）", "姓名", "品名", "规格", "单价（元）", "数量", "单位", "补偿金额（元）"
            )
            ws_t["A5"], ws_t["B5"], ws_t["C5"], ws_t["D5"], ws_t["E5"], ws_t["F5"], ws_t["G5"], ws_t["H5"], ws_t["I5"] = (
                "SYN101", 1.0, "丙", "杂木", "胸径3cm", 20.0, qty, "棵", amt
            )
            ws_t["A6"], ws_t["I6"] = "合计", amt
            wb_t.save(path)
            wb_t.close()

        write_tree(src / "果树林木竹登记明细表.xlsx", 150, 3000.0)
        attach_p = src / "基础青苗、竹果木征收补偿协议附表(1).xlsx"
        write_tree(attach_p, 150, 3000.0)

        rep_clean = fact_audit.audit_batch(src, standards_path=stds_p)
        self.assertEqual(rep_clean["errors"], 0, msg=json.dumps(rep_clean["findings"], ensure_ascii=False))
        self.assertEqual(rep_clean["warnings"], 0, msg=json.dumps(rep_clean["findings"], ensure_ascii=False))

        # Now alter ONLY the attachment copy so it differs from summary and primary register
        write_tree(attach_p, 155, 3100.0)
        rep_mismatch = fact_audit.audit_batch(src, standards_path=stds_p)
        cross_errs = [f for f in rep_mismatch["findings"] if f["code"] == "CROSS_TREE_AMT_MISMATCH"]
        self.assertEqual(len(cross_errs), 1, msg=json.dumps(rep_mismatch["findings"], ensure_ascii=False))
        self.assertIn(attach_p.name, cross_errs[0]["location"])
        self.assertNotIn("果树林木竹登记明细表.xlsx", cross_errs[0]["location"])

    def test_checklist_named_carrier_does_not_prove_embedded_attachments(self) -> None:
        paths = [self.root / n for n in ("土地补偿协议书.pdf", "混合卷.pdf", "地块甲.jpg",
                                         "竹果木八方扫描件.pdf", "土地登记明细表.xlsx")]
        rows, review = run_batch._auto_checklist_rows(
            "PAYMENT", {"land", "crop", "tree"}, True, True, paths, self.root)
        self.assertEqual(rows["38"]["scan"], "√")
        self.assertEqual(review["38"]["scan"]["sources"], ["土地补偿协议书.pdf"])
        for row in ("39", "41", "43", "45", "48", "49", "50"):
            self.assertEqual(rows[row]["scan"], "/")
            self.assertEqual(review[row]["scan"]["status"], "pending")
        self.assertIn("地块甲.jpg", review["48"]["scan"]["sources"])
        # 请款阶段：登记明细表行是签字扫描件，电子版列不参与判断（不写 “/”，直接留空）。
        self.assertEqual(rows["40"], {"scan": "/"})
        self.assertEqual(rows["46"], {"scan": "√"})
        for row, entry in rows.items():
            if int(row) in run_batch.fill_checklist.SUMMARY_ROWS:
                continue
            self.assertNotEqual(entry.get("electronic"), "/", msg=f"row {row}")

    def test_template_row_requires_cached_zero_and_no_independent_input(self) -> None:
        wf, wv = Workbook(), Workbook()
        f, v = wf.active, wv.active
        f["C9"], v["C9"], f["M9"] = "=SUM(D9:I9)", 0, 123
        self.assertTrue(build_audit_table._only_template_formulas(f, v, 9))
        for col, val in [("H", 0.1), ("AD", "争议待核"), ("AA", 1), ("K", 0)]:
            f[f"{col}9"] = val
            self.assertFalse(build_audit_table._only_template_formulas(f, v, 9))
            f[f"{col}9"] = None
        v["C9"] = None
        self.assertFalse(build_audit_table._only_template_formulas(f, v, 9))
        v["C9"], f["C9"] = 0, "=SUM(D8:I8)"
        self.assertFalse(build_audit_table._only_template_formulas(f, v, 9))
        wf.close()
        wv.close()

    def test_reviewed_receipt_checks_pdf_page_and_source_boundary(self) -> None:
        import pymupdf
        with pymupdf.open() as doc:
            doc.new_page()
            doc.save(self.root / "材料.pdf")
        run_batch._validate_reviewed_sources([{"file": "材料.pdf", "page": 1}], self.root, "√")
        for loc in ({"file": "材料.pdf", "page": 2}, {"file": "材料.pdf"},
                    {"scope": "batch"}, {"file": "../其他.png"}):
            with self.assertRaises(ValueError):
                run_batch._validate_reviewed_sources([loc], self.root, "√")

    def test_run_batch_stage1_and_stage2_end_to_end(self) -> None:
        src = self.root / "东段第一批请款资料"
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
        ws["A7"], ws["B7"], ws["C7"], ws["D7"] = "SYN501", "示例户", 1.0, 1.0
        ws["J7"], ws["K7"] = 10000.0, 10000.0
        ws["L7"], ws["M7"], ws["N7"], ws["O7"] = 0.15, 20000.0, 3000.0, 13000.0
        ws["P7"], ws["Q7"], ws["R7"] = 1.0, 2000.0, 2000.0
        ws["AC7"] = 15000.0
        ws["A8"], ws["AC8"] = "合计", 15000.0
        wb.save(src / "示例高速东段第一批土地、青苗补偿汇总表.xlsx")
        wb.close()

        (src / "1.土地补偿协议书.pdf").write_bytes(b"%PDF-1.4")
        (src / "2.八方签字明细表.pdf").write_bytes(b"%PDF-1.4")

        work = self.root / "work"
        out = self.root / "out"
        rc1 = run_batch.main([
            "stage1",
            "--source", str(src),
            "--out", str(out),
            "--work", str(work),
            "--profile", str(EXAMPLE_PROFILE),
            "--recalc", "none",
        ])
        self.assertEqual(rc1, 0)
        self.assertTrue((work / "fact_audit_report.md").is_file())
        self.assertTrue((work / "opinion_spec.json").is_file())
        self.assertTrue((out / "征地拆迁资料符合性核查表（改）.xlsx").is_file())

        op_docx = next(out.glob("*的审核意见.docx"))
        self.assertIn("（合规性审查意见待补充）", "\n".join(p.text for p in Document(str(op_docx)).paragraphs))

        # Stage 2 with Markdown findings + cross mark
        findings_md = self.root / "stage2.md"
        findings_md.write_text(
            "## 合规性审查\n"
            "1.征地补偿安置协议书（扫描件P2）缺少权利人签名，请补充完善。\n"
            "## 核查表标叉\n"
            "38: SYN501 见意见第1条\n",
            encoding="utf-8",
        )
        rc2 = run_batch.main([
            "stage2",
            "--work", str(work),
            "--out", str(out),
            "--findings", str(findings_md),
            "--profile", str(EXAMPLE_PROFILE),
            "--recalc", "none",
            "--force",
        ])
        self.assertEqual(rc2, 0)
        wb_chk = load_workbook(out / "征地拆迁资料符合性核查表（改）.xlsx")
        self.assertEqual(wb_chk["资料符合性核查表"]["E38"].value, "×")
        self.assertIn("见意见第1条", str(wb_chk["资料符合性核查表"]["F38"].value))
        wb_chk.close()
        lint_res = batch_lint.lint_target(out, EXAMPLE_PROFILE)
        self.assertEqual(lint_res["errors"], 0, msg=json.dumps(lint_res["findings"], ensure_ascii=False))

        import pymupdf
        with pymupdf.open() as doc:
            doc.new_page()
            doc.save(src / "附件合卷.pdf")
        receipt_json = self.root / "receipts.json"
        receipt_input = {"findings": [], "checklist_updates": {"39": {"scan": "√"}}}
        receipt_argv = [
            "stage2", "--work", str(work), "--out", str(out), "--findings", str(receipt_json),
            "--profile", str(EXAMPLE_PROFILE), "--recalc", "none", "--force",
        ]
        receipt_json.write_text(json.dumps(receipt_input), encoding="utf-8")
        checklist_path = out / "征地拆迁资料符合性核查表（改）.xlsx"
        before = checklist_path.read_bytes()
        with self.assertRaisesRegex(ValueError, "reviewed_sources"):
            run_batch.main(receipt_argv)
        self.assertEqual(checklist_path.read_bytes(), before)

        receipt_input["checklist_updates"]["39"]["reviewed_sources"] = {
            "scan": [{"file": "附件合卷.pdf", "page": 1}],
        }
        # Keep the already-linked row 38 opinion while confirming the crop attachment.
        receipt_input["findings"] = ["征地补偿安置协议书（扫描件P2）缺少权利人签名，请补充完善。"]
        receipt_json.write_text(json.dumps(receipt_input), encoding="utf-8")
        self.assertEqual(run_batch.main(receipt_argv), 0)
        with checklist_path.open("rb") as stream:
            wb_chk = load_workbook(stream, read_only=True)
            self.assertEqual(wb_chk["资料符合性核查表"]["E39"].value, "√")
            wb_chk.close()
        receipts = json.loads((work / "run_meta.json").read_text(encoding="utf-8"))["stage2"]["checklist_receipts"]
        self.assertNotIn("39/scan", receipts["items"])


    def test_run_batch_switches_grave_basis_and_page_setup(self) -> None:
        """纯坟墓批次：第 10 条换成坟墓协议，工作簿走 fitToPage 单页宽。"""
        src = self.root / "东段第九批坟墓请款资料"
        src.mkdir()
        wb = Workbook()
        ws = wb.active
        ws["A1"] = "示例高速东段第九批坟墓迁移补偿汇总表"
        ws["A3"] = "村（居）委会：示例村委会"
        ws["A4"], ws["B4"], ws["C4"] = "墓号", "户主", "墓穴规格"
        ws["D4"], ws["E4"], ws["F4"] = "穴数", "标准（元/穴）", "金额（元）"
        ws["A5"], ws["B5"], ws["C5"] = "M01", "示例户", "单穴"
        ws["D5"], ws["E5"], ws["F5"] = 1, 2000.0, 2000.0
        wb.save(src / "示例高速东段第九批坟墓迁移补偿汇总表.xlsx")
        wb.close()

        # 显式 table_spec 只写 rows（不含 kind）：本批类别必须从载体/命令行补齐，
        # 否则纯坟墓批次会被当成土地批次，第 10 条继续引用土地、青苗主协议。
        spec_p = self.root / "table_spec.json"
        spec_p.write_text(
            json.dumps(
                {
                    "batch": "东段第九批",
                    "village": "",
                    "rows": [
                        {
                            "grave_id": "M01",
                            "land_id": "SYN901",
                            "name": "示例户",
                            "village": "示例村",
                            "place": "山坡",
                            "grave_type": "单穴",
                            "qty": 1,
                            "std": 2000.0,
                            "amt": 2000.0,
                        }
                    ],
                },
                ensure_ascii=False,
                indent=2,
            )
            + "\n",
            encoding="utf-8",
        )

        work = self.root / "work"
        out = self.root / "out"
        rc = run_batch.main([
            "stage1",
            "--source", str(src),
            "--out", str(out),
            "--work", str(work),
            "--profile", str(EXAMPLE_PROFILE),
            "--recalc", "none",
            "--table-spec", str(spec_p),
        ])
        self.assertEqual(rc, 0)
        meta = json.loads((work / "run_meta.json").read_text(encoding="utf-8"))
        self.assertEqual(meta.get("kind"), "grave")

        op_docx = next(out.glob("*的审核意见.docx"))
        paras = [p.text for p in Document(str(op_docx)).paragraphs]
        i1 = next(i for i, t in enumerate(paras) if t.strip().startswith("二、审核依据"))
        i2 = next(i for i, t in enumerate(paras) if i > i1 and t.strip().startswith("三、审核意见"))
        bases = [t for t in paras[i1 + 1: i2] if t.strip()]
        self.assertTrue(any("《坟墓迁移补偿协议书》等。" in t for t in bases), msg=bases)
        self.assertFalse(
            any("征地补偿安置协议书" in t or "青苗征收补偿协议" in t for t in bases), msg=bases
        )

        aud = next(out.glob("*审核表.xlsx"))
        wb_a = load_workbook(aud)
        for name in wb_a.sheetnames:
            ws_a = wb_a[name]
            if ws_a.sheet_state != "visible" or name.startswith("打印_"):
                continue
            self.assertTrue(ws_a.sheet_properties.pageSetUpPr.fitToPage, msg=f"{name} 应 fitToPage=True")
            self.assertIsNone(ws_a.page_setup.scale, msg=f"{name} 不应残留百分比 scale")
            self.assertEqual(ws_a.page_setup.fitToWidth, 1, msg=f"{name} 应单页宽")
            self.assertEqual(list(ws_a.col_breaks.brk), [], msg=f"{name} 不应残留手动分列符")
        wb_a.close()


if __name__ == "__main__":
    unittest.main()
