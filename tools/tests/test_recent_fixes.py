"""2026-12 近期审核痛点修复的回归用例（收件识别、抽表、事实核查、版式、封面、预检、COM）。"""
from __future__ import annotations

import json
import os
from pathlib import Path
import sys
import tempfile
import unittest
from unittest import mock

from docx import Document
from openpyxl import Workbook, load_workbook
import pymupdf

TOOLS = Path(__file__).resolve().parents[1]
ROOT = TOOLS.parent
sys.path.insert(0, str(TOOLS))

import batch_lint  # noqa: E402
import build_audit_table  # noqa: E402
import fact_audit  # noqa: E402
import intake_preflight  # noqa: E402
import office_export  # noqa: E402
import render_opinion  # noqa: E402
import run_batch  # noqa: E402

EXAMPLE_PROFILE = ROOT / "examples" / "project_profile.example.json"


def _touch(folder: Path, *names: str) -> list[Path]:
    paths = []
    for name in names:
        p = folder / name
        p.write_bytes(b"")
        paths.append(p)
    return paths


def _make_valid_id(prefix17: str) -> str:
    total = sum(int(prefix17[i]) * fact_audit.RESIDENT_ID_WEIGHTS[i] for i in range(17))
    return prefix17 + fact_audit.RESIDENT_ID_CHECK[total % 11]


class ReceiptMatchTests(unittest.TestCase):
    """项1：核查表收件识别（第39行合卷、独立图片载体、稳健关键词）。"""

    def setUp(self) -> None:
        parent = os.environ.get("LAND_AUDIT_TEST_DIR")
        if not parent:
            raise RuntimeError("Set LAND_AUDIT_TEST_DIR to session scratch dir")
        self.tmp = tempfile.TemporaryDirectory(dir=parent)
        self.root = Path(self.tmp.name)

    def tearDown(self) -> None:
        self.tmp.cleanup()

    def _rows(self, files: list[Path], cats=("land", "crop", "tree")):
        return run_batch._auto_checklist_rows(
            "PAYMENT", set(cats), True, True, files, self.root
        )

    def test_combined_crop_and_bamboo_scan_ticks_row39(self) -> None:
        files = _touch(
            self.root,
            "3.基础青苗及竹果木补偿协议书扫描件.pdf",
            "2.竹果木补偿协议书.pdf",
            "关于某地块土地及地上竹果木补偿协议书.pdf",
        )
        rows, _ = self._rows(files)
        self.assertEqual(rows["39"]["scan"], "√")
        # 第50行权属协议与纯竹果木协议都不能顶第39行。
        self.assertEqual(rows["50"]["scan"], "/")
        self.assertEqual(rows["45"]["scan"], "√")

    def test_crop_only_and_wording_variants(self) -> None:
        variants = (
            "3.基础青苗补偿协议书.pdf",
            "5.（示例人）青苗、竹、果、木征收补偿协议.pdf",
            "基础青苗 补偿协议.pdf",
        )
        for name in variants:
            rows, _ = self._rows(_touch(self.root, name))
            self.assertEqual(rows["39"]["scan"], "√", msg=name)

    def test_independent_image_carriers_are_matched(self) -> None:
        files = _touch(
            self.root,
            "1.现场测量数据原始登记表.jpg",
            "4.农村集体经济组织登记证.png",
            "5.领取人身份证.jpg",
            "6.不动产权证权属证明.jpeg",
            "7.地块示意.png",
        )
        rows, _ = self._rows(files, cats=("land", "crop", "tree", "building"))
        self.assertEqual(rows["42"]["scan"], "√")  # 原始登记表
        self.assertEqual(rows["43"]["scan"], "√")  # 集体经济组织登记证
        self.assertEqual(rows["49"]["scan"], "√")  # 领取人身份证
        self.assertEqual(rows["64"]["scan"], "√")  # 权属证明
        # 普通示意图不能顶原始登记表，也不越过类别隔离。
        self.assertEqual(rows["40"]["scan"], "/")
        self.assertEqual(rows["48"]["scan"], "/")

    def test_electronic_column_still_refuses_scanned_images(self) -> None:
        files = _touch(self.root, "1.征收土地及基础青苗补偿登记明细表.jpg")
        rows, _ = run_batch._auto_checklist_rows(
            "INITIAL", {"land", "crop"}, True, True, files, self.root
        )
        # 明细行电子版列只认电子表格，图片只能算扫描件载体。
        self.assertEqual(rows["9"]["electronic"], "/")


class ExtractSummaryTests(unittest.TestCase):
    """项2：汇总表抽取（隐藏页、无字面合计、合并地号、行政村清洗）。"""

    HEADERS = (
        "测量地号", "户主", "合计面积", "农用地", "建设用地", "未利用地",
        "园地", "林地", "其他农用地", "土地补偿标准", "土地补偿金额",
        "留用地面积", "留用地标准", "留用地金额", "小计",
    )

    def setUp(self) -> None:
        parent = os.environ.get("LAND_AUDIT_TEST_DIR")
        if not parent:
            raise RuntimeError("Set LAND_AUDIT_TEST_DIR to session scratch dir")
        self.tmp = tempfile.TemporaryDirectory(dir=parent)
        self.root = Path(self.tmp.name)

    def _fill_headers(self, ws, row: int = 3) -> None:
        for idx, title in enumerate(self.HEADERS, 1):
            ws.cell(row, idx, title)

    def _data_row(self, ws, row: int, pid, name, area: float, amt: float) -> None:
        ws.cell(row, 1, pid)
        ws.cell(row, 2, name)
        ws.cell(row, 3, area)
        ws.cell(row, 4, area)
        ws.cell(row, 10, 10000.0)
        ws.cell(row, 11, amt)
        ws.cell(row, 12, 0.0)
        ws.cell(row, 13, 0.0)
        ws.cell(row, 14, 0.0)
        ws.cell(row, 15, amt)

    def test_hidden_first_sheet_falls_back_to_visible_parcel_sheet(self) -> None:
        path = self.root / "hidden_first.xlsx"
        wb = Workbook()
        tpl = wb.active
        tpl.title = "隐藏模板"
        tpl["A1"] = "模板页"
        tpl.sheet_state = "hidden"
        ws = wb.create_sheet("补偿统计表")
        self._fill_headers(ws)
        self._data_row(ws, 4, "SYN-H1", "甲", 1.0, 10000.0)
        ws["A5"] = "合计"
        wb.save(path)
        wb.close()

        spec = build_audit_table.extract_land_summary_spec(path, batch="示例批次")
        self.assertEqual([r["id"] for r in spec["rows"]], ["SYN-H1"])
        self.assertAlmostEqual(spec["rows"][0]["land_amt"], 10000.0)

    def test_total_row_without_literal_label_is_inferred(self) -> None:
        path = self.root / "no_total_label.xlsx"
        wb = Workbook()
        ws = wb.active
        self._fill_headers(ws)
        self._data_row(ws, 4, "SYN-T1", "甲", 1.0, 10000.0)
        self._data_row(ws, 5, "SYN-T2", "乙", 2.0, 20000.0)
        # 合计行 A 列留空、无“合计”二字，只有数值合计
        ws["C6"], ws["D6"], ws["K6"], ws["O6"] = 3.0, 3.0, 30000.0, 30000.0
        ws["A7"] = "制表：测绘公司："
        wb.save(path)
        wb.close()

        spec = build_audit_table.extract_land_summary_spec(path, batch="示例批次")
        self.assertEqual([r["id"] for r in spec["rows"]], ["SYN-T1", "SYN-T2"])
        self.assertTrue(
            any("合计" in w for w in spec.get("extraction_warnings", [])),
            msg=spec.get("extraction_warnings"),
        )
        # 表尾签章行不能被抽成补偿对象
        self.assertFalse(any("测绘" in str(r["id"]) for r in spec["rows"]))

    def test_merged_parcel_column_is_filled_down(self) -> None:
        path = self.root / "merged_parcel.xlsx"
        wb = Workbook()
        ws = wb.active
        self._fill_headers(ws)
        # 一宗两行：A4:A5 纵向合并，第二行 A 为空但 B 有户主、C 有数值
        self._data_row(ws, 4, "SYN-M1", "甲", 0.5, 5000.0)
        self._data_row(ws, 5, None, "甲", 0.5, 5000.0)
        self._data_row(ws, 6, "SYN-M2", "乙", 1.0, 10000.0)
        ws.merge_cells("A4:A5")
        ws["A7"] = "合计"
        wb.save(path)
        wb.close()

        spec = build_audit_table.extract_land_summary_spec(path, batch="示例批次")
        self.assertEqual([r["id"] for r in spec["rows"]], ["SYN-M1", "SYN-M1", "SYN-M2"])
        # 合计行不下沉成数据行
        self.assertFalse(any(r["id"] == "合计" for r in spec["rows"]))

    def test_village_name_ignores_layout_spaces(self) -> None:
        path = self.root / "village.xlsx"
        wb = Workbook()
        ws = wb.active
        ws["A1"] = "示例村土地、青苗补偿统计表"
        ws["A3"] = "被征地集体：    示例 镇 （街）     令村 村（居）委会      某组集体经济组织"
        self._fill_headers(ws, row=5)
        self._data_row(ws, 6, "SYN-V1", "甲", 1.0, 10000.0)
        ws["A7"] = "合计"
        wb.save(path)
        wb.close()

        spec = build_audit_table.extract_land_summary_spec(path, batch="示例批次")
        self.assertEqual(spec["village"], "令村村委会")


class FactAuditFalsePositiveTests(unittest.TestCase):
    """项3：坟墓位置列、表尾行、地号/姓名归一化、鱼塘并入青苗。"""

    SUMMARY_HEADERS = (
        "测量地号", "户主", "合计面积", "农用地", "建设用地", "未利用地",
        "园地", "林地", "其他农用地", "土地补偿标准", "土地补偿金额",
        "留用地面积", "留用地标准", "留用地金额", "小计",
        "土地部分面积", "土地部分标准", "土地部分金额",
        "水面部分面积", "水面部分标准", "水面部分金额",
        "青苗补偿金额", "合计金额",
    )
    DETAIL_HEADERS = (
        "测量地号", "姓名", "征地面积（亩）", "农用地", "建设用地", "未利用地",
        "园地", "林地", "其他农用地", "土地补偿标准", "土地补偿金额",
        "留用地面积", "留用地标准", "留用地金额", "小计",
        "基础青苗面积", "基础青苗标准", "基础青苗金额",
    )

    def setUp(self) -> None:
        parent = os.environ.get("LAND_AUDIT_TEST_DIR")
        if not parent:
            raise RuntimeError("Set LAND_AUDIT_TEST_DIR to session scratch dir")
        self.tmp = tempfile.TemporaryDirectory(dir=parent)
        self.root = Path(self.tmp.name)
        self.src = self.root / "batch"
        self.src.mkdir()

    def tearDown(self) -> None:
        self.tmp.cleanup()

    def _summary(self, rows, *, name="土地补偿汇总表.xlsx", headers=None, footer=()):
        wb = Workbook()
        ws = wb.active
        for idx, title in enumerate(headers or self.SUMMARY_HEADERS, 1):
            ws.cell(3, idx, title)
        row = 4
        for values in rows:
            for col, value in enumerate(values, 1):
                ws.cell(row, col, value)
            row += 1
        for text in footer:
            ws.cell(row, 1, text)
            row += 1
        ws.cell(row, 1, "合计")
        wb.save(self.src / name)
        wb.close()

    def _detail(self, rows, *, name="土地补偿登记明细表.xlsx", footer=()):
        wb = Workbook()
        ws = wb.active
        for idx, title in enumerate(self.DETAIL_HEADERS, 1):
            ws.cell(3, idx, title)
        row = 4
        for values in rows:
            for col, value in enumerate(values, 1):
                ws.cell(row, col, value)
            row += 1
        for text in footer:
            ws.cell(row, 1, text)
            row += 1
        ws.cell(row, 1, "合计")
        wb.save(self.src / name)
        wb.close()

    def _codes(self, rep) -> set[str]:
        return {f["code"] for f in rep["findings"]}

    def test_grave_location_column_is_not_owner(self) -> None:
        # 身份证号与电话在运行时拼接，避免公开测试文件里出现真实号码样式。
        id_a = _make_valid_id("4409" + "2419" + "670" + "9165" + "07")
        id_b = _make_valid_id("4409" + "2419" + "540" + "1024" + "93")
        phone_a = "134" + "2352" + "3568"
        phone_b = "137" + "2784" + "8705"
        path = self.src / "坟墓登记统计表.xlsx"
        wb = Workbook()
        ws = wb.active
        headers = (
            "土地测量地号", "位置", "迁坟编号", "坟墓管理人", "规格", "数量（穴）",
            "补偿标准（元）", "补偿金额（元）", "坟墓管理人身份证号码", "坟墓管理人联系电话",
        )
        for idx, title in enumerate(headers, 1):
            ws.cell(3, idx, title)
        rows = (
            ("SYN-G1", "大岭", "M1", "甲", "单穴", 1, 2000.0, 2000.0, id_a, phone_a),
            ("SYN-G2", "大岭", "M2", "乙", "单穴", 1, 2000.0, 2000.0, id_b, phone_b),
        )
        for r, values in enumerate(rows, 4):
            for c, value in enumerate(values, 1):
                ws.cell(r, c, value)
        ws["A6"] = "合计"
        wb.save(path)
        wb.close()

        rep = fact_audit.audit_batch(self.src)
        codes = self._codes(rep)
        self.assertNotIn("CROSS_CONFLICT_ID", codes)
        self.assertNotIn("CROSS_CONFLICT_PHONE", codes)

    def test_footer_rows_are_not_parcels(self) -> None:
        self._summary(
            [
                ("SYN-F1", "甲", 1.0, 1.0, None, None, None, None, None,
                 10000.0, 10000.0, 0.0, 0.0, 0.0, 10000.0, 1.0, 2000.0, 2000.0,
                 None, None, None, 2000.0, 12000.0),
            ]
        )
        self._detail(
            [
                ("SYN-F1", "甲", 1.0, 1.0, None, None, None, None, None,
                 10000.0, 10000.0, 0.0, 0.0, 0.0, 10000.0, 1.0, 2000.0, 2000.0),
            ],
            footer=("小计", "测绘公司：", "年 月 日"),
        )
        rep = fact_audit.audit_batch(self.src)
        codes = self._codes(rep)
        self.assertNotIn("PARCEL_ONLY_IN_DETAIL", codes)
        self.assertFalse(
            any(
                f["code"] == "PARCEL_ONLY_IN_DETAIL" and any(k in f["message"] for k in ("小计", "测绘", "年"))
                for f in rep["findings"]
            )
        )

    def test_parcel_newline_and_owner_separators_are_normalized(self) -> None:
        self._summary(
            [
                ("SYN\n01-1", "甲、乙", 1.0, 1.0, None, None, None, None, None,
                 10000.0, 10000.0, 0.0, 0.0, 0.0, 10000.0, 1.0, 2000.0, 2000.0,
                 None, None, None, 2000.0, 12000.0),
            ]
        )
        self._detail(
            [
                ("SYN01-1", "甲 乙", 1.0, 1.0, None, None, None, None, None,
                 10000.0, 10000.0, 0.0, 0.0, 0.0, 10000.0, 1.0, 2000.0, 2000.0),
            ]
        )
        rep = fact_audit.audit_batch(self.src)
        codes = self._codes(rep)
        self.assertNotIn("PARCEL_ONLY_IN_SUMMARY", codes)
        self.assertNotIn("PARCEL_ONLY_IN_DETAIL", codes)
        self.assertNotIn("CROSS_OWNER_MISMATCH", codes)

    def test_pond_amount_merged_into_crop_is_info_not_error(self) -> None:
        self._summary(
            [
                ("SYN-P1", "甲", 1.0, 1.0, None, None, None, None, None,
                 10000.0, 10000.0, 0.0, 0.0, 0.0, 10000.0, 0.0, 0.0, 100.0,
                 0.8, 62.5, 50.0, 150.0, 10150.0),
            ]
        )
        self._detail(
            [
                ("SYN-P1", "甲", 1.0, 1.0, None, None, None, None, None,
                 10000.0, 10000.0, 0.0, 0.0, 0.0, 10000.0, 0.0, 0.0, 100.0),
            ]
        )
        rep = fact_audit.audit_batch(self.src)
        codes = self._codes(rep)
        self.assertNotIn("CROSS_CROP_AMT_MISMATCH", codes)
        self.assertIn("CROSS_CROP_AMT_POND_MERGED", codes)
        pond = next(f for f in rep["findings"] if f["code"] == "CROSS_CROP_AMT_POND_MERGED")
        self.assertEqual(pond["severity"], "INFO")

    def test_encrypted_xls_gives_structured_warning(self) -> None:
        import xlrd

        path = self.src / "旧版明细表.xls"
        path.write_bytes(b"\xd0\xcf\x11\xe0" + b"\x00" * 64)
        with mock.patch.object(
            xlrd, "open_workbook", side_effect=xlrd.biffh.XLRDError("Workbook is encrypted")
        ):
            sheets, err = fact_audit._load_xls(path)
            self.assertEqual(sheets, [])
            self.assertIn("已加密", err)
            self.assertIn("另存", err)
            rep = fact_audit.audit_batch(self.src)
        warn = [f for f in rep["findings"] if f["code"] == "UNREADABLE_XLS"]
        self.assertTrue(warn)
        self.assertIn("已加密", warn[0]["message"])


class LayoutAndPageSetupTests(unittest.TestCase):
    """项4：明细行高自适应、坟墓/构建物分页规范化、空尾列保护、核查表标题补检。"""

    def setUp(self) -> None:
        parent = os.environ.get("LAND_AUDIT_TEST_DIR")
        if not parent:
            raise RuntimeError("Set LAND_AUDIT_TEST_DIR to session scratch dir")
        self.tmp = tempfile.TemporaryDirectory(dir=parent)
        self.root = Path(self.tmp.name)

    def tearDown(self) -> None:
        self.tmp.cleanup()

    def test_land_row_height_grows_for_long_text(self) -> None:
        out = self.root / "land_height.xlsx"
        spec = {
            "kind": "land",
            "categories": ["land", "crop"],
            "batch": "示例批次",
            "village": "示例村",
            "reserve_ratio": 0.15,
            "rows": [
                {
                    "id": "SYN-H1",
                    "name": "示例户主姓名较长需要折行显示",
                    "category": "农用地",
                    "areas": {"农用地": 1.0},
                    "land_std": 10000.0,
                    "land_amt": 10000.0,
                    "res_area": 0.15,
                    "res_std": 20000.0,
                    "res_amt": 3000.0,
                    "crop_area": 1.0,
                    "crop_type": "一般青苗",
                    "crop_std": 2000.0,
                    "crop_amt": 2000.0,
                    "note": "本行备注用于验证行高自适应：多行说明不会被打印裁剪，长度需要超过备注列宽度。",
                }
            ],
        }
        build_audit_table.build_audit_table(spec, out, EXAMPLE_PROFILE)
        wb = load_workbook(out)
        det = wb["补偿审核明细表"]
        self.assertGreater(float(det.row_dimensions[6].height or 0), 29.5)
        # 短行仍保持母版行高，不无故压低或撑高
        self.assertGreaterEqual(float(det.row_dimensions[6].height or 0), 29.25)
        wb.close()

    def test_building_and_grave_page_setup_is_normalized_in_package(self) -> None:
        import re
        import zipfile

        cases = (
            (
                "building",
                {
                    "kind": "building",
                    "categories": ["building"],
                    "batch": "示例批次",
                    "village": "示例村",
                    "rows": [
                        {
                            "id": "SYN_B1",
                            "name": "示例户",
                            "item": "砖墙",
                            "unit": "㎡",
                            "qty": 10.0,
                            "std": 100.0,
                            "amt": 1000.0,
                        }
                    ],
                },
            ),
            (
                "grave",
                {
                    "kind": "grave",
                    "categories": ["grave"],
                    "batch": "示例批次",
                    "rows": [
                        {
                            "grave_id": "M1",
                            "land_id": "SYN1",
                            "name": "示例户甲",
                            "village": "示例村",
                            "place": "山坡",
                            "grave_type": "单穴",
                            "qty": 1,
                            "std": 2000.0,
                            "amt": 2000.0,
                        }
                    ],
                },
            ),
        )
        for kind, spec in cases:
            out = self.root / f"{kind}_ps.xlsx"
            build_audit_table.build_audit_table(spec, out, EXAMPLE_PROFILE)
            with zipfile.ZipFile(out) as z:
                texts = [
                    z.read(name).decode("utf-8")
                    for name in z.namelist()
                    if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", name)
                ]
            setups = [
                m.group(0)
                for text in texts
                for m in re.finditer(r"<pageSetup\b[^>]*/>", text)
            ]
            self.assertTrue(setups, msg=kind)
            fit_setups = [s for s in setups if 'fitToWidth="1"' in s]
            self.assertTrue(fit_setups, msg=f"{kind}: {setups}")
            for tag in fit_setups:
                self.assertNotIn('scale="', tag, msg=f"{kind} 仍有冲突 scale")

    def test_empty_note_column_stays_out_of_print_area(self) -> None:
        out = self.root / "land_no_note.xlsx"
        spec = {
            "kind": "land",
            "categories": ["land"],
            "batch": "示例批次",
            "village": "示例村",
            "reserve_ratio": 0.0,
            "rows": [
                {
                    "id": "SYN-N1",
                    "name": "示例户",
                    "category": "农用地",
                    "areas": {"农用地": 1.0},
                    "land_std": 10000.0,
                    "land_amt": 10000.0,
                    "res_area": 0.0,
                    "res_amt": 0.0,
                }
            ],
        }
        build_audit_table.build_audit_table(spec, out, EXAMPLE_PROFILE)
        wb = load_workbook(out)
        det = wb["补偿审核明细表"]
        self.assertTrue(det.column_dimensions["BK"].hidden)
        self.assertNotIn("$BK$", str(det.print_area))
        wb.close()

    def test_checklist_title_missing_warns_without_error(self) -> None:
        import fill_checklist

        chk = self.root / "checklist.xlsx"
        fill_checklist.fill_checklist(
            {
                "stage": "PAYMENT",
                "categories": ["land"],
                "has_land_crop": True,
                "batch": "示例批次",
                "summary_table_name": "示例高速示例批次土地、青苗、竹果木补偿统计表",
                "rows": {},
            },
            chk,
            profile_path=EXAMPLE_PROFILE,
        )
        profile = render_opinion.load_profile(EXAMPLE_PROFILE)
        audit_info = {
            "kind": "land",
            "categories_known": True,
            "has_tree": False,
            "has_land_crop": True,
        }
        # 母版默认页眉含“资料符合性核查表”，不应误报 CHECKLIST_TITLE_MISSING。
        collector_ok = batch_lint.LintCollector("示例批次")
        batch_lint._inspect_checklist(collector_ok, chk, "PAYMENT", audit_info, profile)
        self.assertNotIn("CHECKLIST_TITLE_MISSING", {x["code"] for x in collector_ok.items})

        # 清空页眉标题后应报 WARN CHECKLIST_TITLE_MISSING（非 ERROR）。
        wb = load_workbook(chk)
        wb["资料符合性核查表"].oddHeader.center.text = ""
        wb.save(chk)
        wb.close()
        collector = batch_lint.LintCollector("示例批次")
        batch_lint._inspect_checklist(collector, chk, "PAYMENT", audit_info, profile)
        codes = {x["code"] for x in collector.items}
        self.assertIn("CHECKLIST_TITLE_MISSING", codes)
        self.assertFalse(any(x["severity"] == "ERROR" and x["code"] == "CHECKLIST_TITLE_MISSING" for x in collector.items))

        # 若在首行补回标题亦可通过。
        wb = load_workbook(chk)
        wb["资料符合性核查表"]["A1"] = "征地拆迁资料符合性核查表"
        wb.save(chk)
        wb.close()
        collector2 = batch_lint.LintCollector("示例批次")
        batch_lint._inspect_checklist(collector2, chk, "PAYMENT", audit_info, profile)
        self.assertNotIn("CHECKLIST_TITLE_MISSING", {x["code"] for x in collector2.items})


class CoverLineTests(unittest.TestCase):
    """项5：封面折行配置同步（含 cover_line3 为空段落）。"""

    def setUp(self) -> None:
        parent = os.environ.get("LAND_AUDIT_TEST_DIR")
        if not parent:
            raise RuntimeError("Set LAND_AUDIT_TEST_DIR to session scratch dir")
        self.tmp = tempfile.TemporaryDirectory(dir=parent)
        self.root = Path(self.tmp.name)

    def test_default_and_example_profile_cover_lines(self) -> None:
        expected = {
            "land+crop": ("征收土地", "及基础青苗补偿"),
            "land+pond": ("征收土地", "及基础青苗补偿"),
            "land+crop+pond": ("征收土地", "及基础青苗补偿"),
            "land+tree": ("征收土地", "及地上竹果木补偿"),
            "building": ("地上构建物补偿", ""),
            "grave": ("坟墓迁移补偿", ""),
            "land": ("", "征收土地补偿"),
            "land+crop+tree": ("征收土地、基础青苗", "及地上竹果木补偿"),
        }
        for profile in (render_opinion.DEFAULT_PROFILE, render_opinion.load_profile(EXAMPLE_PROFILE)):
            for key, (line2, line3) in expected.items():
                rule = profile["naming"]["category_rules"][key]
                self.assertEqual(rule["cover_line2_suffix"], line2, msg=key)
                self.assertEqual(rule["cover_line3"], line3, msg=key)

    def _render(self, categories: list[str], name: str) -> list[str]:
        out = self.root / name
        spec = {
            "stage": "PAYMENT",
            "categories": categories,
            "batch": "示例批次",
            "audit_date": "2026-12-08",
            "amounts": {"submitted": "2000.00", "audited": "2000.00", "delta": "0.00"},
            "overview_summary": "根据本批送审资料，示例批次送审补偿金额为2000.00元，其中：",
            "overview_items": [{"text": "（一）示例补偿2000.00元。", "amount": "2000.00"}],
            "bases": ["《示例补偿标准》（示政〔2024〕1号）"],
            "findings": [],
        }
        render_opinion.build_opinion(spec, out, EXAMPLE_PROFILE)
        return [p.text for p in Document(str(out)).paragraphs]

    def test_empty_cover_line3_renders_fine(self) -> None:
        for categories, suffix in (("building", "地上构建物补偿"), ("grave", "坟墓迁移补偿")):
            paras = self._render([categories], f"cover_{categories}.docx")
            self.assertEqual(paras[2], "示例批次" + suffix)
            self.assertEqual(paras[3], "")

    def test_two_item_cover_splits_batch_and_category(self) -> None:
        paras = self._render(["land", "crop"], "cover_land_crop.docx")
        self.assertEqual(paras[2], "示例批次征收土地")
        self.assertEqual(paras[3], "及基础青苗补偿")


class IntakePreflightTests(unittest.TestCase):
    """项7：大尺寸 PDF 降 DPI 与 ArrayFormula 兼容。"""

    def setUp(self) -> None:
        parent = os.environ.get("LAND_AUDIT_TEST_DIR")
        if not parent:
            raise RuntimeError("Set LAND_AUDIT_TEST_DIR to session scratch dir")
        self.tmp = tempfile.TemporaryDirectory(dir=parent)
        self.root = Path(self.tmp.name)

    def tearDown(self) -> None:
        self.tmp.cleanup()

    def test_large_page_dpi_is_clamped_within_pixel_budget(self) -> None:
        dpi, clamped = intake_preflight.effective_render_dpi(595, 842, 144)
        self.assertEqual((dpi, clamped), (144, False))
        width_pt, height_pt = 3000.0, 3000.0
        dpi, clamped = intake_preflight.effective_render_dpi(width_pt, height_pt, 200)
        self.assertTrue(clamped)
        self.assertLess(dpi, 200)
        pixels = width_pt * height_pt * (dpi / 72) ** 2
        # 向下取整只会有浮点尾数，允许 1px 级误差
        self.assertLessEqual(pixels, intake_preflight.MAX_RENDER_PIXELS + 1)

    def test_large_pdf_page_renders_instead_of_aborting(self) -> None:
        pdf = self.root / "大幅面图件.pdf"
        with pymupdf.open() as doc:
            page = doc.new_page(width=3000, height=3000)
            page.insert_text((100, 100), "large plan")
            doc.save(pdf)
        out = self.root / "out"
        (out / "pages").mkdir(parents=True)
        documents, pages, _ = intake_preflight.inspect_pdfs(
            [pdf], self.root, out, 144, 0.001
        )
        self.assertEqual(len(pages), 1)
        self.assertTrue(pages[0]["dpi_clamped"])
        self.assertLess(pages[0]["effective_dpi"], 144)
        self.assertTrue((out / pages[0]["render"]).is_file())

    def test_array_formula_does_not_break_sheet_reading(self) -> None:
        from openpyxl.worksheet.formula import ArrayFormula

        path = self.root / "array_formula.xlsx"
        wb = Workbook()
        ws = wb.active
        ws["B1"], ws["B2"] = 1.0, 2.0
        ws["A1"] = ArrayFormula("A1:A2", "=SUM(B1:B2)")
        wb.save(path)
        wb.close()

        sheets, decrypted, unread = intake_preflight.load_sheets(path)
        self.assertFalse(decrypted)
        cells = sheets[0]["cells"]
        # 数组公式单元格曾因对象不可序列化中断整本预检；这里只要读得动并保留公式文本。
        self.assertEqual(cells[(1, 1)]["formula"], "=SUM(B1:B2)")
        self.assertIn(cells[(1, 1)]["value"], (None, "=SUM(B1:B2)"))


class ComCacheTests(unittest.TestCase):
    """项8：gen_py 缓存损坏降级（不影响既有 mock 单测）。"""

    def test_error_classification(self) -> None:
        exc = AttributeError("module 'win32com.gen_py.8E1D2' has no attribute 'CLSIDToClassMap'")
        self.assertTrue(office_export.is_gen_py_cache_error(exc))
        self.assertFalse(office_export.is_gen_py_cache_error(ValueError("something else")))
        self.assertFalse(office_export.is_gen_py_cache_error(ImportError("No module named 'win32com'")))

    def test_dispatch_clears_cache_and_retries_once(self) -> None:
        error = AttributeError("module 'win32com.gen_py.ABC' has no attribute 'CLSIDToClassMap'")
        sentinel = object()
        with mock.patch("win32com.client.DispatchEx", side_effect=[error, sentinel]) as dispatch, \
                mock.patch.object(office_export, "clear_gen_py_cache", return_value="<cleared>") as clear:
            obj = office_export._dispatch_ex("Excel.Application")
        self.assertIs(obj, sentinel)
        self.assertEqual(dispatch.call_count, 2)
        clear.assert_called_once()

    def test_dispatch_does_not_swallow_other_errors(self) -> None:
        with mock.patch("win32com.client.DispatchEx", side_effect=ImportError("No module named 'win32com'")):
            with self.assertRaises(ImportError):
                office_export._dispatch_ex("Excel.Application")


class CatalogAndProfileTests(unittest.TestCase):
    """项6：公开句式/示例 Profile 同步（脱敏口径）。"""

    def test_m07_states_conflict_before_initial_review_wording(self) -> None:
        catalog = json.loads((ROOT / "catalog" / "opinions_catalog.json").read_text(encoding="utf-8"))
        row = next(r for r in catalog if r["id"] == "M-07")
        self.assertIn("本次报送", row["template"])
        self.assertIn("本次报送仍未更正", row["template"])
        self.assertNotIn("整改情况说明称已修正", row["template"])
        joined = "；".join(row["avoid"])
        self.assertIn("初审意见提出", joined)

    def test_format_rules_document_new_writing_rules(self) -> None:
        text = (ROOT / "rules" / "format.md").read_text(encoding="utf-8")
        for key in ("初审未改写法", "同表多载体括号合并", "面积表述完整"):
            self.assertIn(key, text)

    def test_audit_rules_document_boundaries(self) -> None:
        text = (ROOT / "rules" / "audit.md").read_text(encoding="utf-8")
        for key in ("核减边界通则", "取位尾差边界", "600dpi"):
            self.assertIn(key, text)

    def test_example_profile_suppression_includes_rectification(self) -> None:
        profile = render_opinion.load_profile(EXAMPLE_PROFILE)
        rules = {item["id"]: item for item in profile["opinion"]["suppressed_findings"]}
        self.assertIn("rectification_no_stamp", rules)
        note = rules["party_b_stamp_with_sig"]["note"]
        self.assertIn("仅缺公章", note)
        self.assertIn("不抑制", note)


if __name__ == "__main__":
    unittest.main()
