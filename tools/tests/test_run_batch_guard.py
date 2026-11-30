"""Synthetic tests for stage-2 target resolution, overwrite protection and publish staging (A1)."""
from __future__ import annotations

import json
import os
from pathlib import Path
import sys
import tempfile
import unittest

from docx import Document
from openpyxl import Workbook

TOOLS = Path(__file__).resolve().parents[1]
ROOT = TOOLS.parent
sys.path.insert(0, str(TOOLS))

import batch_lint  # noqa: E402
import run_batch  # noqa: E402

EXAMPLE_PROFILE = ROOT / "examples" / "project_profile.example.json"
PROFILE = ROOT / ".local" / "project_profile.json"


def _sha(path: Path) -> str:
    import hashlib

    with Path(path).open("rb") as fh:
        return hashlib.file_digest(fh, "sha256").hexdigest()


class Stage2GuardTests(unittest.TestCase):
    def setUp(self):
        parent = os.environ.get("LAND_AUDIT_TEST_DIR")
        if not parent:
            raise RuntimeError("Set LAND_AUDIT_TEST_DIR to session scratch dir")
        self.tmp = tempfile.TemporaryDirectory(dir=parent)
        self.root = Path(self.tmp.name)
        self.src = self.root / "东段第一批请款资料"
        self.src.mkdir()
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
        wb.save(self.src / "示例高速东段第一批土地、青苗补偿汇总表.xlsx")
        wb.close()
        (self.src / "1.土地补偿协议书.pdf").write_bytes(b"%PDF-1.4")
        (self.src / "2.八方签字明细表.pdf").write_bytes(b"%PDF-1.4")

        self.work = self.root / "work"
        self.out = self.root / "out"
        rc = run_batch.main([
            "stage1", "--source", str(self.src), "--out", str(self.out), "--work", str(self.work),
            "--profile", str(EXAMPLE_PROFILE), "--recalc", "none",
        ])
        self.assertEqual(rc, 0)
        self.meta_p = self.work / "run_meta.json"
        self.meta = json.loads(self.meta_p.read_text(encoding="utf-8"))
        self.audit = Path(self.meta["audit_xlsx"])
        self.chk = Path(self.meta["checklist_xlsx"])
        self.op = Path(self.meta["opinion_docx"])
        for p in (self.audit, self.chk, self.op):
            self.assertTrue(p.is_file(), p)

    def tearDown(self):
        self.tmp.cleanup()

    def _findings(self, name: str, text: str) -> Path:
        p = self.root / name
        p.write_text(text, encoding="utf-8")
        return p

    def _stage2(self, out: Path, findings: Path | None = None, force: bool = False, rebuild: bool = False):
        argv = ["stage2", "--work", str(self.work), "--out", str(out),
                "--profile", str(EXAMPLE_PROFILE), "--recalc", "none"]
        if findings is not None:
            argv += ["--findings", str(findings)]
        if force:
            argv.append("--force")
        if rebuild:
            argv.append("--rebuild-table")
        return run_batch.main(argv)

    # 1) 默认拒绝覆盖已有目标
    def test_default_refuses_to_overwrite_existing_targets(self) -> None:
        before = {p: _sha(p) for p in (self.audit, self.chk, self.op)}
        md = self._findings("f1.md", "## 合规性审查\n1.示例意见缺项，请补充完善。\n")
        rc = self._stage2(self.out, md)
        self.assertEqual(rc, 2)
        refused = json.loads((self.work / "stage2_refused.json").read_text(encoding="utf-8"))
        self.assertEqual(refused["status"], "refused")
        reasons = {p["reason"] for p in refused["protected"]}
        self.assertEqual(reasons, {"TARGET_EXISTS"})
        self.assertEqual(len(refused["protected"]), 3)
        self.assertEqual({p: _sha(p) for p in (self.audit, self.chk, self.op)}, before)

    # 2)+3) 人工改变后 --force 仍拒绝，且拒绝后 spec 不被改写
    def test_force_still_refuses_after_human_change_and_keeps_specs(self) -> None:
        spec_before = _sha(self.work / "opinion_spec.json")
        chk_spec_before = _sha(self.work / "checklist_spec.json")
        meta_before = _sha(self.meta_p)
        # Human edit of a generated checklist cell
        from openpyxl import load_workbook

        wb = load_workbook(self.chk)
        wb["资料符合性核查表"].cell(row=100, column=6).value = "人工改动标记"
        wb.save(self.chk)
        wb.close()
        changed = _sha(self.chk)
        md = self._findings("f2.md", "## 合规性审查\n1.示例意见缺项，请补充完善。\n")
        rc = self._stage2(self.out, md, force=True)
        self.assertEqual(rc, 2)
        refused = json.loads((self.work / "stage2_refused.json").read_text(encoding="utf-8"))
        reasons = {p["reason"] for p in refused["protected"]}
        self.assertEqual(reasons, {"TARGET_HUMAN_CHANGED"})
        # nothing was rewritten
        self.assertEqual(_sha(self.chk), changed)
        self.assertEqual(_sha(self.work / "opinion_spec.json"), spec_before)
        self.assertEqual(_sha(self.work / "checklist_spec.json"), chk_spec_before)
        self.assertEqual(_sha(self.meta_p), meta_before)

    # 4)+5)+6) 新 --out：三件全部另存（含不重建的审核表），旧审核表哈希不变
    def test_new_out_saves_all_three_including_copied_audit(self) -> None:
        audit_before = _sha(self.audit)
        chk_before = _sha(self.chk)
        op_before = _sha(self.op)
        new_out = self.root / "out_stage2"
        md = self._findings("f3.md", "## 合规性审查\n1.示例意见缺项，请补充完善。\n")
        rc = self._stage2(new_out, md, force=True)
        self.assertEqual(rc, 0, msg=(self.work / "stage2_lint.json").read_text(encoding="utf-8"))
        new_audit = new_out / self.audit.name
        new_chk = new_out / self.chk.name
        new_op = new_out / self.op.name
        for p in (new_audit, new_chk, new_op):
            self.assertTrue(p.is_file(), f"missing {p}")
        # 不重建审核表的分支也把审核表另存到新目录，且字节一致
        self.assertEqual(_sha(new_audit), audit_before)
        # 旧目录三件未被回写
        self.assertEqual(_sha(self.audit), audit_before)
        self.assertEqual(_sha(self.chk), chk_before)
        self.assertEqual(_sha(self.op), op_before)
        meta = json.loads(self.meta_p.read_text(encoding="utf-8"))
        for key in ("audit", "checklist", "opinion"):
            rec = meta["artifacts"][key]
            self.assertTrue(rec["path"].startswith(str(new_out)))
            self.assertEqual(rec["sha256"], _sha(Path(rec["path"])))
            self.assertEqual(rec["stage"], "stage2")
        # 新目录三件与登记哈希读回一致
        self.assertEqual(meta["stage2"]["readback_sha256"]["checklist"], _sha(new_chk))

    # 7) 目标落进原件目录 -> 拒绝
    def test_target_inside_source_is_refused(self) -> None:
        self.assertEqual(self._stage2(self.src, force=True), 2)
        refused = json.loads((self.work / "stage2_refused.json").read_text(encoding="utf-8"))
        self.assertIn("TARGET_IN_SOURCE", {p["reason"] for p in refused["protected"]})

    # 8) lint 不过不破坏既有成果，候选与原因保留
    def test_lint_failure_keeps_existing_deliverables_and_records_pending(self) -> None:
        before = {p: _sha(p) for p in (self.audit, self.chk, self.op)}
        # 该条意见含连续中文标点 -> lint ERROR（意见正文已由渲染器补句号，故用双标点触发）
        md = self._findings("bad.md", "## 合规性审查\n1.征地补偿安置协议书缺签字，，请补充完善。\n")
        rc = self._stage2(self.out, md, force=True)
        self.assertEqual(rc, 2)
        self.assertEqual({p: _sha(p) for p in (self.audit, self.chk, self.op)}, before)
        meta = json.loads(self.meta_p.read_text(encoding="utf-8"))
        self.assertEqual(meta["delivery_pending"]["reason"], "lint_failed")
        cand = Path(meta["delivery_pending"]["candidates"]["dir"])
        self.assertTrue(cand.is_dir())
        for name in ("opinion_spec.json", "checklist_spec.json"):
            self.assertTrue((cand / name).is_file())
        self.assertTrue(Path(meta["delivery_pending"]["candidates"]["opinion"]).is_file())

        # 修正后可原目录重试成功
        md2 = self._findings("good.md", "## 合规性审查\n1.征地补偿安置协议书缺签字，请补充完善。\n")
        rc2 = self._stage2(self.out, md2, force=True)
        self.assertEqual(rc2, 0, msg=(self.work / "stage2_lint.json").read_text(encoding="utf-8"))
        meta2 = json.loads(self.meta_p.read_text(encoding="utf-8"))
        self.assertNotIn("delivery_pending", meta2)

    # 9) 无明确审核输入时保持 pending，不把空意见写成“无”
    def test_stage2_without_findings_stays_pending(self) -> None:
        rc = self._stage2(self.out, force=True)
        self.assertEqual(rc, 0, msg=(self.work / "stage2_lint.json").read_text(encoding="utf-8"))
        meta = json.loads(self.meta_p.read_text(encoding="utf-8"))
        self.assertFalse(meta["stage2"]["finalized"])
        self.assertEqual(meta["stage2"]["findings_mode"], "pending")
        text = "\n".join(p.text for p in Document(str(self.op)).paragraphs)
        self.assertIn("待补充", text)
        self.assertNotIn("无。", text)

    # 10) 显式空的 findings 可定稿，但要能与“未审”区分
    def test_explicit_empty_findings_is_recorded_as_confirmed_empty(self) -> None:
        fp = self.root / "empty.json"
        fp.write_text(json.dumps({"findings": [], "amount_findings": []}, ensure_ascii=False), encoding="utf-8")
        rc = self._stage2(self.out, fp, force=True)
        self.assertEqual(rc, 0, msg=(self.work / "stage2_lint.json").read_text(encoding="utf-8"))
        meta = json.loads(self.meta_p.read_text(encoding="utf-8"))
        self.assertTrue(meta["stage2"]["finalized"])
        self.assertEqual(meta["stage2"]["findings_mode"], "confirmed_empty")
        self.assertEqual(meta["stage2"]["findings_source"]["sha256"], _sha(fp))
        spec = json.loads((self.work / "opinion_spec.json").read_text(encoding="utf-8"))
        self.assertEqual(spec["findings_mode"], "confirmed_empty")
        text = "\n".join(p.text for p in Document(str(self.op)).paragraphs)
        self.assertNotIn("待补充", text)

    # 11) 旧 meta 无哈希登记：不可强制覆盖，只能另存新目录
    def test_legacy_meta_without_hashes_cannot_be_force_overwritten(self) -> None:
        legacy = json.loads(self.meta_p.read_text(encoding="utf-8"))
        legacy.pop("artifacts", None)
        self.meta_p.write_text(json.dumps(legacy, ensure_ascii=False, indent=2), encoding="utf-8")
        md = self._findings("f11.md", "## 合规性审查\n1.示例意见缺项，请补充完善。\n")
        rc = self._stage2(self.out, md, force=True)
        self.assertEqual(rc, 2)
        refused = json.loads((self.work / "stage2_refused.json").read_text(encoding="utf-8"))
        self.assertIn("TARGET_UNREGISTERED", {p["reason"] for p in refused["protected"]})
        # 新目录另存仍可用
        rc2 = self._stage2(self.root / "out_legacy_new", md, force=True)
        self.assertEqual(rc2, 0, msg=(self.work / "stage2_lint.json").read_text(encoding="utf-8"))

    # 12) Markdown 只写标题、没有审阅结论 -> 保持 pending，不写“无”
    def test_markdown_without_conclusion_stays_pending(self) -> None:
        md = self._findings("headings.md", "## 合规性审查\n")
        rc = self._stage2(self.out, md, force=True)
        self.assertEqual(rc, 0, msg=(self.work / "stage2_lint.json").read_text(encoding="utf-8"))
        meta = json.loads(self.meta_p.read_text(encoding="utf-8"))
        self.assertFalse(meta["stage2"]["finalized"])
        self.assertEqual(meta["stage2"]["findings_mode"], "pending")
        text = "\n".join(p.text for p in Document(str(self.op)).paragraphs)
        self.assertIn("待补充", text)
        # 明确写“无”才是已审无问题
        md_none = self._findings("none.md", "## 合规性审查\n无\n")
        rc2 = self._stage2(self.out, md_none, force=True)
        self.assertEqual(rc2, 0, msg=(self.work / "stage2_lint.json").read_text(encoding="utf-8"))
        meta2 = json.loads(self.meta_p.read_text(encoding="utf-8"))
        self.assertTrue(meta2["stage2"]["finalized"])
        self.assertEqual(meta2["stage2"]["findings_mode"], "confirmed_empty")

    # 13) 核查表 × 的 Markdown 条目只写该行，不把整个 rows 字典当行记录
    def test_markdown_cross_row_updates_only_that_row(self) -> None:
        new_out = self.root / "out_cross"
        md = self._findings("cross.md",
                            "## 合规性审查\n1.示例意见缺项，请补充完善。\n\n## 核查表标叉\n38：见合规性审查意见第1条\n")
        rc = self._stage2(new_out, md, force=True)
        self.assertEqual(rc, 0, msg=(self.work / "stage2_lint.json").read_text(encoding="utf-8"))
        spec = json.loads((self.work / "checklist_spec.json").read_text(encoding="utf-8"))
        rows = spec["rows"]
        self.assertEqual(rows["38"]["scan"], "×")
        self.assertEqual(rows["38"]["opinion_ref"], "见合规性审查意见第1条")
        self.assertNotIn("38", rows["38"])
        self.assertTrue(all(isinstance(v, dict) and ("scan" in v or "electronic" in v)
                            for k, v in rows.items() if k.isdigit()))

    # 14) run_meta 写入失败：三件套与 spec 全部回滚（write_text / replace 两种注入都覆盖）
    def test_metadata_write_failure_rolls_back_everything(self) -> None:
        from unittest.mock import patch

        new_out = self.root / "out_meta_fail"
        before_specs = {p: _sha(p) for p in (self.work / "opinion_spec.json",
                                            self.work / "checklist_spec.json", self.meta_p)}
        md = self._findings("f14.md", "## 合规性审查\n1.示例意见缺项，请补充完善。\n")
        original_write = Path.write_text
        original_replace = Path.replace
        fired = []

        def fail_write(path, *a, **kw):
            if Path(path).resolve() == self.meta_p.resolve() and not fired:
                fired.append("write_text")
                raise OSError("injected meta write failure")
            return original_write(path, *a, **kw)

        def fail_replace(path, target):
            if Path(target).resolve() == self.meta_p.resolve() and not fired:
                fired.append("replace")
                raise OSError("injected meta replace failure")
            return original_replace(path, target)

        with patch.object(Path, "write_text", fail_write), patch.object(Path, "replace", fail_replace):
            rc = self._stage2(new_out, md, force=True)
        self.assertTrue(fired)
        self.assertEqual(rc, 2)
        failure = json.loads((self.work / "stage2_failed.json").read_text(encoding="utf-8"))
        self.assertEqual(failure["status"], "publish_failed")
        self.assertEqual(failure["rollback_errors"], [])
        for p in (new_out / self.audit.name, new_out / self.chk.name, new_out / self.op.name):
            self.assertFalse(p.exists(), f"回滚后不应留下 {p}")
        self.assertEqual({p: _sha(p) for p in before_specs}, before_specs)

    # 15) spec 写入失败：已替换的成果也要回滚
    def test_spec_write_failure_rolls_back_deliverables(self) -> None:
        from unittest.mock import patch

        new_out = self.root / "out_spec_fail"
        spec_target = self.work / "checklist_spec.json"
        before_specs = {p: _sha(p) for p in (self.work / "opinion_spec.json", spec_target, self.meta_p)}
        md = self._findings("f15.md", "## 合规性审查\n1.示例意见缺项，请补充完善。\n")
        original_replace = Path.replace

        def fail_replace(path, target):
            if Path(target).resolve() == spec_target.resolve():
                raise OSError("injected spec replace failure")
            return original_replace(path, target)

        with patch.object(Path, "replace", fail_replace):
            rc = self._stage2(new_out, md, force=True)
        self.assertEqual(rc, 2)
        for p in (new_out / self.audit.name, new_out / self.chk.name, new_out / self.op.name):
            self.assertFalse(p.exists(), f"回滚后不应留下 {p}")
        self.assertEqual({p: _sha(p) for p in before_specs}, before_specs)

    # 16) 新 --out 里的目标在候选生成期间被别的进程新建 -> 拒绝，且不覆盖
    def test_target_created_during_generation_is_protected(self) -> None:
        from unittest.mock import patch

        new_out = self.root / "out_race"
        new_out.mkdir()
        sentinel = new_out / self.op.name
        md = self._findings("f16.md", "## 合规性审查\n1.示例意见缺项，请补充完善。\n")
        real_lint = batch_lint.lint_target
        injected = []

        def lint_and_create(target, **kw):
            report = real_lint(target, **kw)
            if not injected:
                sentinel.write_bytes(b"another process wrote here")
                injected.append(_sha(sentinel))
            return report

        with patch.object(batch_lint, "lint_target", side_effect=lint_and_create):
            rc = self._stage2(new_out, md, force=True)
        self.assertTrue(injected)
        self.assertEqual(rc, 2)
        refused = json.loads((self.work / "stage2_refused.json").read_text(encoding="utf-8"))
        self.assertIn("TARGET_CREATED_DURING_GENERATION", {p["reason"] for p in refused["protected"]})
        self.assertEqual(_sha(sentinel), injected[0])

    # 17) 发布后整包 lint 不过 -> 整包回滚，不标已定稿
    def test_published_lint_failure_rolls_back(self) -> None:
        from unittest.mock import patch

        new_out = self.root / "out_lint_fail"
        md = self._findings("f17.md", "## 合规性审查\n1.示例意见缺项，请补充完善。\n")
        before_specs = {p: _sha(p) for p in (self.work / "opinion_spec.json",
                                            self.work / "checklist_spec.json", self.meta_p)}
        real_lint = batch_lint.lint_target

        def lint_with_final_failure(target, **kw):
            report = dict(real_lint(target, **kw))
            if Path(target).resolve() == new_out.resolve():
                report["errors"] = 1
                report["overall"] = "fail"
            return report

        with patch.object(batch_lint, "lint_target", side_effect=lint_with_final_failure):
            rc = self._stage2(new_out, md, force=True)
        self.assertEqual(rc, 2)
        failure = json.loads((self.work / "stage2_failed.json").read_text(encoding="utf-8"))
        self.assertEqual(failure["status"], "publish_failed")
        self.assertEqual(failure["publication_lint"]["errors"], 1)
        self.assertEqual({p: _sha(p) for p in before_specs}, before_specs)
        for p in (new_out / self.audit.name, new_out / self.chk.name, new_out / self.op.name):
            self.assertFalse(p.exists(), f"回滚后不应留下 {p}")


class InferredKindTests(unittest.TestCase):
    def setUp(self):
        parent = os.environ.get("LAND_AUDIT_TEST_DIR")
        self.tmp = tempfile.TemporaryDirectory(dir=parent)
        self.root = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def _land_summary(self, name: str) -> Path:
        wb = Workbook()
        ws = wb.active
        ws["A4"], ws["B4"] = "土地测量地号", "户主"
        ws["C6"], ws["D6"], ws["H6"], ws["J6"], ws["K6"] = "合计面积", "农用地", "林地", "补偿标准", "补偿金额"
        ws["L6"], ws["M6"], ws["N6"] = "留用地面积", "留用地标准", "留用地金额"
        ws["A7"], ws["B7"] = "SYN1", "甲"
        wb.save(self.root / name)
        wb.close()
        return self.root / name

    def test_land_material_with_building_attachment_stays_land(self) -> None:
        summary = self._land_summary("土地补偿汇总表.xlsx")
        # 加密/空构筑物附件：文件名带“构筑物”但无结构内容
        (self.root / "地上构筑物补偿明细表（加密）.xlsx").write_bytes(b"")
        # 一份真正带构筑物结构的附件也不得劫持整批类别
        wb = Workbook()
        ws = wb.active
        ws["A4"], ws["B4"] = "序号", "权属人"
        ws["C6"], ws["D6"], ws["E6"] = "构筑物名称", "檐高", "补偿金额"
        wb.save(self.root / "构筑物明细表.xlsx")
        wb.close()
        files = sorted(self.root.iterdir())
        self.assertEqual(run_batch._infer_kind("auto", files, [summary]), "land")

    def test_real_building_material_is_building(self) -> None:
        wb = Workbook()
        ws = wb.active
        ws["A4"], ws["B4"] = "序号", "权属人"
        ws["C6"], ws["D6"], ws["E6"], ws["F6"] = "房屋名称", "檐高", "建筑面积", "补偿金额"
        p = self.root / "房屋补偿汇总表.xlsx"
        wb.save(p)
        wb.close()
        self.assertEqual(run_batch._infer_kind("auto", sorted(self.root.iterdir()), [p]), "building")

    def test_grave_material_is_grave(self) -> None:
        wb = Workbook()
        ws = wb.active
        ws["A4"], ws["B4"] = "墓号", "户主"
        ws["C6"], ws["D6"] = "穴数", "补偿金额"
        p = self.root / "坟墓迁移汇总表.xlsx"
        wb.save(p)
        wb.close()
        self.assertEqual(run_batch._infer_kind("auto", sorted(self.root.iterdir()), [p]), "grave")

    def test_explicit_kind_wins_over_structure(self) -> None:
        summary = self._land_summary("土地补偿汇总表.xlsx")
        self.assertEqual(run_batch._infer_kind("grave", [summary], [summary]), "grave")

    def test_ambiguous_structures_are_named_for_review(self) -> None:
        land = self._land_summary("土地补偿汇总表.xlsx")
        wb = Workbook()
        ws = wb.active
        ws["A4"], ws["B4"] = "序号", "权属人"
        ws["C6"], ws["D6"], ws["E6"] = "房屋名称", "檐高", "建筑面积"
        p2 = self.root / "房屋补偿汇总表.xlsx"
        wb.save(p2)
        wb.close()
        with self.assertRaises(ValueError) as ctx:
            run_batch._infer_kind("auto", sorted(self.root.iterdir()), [land, p2])
        self.assertIn("歧义", str(ctx.exception))


if __name__ == "__main__":
    unittest.main()
