"""Clear residual formulas of a block that no longer exists in the source detail sheet.

After a human deletes a whole compensation block from the detail sheet, the matching
block on the summary sheet keeps rewritten-to-`#REF!` SUMIFS. This tool removes ONLY
that inapplicable residual formula block, and only after proving from the real header /
merged layout of BOTH sheets that:

1. both the summary and the detail layout were recognised (an unrecognised layout is not
   evidence that the block is gone);
2. the summary really carries the block, and the detail header has no column of that block;
3. nothing in the block was typed in by hand (literal input is refused, not deleted).

Inside the block it clears only (a) formulas that directly reference `#REF!`, and (b)
formulas provably derived from the removed block alone (every cell they read is one of the
block's own cells in the same sheet). Any other formula — including one that still reads a
live external amount — is kept and reported, never cleared on the strength of a column
header. Nothing is wrapped in IFERROR, no submitted/audited value is rewritten and the
input file is never edited.

    python tools/audit_ref_repair.py 输入.xlsx --output 新候选.xlsx --block 基础青苗 [--json 报告.json]
"""
from __future__ import annotations

import argparse
import json
from pathlib import Path
import re
import shutil
import sys

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string, get_column_letter

TOOLS_DIR = Path(__file__).resolve().parent
if str(TOOLS_DIR) not in sys.path:
    sys.path.insert(0, str(TOOLS_DIR))

import batch_lint  # noqa: E402
from print_layout import sha  # noqa: E402

SHEET_REF_RE = re.compile(r"(?:'([^']+)'|([^\s'!(),+\-*/^&=<>:]+))!")
CELL_RE = re.compile(r"\$?([A-Z]{1,3})\$?(\d+)")
RANGE_RE = re.compile(r"\$?([A-Z]{1,3})\$?(\d+):\$?([A-Z]{1,3})\$?(\d+)")
# 只用于“是否显示”的判断函数：它们引用哪些单元格不决定金额，剥离后再看真正的取数引用。
GUARD_FUNCS = ("COUNTA", "COUNTBLANK", "COUNTIF", "COUNTIFS", "ISBLANK", "ISNUMBER", "ISERROR", "ISTEXT")


def _strip_guard_conditions(formula: str) -> str:
    """Remove guard-only sub-expressions (COUNTA/COUNTIF…(…)) with balanced parentheses."""
    out = formula
    for func in GUARD_FUNCS:
        while True:
            m = re.search(rf"\b{func}\s*\(", out, flags=re.IGNORECASE)
            if not m:
                break
            depth = 0
            end = None
            for i in range(m.end() - 1, len(out)):
                if out[i] == "(":
                    depth += 1
                elif out[i] == ")":
                    depth -= 1
                    if depth == 0:
                        end = i + 1
                        break
            if end is None:
                break
            out = out[: m.start()] + " " + out[end:]
    return out


def _summary_and_detail(names: list[str]) -> tuple[str | None, str | None]:
    summary = next((n for n in names if "汇总" in n and not n.startswith("打印_")), None)
    detail = next((n for n in names if "明细" in n and not n.startswith("打印_")), None)
    return summary, detail


def _block_columns(cmap: dict, token: str) -> list[str]:
    cols = []
    for col, roles in cmap["columns"].items():
        if roles.get("aux"):
            continue
        if any(token in part for part in roles.get("parts", [])):
            cols.append(col)
    cols.sort(key=lambda c: cmap["columns"][c]["index"])
    return cols


def _header_mentions_block(ws, token: str) -> list[str]:
    """Any header cell of the detail sheet naming the block, mapped or not."""
    hits = []
    for row in range(1, min(ws.max_row, 8) + 1):
        for col in range(1, ws.max_column + 1):
            value = str(ws.cell(row, col).value or "")
            if token and token in value:
                hits.append(f"{get_column_letter(col)}{row}")
    return hits


def _formula_references(formula: str, own_sheet: str) -> tuple[set[tuple[str, int]], set[str]]:
    """Return (own-sheet value refs, other sheet names referenced).

    显示用条件（COUNTA/COUNTIF/ISERROR 等）的引用先剥离：它们只决定单元格是否显示，
    不决定金额，因此不构成“仍依赖板块外数据”的证据；真正取数的引用必须全部落在板块内。
    """
    refs: set[tuple[str, int]] = set()
    other_sheets: set[str] = set()
    text = _strip_guard_conditions(formula)
    # Blank out cross-sheet references so their cells are not mistaken for own-sheet ones.
    def _strip(match: re.Match) -> str:
        name = match.group(1) or match.group(2)
        if name and name != own_sheet:
            other_sheets.add(name)
        return " "
    text = SHEET_REF_RE.sub(_strip, text)
    for m in RANGE_RE.finditer(text):
        c1, r1, c2, r2 = m.group(1), int(m.group(2)), m.group(3), int(m.group(4))
        i1, i2 = column_index_from_string(c1), column_index_from_string(c2)
        for ci in range(min(i1, i2), max(i1, i2) + 1):
            for ri in range(min(r1, r2), max(r1, r2) + 1):
                refs.add((get_column_letter(ci), ri))
    for m in CELL_RE.finditer(text):
        refs.add((m.group(1), int(m.group(2))))
    return refs, other_sheets


def repair(source: Path, output: Path, block: str) -> dict:
    source = Path(source).resolve()
    output = Path(output).resolve()
    if not source.is_file():
        raise FileNotFoundError(str(source))
    if output == source:
        raise ValueError("输出必须是与输入不同的新文件；本工具不改原件")
    if output.exists():
        raise FileExistsError(f"输出已存在，请用新文件名: {output}")

    source_sha = sha(source)
    shutil.copy2(source, output)

    wb = load_workbook(output, data_only=False)
    cleared, kept, refusals, literals = [], [], [], []
    try:
        names = wb.sheetnames
        summary_name, detail_name = _summary_and_detail(names)
        if not summary_name or not detail_name:
            raise ValueError(f"需要同时具备汇总表与明细表，实际工作表: {names}")
        summary = wb[summary_name]
        detail = wb[detail_name]
        sum_map = batch_lint._audit_column_map(summary, kind="land")
        det_map = batch_lint._audit_column_map(detail, kind="land")

        # 1) 两张表的 layout 都必须已识别；未识别不是“板块已删除”的证据。
        if not sum_map.get("layout_known") or not det_map.get("layout_known"):
            raise ValueError(
                "无法从表头/合并区域识别 "
                + ("汇总表" if not sum_map.get("layout_known") else "")
                + ("与" if not sum_map.get("layout_known") and not det_map.get("layout_known") else "")
                + ("明细表" if not det_map.get("layout_known") else "")
                + " 的栏目布局；未识别布局不能当成板块已删除，请人工确认后再处理"
            )

        target_cols = _block_columns(sum_map, block)
        counterpart = _block_columns(det_map, block)
        if not target_cols:
            raise ValueError(f"汇总表未识别到“{block}”栏目，无法确认适用范围")
        if counterpart:
            raise ValueError(
                f"明细表仍存在“{block}”栏目({', '.join(counterpart[:6])})，该板块并非不适用；"
                "请人工重映射公式，本工具不删除可用的业务公式"
            )
        # 2) 明细表表头任何位置都不得再出现该板块名（排除“栏目存在但未映射”）
        stray = _header_mentions_block(detail, block)
        if stray:
            raise ValueError(
                f"明细表表头仍出现“{block}”（{', '.join(stray[:6])}），无法确认该板块已整块删除；"
                "请人工确认后再处理"
            )

        block_cells: set[tuple[str, int]] = set()
        total_row = batch_lint._find_total_row(summary) or summary.max_row
        header_rows = batch_lint._header_rows(summary)
        start_row = (max(header_rows) + 1) if header_rows else 1
        for row in range(start_row, total_row + 1):
            for col in target_cols:
                block_cells.add((col, row))

        for row in range(start_row, total_row + 1):
            for col in target_cols:
                cell = summary[f"{col}{row}"]
                value = cell.value
                if value in (None, ""):
                    continue
                if not (isinstance(value, str) and value.startswith("=")):
                    literals.append({"cell": f"{col}{row}", "value": str(value)})
                    continue
                if "#REF!" in value:
                    cleared.append({
                        "cell": f"{col}{row}",
                        "kind": "residual_broken_formula",
                        "formula_len": len(value),
                        "reason": f"“{block}”板块在明细表已整块删除，该公式直接引用了断引用区域",
                    })
                    cell.value = None
                    continue
                refs, other_sheets = _formula_references(value, summary_name)
                outside = sorted(f"{c}{r}" for c, r in refs if (c, r) not in block_cells)
                if other_sheets or outside:
                    kept.append({
                        "cell": f"{col}{row}",
                        "formula": value,
                        "reason": "公式还引用已删除板块以外的位置，无法证明只依赖该板块，保留不动",
                        "external_refs": outside[:8],
                        "other_sheets": sorted(other_sheets)[:5],
                    })
                    continue
                cleared.append({
                    "cell": f"{col}{row}",
                    "kind": "derived_total_of_removed_block",
                    "formula_len": len(value),
                    "reason": f"该公式只读取“{block}”板块自身单元格，板块不适用后无业务含义",
                })
                cell.value = None

        if literals:
            raise ValueError(
                "不适用板块内仍存手工录入值，需人工确认是否保留: "
                + json.dumps(literals[:5], ensure_ascii=False)
            )

        # 板块以外的残断引用一律拒绝处理，交人工映射。
        target_set = set(target_cols)
        for row in range(start_row, total_row + 1):
            for col_letter in sum_map["columns"]:
                if col_letter in target_set:
                    continue
                cell = summary[f"{col_letter}{row}"]
                if isinstance(cell.value, str) and cell.value.startswith("=") and "#REF!" in cell.value:
                    refusals.append({"cell": f"{col_letter}{row}", "reason": "残断引用不在经确认不适用板块内，须人工重映射"})
        for row in range(1, detail.max_row + 1):
            for col_letter in det_map["columns"]:
                cell = detail[f"{col_letter}{row}"]
                if isinstance(cell.value, str) and cell.value.startswith("=") and "#REF!" in cell.value:
                    refusals.append({"cell": f"{detail_name}!{col_letter}{row}", "reason": "明细表存在残断引用，须人工重映射"})
        if refusals:
            raise ValueError("存在无法自动确认的残断引用: " + json.dumps(refusals[:5], ensure_ascii=False))
        wb.save(output)
    finally:
        wb.close()

    after_sha = sha(output)
    wb2 = load_workbook(output, data_only=True)
    remaining = []
    try:
        for ws in wb2.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    val = cell.value
                    if isinstance(val, str) and val in batch_lint.EXCEL_ERRORS:
                        remaining.append(f"{ws.title}!{cell.coordinate}={val}")
    finally:
        wb2.close()

    return {
        "schema_version": 2,
        "tool": "audit_ref_repair",
        "source": str(source),
        "source_sha256": source_sha,
        "output": str(output),
        "output_sha256": after_sha,
        "block": block,
        "summary_sheet": summary_name,
        "detail_sheet": detail_name,
        "layout_known": {"summary": bool(sum_map.get("layout_known")), "detail": bool(det_map.get("layout_known"))},
        "block_columns": [f"{c}({sum_map['columns'][c]['header']})" for c in target_cols],
        "detail_counterpart_columns": counterpart,
        "detail_header_mentions": stray,
        "cells_cleared": cleared,
        "cleared_broken": [c for c in cleared if c["kind"] == "residual_broken_formula"],
        "cleared_derived_totals": [c for c in cleared if c["kind"] == "derived_total_of_removed_block"],
        "kept_active_formulas": kept,
        "literals_untouched": literals,
        "refusals": refusals,
        "remaining_error_values": remaining,
        "note": (
            "只在两张表 layout 均已识别、汇总有该板块、明细表头无该板块、板块内无手工输入时，"
            "清除直接断引用及可证明只依赖该板块的派生公式；其它公式保留并记录。"
            "未用 IFERROR、未改送审/审核数值、未动版面与隐藏设置。"
        ),
    }


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", help="待修的审核表（只读）")
    parser.add_argument("--output", required=True, help="修好的新候选文件")
    parser.add_argument("--block", required=True, help="已从明细整块删除的板块名，如 基础青苗")
    parser.add_argument("--json", dest="json_out", help="报告输出路径")
    args = parser.parse_args(argv)
    report = repair(Path(args.source), Path(args.output), args.block)
    if args.json_out:
        dest = Path(args.json_out).resolve()
        dest.parent.mkdir(parents=True, exist_ok=True)
        dest.write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(json.dumps({
        "output": report["output"],
        "cells_cleared": len(report["cells_cleared"]),
        "remaining_error_values": report["remaining_error_values"],
    }, ensure_ascii=False, indent=2))
    return 0 if not report["remaining_error_values"] else 2


if __name__ == "__main__":
    raise SystemExit(main())
