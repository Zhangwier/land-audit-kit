"""Recalculate one changed deliverable in a private Office instance, export PDFs and read back.

Only for files that actually changed. It never edits the input, never touches print
layout (unlike print_layout/office_export), and refuses to reuse an existing output.
The report binds the input/output bytes, the recalculated caches, any remaining Excel
error values and every exported PDF/page image, so the print check can be rerun later.
"""
from __future__ import annotations

import argparse
import json
from pathlib import Path
import shutil
import sys

TOOLS_DIR = Path(__file__).resolve().parent
if str(TOOLS_DIR) not in sys.path:
    sys.path.insert(0, str(TOOLS_DIR))

from office_export import (  # noqa: E402
    gen_py_cache_dir,
    is_gen_py_cache_error,
    private_instance,
)
from print_layout import sha  # noqa: E402
import stage_timings  # noqa: E402

EXCEL_ERRORS = {"#REF!", "#VALUE!", "#NAME?", "#N/A", "#DIV/0!", "#NUM!", "#NULL!"}
PROGID = {"wps": "KET.Application", "excel": "Excel.Application"}


def _private_instance(engine: str):
    """启动私有实例；gen_py 绑定缓存损坏时给出具体缓存路径与处置建议。"""
    try:
        return private_instance(PROGID[engine])
    except Exception as exc:
        if is_gen_py_cache_error(exc):
            cache = gen_py_cache_dir()
            raise RuntimeError(
                f"无法启动 {engine} 实例：{exc}；win32com 的 gen_py 绑定缓存疑似损坏，"
                f"缓存目录 {cache if cache else '（未定位到）'} 可整体删除后重试"
                "（工具已尝试自动清理并重试一次）"
            ) from exc
        raise


def _cell_text(value) -> str:
    if value is None:
        return ""
    return str(value)


def _numeric_snapshot(path: Path) -> dict:
    """Cached values per sheet/coordinate; errors kept as their error text."""
    from openpyxl import load_workbook

    out: dict[str, dict[str, str]] = {}
    wb = load_workbook(path, data_only=True)
    try:
        for ws in wb.worksheets:
            cells = {}
            for row in ws.iter_rows():
                for cell in row:
                    if cell.value is None:
                        continue
                    cells[cell.coordinate] = _cell_text(cell.value)
            out[ws.title] = cells
    finally:
        wb.close()
    return out


def _formula_cells(path: Path) -> dict[str, list[str]]:
    from openpyxl import load_workbook

    out: dict[str, list[str]] = {}
    wb = load_workbook(path, data_only=False)
    try:
        for ws in wb.worksheets:
            hits = [
                cell.coordinate
                for row in ws.iter_rows()
                for cell in row
                if isinstance(cell.value, str) and cell.value.startswith("=")
            ]
            out[ws.title] = hits
    finally:
        wb.close()
    return out


def _blank_rows(path: Path) -> dict[str, set[int]]:
    """Rows that carry no literal data anywhere in the used width.

    Only such rows may hold formulas that legitimately evaluate to "" and therefore have no
    cached value. An empty column A alone is NOT blank: merged parcel numbers leave A empty
    on continuation rows, and a row whose first column is empty can still carry data in
    other columns. A row that only holds formulas counts as blank (nothing to compute from).
    """
    from openpyxl import load_workbook

    out: dict[str, set[int]] = {}
    wb_v = load_workbook(path, data_only=True)
    wb_f = load_workbook(path, data_only=False)
    try:
        for ws_v in wb_v.worksheets:
            ws_f = wb_f[ws_v.title]
            blank: set[int] = set()
            for r in range(1, ws_v.max_row + 1):
                has_literal = False
                for c in range(1, ws_v.max_column + 1):
                    raw = ws_f.cell(r, c).value
                    if raw is None or (isinstance(raw, str) and raw.strip() == ""):
                        continue
                    if isinstance(raw, str) and raw.startswith("="):
                        continue  # 公式不算数据
                    has_literal = True
                    break
                if not has_literal:
                    blank.add(r)
            out[ws_v.title] = blank
    finally:
        wb_v.close()
        wb_f.close()
    return out


def recalc(source: Path, output: Path, pdf_dir: Path, engine: str = "wps") -> dict:
    source = Path(source).resolve()
    output = Path(output).resolve()
    pdf_dir = Path(pdf_dir).resolve()
    if not source.is_file():
        raise FileNotFoundError(str(source))
    if output == source:
        raise ValueError("输出必须是与输入不同的新文件；本工具不改原件")
    if output.exists():
        raise FileExistsError(f"输出已存在，请用新文件名: {output}")
    if pdf_dir.exists():
        raise FileExistsError(f"PDF 目录已存在，请用新目录: {pdf_dir}")
    if engine not in PROGID:
        raise ValueError("engine 只支持 wps 或 excel")

    source_sha = sha(source)
    output.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(source, output)
    pdf_dir.mkdir(parents=True)

    before = _numeric_snapshot(output)
    formulas = _formula_cells(output)

    app = book = None
    version = pid = None
    orientations: dict[str, int] = {}
    pdfs: dict[str, Path] = {}
    office_started = stage_timings.begin()
    try:
        app, pid = _private_instance(engine)
        app.Visible = False
        app.DisplayAlerts = False
        try:
            app.AutomationSecurity = 3
        except Exception:
            pass
        version = str(getattr(app, "Version", "")) or None
        stage_timings.end("office_start", office_started)
        book = app.Workbooks.Open(str(output), 0, False)
        recalc_started = stage_timings.begin()
        app.CalculateFull()
        book.Save()
        stage_timings.end("recalc", recalc_started)
        for ws in book.Worksheets:
            try:
                orientations[str(ws.Name)] = int(ws.PageSetup.Orientation)
            except Exception:
                orientations[str(ws.Name)] = 1
        book.Close(False)
        book = None

        book = app.Workbooks.Open(str(output), 0, True)
        export_started = stage_timings.begin()
        for index, ws in enumerate(book.Worksheets, 1):
            name = str(ws.Name)
            pdf = pdf_dir / f"{index:02d}-{name}.pdf"
            ws.Select(True)
            ws.ExportAsFixedFormat(0, str(pdf))
            pdfs[name] = pdf
        stage_timings.end("export", export_started)
        book.Close(False)
        book = None
    finally:
        if book is not None:
            try:
                book.Close(False)
            except Exception:
                pass
        if app is not None:
            try:
                app.Quit()
            except Exception:
                pass

    after = _numeric_snapshot(output)
    output_sha = sha(output)
    blank = _blank_rows(output)

    sheets = []
    drift = []
    for sheet, cells in after.items():
        errs = [f"{k}={v}" for k, v in sorted(cells.items()) if isinstance(v, str) and v in EXCEL_ERRORS]
        prev = before.get(sheet, {})
        for key in sorted(set(prev) | set(cells)):
            a, b = prev.get(key), cells.get(key)
            if a != b:
                drift.append({"sheet": sheet, "cell": key, "before": a, "after": b})
        uncached_all = [c for c in formulas.get(sheet, []) if c not in cells]
        blank_rows = blank.get(sheet, set())
        blank_uncached = [c for c in uncached_all if int("".join(ch for ch in c if ch.isdigit()) or 0) in blank_rows]
        real_uncached = [c for c in uncached_all if c not in blank_uncached]
        pdf = pdfs.get(sheet)
        import pymupdf

        page_count = 0
        pdf_sha = None
        if pdf is not None and Path(pdf).is_file():
            pdf_sha = sha(pdf)
            with pymupdf.open(pdf) as doc:
                page_count = doc.page_count
        sheets.append({
            "sheet": sheet,
            "orientation": "landscape" if orientations.get(sheet) == 2 else "portrait",
            "formula_cells": len(formulas.get(sheet, [])),
            "formulas_without_cache_after": len(real_uncached),
            "formulas_without_cache_in_blank_rows": len(blank_uncached),
            "uncached_samples": real_uncached[:5],
            "error_cells_after": errs,
            "changed_values": [d for d in drift if d["sheet"] == sheet],
            "pdf": str(pdf) if pdf is not None else None,
            "pdf_sha256": pdf_sha,
            "pdf_pages": page_count,
        })

    title = {s["sheet"]: s for s in sheets}
    return {
        "schema_version": 1,
        "tool": engine,
        "engine_version": version,
        "engine_pid": pid,
        "recalculated": True,
        "source": str(source),
        "source_sha256": source_sha,
        "output": str(output),
        "output_sha256": output_sha,
        "sheets": sheets,
        "value_drift": drift,
        "error_cells_total": sum(len(s["error_cells_after"]) for s in sheets),
        "formulas_without_cache_total": sum(s["formulas_without_cache_after"] for s in sheets),
        "formulas_without_cache_in_blank_rows_total": sum(
            s["formulas_without_cache_in_blank_rows"] for s in sheets
        ),
        "title_by_sheet": title,
        "note": "仅重算并读回缓存、按原打印设置导出 PDF；不修改版面、不判断金额对错，也不替代业务审核。",
    }


def export_pdf_only(source: Path, pdf_dir: Path, engine: str = "wps") -> dict:
    """Export a deliverable's sheets to PDF from the delivered file itself, read-only.

    For a changed file that carries no formulas (nothing to recalculate), rewriting the
    package through a save would change its bytes for no reason and break the hash binding
    between the reviewed page image and the delivered file. This opens the delivered file
    read-only, exports each sheet with its own print setup, verifies the source bytes are
    untouched and reports the PDF/page hashes. The result has the same shape as `recalc`.
    """
    source = Path(source).resolve()
    pdf_dir = Path(pdf_dir).resolve()
    if not source.is_file():
        raise FileNotFoundError(str(source))
    if pdf_dir.exists():
        raise FileExistsError(f"PDF 目录已存在，请用新目录: {pdf_dir}")
    if engine not in PROGID:
        raise ValueError("engine 只支持 wps 或 excel")

    source_sha = sha(source)
    pdf_dir.mkdir(parents=True)
    app = book = None
    version = pid = None
    orientations: dict[str, int] = {}
    pdfs: dict[str, Path] = {}
    office_started = stage_timings.begin()
    try:
        app, pid = _private_instance(engine)
        app.Visible = False
        app.DisplayAlerts = False
        try:
            app.AutomationSecurity = 3
        except Exception:
            pass
        version = str(getattr(app, "Version", "")) or None
        stage_timings.end("office_start", office_started)
        book = app.Workbooks.Open(str(source), 0, True)  # read-only
        export_started = stage_timings.begin()
        for index, ws in enumerate(book.Worksheets, 1):
            name = str(ws.Name)
            try:
                orientations[name] = int(ws.PageSetup.Orientation)
            except Exception:
                orientations[name] = 1
            pdf = pdf_dir / f"{index:02d}-{name}.pdf"
            ws.Select(True)
            ws.ExportAsFixedFormat(0, str(pdf))
            pdfs[name] = pdf
        stage_timings.end("export", export_started)
        book.Close(False)
        book = None
    finally:
        if book is not None:
            try:
                book.Close(False)
            except Exception:
                pass
        if app is not None:
            try:
                app.Quit()
            except Exception:
                pass

    if sha(source) != source_sha:
        raise RuntimeError("导出过程中交付文件被改动；本工具只读打开，不应发生")

    import pymupdf

    sheets = []
    for name, pdf in pdfs.items():
        page_count = 0
        pdf_sha = None
        if pdf.is_file():
            pdf_sha = sha(pdf)
            with pymupdf.open(pdf) as doc:
                page_count = doc.page_count
        sheets.append({
            "sheet": name,
            "orientation": "landscape" if orientations.get(name) == 2 else "portrait",
            "formula_cells": 0,
            "formulas_without_cache_after": 0,
            "formulas_without_cache_in_blank_rows": 0,
            "uncached_samples": [],
            "error_cells_after": [],
            "changed_values": [],
            "pdf": str(pdf),
            "pdf_sha256": pdf_sha,
            "pdf_pages": page_count,
        })

    return {
        "schema_version": 1,
        "tool": engine,
        "engine_version": version,
        "engine_pid": pid,
        "recalculated": False,
        "exported_only": True,
        "source": str(source),
        "source_sha256": source_sha,
        "output": str(source),
        "output_sha256": source_sha,
        "sheets": sheets,
        "value_drift": [],
        "error_cells_total": 0,
        "formulas_without_cache_total": 0,
        "formulas_without_cache_in_blank_rows_total": 0,
        "title_by_sheet": {s["sheet"]: s for s in sheets},
        "note": "交付文件只读打开导出 PDF，未重算、未改写文件；用于无公式的已变更成果，保证页图与交付字节一一对应。",
    }


def write_export_record(report: dict, export_path: Path) -> dict:
    """Emit an office_export-shaped v2 record so print_check can review the same PDFs."""
    from openpyxl import load_workbook

    wb = load_workbook(report["output"], data_only=True)
    try:
        titles = {}
        for ws in wb.worksheets:
            titles[ws.title] = str(ws["A1"].value or "").strip()
    finally:
        wb.close()
    exports = []
    for sheet in report["sheets"]:
        if not sheet["pdf"]:
            continue
        exports.append({
            "kind": "audit",
            "source": report["output"],
            "pdf": sheet["pdf"],
            "pdf_sha256": sheet["pdf_sha256"],
            "sheet": None,
            "category": sheet["sheet"],
            "orientation": sheet["orientation"],
            "title": titles.get(sheet["sheet"]) or "",
            "headers": [],
            "expected_pages": [
                {"rows": [], "total": False} for _ in range(sheet.get("pdf_pages") or 0)
            ],
            "land_layout": False,
            "font_pt": None,
            "title_pt": None,
            "margins_mm": {},
        })
    record = {
        "schema_version": 2,
        "batch": Path(report["output"]).stem,
        "tool": report["tool"],
        "files": {"audit": report["output"]},
        "source_hashes": {report["output"]: report["output_sha256"]},
        "exports": exports,
        # 只读导出（无公式可重算）时 exported_only=True，并给出公式数供打印检查核验
        "recalculated": bool(report.get("recalculated", True)),
        "exported_only": bool(report.get("exported_only")),
        "formula_cells_total": sum(s.get("formula_cells", 0) for s in report["sheets"]),
        "recalc_report": str(export_path.with_suffix(".recalc.json")),
    }
    export_path.write_text(json.dumps(record, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return record


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", help="已变更的成果文件（只读）")
    parser.add_argument("--output", help="重算后的新文件（--export-only 时不需要）")
    parser.add_argument("--pdf-dir", required=True, help="新 PDF 输出目录")
    parser.add_argument("--engine", default="wps", choices=["wps", "excel"])
    parser.add_argument(
        "--export-only",
        action="store_true",
        help="只读打开交付文件导 PDF，不重算、不改写文件（用于无公式的已变更成果）",
    )
    parser.add_argument("--json", dest="json_out", help="重算报告输出路径")
    parser.add_argument("--export-json", help="可选：同时写 print_check 用的 v2 export.json")
    args = parser.parse_args(argv)
    if args.export_only:
        if args.output:
            raise ValueError("--export-only 不产出新工作簿，请不要同时给 --output")
        report = export_pdf_only(Path(args.source), Path(args.pdf_dir), engine=args.engine)
    else:
        if not args.output:
            raise ValueError("重算模式必须给 --output")
        report = recalc(Path(args.source), Path(args.output), Path(args.pdf_dir), engine=args.engine)
    if args.json_out:
        dest = Path(args.json_out).resolve()
        dest.parent.mkdir(parents=True, exist_ok=True)
        dest.write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    if args.export_json:
        write_export_record(report, Path(args.export_json).resolve())
    summary = {
        "output": report["output"],
        "output_sha256": report["output_sha256"],
        "engine": report["tool"],
        "error_cells_total": report["error_cells_total"],
        "formulas_without_cache_total": report["formulas_without_cache_total"],
        "formulas_without_cache_in_blank_rows_total": report["formulas_without_cache_in_blank_rows_total"],
        "value_drift": len(report["value_drift"]),
    }
    stage_timings.flush()
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0 if report["error_cells_total"] == 0 and report["formulas_without_cache_total"] == 0 else 2


if __name__ == "__main__":
    raise SystemExit(main())
