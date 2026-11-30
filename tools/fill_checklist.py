"""Deterministic generator for 征地拆迁资料符合性核查表（改）.xlsx."""
from __future__ import annotations

import argparse
from copy import copy
import json
from pathlib import Path
import shutil
import sys
import zipfile
from xml.etree import ElementTree as ET

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, Side

TOOLS_DIR = Path(__file__).resolve().parent
ROOT_DIR = TOOLS_DIR.parent
if str(TOOLS_DIR) not in sys.path:
    sys.path.insert(0, str(TOOLS_DIR))

from render_opinion import load_json, load_profile, resolve_category_meta  # noqa: E402

TICKS = {"√", "✔", "✓"}
VALID_MARKS = TICKS | {"×", "/"}
SUMMARY_ROWS = {22, 28, 35, 58, 66, 74}
NEUTRAL_HIDDEN_SUMMARY = {
    22: "土地、青苗、竹果木补偿统计表",
    28: "地上构建物补偿汇总表",
    35: "坟墓迁移补偿统计表",
    58: "土地、青苗、竹果木补偿统计表",
    66: "地上构建物补偿汇总表",
    74: "坟墓迁移补偿统计表",
}


def strip_xlsx_metadata(path: Path) -> None:
    """Clear creator/lastModifiedBy metadata without breaking XML namespaces."""
    ns = {
        "cp": "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
        "dc": "http://purl.org/dc/elements/1.1/",
        "dcterms": "http://purl.org/dc/terms/",
        "dcmitype": "http://purl.org/dc/dcmitype/",
        "xsi": "http://www.w3.org/2001/XMLSchema-instance",
    }
    for prefix, uri in ns.items():
        ET.register_namespace(prefix, uri)
    tmp = path.with_suffix(path.suffix + ".tmp")
    with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "docProps/core.xml":
                root = ET.fromstring(data)
                for tag in ("creator", "lastModifiedBy", "company", "manager"):
                    for node in root.iter():
                        if node.tag.split("}")[-1].lower() == tag.lower():
                            node.text = ""
                data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            elif item.filename == "docProps/app.xml":
                ET.register_namespace("", "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties")
                ET.register_namespace("vt", "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes")
                root = ET.fromstring(data)
                for node in root.iter():
                    local = node.tag.split("}")[-1]
                    if local in {"Company", "Manager"}:
                        node.text = ""
                data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            zout.writestr(item, data)
    shutil.move(tmp, path)


def _visible_rows_for(stage: str, categories: set[str], has_land_crop: bool, hide_row39: bool) -> set[int]:
    manifest = load_json(ROOT_DIR / "templates" / "template_manifest.json")
    item = next(i for i in manifest["items"] if i["category"] == "materials")
    profile = next(p for p in item["print_profiles"] if p["sheet"] == "资料符合性核查表")
    visible = set()
    for group in profile["row_groups"]:
        if stage in group["stages"] and categories.intersection(group["categories"]):
            visible.update(range(group["start"], group["end"] + 1))
    if stage in {"PAYMENT", "SETTLEMENT"} and not has_land_crop and hide_row39:
        visible.discard(39)
    if not visible:
        raise ValueError(f"No checklist rows matched stage={stage}, categories={sorted(categories)}")
    return visible


def _estimate_lines(text: str, col_width: float) -> int:
    if not text:
        return 1
    cap = max(8.0, float(col_width) * 0.9)
    total = 0
    for part in str(text).split("\n"):
        units = sum(1.75 if ord(ch) > 255 else 1.0 for ch in part)
        total += max(1, int((units + cap - 0.01) // cap))
    return max(1, total)


def _default_summary_name(short_prefix: str, categories: set[str]) -> str:
    if "grave" in categories:
        return f"{short_prefix}坟墓迁移补偿统计表"
    if "building" in categories:
        return f"{short_prefix}地上构建物补偿汇总表"
    return f"{short_prefix}土地、青苗、竹果木补偿统计表"


def fill_checklist(
    spec: dict,
    output_path: str | Path,
    profile_path: str | Path | None = None,
    template_path: str | Path | None = None,
    strict: bool = False,
    force: bool = False,
) -> dict:
    output = Path(output_path).resolve()
    if output.exists() and not force:
        raise FileExistsError(f"Output already exists (use --force to overwrite): {output}")

    profile = load_profile(profile_path)
    stage = str(spec.get("stage", "PAYMENT")).upper()
    if stage not in {"INITIAL", "PAYMENT", "SETTLEMENT"}:
        raise ValueError(f"Unsupported stage: {stage}")

    categories = {str(c).strip().lower() for c in spec["categories"] if str(c).strip()}
    cat_meta = resolve_category_meta(categories, profile)
    has_land_crop = bool(spec.get("has_land_crop", "crop" in categories))

    checklist_cfg = profile.get("checklist", {})
    hide_row39 = bool(spec.get("hide_row39_when_no_land_crop", checklist_cfg.get("hide_row39_when_no_land_crop", True)))
    direct_print = bool(spec.get("direct_print", checklist_cfg.get("direct_print", True)))
    clear_template_notes = bool(spec.get("clear_template_notes", checklist_cfg.get("clear_template_notes", True)))
    if spec.get("preserve_template_notes") is True:
        clear_template_notes = False
    scan_only_rows = set(checklist_cfg.get("scan_only_rows", []))

    proj = profile["project"]
    project_name = spec.get("project_name") or proj["full_name"]
    project_short = spec.get("project_short") or proj["short_name"]
    batch = spec["batch"].strip()
    short_prefix = batch if (not project_short or batch.startswith(project_short)) else project_short + batch
    compensation_name = spec.get("compensation_name") or (short_prefix + cat_meta["opinion_category"])
    authority = spec.get("competent_authority") or checklist_cfg.get("competent_authority") or proj["competent_authority"]
    summary_name = spec.get("summary_table_name") or _default_summary_name(short_prefix, categories)

    for label, val in (("project_name", project_name), ("compensation_name", compensation_name),
                       ("competent_authority", authority), ("summary_table_name", summary_name)):
        if "【" in str(val) or "】" in str(val):
            raise ValueError(f"Placeholder remains in {label}: {val}")

    tpl = Path(template_path).resolve() if template_path else (ROOT_DIR / "templates" / "资料符合性核查表.xlsx")
    wb = load_workbook(tpl)
    try:
        if direct_print and "打印_资料符合性" in wb.sheetnames:
            wb.remove(wb["打印_资料符合性"])
        ws = wb["资料符合性核查表"]
        wb.active = wb.sheetnames.index(ws.title)
        for s in wb.worksheets:
            s.sheet_view.tabSelected = s.title == ws.title

        visible = _visible_rows_for(stage, categories, has_land_crop, hide_row39)
        first_vis, last_vis = min(visible), max(visible)

        # Unmerge Column A stage merges in rows 7..74 before re-anchoring
        for rng in list(ws.merged_cells.ranges):
            if rng.min_col == 1 and rng.max_col == 1 and rng.min_row >= 7:
                ws.unmerge_cells(str(rng))

        # Style anchor for Column A stage cell
        stage_proto_row = 7 if stage == "INITIAL" else 36
        proto_a = copy(ws.cell(stage_proto_row, 1)._style)
        thin = Side(style="thin", color="000000")
        stage_border = Border(left=thin, right=thin, top=thin, bottom=thin)

        for r in range(7, 75):
            ws.cell(r, 1).value = None
            ws.cell(r, 4).value = None
            ws.cell(r, 5).value = None
            if clear_template_notes:
                ws.cell(r, 6).value = None
            ws.row_dimensions[r].hidden = r not in visible
            if r in SUMMARY_ROWS:
                ws.cell(r, 3).value = summary_name if r in visible else NEUTRAL_HIDDEN_SUMMARY[r]

        for r in range(first_vis, last_vis + 1):
            ws.cell(r, 1)._style = copy(proto_a)
            ws.cell(r, 1).border = stage_border
        ws.cell(first_vis, 1).value = "征地拆迁初审\n资料" if stage == "INITIAL" else "征地拆迁审核\n资料"
        if last_vis > first_vis:
            ws.merge_cells(start_row=first_vis, start_column=1, end_row=last_vis, end_column=1)
        ws.cell(first_vis, 1).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        # Headers and competent authority
        for r in (1, 2, 3):
            for c in range(1, 7):
                ws.cell(r, c).border = Border()
        ws["A1"] = f"项目名称：{project_name}"
        ws["A2"] = None
        ws.row_dimensions[2].hidden = True
        ws["A3"] = f"补偿项目：{compensation_name}"
        ws["C21"] = f"{authority}下发的汇总表"
        ws["C57"] = f"{authority}下发的汇总表"

        # Apply ticks and notes
        warnings = []
        rows_spec = spec.get("rows", {})
        for raw_row, entry in rows_spec.items():
            r = int(raw_row)
            if r < 7 or r > 74:
                raise ValueError(f"Checklist row out of range 7..74: {r}")
            e = str(entry.get("electronic") or "").strip()
            s = str(entry.get("scan") or "").strip()
            has_note = entry.get("note") is not None and str(entry.get("note")).strip() != ""
            if r not in visible:
                if e or s or has_note:
                    raise ValueError(f"Cannot tick or annotate hidden checklist row {r}")
                continue
            for mark in (e, s):
                if mark and mark not in VALID_MARKS:
                    raise ValueError(f"Unsupported mark {mark!r} on row {r}")
            if r in scan_only_rows and e in TICKS and not entry.get("allow_electronic_override"):
                raise ValueError(f"Row {r} is scan-only; electronic column cannot be ticked")
            ws.cell(r, 4).value = e or None
            ws.cell(r, 5).value = s or None

            if entry.get("note") is not None:
                note = str(entry["note"]).strip()
            elif not clear_template_notes and entry.get("preserve_template_note", True):
                note = str(ws.cell(r, 6).value or "").strip()
            else:
                note = ""

            raw_ref = entry.get("opinion_ref")
            ref_txt = ""
            if isinstance(raw_ref, int) or (isinstance(raw_ref, str) and raw_ref.strip().isdigit()):
                ref_txt = f"见意见第{str(raw_ref).strip()}条"
            elif isinstance(raw_ref, str) and raw_ref.strip():
                ref_txt = raw_ref.strip()
                if "条" in ref_txt and not any(k in ref_txt for k in ("意见", "合规", "补偿费用")):
                    ref_txt = f"见意见{ref_txt}"

            if ref_txt and ref_txt not in note:
                note = f"{note}（{ref_txt}）" if note else ref_txt

            if entry.get("content_status") == "pending" and "待核" not in note:
                note = f"{note}；附件内容待核" if note else "附件内容待核"
            ws.cell(r, 6).value = note or None

            if "×" in {e, s} and not note:
                msg = f"Row {r} ({ws.cell(r, 3).value}) marked '×' without opinion_ref/note"
                warnings.append(msg)
                if strict:
                    raise ValueError(msg)

        # Warn (or fail under --strict) on visible numbered item rows without any mark
        blank_item_rows: list[int] = []
        for r in sorted(visible):
            b_val = ws.cell(r, 2).value
            b_str = str(b_val).strip() if b_val is not None else ""
            if not (isinstance(b_val, int) or b_str.isdigit()):
                continue
            e_mark = str(ws.cell(r, 4).value or "").strip()
            s_mark = str(ws.cell(r, 5).value or "").strip()
            if not e_mark and not s_mark:
                blank_item_rows.append(r)
                cname = str(ws.cell(r, 3).value or "").strip()
                msg = f"Visible checklist item row {r} ({cname}) has no mark (√/×//)"
                warnings.append(msg)
                if strict:
                    raise ValueError(msg)

        # Check no placeholders left on visible rows
        for r in visible:
            for c in range(1, 7):
                v = ws.cell(r, c).value
                if isinstance(v, str) and ("【" in v or "】" in v):
                    raise ValueError(f"Unresolved placeholder in visible row {r} col {c}: {v}")

        # Page setup & wrapping / heights for A4 portrait direct printing
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.orientation = "portrait"
        ws.page_setup.scale = None
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.page_margins.left = ws.page_margins.right = round(5 / 25.4, 6)
        ws.page_margins.top = ws.page_margins.bottom = round(10 / 25.4, 6)
        ws.page_margins.header = ws.page_margins.footer = round(5 / 25.4, 6)
        ws.print_options.horizontalCentered = True
        ws.print_title_rows = "1:6"
        ws.print_area = f"A1:F{last_vis}"
        ws.sheet_view.view = "pageBreakPreview"

        ws.row_dimensions[4].height = max(ws.row_dimensions[4].height or 0, 20.0)
        ws.row_dimensions[5].height = max(ws.row_dimensions[5].height or 0, 20.0)
        ws.row_dimensions[6].height = max(ws.row_dimensions[6].height or 0, 20.0)
        for col in (4, 5, 6):
            for r in (4, 5, 6):
                al = copy(ws.cell(r, col).alignment)
                al.wrap_text = True
                al.vertical = "center"
                al.horizontal = "center" if col in (4, 5) else "left"
                ws.cell(r, col).alignment = al

        w_c = ws.column_dimensions["C"].width or 60.0
        w_f = ws.column_dimensions["F"].width or 32.0
        for r in visible:
            c_al = copy(ws.cell(r, 3).alignment)
            c_al.wrap_text = True
            c_al.vertical = "center"
            ws.cell(r, 3).alignment = c_al
            f_al = copy(ws.cell(r, 6).alignment)
            f_al.wrap_text = True
            f_al.vertical = "center"
            ws.cell(r, 6).alignment = f_al
            lines = max(
                _estimate_lines(ws.cell(r, 3).value, w_c),
                _estimate_lines(ws.cell(r, 6).value, w_f),
            )
            ws.row_dimensions[r].height = max(26.0, lines * 18.0 + 8.0)

        wb.properties.creator = ""
        wb.properties.lastModifiedBy = ""
        wb.properties.company = None

        output.parent.mkdir(parents=True, exist_ok=True)
        wb.save(output)
    finally:
        wb.close()

    if spec.get("clean_props", True):
        strip_xlsx_metadata(output)

    return {
        "output": str(output),
        "stage": stage,
        "categories": sorted(categories),
        "has_land_crop": has_land_crop,
        "visible_rows": sorted(visible),
        "blank_item_rows": blank_item_rows,
        "print_area": f"A1:F{last_vis}",
        "warnings": warnings,
    }


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", required=True, help="JSON spec describing checklist ticks and metadata")
    parser.add_argument("--output", required=True, help="Output .xlsx path")
    parser.add_argument("--profile", help="Optional project_profile.json path")
    parser.add_argument("--template", help="Optional override checklist template path")
    parser.add_argument("--strict", action="store_true", help="Fail if any '×' lacks opinion_ref/note")
    parser.add_argument("--force", action="store_true", help="Overwrite existing output file")
    args = parser.parse_args(argv)
    spec = load_json(args.input)
    res = fill_checklist(spec, args.output, args.profile, args.template, strict=args.strict, force=args.force)
    print(json.dumps(res, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
