"""Deterministic generator for compensation audit workbooks (land, building, grave)."""
from __future__ import annotations

import argparse
from copy import copy
from decimal import Decimal, ROUND_HALF_UP
import json
from pathlib import Path
import re
import sys

from openpyxl import load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter

TOOLS_DIR = Path(__file__).resolve().parent
ROOT_DIR = TOOLS_DIR.parent
if str(TOOLS_DIR) not in sys.path:
    sys.path.insert(0, str(TOOLS_DIR))

import land_summary  # noqa: E402
from fill_checklist import strip_xlsx_metadata  # noqa: E402
from render_opinion import load_json, load_profile, resolve_category_meta  # noqa: E402

CLASS_COLS = ("D", "E", "F", "G", "H", "I")
CLASS_COLS_AUDIT = ("Q", "R", "S", "T", "U", "V")
CLASS_NAMES = ("农用地", "建设用地", "未利用地", "园地", "林地", "其他农用地")
CLASS_KEY_ALIASES = {
    "ag": 0,
    "agricultural": 0,
    "农用地": 0,
    "construction": 1,
    "建设用地": 1,
    "unused": 2,
    "未利用地": 2,
    "orchard": 3,
    "garden": 3,
    "园地": 3,
    "forest": 4,
    "林地": 4,
    "other_ag": 5,
    "other_agricultural": 5,
    "其他农用地": 5,
}
LAND_SUM_MONEY = ("F", "I", "J", "M", "P", "Q", "T", "W", "Z", "AC", "AD", "AE", "AF")
LAND_SUM_AREA = ("D", "G", "K", "N", "R", "U", "X", "AA")
LAND_DET_MONEY = (
    "K", "N", "O", "X", "AA", "AB", "AC", "AG", "AJ", "AK",
    "AO", "AR", "AS", "AT", "AZ", "BF", "BG", "BH", "BI", "BJ",
)
LAND_DET_AREA = (
    "C", "D", "E", "F", "G", "H", "I", "L",
    "P", "Q", "R", "S", "T", "U", "V", "Y",
    "AD", "AH", "AL", "AP", "AU", "BA",
)
THIN_SIDE = Side(style="thin", color="000000")


def _num(val) -> float | None:
    if val is None or val == "":
        return None
    if isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace(",", "")
    if not s:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def _ensure_col_width(ws, col: str, min_width: float) -> None:
    cur = ws.column_dimensions[col].width
    if cur is None or float(cur) < min_width:
        ws.column_dimensions[col].width = float(min_width)


def _set_sheet_header(ws, title: str, font_name: str, font_size: float) -> None:
    ws["A1"] = title
    ws["A1"].font = Font(name=font_name, size=font_size, bold=True)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.oddHeader.center.text = title
    ws.oddHeader.center.size = int(round(font_size))
    ws.oddHeader.center.font = f"{font_name},Bold"


def _set_summary_a1_only(ws, title: str, font_name: str, font_size: float) -> None:
    """Place title in A1 for single-page print without floating oddHeader (no double title)."""
    ws["A1"] = title
    ws["A1"].font = Font(name=font_name, size=font_size, bold=True)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.oddHeader.center.text = ""


def _resolve_prefix_and_cat(spec: dict, profile: dict, default_cat: str | None = None) -> tuple[str, str]:
    proj = profile["project"]
    project_short = spec.get("project_short")
    if project_short is None:
        project_short = proj.get("short_name") or proj.get("full_name") or ""
    batch = str(spec.get("batch") or "").strip()
    if not batch:
        raise ValueError("spec['batch'] is required")
    if "【" in batch or "】" in batch or "【" in str(project_short) or "】" in str(project_short):
        raise ValueError("Unresolved placeholder in project_short or batch")
    prefix = batch if (not project_short or batch.startswith(project_short)) else (project_short + batch)

    table_cat = spec.get("table_category")
    if not table_cat:
        cats = spec.get("categories") or []
        if cats:
            table_cat = resolve_category_meta(cats, profile)["table_category"]
        elif default_cat:
            table_cat = default_cat
        else:
            raise ValueError("spec requires 'categories' or 'table_category'")
    if "【" in str(table_cat) or "】" in str(table_cat):
        raise ValueError(f"Unresolved placeholder in table_category: {table_cat}")
    return prefix, str(table_cat)


def _normalize_areas(raw_areas) -> list[float]:
    out = [0.0] * 6
    if raw_areas is None:
        return out
    if isinstance(raw_areas, (list, tuple)):
        if len(raw_areas) != 6:
            raise ValueError(f"areas list must have 6 entries, got {len(raw_areas)}")
        return [float(_num(v) or 0.0) for v in raw_areas]
    if isinstance(raw_areas, dict):
        for key, val in raw_areas.items():
            k_norm = str(key).strip()
            idx = CLASS_KEY_ALIASES.get(k_norm)
            if idx is None:
                idx = CLASS_KEY_ALIASES.get(k_norm.lower())
            if idx is None:
                raise ValueError(f"Unknown land class key: {key!r}")
            out[idx] += float(_num(val) or 0.0)
        return out
    raise ValueError(f"Unsupported areas type: {type(raw_areas).__name__}")


def _set_cell_font(cell, font_name: str, font_size: float, bold: bool | None = None) -> None:
    cur = cell.font
    cell.font = Font(
        name=font_name,
        size=font_size,
        bold=cur.bold if bold is None else bold,
        italic=cur.italic if cur else False,
        color=cur.color if cur else None,
    )


def _ensure_thin_borders(ws, min_row: int, max_row: int, min_col: int, max_col: int) -> None:
    for r in range(min_row, max_row + 1):
        for c in range(min_col, max_col + 1):
            cell = ws.cell(r, c)
            old = cell.border
            cell.border = Border(
                left=old.left if old and old.left and old.left.style else THIN_SIDE,
                right=old.right if old and old.right and old.right.style else THIN_SIDE,
                top=old.top if old and old.top and old.top.style else THIN_SIDE,
                bottom=old.bottom if old and old.bottom and old.bottom.style else THIN_SIDE,
            )


def _recalc_workbook(path: Path, engine: str) -> None:
    """Recalculate formulas and save cached values via WPS or Excel COM on Windows."""
    engine_low = engine.strip().lower()
    if engine_low not in {"wps", "excel"}:
        raise ValueError(f"Unsupported recalc engine: {engine!r}")
    try:
        import pythoncom  # type: ignore
        import win32com.client  # type: ignore
    except ImportError as exc:
        raise RuntimeError(f"pywin32 is required for --recalc {engine}") from exc

    prog_ids = ("KET.Application", "ET.Application") if engine_low == "wps" else ("Excel.Application",)
    pythoncom.CoInitialize()
    app = None
    wb = None
    try:
        last_err = None
        for pid in prog_ids:
            try:
                app = win32com.client.DispatchEx(pid)
                break
            except Exception as exc:
                last_err = exc
        if app is None:
            raise RuntimeError(f"Unable to start COM server for {engine}: {last_err}")
        app.Visible = False
        app.DisplayAlerts = False
        wb = app.Workbooks.Open(str(path.resolve()))
        app.CalculateFullRebuild()
        wb.Save()
    finally:
        if wb is not None:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass
        if app is not None:
            try:
                app.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


def _infer_land_kind(spec: dict) -> str:
    if spec.get("kind"):
        k = str(spec["kind"]).strip().lower()
        if k in {"land", "building", "grave"}:
            return k
        raise ValueError(f"Unsupported audit table kind: {k!r}")
    cats = {str(c).strip().lower() for c in spec.get("categories", []) if str(c).strip()}
    if "building" in cats:
        return "building"
    if "grave" in cats:
        return "grave"
    return "land"


def _build_land(
    spec: dict,
    output: Path,
    profile: dict,
    template_path: Path | None,
) -> dict:
    raw_rows = spec.get("rows") or []
    if not raw_rows:
        raise ValueError("Land audit spec requires at least one row in spec['rows']")

    sum_cfg = profile.get("summary_table", {})
    merge_village = bool(spec.get("merge_village", sum_cfg.get("merge_same_village", True)))
    row_height = float(spec.get("uniform_row_height_pt", sum_cfg.get("uniform_row_height_pt", 40)))
    hdr_font = str(sum_cfg.get("header_font_name", "宋体"))
    hdr_size = float(sum_cfg.get("header_font_size_pt", 22))
    body_size = float(sum_cfg.get("body_font_size_pt", 12))
    rounding = str(spec.get("reserve_land_rounding", sum_cfg.get("reserve_land_rounding", "follow_submission")))
    if rounding not in {"follow_submission", "round4", "exact"}:
        raise ValueError(f"Unsupported reserve_land_rounding: {rounding!r}")

    rows: list[dict] = []
    warnings: list[str] = []
    default_village = str(spec.get("village") or "").strip()
    prev_id, prev_name, prev_bp = "", "", CLASS_NAMES[0]
    for raw in raw_rows:
        areas = _normalize_areas(raw.get("areas") if "areas" in raw else raw.get("area"))
        explicit_area_total = _num(raw.get("area_total"))
        summed_areas = sum(areas)
        area_total = explicit_area_total if explicit_area_total is not None else summed_areas
        if explicit_area_total is not None and abs(explicit_area_total - summed_areas) > 1e-6:
            warnings.append(
                f"地号 {raw.get('id') or prev_id}: 申报总面积({explicit_area_total})与各地类面积之和({summed_areas:.4f})不一致，已保留送审总面积"
            )

        raw_id = str(raw.get("id") or "").strip()
        same_parcel = (not raw_id) or (raw_id == prev_id)
        pid = raw_id or prev_id
        if not pid:
            raise ValueError("Every land detail row requires 'id'")
        raw_name = str(raw.get("name") or "").strip()
        if raw_name:
            pname = raw_name
        elif same_parcel:
            pname = prev_name
        else:
            pname = ""
            warnings.append(f"Row {pid}: missing owner name")
        prev_id = pid
        if pname:
            prev_name = pname

        nz = [i for i, val in enumerate(areas) if abs(val) > 0]
        if len(nz) > 1 and not raw.get("allow_mixed_class"):
            classes = [CLASS_NAMES[i] for i in nz]
            raise ValueError(f"Row {pid} has multiple land classes ({classes}); split into one row per land class")

        bp = str(raw.get("category") or raw.get("bp") or "").strip()
        if not bp:
            bp = CLASS_NAMES[nz[0]] if nz else prev_bp
        prev_bp = bp

        village = str(raw.get("village") or default_village).strip()
        if not village:
            raise ValueError(f"Row {pid} requires village (either row['village'] or spec['village'])")

        rows.append({
            "id": pid,
            "name": pname,
            "village": village,
            "bp": bp,
            "areas": areas,
            "area_total": area_total,
            "explicit_area_total": explicit_area_total,
            "land_std": _num(raw.get("land_std")),
            "land_amt": _num(raw.get("land_amt")),
            "zero_land_comp": bool(raw.get("zero_land_comp") or raw.get("road_deduction")),
            "res_area": _num(raw.get("res_area")),
            "res_std": _num(raw.get("res_std")),
            "res_amt": _num(raw.get("res_amt")),
            "reserve_na": bool(raw.get("reserve_na", False)),
            "crop_area": _num(raw.get("crop_area")),
            "crop_type": (str(raw["crop_type"]).strip() if raw.get("crop_type") else None),
            "crop_std": _num(raw.get("crop_std")),
            "crop_amt": _num(raw.get("crop_amt")),
            "pond_area": _num(raw.get("pond_area") if "pond_area" in raw else raw.get("wat_area")),
            "pond_std": _num(raw.get("pond_std") if "pond_std" in raw else raw.get("wat_std")),
            "pond_amt": _num(raw.get("pond_amt") if "pond_amt" in raw else raw.get("wat_amt")),
            "tree_area": _num(raw.get("tree_area")),
            "tree_name": (str(raw["tree_name"]).strip() if raw.get("tree_name") else None),
            "tree_spec": (str(raw["tree_spec"]).strip() if raw.get("tree_spec") else None),
            "tree_std": _num(raw.get("tree_std")),
            "tree_qty": _num(raw.get("tree_qty")),
            "tree_amt": _num(raw.get("tree_amt")),
            "submitted_land_subtotal": _num(raw.get("submitted_land_subtotal")),
            "submitted_crop_subtotal": _num(raw.get("submitted_crop_subtotal")),
            "submitted_total": _num(raw.get("submitted_total")),
            "note": (str(raw["note"]).strip() if raw.get("note") else None),
            "audit_overrides": dict(raw.get("audit_overrides") or {}),
            "pending_columns": list(raw.get("pending_columns") or []),
        })

    cats = {str(c).strip().lower() for c in spec.get("categories", []) if str(c).strip()}
    has_tree = ("tree" in cats) or any(
        (r["tree_amt"] or 0) or (r["tree_area"] or 0) or (r["tree_qty"] or 0) for r in rows
    )
    has_pond = ("pond" in cats) or any(
        (r["pond_area"] or 0) or (r["pond_amt"] or 0) or (r["pond_std"] or 0) for r in rows
    )
    has_land_crop = ("crop" in cats) or any(
        (r["crop_area"] or 0) or (r["crop_amt"] or 0) or (r["crop_std"] or 0) for r in rows
    )
    has_crop_section = has_land_crop or has_pond

    if not cats:
        cats = {"land"}
        if has_land_crop:
            cats.add("crop")
        if has_pond:
            cats.add("pond")
        if has_tree:
            cats.add("tree")
        spec = {**spec, "categories": sorted(cats)}

    prefix, table_cat = _resolve_prefix_and_cat(spec, profile)

    if template_path is not None:
        tpl = template_path
    elif has_pond and not has_tree:
        tpl = ROOT_DIR / "templates" / "土地_青苗鱼塘.xlsx"
    else:
        tpl = ROOT_DIR / "templates" / "土地_青苗竹果木.xlsx"

    wb = load_workbook(tpl)
    try:
        det = wb[land_summary.DETAIL]
        sm = wb[land_summary.SUMMARY]
        start = land_summary.START
        n = len(rows)
        last = start + n - 1
        total = last + 1

        tpl_total = next(
            r for r in range(start, det.max_row + 1)
            if str(det[f"A{r}"].value or "").strip() == "合计"
        )
        max_col = max(det.max_column, 68)

        proto_styles = {c: copy(det.cell(start, c)._style) for c in range(1, max_col + 1)}
        proto_height = max(29.25, det.row_dimensions[start].height or 29.25)
        total_styles = {c: copy(det.cell(tpl_total, c)._style) for c in range(1, max_col + 1)}
        total_height = max(29.25, det.row_dimensions[tpl_total].height or 29.25)

        formula_tmpl = {
            get_column_letter(c): det.cell(start, c).value
            for c in range(1, max_col + 1)
            if isinstance(det.cell(start, c).value, str) and det.cell(start, c).value.startswith("=")
        }
        tpl_total_formulas = {
            get_column_letter(c): det.cell(tpl_total, c).value
            for c in range(2, max_col + 1)
            if isinstance(det.cell(tpl_total, c).value, str) and det.cell(tpl_total, c).value.startswith("=")
        }

        if n > 3:
            det.insert_rows(tpl_total, n - 3)
        elif n < 3:
            det.delete_rows(start + n, 3 - n)

        # Clear total row before land_summary.install so submitted total formulas can be re-expanded cleanly
        det.row_dimensions[total].height = total_height
        for c in range(1, max_col + 1):
            tcell = det.cell(total, c)
            tcell._style = copy(total_styles[c])
            tcell.value = None
        det[f"A{total}"] = "合计"

        has_reserve = any((r["res_area"] or 0) or (r["res_amt"] or 0) or (r["res_std"] or 0) for r in rows)
        if "reserve_ratio" in spec:
            ratio = spec["reserve_ratio"]
        else:
            ratio = 0.15 if has_reserve else None
        if ratio is not None:
            det["BN2"] = float(ratio)

        for i, r in enumerate(rows):
            row = start + i
            det.row_dimensions[row].height = proto_height
            for c in range(1, max_col + 1):
                cell = det.cell(row, c)
                cell._style = copy(proto_styles[c])
                letter = get_column_letter(c)
                if letter in formula_tmpl:
                    cell.value = Translator(
                        formula_tmpl[letter], origin=f"{letter}{start}"
                    ).translate_formula(f"{letter}{row}")
                else:
                    cell.value = None

            det[f"A{row}"] = r["id"]
            det[f"B{row}"] = r["name"]
            for k, col in enumerate(CLASS_COLS):
                if r["areas"][k]:
                    det[f"{col}{row}"] = r["areas"][k]
            det[f"J{row}"] = r["land_std"]
            det[f"K{row}"] = r["land_amt"]
            det[f"L{row}"] = r["res_area"]
            det[f"M{row}"] = r["res_std"]
            det[f"N{row}"] = r["res_amt"]
            det[f"AD{row}"] = r["crop_area"]
            det[f"AE{row}"] = r["crop_type"] if r["crop_area"] is not None else None
            det[f"AF{row}"] = r["crop_std"]
            det[f"AG{row}"] = r["crop_amt"]
            det[f"AH{row}"] = r["pond_area"]
            det[f"AI{row}"] = r["pond_std"]
            det[f"AJ{row}"] = r["pond_amt"]
            det[f"AU{row}"] = r["tree_area"]
            det[f"AV{row}"] = r["tree_name"]
            det[f"AW{row}"] = r["tree_spec"]
            det[f"AX{row}"] = r["tree_std"]
            det[f"AY{row}"] = r["tree_qty"]
            det[f"AZ{row}"] = r["tree_amt"]
            det[f"BK{row}"] = r["note"]
            if r["note"]:
                al_bk = copy(det[f"BK{row}"].alignment)
                al_bk.wrap_text = True
                al_bk.vertical = "center"
                det[f"BK{row}"].alignment = al_bk
                det.row_dimensions[row].height = max(
                    det.row_dimensions[row].height or proto_height,
                    ((len(str(r["note"])) + 9) // 10) * 18.0 + 8.0,
                )
            det[f"BO{row}"] = r["village"]
            det[f"BP{row}"] = r["bp"]
            r["_row"] = row

            # Preserve explicit submitted total / subtotals / area_total if they diverge from component sums
            if r["explicit_area_total"] is not None and abs(r["explicit_area_total"] - sum(r["areas"])) > 1e-6:
                det[f"C{row}"] = r["explicit_area_total"]
            sub_land_calc = (r["land_amt"] or 0.0) + (r["res_amt"] or 0.0)
            if r["submitted_land_subtotal"] is not None and abs(r["submitted_land_subtotal"] - sub_land_calc) > 0.005:
                det[f"O{row}"] = r["submitted_land_subtotal"]
                warnings.append(f"地号 {r['id']}: 送审土地留用地小计({r['submitted_land_subtotal']})与分项之和({sub_land_calc:.2f})不一致，已保留原值")
            sub_crop_calc = (r["crop_amt"] or 0.0) + (r["pond_amt"] or 0.0)
            if r["submitted_crop_subtotal"] is not None and abs(r["submitted_crop_subtotal"] - sub_crop_calc) > 0.005:
                det[f"AK{row}"] = r["submitted_crop_subtotal"]
                warnings.append(f"地号 {r['id']}: 送审青苗鱼塘小计({r['submitted_crop_subtotal']})与分项之和({sub_crop_calc:.2f})不一致，已保留原值")
            comp_sum = sum((x or 0.0) for x in (r["land_amt"], r["res_amt"], r["crop_amt"], r["pond_amt"], r["tree_amt"]))
            if r["submitted_total"] is not None and abs(r["submitted_total"] - comp_sum) > 0.005:
                det[f"BH{row}"] = r["submitted_total"]
                warnings.append(f"地号 {r['id']}: 送审总额({r['submitted_total']})与分项合计({comp_sum:.2f})不一致，已保留原值")

            # Confirmed zero-compensation land row vs missing/pending input (never coerce None+None to 0)
            if r["zero_land_comp"]:
                if r["land_std"] is None:
                    det[f"J{row}"] = 0
            elif r["land_std"] is None and r["land_amt"] is not None and r["land_amt"] == 0.0 and any(r["areas"]):
                det[f"J{row}"] = 0

            if not any(r["areas"]):
                det[f"P{row}"] = 0

            # Reserve land rounding rule (never override explicit round4/exact with 0; never coerce missing res_area+amt to 0)
            if r["reserve_na"]:
                det[f"Y{row}"] = 0
            elif rounding == "round4":
                pass
            elif rounding == "exact":
                det[f"Y{row}"] = f'=IF(OR(A{row}="",P{row}="",AND(P{row}<>0,$BN$2="")),"",IF(P{row}=0,0,P{row}*$BN$2))'
            else:  # follow_submission
                if r["res_area"] is None:
                    if r["res_amt"] is not None and r["res_amt"] == 0.0 and not r["res_std"]:
                        det[f"Y{row}"] = 0
                    elif r["res_amt"] is not None and r["res_amt"] != 0.0:
                        r["_pending_y"] = True
                        det[f"Y{row}"] = None
                elif r["res_area"] == 0.0 and not (r["res_amt"] or 0.0):
                    det[f"Y{row}"] = 0
                elif ratio is not None:
                    expected_r4 = round((r["area_total"] or 0.0) * float(ratio), 4)
                    expected_exact = (r["area_total"] or 0.0) * float(ratio)
                    if abs(r["res_area"] - expected_r4) > 5e-9:
                        if abs(r["res_area"] - expected_exact) <= 5e-9:
                            det[f"Y{row}"] = f'=IF(OR(A{row}="",P{row}="",AND(P{row}<>0,$BN$2="")),"",IF(P{row}=0,0,P{row}*$BN$2))'
                        else:
                            det[f"Y{row}"] = r["res_area"]

            for col_letter, val in r["audit_overrides"].items():
                det[f"{col_letter.upper()}{row}"] = val
            for col_letter in r["pending_columns"]:
                det[f"{col_letter.upper()}{row}"] = None

        info = land_summary.install(
            wb,
            last,
            fill=True,
            merge_village=merge_village,
            row_height=row_height,
        )
        sum_total = int(info["summary_total_row"])

        # Re-apply pending columns cleared after _detail_guards if needed
        for i, r in enumerate(rows):
            row = start + i
            if r.get("_pending_y"):
                det[f"Y{row}"] = None
            for col_letter in r["pending_columns"]:
                det[f"{col_letter.upper()}{row}"] = None

        # Restore remaining submitted total formulas on detail total row
        for col_letter, f_str in tpl_total_formulas.items():
            tcell = det[f"{col_letter}{total}"]
            if tcell.value in (None, ""):
                tcell.value = re.sub(
                    r"([A-Z]{1,2})6:\1\d+",
                    lambda m: f"{m.group(1)}6:{m.group(1)}{last}",
                    f_str,
                )

        # Fill summary submitted & audited unit rate columns from actual detail cells
        groups_map: dict[tuple[str, str], list[dict]] = {}
        for r in rows:
            groups_map.setdefault((r["village"], r["bp"]), []).append(r)

        def _unique_col_rate(members_list: list[dict], col_letter: str, src_letter: str | None, active_fn) -> float | None:
            active_rows = [m for m in members_list if active_fn(m)]
            if not active_rows:
                return None
            vals: set[float] = set()
            for m in active_rows:
                rr_idx = m["_row"]
                v = det[f"{col_letter}{rr_idx}"].value
                if v in (None, ""):
                    return None
                if isinstance(v, (int, float)):
                    vals.add(float(v))
                elif isinstance(v, str) and src_letter:
                    v_norm = v.replace(" ", "")
                    link_forms = {
                        f'=IF(OR(A{rr_idx}="",{src_letter}{rr_idx}=""),"",{src_letter}{rr_idx})',
                        f'=IF(A{rr_idx}="","",{src_letter}{rr_idx})',
                    }
                    if v_norm in link_forms:
                        sv = det[f"{src_letter}{rr_idx}"].value
                        if isinstance(sv, (int, float)):
                            vals.add(float(sv))
                        else:
                            return None
                    else:
                        return None
                else:
                    return None
            return next(iter(vals)) if len(vals) == 1 else None

        cur_village = ""
        for sr in range(start, sum_total):
            b_val = sm[f"B{sr}"].value
            if b_val not in (None, ""):
                cur_village = str(b_val).strip()
            c_val = str(sm[f"C{sr}"].value or "").strip()
            if not cur_village or not c_val:
                continue
            members = groups_map.get((cur_village, c_val), [])
            if not members:
                continue

            sub_land_std = _unique_col_rate(
                members, "J", None,
                lambda m: any(m["areas"]) or m["land_std"] is not None or m["land_amt"] is not None,
            )
            aud_land_std = _unique_col_rate(
                members, "W", "J",
                lambda m: any(m["areas"]) or m["land_std"] is not None or m["land_amt"] is not None,
            )
            sub_res_std = _unique_col_rate(
                members, "M", None,
                lambda m: (m["res_area"] or 0) > 0 or m["res_std"] is not None or (m["res_amt"] or 0) != 0,
            )
            aud_res_std = _unique_col_rate(
                members, "Z", "M",
                lambda m: (m["res_area"] or 0) > 0 or m["res_std"] is not None or (m["res_amt"] or 0) != 0,
            )
            sub_crop_std = _unique_col_rate(
                members, "AF", None,
                lambda m: (m["crop_area"] or 0) > 0 or m["crop_std"] is not None or (m["crop_amt"] or 0) != 0,
            )
            aud_crop_std = _unique_col_rate(
                members, "AN", "AF",
                lambda m: (m["crop_area"] or 0) > 0 or m["crop_std"] is not None or (m["crop_amt"] or 0) != 0,
            )
            if sub_land_std is not None:
                sm[f"E{sr}"] = sub_land_std
            if aud_land_std is not None:
                sm[f"L{sr}"] = aud_land_std
            if sub_res_std is not None:
                sm[f"H{sr}"] = sub_res_std
            if aud_res_std is not None:
                sm[f"O{sr}"] = aud_res_std
            if sub_crop_std is not None:
                sm[f"Y{sr}"] = sub_crop_std
            if aud_crop_std is not None:
                sm[f"AB{sr}"] = aud_crop_std

        # Titles & oddHeaders (print area from A2 -> header printed once)
        det_title = f"{prefix}{table_cat}审核明细表"
        sum_title = f"{prefix}{table_cat}审核汇总表"
        _set_sheet_header(det, det_title, hdr_font, hdr_size)
        _set_sheet_header(sm, sum_title, hdr_font, hdr_size)

        # Symmetric column visibility
        has_note = any(r["note"] for r in rows)
        for k, col in enumerate(CLASS_COLS):
            hide = not any(r["areas"][k] for r in rows)
            det.column_dimensions[col].hidden = hide
            det.column_dimensions[CLASS_COLS_AUDIT[k]].hidden = hide
        for col in ("AH", "AI", "AJ", "AP", "AQ", "AR"):
            det.column_dimensions[col].hidden = not has_pond
        for col in ("AU", "AV", "AW", "AX", "AY", "AZ", "BA", "BB", "BC", "BD", "BE", "BF", "BG"):
            det.column_dimensions[col].hidden = not has_tree
        det.column_dimensions["BK"].hidden = not has_note
        if has_note:
            _ensure_col_width(det, "BK", 22)
        for col in ("BL", "BM", "BN", "BO", "BP"):
            det.column_dimensions[col].hidden = True

        for col in ("R", "S", "T", "U", "V", "W"):
            sm.column_dimensions[col].hidden = not has_tree
        for col in ("X", "Y", "Z", "AA", "AB", "AC"):
            sm.column_dimensions[col].hidden = not has_crop_section

        # Enforce number formats, column widths, uniform body font, print areas
        for col in LAND_DET_MONEY:
            _ensure_col_width(det, col, 13)
            for rr in range(start, total + 1):
                det[f"{col}{rr}"].number_format = "0.00"
        for col in LAND_DET_AREA:
            _ensure_col_width(det, col, 11)
            for rr in range(start, total + 1):
                det[f"{col}{rr}"].number_format = "0.0000"
        for rr in range(start, total + 1):
            for cc in range(1, 64):
                _set_cell_font(det.cell(rr, cc), hdr_font, body_size)

        for col in LAND_SUM_MONEY:
            _ensure_col_width(sm, col, 13)
            for rr in range(start, sum_total + 1):
                sm[f"{col}{rr}"].number_format = "0.00"
        for col in LAND_SUM_AREA:
            _ensure_col_width(sm, col, 11)
            for rr in range(start, sum_total + 1):
                sm[f"{col}{rr}"].number_format = "0.0000"
        for rr in range(start, sum_total + 1):
            for cc in range(1, 33):
                _set_cell_font(sm.cell(rr, cc), hdr_font, body_size)

        last_det_col = "BK" if has_note else "BJ"
        areas = [
            f"'{land_summary.DETAIL}'!$A$2:$AC${total}",
            f"'{land_summary.DETAIL}'!$AD$2:$AT${total}",
            f"'{land_summary.DETAIL}'!$AU$2:${last_det_col}${total}" if has_tree else f"'{land_summary.DETAIL}'!$BH$2:${last_det_col}${total}",
        ]
        det.print_area = ",".join(areas)
        det.print_title_rows = "2:5"
        det.print_title_cols = "A:B"
        sm.print_area = f"'{land_summary.SUMMARY}'!$A$2:$AF${sum_total}"
        sm.print_title_rows = "2:5"
        det.sheet_view.showZeros = False
        sm.sheet_view.showZeros = False
        det.sheet_view.view = "pageBreakPreview"
        sm.sheet_view.view = "pageBreakPreview"
        wb.active = wb.sheetnames.index(sm.title)
        for ws in wb.worksheets:
            ws.sheet_view.tabSelected = ws.title == sm.title

        output.parent.mkdir(parents=True, exist_ok=True)
        wb.properties.creator = ""
        wb.properties.lastModifiedBy = ""
        wb.properties.company = None
        wb.save(output)
    finally:
        wb.close()

    return {
        "output": str(output),
        "kind": "land",
        "detail_rows": n,
        "detail_total_row": total,
        "summary_total_row": sum_total,
        "has_tree": has_tree,
        "has_pond": has_pond,
        "has_land_crop": has_land_crop,
        "warnings": warnings,
    }


def _build_building(
    spec: dict,
    output: Path,
    profile: dict,
    template_path: Path | None,
) -> dict:
    raw_rows = spec.get("rows") or []
    if not raw_rows:
        raise ValueError("Building audit spec requires at least one row in spec['rows']")

    sum_cfg = profile.get("summary_table", {})
    hdr_font = str(sum_cfg.get("header_font_name", "宋体"))
    hdr_size = float(sum_cfg.get("header_font_size_pt", 22))
    body_size = float(sum_cfg.get("body_font_size_pt", 12))
    direct_print = bool(spec.get("direct_print", True))
    prefix, table_cat = _resolve_prefix_and_cat(spec, profile, default_cat="地上构建物补偿")
    default_village = str(spec.get("village") or "").strip()

    rows: list[dict] = []
    warnings: list[str] = []
    for idx, raw in enumerate(raw_rows, 1):
        pid = str(raw.get("id") or "").strip()
        name = str(raw.get("name") or "").strip()
        item = str(raw.get("item") or "").strip()
        if not pid or not item:
            raise ValueError(f"Building row {idx} requires 'id' and 'item'")
        qty = _num(raw.get("qty"))
        std = _num(raw.get("std"))
        amt = _num(raw.get("amt"))
        if amt is None and qty is not None and std is not None:
            amt = float((Decimal(str(qty)) * Decimal(str(std))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
            warnings.append(f"构建物 row {idx} ({pid}) 缺少原始 amt，已按 qty*std (ROUND_HALF_UP) 推算 {amt:.2f}")
        audit_qty = _num(raw["audit_qty"]) if "audit_qty" in raw else None
        audit_std = _num(raw["audit_std"]) if "audit_std" in raw else None
        audit_amt = _num(raw["audit_amt"]) if "audit_amt" in raw else None
        if audit_amt is not None and (audit_qty is not None or audit_std is not None):
            raise ValueError(f"Building row {idx} ({pid}) cannot specify both audit_amt and audit_qty/audit_std")
        rows.append({
            "id": pid,
            "name": name,
            "village": str(raw.get("village") or default_village).strip(),
            "item": item,
            "project": str(raw.get("project") or "").strip(),
            "height": raw.get("height"),
            "size": raw.get("size"),
            "unit": str(raw.get("unit") or "").strip(),
            "qty": qty,
            "std": std,
            "amt": amt,
            "audit_qty": audit_qty,
            "audit_std": audit_std,
            "audit_amt": audit_amt,
            "pending_amt": bool(raw.get("pending_amt", False)),
            "note": (str(raw["note"]).strip() if raw.get("note") else None),
        })

    tpl = template_path or (ROOT_DIR / "templates" / "房屋构建筑物.xlsx")
    wb = load_workbook(tpl)
    try:
        if direct_print:
            for sname in [s for s in wb.sheetnames if s.startswith("打印_")]:
                wb.remove(wb[sname])
        det = wb["补偿审核明细表"]
        sm = wb["补偿审核汇总表"]
        det_name = spec.get("detail_sheet_name") or f"{prefix}{table_cat}审核明细表"
        sum_name = spec.get("summary_sheet_name") or f"{prefix}{table_cat}审核汇总表"
        det.title = det_name
        sm.title = sum_name

        start = 4
        n = len(rows)
        det_tot = start + n
        det_tpl_tot = next(
            r for r in range(start, det.max_row + 1)
            if str(det[f"A{r}"].value or "").strip() == "合计"
        )
        det_styles = {c: copy(det.cell(start, c)._style) for c in range(1, 17)}
        det_tot_styles = {c: copy(det.cell(det_tpl_tot, c)._style) for c in range(1, 17)}
        det_height = max(35.0, det.row_dimensions[start].height or 35.0)
        det_tot_height = max(35.0, det.row_dimensions[det_tpl_tot].height or 35.0)

        if n > 3:
            det.insert_rows(det_tpl_tot, n - 3)
        elif n < 3:
            det.delete_rows(start + n, 3 - n)

        for i, r in enumerate(rows):
            row = start + i
            det.row_dimensions[row].height = det_height
            for c in range(1, 17):
                cell = det.cell(row, c)
                cell._style = copy(det_styles[c])
                cell.value = None
            det[f"A{row}"] = i + 1
            det[f"B{row}"] = r["id"]
            det[f"C{row}"] = r["name"]
            det[f"D{row}"] = r["item"]
            det[f"E{row}"] = r["project"]
            det[f"F{row}"] = r["height"]
            det[f"G{row}"] = r["size"]
            det[f"H{row}"] = r["unit"]
            det[f"I{row}"] = r["qty"]
            det[f"J{row}"] = r["std"]
            det[f"K{row}"] = r["amt"]
            det[f"P{row}"] = r["note"]

            if r["pending_amt"]:
                det[f"L{row}"] = None
                det[f"M{row}"] = None
                det[f"N{row}"] = None
            elif r["audit_amt"] is not None:
                det[f"L{row}"] = None
                det[f"M{row}"] = None
                det[f"N{row}"] = r["audit_amt"]
            elif r["qty"] is not None and r["std"] is not None:
                det[f"L{row}"] = r["audit_qty"] if r["audit_qty"] is not None else f'=IF(B{row}="","",I{row})'
                det[f"M{row}"] = r["audit_std"] if r["audit_std"] is not None else f'=IF(B{row}="","",J{row})'
                det[f"N{row}"] = f'=IF(B{row}="","",ROUND(L{row}*M{row},2))'
            else:
                # Lump-sum item without qty * std
                det[f"N{row}"] = f'=IF(B{row}="","",K{row})'
            det[f"O{row}"] = f'=IF(OR(B{row}="",N{row}=""),"",ROUND(N{row}-K{row},2))'

        det.row_dimensions[det_tot].height = det_tot_height
        for c in range(1, 17):
            cell = det.cell(det_tot, c)
            cell._style = copy(det_tot_styles[c])
            cell.value = None
        det[f"A{det_tot}"] = "合计"
        for col in ("K", "N", "O"):
            guard = "" if col == "K" else f',COUNTIFS(B{start}:B{det_tot - 1},"<>",{col}{start}:{col}{det_tot - 1},"")>0'
            det[f"{col}{det_tot}"] = (
                f'=IF(OR(COUNTA(B{start}:B{det_tot - 1})=0{guard}),"",SUM({col}{start}:{col}{det_tot - 1}))'
            )

        # Summary rows: explicit summary_rows, or 1:1 row mapping with blank guard
        sum_rows_spec = spec.get("summary_rows")
        if sum_rows_spec is None:
            sum_rows_spec = [
                {
                    "village": r["village"],
                    "name": r["name"],
                    "item": r["item"],
                    "submitted": r["amt"],
                    "audited": f'=IF(\'{det_name}\'!N{start + i}="","",\'{det_name}\'!N{start + i})',
                    "note": r["note"],
                }
                for i, r in enumerate(rows)
            ]
        m = len(sum_rows_spec)
        if m == 0:
            raise ValueError("Building summary requires at least one row")
        sum_tot = start + m
        sm_tpl_tot = next(
            r for r in range(start, sm.max_row + 1)
            if str(sm[f"A{r}"].value or "").strip() == "合计"
        )
        sm_styles = {c: copy(sm.cell(start, c)._style) for c in range(1, 9)}
        sm_tot_styles = {c: copy(sm.cell(sm_tpl_tot, c)._style) for c in range(1, 9)}
        sm_height = max(28.0, sm.row_dimensions[start].height or 28.0)
        sm_tot_height = max(28.0, sm.row_dimensions[sm_tpl_tot].height or 28.0)

        if m > 3:
            sm.insert_rows(sm_tpl_tot, m - 3)
        elif m < 3:
            sm.delete_rows(start + m, 3 - m)

        for i, sr in enumerate(sum_rows_spec):
            row = start + i
            sm.row_dimensions[row].height = sm_height
            for c in range(1, 9):
                cell = sm.cell(row, c)
                cell._style = copy(sm_styles[c])
                cell.value = None
            sm[f"A{row}"] = i + 1
            sm[f"B{row}"] = sr.get("village") or default_village
            sm[f"C{row}"] = sr.get("name", "")
            sm[f"D{row}"] = sr.get("item", "")
            sm[f"E{row}"] = sr.get("submitted")
            sm[f"F{row}"] = sr.get("audited")
            sm[f"G{row}"] = f'=IF(OR(E{row}="",F{row}=""),"",ROUND(F{row}-E{row},2))'
            sm[f"H{row}"] = sr.get("note")

        sm.row_dimensions[sum_tot].height = sm_tot_height
        for c in range(1, 9):
            cell = sm.cell(sum_tot, c)
            cell._style = copy(sm_tot_styles[c])
            cell.value = None
        sm[f"A{sum_tot}"] = "合计"
        for col in ("E", "F", "G"):
            guard = "" if col == "E" else f',COUNTIFS(A{start}:A{sum_tot - 1},"<>",{col}{start}:{col}{sum_tot - 1},"")>0'
            sm[f"{col}{sum_tot}"] = (
                f'=IF(OR(COUNTA(A{start}:A{sum_tot - 1})=0{guard}),"",SUM({col}{start}:{col}{sum_tot - 1}))'
            )

        # No double title: detail uses oddHeader + A2; summary uses A1 + A1 without oddHeader
        _set_sheet_header(det, det_name, hdr_font, hdr_size)
        _set_summary_a1_only(sm, sum_name, hdr_font, hdr_size)

        for col in ("K", "N", "O"):
            _ensure_col_width(det, col, 13)
            for rr in range(start, det_tot + 1):
                det[f"{col}{rr}"].number_format = "0.00"
        for rr in range(start, det_tot + 1):
            for cc in range(1, 17):
                _set_cell_font(det.cell(rr, cc), hdr_font, body_size)
        for col in ("E", "F", "G"):
            _ensure_col_width(sm, col, 13)
            for rr in range(start, sum_tot + 1):
                sm[f"{col}{rr}"].number_format = "0.00"
        for rr in range(start, sum_tot + 1):
            for cc in range(1, 9):
                _set_cell_font(sm.cell(rr, cc), hdr_font, body_size)

        _ensure_thin_borders(det, 2, det_tot, 1, 16)
        _ensure_thin_borders(sm, 2, sum_tot, 1, 8)
        det.print_area = f"'{det_name}'!$A$2:$P${det_tot}"
        det.print_title_rows = "2:3"
        sm.print_area = f"'{sum_name}'!$A$1:$H${sum_tot}"
        sm.print_title_rows = None
        det.sheet_view.showZeros = False
        sm.sheet_view.showZeros = False
        det.sheet_view.view = "pageBreakPreview"
        sm.sheet_view.view = "pageBreakPreview"
        wb.active = wb.sheetnames.index(sm.title)
        for ws in wb.worksheets:
            ws.sheet_view.tabSelected = ws.title == sm.title

        output.parent.mkdir(parents=True, exist_ok=True)
        wb.properties.creator = ""
        wb.properties.lastModifiedBy = ""
        wb.properties.company = None
        wb.save(output)
    finally:
        wb.close()

    return {
        "output": str(output),
        "kind": "building",
        "detail_rows": n,
        "detail_total_row": det_tot,
        "summary_total_row": sum_tot,
        "warnings": warnings,
    }


def _build_grave(
    spec: dict,
    output: Path,
    profile: dict,
    template_path: Path | None,
) -> dict:
    raw_rows = spec.get("rows") or []
    if not raw_rows:
        raise ValueError("Grave audit spec requires at least one row in spec['rows']")

    sum_cfg = profile.get("summary_table", {})
    hdr_font = str(sum_cfg.get("header_font_name", "宋体"))
    hdr_size = float(sum_cfg.get("header_font_size_pt", 22))
    body_size = float(sum_cfg.get("body_font_size_pt", 12))
    direct_print = bool(spec.get("direct_print", True))
    prefix, table_cat = _resolve_prefix_and_cat(spec, profile, default_cat="坟墓迁移补偿")
    default_village = str(spec.get("village") or "").strip()

    rows: list[dict] = []
    villages: list[str] = []
    for idx, raw in enumerate(raw_rows, 1):
        grave_id = str(raw.get("grave_id") or raw.get("id") or "").strip()
        if not grave_id:
            raise ValueError(f"Grave row {idx} requires 'grave_id' or 'id'")
        village = str(raw.get("village") or default_village).strip()
        if not village:
            raise ValueError(f"Grave row {grave_id} requires 'village' or spec['village']")
        if village not in villages:
            villages.append(village)
        rows.append({
            "grave_id": grave_id,
            "land_id": str(raw.get("land_id") or "").strip(),
            "name": str(raw.get("name") or "").strip(),
            "collective": str(raw.get("collective") or village).strip(),
            "place": str(raw.get("place") or "").strip(),
            "grave_type": str(raw.get("grave_type") or raw.get("spec") or "").strip(),
            "qty": _num(raw.get("qty")),
            "std": _num(raw.get("std")),
            "amt": _num(raw.get("amt")),
            "village": village,
            "audit_qty": _num(raw["audit_qty"]) if "audit_qty" in raw else None,
            "audit_std": _num(raw["audit_std"]) if "audit_std" in raw else None,
            "pending_amt": bool(raw.get("pending_amt", False)),
        })

    tpl = template_path or (ROOT_DIR / "templates" / "坟墓迁移.xlsx")
    wb = load_workbook(tpl)
    try:
        if direct_print:
            for sname in [s for s in wb.sheetnames if s.startswith("打印_")]:
                wb.remove(wb[sname])
        det = wb["坟墓审核明细表"]
        sm = wb["坟墓审核汇总表"]

        # Keep template row 2 hidden so template indices (row 3 header, row 4.. data) remain intact
        det.row_dimensions[2].hidden = True
        det_start = 4
        n = len(rows)
        det_last = det_start + n - 1
        det_tot = det_last + 1
        det_tpl_tot = next(
            r for r in range(det_start, det.max_row + 1)
            if str(det[f"A{r}"].value or "").strip() == "合计"
        )
        det_styles = {c: copy(det.cell(det_start, c)._style) for c in range(1, 15)}
        det_tot_styles = {c: copy(det.cell(det_tpl_tot, c)._style) for c in range(1, 15)}
        det_height = max(26.0, det.row_dimensions[det_start].height or 26.0)
        det_tot_height = max(26.0, det.row_dimensions[det_tpl_tot].height or 26.0)

        if n > 3:
            det.insert_rows(det_tpl_tot, n - 3)
        elif n < 3:
            det.delete_rows(det_start + n, 3 - n)

        for i, r in enumerate(rows):
            row = det_start + i
            det.row_dimensions[row].height = det_height
            for c in range(1, 15):
                cell = det.cell(row, c)
                cell._style = copy(det_styles[c])
                cell.value = None
            det[f"A{row}"] = r["grave_id"]
            det[f"B{row}"] = r["land_id"]
            det[f"C{row}"] = r["name"]
            det[f"D{row}"] = r["collective"]
            det[f"E{row}"] = r["place"]
            det[f"F{row}"] = r["grave_type"]
            det[f"G{row}"] = r["qty"]
            det[f"H{row}"] = r["std"]
            det[f"I{row}"] = r["amt"]
            det[f"N{row}"] = r["village"]
            if r["pending_amt"]:
                det[f"J{row}"] = None
                det[f"K{row}"] = None
            else:
                det[f"J{row}"] = r["audit_qty"] if r["audit_qty"] is not None else f'=IF(A{row}="","",G{row})'
                det[f"K{row}"] = r["audit_std"] if r["audit_std"] is not None else f'=IF(A{row}="","",H{row})'
            det[f"L{row}"] = f'=IF(OR(A{row}="",J{row}="",K{row}=""),"",ROUND(J{row}*K{row},2))'
            det[f"M{row}"] = f'=IF(OR(A{row}="",L{row}=""),"",ROUND(L{row}-I{row},2))'

        det.row_dimensions[det_tot].height = det_tot_height
        for c in range(1, 15):
            cell = det.cell(det_tot, c)
            cell._style = copy(det_tot_styles[c])
            cell.value = None
        det[f"A{det_tot}"] = "合计"
        for col in ("G", "I", "J", "L", "M"):
            guard = "" if col in {"G", "I"} else f',COUNTIFS(A{det_start}:A{det_last},"<>",{col}{det_start}:{col}{det_last},"")>0'
            det[f"{col}{det_tot}"] = (
                f'=IF(OR(COUNTA(A{det_start}:A{det_last})=0{guard}),"",SUM({col}{det_start}:{col}{det_last}))'
            )

        # Summary rows (template slots 3..5, expand if > 3 villages)
        sm_start = 3
        v_count = len(villages)
        slots = max(3, v_count)
        sum_tot = sm_start + slots
        sm_tpl_tot = next(
            r for r in range(sm_start, sm.max_row + 1)
            if str(sm[f"A{r}"].value or "").strip() == "合计"
        )
        sm_styles = {c: copy(sm.cell(sm_start, c)._style) for c in range(1, 9)}
        sm_tot_styles = {c: copy(sm.cell(sm_tpl_tot, c)._style) for c in range(1, 9)}
        sm_height = max(26.0, sm.row_dimensions[sm_start].height or 26.0)
        for rng in list(sm.merged_cells.ranges):
            if rng.min_row >= sm_tpl_tot:
                sm.unmerge_cells(str(rng))
        if slots > 3:
            sm.insert_rows(sm_tpl_tot, slots - 3)

        for idx_v in range(slots):
            row = sm_start + idx_v
            sm.row_dimensions[row].height = sm_height
            for c in range(1, 9):
                cell = sm.cell(row, c)
                cell._style = copy(sm_styles[c])
                cell.value = None
            sm[f"A{row}"] = idx_v + 1
            if idx_v < v_count:
                sm.row_dimensions[row].hidden = False
                sm[f"B{row}"] = villages[idx_v]
                for col, src_col in (("C", "G"), ("D", "I")):
                    sm[f"{col}{row}"] = (
                        f'=IF($B{row}="","",SUMIFS(\'坟墓审核明细表\'!{src_col}${det_start}:{src_col}${det_last},'
                        f'\'坟墓审核明细表\'!$N${det_start}:$N${det_last},$B{row}))'
                    )
                for col, src_col in (("E", "J"), ("F", "L"), ("G", "M")):
                    sm[f"{col}{row}"] = (
                        f'=IF(OR($B{row}="",COUNTIFS(\'坟墓审核明细表\'!$N${det_start}:$N${det_last},$B{row},'
                        f'\'坟墓审核明细表\'!$A${det_start}:$A${det_last},"<>",'
                        f'\'坟墓审核明细表\'!{src_col}${det_start}:{src_col}${det_last},"")>0),"",'
                        f'SUMIFS(\'坟墓审核明细表\'!{src_col}${det_start}:{src_col}${det_last},'
                        f'\'坟墓审核明细表\'!$N${det_start}:$N${det_last},$B{row}))'
                    )
            else:
                sm.row_dimensions[row].hidden = True

        sm.row_dimensions[sum_tot].height = sm_height
        for c in range(1, 9):
            cell = sm.cell(sum_tot, c)
            cell._style = copy(sm_tot_styles[c])
            cell.value = None
        sm[f"A{sum_tot}"] = "合计"
        sm.merge_cells(start_row=sum_tot, start_column=1, end_row=sum_tot, end_column=2)
        for col in ("C", "D", "E", "F", "G"):
            guard = "" if col in {"C", "D"} else f',COUNTIFS($B${sm_start}:$B${sum_tot - 1},"<>",{col}{sm_start}:{col}{sum_tot - 1},"")>0'
            sm[f"{col}{sum_tot}"] = (
                f'=IF(OR(COUNTA($B${sm_start}:$B${sum_tot - 1})=0{guard}),"",SUM({col}{sm_start}:{col}{sum_tot - 1}))'
            )

        det_title = f"{prefix}{table_cat}审核明细表"
        sum_title = f"{prefix}{table_cat}审核汇总表"
        _set_sheet_header(det, det_title, hdr_font, hdr_size)
        _set_summary_a1_only(sm, sum_title, hdr_font, hdr_size)

        for col in ("G", "J"):
            for rr in range(det_start, det_tot + 1):
                det[f"{col}{rr}"].number_format = "0"
        for col in ("I", "L", "M"):
            _ensure_col_width(det, col, 13)
            for rr in range(det_start, det_tot + 1):
                det[f"{col}{rr}"].number_format = "0.00"
        for rr in range(det_start, det_tot + 1):
            for cc in range(1, 15):
                _set_cell_font(det.cell(rr, cc), hdr_font, body_size)

        for col in ("C", "E"):
            for rr in range(sm_start, sum_tot + 1):
                sm[f"{col}{rr}"].number_format = "0"
        for col in ("D", "F", "G"):
            _ensure_col_width(sm, col, 13)
            for rr in range(sm_start, sum_tot + 1):
                sm[f"{col}{rr}"].number_format = "0.00"
        for rr in range(sm_start, sum_tot + 1):
            for cc in range(1, 9):
                _set_cell_font(sm.cell(rr, cc), hdr_font, body_size)

        _ensure_thin_borders(det, 3, det_tot, 1, 14)
        _ensure_thin_borders(sm, 2, sum_tot, 1, 8)
        det.print_area = f"'坟墓审核明细表'!$A$2:$N${det_tot}"
        det.print_title_rows = "3:3"
        sm.print_area = f"'坟墓审核汇总表'!$A$1:$H${sum_tot}"
        sm.print_title_rows = None
        det.sheet_view.showZeros = False
        sm.sheet_view.showZeros = False
        det.sheet_view.view = "pageBreakPreview"
        sm.sheet_view.view = "pageBreakPreview"
        wb.active = wb.sheetnames.index(sm.title)
        for ws in wb.worksheets:
            ws.sheet_view.tabSelected = ws.title == sm.title

        output.parent.mkdir(parents=True, exist_ok=True)
        wb.properties.creator = ""
        wb.properties.lastModifiedBy = ""
        wb.properties.company = None
        wb.save(output)
    finally:
        wb.close()

    return {
        "output": str(output),
        "kind": "grave",
        "detail_rows": n,
        "villages": villages,
        "detail_total_row": det_tot,
        "summary_total_row": sum_tot,
    }


def build_audit_table(
    spec: dict,
    output_path: str | Path,
    profile_path: str | Path | None = None,
    template_path: str | Path | None = None,
    recalc: str | None = None,
    force: bool = False,
) -> dict:
    output = Path(output_path).resolve()
    if output.exists() and not force:
        raise FileExistsError(f"Output already exists (use --force to overwrite): {output}")
    profile = load_profile(profile_path)
    tpl = Path(template_path).resolve() if template_path else None
    kind = _infer_land_kind(spec)
    if kind == "land":
        res = _build_land(spec, output, profile, tpl)
    elif kind == "building":
        res = _build_building(spec, output, profile, tpl)
    else:
        res = _build_grave(spec, output, profile, tpl)

    strip_xlsx_metadata(output)
    if recalc:
        _recalc_workbook(output, recalc)
        strip_xlsx_metadata(output)
    res["recalc"] = recalc or "none"
    return res


def _read_crop_map(detail_path: Path | None) -> dict[tuple[str, float], str]:
    if detail_path is None or not detail_path.is_file():
        return {}
    out: dict[tuple[str, float], str] = {}
    wb = load_workbook(detail_path, data_only=True)
    try:
        for ws in wb.worksheets:
            hdr, cols = None, {}
            for r in range(1, min(14, ws.max_row + 1)):
                for c in range(1, min(ws.max_column, 30) + 1):
                    val = ws.cell(r, c).value
                    if isinstance(val, str) and val.strip():
                        cols.setdefault(val.strip(), c)
                if hdr is None and any("地号" in k for k in cols):
                    hdr = r
            if hdr is None:
                continue
            c_id = next((c for k, c in cols.items() if "地号" in k), None)
            c_area = next((c for k, c in cols.items() if "征地面积" in k), None)
            c_crop = next((c for k, c in cols.items() if "农作物" in k), None)
            if not (c_id and c_area and c_crop):
                continue
            for r in range(hdr + 1, ws.max_row + 1):
                pid, area, crop = (ws.cell(r, c).value for c in (c_id, c_area, c_crop))
                a = _num(area)
                if pid and a is not None and crop:
                    out.setdefault((str(pid).strip(), round(a, 4)), str(crop).strip())
    finally:
        wb.close()
    return out


def _read_tree_specs(detail_path: Path | None) -> dict[tuple[str, str], str]:
    if detail_path is None or not detail_path.is_file():
        return {}
    out: dict[tuple[str, str], str] = {}
    wb = load_workbook(detail_path, data_only=True)
    try:
        for ws in wb.worksheets:
            hdr, cols = None, {}
            for r in range(1, min(14, ws.max_row + 1)):
                for c in range(1, min(ws.max_column, 30) + 1):
                    val = ws.cell(r, c).value
                    if isinstance(val, str) and val.strip():
                        cols.setdefault(val.strip(), c)
                if hdr is None and any("地号" in k for k in cols):
                    hdr = r
            if hdr is None:
                continue
            c_id = next((c for k, c in cols.items() if "地号" in k), None)
            c_name = next((c for k, c in cols.items() if "品" in k and "名" in k), None)
            c_spec = next((c for k, c in cols.items() if "规" in k and "格" in k), None)
            if not (c_id and c_name and c_spec):
                continue
            for r in range(hdr + 1, ws.max_row + 1):
                pid, name, sp = (ws.cell(r, c).value for c in (c_id, c_name, c_spec))
                if pid and name and sp:
                    out.setdefault((str(pid).strip(), str(name).strip()), str(sp).strip())
    finally:
        wb.close()
    return out


def extract_land_summary_spec(
    summary_path: str | Path,
    *,
    land_detail_path: str | Path | None = None,
    tree_detail_path: str | Path | None = None,
    batch: str | None = None,
    village_override: str | None = None,
    reserve_ratio: float | None = 0.15,
) -> dict:
    """Read a submitted land summary Excel workbook into a build_audit_table JSON spec."""
    sp = Path(summary_path).resolve()
    crop_map = _read_crop_map(Path(land_detail_path).resolve()) if land_detail_path else {}
    tree_map = _read_tree_specs(Path(tree_detail_path).resolve()) if tree_detail_path else {}

    wb_v = load_workbook(sp, data_only=True)
    wb_f = load_workbook(sp, data_only=False)
    extraction_warnings: list[str] = []
    try:
        ws_v = wb_v.worksheets[0]
        ws_f = wb_f.worksheets[0]
        hdr = None
        for r in range(1, min(15, ws_v.max_row + 1)):
            v = ws_v.cell(r, 1).value or ws_f.cell(r, 1).value
            if v and "地号" in str(v):
                hdr = r
                break
        if hdr is None:
            raise ValueError(f"{sp.name}: header row containing '地号' not found")

        merged_hdr_end = hdr
        for rng in ws_f.merged_cells.ranges:
            if rng.min_col <= 1 <= rng.max_col and rng.min_row <= hdr <= rng.max_row:
                merged_hdr_end = max(merged_hdr_end, rng.max_row)
        data_start = merged_hdr_end + 1

        total_row = None
        for r in range(data_start, ws_v.max_row + 1):
            if any(
                isinstance(val, str) and val.strip() == "合计"
                for c in range(1, min(ws_v.max_column, 35) + 1)
                for val in (ws_v.cell(r, c).value, ws_f.cell(r, c).value)
            ):
                total_row = r
                break
        if total_row is None:
            raise ValueError(f"{sp.name}: '合计' row not found")

        head_text = " ".join(str(ws_v.cell(r, c).value or ws_f.cell(r, c).value or "") for r in range(1, hdr) for c in range(1, 8))
        mv = re.search(
            r"村[（(]居[)）]委会[：:\s]*([\u4e00-\u9fa5]{1,10}?村(?:民)?委(?:员)?会|[\u4e00-\u9fa5]{1,10}?村)",
            head_text,
        )
        if mv:
            raw_v = mv.group(1)
            village_hint = raw_v if "委" in raw_v else (raw_v + "委会")
        else:
            mv2 = re.search(r"([\u4e00-\u9fa5]{1,8}?村)(?:民)?委(?:员)?会", head_text)
            village_hint = (mv2.group(1) + "委会") if mv2 else ""

        merged_col_b: dict[int, int] = {}
        for rng in ws_f.merged_cells.ranges:
            if rng.min_col <= 2 <= rng.max_col:
                for rr in range(rng.min_row, rng.max_row + 1):
                    merged_col_b[rr] = rng.min_row

        rows: list[dict] = []
        cur_village = ""
        prev_id, prev_name, prev_bp = "", "", CLASS_NAMES[0]
        subheader_kws = ("合计面积", "农用地", "补偿标准", "征地面积", "补偿金额", "青苗补偿", "标准")
        seen_data_row = False
        for r in range(data_start, total_row):
            gv = lambda col: ws_v[f"{col}{r}"].value  # noqa: E731
            gf = lambda col: ws_f[f"{col}{r}"].value  # noqa: E731
            a_val = str(gv("A") or gf("A") or "").strip()
            b_val = str(gv("B") or gf("B") or "").strip()
            if not seen_data_row and not a_val:
                hdr_probe = " ".join(str(ws_v.cell(r, cc).value or ws_f.cell(r, cc).value or "") for cc in range(3, 15))
                if any(kw in hdr_probe for kw in subheader_kws):
                    continue
            has_any_b_ac = any(
                (ws_v.cell(r, cc).value not in (None, "")) or (ws_f.cell(r, cc).value not in (None, ""))
                for cc in range(2, 30)
            )
            if a_val and not has_any_b_ac:
                cur_village = a_val
                continue
            has_any_c_ac = any(
                (ws_v.cell(r, cc).value not in (None, "")) or (ws_f.cell(r, cc).value not in (None, ""))
                for cc in range(3, 30)
            )
            if not a_val and not b_val and not has_any_c_ac:
                continue
            seen_data_row = True

            uncached_cols = [
                get_column_letter(cc)
                for cc in range(3, 30)
                if isinstance(ws_f.cell(r, cc).value, str)
                and str(ws_f.cell(r, cc).value).startswith("=")
                and ws_v.cell(r, cc).value is None
            ]
            if uncached_cols:
                extraction_warnings.append(f"第{r}行公式缺少缓存值({','.join(uncached_cols[:5])})，提取结果可能不完整")

            c_val = gv("C")
            areas = [float(_num(gv(c)) or 0.0) for c in CLASS_COLS]
            same_parcel = (not a_val) or (a_val == prev_id)
            pid = a_val or prev_id
            if not pid:
                extraction_warnings.append(f"第{r}行缺少地号(A列)但含业务数据，已跳过并需人工核查")
                continue
            prev_id = pid
            if b_val:
                pname = b_val
            elif same_parcel or (r in merged_col_b and merged_col_b[r] < r):
                pname = prev_name
            else:
                pname = ""
                extraction_warnings.append(f"第{r}行 地号 {pid} 缺少权利人姓名(B列)，已留空")
            if pname:
                prev_name = pname

            nz = [i for i, val in enumerate(areas) if abs(val) > 0]
            if len(nz) > 1:
                extraction_warnings.append(
                    f"第{r}行 地号 {pid} 同时包含多种地类({[CLASS_NAMES[i] for i in nz]})，生成前需按地类拆行"
                )
            bp = CLASS_NAMES[nz[0]] if nz else prev_bp
            prev_bp = bp

            area_tot = _num(c_val)
            if area_tot is not None and abs(area_tot - sum(areas)) > 1e-6:
                extraction_warnings.append(
                    f"第{r}行 地号 {pid} 送审总面积({area_tot})与分地类面积之和({sum(areas):.4f})不一致"
                )

            crop_area = _num(gv("P"))
            tree_name = str(gv("X")).strip() if gv("X") else None
            tree_spec = str(gv("Y")).strip() if gv("Y") else None
            if tree_name and not tree_spec:
                tree_spec = tree_map.get((pid, tree_name))

            land_amt = _num(gv("K"))
            res_amt = _num(gv("N"))
            crop_amt = _num(gv("R"))
            pond_amt = _num(gv("U"))
            tree_amt = _num(gv("AB"))
            sub_land_sub = _num(gv("O"))
            sub_crop_sub = _num(gv("V"))
            sub_total = _num(gv("AC"))

            if sub_land_sub is not None and abs(sub_land_sub - ((land_amt or 0.0) + (res_amt or 0.0))) > 0.005:
                extraction_warnings.append(f"第{r}行 地号 {pid} O列土地留用地小计({sub_land_sub})与K+N不一致")
            if sub_crop_sub is not None and abs(sub_crop_sub - ((crop_amt or 0.0) + (pond_amt or 0.0))) > 0.005:
                extraction_warnings.append(f"第{r}行 地号 {pid} V列青苗鱼塘小计({sub_crop_sub})与R+U不一致")
            comp_sum = sum((x or 0.0) for x in (land_amt, res_amt, crop_amt, pond_amt, tree_amt))
            if sub_total is not None and abs(sub_total - comp_sum) > 0.005:
                extraction_warnings.append(f"第{r}行 地号 {pid} AC列送审总额({sub_total})与各分项合计({comp_sum:.2f})不一致")

            row_obj: dict = {
                "id": pid,
                "name": pname,
                "category": bp,
                "areas": dict(zip(CLASS_NAMES, areas)),
                "area_total": area_tot if area_tot is not None else sum(areas),
                "land_std": _num(gv("J")),
                "land_amt": land_amt,
                "res_area": _num(gv("L")),
                "res_std": _num(gv("M")),
                "res_amt": res_amt,
                "crop_area": crop_area,
                "crop_type": crop_map.get((pid, round(area_tot or 0.0, 4))) if crop_area else None,
                "crop_std": _num(gv("Q")),
                "crop_amt": crop_amt,
                "pond_area": _num(gv("S")),
                "pond_std": _num(gv("T")),
                "pond_amt": pond_amt,
                "tree_area": _num(gv("W")),
                "tree_name": tree_name,
                "tree_spec": tree_spec,
                "tree_std": _num(gv("Z")),
                "tree_qty": _num(gv("AA")),
                "tree_amt": tree_amt,
                "submitted_land_subtotal": sub_land_sub,
                "submitted_crop_subtotal": sub_crop_sub,
                "submitted_total": sub_total,
                "note": str(gv("AD")).strip() if gv("AD") else None,
            }
            if cur_village and not village_hint and not village_override:
                row_obj["village"] = cur_village
            rows.append(row_obj)
    finally:
        wb_v.close()
        wb_f.close()

    has_crop = any((r["crop_amt"] or 0) or (r["crop_std"] or 0) for r in rows)
    has_pond = any((r["pond_area"] or 0) or (r["pond_amt"] or 0) for r in rows)
    has_tree = any((r["tree_amt"] or 0) or (r["tree_area"] or 0) or (r["tree_qty"] or 0) for r in rows)
    cats = ["land"]
    if has_crop:
        cats.append("crop")
    if has_pond:
        cats.append("pond")
    if has_tree:
        cats.append("tree")

    spec: dict = {
        "kind": "land",
        "categories": cats,
        "rows": rows,
    }
    if batch:
        spec["batch"] = batch.strip()
    village = village_override or village_hint or cur_village
    if village:
        spec["village"] = village
    if reserve_ratio is not None:
        spec["reserve_ratio"] = reserve_ratio
    if extraction_warnings:
        spec["extraction_warnings"] = extraction_warnings
    return spec


def main(argv=None) -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", help="JSON spec describing the compensation audit table")
    parser.add_argument("--output", help="Output .xlsx path")
    parser.add_argument("--profile", help="Optional project_profile.json path")
    parser.add_argument("--template", help="Optional override Excel template path")
    parser.add_argument("--recalc", choices=["wps", "excel"], help="Recalculate formula cache via COM")
    parser.add_argument("--force", action="store_true", help="Overwrite existing output file")

    parser.add_argument("--extract-land-summary", help="Read a submitted land summary .xlsx into a JSON spec")
    parser.add_argument("--out-spec", help="Output JSON path when using --extract-land-summary")
    parser.add_argument("--land-detail", help="Optional submitted land detail .xlsx for crop types")
    parser.add_argument("--tree-detail", help="Optional submitted tree detail .xlsx for tree specs")
    parser.add_argument("--batch", help="Batch name override when extracting spec")
    parser.add_argument("--village", help="Village name override when extracting spec")
    parser.add_argument("--reserve-ratio", type=float, default=0.15, help="Reserve land ratio when extracting spec")
    args = parser.parse_args(argv)

    if args.extract_land_summary:
        if not args.out_spec:
            parser.error("--out-spec is required with --extract-land-summary")
        out_spec = Path(args.out_spec).resolve()
        if out_spec.exists() and not args.force:
            raise FileExistsError(f"Output already exists (use --force to overwrite): {out_spec}")
        spec = extract_land_summary_spec(
            args.extract_land_summary,
            land_detail_path=args.land_detail,
            tree_detail_path=args.tree_detail,
            batch=args.batch,
            village_override=args.village,
            reserve_ratio=args.reserve_ratio,
        )
        out_spec.parent.mkdir(parents=True, exist_ok=True)
        out_spec.write_text(json.dumps(spec, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        print(json.dumps({"out_spec": str(out_spec), "rows": len(spec["rows"]), "categories": spec["categories"]}, ensure_ascii=False, indent=2))
        return

    if not args.input or not args.output:
        parser.error("--input and --output are required (or pass --extract-land-summary)")
    spec = load_json(args.input)
    res = build_audit_table(
        spec,
        args.output,
        profile_path=args.profile,
        template_path=args.template,
        recalc=args.recalc,
        force=args.force,
    )
    print(json.dumps(res, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
