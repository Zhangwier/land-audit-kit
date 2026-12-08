"""Deterministic generator for compensation audit workbooks (land, building, grave)."""
from __future__ import annotations

import argparse
from copy import copy
from decimal import Decimal, ROUND_HALF_UP
import json
import math
from pathlib import Path
import re
import sys
import time
import unicodedata
import zipfile
from xml.etree import ElementTree as ET

from openpyxl import load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

TOOLS_DIR = Path(__file__).resolve().parent
ROOT_DIR = TOOLS_DIR.parent
if str(TOOLS_DIR) not in sys.path:
    sys.path.insert(0, str(TOOLS_DIR))

import land_summary  # noqa: E402
from fill_checklist import _estimate_lines, strip_xlsx_metadata  # noqa: E402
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

# 打印分段：明细表按「土地 / 青苗 / 竹果木」三个大块各成一段 range，
# 整块隐藏的块不占段（其余块自然合并）；合计区并入最后一段。
LAND_DET_PRINT_SECTIONS = (
    ("C", "AC"),   # 土地：送审 C..O + 审核 P..AC
    ("AD", "AT"),  # 青苗（含鱼塘水面）：送审 AD..AK + 审核 AL..AT
    ("AU", "BG"),  # 竹果木：送审 AU..AZ + 审核 BA..BG
)
LAND_DET_TAIL = ("BH", "BK")   # 合计 + 备注，并入最后一段

# 明细表分区：组内任一列被判定为空时，整组（含父级列）一起隐藏，
# 避免空表头占满版面把明细挤到第二页。
LAND_DET_SECTIONS = {
    "land_sub": ("C", "O"),      # 送审：C 合计面积、D..I 六类、J/K 土地补偿、L/M/N 留用地、O 金额合计
    "land_audit": ("P", "AC"),   # 审核：P 合计面积、Q..V 六类、W/X 土地补偿、Y/Z/AA 留用地、AB 金额合计、AC 核增减
    "crop_sub": ("AD", "AK"),    # 青苗送审：AD 面积、AE 类别、AF 标准、AG 金额、AH..AJ 水面、AK 金额合计
    "crop_audit": ("AL", "AT"),  # 青苗审核（含 AT 核增减）
    "tree_sub": ("AU", "AZ"),    # 竹果木送审
    "tree_audit": ("BA", "BG"),  # 竹果木审核（含 BG 核增减）
}
# 汇总表分区：土地 / 竹果木 / 青苗 三块，整块隐藏时父级列一并隐藏。
# 汇总表只有一段表体，打印区域不按分区切段（切段会强制每段各起一页）。
LAND_SUM_SECTIONS = {
    "land": ("D", "Q"),          # 征地及留用地补偿：送审 D..J、审核 K..Q
    "tree": ("R", "W"),          # 竹果木补偿：送审 R..T、审核 U..W
    "crop": ("X", "AC"),         # 基础青苗补偿：送审 X..Z、审核 AA..AC
}
DETAIL_NOTE_COL = "BK"

# 明细表缩放的宽度模型：Excel 列宽单位 ≈ 8.6px（字号 12pt@96dpi）+ 5px padding。
# 该系数按实测样本标定：可见列 277 字符宽时，42% 恰好占满 A4 横向可用宽度。
_PX_PER_CHAR = 8.6
_COL_PADDING_PX = 5.0


def _col_span(start: str, end: str) -> list[str]:
    return [get_column_letter(i) for i in range(column_index_from_string(start), column_index_from_string(end) + 1)]


def _visible_width_px(ws, cols) -> float:
    total = 0.0
    for col in cols:
        if ws.column_dimensions[col].hidden:
            continue
        total += float(ws.column_dimensions[col].width or 8.43) * _PX_PER_CHAR + _COL_PADDING_PX
    return total


def _title_cols_width_px(ws) -> float:
    """print_title_cols 指定的重复标题列在每页都占宽度，需从可用页宽里扣掉。"""
    spec = str(ws.print_title_cols or "").strip()
    if not spec:
        return 0.0
    total = 0.0
    for part in spec.split(","):
        part = part.strip().replace("$", "")
        if ":" not in part:
            continue
        first, last = part.split(":", 1)
        try:
            lo, hi = column_index_from_string(first.upper()), column_index_from_string(last.upper())
        except ValueError:
            continue
        for idx in range(lo, hi + 1):
            col = get_column_letter(idx)
            if ws.column_dimensions[col].hidden:
                continue
            total += float(ws.column_dimensions[col].width or 8.43) * _PX_PER_CHAR + _COL_PADDING_PX
    return total


def _section_print_runs(
    visible_cols: list[str],
    sections,
    first_col: str = "A",
    tail_section: tuple[str, str] | None = None,
) -> list[tuple[str, str]]:
    """把可见列按「大分区」分组成打印段，每段一个 range（每段从新页开始）。

    规则：
    - 每个「整体可见」的大分区自成一段；整块隐藏的分区不占段、也不打断版面；
    - 相邻两段之间若整段列都不可见（如青苗区隐藏后 AC 与 AU 之间全是隐藏列），
      这两段合并成一段，避免把一张连续的表硬切成两页；
    - tail_section（合计区）不单独成段，永远并入最后一个可见分区；
    - 首个分段从 first_col 起（A:B 是每页重复的标题列，必须落在打印区内）。
    """
    visible = set(visible_cols)
    groups: list[tuple[int, int]] = []
    for first, last in sections:
        lo, hi = column_index_from_string(first), column_index_from_string(last)
        cols = [i for i in range(lo, hi + 1) if get_column_letter(i) in visible]
        if not cols:
            continue
        groups.append((cols[0], cols[-1]))
    if tail_section is not None:
        lo, hi = column_index_from_string(tail_section[0]), column_index_from_string(tail_section[1])
        tail = [i for i in range(lo, hi + 1) if get_column_letter(i) in visible]
        if tail:
            if groups:
                groups[-1] = (groups[-1][0], tail[-1])
            else:
                groups.append((tail[0], tail[-1]))
    merged: list[tuple[int, int]] = []
    for lo, hi in groups:
        if merged:
            # 只有 gap 里确实有列、且这些列全被隐藏时才合并；相邻分区紧挨着（gap 为空）
            # 必须各自成段，否则整张明细表会被并成 A..BK 一段，由 Excel 自动横向分页
            # 把大分区从中间切断（用户反馈的半列宽碎页）。
            gap = list(range(merged[-1][1] + 1, lo))
            if gap and not any(get_column_letter(i) in visible for i in gap):
                merged[-1] = (merged[-1][0], hi)
                continue
        merged.append((lo, hi))
    runs = [(get_column_letter(a), get_column_letter(b)) for a, b in merged]
    if runs:
        runs[0] = (first_col, runs[0][1])
    return runs
def _available_page_width_px(ws, exclude_title_cols: bool = False) -> float:
    """A4（或当前纸张）按当前方向去掉左右页边距后的可用宽度，单位 px@96dpi。

    exclude_title_cols=True 时再扣掉 print_title_cols 重复列占用的宽度。
    """
    paper = int(ws.page_setup.paperSize or 9)  # 9 = A4
    long_side, short_side = (11.69, 8.27) if paper == 9 else (11.69, 8.27)
    landscape = str(ws.page_setup.orientation or "landscape").lower().startswith("land")
    page_w = long_side if landscape else short_side
    margins = ws.page_margins
    usable_in = page_w - float(margins.left or 0.0) - float(margins.right or 0.0)
    avail = max(usable_in, 1.0) * 96.0
    if exclude_title_cols:
        avail -= _title_cols_width_px(ws)
    return max(avail, 1.0)


def _fit_scale(ws, cols, runs=None) -> int | None:
    """按可见列总宽 / 可用页宽估算缩放比例，返回 1..100 的整数百分比。

    - 有多个打印段时，取最宽的那段决定缩放（每段各自起新页，最宽的段决定是否溢出）；
      非首段还要加上 print_title_cols 重复列的宽度，因为它们会重复出现在页首。
    - 保守口径：估算值再乘 0.95 后向下取整，宁可略小不可溢出。实测页宽刚好等于列宽时，
      WPS/Excel 的舍入与边框会把最后一列挤到下一页（42% 排得下、43% 就分页）。
    """
    avail = _available_page_width_px(ws)
    title_w = _title_cols_width_px(ws)
    if runs:
        need = 0.0
        for first, last in runs:
            seg = _col_span(first, last)
            w = _visible_width_px(ws, seg)
            if first != "A":
                w += title_w
            need = max(need, w)
    else:
        need = _visible_width_px(ws, cols)
    if need <= 0:
        return None
    scale = int((avail / need) * 100.0 * _SCALE_SAFETY)
    return max(10, min(100, scale))


def _resolve_print_scale(ws, cols, runs=None) -> tuple[int | None, str]:
    """决定打印缩放。

    - 母版为空：直接用保守估算值。
    - 母版有值且略偏大（估算更小、差距在容差内）：取估算值，把本应一页打完的表收回一页。
    - 母版明显更保守（估算值远小于母版，说明该表本来就靠分区分页排版）：
      沿用母版，避免把多页批次的行数分页改乱、把表格缩成半页宽。
    """
    est = _fit_scale(ws, cols, runs)
    cur = int(ws.page_setup.scale) if ws.page_setup.scale else None
    if est is None:
        return cur, "master"
    if cur is None:
        return est, "estimated"
    if est < cur and cur - est <= _SCALE_TIGHTEN_TOLERANCE:
        return est, "tightened"
    return cur, "master"


_SCALE_SAFETY = 0.95
_SCALE_TIGHTEN_TOLERANCE = 6


def set_percent_scale(ws, scale: int | None) -> None:
    """百分比缩放与 fitToPage 互斥：设 scale 必须同时清掉继承来的 fitToPage 态。

    母版可能带着 `fitToPage=True`（甚至 `fitToWidth=1`）；只写 `page_setup.scale`
    会留下「既按百分比又按页数收缩」的冲突态，Excel/WPS 打印时按 fitToPage 优先，
    百分比被静默忽略，于是明细表被压成半列宽碎页。这里显式关掉 fitToPage 并清空
    fitToWidth/fitToHeight，保证落盘只有一种缩放口径。
    """
    if scale is None:
        return
    props = ws.sheet_properties.pageSetUpPr
    if props is None:
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=False)
    else:
        props.fitToPage = False
    ws.page_setup.scale = int(scale)
    ws.page_setup.fitToWidth = None
    ws.page_setup.fitToHeight = None


def set_fit_to_page(ws, *, fit_to_height: int) -> None:
    """单页宽（fitToPage）规范化：清百分比 scale、清手动分列符、给定 fitToHeight。"""
    props = ws.sheet_properties.pageSetUpPr
    if props is None:
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    else:
        props.fitToPage = True
    ws.page_setup.scale = None
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = int(fit_to_height)
    ws.col_breaks.brk = []


def page_setup_states(wb) -> dict[str, dict]:
    """记录制表器写出的打印缩放口径，供重算后回写。

    WPS 保存时会省略「等于 OOXML 默认值」的属性（fitToWidth=1、fitToHeight=1），
    落盘后 `fitToWidth` 读回是 `None`，与「只设了 fitToPage 却没给页宽」的冲突态
    无法区分。制表器把期望值记下来，重算后按同一口径显式写回。
    """
    states: dict[str, dict] = {}
    for ws in wb.worksheets:
        props = ws.sheet_properties.pageSetUpPr
        states[ws.title] = {
            "fit_to_page": bool(getattr(props, "fitToPage", False)),
            "scale": ws.page_setup.scale,
            "fit_to_width": ws.page_setup.fitToWidth,
            "fit_to_height": ws.page_setup.fitToHeight,
        }
    return states


_PAGE_SETUP_RE = re.compile(r"<pageSetup\b[^>]*/>")
_PAGE_SETUP_PR_RE = re.compile(r"<pageSetUpPr\b[^>]*/>")
_SHEET_PR_RE = re.compile(r"<sheetPr\b[^>]*?(?:/>|>.*?</sheetPr>)", re.S)
_ATTR_RE = re.compile(r'([A-Za-z_][\w:.\-]*)="([^"]*)"')


def _tag_name(tag: str) -> str:
    return re.match(r"<([A-Za-z_][\w:.\-]*)", tag).group(1)


def _retag(tag: str, *, set_attrs: dict, drop: tuple[str, ...] = ()) -> str:
    name = _tag_name(tag)
    kept = [(k, v) for k, v in _ATTR_RE.findall(tag) if k not in drop and k not in set_attrs]
    kept.extend((k, v) for k, v in set_attrs.items() if v is not None)
    return "<" + name + "".join(f' {k}="{v}"' for k, v in kept) + "/>"


def _patch_sheet_page_setup(xml: str, state: dict) -> str:
    """把一张工作表的 pageSetUpPr / pageSetup 改成期望的单一缩放口径。"""
    fit = bool(state.get("fit_to_page"))

    pr = _SHEET_PR_RE.search(xml)
    if fit:
        pr_tag = '<pageSetUpPr fitToPage="1"/>'
        if pr is None:
            m = re.match(r"<worksheet\b[^>]*>", xml)
            if m:
                xml = xml[: m.end()] + "<sheetPr>" + pr_tag + "</sheetPr>" + xml[m.end():]
        else:
            seg = pr.group(0)
            if _PAGE_SETUP_PR_RE.search(seg):
                seg = _PAGE_SETUP_PR_RE.sub(pr_tag, seg, count=1)
            elif re.fullmatch(r"<sheetPr\b[^>]*/>", seg):
                seg = seg[: -2].rstrip() + ">" + pr_tag + "</sheetPr>"
            else:
                seg = seg[: -len("</sheetPr>")] + pr_tag + "</sheetPr>"
            xml = xml[: pr.start()] + seg + xml[pr.end():]
    elif pr is not None and _PAGE_SETUP_PR_RE.search(pr.group(0)):
        seg = _PAGE_SETUP_PR_RE.sub("", pr.group(0))
        seg = re.sub(r"<sheetPr(\b[^>]*)>\s*</sheetPr>", r"<sheetPr\1/>", seg)
        xml = xml[: pr.start()] + seg + xml[pr.end():]

    if fit:
        attrs = {
            "fitToWidth": str(state.get("fit_to_width") or 1),
            "fitToHeight": str(1 if state.get("fit_to_height") is None else state.get("fit_to_height")),
        }
        drop = ("scale", "fitToPage")
    else:
        attrs = {"scale": None if state.get("scale") is None else str(int(state["scale"]))}
        drop = ("fitToWidth", "fitToHeight", "fitToPage")

    ps = _PAGE_SETUP_RE.search(xml)
    if ps is not None:
        new = _retag(ps.group(0), set_attrs=attrs, drop=drop)
        return xml[: ps.start()] + new + xml[ps.end():]
    # 没有 pageSetup 时按 schema 顺序插到 headerFooter 之前（rowBreaks/colBreaks 在其后）
    new = _retag("<pageSetup/>", set_attrs=attrs, drop=drop)
    for anchor in ("<headerFooter", "<rowBreaks", "<colBreaks", "</worksheet>"):
        idx = xml.find(anchor)
        if idx >= 0:
            return xml[:idx] + new + xml[idx:]
    return xml + new


def _sheet_xml_paths(blobs: dict[str, bytes]) -> dict[str, str]:
    """工作表名 -> 包内 sheet XML 路径。"""
    rel_ns = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
    try:
        wb_xml = ET.fromstring(blobs["xl/workbook.xml"])
        rels = ET.fromstring(blobs["xl/_rels/workbook.xml.rels"])
    except (KeyError, ET.ParseError):
        return {}
    targets = {}
    for rel in rels:
        if rel.get("Id"):
            targets[rel.get("Id")] = (rel.get("Target") or "").lstrip("/")
    out = {}
    for node in wb_xml.iter():
        if node.tag.split("}")[-1] != "sheet":
            continue
        name, rid = node.get("name"), node.get(rel_ns)
        target = targets.get(rid)
        if not name or not target:
            continue
        out[name] = target if target.startswith("xl/") else "xl/" + target
    return out


def _page_setup_snapshot(xml: str) -> tuple:
    """pageSetUpPr / pageSetup 的语义快照，用于判断回写是否真的改变了口径。"""
    pr = _PAGE_SETUP_PR_RE.search(xml)
    fit = bool(pr is not None and re.search(r'fitToPage="(?:1|true)"', pr.group(0)))
    ps = _PAGE_SETUP_RE.search(xml)
    attrs = dict(_ATTR_RE.findall(ps.group(0))) if ps is not None else {}
    return (fit, attrs.get("scale"), attrs.get("fitToWidth"), attrs.get("fitToHeight"))


def _replace_with_retry(tmp: Path, target: Path, *, attempts: int = 6, delay: float = 0.12) -> None:
    """替换文件；Windows 下杀毒/索引程序短暂持有新文件时重试，避免偶发 WinError 5。"""
    last_exc: PermissionError | None = None
    for attempt in range(attempts):
        try:
            tmp.replace(target)
            return
        except PermissionError as exc:  # 目标被占用/扫描中，稍后重试
            last_exc = exc
            time.sleep(delay * (attempt + 1))
    raise PermissionError(
        f"无法替换文件 {target}（可能被 WPS/Excel 或杀毒软件占用）：{last_exc}"
    ) from last_exc


def restore_page_setup(path: Path, states: dict[str, dict]) -> None:
    """重算（WPS/Excel 保存）后按制表器的口径显式回写分页缩放属性。

    openpyxl 重新保存会丢公式缓存，所以这里只改包内 sheet XML 的
    `pageSetUpPr` / `pageSetup` 属性，单元格与缓存值一字不动。
    """
    if not states:
        return
    path = Path(path)
    with zipfile.ZipFile(path) as zin:
        infos = zin.infolist()
        blobs = {info.filename: zin.read(info.filename) for info in infos}
    paths = _sheet_xml_paths(blobs)
    changed = False
    for title, state in states.items():
        target = paths.get(title)
        if not target or target not in blobs:
            continue
        text = blobs[target].decode("utf-8")
        new = _patch_sheet_page_setup(text, state)
        if new != text and _page_setup_snapshot(new) != _page_setup_snapshot(text):
            blobs[target] = new.encode("utf-8")
            changed = True
    if not changed:
        return
    tmp = path.with_suffix(path.suffix + ".tmp")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in infos:
            zout.writestr(info, blobs[info.filename])
    _replace_with_retry(tmp, path)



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


def _display_units(text: str) -> float:
    """按可打印宽度折算字符：中文等全角 2.0 单位，ASCII 1.1 单位。"""
    total = 0.0
    for ch in str(text):
        total += 2.0 if unicodedata.east_asian_width(ch) in {"W", "F"} else 1.1
    return total


def _wrapped_line_count(text: str, col_width: float) -> int:
    cap = max(4.0, float(col_width) - 1.0)
    lines = 0
    for part in str(text).split("\n"):
        lines += max(1, math.ceil(_display_units(part) / cap))
    return max(1, lines)


def _autofit_row_heights(
    ws,
    first_row: int,
    last_row: int,
    cols,
    *,
    base_height: float,
    font_size: float,
) -> None:
    """按可见文本列的实际显示宽度撑高数据行，避免多行户主/地名/规格/备注被打印裁剪。

    只统计会换行（``wrap_text``）或本身含换行的单元格；公式单元格的显示值未知，
    不参与估算。结果不低于母版行高，每多一行按字号行距加高并留 2pt 余量。
    """
    line_height = round(float(font_size) * 1.35 + 3.0, 2)
    for row in range(first_row, last_row + 1):
        if ws.row_dimensions[row].hidden:
            continue
        lines = 1
        for col in cols:
            dim = ws.column_dimensions[col]
            if dim.hidden:
                continue
            cell = ws[f"{col}{row}"]
            value = cell.value
            if value in (None, ""):
                continue
            text = str(value)
            if text.startswith("="):
                continue
            if "\n" not in text and not (cell.alignment and cell.alignment.wrap_text):
                continue
            lines = max(lines, _wrapped_line_count(text, float(dim.width or 8.43)))
        needed = max(float(base_height or 0.0), lines * line_height + 2.0)
        current = ws.row_dimensions[row].height
        if current is None or needed > float(current) + 0.01:
            ws.row_dimensions[row].height = round(needed, 2)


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
    # 分区可见性判定只看「有量」的字段（面积/金额/数量），不看单价标准，也不看 categories 声明：
    # 源表把「无青苗」写成 crop_std 有值、crop_area/crop_amt 全 0 时，青苗区必须整块隐藏。
    has_tree = any(
        (r["tree_area"] or 0) or (r["tree_amt"] or 0) or (r["tree_qty"] or 0) for r in rows
    )
    has_pond = any((r["pond_area"] or 0) or (r["pond_amt"] or 0) for r in rows)
    has_land_crop = any((r["crop_area"] or 0) or (r["crop_amt"] or 0) for r in rows)
    has_land = any(any(r["areas"]) for r in rows) or any(
        (r["land_amt"] or 0) or (r["res_area"] or 0) or (r["res_amt"] or 0) for r in rows
    )
    has_crop_section = has_land_crop or has_pond

    # 人工改过的列（audit_overrides / pending_columns）即使原值为 0 也要保留可见，
    # 否则改稿内容会被整块藏掉。
    override_cols = {
        str(c).upper()
        for r in rows
        for c in (*r["audit_overrides"].keys(), *r["pending_columns"])
    }

    def _touched(span: tuple[str, str]) -> bool:
        lo = column_index_from_string(span[0])
        hi = column_index_from_string(span[1])
        return any(lo <= column_index_from_string(c) <= hi for c in override_cols if c.isalpha())

    show_land = has_land or _touched(("C", "AC"))
    show_crop = has_crop_section or _touched(("AD", "AT"))
    show_tree = has_tree or _touched(("AU", "BG"))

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
            # 小计/总额：与原表分项取位后仍不一致才保留原值（保留时也取到分，
            # 避免合计带 5 位小数尾差）；仅取位造成的 0.00x 差异不算不平。
            def _cents(v):
                return float(Decimal(str(v)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))

            sub_land_calc = _cents((r["land_amt"] or 0.0) + (r["res_amt"] or 0.0))
            if r["submitted_land_subtotal"] is not None and abs(r["submitted_land_subtotal"] - sub_land_calc) > 0.005:
                det[f"O{row}"] = _cents(r["submitted_land_subtotal"])
                warnings.append(f"地号 {r['id']}: 送审土地留用地小计({r['submitted_land_subtotal']})与分项之和({sub_land_calc:.2f})不一致，已保留原值")
            sub_crop_calc = _cents((r["crop_amt"] or 0.0) + (r["pond_amt"] or 0.0))
            if r["submitted_crop_subtotal"] is not None and abs(r["submitted_crop_subtotal"] - sub_crop_calc) > 0.005:
                det[f"AK{row}"] = _cents(r["submitted_crop_subtotal"])
                warnings.append(f"地号 {r['id']}: 送审青苗鱼塘小计({r['submitted_crop_subtotal']})与分项之和({sub_crop_calc:.2f})不一致，已保留原值")
            comp_sum = _cents(
                sum((x or 0.0) for x in (r["land_amt"], r["res_amt"], r["crop_amt"], r["pond_amt"], r["tree_amt"]))
            )
            if r["submitted_total"] is not None and abs(r["submitted_total"] - comp_sum) > 0.005:
                det[f"BH{row}"] = _cents(r["submitted_total"])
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
                # 只认真正有量的行：面积>0 或金额≠0。零金额占位行（模板空行）标准栏为空，
                # 若算进来会让整组判定失败，汇总表标准栏就整列留白。
                lambda m: any(m["areas"]) or (m["land_amt"] or 0) != 0,
            )
            aud_land_std = _unique_col_rate(
                members, "W", "J",
                lambda m: any(m["areas"]) or (m["land_amt"] or 0) != 0,
            )
            sub_res_std = _unique_col_rate(
                members, "M", None,
                lambda m: (m["res_area"] or 0) > 0 or (m["res_amt"] or 0) != 0,
            )
            aud_res_std = _unique_col_rate(
                members, "Z", "M",
                lambda m: (m["res_area"] or 0) > 0 or (m["res_amt"] or 0) != 0,
            )
            sub_crop_std = _unique_col_rate(
                members, "AF", None,
                lambda m: (m["crop_area"] or 0) > 0 or (m["crop_amt"] or 0) != 0,
            )
            aud_crop_std = _unique_col_rate(
                members, "AN", "AF",
                lambda m: (m["crop_area"] or 0) > 0 or (m["crop_amt"] or 0) != 0,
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

        # 分区可见性：空分区整块隐藏（含父级列），不再只隐藏分区内的子列。
        has_note = any(r["note"] for r in rows)
        section_visible = {
            "land_sub": show_land,
            "land_audit": show_land,
            "crop_sub": show_crop,
            "crop_audit": show_crop,
            "tree_sub": show_tree,
            "tree_audit": show_tree,
        }
        hidden_det: set[str] = set()
        for key, (first, last) in LAND_DET_SECTIONS.items():
            if not section_visible[key]:
                hidden_det.update(_col_span(first, last))
            else:
                # 分区整体可见时，分区内仍然空的六类面积列各自隐藏
                for k, col in enumerate(CLASS_COLS):
                    if not any(r["areas"][k] for r in rows):
                        hidden_det.add(col)
                        hidden_det.add(CLASS_COLS_AUDIT[k])
                if not has_pond:
                    hidden_det.update(col for col in ("AH", "AI", "AJ", "AP", "AQ", "AR") if col in _col_span(first, last))
        if not has_note:
            hidden_det.add(DETAIL_NOTE_COL)
        else:
            _ensure_col_width(det, DETAIL_NOTE_COL, 22)
        for col in ("BL", "BM", "BN", "BO", "BP"):
            hidden_det.add(col)
        for col in _col_span("A", "BP"):
            det.column_dimensions[col].hidden = col in hidden_det

        section_visible_sum = {
            "land": show_land,
            "tree": show_tree,
            "crop": show_crop,
        }
        hidden_sm: set[str] = set()
        for key, (first, last) in LAND_SUM_SECTIONS.items():
            if not section_visible_sum[key]:
                hidden_sm.update(_col_span(first, last))
        for col in _col_span("A", "AF"):
            sm.column_dimensions[col].hidden = col in hidden_sm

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
        # 数据行高按可见文本列的实际显示宽度自适应：多行户主/地名/规格/备注
        # 不再被母版固定行高裁掉（只撑高，不压低）。
        _autofit_row_heights(
            det, start, total - 1, _col_span("A", "BP"),
            base_height=proto_height, font_size=body_size,
        )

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

        # 打印区域按「大分区」自动分组：每个整体可见的分区一段 range，隐藏的分区不占段；
        # 合计区（BH..BK / AD..AF）并入最后一个分区，不单独起页。
        visible_det = [c for c in _col_span("A", "BP") if not det.column_dimensions[c].hidden]
        # 尾列（合计/备注区）若整列没有任何非空数据，不并入打印段：
        # 空备注列曾被单独撑成一段，打印出一页只有一列宽。只影响打印分段，
        # 不隐藏单元格、不改数据。
        while visible_det and visible_det[-1] in _col_span("BH", "BP"):
            tail_col = visible_det[-1]
            if any(det[f"{tail_col}{rr}"].value not in (None, "") for rr in range(1, total + 1)):
                break
            visible_det.pop()
        det_runs = _section_print_runs(
            visible_det, LAND_DET_PRINT_SECTIONS, tail_section=LAND_DET_TAIL,
        )
        crop_columns = {get_column_letter(c) for c in range(30, 47)}
        print_crop = has_crop_section or any(
            crop_columns.intersection((*r["pending_columns"], *r["audit_overrides"])) for r in rows
        )
        for cell in det[5]:
            if not cell.value or not cell.alignment.wrap_text:
                continue
            dim = det.column_dimensions[cell.column_letter]
            if dim.hidden or (cell.column_letter in crop_columns and not print_crop):
                continue
            lines = _estimate_lines(str(cell.value), dim.width or 10)
            needed = lines * (cell.font.sz or 12) * 1.3 + 6
            det.row_dimensions[5].height = max(det.row_dimensions[5].height or 0, needed)
        det.print_title_rows = "2:5"
        det.print_title_cols = "A:B"
        # 母版在 AC/AT 后带手动分列符；分区已按可见列分组时，保留母版分页只会多切页，
        # 故统一清空，让分页由「分区段 + 列宽 + 缩放」决定。
        det.col_breaks.brk = []
        det.print_area = ",".join(
            f"'{land_summary.DETAIL}'!${first}$2:${last}${total}" for first, last in det_runs
        )
        visible_sum = [c for c in _col_span("A", "AF") if not sm.column_dimensions[c].hidden]
        # 汇总表只有一段表体：用一段 A2:AF 即可（区间内的隐藏列打印时自动跳过、不占宽度），
        # 分成多段会强制每段各起一页，把一页的汇总表打成两三页。
        sm.print_title_rows = "2:5"
        sm.print_area = (
            f"'{land_summary.SUMMARY}'!$A$2:${visible_sum[-1]}${sum_total}"
        )

        # 补设打印缩放：母版为空时按「可见列总宽 / 可用页宽（扣掉 A:B 标题列）」保守估算；
        # 母版略偏大时收口到估算值。
        # 明细表多段时例外：每段各自起一页，母版那个百分比是按单段整表定的，
        # 沿用它会让最宽的段（如土地 A..AC）横向溢出，被 Excel 再横切成「半列宽碎页」。
        # 所以分段数 > 1 时必须用 _fit_scale 的估算值，不因「母版更保守」而回落。
        scale_info = {}
        for key, sheet, cols, runs in (
            ("detail", det, visible_det, det_runs),
            ("summary", sm, visible_sum, None),
        ):
            if key == "detail" and len(det_runs) > 1:
                scale, source = _fit_scale(sheet, cols, runs), "estimated_multi_run"
            else:
                scale, source = _resolve_print_scale(sheet, cols, runs)
            if scale:
                # 百分比缩放与 fitToPage 互斥：清掉母版继承的 fitToPage/fitToWidth，
                # 否则打印时按页数收缩优先，百分比被忽略而横切碎页。
                set_percent_scale(sheet, scale)
                scale_info[key] = {"scale": scale, "source": source}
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
        states = page_setup_states(wb)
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
        "page_scale": scale_info,
        "page_setup": states,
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
        # 明细数据行高自适应（多行户主、项目、规格、备注不裁剪）
        _autofit_row_heights(
            det, start, det_tot - 1, _col_span("A", "P"),
            base_height=det_height, font_size=body_size,
        )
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
        # 单页宽 + 允许纵向续页：清掉母版可能残留的百分比 scale 与手动分列符，
        # 避免 fitToPage 与 scale 同时存在导致打印口径不确定。
        set_fit_to_page(det, fit_to_height=0)
        set_fit_to_page(sm, fit_to_height=1)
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
        states = page_setup_states(wb)
        wb.save(output)
    finally:
        wb.close()

    return {
        "output": str(output),
        "kind": "building",
        "detail_rows": n,
        "detail_total_row": det_tot,
        "summary_total_row": sum_tot,
        "page_setup": states,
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
        # 明细数据行高自适应（多行户主、坐落、墓型不裁剪）
        _autofit_row_heights(
            det, det_start, det_last, _col_span("A", "N"),
            base_height=det_height, font_size=body_size,
        )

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
        # 单页宽 + 允许纵向续页（汇总表模板默认一页高）：清百分比 scale 与手动分列符。
        set_fit_to_page(det, fit_to_height=0)
        set_fit_to_page(sm, fit_to_height=1)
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
        states = page_setup_states(wb)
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
        "page_setup": states,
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
    build_started = time.perf_counter()
    if kind == "land":
        res = _build_land(spec, output, profile, tpl)
    elif kind == "building":
        res = _build_building(spec, output, profile, tpl)
    else:
        res = _build_grave(spec, output, profile, tpl)
    res["build_seconds"] = round(time.perf_counter() - build_started, 4)

    strip_xlsx_metadata(output)
    # 写盘后统一按制表器口径回写分页属性：土地用百分比 scale、构建物/坟墓用 fitToPage，
    # 母版可能残留 scale=70 或缺 fitToWidth 的冲突态；openpyxl 与 WPS 保存都会省略
    # 等于 OOXML 默认值的属性，读回退化成 None 会被门禁误判“单页宽未确定”。
    states = res.pop("page_setup", None) or {}
    restore_page_setup(output, states)
    if recalc:
        recalc_started = time.perf_counter()
        _recalc_workbook(output, recalc)
        res["recalc_seconds"] = round(time.perf_counter() - recalc_started, 4)
        restore_page_setup(output, states)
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


def _only_template_formulas(formulas, values, row: int) -> bool:
    """An unowned row with only standard same-row arithmetic and cached zeros."""
    computed = {"C", "K", "L", "N", "O", "R", "U", "V", "AB", "AC"}
    saw_formula = False
    for col in range(3, 31):
        cell = formulas.cell(row, col)
        value = cell.value
        if value is None or value == "":
            continue
        letter = get_column_letter(col)
        if letter == "M" and isinstance(value, (int, float)):
            continue  # Pre-filled reserve unit price alone does not identify a parcel.
        if letter not in computed or cell.data_type != "f" or values.cell(row, col).value != 0:
            return False
        simplified = re.sub(rf"\$?[A-Z]{{1,2}}\$?{row}(?!\d)", "@", value.upper())
        if "@" not in simplified or not re.fullmatch(r"=(?:SUM|ROUND|[@():+*,.\d /-])+", simplified):
            return False
        saw_formula = True
    return saw_formula


def _summary_column_map(ws_v, ws_f, hdr: int, hdr_end: int) -> dict[str, str]:
    """从送审汇总表的真实表头推导关键列号，兼容各段整体左移/右移一列。

    先按父标题把列归入“征地及留用地 / 基础青苗 / 竹果木 / 合计金额 / 备注”五个分区，
    再在分区内按子标题（面积、标准、金额、品名、规格、数量、类别）定位具体列。
    这样不依赖固定列号：表头右移一列（如第 36、37 批）或合并单元格写法不同都能对上。
    找不到的列留空，由调用方按模板默认值兜底。
    """
    max_col = min(max(ws_v.max_column, ws_f.max_column), 45)

    def norm(val) -> str:
        return re.sub(r"\s+", "", str(val or ""))

    # 合并区把父标题铺到每个子列，得到逐列的完整表头路径
    lookup: dict[tuple[int, int], str] = {}
    for rng in ws_f.merged_cells.ranges:
        text = norm(ws_f.cell(rng.min_row, rng.min_col).value)
        if not text:
            continue
        for rr in range(rng.min_row, rng.max_row + 1):
            for cc in range(rng.min_col, min(rng.max_col, max_col) + 1):
                lookup[(rr, cc)] = text

    paths: dict[int, list[str]] = {}
    for c in range(1, max_col + 1):
        parts: list[str] = []
        for r in range(hdr, hdr_end + 1):
            text = lookup.get((r, c)) or norm(ws_v.cell(r, c).value or ws_f.cell(r, c).value)
            if text and (not parts or parts[-1] != text):
                parts.append(text)
        if parts:
            paths[c] = parts

    SECTION_TOKENS = (
        ("land", ("征地及留用地", "征地补偿", "土地补偿", "留用地")),
        ("crop", ("基础青苗", "青苗")),
        ("tree", ("竹果木", "果树林木", "林木竹")),
        ("total", ("合计金额",)),
        ("note", ("备注",)),
    )

    def section_of(full: str) -> str:
        for name, tokens in SECTION_TOKENS:
            if any(t in full for t in tokens):
                return name
        return ""

    def is_money(full: str, leaf: str) -> bool:
        return ("金额" in full or ("元" in leaf and "标准" not in leaf)) and "标准" not in leaf

    def is_std(full: str, leaf: str) -> bool:
        return "标准" in leaf or "单价" in leaf

    def is_area(full: str, leaf: str) -> bool:
        return "面积" in leaf

    # 逐列打上分区标签；父标题缺失的列继承左侧最近分区的归属
    sec_by_col: dict[int, str] = {}
    sub_by_col: dict[int, str] = {}
    last_sec = ""
    for c in sorted(paths):
        parts = paths[c]
        sec = section_of("/".join(parts))
        if not sec and is_area("/".join(parts), parts[-1]):
            # “合计面积/农用地…”等子标题挂在“征地面积（亩）”下，父标题可能被合并掉
            sec = last_sec or "land"
        if not sec:
            sec = last_sec
        sec_by_col[c] = sec
        if sec:
            last_sec = sec
        # 去掉顶层分区标题后再匹配子标题，避免“征地及留用地补偿”里的“留用地”
        # 把征地补偿列误判成留用地列。
        sub_parts = [p for p in parts if section_of(p) != sec]
        sub_by_col[c] = "/".join(sub_parts) or "/".join(parts)

    def in_sec(sec: str) -> list[int]:
        return [c for c in sorted(paths) if sec_by_col.get(c) == sec]

    def pick(sec: str, pred) -> str | None:
        for c in in_sec(sec):
            if pred(sub_by_col.get(c, ""), paths[c][-1]):
                return get_column_letter(c)
        return None

    def last_money(sec: str, pred=None) -> str | None:
        hits = [
            c
            for c in in_sec(sec)
            if is_money(sub_by_col.get(c, ""), paths[c][-1])
            and (pred is None or pred(sub_by_col.get(c, ""), paths[c][-1]))
        ]
        return get_column_letter(max(hits)) if hits else None

    cols: dict[str, str | None] = {}
    cols["id"] = next(
        (get_column_letter(c) for c in sorted(paths) if "地号" in "/".join(paths[c])),
        "A",
    )
    cols["name"] = next(
        (
            get_column_letter(c)
            for c in sorted(paths)
            if any(k in "/".join(paths[c]) for k in ("户主", "权利人", "权属人"))
        ),
        "B",
    )

    land_area = pick("land", lambda f, l: l == "合计面积" or "征地面积" in l) or pick(
        "land", lambda f, l: is_area(f, l)
    )
    cols["land_area"] = land_area or "C"

    class_cols: dict[str, str] = {}
    for cat in CLASS_NAMES:
        col = pick("land", lambda f, l, cat=cat: l == cat)
        if col:
            class_cols[cat] = col
    if class_cols:
        # 六类地类连续排列，个别缺标题时按首个地类列顺延补齐
        first_idx = min(column_index_from_string(c) for c in class_cols.values())
        for i, cat in enumerate(CLASS_NAMES):
            class_cols.setdefault(cat, get_column_letter(first_idx + i))
    else:
        # 表头只有一行、没有“征地面积（亩）”父标题时（如合成小表），
        # 退回母版固定的六类地类列，避免整批因识别不到地类而中断。
        class_cols = dict(zip(CLASS_NAMES, CLASS_COLS))
    cols["class_cols"] = class_cols

    land_std = pick("land", lambda f, l: is_std(f, l))
    land_amt = pick(
        "land",
        lambda f, l: is_money(f, l) and "留用地" not in f and "合计" not in f and "合计" not in l,
    )
    cols["land_std"] = land_std or (
        get_column_letter(column_index_from_string(land_amt) - 1) if land_amt else "J"
    )
    cols["land_amt"] = land_amt or "K"

    res_area = pick("land", lambda f, l: is_area(f, l) and "留用地" in f)
    res_std = pick("land", lambda f, l: is_std(f, l) and "留用地" in f)
    res_amt = pick("land", lambda f, l: is_money(f, l) and "留用地" in f)
    if not res_area and land_amt:
        res_area = get_column_letter(column_index_from_string(land_amt) + 1)
    cols["res_area"] = res_area or "L"
    cols["res_std"] = res_std or get_column_letter(column_index_from_string(cols["res_area"]) + 1)
    cols["res_amt"] = res_amt or get_column_letter(column_index_from_string(cols["res_std"]) + 1)
    cols["land_subtotal"] = (
        pick("land", lambda f, l: is_money(f, l) and ("合计" in f or "合计" in l))
        or get_column_letter(column_index_from_string(cols["res_amt"]) + 1)
    )

    # 基础青苗区：按“面积 → 标准 → 金额”顺序定位；水面（鱼塘）子段独立取。
    # 源表通常没有“农作物类别”列（类别来自土地明细表），故不占列位。
    crop_cols = in_sec("crop")
    crop_area_cols = [c for c in crop_cols if is_area(sub_by_col.get(c, ""), paths[c][-1])]
    crop_std_cols = [c for c in crop_cols if is_std(sub_by_col.get(c, ""), paths[c][-1])]
    crop_money_cols = [
        c for c in crop_cols if is_money(sub_by_col.get(c, ""), paths[c][-1])
    ]
    land_area_cols = [c for c in crop_area_cols if "水面" not in sub_by_col.get(c, "")]
    pond_area_cols = [c for c in crop_area_cols if "水面" in sub_by_col.get(c, "")]
    land_std_cols = [c for c in crop_std_cols if "水面" not in sub_by_col.get(c, "")]
    pond_std_cols = [c for c in crop_std_cols if "水面" in sub_by_col.get(c, "")]
    land_money_cols = [c for c in crop_money_cols if "水面" not in sub_by_col.get(c, "")]
    pond_money_cols = [c for c in crop_money_cols if "水面" in sub_by_col.get(c, "")]

    cols["crop_area"] = get_column_letter(land_area_cols[0]) if land_area_cols else "P"
    cols["crop_std"] = (
        get_column_letter(land_std_cols[0])
        if land_std_cols
        else get_column_letter(column_index_from_string(cols["crop_area"]) + 1)
    )
    cols["crop_amt"] = (
        get_column_letter(land_money_cols[0])
        if land_money_cols
        else get_column_letter(column_index_from_string(cols["crop_std"]) + 1)
    )
    cols["pond_area"] = get_column_letter(pond_area_cols[0]) if pond_area_cols else "S"
    cols["pond_std"] = (
        get_column_letter(pond_std_cols[0])
        if pond_std_cols
        else get_column_letter(column_index_from_string(cols["pond_area"]) + 1)
    )
    cols["pond_amt"] = (
        get_column_letter(pond_money_cols[0])
        if pond_money_cols
        else get_column_letter(column_index_from_string(cols["pond_std"]) + 1)
    )
    # 青苗小计取该区最右一个金额列（“青苗补偿金额（元）”/“补偿金额合计”）
    all_crop_money = crop_money_cols
    cols["crop_subtotal"] = (
        get_column_letter(max(all_crop_money)) if all_crop_money else "V"
    )

    cols["tree_area"] = pick("tree", lambda f, l: is_area(f, l)) or "W"
    cols["tree_name"] = pick("tree", lambda f, l: "品名" in l or "名称" in l) or "X"
    cols["tree_spec"] = pick("tree", lambda f, l: "规格" in l) or "Y"
    cols["tree_std"] = pick("tree", lambda f, l: is_std(f, l)) or "Z"
    cols["tree_qty"] = pick("tree", lambda f, l: "数量" in l or "棵数" in l) or "AA"
    cols["tree_amt"] = (
        pick("tree", lambda f, l: is_money(f, l) and "合计" not in f)
        or "AB"
    )

    cols["submitted_total"] = pick("total", lambda f, l: is_money(f, l)) or "AC"
    cols["note"] = pick("note", lambda f, l: True) or "AD"
    return {k: v for k, v in cols.items() if isinstance(v, str)} | {"class_cols": class_cols}


_FOOTER_LABEL_RE = re.compile(
    r"^(?:小计|合计|总计|注[:：]|说明[:：]|制表|测绘(?:公司|单位)|审核|复核|签字|盖章|"
    r"村[（(]居[)）]委会|被征地集体)"
)


def _is_footer_label(text: str) -> bool:
    """表尾说明/签章行（小计、合计、注：、制表、测绘公司、年 月 日、签字……）判据。"""
    compact = re.sub(r"\s+", "", str(text or ""))
    if not compact:
        return False
    if re.fullmatch(r"年?月?日?|年月日", compact):
        return True
    return bool(_FOOTER_LABEL_RE.match(compact))


def _pick_summary_sheet(wb_v, wb_f) -> int:
    """选源汇总表要读的工作表。

    源表第 1 张常是隐藏模板页（如只留格式的空页），直接取``worksheets[0]``会抽空。
    优先「可见 + 前 15 行含地号表头」；没有则退「前 15 行含地号」；最后才退回第 1 张。
    """
    total = min(len(wb_v.worksheets), len(wb_f.worksheets))

    def has_parcel_header(idx: int) -> bool:
        ws_v, ws_f = wb_v.worksheets[idx], wb_f.worksheets[idx]
        for r in range(1, min(15, ws_v.max_row + 1)):
            v = ws_v.cell(r, 1).value
            if v in (None, ""):
                v = ws_f.cell(r, 1).value
            if v not in (None, "") and "地号" in str(v):
                return True
        return False

    for idx in range(total):
        if wb_v.worksheets[idx].sheet_state == "visible" and has_parcel_header(idx):
            return idx
    for idx in range(total):
        if has_parcel_header(idx):
            return idx
    return 0


def _merged_origin(ws_f, row: int, col: int):
    """合并区域内任一格返回左上角原值；非合并格返回 ``None``。"""
    for rng in ws_f.merged_cells.ranges:
        if rng.min_col <= col <= rng.max_col and rng.min_row <= row <= rng.max_row:
            return ws_f.cell(rng.min_row, rng.min_col).value
    return None


def _row_sum_formula(ws_f, row: int, max_col: int = 35) -> bool:
    for c in range(1, max_col + 1):
        val = ws_f.cell(row, c).value
        if isinstance(val, str):
            text = val.strip().upper()
            if text.startswith("=") and ("SUM" in text or "SUBTOTAL" in text):
                return True
    return False


def _row_looks_like_total(ws_v, ws_f, row: int, data_start: int) -> bool:
    """合计行判据：A 列无字面标题、不是合并单元格续行，且数值等于上方各行之和。"""
    for rng in ws_f.merged_cells.ranges:
        if rng.min_col <= 1 <= rng.max_col and rng.min_row <= row <= rng.max_row:
            return False
    a_val = ws_v.cell(row, 1).value
    if a_val in (None, ""):
        a_val = ws_f.cell(row, 1).value
    if a_val not in (None, ""):
        return False
    if _row_sum_formula(ws_f, row):
        return True
    matched = 0
    for c in range(3, min(ws_v.max_column or 0, 35) + 1):
        cur = _num(ws_v.cell(row, c).value)
        if cur is None:
            continue
        above = [_num(ws_v.cell(r, c).value) for r in range(data_start, row)]
        vals = [v for v in above if v is not None]
        if len(vals) < 2:
            continue
        if abs(cur - sum(vals)) <= max(0.02, abs(cur) * 1e-6):
            matched += 1
    return matched >= 2


def _infer_total_row(ws_v, ws_f, data_start: int) -> tuple[int | None, str]:
    """找不到字面「合计/总计」时推定合计行边界，返回 ``(total_row, 说明)``。

    - 末行本身就是汇总行（A 列空、数值等于上方之和或带 SUM 公式）：以该行为合计行；
    - 数据区末行紧接的下一行是汇总行：以该行为合计行；
    - 都没有：以数据区末行之后为边界，表尾签名行不纳入数据行。
    """
    max_row = ws_v.max_row or 0
    last_data = None
    for r in range(data_start, max_row + 1):
        a_val = ws_v.cell(r, 1).value or ws_f.cell(r, 1).value
        b_val = ws_v.cell(r, 2).value or ws_f.cell(r, 2).value
        numeric = any(_num(ws_v.cell(r, c).value) is not None for c in range(3, 31))
        if numeric or (a_val not in (None, "") and b_val not in (None, "")):
            last_data = r
    if last_data is None:
        return None, ""
    if _row_looks_like_total(ws_v, ws_f, last_data, data_start):
        return last_data, f"未找到“合计”字样，按第{last_data}行无标题汇总行作为合计边界"
    nxt = last_data + 1
    if nxt <= max_row and _row_looks_like_total(ws_v, ws_f, nxt, data_start):
        return nxt, f"未找到“合计”字样，按第{nxt}行汇总行作为合计边界"
    return last_data + 1, (
        f"未找到“合计”字样或汇总行，按数据区末行第{last_data}行为提取边界（表尾签章行不纳入）"
    )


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
    template_rows: list[int] = []
    try:
        sheet_index = _pick_summary_sheet(wb_v, wb_f)
        ws_v = wb_v.worksheets[sheet_index]
        ws_f = wb_f.worksheets[sheet_index]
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
                isinstance(val, str)
                and val.strip().rstrip("：:").strip() in {"合计", "总计"}
                for c in range(1, min(ws_v.max_column, 35) + 1)
                for val in (ws_v.cell(r, c).value, ws_f.cell(r, c).value)
            ):
                total_row = r
                break
        if total_row is None:
            total_row, total_note = _infer_total_row(ws_v, ws_f, data_start)
            if total_row is None:
                raise ValueError(f"{sp.name}: '合计' row and data area not found")
            if total_note:
                extraction_warnings.append(total_note)

        head_text = "".join(
            str(ws_v.cell(r, c).value or ws_f.cell(r, c).value or "")
            for r in range(1, hdr)
            for c in range(1, 8)
        )
        # 表头常有“甲镇 镇（街） 新村 村（居）委会”这类排版空格；先折叠空白，
        # 避免把“新村 村（居）委会”解析成“新村委会”。
        head_text = re.sub(r"\s+", "", head_text)
        mv = re.search(
            r"村[（(]居[)）]委会[：:\s]*([\u4e00-\u9fa5]{1,10}?村(?:民)?委(?:员)?会|[\u4e00-\u9fa5]{1,10}?村)",
            head_text,
        )
        if mv:
            raw_v = mv.group(1)
            village_hint = raw_v if "委" in raw_v else (raw_v + "委会")
        else:
            # “村委会：××市××镇××村民委员会”这类完整机构名先取，避免后面
            # 把“人民政府村委会”的“村”当成行政村（镇名 + 村 的误截）。
            mv_label = re.search(
                r"(?:村委会|村民委员会|居民委员会)[：:]\s*"
                r"([\u4e00-\u9fa5]{1,12}?(?:村民委员会|居民委员会|村委会))",
                head_text,
            )
            if mv_label:
                village_hint = mv_label.group(1)
            else:
                mv2 = re.search(r"([\u4e00-\u9fa5]{1,8}?村)(?:民)?委(?:员)?会", head_text)
                village_hint = (mv2.group(1) + "委会") if mv2 else ""
        if not village_hint:
            # 表头写“被征地集体：××市××镇人民政府  ××村××组集体经济组织”时，
            # 取该行第一个“××村”作为行政村，避免整批因缺 village 无法建表。
            mv3 = re.search(r"被征地集体[：:\s]*([^\n]{0,60})", head_text)
            if mv3:
                mv4 = re.search(r"([\u4e00-\u9fa5]{1,8}?村)", mv3.group(1))
                if mv4:
                    # 村名本身以“村”结尾（如“新村”）时补完整“村”字再拼组织后缀，
                    # 否则“新村+村委会”会被裁成“新村委会”。
                    village_hint = mv4.group(1) + "村委会"
        if village_hint:
            # 全称“××市××镇示例村村民委员会”只留“示例村村委会”，
            # 与审核表“行政村”栏及汇总分组口径一致；无行政前缀时原样保留。
            # 直接取最后一个行政前缀（镇/街道/乡/市/县/区）之后的村名，
            # 正则捕获会把“××镇示例村”整段吞进去。
            tail = village_hint
            cut = max(
                (tail.rfind(k) for k in ("镇", "街道", "乡", "市", "县", "区")),
                default=-1,
            )
            if cut >= 0:
                tail = tail[cut + 1:]
            tail = re.sub(r"(?:村民|居民)?委员会$|村委会$", "", tail).strip()
            if tail and len(tail) <= 10:
                village_hint = tail + "村委会"

        merged_col_b: dict[int, int] = {}
        for rng in ws_f.merged_cells.ranges:
            if rng.min_col <= 2 <= rng.max_col:
                for rr in range(rng.min_row, rng.max_row + 1):
                    merged_col_b[rr] = rng.min_row

        CMAP = _summary_column_map(ws_v, ws_f, hdr, merged_hdr_end)
        id_col_idx = (
            column_index_from_string(CMAP["id"]) if str(CMAP["id"]).isalpha() else None
        )
        rows: list[dict] = []
        cur_village = ""
        prev_id, prev_name, prev_bp = "", "", CLASS_NAMES[0]
        subheader_kws = ("合计面积", "农用地", "补偿标准", "征地面积", "补偿金额", "青苗补偿", "标准")
        seen_data_row = False
        for r in range(data_start, total_row):
            gv = lambda col: ws_v[f"{col}{r}"].value  # noqa: E731
            gf = lambda col: ws_f[f"{col}{r}"].value  # noqa: E731
            b_val = str(gv(CMAP["name"]) or gf(CMAP["name"]) or "").strip()
            has_any_b_ac = any(
                (ws_v.cell(r, cc).value not in (None, "")) or (ws_f.cell(r, cc).value not in (None, ""))
                for cc in range(2, 30)
            )
            a_raw = gv(CMAP["id"]) or gf(CMAP["id"])
            if a_raw in (None, "") and id_col_idx is not None and has_any_b_ac:
                # 汇总表 A 列纵向合并（一宗多行）：合并区内续行读合并区原值补全地号，
                # 表尾签章行没有业务数据（has_any_b_ac=False），不会被误填。
                a_raw = _merged_origin(ws_f, r, id_col_idx)
            a_val = str(a_raw or "").strip()
            if _is_footer_label(a_val):
                # 数据区内的小计/说明/签章行不是补偿对象，不能当地号或村名。
                continue
            if not seen_data_row and not a_val:
                hdr_probe = " ".join(str(ws_v.cell(r, cc).value or ws_f.cell(r, cc).value or "") for cc in range(3, 15))
                if any(kw in hdr_probe for kw in subheader_kws):
                    continue
            if a_val and not has_any_b_ac:
                cur_village = a_val
                continue
            has_any_c_ac = any(
                (ws_v.cell(r, cc).value not in (None, "")) or (ws_f.cell(r, cc).value not in (None, ""))
                for cc in range(3, 30)
            )
            if not a_val and not b_val and not has_any_c_ac:
                continue
            if not a_val and not b_val and _only_template_formulas(ws_f, ws_v, r):
                template_rows.append(r)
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

            c_val = gv(CMAP["land_area"])
            areas = [float(_num(gv(CMAP["class_cols"][cat])) or 0.0) for cat in CLASS_NAMES]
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

            crop_area = _num(gv(CMAP["crop_area"]))
            tree_name = str(gv(CMAP["tree_name"])).strip() if gv(CMAP["tree_name"]) else None
            tree_spec = str(gv(CMAP["tree_spec"])).strip() if gv(CMAP["tree_spec"]) else None
            if tree_name and not tree_spec:
                tree_spec = tree_map.get((pid, tree_name))

            land_amt = _num(gv(CMAP["land_amt"]))
            res_amt = _num(gv(CMAP["res_amt"]))
            crop_amt = _num(gv(CMAP["crop_amt"]))
            pond_amt = _num(gv(CMAP["pond_amt"]))
            tree_amt = _num(gv(CMAP["tree_amt"]))
            sub_land_sub = _num(gv(CMAP["land_subtotal"]))
            sub_crop_sub = _num(gv(CMAP["crop_subtotal"]))
            sub_total = _num(gv(CMAP["submitted_total"]))

            if sub_land_sub is not None and abs(sub_land_sub - ((land_amt or 0.0) + (res_amt or 0.0))) > 0.005:
                extraction_warnings.append(
                    f"第{r}行 地号 {pid} {CMAP['land_subtotal']}列土地留用地小计({sub_land_sub})与"
                    f"{CMAP['land_amt']}+{CMAP['res_amt']}不一致"
                )
            if sub_crop_sub is not None and abs(sub_crop_sub - ((crop_amt or 0.0) + (pond_amt or 0.0))) > 0.005:
                extraction_warnings.append(
                    f"第{r}行 地号 {pid} {CMAP['crop_subtotal']}列青苗鱼塘小计({sub_crop_sub})与"
                    f"{CMAP['crop_amt']}+{CMAP['pond_amt']}不一致"
                )
            comp_sum = sum((x or 0.0) for x in (land_amt, res_amt, crop_amt, pond_amt, tree_amt))
            if sub_total is not None and abs(sub_total - comp_sum) > 0.005:
                extraction_warnings.append(
                    f"第{r}行 地号 {pid} {CMAP['submitted_total']}列送审总额({sub_total})与各分项合计({comp_sum:.2f})不一致"
                )

            row_obj: dict = {
                "id": pid,
                "name": pname,
                "category": bp,
                "areas": dict(zip(CLASS_NAMES, areas)),
                "area_total": area_tot if area_tot is not None else sum(areas),
                "land_std": _num(gv(CMAP["land_std"])),
                "land_amt": land_amt,
                "res_area": _num(gv(CMAP["res_area"])),
                "res_std": _num(gv(CMAP["res_std"])),
                "res_amt": res_amt,
                "crop_area": crop_area,
                "crop_type": crop_map.get((pid, round(area_tot or 0.0, 4))) if crop_area else None,
                "crop_std": _num(gv(CMAP["crop_std"])),
                "crop_amt": crop_amt,
                "pond_area": _num(gv(CMAP["pond_area"])),
                "pond_std": _num(gv(CMAP["pond_std"])),
                "pond_amt": pond_amt,
                "tree_area": _num(gv(CMAP["tree_area"])),
                "tree_name": tree_name,
                "tree_spec": tree_spec,
                "tree_std": _num(gv(CMAP["tree_std"])),
                "tree_qty": _num(gv(CMAP["tree_qty"])),
                "tree_amt": tree_amt,
                "submitted_land_subtotal": sub_land_sub,
                "submitted_crop_subtotal": sub_crop_sub,
                "submitted_total": sub_total,
                "note": str(gv(CMAP["note"])).strip() if gv(CMAP["note"]) else None,
            }
            if cur_village and not village_hint and not village_override:
                row_obj["village"] = cur_village
            rows.append(row_obj)
    finally:
        wb_v.close()
        wb_f.close()

    # 送审金额取位：源表留用地补偿常带 5 位小数（如 38669.33979）。
    # 审核表金额栏统一到分，逐行按 ROUND_HALF_UP 取位；不做“全批残差归最大行”，
    # 否则被归集那一行的送审值会比审核列（ROUND(面积×标准,2)）多 1 分，
    # 变成假核减。合计＝各行之和，与审核列一致；与包级汇总表的 0.00x 尾差记底稿。
    # 原表分项与总额本身不平的，仍保留送审原值（取到分）并告警，不倒改。
    def _cents(v):
        if v is None:
            return None
        return float(Decimal(str(v)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))

    amount_fields = ("land_amt", "res_amt", "crop_amt", "pond_amt", "tree_amt")
    if rows:
        originals = {fld: [r.get(fld) for r in rows] for fld in amount_fields}
        for fld in amount_fields:
            orig = originals[fld]
            if not any(v is not None and abs(v - round(v, 2)) > 1e-9 for v in orig):
                continue
            for r, old in zip(rows, orig):
                new = _cents(old)
                if old is not None and new is not None and abs(old - new) > 1e-9:
                    r[fld] = new
                    extraction_warnings.append(
                        f"地号 {r['id']} {fld} 送审原值 {old} 已按元角分取位为 {new}"
                    )

        # 小计与总额：先用取位前的分项判断该格是否为派生值（原表一致），
        # 一致的随取位后的分项重算；原表本身不平的保留原值（也取到分）。
        for r in rows:
            old_land = originals["land_amt"][rows.index(r)]
            old_res = originals["res_amt"][rows.index(r)]
            old_crop = originals["crop_amt"][rows.index(r)]
            old_pond = originals["pond_amt"][rows.index(r)]
            old_tree = originals["tree_amt"][rows.index(r)]
            orig_land_sum = (old_land or 0.0) + (old_res or 0.0)
            orig_crop_sum = (old_crop or 0.0) + (old_pond or 0.0)
            orig_total = sum(
                (x or 0.0) for x in (old_land, old_res, old_crop, old_pond, old_tree)
            )
            new_land_sum = round((r["land_amt"] or 0.0) + (r["res_amt"] or 0.0), 2)
            new_crop_sum = round((r["crop_amt"] or 0.0) + (r["pond_amt"] or 0.0), 2)
            new_total = round(
                sum(
                    (r[k] or 0.0)
                    for k in ("land_amt", "res_amt", "crop_amt", "pond_amt", "tree_amt")
                ),
                2,
            )
            for fld, orig_calc, new_calc in (
                ("submitted_land_subtotal", orig_land_sum, new_land_sum),
                ("submitted_crop_subtotal", orig_crop_sum, new_crop_sum),
                ("submitted_total", orig_total, new_total),
            ):
                old = r.get(fld)
                if old is None:
                    continue
                if abs(old - orig_calc) <= 0.005:
                    r[fld] = new_calc
                else:
                    r[fld] = _cents(old)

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
    if template_rows:
        spec["skipped_template_rows"] = template_rows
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
