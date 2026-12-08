"""Zero-config batch deliverable linter for pre-delivery quality gates."""
from __future__ import annotations

import argparse
from decimal import Decimal, InvalidOperation
import json
import os
from pathlib import Path
import re
import sys
import zipfile
from xml.etree import ElementTree as ET

from docx import Document
from openpyxl import load_workbook
from openpyxl.utils.cell import column_index_from_string, get_column_letter, range_boundaries

TOOLS_DIR = Path(__file__).resolve().parent
if str(TOOLS_DIR) not in sys.path:
    sys.path.insert(0, str(TOOLS_DIR))

from check_outputs import opinion_groups, upper_money  # noqa: E402
from render_opinion import load_profile  # noqa: E402
import stage_timings  # noqa: E402


def _is_col_hidden(ws, col_letter: str) -> bool:
    col_idx = column_index_from_string(col_letter)
    for dim in ws.column_dimensions.values():
        if not dim.hidden:
            continue
        if dim.min is not None and dim.max is not None:
            if dim.min <= col_idx <= dim.max:
                return True
        elif getattr(dim, "index", None) == col_letter:
            return True
    return False

def _split_print_areas(raw: str) -> list[str]:
    parts: list[str] = []
    cur: list[str] = []
    in_quote = False
    i = 0
    while i < len(raw):
        ch = raw[i]
        if ch == "'":
            if in_quote and i + 1 < len(raw) and raw[i + 1] == "'":
                cur.append("''")
                i += 2
                continue
            in_quote = not in_quote
            cur.append(ch)
        elif ch == "," and not in_quote:
            token = "".join(cur).strip()
            if token:
                parts.append(token)
            cur = []
        else:
            cur.append(ch)
        i += 1
    token = "".join(cur).strip()
    if token:
        parts.append(token)
    return parts


PARCEL_TAG_RE = re.compile(r"测量地号[A-Za-z0-9_-]+(?:、[A-Za-z0-9_-]+)*（([^）\n]{1,40})）")
_PARCEL_TAG_NON_CONTENT_RE = re.compile(r"[0-9.\s、]|亩|平方米|㎡|棵|株|座|穴")
_PARCEL_TAG_HAN_RUN_RE = re.compile(r"[\u4e00-\u9fa5]{2,}")


def _parcel_tag_has_person_or_amount(text: str) -> bool:
    """测量地号后的中文括注是否夹带人名或金额；纯面积/数量括注放行。"""
    for match in PARCEL_TAG_RE.finditer(text):
        inner = match.group(1)
        if "元" in inner:
            return True
        if _PARCEL_TAG_HAN_RUN_RE.search(_PARCEL_TAG_NON_CONTENT_RE.sub("", inner)):
            return True
    return False


def _visible_col_letters(ws, first: str = "A", last: str = "BK") -> list[str]:
    """[first..last] 区间内未被隐藏的列字母（按列序）。"""
    lo, hi = column_index_from_string(first), column_index_from_string(last)
    return [get_column_letter(i) for i in range(lo, hi + 1) if not _is_col_hidden(ws, get_column_letter(i))]


def _expected_detail_print_runs(ws) -> int:
    """按生成器同一套分区规则，算出这张明细表应当有几段打印区域。

    与 build_audit_table 共用 `LAND_DET_PRINT_SECTIONS` / `LAND_DET_TAIL` / `_section_print_runs`，
    不另立一套坐标；无法导入生成器时返回 0（视为无法判定，不误报）。
    """
    if not LAND_DET_PRINT_SECTIONS or _section_print_runs is None:
        return 0
    try:
        runs = _section_print_runs(
            _visible_col_letters(ws, "A", "BK"),
            LAND_DET_PRINT_SECTIONS,
            tail_section=LAND_DET_TAIL,
        )
    except Exception:  # pragma: no cover - 结构异常时宁可放过也不误判
        return 0
    return len(runs)


def _print_title_rows_includes_row1(ws) -> bool:
    raw = str(getattr(ws, "print_title_rows", "") or "").replace("$", "").strip()
    if not raw:
        return False
    for seg in raw.split(","):
        seg = seg.strip()
        if m := re.fullmatch(r"(\d+)(?::(\d+))?", seg):
            r1 = int(m.group(1))
            r2 = int(m.group(2) or r1)
            if min(r1, r2) <= 1 <= max(r1, r2):
                return True
    return False


def _is_valid_money_format(fmt: str, allowed_decimals: set[int]) -> bool:
    s = (fmt or "").strip()
    if not s or s.lower() == "general" or s == "@":
        return False
    sections: list[str] = []
    cur: list[str] = []
    in_dq = False
    i = 0
    while i < len(s):
        ch = s[i]
        if ch == "\\" and i + 1 < len(s):
            cur.append(s[i : i + 2])
            i += 2
            continue
        if ch == '"':
            in_dq = not in_dq
            cur.append(ch)
        elif ch == ";" and not in_dq:
            sections.append("".join(cur))
            cur = []
        else:
            cur.append(ch)
        i += 1
    sections.append("".join(cur))

    checked = 0
    for idx, sec in enumerate(sections[:3]):
        cleaned = re.sub(r'"[^"]*"', "", sec)
        cleaned = re.sub(r"\[[^\]]*\]", "", cleaned)
        cleaned = re.sub(r"\\.", "", cleaned)
        cleaned = re.sub(r"_.", "", cleaned)
        if not cleaned.strip():
            if idx == 0:
                return False
            continue
        if "%" in cleaned:
            return False
        if not re.search(r"[0#]", cleaned):
            # Only acceptable as zero placeholder (3rd section) or blank spacer, not positive money format
            if idx == 0:
                return False
            continue
        checked += 1
        dec_parts = re.findall(r"\.([0#]+)", cleaned)
        if len(dec_parts) != 1:
            return False
        dec = dec_parts[0]
        if "#" in dec or len(dec) not in allowed_decimals:
            return False
        # Ensure no extra decimal point or digits after another dot
        if cleaned.count(".") != 1:
            return False
    return checked >= 1


TICKS = {"√", "✔", "✓"}
VALID_CHECKLIST_MARKS = TICKS | {"×", "✗", "✕", "/", "／", "-", "—"}
EXCEL_ERRORS = {"#REF!", "#VALUE!", "#NAME?", "#N/A", "#DIV/0!", "#NUM!", "#NULL!"}
PLACEHOLDER_RE = re.compile(r"【[^】\n]*】")
SEG_BATCH_RE = re.compile(r"([^\s，。；：:/\\（(]+?)段第([一二三四五六七八九十百零\d]+)批")
GENERIC_BATCH_RE = re.compile(r"([^\s，。；：:/\\（(]+?)第([一二三四五六七八九十百零\d]+)批")
AMT_LINE_RE = re.compile(r"^(送审金额|审核金额|核减金额)：(.+?)（￥([\d,]+(?:\.\d+)?)）\s*$")
FEE_LINE_RE = re.compile(r"送审金额为([\d,]+(?:\.\d+)?)元[，,]审核金额为([\d,]+(?:\.\d+)?)元")
CHINESE_DATE_RE = re.compile(r"^[○零一二三四五六七八九]{4}年[一二三四五六七八九十]+月[一二三四五六七八九十]+日$")
ARABIC_DATE_RE = re.compile(r"^\d{4}年\d{1,2}月\d{1,2}日$")
SUBITEM_RE = re.compile(r"^[（(][一二三四五六七八九十]+[)）]")
PENDING_OPINION_RE = re.compile(r"^[（(]?(?:合规性审查意见|初审意见|审核意见)?待补充[)）]?[。.]?$")
OBJ_RE = re.compile(r"[A-Z]{2,}[A-Z0-9-]*\d+")
OPINION_REF_BLOCK_RE = re.compile(
    r"((?:审核|初审)意见|合规性审查|补偿费用审核|意见)?\s*([（(])?\s*"
    r"(第\d+(?:[至到-]\d+)?(?:[、,，]\s*(?:第)?\d+(?:[至到-]\d+)?)*条)\s*([)）])?"
)
VACUOUS_REASON_RE = re.compile(
    r"^(?:主要)?(?:核[增减])?原因(?:待核实?|不明|未明|略|详见[^。；]{0,20})[。.]?$|"
    r"^(?:详见|见)(?:原件|扫描件|附表|明细|汇总表|底稿)[^。；]{0,12}[。.]?$"
)
SUBSTANTIVE_REASON_RE = re.compile(
    r"扣除|扣减|剔除|核减|核增|调整|重算|超限|超标|重复|漏计|补计|不予|更正|"
    r"单价|标准|面积|数量|红线|按|详见(?:合规性审查|审核)?意见第\d+条|^\d+[.、．]"
)
LAND_SUM_MONEY_COLS = ("F", "I", "J", "M", "P", "Q", "T", "W", "Z", "AC", "AD", "AE", "AF")
LAND_DET_MONEY_COLS = (
    "K", "N", "O", "X", "AA", "AB", "AC", "AG", "AJ", "AK",
    "AO", "AR", "AS", "AT", "AZ", "BF", "BG", "BH", "BI", "BJ",
)
BUILDING_SUM_MONEY_COLS = ("E", "F", "G")
BUILDING_DET_MONEY_COLS = ("K", "N", "O")
GRAVE_SUM_MONEY_COLS = ("D", "F", "G")
GRAVE_DET_MONEY_COLS = ("I", "L", "M")
# 分类与辅助字段的关键词（用于按实际表头建栏目映射，不再按固定坐标猜）
LAND_CATEGORY_TOKENS = (
    ("tree", ("竹果木",)),
    ("pond", ("水面", "鱼塘")),
    ("crop", ("基础青苗", "青苗")),
    ("land", ("征地及留用地", "征地补偿", "留用地", "土地补偿")),
    ("total", ("补偿金额合计", "合计金额", "核增减")),
)
AUX_HEADER_TOKENS = ("林木送审地类归属", "林木审核地类归属", "计量单位", "汇总对应", "地类/汇总类别", "地类／汇总类别", "留用地比例")
AUX_MIN_COLUMN = 27  # AA 之后的栏目才可能是辅助区，避免把正文 单位/备注 当成辅助列
# 货币式安置或按人口/户数计价的批次才触发主屋资格材料核对（不含普通附着物批次）
HOUSE_TRIGGER_RE = re.compile(r"货币式?安置|安置面积|临时安置|搬迁费|搬迁补助|安置人口")
W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
# 明细表按大分区切打印段：与 build_audit_table 共用同一套分区与合并规则，
# 门禁判定的“预期段数”必须和生成器实际写出的段数一致，不能另立一套坐标。
try:  # 允许单独运行本文件（脚本目录未必在 sys.path 首位）
    from build_audit_table import (
        LAND_DET_PRINT_SECTIONS,
        LAND_DET_TAIL,
        _section_print_runs,
    )
except ImportError:  # pragma: no cover - 只在 import 路径异常时兜底
    LAND_DET_PRINT_SECTIONS = ()
    LAND_DET_TAIL = None
    _section_print_runs = None


class LintCollector:
    def __init__(self, batch_name: str):
        self.batch = batch_name
        self.items: list[dict] = []

    def add(self, area: str, severity: str, code: str, message: str, location: str = "") -> None:
        self.items.append({
            "batch": self.batch,
            "area": area,
            "severity": severity,
            "code": code,
            "message": message,
            "location": location,
        })

    def error(self, area: str, code: str, message: str, location: str = "") -> None:
        self.add(area, "ERROR", code, message, location)

    def warn(self, area: str, code: str, message: str, location: str = "") -> None:
        self.add(area, "WARN", code, message, location)


def _is_ignored(name: str) -> bool:
    low = name.lower()
    return (
        low.startswith("~$")
        or low.startswith("backup")
        or low.endswith(".tmp")
        or low in {"__pycache__", ".git", ".local"}
    )


def discover_batches(target: Path, scope: str = "batch") -> list[Path]:
    def has_audit_or_checklist_xlsx(folder: Path) -> bool:
        for f in folder.iterdir():
            if not f.is_file() or _is_ignored(f.name):
                continue
            if f.suffix.lower() == ".xlsx" and ("审核表" in f.name or "符合性核查表" in f.name):
                return True
        return False

    def has_deliverable(folder: Path) -> bool:
        for f in folder.iterdir():
            if not f.is_file() or _is_ignored(f.name):
                continue
            if f.suffix.lower() == ".docx" or (
                f.suffix.lower() == ".xlsx" and ("审核表" in f.name or "符合性核查表" in f.name)
            ):
                return True
        return False

    if not target.is_dir():
        raise ValueError(f"Target directory does not exist: {target}")

    if scope == "review":
        if has_deliverable(target):
            return [target]
        batches = []
        for sub in sorted(target.rglob("*")):
            if not sub.is_dir():
                continue
            if any(_is_ignored(part) for part in sub.relative_to(target).parts):
                continue
            if has_deliverable(sub):
                batches.append(sub)
        return batches

    if has_audit_or_checklist_xlsx(target):
        return [target]

    xlsx_batches: list[Path] = []
    doc_only_dirs: list[Path] = []
    for root_str, dirnames, _ in os.walk(target):
        dirnames[:] = sorted(d for d in dirnames if not _is_ignored(d))
        cur = Path(root_str)
        if cur == target:
            continue
        if has_audit_or_checklist_xlsx(cur):
            xlsx_batches.append(cur)
            dirnames[:] = []
        elif has_deliverable(cur):
            doc_only_dirs.append(cur)

    all_found = xlsx_batches + doc_only_dirs
    kept_doc_only = [
        d for d in doc_only_dirs
        if not any(d in other.parents for other in all_found if other != d)
    ]
    found = sorted(xlsx_batches + kept_doc_only)
    if found:
        return found
    if has_deliverable(target):
        return [target]
    return []


def _extract_batch_id(
    text: str,
    segments: list[str],
    project_names: tuple[str, ...] = (),
) -> tuple[str, str] | None:
    m = SEG_BATCH_RE.search(text)
    if m:
        raw_seg, no = m.group(1), m.group(2)
        for seg in segments:
            s = seg[:-1] if seg.endswith("段") else seg
            if s and raw_seg.endswith(s):
                return s, no
        cleaned = raw_seg
        for pname in sorted((p for p in project_names if p), key=len, reverse=True):
            if pname in cleaned:
                cleaned = cleaned.split(pname, 1)[-1]
        cleaned = re.sub(r"^(?:我公司)?(?:对|关于)", "", cleaned)
        return (cleaned or raw_seg), no
    m2 = GENERIC_BATCH_RE.search(text)
    if m2:
        return m2.group(1), m2.group(2)
    return None


def _same_batch(expected: tuple[str, str] | None, found: tuple[str, str]) -> bool:
    if not expected:
        return True
    eseg, eno = expected
    fseg, fno = found
    if eno != fno:
        return False
    return fseg.endswith(eseg) or eseg.endswith(fseg)


def _strip_header_codes(raw: str) -> str:
    s = raw or ""
    s = re.sub(r"&[LCR]", "", s)
    s = re.sub(r'&"[^"]*"', "", s)
    s = re.sub(r"&\d+", "", s)
    return s.strip()


def _header_xml_texts(path: Path) -> list[tuple[str, str]]:
    out = []
    with zipfile.ZipFile(path) as z:
        for name in sorted(z.namelist()):
            if re.match(r"xl/worksheets/sheet\d+\.xml$", name):
                text = z.read(name).decode("utf-8", errors="replace")
                for m in re.finditer(r"<oddHeader>(.*?)</oddHeader>", text, re.S):
                    out.append((name, _strip_header_codes(m.group(1))))
    return out


def _detect_stage(opinion_path: Path | None, paras: list[str], forced: str) -> str:
    if forced != "auto":
        return forced.upper()
    joined = "\n".join(paras)
    if "一、项目基本情况" in joined or "（一）合规性审查" in joined or "送审金额：" in joined:
        return "PAYMENT"
    if opinion_path and "初审" in opinion_path.name:
        return "INITIAL"
    return "PAYMENT"


def house_requirement_gaps(profile: dict, texts: list[str]) -> list[dict]:
    """主屋资格/安置人口材料的内部审核需求映射。

    只在批次本身出现货币式安置或按人口、户数计价的表述时生效，逐项指出“已点名”与
    “仍待核”的材料；不往核查表插行，也不改母版行号索引，供体检器与阶段一汇报共同消费。
    """
    requirements = (profile.get("checklist") or {}).get("house_requirements") or []
    joined = "\n".join(t or "" for t in texts)
    if not requirements or not HOUSE_TRIGGER_RE.search(joined):
        return []
    gaps = []
    for req in requirements:
        patterns = [p for p in (req.get("patterns") or []) if p]
        covered = any(p in joined for p in patterns)
        gaps.append({
            "id": req.get("id", ""),
            "label": req.get("label", ""),
            "evidence": req.get("evidence", ""),
            "source": req.get("source", ""),
            "named": covered,
        })
    return gaps


def _find_total_row(ws) -> int | None:
    for r in range(1, ws.max_row + 1):
        # “合  计：”“合  计”与“合计”同义，表格软件常按列宽自动加空格或冒号
        if re.sub(r"[\s:：]+", "", str(ws.cell(r, 1).value or "")) == "合计":
            return r
    return None


def _header_rows(ws, max_rows: int = 8, max_cols: int = 90) -> list[int]:
    """Rows belonging to the header block: after the title row, before the first data row."""
    rows: list[int] = []
    for r in range(1, max_rows + 1):
        vals = [str(ws.cell(r, c).value or "").strip() for c in range(1, min(ws.max_column, max_cols) + 1)]
        non_empty = [v for v in vals if v]
        if not non_empty:
            continue
        if any(v.startswith("=") for v in non_empty):
            break
        first = str(ws.cell(r, 1).value or "").strip()
        if re.fullmatch(r"[\d.]+", first) or re.fullmatch(r"[A-Za-z][A-Za-z0-9\-_]{2,}", first):
            break  # first data row (地号/编号 or 序号数字)
        if first == "合计":
            break
        if r == 1 and len(non_empty) == 1:
            continue  # 合并通栏标题
        rows.append(r)
    return rows


def _header_column_paths(ws, max_rows: int = 8, max_cols: int = 90) -> dict[str, list[str]]:
    """Column letter -> header parts (top-down) built from the table's real merged header."""
    header_rows = _header_rows(ws, max_rows=max_rows, max_cols=max_cols)
    if not header_rows:
        return {}
    lookup: dict[tuple[int, int], str] = {}
    for rng in ws.merged_cells.ranges:
        top = ws.cell(rng.min_row, rng.min_col).value
        text = re.sub(r"\s+", "", str(top or ""))
        if not text:
            continue
        for rr in range(rng.min_row, rng.max_row + 1):
            if rr not in header_rows:
                continue
            for cc in range(rng.min_col, min(rng.max_col, max_cols) + 1):
                lookup[(rr, cc)] = text
    paths: dict[str, list[str]] = {}
    for c in range(1, min(ws.max_column, max_cols) + 1):
        parts: list[str] = []
        for r in header_rows:
            text = lookup.get((r, c))
            if text is None:
                text = re.sub(r"\s+", "", str(ws.cell(r, c).value or ""))
            if text and (not parts or parts[-1] != text):
                parts.append(text)
        if parts:
            paths[get_column_letter(c)] = parts
    return paths


def _column_roles(parts: list[str]) -> dict[str, bool]:
    """Classify one column from its header path: category / money / standard / area / qty / aux."""
    full = "/".join(parts)
    leaf = parts[-1] if parts else ""
    category = ""
    for cat, tokens in LAND_CATEGORY_TOKENS:
        if any(t in full or t in leaf for t in tokens):
            category = cat
            break
    is_standard = ("标准" in leaf) or ("单价" in leaf)
    is_area = "面积" in leaf
    is_qty = "数量" in leaf or "穴数" in leaf or "棵数" in leaf or "株数" in leaf
    is_money = ("金额" in full or ("元" in leaf and "标准" not in leaf)) and not (is_standard or is_area or is_qty)
    is_aux = any(t in full for t in AUX_HEADER_TOKENS)
    return {
        "category": category, "money": is_money, "standard": is_standard,
        "area": is_area, "qty": is_qty, "aux": is_aux,
    }


def _audit_column_map(ws, *, kind: str) -> dict:
    """Build the layout map for one audit sheet using its real header and merged areas."""
    paths = _header_column_paths(ws)
    columns: dict[str, dict] = {}
    for col, parts in paths.items():
        roles = _column_roles(parts)
        roles["header"] = "/".join(parts)
        roles["parts"] = list(parts)
        roles["index"] = column_index_from_string(col)
        columns[col] = roles
    cats: dict[str, list[str]] = {}
    for col, roles in columns.items():
        if roles["aux"]:
            continue  # 辅助列不参与业务类别判定
        if roles["category"] and roles["category"] != "total":
            cats.setdefault(roles["category"], []).append(col)
    totals = [col for col, roles in columns.items() if roles["category"] == "total"]
    money = [col for col, roles in columns.items() if roles["money"]]
    aux = [col for col, roles in columns.items()
           if roles["aux"] and roles["index"] >= AUX_MIN_COLUMN]
    aux.sort(key=lambda c: columns[c]["index"])
    submitted_cols = [c for c in money if "送审" in columns[c]["header"]]
    audited_cols = [c for c in money if "审核" in columns[c]["header"]]
    known = bool(cats) or bool(money)
    return {
        "sheet": ws.title,
        "columns": columns,
        "categories": cats,
        "total": totals,
        "money": money,
        "aux": aux,
        "submitted": submitted_cols,
        "audited": audited_cols,
        "layout_known": known,
        "kind": kind,
    }



def _to_dec(val) -> Decimal | None:
    if val is None or val == "":
        return None
    if isinstance(val, (int, float)):
        return Decimal(str(val))
    s = str(val).strip().replace(",", "")
    if not s or s.startswith("="):
        return None
    try:
        return Decimal(s)
    except InvalidOperation:
        return None


def _extract_subitem_amount(text: str) -> Decimal | None:
    m_tot = re.findall(r"合计([\d,]+\.\d{2})元", text)
    if m_tot:
        return _to_dec(m_tot[-1])
    m_comp = re.findall(r"补偿([\d,]+\.\d{2})元", text)
    if m_comp:
        return _to_dec(m_comp[-1])
    head = text.split("，其中", 1)[0]
    m_any = re.findall(r"([\d,]+\.\d{2})元", head)
    if m_any:
        return _to_dec(m_any[-1])
    return None


def _check_names_and_grammar(
    lc: LintCollector,
    identity: tuple[str, str] | None,
    segments: list[str],
    project_names: tuple[str, ...],
    surfaces: list[tuple[str, str]],
    forbidden_terms: list[str],
    all_texts: list[tuple[str, str]],
) -> None:
    surface_keys = {(loc, text) for loc, text in surfaces}
    for loc, text in all_texts:
        if PLACEHOLDER_RE.search(text):
            lc.error("names", "UNRESOLVED_PLACEHOLDER", f"存在未替换占位符: {PLACEHOLDER_RE.search(text).group(0)}", loc)
        if loc.startswith("核查表!") or (loc, text) in surface_keys:
            for m in SEG_BATCH_RE.finditer(text):
                found = _extract_batch_id(m.group(0), segments, project_names)
                if found and not _same_batch(identity, found):
                    lc.error("names", "CROSS_BATCH", f"疑似串批残留: {m.group(0)}", loc)

    for loc, text in surfaces:
        for term in forbidden_terms:
            if term in text:
                lc.error("names", "FORBIDDEN_NAME_TERM", f"名称含本项目禁用词 '{term}': {text[:60]}", loc)
        if "征收土地、基础青苗补偿" in text:
            lc.error("names", "BAD_CONJUNCTION_2", "两项并列应写'征收土地及基础青苗补偿'，不应使用'、'", loc)
        if "征收土地及基础青苗及地上竹果木" in text:
            lc.error("names", "BAD_CONJUNCTION_3", "三项并列应写'征收土地、基础青苗及地上竹果木'", loc)


def _inspect_audit_workbook(lc: LintCollector, audit_path: Path, profile: dict) -> dict:
    info = {
        "kind": "unknown",
        "has_land_crop": False,
        "has_pond": False,
        "has_tree": False,
        "submitted": None,
        "audited": None,
        "sheet_titles": set(),
        "sheet_headers": set(),
    }
    wb_f = load_workbook(audit_path, data_only=False)
    wb_v = load_workbook(audit_path, data_only=True)
    try:
        names = wb_f.sheetnames
        info["sheet_titles"] = set(names)
        if any("坟墓" in n for n in names):
            info["kind"] = "grave"
        elif any("构建物" in n or "构筑物" in n or "房屋" in n for n in names):
            info["kind"] = "building"
        else:
            det_cand = wb_f["补偿审核明细表"] if "补偿审核明细表" in names else None
            if det_cand is not None:
                hdr_blob = " ".join(
                    str(det_cand.cell(rr, cc).value or "")
                    for rr in range(1, 6)
                    for cc in range(1, min(det_cand.max_column, 20) + 1)
                )
                if "墓号" in hdr_blob:
                    info["kind"] = "grave"
                elif any(k in hdr_blob for k in ("地号", "征地", "留用地")):
                    info["kind"] = "land"
                elif det_cand.max_column <= 20 and any(
                    k in hdr_blob for k in ("构建物", "构筑物", "建筑物", "檐高", "房屋", "补偿项目", "项目名称")
                ):
                    info["kind"] = "building"
                elif det_cand.max_column > 20 and "补偿审核汇总表" in names:
                    info["kind"] = "land"
        if info["kind"] == "unknown":
            lc.warn("audit_table", "UNKNOWN_AUDIT_KIND", "未能从工作表名或表头结构识别审核表类别", audit_path.name)

        # 按实际表头／合并区域建栏目映射：金额、数量、类别、辅助字段都以此为准。
        column_maps = {
            name: _audit_column_map(wb_f[name], kind=info["kind"])
            for name in names
            if not name.startswith("打印_")
        }
        info["column_maps"] = column_maps
        info["categories_known"] = bool(
            any((column_maps[n].get("categories") or {}) for n in column_maps)
        )
        det_name = (
            "补偿审核明细表" if "补偿审核明细表" in names
            else next((n for n in names if "明细" in n and not n.startswith("打印_")), None)
        )
        sum_name_early = (
            "补偿审核汇总表" if "补偿审核汇总表" in names
            else next((n for n in names if "汇总" in n and not n.startswith("打印_")), None)
        )

        raw_hdrs = dict(_header_xml_texts(audit_path))
        expected_body_sz = profile.get("summary_table", {}).get("body_font_size_pt", 12)
        expected_hdr_sz = profile.get("summary_table", {}).get("header_font_size_pt", 22)
        allowed_money_decimals = {
            int(x) for x in profile.get("summary_table", {}).get("allowed_money_decimals", [2])
        }

        for idx, name in enumerate(names):
            ws_f = wb_f[name]
            ws_v = wb_v[name]
            if name.startswith("打印_"):
                continue

            total_row = _find_total_row(ws_f)
            pa = ws_f.print_area
            raw_areas = pa if isinstance(pa, list) else ([str(pa)] if pa else [])
            areas = []
            for entry in raw_areas:
                areas.extend(_split_print_areas(str(entry)))
            min_print_row = None
            max_print_row = 0
            for area in areas:
                ref = area.split("!")[-1].replace("$", "")
                try:
                    _, r1, _, r2 = range_boundaries(ref)
                    min_print_row = r1 if min_print_row is None else min(min_print_row, r1)
                    max_print_row = max(max_print_row, r2)
                except Exception:
                    pass

            # 打印缩放口径：百分比 scale 与 fitToPage 互斥，只能留一种；
            # fitToPage=True 时必须有 fitToWidth(=1)，否则是「按页数收缩但没给宽度」的未定态。
            if ws_f.sheet_state == "visible":
                fit_to_page = bool(getattr(ws_f.sheet_properties.pageSetUpPr, "fitToPage", False))
                if fit_to_page and ws_f.page_setup.scale is not None:
                    lc.error(
                        "audit_table",
                        "CONFLICTING_PAGE_SETUP",
                        f"{name} 同时设置 fitToPage=True 与百分比缩放 {ws_f.page_setup.scale}%；"
                        "打印时按页数收缩优先，百分比被忽略，会把明细表挤成碎页",
                        audit_path.name,
                    )
                if fit_to_page and not (ws_f.page_setup.fitToWidth or 0) > 0:
                    lc.error(
                        "audit_table",
                        "MISSING_FIT_TO_WIDTH",
                        f"{name} fitToPage=True 但 fitToWidth={ws_f.page_setup.fitToWidth}，"
                        "单页宽未确定，打印结果不可预期",
                        audit_path.name,
                    )

            a1 = str(ws_f["A1"].value or "").strip()
            if a1:
                info["sheet_headers"].add(a1)
            hdr = _strip_header_codes(str(ws_f.oddHeader.center.text or ""))
            row1_printed = (not bool(ws_f.row_dimensions[1].hidden)) and (
                min_print_row == 1 or _print_title_rows_includes_row1(ws_f)
            )
            if hdr:
                info["sheet_headers"].add(hdr)
                if a1 and hdr != a1:
                    lc.error("audit_table", "HEADER_MISMATCH", f"{name} 页眉({hdr})与 A1({a1})不一致", audit_path.name)
                if ws_f.oddHeader.center.size and abs(float(ws_f.oddHeader.center.size) - expected_hdr_sz) > 0.5:
                    lc.error("audit_table", "HEADER_FONT_SIZE", f"{name} 页眉字号为 {ws_f.oddHeader.center.size}，应为 {expected_hdr_sz}", audit_path.name)
                if a1 and row1_printed:
                    lc.error("audit_table", "DOUBLE_TITLE", f"{name} 同时设置居中页眉且第1行标题可打印({areas})", audit_path.name)
            elif not (a1 and row1_printed):
                lc.error("audit_table", "MISSING_HEADER", f"{name} 缺少居中页眉或可打印 A1 标题", audit_path.name)

            if a1 and ws_f["A1"].font and ws_f["A1"].font.sz and abs(float(ws_f["A1"].font.sz) - expected_hdr_sz) > 0.5:
                lc.error("audit_table", "A1_FONT_SIZE", f"{name}!A1 字号为 {ws_f['A1'].font.sz}，应为 {expected_hdr_sz}", audit_path.name)

            if total_row:
                if not areas or max_print_row < total_row:
                    lc.error("audit_table", "PRINT_AREA_SHORT", f"{name} 打印区域({areas})未包含合计行(第{total_row}行)", audit_path.name)

                # Font size uniformity in body (between row 3/4/6 and total_row)
                start_r = 3 if (info["kind"] == "grave" and "汇总" in name) else (6 if info["kind"] == "land" else 4)
                font_sizes = set()
                for r in range(start_r, total_row + 1):
                    if ws_f.row_dimensions[r].hidden:
                        continue
                    for c in range(1, min(ws_f.max_column, 64) + 1):
                        cell = ws_f.cell(r, c)
                        if cell.value not in (None, "") and cell.font and cell.font.sz:
                            font_sizes.add(float(cell.font.sz))
                if len(font_sizes) > 1:
                    lc.warn("audit_table", "MIXED_FONT_SIZE", f"{name} 正文字号不统一: {sorted(font_sizes)}", audit_path.name)

            if ws_f.sheet_state == "visible":
                cmap = column_maps.get(name) or {"money": [], "layout_known": False}
                m_start = 6 if "汇总" in name else 4
                if info["kind"] == "grave":
                    m_start = 3 if "汇总" in name else next(
                        (rr for rr in range(1, 6) if str(ws_f[f"A{rr}"].value or "").strip() == "墓号"), 3
                    ) + 1
                money_cols = tuple(cmap.get("money") or ())
                if not cmap.get("layout_known"):
                    lc.error(
                        "audit_table",
                        "UNKNOWN_AUDIT_LAYOUT",
                        f"{name} 未能按实际表头识别金额/数量/类别栏目，金额格式与分类判定待核（不默认按固定坐标或“无该类”）",
                        audit_path.name,
                    )
                if money_cols:
                    m_end = total_row or ws_f.max_row
                    bad_fmt = []
                    for mcol in money_cols:
                        if _is_col_hidden(ws_f, mcol):
                            continue
                        for mr in range(m_start, m_end + 1):
                            if ws_f.row_dimensions[mr].hidden:
                                continue
                            cf = ws_f[f"{mcol}{mr}"]
                            cv = ws_v[f"{mcol}{mr}"]
                            if cf.value in (None, ""):
                                continue
                            is_text_num = (
                                isinstance(cf.value, str)
                                and not cf.value.startswith("=")
                                and _to_dec(cf.value) is not None
                            )
                            is_active = (
                                mr == total_row
                                or isinstance(cf.value, (int, float))
                                or isinstance(cv.value, (int, float))
                                or is_text_num
                                or (
                                    isinstance(cf.value, str)
                                    and cf.value.startswith("=")
                                    and any(ws_f.cell(mr, kc).value not in (None, "") for kc in (1, 2, 3))
                                )
                            )
                            if not is_active:
                                continue
                            if is_text_num:
                                bad_fmt.append(f"{mcol}{mr}(文本数字)")
                                continue
                            fmt = str(cf.number_format or "")
                            if not _is_valid_money_format(fmt, allowed_money_decimals):
                                bad_fmt.append(f"{mcol}{mr}({fmt})")
                    if bad_fmt:
                        sample = "、".join(bad_fmt[:5])
                        lc.error(
                            "audit_table",
                            "MONEY_NUMBER_FORMAT",
                            f"{name} 有 {len(bad_fmt)} 个金额单元格未设为规范小数位({sorted(allowed_money_decimals)}): {sample}",
                            audit_path.name,
                        )

                # 土地多分区明细表：预期每段各起一页时，不允许残留手工分列符，
                # 也不允许把多段并成一段整表（Excel 会按窗口自动横切，出现半列宽碎页）。
                expected_runs = 0
                if info["kind"] == "land" and det_name and name == det_name and cmap.get("layout_known"):
                    expected_runs = _expected_detail_print_runs(ws_f)
                if expected_runs > 1:
                    breaks = list(getattr(ws_f.col_breaks, "brk", []) or [])
                    if breaks:
                        lc.error(
                            "audit_table",
                            "UNEXPECTED_COL_BREAKS",
                            f"{name} 按可见分区应分 {expected_runs} 段打印，仍残留 {len(breaks)} 个手动分列符"
                            f"（列 {', '.join(str(getattr(b, 'id', b)) for b in breaks[:5])}），会造成额外碎页",
                            audit_path.name,
                        )
                    if areas and len(areas) < expected_runs:
                        lc.error(
                            "audit_table",
                            "DETAIL_SINGLE_PRINT_RUN",
                            f"{name} 按可见分区应分 {expected_runs} 段打印区域，实际只有 {len(areas)} 段"
                            f"（{areas[:3]}）；退化成整表单段会让 Excel 自动横切大分区，出现半列宽碎页",
                            audit_path.name,
                        )

            # Error values & missing cache
            missing_cache = 0
            for r in range(1, ws_f.max_row + 1):
                for c in range(1, min(ws_f.max_column, 70) + 1):
                    vf = ws_f.cell(r, c).value
                    cell_v = ws_v.cell(r, c)
                    vv = cell_v.value
                    if (isinstance(vf, str) and vf in EXCEL_ERRORS) or (isinstance(vv, str) and vv in EXCEL_ERRORS):
                        lc.error("audit_table", "EXCEL_ERROR_VAL", f"{name}!R{r}C{c} 出现错误值 {vv or vf}", audit_path.name)
                    # 隐藏区域的残留公式也可能只表现为 #REF! 文本（缓存为空串），必须一并抓到；
                    # 缓存已是错误值的由上面的 EXCEL_ERROR_VAL 报，不再重复。
                    if (
                        isinstance(vf, str)
                        and vf.startswith("=")
                        and "#REF!" in vf
                        and not (isinstance(vv, str) and vv in EXCEL_ERRORS)
                    ):
                        lc.error(
                            "audit_table",
                            "BROKEN_FORMULA_REFERENCE",
                            f"{name}!{get_column_letter(c)}{r} 公式含失效引用 #REF!（隐藏栏同样检查）",
                            audit_path.name,
                        )
                    if isinstance(vf, str) and vf.startswith("=") and vv is None and cell_v.data_type != "str":
                        if total_row and r <= total_row and not ws_f.row_dimensions[r].hidden:
                            missing_cache += 1
            if missing_cache:
                lc.warn("audit_table", "MISSING_FORMULA_CACHE", f"{name} 有 {missing_cache} 个可见公式缺缓存值，请用 WPS/Excel 重算保存", audit_path.name)

            # Stray numbers on hidden/blank summary rows
            if "汇总" in name and total_row:
                data_start = 6 if info["kind"] == "land" else 3 if info["kind"] == "grave" else 4
                for r in range(data_start, total_row):
                    b_val = ws_f.cell(r, 2).value
                    c_val = ws_f.cell(r, 3).value
                    is_hidden = bool(ws_f.row_dimensions[r].hidden)
                    if is_hidden or (b_val in (None, "") and c_val in (None, "")):
                        for c in range(3, min(ws_f.max_column, 33) + 1):
                            nv = _to_dec(ws_v.cell(r, c).value)
                            if nv is not None and nv != Decimal("0"):
                                lc.error("audit_table", "STRAY_HIDDEN_VALUE", f"{name} 空/隐藏行第{r}行C{c}残留非零值 {nv}", audit_path.name)
                                break

        if info["kind"] == "land":
            det_name = (
                "补偿审核明细表"
                if "补偿审核明细表" in names
                else next((n for n in names if "明细" in n and not n.startswith("打印_")), None)
            )
            sum_name = (
                "补偿审核汇总表"
                if "补偿审核汇总表" in names
                else next(
                    (n for n in names if "汇总" in n and not n.startswith("打印_")),
                    next((n for n in names if n != det_name and not n.startswith("打印_")), None),
                )
            )
        if info["kind"] == "land":
            sum_name = sum_name_early or (
                "补偿审核汇总表"
                if "补偿审核汇总表" in names
                else next(
                    (n for n in names if "汇总" in n and not n.startswith("打印_")),
                    next((n for n in names if n != det_name and not n.startswith("打印_")), None),
                )
            )

            def _detail_columns(cmap: dict, category: str) -> list[str]:
                """排除板块小计栏（其父级表头是同一类别更细栏目的前缀，如“基础青苗补偿/送审/金额”）。"""
                cols = (cmap.get("categories") or {}).get(category) or []
                if not cols:
                    return []
                parents = {c: cmap["columns"][c]["parts"][:-1] for c in cols}
                out = []
                for c in cols:
                    parent = parents[c]
                    has_child_block = any(
                        o != c and parents[o] != parent and parents[o][: len(parent)] == parent
                        for o in cols
                    )
                    if not has_child_block:
                        out.append(c)
                return out

            def _sheet_has_values(sheet_name: str, category: str) -> bool:
                cm = column_maps.get(sheet_name) or {}
                cols = _detail_columns(cm, category)
                if not cols:
                    return False
                ws_vv = wb_v[sheet_name]
                ws_ff = wb_f[sheet_name]
                tot = _find_total_row(ws_ff) or ws_ff.max_row
                start = 6 if "汇总" in sheet_name else 4
                for r in range(start, tot):
                    if ws_ff.row_dimensions[r].hidden:
                        continue
                    for col in cols:
                        for ws_any in (ws_vv, ws_ff):
                            val = _to_dec(ws_any[f"{col}{r}"].value)
                            if val is not None and val > 0:
                                return True
                return False

            if det_name:
                det_f = wb_f[det_name]
                det_cmap = column_maps.get(det_name) or {}
                aux_cols = det_cmap.get("aux") or []
                if aux_cols:
                    for col in aux_cols:
                        if not _is_col_hidden(det_f, col):
                            lc.error(
                                "audit_table",
                                "AUX_COL_VISIBLE",
                                f"{det_name}辅助列 {col}（{det_cmap['columns'][col]['header']}）未隐藏",
                                audit_path.name,
                            )
                elif det_cmap.get("layout_known"):
                    lc.warn(
                        "audit_table",
                        "AUX_COLUMNS_NOT_FOUND",
                        f"{det_name} 未识别到辅助列（林木地类归属/计量单位/行政村对应/地类汇总类别），无法核对隐藏状态，请人工确认是否已删除或改名",
                        audit_path.name,
                    )
                for cat, key in (("crop", "has_land_crop"), ("pond", "has_pond"), ("tree", "has_tree")):
                    if _sheet_has_values(det_name, cat):
                        info[key] = True
            if sum_name:
                for cat, key in (("crop", "has_land_crop"), ("pond", "has_pond"), ("tree", "has_tree")):
                    if _sheet_has_values(sum_name, cat):
                        info[key] = True
                sum_v = wb_v[sum_name]
                sum_cmap = column_maps.get(sum_name) or {}
                sum_tot = _find_total_row(sum_v)
                sub_cols = [c for c in (sum_cmap.get("submitted") or [])
                            if not (sum_cmap["columns"][c]["category"] in {"crop", "pond", "tree", "land"})]
                aud_cols = [c for c in (sum_cmap.get("audited") or [])
                            if not (sum_cmap["columns"][c]["category"] in {"crop", "pond", "tree", "land"})]
                if sum_tot:
                    if sum_cmap.get("layout_known") and sub_cols and aud_cols:
                        info["submitted"] = _to_dec(sum_v[f"{sub_cols[-1]}{sum_tot}"].value)
                        info["audited"] = _to_dec(sum_v[f"{aud_cols[-1]}{sum_tot}"].value)
                    elif sum_cmap.get("layout_known"):
                        lc.warn(
                            "audit_table",
                            "AUDIT_TOTAL_COLUMN_PENDING",
                            f"{sum_name} 未能从表头定位“合计·送审/审核金额”栏，总额比对待核",
                            audit_path.name,
                        )
        elif info["kind"] in {"grave", "building"}:
            sum_name = next((n for n in names if "汇总" in n and not n.startswith("打印_")), None)
            if sum_name:
                sum_v = wb_v[sum_name]
                sum_cmap = column_maps.get(sum_name) or {}
                sum_tot = _find_total_row(sum_v)
                sub_cols = sum_cmap.get("submitted") or []
                aud_cols = sum_cmap.get("audited") or []
                # 只取最外层合计：有“合计/补偿金额合计”表头时优先它，避免取到分项
                if sum_tot and sub_cols and aud_cols:
                    info["submitted"] = _to_dec(sum_v[f"{sub_cols[0]}{sum_tot}"].value)
                    info["audited"] = _to_dec(sum_v[f"{aud_cols[0]}{sum_tot}"].value)
                elif sum_tot:
                    lc.warn(
                        "audit_table",
                        "AUDIT_TOTAL_COLUMN_PENDING",
                        f"{sum_name} 未能从表头定位“送审/审核金额”栏，总额比对待核",
                        audit_path.name,
                    )
    finally:
        wb_f.close()
        wb_v.close()
    return info


def _inspect_checklist(
    lc: LintCollector,
    comp_path: Path,
    stage: str,
    audit_info: dict,
    profile: dict,
) -> dict:
    res = {"cross_rows": [], "notes": [], "all_texts": [], "surfaces": []}
    wb = load_workbook(comp_path, data_only=False)
    try:
        if wb.active.title != "资料符合性核查表":
            lc.error("checklist", "WRONG_ACTIVE_SHEET", f"核查表默认激活表为 {wb.active.title}，应为 资料符合性核查表", comp_path.name)
        if "资料符合性核查表" not in wb.sheetnames:
            lc.error("checklist", "MISSING_MAIN_SHEET", "核查表缺少工作表 资料符合性核查表", comp_path.name)
            return res
        ws = wb["资料符合性核查表"]
        a1 = str(ws["A1"].value or "").strip()
        a3 = str(ws["A3"].value or "").strip()
        # 顶标题轻量补检：主工作表首行应有“资料符合性核查表”字样且可见。
        # 核查表顶标题可在打印页眉（母版默认 oddHeader.center）或首行单元格出现；
        # 两者均缺失时仅报 WARN，不破坏既有 0 ERROR 门槛。
        hdr_parts = [
            str(getattr(getattr(ws.oddHeader, side, None), "text", "") or "").strip()
            for side in ("left", "center", "right")
        ]
        header_title_hit = next((t for t in hdr_parts if "资料符合性核查表" in t), "")
        row1_title_hit = next(
            (
                str(ws.cell(1, c).value or "").strip()
                for c in range(1, min(ws.max_column, 8) + 1)
                if "资料符合性核查表" in str(ws.cell(1, c).value or "")
            ),
            "",
        )
        if not header_title_hit and not row1_title_hit:
            lc.warn(
                "checklist",
                "CHECKLIST_TITLE_MISSING",
                f"资料符合性核查表页眉及首行均未见“资料符合性核查表”标题（A1 现为 {a1 or '（空）'}），"
                "请在页眉或顶部补齐表名，便于打印与归档检索",
                comp_path.name,
            )
        elif ws.sheet_state != "visible" or (not header_title_hit and ws.row_dimensions[1].hidden):
            lc.warn(
                "checklist",
                "CHECKLIST_TITLE_HIDDEN",
                "资料符合性核查表标题所在首行或工作表被隐藏，打印/归档时看不到表名",
                comp_path.name,
            )
        res["surfaces"].extend([("核查表 A1", a1), ("核查表 A3", a3)])
        for r in range(1, ws.max_row + 1):
            for c in range(1, 7):
                v = ws.cell(r, c).value
                if isinstance(v, str) and v.strip():
                    res["all_texts"].append((f"核查表!R{r}C{c}", v.strip()))

        visible_rows = [r for r in range(7, 75) if not ws.row_dimensions[r].hidden]
        if stage == "PAYMENT":
            vis_initial = [r for r in visible_rows if 7 <= r <= 35]
            vis_payment = [r for r in visible_rows if 36 <= r <= 74]
            if vis_initial:
                lc.error("checklist", "INITIAL_BLOCK_VISIBLE", f"请款核查表未隐藏初审资料区(可见行: {vis_initial[:5]}...)", comp_path.name)
            if not vis_payment:
                lc.error("checklist", "PAYMENT_BLOCK_EMPTY", "请款核查表未显示审核资料区(第36-74行全隐藏)", comp_path.name)
            else:
                has_any_mark = any(
                    str(ws.cell(r, 4).value or "").strip() or str(ws.cell(r, 5).value or "").strip()
                    for r in vis_payment
                )
                if not has_any_mark:
                    lc.error("checklist", "PAYMENT_BLOCK_UNTICKED", "请款核查表审核资料区没有任何勾选", comp_path.name)

        scan_only = set(profile.get("checklist", {}).get("scan_only_rows", []))
        blank_item_rows = []
        for r in visible_rows:
            e = str(ws.cell(r, 4).value or "").strip()
            s = str(ws.cell(r, 5).value or "").strip()
            cname = str(ws.cell(r, 3).value or "").strip()
            b_val = ws.cell(r, 2).value
            b_str = str(b_val).strip() if b_val is not None else ""
            is_numbered_item = isinstance(b_val, int) or b_str.isdigit()
            if is_numbered_item:
                for col_lbl, val in (("D", e), ("E", s)):
                    if val and val not in VALID_CHECKLIST_MARKS:
                        lc.error(
                            "checklist",
                            "CHECKLIST_INVALID_MARK",
                            f"第{r}行({cname}) {col_lbl} 栏存在非法标记 {val!r}（只允许 √/×//）",
                            f"核查表!{col_lbl}{r}",
                        )
            if r in scan_only and e in TICKS and not s:
                lc.error("checklist", "SCAN_ROW_IN_ELECTRONIC", f"第{r}行({cname})属扫描件资料，误勾在电子版栏", comp_path.name)
            if "×" in {e, s}:
                res["cross_rows"].append((r, cname))
            if is_numbered_item and not e and not s:
                blank_item_rows.append((r, cname))
            note_txt = str(ws.cell(r, 6).value or "").strip()
            if note_txt:
                res["notes"].append((r, cname, note_txt))
        if blank_item_rows:
            desc = "、".join(f"第{r}行({cname})" for r, cname in blank_item_rows[:6])
            lc.error("checklist", "CHECKLIST_BLANK_ITEM_ROW", f"核查表可见资料行存在漏填(未填 √/×//): {desc}", comp_path.name)

        if visible_rows:
            last_vis = max(visible_rows)
            pa = str(ws.print_area or "").replace("$", "")
            m_pa = re.search(r":F(\d+)", pa)
            if not m_pa or int(m_pa.group(1)) < last_vis:
                lc.error("checklist", "CHECKLIST_PRINT_AREA", f"核查表打印区域({ws.print_area})未覆盖到末行 {last_vis}", comp_path.name)

        # Category consistency against audit table
        if audit_info["kind"] == "land" and not audit_info.get("categories_known", True):
            lc.warn(
                "category_consistency",
                "CATEGORY_LAYOUT_PENDING",
                "审核表栏目未能识别，竹果木/青苗/鱼塘类别与核查表联动待核（不默认“无该类”）",
                comp_path.name,
            )
        elif audit_info["kind"] == "land":
            if not audit_info["has_tree"]:
                vis_tree = [r for r in range(44, 51) if r in visible_rows]
                r48_val = str(ws.cell(48, 4).value or "") + str(ws.cell(48, 5).value or "")
                if vis_tree or any(t in r48_val for t in TICKS):
                    lc.error("category_consistency", "TREE_ROW_ON_NO_TREE", "本批无竹果木，但核查表竹果木区可见或误勾第48行", comp_path.name)
            if not audit_info["has_land_crop"] and profile.get("checklist", {}).get("hide_row39_when_no_land_crop", True):
                r39_val = str(ws.cell(39, 4).value or "") + str(ws.cell(39, 5).value or "")
                if 39 in visible_rows or any(t in r39_val for t in TICKS):
                    lc.error("category_consistency", "ROW39_NOT_HIDDEN", "本批无土地青苗，核查表第39行(基础青苗补偿协议书)应整行隐藏且不得勾选", comp_path.name)
        elif audit_info["kind"] == "grave":
            grave_vis = [r for r in range(67, 75) if r in visible_rows]
            if not grave_vis:
                lc.error("category_consistency", "GRAVE_BLOCK_HIDDEN", "坟墓批次未显示审核资料→三、迁移坟墓补偿资料(第67-74行)", comp_path.name)
    finally:
        wb.close()
    return res


def _extract_compliance_paras(paras: list[str], stage: str) -> tuple[bool, list[str]]:
    """Return (has_target_section, non_empty_body_paragraphs) for compliance/initial body."""
    if stage == "PAYMENT":
        i_start = next((i for i, t in enumerate(paras) if t.strip().startswith("（一）合规性审查")), None)
        if i_start is None:
            return False, []
        i_end = next(
            (i for i, t in enumerate(paras) if i > i_start and t.strip().startswith("（二）补偿费用审核")),
            len(paras),
        )
        return True, [p.strip() for p in paras[i_start + 1 : i_end] if p.strip()]
    if stage == "INITIAL":
        nonempty = [p.strip() for p in paras if p.strip()]
        if not nonempty:
            return True, []
        start_pos = 1
        end_pos = len(nonempty)
        if end_pos > start_pos and (ARABIC_DATE_RE.match(nonempty[-1]) or CHINESE_DATE_RE.match(nonempty[-1])):
            end_pos -= 1
        return True, nonempty[start_pos:end_pos]
    return False, []


def _check_duplicate_project_short(
    lc: LintCollector,
    paras: list[str],
    profile: dict,
) -> None:
    """拦截“项目全称 + 项目简称”在意见里重复。

    batch 若带项目简称（或全称）前缀，封面/金额页标题/正文标题/委托句/费用句会写成
    “项目全称”后紧跟“项目简称…”，读起来即全称、简称各出现一次。两种形态分别拦：
    1) 标题区（前 50 段）相邻两个非空段：前段恰为全称、后段以简称开头；
    2) 任意段落内全称后紧跟（允许可选空白）简称。
    """
    proj = profile.get("project") or {}
    full_name = str(proj.get("full_name") or "").strip()
    short_name = str(proj.get("short_name") or "").strip()
    if not full_name or not short_name or full_name == short_name:
        return
    if any(ch in full_name + short_name for ch in "【】"):
        return

    prev: tuple[int, str] | None = None
    for i, p in enumerate(paras[:50]):
        text = p.strip()
        if not text:
            continue
        if prev is not None and prev[1] == full_name and text.startswith(short_name):
            lc.error(
                "names",
                "DUPLICATE_PROJECT_SHORT_IN_OPINION",
                f"标题区相邻段落重复项目名称：第{prev[0]}段 '{prev[1]}' 后紧跟 '{text[:40]}'",
                f"Word!P{i}",
            )
        prev = (i, text)

    inline = re.compile(re.escape(full_name) + r"\s*" + re.escape(short_name))
    for i, p in enumerate(paras):
        if inline.search(p):
            lc.error(
                "names",
                "DUPLICATE_PROJECT_SHORT_IN_OPINION",
                f"同一段落内重复项目名称（全称+简称）：{p.strip()[:60]}",
                f"Word!P{i}",
            )


def _check_opinion(
    lc: LintCollector,
    doc_path: Path,
    stage: str,
    audit_info: dict,
    checklist_cross: list[tuple[int, str]],
    profile: dict,
    surfaces: list[tuple[str, str]],
    all_texts: list[tuple[str, str]],
    checklist_notes: list[tuple[int, str, str]] | None = None,
) -> None:
    doc = Document(str(doc_path))
    paras = [p.text for p in doc.paragraphs]
    for i, p in enumerate(paras):
        if p.strip():
            all_texts.append((f"Word!P{i}", p))

    # Extract title / cover / attachments surfaces
    for i, p in enumerate(doc.paragraphs):
        t = p.text.strip()
        if not t:
            continue
        if i <= 5 or (21 <= i <= 26) or (42 <= i <= 49) or t.startswith("受贵单位委托"):
            surfaces.append((f"Word!P{i}", t))

    if stage == "PAYMENT":
        # 项目全称后面又跟一次项目简称（batch 带前缀渲染）→ 封面/标题/费用句重复
        _check_duplicate_project_short(lc, paras, profile)

        # Title line splitting around "的审核意见"
        header_blob = doc_path.name + "\n" + "\n".join(paras[:47])
        is_three_item = ("青苗" in header_blob and "竹果木" in header_blob)
        title_end_indices = [i for i, p in enumerate(paras[:50]) if p.strip().endswith("的审核意见")]
        if not title_end_indices:
            lc.error("word_layout_and_money", "MISSING_OPINION_TITLE", "未找到以'的审核意见'结尾的标题行", doc_path.name)
        for i in title_end_indices:
            t = paras[i].strip()
            if is_three_item and t != "及地上竹果木补偿的审核意见":
                lc.error("word_layout_and_money", "BAD_TITLE_SPLIT_3", f"三项含竹果木标题第3行应为'及地上竹果木补偿的审核意见'，实为 '{t}'", f"Word!P{i}")
            elif not is_three_item and t != "的审核意见":
                lc.error("word_layout_and_money", "BAD_TITLE_SPLIT_2", f"两项/单类标题第3行应单独为'的审核意见'，实为 '{t}'", f"Word!P{i}")

        # Amounts & underlines
        amt_map = {}
        for i, p in enumerate(doc.paragraphs):
            raw = p.text
            t = raw.strip()
            m = AMT_LINE_RE.match(t)
            if m:
                label, up_actual, num_str = m.group(1), m.group(2), m.group(3)
                dec = _to_dec(num_str)
                amt_map[label] = dec
                if dec is not None:
                    expected_up = upper_money(dec)
                    norm_actual = up_actual.replace("圆", "元").replace("正", "整")
                    valid_ups = {expected_up}
                    if expected_up.endswith("角"):
                        valid_ups.add(expected_up + "整")
                    if norm_actual not in valid_ups:
                        lc.error("word_layout_and_money", "UPPERCASE_MISMATCH", f"{label}大写 '{up_actual}' 与数字 '{num_str}' 不符(应为 '{expected_up}')", f"Word!P{i}")
                ul_runs = [r.text for r in p.runs if r.font.underline and r.text.strip()]
                if not ul_runs or up_actual not in "".join(ul_runs) or num_str not in "".join(ul_runs):
                    lc.error("word_layout_and_money", "MISSING_AMOUNT_UNDERLINE", f"{label}缺少下划线或未同时覆盖大写与￥数额", f"Word!P{i}")

        sub = amt_map.get("送审金额")
        aud = amt_map.get("审核金额")
        red = amt_map.get("核减金额")
        if sub is None or aud is None:
            lc.error("word_layout_and_money", "MISSING_AMOUNT_LINES", "第二页缺少送审金额或审核金额行", doc_path.name)
        else:
            if red is not None and (sub - aud) != red and (aud - sub) != red:
                lc.error("word_layout_and_money", "AMOUNT_ARITH_MISMATCH", f"送审({sub})、审核({aud})与核减({red})不平", doc_path.name)
            if audit_info["submitted"] is not None and sub != audit_info["submitted"]:
                lc.error("word_layout_and_money", "TABLE_WORD_SUBMITTED_DIFF", f"Word送审金额({sub})与审核表合计({audit_info['submitted']})不一致", doc_path.name)
            if audit_info["audited"] is not None and aud != audit_info["audited"]:
                lc.error("word_layout_and_money", "TABLE_WORD_AUDITED_DIFF", f"Word审核金额({aud})与审核表合计({audit_info['audited']})不一致", doc_path.name)

        # Entrust sentence underline + eastAsia font
        ent_idx = next((i for i, p in enumerate(doc.paragraphs) if p.text.strip().startswith("受贵单位委托")), None)
        if ent_idx is None:
            lc.error("word_layout_and_money", "MISSING_ENTRUST_LINE", "缺少'受贵单位委托'段落", doc_path.name)
        else:
            ep = doc.paragraphs[ent_idx]
            if "请款资料" not in ep.text:
                lc.error("word_layout_and_money", "MISSING_QINGKUAN_WORDS", "委托句缺少'请款资料'四字", f"Word!P{ent_idx}")
            ul_text = "".join(r.text for r in ep.runs if r.font.underline)
            if not ul_text or "请款资料" not in ul_text:
                lc.error("word_layout_and_money", "MISSING_ENTRUST_UNDERLINE", "委托句批次及'请款资料'缺少下划线", f"Word!P{ent_idx}")
            for r in ep.runs:
                if not r.text:
                    continue
                rpr = r._element.rPr
                rfonts = rpr.find(f"{W_NS}rFonts") if rpr is not None else None
                ea = rfonts.get(f"{W_NS}eastAsia") if rfonts is not None else None
                if not ea or (r.font.name == "仿宋" and ea != "仿宋"):
                    lc.error("word_layout_and_money", "MISSING_EASTASIA_FONT", f"委托句 run {r.text!r} 缺少 w:eastAsia='仿宋'，可能回退宋体", f"Word!P{ent_idx}")
                    break

        # Overview breakdown sum check
        if sub is not None:
            try:
                i1 = next(i for i, t in enumerate(paras) if t.strip().startswith("一、项目基本情况"))
                i2 = next(i for i, t in enumerate(paras) if i > i1 and t.strip().startswith("二、审核依据"))
                part_sum = Decimal("0.00")
                has_parts = False
                for ptxt in paras[i1 + 1 : i2]:
                    s = ptxt.strip()
                    if not SUBITEM_RE.match(s):
                        continue
                    amt = _extract_subitem_amount(s)
                    if amt is None:
                        continue
                    if re.search(r"上述.*合计", s):
                        if amt != sub:
                            lc.error("word_layout_and_money", "OVERVIEW_TOTAL_MISMATCH", f"基本情况末尾合计({amt})与送审金额({sub})不一致", doc_path.name)
                    else:
                        has_parts = True
                        part_sum += amt
                if has_parts and part_sum != sub:
                    lc.error("word_layout_and_money", "OVERVIEW_SUM_MISMATCH", f"基本情况各分项相加({part_sum})与送审金额({sub})不一致", doc_path.name)
            except StopIteration:
                lc.error("word_layout_and_money", "MISSING_OVERVIEW_SECTION", "缺少'一、项目基本情况'或'二、审核依据'", doc_path.name)

        # Fee audit paragraph vs amounts
        if sub is not None and aud is not None:
            fee_m = FEE_LINE_RE.search("\n".join(paras))
            if fee_m:
                f_sub, f_aud = _to_dec(fee_m.group(1)), _to_dec(fee_m.group(2))
                if f_sub != sub or f_aud != aud:
                    lc.error("word_layout_and_money", "FEE_PARAGRAPH_MISMATCH", f"补偿费用审核句金额({f_sub}/{f_aud})与金额页({sub}/{aud})不一致", doc_path.name)
            if sub != aud:
                try:
                    i_fee = next(i for i, t in enumerate(paras) if t.strip().startswith("（二）补偿费用审核"))
                    i_fee_end = next(
                        (i for i, t in enumerate(paras) if i > i_fee and (t.strip().startswith("四、") or t.strip().startswith("附表"))),
                        len(paras),
                    )
                    fee_paras = [p.strip() for p in paras[i_fee + 1 : i_fee_end] if p.strip()]
                    candidates: list[str] = []
                    for fp in fee_paras:
                        no_num = re.sub(r"^\d+[.、．]\s*", "", fp).strip()
                        if re.match(r"^\d+[.、．]\s*", fp):
                            candidates.append(fp)
                        for pm in re.finditer(r"[（(]([^（）()\n]{2,})[)）]", no_num):
                            candidates.append(pm.group(1).strip())
                        stripped_hdr = re.sub(r"送审金额为[\d,]+(?:\.\d+)?元[，,]审核金额为[\d,]+(?:\.\d+)?元[，,]?", "", no_num)
                        stripped_hdr = re.sub(r"(?:核[增减][\d,]+(?:\.\d+)?元|审核无增减|无增减)", "", stripped_hdr)
                        stripped_hdr = re.sub(r"主要原因如下[：:]?", "", stripped_hdr)
                        stripped_hdr = re.sub(r"[（(][^（）()\n]*[)）]", "", stripped_hdr)
                        rem = re.sub(r"^[，,。；：:\s]+|[，,。；：:\s]+$", "", stripped_hdr)
                        if rem:
                            candidates.append(rem)
                    has_reason = False
                    for cand in candidates:
                        bare = re.sub(r"^\d+[.、．]\s*", "", cand).strip()
                        if not bare or VACUOUS_REASON_RE.match(bare) or "原因待核" in bare or "原因不明" in bare:
                            continue
                        if SUBSTANTIVE_REASON_RE.search(cand):
                            has_reason = True
                            break
                    if not has_reason:
                        lc.error("opinion_text", "FEE_DELTA_MISSING_REASON", f"存在核增减({sub}->{aud})但（二）补偿费用审核未写明实质调整原因", doc_path.name)
                except StopIteration:
                    lc.error("opinion_text", "MISSING_FEE_SECTION", f"存在核增减({sub}->{aud})但缺少'（二）补偿费用审核'章节", doc_path.name)

        # Attachments vs audit workbook
        att_idx = next((i for i, t in enumerate(paras) if t.strip().startswith("附表：")), None)
        if att_idx is not None and audit_info["sheet_headers"]:
            valid_targets = audit_info["sheet_headers"] | audit_info["sheet_titles"]
            for k in range(att_idx + 1, len(paras) - 1):
                line = paras[k].strip()
                if not line:
                    continue
                if re.match(r"^\d+[.、．]", line):
                    att_name = re.sub(r"^\d+[.、．]\s*", "", line)
                    surfaces.append((f"Word附表!P{k}", att_name))
                    if att_name not in valid_targets:
                        lc.error("names", "ATTACHMENT_MISMATCH", f"附表名称 '{att_name}' 与审核表页眉/表标题不一致", f"Word!P{k}")

        # Date format & leading-space fake alignment
        for idx, p in enumerate(doc.paragraphs):
            raw = p.text
            stripped = raw.strip()
            if (CHINESE_DATE_RE.match(stripped) or ARABIC_DATE_RE.match(stripped)) and raw.startswith(" " * 10):
                lc.warn("word_layout_and_money", "SPACE_FAKE_ALIGN", "日期使用大量前导空格代替右对齐", f"Word!P{idx}")
        last_nonempty = next((p.strip() for p in reversed(paras) if p.strip()), "")
        if profile.get("opinion", {}).get("payment_date_style") == "chinese" and not CHINESE_DATE_RE.match(last_nonempty):
            lc.warn("word_layout_and_money", "PAYMENT_DATE_FORMAT", f"请款意见末页日期({last_nonempty})非中文大写日期格式", doc_path.name)

        # Category consistency on Word bases / text
        if audit_info["kind"] == "land" and not audit_info.get("categories_known", True):
            lc.warn(
                "category_consistency",
                "CATEGORY_LAYOUT_PENDING",
                "审核表栏目未能识别，标题/依据的类别一致性待核（不默认“无竹果木/无青苗”）",
                doc_path.name,
            )
        elif audit_info["kind"] == "land":
            has_any_crop_or_pond = audit_info["has_land_crop"] or audit_info["has_pond"]
            if not audit_info["has_tree"] and any("竹果木" in t for _, t in surfaces):
                lc.error("category_consistency", "TREE_WORD_ON_NO_TREE", "审核表无竹果木，但标题/文件名出现'竹果木'", doc_path.name)
            if not has_any_crop_or_pond and not audit_info["has_tree"]:
                if any("基础青苗" in t for _, t in surfaces):
                    lc.error("category_consistency", "CROP_TITLE_ON_PURE_LAND", "纯土地批次(0青苗0鱼塘)，标题不应包含'基础青苗'", doc_path.name)
                try:
                    i2 = next(i for i, t in enumerate(paras) if t.strip().startswith("二、审核依据"))
                    i3 = next(i for i, t in enumerate(paras) if i > i2 and t.strip().startswith("三、审核意见"))
                    bases_txt = "\n".join(paras[i2:i3])
                    for kw in profile.get("opinion", {}).get("crop_basis_keywords", []):
                        if kw in bases_txt:
                            lc.error("category_consistency", "CROP_BASIS_ON_PURE_LAND", f"纯土地批次审核依据仍保留 '{kw}'", doc_path.name)
                except StopIteration:
                    pass
            if not audit_info["has_pond"]:
                try:
                    i2 = next(i for i, t in enumerate(paras) if t.strip().startswith("二、审核依据"))
                    i3 = next(i for i, t in enumerate(paras) if i > i2 and t.strip().startswith("三、审核意见"))
                    bases_txt = "\n".join(paras[i2:i3])
                    for kw in profile.get("opinion", {}).get("pond_basis_keywords", ["鱼塘补偿协议"]):
                        if kw in bases_txt:
                            lc.error("category_consistency", "POND_BASIS_ON_NO_POND", f"本批无鱼塘补偿，审核依据仍保留 '{kw}'", doc_path.name)
                except StopIteration:
                    pass

    # Opinion text quality, forbidden patterns, suppressed findings, checklist cross-ref
    groups = opinion_groups(paras)
    # 内部映射的“本批”证据：批次目录名、载体文件名、意见正文与各载体标题
    map_corpus = " ".join(
        [doc_path.parent.name, doc_path.name, " ".join(paras[:80]), " ".join(t for _k, t in all_texts)]
    )
    all_findings = [entry for grp in groups for entry in grp]
    has_only_wu = not all_findings and any(p.strip() in {"无", "无。"} for p in paras)

    has_section, comp_paras = _extract_compliance_paras(paras, stage)
    if has_section and not all_findings and (
        not comp_paras or all(PENDING_OPINION_RE.match(t) for t in comp_paras)
    ):
        lc.warn(
            "opinion_text",
            "BLANK_COMPLIANCE_SECTION",
            "本意见合规性审查/初审意见正文为空或待补充占位，尚未填写实质审核意见",
            doc_path.name,
        )

    if checklist_cross and (has_only_wu or not all_findings):
        rows_desc = "、".join(f"第{r}行({c})" for r, c in checklist_cross)
        lc.error("checklist", "CROSS_WITHOUT_OPINION", f"核查表标记 '×' ({rows_desc})，但审核意见合规性审查为空或'无'", doc_path.name)

    # 每个 × 必须指明由哪一条意见覆盖：说明列写“见意见第N条”，或在 Profile
    # 的 checklist.cross_row_map 里给出明确内部映射；不得笼统把一条意见当成覆盖所有 ×。
    # 内部映射必须绑定本批（batch_any）并给出原文证据（anchor_all / anchor_patterns），
    # 只匹配一个词语（例如“协议书”）不得放行。
    if checklist_cross and all_findings:
        notes_by_row = {r: note for r, _name, note in checklist_notes}
        internal_map = profile.get("checklist", {}).get("cross_row_map") or []
        ref_of_row: dict[int, str] = {}
        for row, cname in checklist_cross:
            note = notes_by_row.get(row, "")
            blocks = [
                rb for rb in OPINION_REF_BLOCK_RE.finditer(note)
                if rb.group(1) or (rb.group(2) and rb.group(4))
            ]
            if blocks:
                ref_of_row[row] = f"说明:{blocks[0].group(3)}"
                continue
            candidates = [
                (i, r) for i, r in enumerate(internal_map)
                if row in (r.get("rows") or [])
                or any(k in cname for k in (r.get("row_match") or []))
            ]
            if not candidates:
                lc.error(
                    "checklist",
                    "CROSS_ROW_WITHOUT_MAPPING",
                    f"核查表第{row}行({cname}) 标 × 但说明列未写“见意见第N条”，Profile 也无该行的内部映射；"
                    "一条意见不得笼统视为覆盖所有 ×",
                    f"核查表!F{row}",
                )
                continue
            matched_idx, unmet = None, []
            for idx, rule in candidates:
                batch_tokens = [t for t in (rule.get("batch_any") or []) if t]
                if batch_tokens and not any(tok in map_corpus for tok in batch_tokens):
                    unmet.append(f"本批需为 {'/'.join(batch_tokens)}")
                    continue
                need_all = [a for a in (rule.get("anchor_all") or []) if a]
                patterns = [re.compile(p) for p in (rule.get("anchor_patterns") or []) if p]
                anchors = [a for a in (rule.get("anchor_any") or []) if a]
                if not (need_all or patterns or anchors):
                    unmet.append("映射未给出原文证据条件")
                    continue
                hit = next(
                    (
                        t for _i, t in all_findings
                        if (not need_all or all(a in t for a in need_all))
                        and (not patterns or all(p.search(t) for p in patterns))
                        and (not anchors or any(a in t for a in anchors))
                    ),
                    None,
                )
                if hit is None:
                    cond = []
                    if need_all:
                        cond.append("同时含 " + "/".join(need_all))
                    if patterns:
                        cond.append("含 " + "/".join(p.pattern for p in patterns) + " 之一")
                    if anchors:
                        cond.append("含 " + "/".join(anchors) + " 之一")
                    unmet.append("意见需" + "，且".join(cond))
                    continue
                matched_idx = idx
                break
            if matched_idx is None:
                lc.error(
                    "checklist",
                    "CROSS_ROW_MAPPING_UNMATCHED",
                    f"核查表第{row}行({cname}) 的内部映射未成立（{'；'.join(unmet) or '无匹配条目'}），"
                    "现有意见没有说明该 × 的具体缺项范围；不得只用一条泛泛的意见覆盖",
                    f"核查表!F{row}",
                )
                continue
            ref_of_row[row] = f"内部映射{matched_idx}"

        scope_pat = re.compile(r"整卷|随卷|同卷|附卷|一并|同一卷|附件")
        by_ref: dict[str, list[int]] = {}
        for row, ref in ref_of_row.items():
            by_ref.setdefault(ref, []).append(row)
        for ref, rows in by_ref.items():
            if len(rows) > 1 and not any(scope_pat.search(notes_by_row.get(r, "")) for r in rows):
                lc.warn(
                    "checklist",
                    "CROSS_OPINION_SCOPE_UNDECLARED",
                    f"核查表第{'、'.join(str(r) for r in sorted(rows))}行共用同一意见（{ref}），但说明列未写明覆盖范围（整卷/随卷/附件）",
                    doc_path.name,
                )

    builtin_forbidden = {
        "内部用语": r"Gemini|核实员|底稿|(?:\bAI\b)",
        "表格坐标": r"Sheet\s|第\d+行|[A-Z]{1,3}列|[A-Z]{1,3}\d+单元格",
        "错名或重复字": r"征收征地",
        "禁用公文腔词": r"卷内|载明|所载",
        "照抄原件扫描文件名": r"按顺序扫描|扫描合卷|整理版|修改版|最终版",
    }
    forbidden_patterns = {**builtin_forbidden, **profile.get("opinion", {}).get("forbidden_text_patterns", {})}
    suppressed_rules = profile.get("opinion", {}).get("suppressed_findings", [])

    for p_idx, text in all_findings:
        if not text.endswith("。"):
            lc.error("opinion_text", "MISSING_PERIOD", f"编号意见未以句号结束: {text[:60]}", f"Word!P{p_idx}")
        if text.count("（") != text.count("）"):
            lc.error("opinion_text", "UNMATCHED_PARENS", f"中文括号不成对: {text[:60]}", f"Word!P{p_idx}")
        if re.search(r"[，。、；：]{2,}", text):
            lc.error("opinion_text", "DOUBLE_PUNCT", f"存在连续中文标点: {text[:60]}", f"Word!P{p_idx}")
        if re.search(r"[\u4e00-\u9fa5][,;:\(\)][\u4e00-\u9fa5]", text):
            lc.error("opinion_text", "HALFWIDTH_PUNCT", f"中文语境混用半角标点: {text[:60]}", f"Word!P{p_idx}")
        if re.search(r"(?:元元|亩亩|的的|了了|是是|与与)", text):
            lc.error("opinion_text", "DUP_CHAR", f"疑似重复错字: {text[:60]}", f"Word!P{p_idx}")
        if re.search(r"(?i)\.(?:pdf|xlsx?|docx)(?=[\s”’\"）),，。；：、]|$)", text):
            lc.warn("opinion_text", "OPINION_STYLE_FILE_EXT", f"意见正文直接引用文件扩展名（建议改为规范文书名称）: {text[:60]}", f"Word!P{p_idx}")
        if re.search(r"（八方签字[，,]\s*扫描件）", text):
            lc.warn("opinion_text", "OPINION_STYLE_COMMA_SCAN", f"建议统一写为“（八方签字扫描件）”，去掉中间逗号: {text[:60]}", f"Word!P{p_idx}")
        if re.search(r"《[^《》\n]{2,30}(?:明细表|汇总表|统计表|登记表|审核表|核查表|发放表|附表)》", text):
            lc.warn("opinion_text", "OPINION_STYLE_TABLE_BOOK_TITLE", f"意见正文表名一般不加书名号《》: {text[:60]}", f"Word!P{p_idx}")
        style_cfg = profile.get("opinion", {}).get("style_checks", {})
        if style_cfg.get("warn_digit_count_tag", True) and re.search(r"（\d+位）", text):
            lc.warn("opinion_text", "OPINION_STYLE_DIGIT_COUNT_TAG", f"建议删去位数括注（如（18位）/（20位））: {text[:60]}", f"Word!P{p_idx}")
        if style_cfg.get("warn_quoted_value", True) and re.search(r'[“"][A-Za-z0-9][A-Za-z0-9.,-]{3,}[”"]', text):
            lc.warn("opinion_text", "OPINION_STYLE_QUOTED_VALUE", f"建议去掉数字/编号的双引号: {text[:60]}", f"Word!P{p_idx}")
        if style_cfg.get("warn_parcel_person_amount_tag", True) and _parcel_tag_has_person_or_amount(text):
            lc.warn(
                "opinion_text",
                "OPINION_STYLE_PARCEL_PERSON_AMOUNT_TAG",
                f"测量地号后的括注夹带人名或金额，仅必要时括注面积（如测量地号XX（0.0458亩））: {text[:60]}",
                f"Word!P{p_idx}",
            )

        for label, pat in forbidden_patterns.items():
            if re.search(pat, text):
                lc.error("opinion_text", "FORBIDDEN_TEXT", f"意见正文命中禁用模式[{label}]: {text[:70]}", f"Word!P{p_idx}")

        for rule in suppressed_rules:
            if any(re.search(pat, text) for pat in rule.get("patterns", [])):
                lc.error("opinion_text", "SUPPRESSED_FINDING", f"意见包含项目抑制清单条目[{rule['label']}]: {text[:70]}", f"Word!P{p_idx}")

    for grp in groups:
        nums = [int(m.group(1)) for _, t in grp if (m := re.match(r"^(\d+)[.、．]", t))]
        if nums and nums != list(range(1, len(nums) + 1)):
            lc.error("opinion_text", "BAD_NUMBERING", f"意见编号不连续: {nums}", doc_path.name)

    if checklist_notes:
        comp_map: dict[int, str] = {}
        fee_map: dict[int, str] = {}
        _, comp_sec_paras = _extract_compliance_paras(paras, stage)
        for txt in comp_sec_paras:
            if m_num := re.match(r"^(\d+)[.、．]\s*(.*)$", txt):
                comp_map[int(m_num.group(1))] = m_num.group(2)
        if stage == "PAYMENT":
            i_fee = next((i for i, t in enumerate(paras) if t.strip().startswith("（二）补偿费用审核")), None)
            if i_fee is not None:
                i_fee_end = next(
                    (i for i, t in enumerate(paras) if i > i_fee and (t.strip().startswith("四、") or t.strip().startswith("附表"))),
                    len(paras),
                )
                for txt in paras[i_fee + 1 : i_fee_end]:
                    if m_num := re.match(r"^(\d+)[.、．]\s*(.*)$", txt.strip()):
                        fee_map[int(m_num.group(1))] = m_num.group(2)

        for c_row, c_name, note_txt in checklist_notes:
            ref_blocks = [
                rb for rb in OPINION_REF_BLOCK_RE.finditer(note_txt)
                if rb.group(1) or (rb.group(2) and rb.group(4))
            ]
            if not ref_blocks:
                continue
            obj_ids = sorted(set(OBJ_RE.findall(note_txt)))
            for rb in ref_blocks:
                prefix_kw = rb.group(1) or ""
                target_map = fee_map if "补偿费用" in prefix_kw else comp_map
                clause = rb.group(3).lstrip("第").rstrip("条")
                expanded: list[int] = []
                invalid_reason: str | None = None
                for seg in re.split(r"[、,，]", clause):
                    seg = seg.strip().lstrip("第")
                    if m_rng := re.fullmatch(r"(\d+)(?:[至到-](\d+))?", seg):
                        n1 = int(m_rng.group(1))
                        n2 = int(m_rng.group(2)) if m_rng.group(2) else n1
                        if n2 < n1:
                            invalid_reason = f"倒序条号范围第{n1}至{n2}条"
                            break
                        if n1 < 1 or any(k not in target_map for k in range(n1, min(n2, n1 + 500) + 1)):
                            missing_n = next((k for k in range(n1, n2 + 1) if k not in target_map), n1)
                            invalid_reason = f"不存在的意见第{missing_n}条"
                            break
                        if n2 - n1 > 500:
                            invalid_reason = f"条号范围过大或未覆盖第{n2}条"
                            break
                        expanded.extend(range(n1, n2 + 1))
                if invalid_reason:
                    lc.error(
                        "checklist",
                        "CHECKLIST_OPINION_REF_INVALID",
                        f"核查表第{c_row}行({c_name})说明引用了{invalid_reason}",
                        f"核查表!F{c_row}",
                    )
                    continue
                if len(expanded) == 1 and len(obj_ids) == 1:
                    ref_n = expanded[0]
                    oid = obj_ids[0]
                    ref_objs = set(OBJ_RE.findall(target_map[ref_n]))
                    if oid not in ref_objs:
                        actual = [k for k, v in target_map.items() if k != ref_n and oid in set(OBJ_RE.findall(v))]
                        if actual:
                            lc.error(
                                "checklist",
                                "CHECKLIST_OPINION_REF_MISMATCH",
                                f"核查表第{c_row}行({c_name})说明将对象 {oid} 指向第{ref_n}条，但该对象实际位于第{actual[0]}条",
                                f"核查表!F{c_row}",
                            )

    if audit_info["kind"] == "land":
        batch_cats = {"land"} | ({"pond"} if audit_info["has_pond"] else set())
    elif audit_info["kind"] == "building":
        batch_cats = {"building"}
    elif audit_info["kind"] == "grave":
        batch_cats = {"grave"}
    else:
        batch_cats = set()

    # 主屋资格与安置人口材料：内部映射可消费，逐项点名待核，不往核查表插行
    house_gaps = house_requirement_gaps(profile, [t for _loc, t in surfaces] + [p for p in paras])
    if house_gaps:
        pending = [g for g in house_gaps if not g["named"]]
        for gap in pending:
            lc.warn(
                "house_qualification",
                "HOUSE_QUALIFICATION_PENDING",
                f"本批涉及安置面积/搬迁费/临时安置等按人口或户数计价事项，但未见[{gap['label']}]的核对记录；"
                f"应核：{gap['evidence'] or gap['label']}（出处：{gap['source'] or '项目流程通知'}）。缺件按“请补充完善”处理，未核到位不得写资料齐全",
                doc_path.name,
            )
        named = [g["label"] for g in house_gaps if g["named"]]
        if named and not pending:
            lc.warn(
                "house_qualification",
                "HOUSE_QUALIFICATION_NAMED",
                "本批已点名主屋资格材料：" + "、".join(named) + "；仍须逐项回源确认已收载体与人数、户数一致",
                doc_path.name,
            )

    if batch_cats:
        finding_texts = [t for _, t in all_findings]
        for clause in profile.get("opinion", {}).get("fixed_clauses", []):
            when = set(clause.get("when_categories", []))
            if not (batch_cats & when):
                continue
            clause_txt = str(clause.get("text", "")).strip()
            cid = str(clause.get("id", ""))
            has_clause = any(
                (clause_txt and clause_txt in ft)
                or ("测绘" in ft and any(k in ft for k in ("公章", "盖章", "签章")))
                for ft in finding_texts
            )
            if not has_clause:
                lc.warn(
                    "opinion_text",
                    "FIXED_CLAUSE_VERIFY",
                    f"本批正式意见未包含固定条款[{cid}]（{clause_txt}），请确认已逐页回看原图/报告确已加盖测绘公章",
                    doc_path.name,
                )


def lint_batch(batch_dir: Path, profile: dict, forced_stage: str = "auto") -> list[dict]:
    lc = LintCollector(batch_dir.name)
    files = [f for f in batch_dir.iterdir() if f.is_file() and not _is_ignored(f.name)]
    docxs = sorted(f for f in files if f.suffix.lower() == ".docx")
    audit_xlsxs = sorted(f for f in files if f.suffix.lower() == ".xlsx" and "审核表" in f.name and "符合性" not in f.name)
    comp_exact = batch_dir / "征地拆迁资料符合性核查表（改）.xlsx"
    comp_any = sorted(f for f in files if f.suffix.lower() == ".xlsx" and "符合性核查表" in f.name)

    if not docxs:
        lc.error("files", "MISSING_DOCX", "批次目录缺少审核意见 .docx", str(batch_dir))
    if not audit_xlsxs:
        lc.error("files", "MISSING_AUDIT_XLSX", "批次目录缺少补偿审核表 .xlsx", str(batch_dir))
    if not comp_exact.is_file():
        lc.error("files", "MISSING_CHECKLIST", "缺少标准命名的 征地拆迁资料符合性核查表（改）.xlsx", str(batch_dir))

    proj_cfg = profile.get("project", {})
    segments = proj_cfg.get("segments", [])
    project_names = tuple(x for x in (proj_cfg.get("full_name", ""), proj_cfg.get("short_name", "")) if x and "【" not in x)
    seed_name = docxs[0].name if docxs else (audit_xlsxs[0].name if audit_xlsxs else batch_dir.name)
    identity = _extract_batch_id(seed_name, segments, project_names) or _extract_batch_id(batch_dir.name, segments, project_names)

    surfaces: list[tuple[str, str]] = []
    all_texts: list[tuple[str, str]] = []
    for f in docxs + audit_xlsxs + comp_any:
        surfaces.append(("文件名", f.name))
        all_texts.append(("文件名", f.name))

    audit_info = {"kind": "unknown", "has_land_crop": False, "has_pond": False, "has_tree": False,
                  "submitted": None, "audited": None, "sheet_titles": set(), "sheet_headers": set()}
    if audit_xlsxs:
        audit_info = _inspect_audit_workbook(lc, audit_xlsxs[0], profile)
        for h in audit_info["sheet_headers"] | audit_info["sheet_titles"]:
            surfaces.append(("审核表标题", h))
            all_texts.append(("审核表标题", h))

    paras = []
    if docxs:
        d = Document(str(docxs[0]))
        paras = [p.text for p in d.paragraphs]
    stage = _detect_stage(docxs[0] if docxs else None, paras, forced_stage)

    comp_target = comp_exact if comp_exact.is_file() else (comp_any[0] if comp_any else None)
    checklist_cross = []
    checklist_notes = []
    if comp_target:
        cres = _inspect_checklist(lc, comp_target, stage, audit_info, profile)
        checklist_cross = cres["cross_rows"]
        checklist_notes = cres["notes"]
        surfaces.extend(cres["surfaces"])
        all_texts.extend(cres["all_texts"])

    if docxs:
        _check_opinion(lc, docxs[0], stage, audit_info, checklist_cross, profile, surfaces, all_texts, checklist_notes=checklist_notes)

    forbidden_terms = profile.get("naming", {}).get("forbidden_name_terms", [])
    _check_names_and_grammar(lc, identity, segments, project_names, surfaces, forbidden_terms, all_texts)
    return lc.items


def lint_review(batch_dir: Path, profile: dict) -> list[dict]:
    """Check a limited review report and its ledgers without inventing a full trio.

    The review scope has no approved amount page or required compensation tables.
    Document wording, numbering, placeholders and every supplied ledger still get
    checked. This does not change the default full-batch gate.
    """
    lc = LintCollector(batch_dir.name)
    files = [p for p in batch_dir.iterdir() if p.is_file() and not _is_ignored(p.name)]
    docs = sorted(p for p in files if p.suffix.lower() == ".docx")
    books = sorted(p for p in files if p.suffix.lower() == ".xlsx")
    if not docs:
        lc.error("files", "MISSING_REVIEW_DOCX", "复核成果缺少可编辑复核报告", str(batch_dir))
    project = profile.get("project", {})
    surfaces, texts = [], []
    info = {"kind": "unknown", "has_land_crop": False, "has_pond": False, "has_tree": False,
            "submitted": None, "audited": None, "sheet_titles": set(), "sheet_headers": set()}
    for path in docs:
        try:
            # INITIAL here selects the no-approved-amount-page layout checks.
            # The business stage remains the stage described in the report.
            _check_opinion(lc, path, "INITIAL", info, [], profile, surfaces, texts)
            doc = Document(str(path))
            if not doc.paragraphs or not doc.paragraphs[0].text.strip():
                lc.error("review", "EMPTY_REVIEW_TITLE", "复核报告标题为空", path.name)
            for i, p in enumerate(doc.paragraphs, 1):
                for run in p.runs:
                    if not run.text.strip():
                        continue
                    fonts = run._element.rPr.find(f"{W_NS}rFonts") if run._element.rPr is not None else None
                    if fonts is None or not fonts.get(f"{W_NS}eastAsia"):
                        lc.error("review", "MISSING_EASTASIA_FONT", "复核报告文字缺显式中文字体", f"{path.name}!P{i}")
                        break
        except Exception as exc:
            lc.error("review", "UNREADABLE_DOCX", str(exc), path.name)
    for path in books:
        wf = wv = None
        try:
            wf = load_workbook(path, data_only=False)
            wv = load_workbook(path, data_only=True)
            if wf._external_links:
                lc.error("review_ledger", "EXTERNAL_WORKBOOK_LINK", "复核台账含外部工作簿依赖", path.name)
            for ws in wf.worksheets:
                populated = False
                surfaces.append((path.name + "!表名", ws.title))
                for row in ws.iter_rows():
                    for cell in row:
                        value = cell.value
                        if value is None:
                            continue
                        populated = True
                        loc = f"{path.name}!{ws.title}!{cell.coordinate}"
                        if isinstance(value, str):
                            texts.append((loc, value))
                        cached = wv[ws.title][cell.coordinate]
                        if cell.data_type == "e" or cached.data_type == "e" or (
                            isinstance(value, str) and value in EXCEL_ERRORS
                        ):
                            lc.error("review_ledger", "EXCEL_ERROR", "台账出现Excel错值", loc)
                        if cell.data_type == "f" and "#REF!" in str(value):
                            lc.error("review_ledger", "BROKEN_FORMULA_REFERENCE", "台账公式引用失效", loc)
                        if cell.data_type == "f" and cached.value is None and cached.data_type != "str":
                            lc.warn("review_ledger", "MISSING_FORMULA_CACHE", "台账公式缺缓存，需重算读回", loc)
                if not populated:
                    lc.error("review_ledger", "EMPTY_SHEET", "台账工作表为空", path.name + "!" + ws.title)
                if ws.sheet_state == "visible" and not ws.print_area:
                    lc.warn("review_ledger", "MISSING_PRINT_AREA", "可见台账表未设置打印区域", path.name + "!" + ws.title)
                if ws["A1"].value:
                    surfaces.append((path.name + "!标题", str(ws["A1"].value)))
        except Exception as exc:
            lc.error("review_ledger", "UNREADABLE_XLSX", str(exc), path.name)
        finally:
            if wf is not None:
                wf.close()
            if wv is not None:
                wv.close()
    for path in docs + books:
        surfaces.append(("文件名", path.name))
        texts.append(("文件名", path.name))
    _check_names_and_grammar(
        lc, None, project.get("segments", []),
        tuple(project.get(k, "") for k in ("full_name", "short_name")),
        surfaces, profile.get("naming", {}).get("forbidden_name_terms", []), texts,
    )
    return lc.items


def lint_target(target_dir: str | Path, profile_path: str | Path | None = None,
                stage: str = "auto", scope: str = "batch") -> dict:
    target = Path(target_dir).resolve()
    profile = load_profile(profile_path)
    discover_started = stage_timings.begin()
    batches = discover_batches(target, scope=scope)
    stage_timings.end("lint_discover", discover_started)
    if not batches:
        raise ValueError(f"No deliverable batches found under: {target}")
    findings = []
    check_started = stage_timings.begin()
    for batch_dir in batches:
        findings.extend(lint_review(batch_dir, profile) if scope == "review"
                        else lint_batch(batch_dir, profile, forced_stage=stage))
    stage_timings.end("lint_check", check_started)
    errors = sum(1 for x in findings if x["severity"] == "ERROR")
    warns = sum(1 for x in findings if x["severity"] == "WARN")
    return {
        "target": str(target),
        "scope": scope,
        "batches_checked": len(batches),
        "overall": "fail" if errors else "pass",
        "errors": errors,
        "warnings": warns,
        "findings": findings,
    }


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("target_dir", help="Batch folder or parent folder containing batch folders")
    parser.add_argument("--profile", help="Optional project_profile.json path")
    parser.add_argument("--stage", choices=["auto", "PAYMENT", "INITIAL"], default="auto")
    parser.add_argument("--scope", choices=["batch", "review"], default="batch",
                        help="batch: full deliverable trio; review: limited review report and supplied ledgers")
    parser.add_argument("--json", dest="json_out", help="Optional JSON report output path")
    args = parser.parse_args(argv)
    try:
        report = lint_target(args.target_dir, args.profile, args.stage, args.scope)
    except Exception as exc:
        print(json.dumps({"error": str(exc)}, ensure_ascii=False))
        return 1
    finally:
        stage_timings.flush()
    if args.json_out:
        out_p = Path(args.json_out).resolve()
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    summary = {
        "overall": report["overall"],
        "batches_checked": report["batches_checked"],
        "errors": report["errors"],
        "warnings": report["warnings"],
        "findings": report["findings"][:50],
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0 if report["errors"] == 0 else 2


if __name__ == "__main__":
    sys.exit(main())
