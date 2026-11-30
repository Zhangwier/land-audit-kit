"""Deterministic Word renderer for INITIAL and PAYMENT audit opinions."""
from __future__ import annotations

import argparse
from copy import deepcopy
from datetime import date
from decimal import Decimal, InvalidOperation
import json
from pathlib import Path
import re
import shutil
import sys
import zipfile
from xml.etree import ElementTree as ET

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn

TOOLS_DIR = Path(__file__).resolve().parent
ROOT_DIR = TOOLS_DIR.parent
if str(TOOLS_DIR) not in sys.path:
    sys.path.insert(0, str(TOOLS_DIR))

from check_outputs import upper_money  # noqa: E402

CN_DIGITS = "○一二三四五六七八九"
LONG_TOKEN_RE = re.compile(r"[A-Za-z0-9]{12,}")
PAGE_RE = re.compile(r"(?:扫描件|第)\s*[Pp]?\s*(\d+)")
OBJ_RE = re.compile(r"[A-Z]{2,}[A-Z0-9-]*\d+")
PENDING_PAYMENT_TEXT = "（合规性审查意见待补充）"
PENDING_INITIAL_TEXT = "（初审意见待补充）"
FINDINGS_MODES = {"normal", "pending", "blank", "confirmed_empty"}
# confirmed_empty = 明示“用户已审、确认无问题”的空 findings，可定稿写“无”；
# 与 pending/blank（尚未审核）严格区分，避免把空列表无条件当成“无”。

# 第二页金额行按「首行 2 字缩进 + 正文全角字宽」核算：
# A4 版心宽 459.25 磅（595.35 - 2*68.05），金额段落设 firstLineChars=200（随字号占 2*size 磅），
# 故 (full_width_units + 2) * size <= 458.0 磅即可在 WPS/Word 单行落入版心、不折行不越界。
AMOUNT_LINE_WIDTH_PT = 458.0
AMOUNT_FONT_STEPS = (16.0, 15.0, 14.5, 14.0, 13.5, 13.0, 12.5, 12.0)

DOC_TYPE_ALIASES = {
    "notice": 0,
    "register": 0,
    "raw_register": 0,
    "protocol": 1,
    "detail_table": 2,
    "detail": 2,
    "summary": 2,
    "photo": 3,
    "id_account": 4,
    "account": 4,
    "id": 4,
    "org_cert": 4,
    "map": 5,
    "redline": 5,
    "rectification": 6,
    "meeting": 6,
    "other": 7,
}

DOC_KEYWORDS = [
    (0, ("通知书", "公告", "原始登记表", "登记表（扫描")),
    (1, ("协议书", "征收补偿协议", "补偿协议", "权属人协议")),
    (2, ("明细表", "八方签字", "统计表", "汇总表")),
    (3, ("照片",)),
    (4, ("身份证", "银行", "开户", "登记证", "统一社会信用代码", "社保卡", "存折")),
    (5, ("红线图", "测绘拼图", "成果报告", "丈量图")),
    (6, ("整改情况说明", "会议记录", "民主决策")),
]

DEFAULT_PROFILE = {
    "schema_version": "1.0",
    "project": {
        "full_name": "【项目名称】",
        "short_name": "",
        "client_name": "【建设单位】",
        "competent_authority": "【主管部门】",
        "segments": [],
    },
    "naming": {
        "conjunction_rule": "two_ji_three_dunhao",
        "pond_counts_as_crop_in_title": True,
        "forbidden_name_terms": ["鱼塘搬迁"],
        "category_rules": {
            "land": {
                "opinion_category": "征收土地补偿",
                "table_category": "征收土地补偿",
                "title_split_mode": "two_item",
                "title_line2_suffix": "征收土地补偿",
                "title_line3": "的审核意见",
                "cover_line2_suffix": "",
                "cover_line3": "征收土地补偿",
            },
            "land+crop": {
                "opinion_category": "征收土地及基础青苗补偿",
                "table_category": "征收土地及基础青苗补偿",
                "title_split_mode": "two_item",
                "title_line2_suffix": "征收土地及基础青苗补偿",
                "title_line3": "的审核意见",
                "cover_line2_suffix": "",
                "cover_line3": "征收土地及基础青苗补偿",
            },
            "land+pond": {
                "opinion_category": "征收土地及基础青苗补偿",
                "table_category": "征收土地及基础青苗补偿",
                "title_split_mode": "two_item",
                "title_line2_suffix": "征收土地及基础青苗补偿",
                "title_line3": "的审核意见",
                "cover_line2_suffix": "",
                "cover_line3": "征收土地及基础青苗补偿",
            },
            "land+crop+pond": {
                "opinion_category": "征收土地及基础青苗补偿",
                "table_category": "征收土地及基础青苗补偿",
                "title_split_mode": "two_item",
                "title_line2_suffix": "征收土地及基础青苗补偿",
                "title_line3": "的审核意见",
                "cover_line2_suffix": "",
                "cover_line3": "征收土地及基础青苗补偿",
            },
            "land+tree": {
                "opinion_category": "征收土地及地上竹果木补偿",
                "table_category": "征收土地及地上竹果木补偿",
                "title_split_mode": "two_item",
                "title_line2_suffix": "征收土地及地上竹果木补偿",
                "title_line3": "的审核意见",
                "cover_line2_suffix": "",
                "cover_line3": "征收土地及地上竹果木补偿",
            },
            "land+crop+tree": {
                "opinion_category": "征收土地、基础青苗及地上竹果木补偿",
                "table_category": "征收土地、基础青苗及地上竹果木补偿",
                "title_split_mode": "three_item",
                "title_line2_suffix": "征收土地、基础青苗",
                "title_line3": "及地上竹果木补偿的审核意见",
                "cover_line2_suffix": "征收土地、基础青苗",
                "cover_line3": "及地上竹果木补偿",
            },
            "land+pond+tree": {
                "opinion_category": "征收土地、基础青苗及地上竹果木补偿",
                "table_category": "征收土地、基础青苗及地上竹果木补偿",
                "title_split_mode": "three_item",
                "title_line2_suffix": "征收土地、基础青苗",
                "title_line3": "及地上竹果木补偿的审核意见",
                "cover_line2_suffix": "征收土地、基础青苗",
                "cover_line3": "及地上竹果木补偿",
            },
            "land+crop+pond+tree": {
                "opinion_category": "征收土地、基础青苗及地上竹果木补偿",
                "table_category": "征收土地、基础青苗及地上竹果木补偿",
                "title_split_mode": "three_item",
                "title_line2_suffix": "征收土地、基础青苗",
                "title_line3": "及地上竹果木补偿的审核意见",
                "cover_line2_suffix": "征收土地、基础青苗",
                "cover_line3": "及地上竹果木补偿",
            },
            "building": {
                "opinion_category": "地上构建物补偿",
                "table_category": "地上构建物补偿",
                "title_split_mode": "two_item",
                "title_line2_suffix": "地上构建物补偿",
                "title_line3": "的审核意见",
                "cover_line2_suffix": "",
                "cover_line3": "地上构建物补偿",
            },
            "grave": {
                "opinion_category": "坟墓迁移补偿",
                "table_category": "坟墓迁移补偿",
                "title_split_mode": "two_item",
                "title_line2_suffix": "坟墓迁移补偿",
                "title_line3": "的审核意见",
                "cover_line2_suffix": "",
                "cover_line3": "坟墓迁移补偿",
            },
        },
    },
    "opinion": {
        "entrust_template": "受贵单位委托，我公司对{project_full_name}{underline_target}进行了审核，审核情况如下：",
        "entrust_underline_template": "{batch}{category}请款资料",
        "payment_date_style": "chinese",
        "initial_date_style": "arabic",
        "cover_date_style": "chinese_month",
        "amount_zero_conclusion": "审核无增减",
        "allowed_zero_conclusions": ["审核无增减", "无增减"],
        "fixed_clauses": [],
        "suppressed_findings": [],
        "forbidden_text_patterns": {
            "卷名简写": r"(?:土地协议|青苗|鱼塘|坟墓协议|权属人协议书?)卷P?\d+",
            "模糊对照无数字": r"低于此数|高于此数|少于此数|多于此数",
            "不规范结论词": r"无核减",
            "不规范错填词": r"错写|错打",
            "不规范结尾词": r"请修正|请核实补充|请核实更正",
        },
        "crop_basis_keywords": ["地上青苗征收补偿协议"],
        "pond_basis_keywords": ["鱼塘补偿协议"],
    },
    "checklist": {
        "competent_authority": "【主管部门】",
        "hide_row39_when_no_land_crop": True,
        "direct_print": True,
        "clear_template_notes": True,
        "scan_only_rows": [
            10, 11, 14, 15, 16, 19, 20, 25, 26, 27, 31, 32, 33, 34,
            38, 39, 41, 42, 43, 45, 47, 48, 49, 50, 52, 54, 55, 56,
            60, 62, 63, 64, 65, 68, 70, 71, 72, 73,
        ],
        "summary_row_by_group": {
            "INITIAL": {"land": 22, "building": 28, "grave": 35},
            "PAYMENT": {"land": 58, "building": 66, "grave": 74},
            "SETTLEMENT": {"land": 58, "building": 66, "grave": 74},
        },
    },
    "summary_table": {
        "merge_same_village": True,
        "uniform_row_height_pt": 40,
        "header_font_name": "宋体",
        "header_font_size_pt": 22,
        "body_font_size_pt": 12,
        "reserve_land_rounding": "follow_submission",
    },
}


def load_json(path: str | Path) -> dict:
    return json.loads(Path(path).read_text(encoding="utf-8-sig"))


def deep_merge(base: dict, override: dict) -> dict:
    out = deepcopy(base)
    for k, v in override.items():
        if isinstance(v, dict) and isinstance(out.get(k), dict):
            out[k] = deep_merge(out[k], v)
        else:
            out[k] = deepcopy(v)
    return out


def load_profile(path: str | Path | None = None) -> dict:
    if path is None:
        return deepcopy(DEFAULT_PROFILE)
    data = load_json(path)
    return deep_merge(DEFAULT_PROFILE, data)


def normalize_category_key(categories: list[str] | tuple[str, ...] | set[str]) -> str:
    cats = {str(c).strip().lower() for c in categories if str(c).strip()}
    if "building" in cats:
        return "building"
    if "grave" in cats:
        return "grave"
    ordered = [c for c in ("land", "crop", "pond", "tree") if c in cats]
    if ordered and ordered[0] != "land":
        ordered = ["land"] + ordered
    if not ordered:
        raise ValueError(f"Unsupported categories: {categories}")
    return "+".join(ordered)


def resolve_category_meta(categories: list[str] | tuple[str, ...] | set[str], profile: dict) -> dict:
    key = normalize_category_key(categories)
    rules = profile["naming"]["category_rules"]
    if key not in rules:
        raise KeyError(f"Missing naming.category_rules entry for '{key}'")
    meta = dict(rules[key])
    meta["key"] = key
    meta["categories"] = sorted({str(c).strip().lower() for c in categories})
    return meta


def _cn_int(n: int) -> str:
    if n < 10:
        return CN_DIGITS[n]
    if n < 20:
        return "十" + ("" if n == 10 else CN_DIGITS[n % 10])
    tens, ones = divmod(n, 10)
    return CN_DIGITS[tens] + "十" + ("" if ones == 0 else CN_DIGITS[ones])


def format_date(iso_or_text: str | None, style: str = "chinese") -> str:
    """style: chinese(年月日) / chinese_month(年月，封面用) / arabic(年月日) / arabic_month(年月)。"""
    if not iso_or_text:
        d = date.today()
    else:
        s = str(iso_or_text).strip()
        if not re.fullmatch(r"\d{4}-\d{1,2}-\d{1,2}", s):
            return s
        parts = [int(x) for x in s.split("-")]
        d = date(parts[0], parts[1], parts[2])
    if style == "arabic":
        return f"{d.year}年{d.month}月{d.day}日"
    if style == "arabic_month":
        return f"{d.year}年{d.month}月"
    y = "".join(CN_DIGITS[int(ch)] for ch in f"{d.year:04d}")
    if style == "chinese_month":
        return f"{y}年{_cn_int(d.month)}月"
    return f"{y}年{_cn_int(d.month)}月{_cn_int(d.day)}日"


def _infer_doc_bucket(text: str) -> int:
    head = text.split("中", 1)[0].split("，", 1)[0]
    for zone in (head, text):
        for bucket, keywords in DOC_KEYWORDS:
            if any(kw in zone for kw in keywords):
                return bucket
    return 7


def _extract_page(item: dict, text: str) -> int:
    if isinstance(item.get("page"), int):
        return item["page"]
    m = PAGE_RE.search(text)
    return int(m.group(1)) if m else 999999


def _extract_object_id(item: dict, text: str) -> str:
    if item.get("object_id"):
        return str(item["object_id"])
    m = OBJ_RE.search(text)
    return m.group(0) if m else ""


def _normalize_finding(item: str | dict) -> dict:
    if isinstance(item, str):
        return {"text": item.strip()}
    out = dict(item)
    out["text"] = str(out.get("text", "")).strip()
    return out


def _resolve_findings_mode(spec: dict) -> str:
    """Validate findings_mode and guard non-empty findings.

    normal            = 有实质意见
    confirmed_empty   = 用户已审核并显式确认无问题（可写“无”）
    pending / blank   = 尚未审核（写“待补充”或留空，绝不写“无”）
    """
    raw_mode = spec.get("findings_mode")
    mode = str(raw_mode if raw_mode is not None else "normal").strip().lower()
    if mode not in FINDINGS_MODES:
        raise ValueError(f"Unsupported findings_mode: {raw_mode!r}")
    if mode in {"pending", "blank"}:
        raw_findings = spec.get("findings") or []
        if any(_normalize_finding(x)["text"] for x in raw_findings):
            raise ValueError("Cannot use pending/blank findings_mode with non-empty findings")
    return mode


def filter_suppressed(items: list[str | dict], profile: dict) -> tuple[list[dict], list[dict]]:
    rules = profile.get("opinion", {}).get("suppressed_findings", [])
    kept, suppressed = [], []
    for raw in items:
        item = _normalize_finding(raw)
        if not item["text"]:
            continue
        if item.get("allow_suppressed"):
            kept.append(item)
            continue
        matched_rule = None
        for rule in rules:
            if any(re.search(pat, item["text"]) for pat in rule.get("patterns", [])):
                matched_rule = rule
                break
        if matched_rule:
            suppressed.append({
                "text": item["text"],
                "rule_id": matched_rule["id"],
                "label": matched_rule["label"],
                "note": matched_rule["note"],
            })
        else:
            kept.append(item)
    return kept, suppressed


def sort_findings(items: list[str | dict]) -> list[dict]:
    indexed = []
    for idx, raw in enumerate(items):
        item = _normalize_finding(raw)
        text = item["text"]
        if not text:
            continue
        doc_type = str(item.get("doc_type", "")).strip().lower()
        bucket = DOC_TYPE_ALIASES.get(doc_type, _infer_doc_bucket(text))
        page = _extract_page(item, text)
        obj_id = _extract_object_id(item, text)
        indexed.append((bucket, page, obj_id, idx, item))
    indexed.sort(key=lambda t: (t[0], t[1], t[2], t[3]))
    return [t[4] for t in indexed]


def _ensure_trailing_period(text: str) -> str:
    t = re.sub(r"^\d+[.、．]\s*", "", text.strip())
    if not t.endswith(("。", "！", "？")):
        t = t.rstrip("；;，, ") + "。"
    return t


def _build_rpr(font_name: str, size_pt: float, bold: bool = False, underline: bool = False) -> OxmlElement:
    rpr = OxmlElement("w:rPr")
    rfonts = OxmlElement("w:rFonts")
    rfonts.set(qn("w:hint"), "eastAsia")
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rfonts.set(qn(attr), font_name)
    rpr.append(rfonts)
    if bold:
        rpr.append(OxmlElement("w:b"))
        rpr.append(OxmlElement("w:bCs"))
    half_pts = str(int(round(size_pt * 2)))
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), half_pts)
    sz_cs = OxmlElement("w:szCs")
    sz_cs.set(qn("w:val"), half_pts)
    rpr.append(sz)
    rpr.append(sz_cs)
    if underline:
        u = OxmlElement("w:u")
        u.set(qn("w:val"), "single")
        rpr.append(u)
    return rpr


def set_runs(
    par,
    segments: list[tuple[str, bool]],
    font_name: str,
    size_pt: float,
    bold: bool = False,
    align=None,
) -> None:
    """Replace paragraph runs safely with explicit eastAsia font and underline."""
    for r in list(par.runs):
        r._element.getparent().remove(r._element)
    for text, ul in segments:
        if text == "":
            continue
        run = par.add_run(text)
        if run._element.rPr is not None:
            run._element.remove(run._element.rPr)
        run._element.insert(0, _build_rpr(font_name, size_pt, bold=bold, underline=ul))
    if align is not None:
        par.alignment = align


def _find_idx(doc: Document, prefix: str, start: int = 0) -> int:
    for i, p in enumerate(doc.paragraphs):
        if i >= start and p.text.strip().startswith(prefix):
            return i
    raise KeyError(f"Template paragraph starting with {prefix!r} not found")


def _find_contains(doc: Document, *subs: str, start: int = 0) -> int:
    for i, p in enumerate(doc.paragraphs):
        if i >= start and all(s in p.text for s in subs):
            return i
    raise KeyError(f"Template paragraph containing {subs!r} not found")


def _replace_block(doc: Document, start_prefix: str, end_prefix: str, items: list[dict | tuple]) -> None:
    i = _find_idx(doc, start_prefix)
    j = _find_idx(doc, end_prefix, i + 1)
    if j <= i + 1:
        raise ValueError(f"Empty template block between {start_prefix!r} and {end_prefix!r}")
    proto = deepcopy(doc.paragraphs[i + 1]._p)
    for p in list(doc.paragraphs[i + 1 : j]):
        p._p.getparent().remove(p._p)
    anchor = doc.paragraphs[i]._p
    for _ in items:
        new_p = deepcopy(proto)
        anchor.addnext(new_p)
        anchor = new_p
    for k, item in enumerate(items):
        par = doc.paragraphs[i + 1 + k]
        if isinstance(item, tuple):
            text, font_name, size_pt, align = item
            set_runs(par, [(text, False)], font_name, size_pt, align=align)
        else:
            set_runs(
                par,
                [(item["text"], False)],
                item.get("font_name", "仿宋"),
                item.get("size_pt", 16.0),
                align=item.get("align"),
            )


def _money_str(val: str | int | float | Decimal) -> str:
    return f"{Decimal(str(val).replace(',', '')).quantize(Decimal('0.01')):.2f}"


def _validate_and_prepare_amounts(spec: dict) -> tuple[str, str, str, str, Decimal]:
    amts = spec.get("amounts")
    if not amts:
        raise ValueError("PAYMENT stage requires 'amounts' with submitted and audited")
    sub = Decimal(str(amts["submitted"]).replace(",", "")).quantize(Decimal("0.01"))
    aud = Decimal(str(amts["audited"]).replace(",", "")).quantize(Decimal("0.01"))
    if amts.get("delta") is not None:
        delta = Decimal(str(amts["delta"]).replace(",", "")).quantize(Decimal("0.01"))
        if aud - sub != delta:
            raise ValueError(f"Amount mismatch: audited({aud}) - submitted({sub}) != delta({delta})")
    else:
        delta = (aud - sub).quantize(Decimal("0.01"))
    if amts.get("reduction") is not None:
        red = Decimal(str(amts["reduction"]).replace(",", "")).quantize(Decimal("0.01"))
    else:
        red = (sub - aud).quantize(Decimal("0.01"))
    return f"{sub:.2f}", f"{aud:.2f}", f"{red:.2f}", f"{delta:.2f}", delta


def _validate_overview_sum(overview_items: list, submitted_str: str) -> list[str]:
    texts = []
    part_sum = Decimal("0.00")
    has_parts = False
    submitted_dec = Decimal(submitted_str)
    for raw in overview_items:
        if isinstance(raw, str):
            texts.append(raw.strip())
            continue
        txt = str(raw.get("text", "")).strip()
        if not txt:
            continue
        texts.append(txt)
        if raw.get("amount") is not None:
            amt = Decimal(str(raw["amount"]).replace(",", "")).quantize(Decimal("0.01"))
            if raw.get("is_total") or re.search(r"上述.*合计", txt):
                if amt != submitted_dec:
                    raise ValueError(f"Overview total item ({amt}) != submitted ({submitted_dec})")
            else:
                has_parts = True
                part_sum += amt
    if has_parts and part_sum != submitted_dec:
        raise ValueError(f"Overview breakdown sum ({part_sum}) != submitted ({submitted_dec})")
    return texts


def strip_docx_metadata(path: Path) -> None:
    """Clear personal metadata inside docProps without breaking QName prefixes."""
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
                    elif local == "Application":
                        node.text = "land-audit-kit"
                data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            zout.writestr(item, data)
    shutil.move(tmp, path)


def render_payment(spec: dict, template_path: Path, output_path: Path, profile: dict) -> dict:
    cats = spec["categories"]
    cat_meta = resolve_category_meta(cats, profile)
    proj = profile["project"]
    project_full = spec.get("project_name") or proj["full_name"]
    project_short = spec.get("project_short") or proj["short_name"]
    client_name = spec.get("client_name") or proj["client_name"]
    batch = spec["batch"].strip()
    if any(ch in project_full + client_name + batch for ch in "【】"):
        raise ValueError("Project/client/batch must be filled before rendering")

    sub_str, aud_str, red_str, delta_str, delta_dec = _validate_and_prepare_amounts(spec)
    date_style = profile["opinion"].get("payment_date_style", "chinese")
    date_str = spec.get("date_text") or format_date(spec.get("audit_date"), date_style)
    # 封面只到年月；正文与金额页仍用完整日期
    cover_style = profile["opinion"].get("cover_date_style")
    if not cover_style:
        cover_style = "arabic_month" if date_style == "arabic" else "chinese_month"
    cover_date_str = spec.get("cover_date_text") or format_date(spec.get("audit_date"), cover_style)

    doc = Document(str(template_path))
    ps = doc.paragraphs

    # Cover lines (P01, P02, P03, P19)
    cover_line2 = batch + cat_meta["cover_line2_suffix"]
    cover_line3 = cat_meta["cover_line3"]
    set_runs(ps[1], [(project_full, False)], "黑体", 22.0, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    set_runs(ps[2], [(cover_line2, False)], "黑体", 22.0, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    set_runs(ps[3], [(cover_line3, False)], "黑体", 22.0, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    set_runs(ps[19], [(cover_date_str, False)], "黑体", 16.0, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)

    # Page 2 title (P22, P23, P24) and Body title (P43, P44, P45)
    title_line2 = batch + cat_meta["title_line2_suffix"]
    title_line3 = cat_meta["title_line3"]
    set_runs(ps[22], [(project_full, False)], "黑体", 22.0, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    set_runs(ps[23], [(title_line2, False)], "黑体", 22.0, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
    set_runs(ps[24], [(title_line3, False)], "黑体", 22.0, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)

    set_runs(ps[43], [(project_full, False)], "黑体", 18.0, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER)
    set_runs(ps[44], [(title_line2, False)], "黑体", 18.0, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER)
    set_runs(ps[45], [(title_line3, False)], "黑体", 18.0, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER)

    # Client & amounts on Page 2
    set_runs(ps[27], [(f"建设单位：{client_name}", False)], "仿宋", 16.0)
    sub_up, aud_up, red_up = upper_money(sub_str), upper_money(aud_str), upper_money(red_str)
    for idx, label, up_txt, num_txt in (
        (29, "送审金额：", sub_up, sub_str),
        (31, "审核金额：", aud_up, aud_str),
        (33, "核减金额：", red_up, red_str),
    ):
        # 金额行必须单行落在版心内。按全角字宽＝字号、半角数字＝0.5 字号，并计入首行 2 字缩进（2*size），
        # 依次尝试三号(16)/小三(15)/14.5/四号(14)/13.5/13/12.5/小四(12)，取能落入版心的最大字号。
        full_width_units = len(label) + len(up_txt) + 3 + 0.5 * len(num_txt)
        amt_size = 12.0
        for size in AMOUNT_FONT_STEPS:
            if (full_width_units + 2) * size <= AMOUNT_LINE_WIDTH_PT:
                amt_size = size
                break
        set_runs(
            ps[idx],
            [(label, False), (up_txt, True), ("（￥", False), (num_txt, True), ("）", False)],
            "仿宋",
            amt_size,
        )
    if not ps[41].text.strip():
        set_runs(ps[41], [], "仿宋", 16.0)
    set_runs(ps[42], [(date_str, False)], "仿宋", 16.0, align=WD_ALIGN_PARAGRAPH.RIGHT)

    # Salutation & Entrust sentence
    set_runs(ps[47], [(f"{client_name}：", False)], "宋体", 16.0, bold=True)
    ul_tpl = profile["opinion"]["entrust_underline_template"]
    ul_target = ul_tpl.format(batch=batch, category=cat_meta["opinion_category"])
    ent_tpl = profile["opinion"]["entrust_template"]
    prefix, suffix = ent_tpl.split("{underline_target}", 1)
    prefix = prefix.format(project_full_name=project_full)
    suffix = suffix.format(project_full_name=project_full)
    set_runs(ps[48], [(prefix, False), (ul_target, True), (suffix, False)], "仿宋", 16.0)

    # Section 1: Overview
    overview_summary = spec.get("overview_summary", "").strip()
    if not overview_summary:
        raise ValueError("PAYMENT stage requires 'overview_summary'")
    overview_texts = _validate_overview_sum(spec.get("overview_items", []), sub_str)
    _replace_block(
        doc,
        "一、项目基本情况",
        "二、审核依据",
        [{"text": overview_summary}] + [{"text": t} for t in overview_texts],
    )

    # Section 2: Bases (auto-drop crop bases when neither crop/pond, and pond bases when no pond)
    has_crop_or_pond = bool({"crop", "pond"} & set(cat_meta["categories"]))
    has_pond = "pond" in set(cat_meta["categories"])
    crop_kws = profile["opinion"].get("crop_basis_keywords", [])
    pond_kws = profile["opinion"].get("pond_basis_keywords", ["鱼塘补偿协议"])
    bases = []
    for b in spec.get("bases", []):
        txt = re.sub(r"^\d+[.、．]\s*", "", str(b).strip())
        if not txt:
            continue
        if not has_crop_or_pond and any(kw in txt for kw in crop_kws):
            continue
        if not has_pond:
            for kw in pond_kws:
                txt = re.sub(rf"《[^《》\n]*{re.escape(kw)}[^《》\n]*》", "", txt)
            txt = re.sub(r"^[、，]+|[、，]+(?=[等。；]|$)", "", txt).strip()
            if not txt or txt in {"等。", "等", "。", "；"}:
                continue
        bases.append(txt)
    if not bases:
        raise ValueError("PAYMENT stage requires at least one audit basis")
    _replace_block(
        doc,
        "二、审核依据",
        "三、审核意见",
        [{"text": f"{k}.{txt}"} for k, txt in enumerate(bases, 1)],
    )

    # Section 3(1): Compliance findings (filter suppressed + optional fixed clauses + sort + renumber)
    findings_mode = _resolve_findings_mode(spec)
    if findings_mode == "pending":
        placeholder = str(spec.get("pending_placeholder") or PENDING_PAYMENT_TEXT).strip() or PENDING_PAYMENT_TEXT
        kept, suppressed, ordered = [], [], []
        comp_blocks = [{"text": placeholder}]
    elif findings_mode == "blank":
        kept, suppressed, ordered = [], [], []
        comp_blocks = [{"text": ""}]
    else:
        raw_findings = list(spec.get("findings", []))
        if spec.get("include_fixed_clauses"):
            existing = "\n".join(_normalize_finding(x)["text"] for x in raw_findings)
            cat_set = set(cat_meta["categories"])
            for fc in profile["opinion"].get("fixed_clauses", []):
                if cat_set & set(fc.get("when_categories", [])) and fc["text"] not in existing:
                    raw_findings.append({"text": fc["text"], "doc_type": "map", "source": "project"})

        kept, suppressed = filter_suppressed(raw_findings, profile)
        ordered = sort_findings(kept)
        if ordered:
            comp_blocks = []
            for idx, item in enumerate(ordered, 1):
                body = _ensure_trailing_period(item["text"])
                line = f"{idx}.{body}"
                align = WD_ALIGN_PARAGRAPH.LEFT if spec.get("long_id_align_left", True) and LONG_TOKEN_RE.search(line) else None
                comp_blocks.append({"text": line, "align": align})
        else:
            comp_blocks = [{"text": "无。"}]
    _replace_block(doc, "（一）合规性审查", "（二）补偿费用审核", comp_blocks)

    # Section 3(2): Amount audit conclusion
    fee_idx = _find_idx(doc, "（二）补偿费用审核")
    adj_reason = str(spec.get("adjustment_reason") or "").strip()
    conclusion = spec.get("amount_conclusion")
    if not conclusion:
        if delta_dec == Decimal("0.00"):
            conclusion = profile["opinion"].get("amount_zero_conclusion", "审核无增减")
        else:
            direction = "核增" if delta_dec > 0 else "核减"
            conclusion = f"{direction}{abs(delta_dec):.2f}元"
    if delta_dec != Decimal("0.00") and adj_reason and adj_reason not in conclusion:
        conclusion += f"（{adj_reason}）"
    hold_clause = str(spec.get("hold_clause", "")).strip()
    amount_findings = [str(x).strip() for x in (spec.get("amount_findings") or []) if str(x).strip()] if findings_mode in {"normal", "confirmed_empty"} else []
    if amount_findings and hold_clause:
        raise ValueError("amount_findings and hold_clause cannot be written in the same fee paragraph")
    fee_sentence = f"{project_full}{batch}{cat_meta['opinion_category']}送审金额为{sub_str}元，审核金额为{aud_str}元，{conclusion}。"
    if amount_findings:
        fee_sentence += "主要原因如下："
    if hold_clause:
        if not hold_clause.endswith("。"):
            hold_clause += "。"
        fee_sentence += hold_clause
    set_runs(doc.paragraphs[fee_idx + 1], [(fee_sentence, False)], "仿宋", 16.0)

    # 核增减原因：每条独立成段，沿用费用审核段的段落格式（仿宋16磅、1.5倍行距、首行缩进32磅）
    if amount_findings:
        proto = doc.paragraphs[fee_idx + 1]._p
        anchor = proto
        for _ in amount_findings:
            new_p = deepcopy(proto)
            anchor.addnext(new_p)
            anchor = new_p
        for k, text in enumerate(amount_findings, 1):
            set_runs(doc.paragraphs[fee_idx + 1 + k], [(f"{k}.{_ensure_trailing_period(text)}", False)], "仿宋", 16.0)

    # Section 4: Optional other_notes
    if spec.get("other_notes"):
        notes = [re.sub(r"^\d+[.、．]\s*", "", str(x).strip()) for x in spec["other_notes"] if str(x).strip()]
        blocks = [{"text": f"{k}.{t}"} for k, t in enumerate(notes, 1)] + [{"text": ""}]
        _replace_block(doc, "四、其他需说明事项", "附表：", blocks)

    # Attachments & Final date
    short_prefix = batch if (not project_short or batch.startswith(project_short)) else project_short + batch
    full_table_title = short_prefix + cat_meta["table_category"]
    raw_atts = spec.get("attachments") or [f"{full_table_title}审核汇总表", f"{full_table_title}审核明细表"]
    att_lines = []
    for k, att in enumerate(raw_atts, 1):
        clean_att = re.sub(r"^\d+[.、．]\s*", "", str(att).strip())
        att_lines.append({"text": f"{k}.{clean_att}"})
    att_idx = _find_idx(doc, "附表：")
    end_idx = len(doc.paragraphs) - 1
    att_proto = deepcopy(doc.paragraphs[att_idx + 1]._p)
    for p in list(doc.paragraphs[att_idx + 1 : end_idx]):
        p._p.getparent().remove(p._p)
    anchor = doc.paragraphs[att_idx]._p
    spacer_and_atts = att_lines + [{"text": ""}]
    for _ in spacer_and_atts:
        new_p = deepcopy(att_proto)
        anchor.addnext(new_p)
        anchor = new_p
    for k, item in enumerate(spacer_and_atts):
        set_runs(doc.paragraphs[att_idx + 1 + k], [(item["text"], False)] if item["text"] else [], "仿宋", 16.0)
    set_runs(doc.paragraphs[-1], [(date_str, False)], "仿宋", 16.0, align=WD_ALIGN_PARAGRAPH.RIGHT)

    # 附表与日期之间的空行：条目多时会把日期挤到下一页形成孤行，此时删去该空行
    if spec.get("tight_attachments"):
        spacer = doc.paragraphs[-2]
        if not spacer.text.strip():
            spacer._p.getparent().remove(spacer._p)
        att_now = _find_idx(doc, "附表：")
        if att_now > 0 and not doc.paragraphs[att_now - 1].text.strip():
            doc.paragraphs[att_now - 1]._p.getparent().remove(doc.paragraphs[att_now - 1]._p)
        att_now = _find_idx(doc, "附表：")
        for idx in range(att_now, len(doc.paragraphs)):
            doc.paragraphs[idx].paragraph_format.line_spacing = 1.25
            if idx < len(doc.paragraphs) - 1:
                doc.paragraphs[idx].paragraph_format.keep_with_next = True

    if spec.get("keep_together", True):
        body_start = _find_idx(doc, "一、项目基本情况")
        for p in doc.paragraphs[body_start:]:
            p.paragraph_format.keep_together = True
        att_now = _find_idx(doc, "附表：")
        for idx in range(att_now, len(doc.paragraphs) - 1):
            doc.paragraphs[idx].paragraph_format.keep_with_next = True

    warnings = []
    if (
        findings_mode in {"normal", "confirmed_empty"}
        and delta_dec != Decimal("0.00")
        and not amount_findings
        and (not adj_reason or adj_reason not in fee_sentence)
    ):
        warnings.append("存在核增减但未提供 amount_findings，请将核减原因写入（二）补偿费用审核")

    full_text = "\n".join(p.text for p in doc.paragraphs)
    if "【" in full_text or "】" in full_text:
        raise ValueError("Unresolved placeholder remains in rendered document")

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    if spec.get("clean_props", True):
        strip_docx_metadata(output_path)

    return {
        "output": str(output_path),
        "stage": "PAYMENT",
        "category_key": cat_meta["key"],
        "opinion_category": cat_meta["opinion_category"],
        "amounts": {"submitted": sub_str, "audited": aud_str, "reduction": red_str, "delta": delta_str},
        "findings_mode": findings_mode,
        "findings_count": len(ordered),
        "suppressed_count": len(suppressed),
        "suppressed": suppressed,
        "warnings": warnings,
    }


def render_initial(spec: dict, template_path: Path, output_path: Path, profile: dict) -> dict:
    cats = spec["categories"]
    cat_meta = resolve_category_meta(cats, profile)
    proj = profile["project"]
    project_short = spec.get("project_short") or proj["short_name"] or proj["full_name"]
    batch = spec["batch"].strip()
    date_style = profile["opinion"].get("initial_date_style", "arabic")
    date_str = spec.get("date_text") or format_date(spec.get("audit_date"), date_style)
    cover_style = profile["opinion"].get("cover_date_style")
    if not cover_style:
        cover_style = "arabic_month" if date_style == "arabic" else "chinese_month"
    cover_date_str = spec.get("cover_date_text") or format_date(spec.get("audit_date"), cover_style)

    doc = Document(str(template_path))
    title_prefix = batch if (not project_short or batch.startswith(project_short)) else project_short + batch
    title_text = spec.get("initial_title") or f"{title_prefix}{cat_meta['opinion_category']}初审意见"
    if any(ch in title_text for ch in "【】"):
        raise ValueError("Unresolved placeholder in initial title")
    set_runs(doc.paragraphs[0], [(title_text, False)], "宋体", 14.0, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)

    findings_mode = _resolve_findings_mode(spec)
    if findings_mode == "pending":
        placeholder = str(spec.get("pending_placeholder") or PENDING_INITIAL_TEXT).strip() or PENDING_INITIAL_TEXT
        kept, suppressed, ordered = [], [], []
        lines = [placeholder]
    elif findings_mode == "blank":
        kept, suppressed, ordered = [], [], []
        lines = [""]
    else:
        kept, suppressed = filter_suppressed(list(spec.get("findings", [])), profile)
        ordered = sort_findings(kept)
        if ordered:
            lines = [f"{k}.{_ensure_trailing_period(it['text'])}" for k, it in enumerate(ordered, 1)]
        else:
            lines = ["无。"]

    proto = deepcopy(doc.paragraphs[1]._p)
    last_date_idx = len(doc.paragraphs) - 1
    for p in list(doc.paragraphs[1:last_date_idx]):
        p._p.getparent().remove(p._p)
    anchor = doc.paragraphs[0]._p
    for _ in range(len(lines) + 2):
        new_p = deepcopy(proto)
        anchor.addnext(new_p)
        anchor = new_p
    for k, line in enumerate(lines):
        par = doc.paragraphs[1 + k]
        align = WD_ALIGN_PARAGRAPH.LEFT if spec.get("long_id_align_left", True) and LONG_TOKEN_RE.search(line) else None
        set_runs(par, [(line, False)], "仿宋", 14.0, align=align)
    for k in range(2):
        set_runs(doc.paragraphs[1 + len(lines) + k], [], "仿宋", 14.0)
    set_runs(doc.paragraphs[-1], [(date_str, False)], "仿宋", 14.0, align=WD_ALIGN_PARAGRAPH.RIGHT)

    if spec.get("keep_together", True):
        for p in doc.paragraphs:
            p.paragraph_format.keep_together = True

    full_text = "\n".join(p.text for p in doc.paragraphs)
    if "【" in full_text or "】" in full_text:
        raise ValueError("Unresolved placeholder remains in initial opinion")

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    if spec.get("clean_props", True):
        strip_docx_metadata(output_path)

    return {
        "output": str(output_path),
        "stage": "INITIAL",
        "category_key": cat_meta["key"],
        "opinion_category": cat_meta["opinion_category"],
        "findings_mode": findings_mode,
        "findings_count": len(ordered),
        "suppressed_count": len(suppressed),
        "suppressed": suppressed,
    }


def build_opinion(
    spec: dict,
    output_path: str | Path,
    profile_path: str | Path | None = None,
    template_path: str | Path | None = None,
    force: bool = False,
    blank_findings: bool = False,
) -> dict:
    output = Path(output_path).resolve()
    if output.exists() and not force:
        raise FileExistsError(f"Output already exists (use --force to overwrite): {output}")
    if blank_findings:
        spec = dict(spec)
        raw_mode = spec.get("findings_mode")
        if raw_mode is None or str(raw_mode).strip().lower() in {"", "normal"}:
            spec["findings_mode"] = "pending"
    profile = load_profile(profile_path)
    stage = str(spec.get("stage", "PAYMENT")).upper()
    if stage not in {"INITIAL", "PAYMENT", "SETTLEMENT"}:
        raise ValueError(f"Unsupported stage: {stage}")
    if template_path is None:
        tpl_name = "初审意见.docx" if stage == "INITIAL" else "审核意见.docx"
        tpl = ROOT_DIR / "templates" / tpl_name
    else:
        tpl = Path(template_path).resolve()
    if stage == "INITIAL":
        return render_initial(spec, tpl, output, profile)
    return render_payment(spec, tpl, output, profile)


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", required=True, help="JSON spec describing the batch opinion")
    parser.add_argument("--output", required=True, help="Output .docx path")
    parser.add_argument("--profile", help="Optional project_profile.json path")
    parser.add_argument("--template", help="Optional override Word template path")
    parser.add_argument("--force", action="store_true", help="Overwrite existing output file")
    parser.add_argument(
        "--blank-findings",
        action="store_true",
        help="Render opinion with pending placeholder (or spec findings_mode='blank') instead of writing '无'",
    )
    args = parser.parse_args(argv)
    spec = load_json(args.input)
    result = build_opinion(
        spec,
        args.output,
        args.profile,
        args.template,
        force=args.force,
        blank_findings=args.blank_findings,
    )
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
