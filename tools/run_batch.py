"""One-command two-stage batch pipeline runner (stage1 preset dock + stage2 finalize)."""
from __future__ import annotations

import argparse
from datetime import date
from decimal import Decimal, ROUND_HALF_UP
import json
from pathlib import Path
import re
import sys

from docx import Document
from openpyxl import Workbook, load_workbook

TOOLS_DIR = Path(__file__).resolve().parent
ROOT_DIR = TOOLS_DIR.parent
if str(TOOLS_DIR) not in sys.path:
    sys.path.insert(0, str(TOOLS_DIR))

import batch_lint  # noqa: E402
import build_audit_table  # noqa: E402
import fact_audit  # noqa: E402
import fill_checklist  # noqa: E402
import render_opinion  # noqa: E402
import stage_timings  # noqa: E402
import unzip_gbk  # noqa: E402

CN_ITEM_NUMS = ("", "（一）", "（二）", "（三）", "（四）", "（五）", "（六）")
ARTIFACT_KEYS = ("audit", "checklist", "opinion")
ARTIFACT_META_KEYS = {"audit": "audit_xlsx", "checklist": "checklist_xlsx", "opinion": "opinion_docx"}
DEFAULT_PUBLIC_BASES = [
    "《中华人民共和国土地管理法》（2019年修正版）；",
    "《中华人民共和国土地管理法实施条例》（2021修订）；",
    "《征地补偿安置协议书》《地上青苗、竹、果、木征收补偿协议》等。",
]


def _sha256(path: Path) -> str:
    import hashlib

    with Path(path).open("rb") as stream:
        return hashlib.file_digest(stream, "sha256").hexdigest()


def _resolve_registry(meta: dict) -> dict[str, str]:
    """Registered automatic outputs (absolute path -> full SHA256) from a previous run_meta."""
    registry: dict[str, str] = {}
    artifacts = meta.get("artifacts") or {}
    for key in ARTIFACT_KEYS:
        rec = artifacts.get(key) or {}
        path, digest = rec.get("path"), rec.get("sha256")
        if path and digest:
            registry[str(Path(path).resolve())] = str(digest)
    if not registry:
        # Legacy meta without artifacts: no hash registration -> every existing target stays protected.
        return {}
    return registry


def _is_number(value) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def _artifact_records(paths: dict[str, Path], stage: str) -> dict[str, dict]:
    records = {}
    for key in ARTIFACT_KEYS:
        p = paths.get(key)
        if p is not None and Path(p).is_file():
            records[key] = {
                "path": str(Path(p).resolve()),
                "sha256": _sha256(Path(p)),
                "stage": stage,
                "bytes": Path(p).stat().st_size,
            }
    return records


def _inside(child: Path, parent: Path) -> bool:
    try:
        child.resolve().relative_to(parent.resolve())
        return True
    except ValueError:
        return False


def _precheck_targets(
    targets: dict[str, Path],
    *,
    out_dir: Path,
    source_dir: Path,
    registry: dict[str, str],
    force: bool,
) -> list[dict]:
    """Refuse to touch anything that is not this run's own automatic output.

    Every problem is reported with a reason so the caller can list them all at once.
    """
    problems: list[dict] = []
    for key, target in targets.items():
        t = Path(target)
        label = ARTIFACT_META_KEYS.get(key, key)
        if not _inside(t, out_dir):
            problems.append({"artifact": key, "target": str(t), "reason": "TARGET_OUTSIDE_OUT_DIR",
                             "message": f"{label} 目标 {t} 不在本次 --out 目录 {out_dir} 内，拒绝写入（不得越入原件或其他批次）"})
            continue
        if _inside(t, source_dir) or _inside(out_dir, source_dir):
            problems.append({"artifact": key, "target": str(t), "reason": "TARGET_IN_SOURCE",
                             "message": f"{label} 目标位于送审原件目录 {source_dir} 内，原件只读，拒绝写入"})
            continue
        if not t.exists():
            continue
        if not force:
            problems.append({"artifact": key, "target": str(t), "reason": "TARGET_EXISTS",
                             "message": f"{label} 目标已存在（{t.name}），默认拒绝覆盖；确认只覆盖本次自动成果时再加 --force"})
            continue
        registered = registry.get(str(t.resolve()))
        if not registered:
            problems.append({"artifact": key, "target": str(t), "reason": "TARGET_UNREGISTERED",
                             "message": f"{label} 目标已存在但本次运行登记中无其哈希（可能属历史批次或未登记自动稿），受保护；请改用新的 --out 目录另存"})
            continue
        actual = _sha256(t)
        if actual != registered:
            problems.append({"artifact": key, "target": str(t), "reason": "TARGET_HUMAN_CHANGED",
                             "message": f"{label} 目标自上次自动生成后被改动（登记 {registered[:12]}…，现 {actual[:12]}…），视为人工修改，--force 也不得覆盖；请另存新目录"})
    return problems



def _dec(val, default: str = "0") -> Decimal:
    d = fact_audit._dec(val)
    return d if d is not None else Decimal(default)


def _q2(val: Decimal) -> Decimal:
    return val.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def _extract_bases_from_docx(doc_path: Path) -> list[str]:
    doc = Document(str(doc_path))
    paras = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    try:
        i1 = next(i for i, t in enumerate(paras) if t.startswith("二、审核依据"))
        i2 = next(i for i, t in enumerate(paras) if i > i1 and t.startswith("三、审核意见"))
    except StopIteration:
        return []
    out = []
    for txt in paras[i1 + 1 : i2]:
        cleaned = re.sub(r"^\d+[.、．]\s*", "", txt).strip()
        if cleaned and "【" not in cleaned and "】" not in cleaned:
            out.append(cleaned)
    return out


def _resolve_bases(
    bases_arg: str | None,
    gold_sample_arg: str | None,
    profile_path: str | Path | None,
    table_spec: dict,
) -> list[str]:
    """本批审核依据。

    显式 `--bases` / `table_spec["bases"]` 一律原样返回（人工已定的依据不再改写）；
    从样板或公共默认值复制时，纯坟墓/纯房屋批次按类别把土地、青苗主协议换成
    对应类别协议（Profile 的 `opinion.protocol_basis_by_kind` 可覆盖）。
    """
    if table_spec.get("bases"):
        return list(table_spec["bases"])
    if bases_arg:
        raw = json.loads(Path(bases_arg).read_text(encoding="utf-8-sig"))
        return [str(x).strip() for x in raw if str(x).strip()]
    copied: list[str] | None = None
    if gold_sample_arg and Path(gold_sample_arg).is_file():
        extracted = _extract_bases_from_docx(Path(gold_sample_arg))
        if extracted:
            copied = extracted
    if copied is None and profile_path:
        pp = Path(profile_path).resolve()
        cfg = pp.parent / "config.json"
        if pp.parent.name == ".local" and cfg.is_file():
            try:
                cfg_data = json.loads(cfg.read_text(encoding="utf-8-sig"))
                gs = cfg_data.get("gold_sample_opinion")
                if gs and Path(gs).is_file():
                    extracted = _extract_bases_from_docx(Path(gs))
                    if extracted:
                        copied = extracted
            except Exception:
                pass
    if copied is None:
        copied = list(DEFAULT_PUBLIC_BASES)
    profile = render_opinion.load_profile(profile_path) if profile_path else render_opinion.load_profile(None)
    cats = table_spec.get("categories") or ([table_spec["kind"]] if table_spec.get("kind") else [])
    kind = render_opinion.protocol_basis_kind(cats, table_spec.get("kind"))
    return render_opinion.switch_protocol_basis(copied, kind, profile)


def _detect_batch_name(source: Path, files: list[Path], profile: dict) -> str:
    segments = [str(s) for s in profile.get("project", {}).get("segments", []) if str(s).strip()]
    short_name = str(profile.get("project", {}).get("short_name", "") or "")
    full_name = str(profile.get("project", {}).get("full_name", "") or "")

    candidates = [source.stem] + [f.stem for f in files]
    for cand in candidates:
        for seg in segments:
            stem = seg[:-1] if seg.endswith("段") else seg
            m = re.search(rf"({re.escape(stem)}段?第[一二三四五六七八九十百零\d]+批)", cand)
            if m:
                return m.group(1)

    for cand in candidates:
        cleaned = cand
        for prefix in sorted((x for x in (full_name, short_name) if x and "【" not in x), key=len, reverse=True):
            cleaned = cleaned.replace(prefix, "")
        cleaned = re.sub(r"^\d+", "", cleaned).strip()
        m = batch_lint.SEG_BATCH_RE.search(cleaned)
        if m:
            return m.group(0)
        m2 = batch_lint.GENERIC_BATCH_RE.search(cleaned)
        if m2:
            return m2.group(0)
    raise ValueError(f"Unable to detect batch name from {source.name}; pass --batch explicitly")


def _as_xlsx_if_needed(path: Path, tmp_dir: Path) -> Path:
    if path.suffix.lower() == ".xlsx":
        return path
    sheets, err = fact_audit._load_xls(path)
    if err or not sheets:
        raise RuntimeError(err or f"Failed to load {path.name}")
    wb = Workbook()
    wb.remove(wb.active)
    for sh in sheets:
        ws = wb.create_sheet(title=sh.title[:31] or "Sheet1")
        for (r, c), val in sh.values.items():
            ws.cell(r, c).value = val
        for r1, c1, r2, c2 in sh.merged:
            ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
    out = tmp_dir / f"{path.stem}.converted.xlsx"
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    wb.close()
    return out


def _pick_source_spreadsheets(files: list[Path], work_dir: Path) -> tuple[Path | None, Path | None, Path | None]:
    excel_files = [f for f in files if f.suffix.lower() in {".xlsx", ".xls"} and "符合性" not in f.name]
    sum_cand = None
    land_det_cand = None
    tree_det_cand = None

    # Prefer deepest path inside batch subfolder (avoids outer cross-batch summary if both exist)
    excel_sorted = sorted(excel_files, key=lambda p: (len(p.parts), 0 if p.suffix.lower() == ".xlsx" else 1), reverse=True)
    for f in excel_sorted:
        name = f.name
        if sum_cand is None and ("汇总" in name or "统计" in name) and "明细" not in name:
            sum_cand = f
        elif tree_det_cand is None and ("明细" in name) and any(k in name for k in ("果树", "竹果木", "竹、果", "林木", "竹")):
            tree_det_cand = f
        elif land_det_cand is None and ("明细" in name) and not any(k in name for k in ("果树", "竹果木", "林木")):
            land_det_cand = f

    conv_dir = work_dir / "converted"
    return (
        _as_xlsx_if_needed(sum_cand, conv_dir) if sum_cand else None,
        _as_xlsx_if_needed(land_det_cand, conv_dir) if land_det_cand else None,
        _as_xlsx_if_needed(tree_det_cand, conv_dir) if tree_det_cand else None,
    )


def _header_blob(path: Path, max_rows: int = 8, max_cols: int = 45) -> str:
    """Read a workbook header region only; unreadable/empty carriers yield ''."""
    try:
        if path.suffix.lower() == ".xlsx":
            wb = load_workbook(path, data_only=True, read_only=True)
            try:
                ws = wb.worksheets[0]
                parts = []
                for r, row in enumerate(ws.iter_rows(min_row=1, max_row=max_rows, max_col=max_cols), start=1):
                    if r > max_rows:
                        break
                    parts.extend(str(c.value) for c in row if c.value not in (None, ""))
                return " ".join(parts)
            finally:
                wb.close()
        sheets, err = fact_audit._load_xls(path)
        if err or not sheets:
            return ""
        sh = sheets[0]
        return " ".join(
            str(sh.values[(r, c)]) for (r, c) in sorted(sh.values) if r <= max_rows and c <= max_cols
        )
    except Exception:
        return ""


def _classify_carrier(blob: str) -> str | None:
    """Classify one spreadsheet carrier by its own header structure, never by an attachment name."""
    if any(k in blob for k in ("墓号", "坟墓", "穴数", "墓主")):
        return "grave"
    land_hits = sum(1 for k in ("地号", "征地面积", "留用地", "农用地", "林地", "园地", "未利用地") if k in blob)
    building_hits = sum(1 for k in ("檐高", "构筑物", "构建物", "房屋", "建筑物", "建筑面积") if k in blob)
    if land_hits >= 2 and building_hits == 0:
        return "land"
    if building_hits >= 1 and land_hits == 0:
        return "building"
    return None


def _infer_kind(kind_arg: str, files: list[Path], spreadsheets: list[Path] | None = None) -> str:
    """Judge the batch kind from the main summary/detail structure; attachments never decide."""
    if kind_arg != "auto":
        return kind_arg

    carriers = list(spreadsheets or [])
    if not carriers:
        carriers = [
            f for f in files
            if f.suffix.lower() in {".xlsx", ".xls"} and "符合性" not in f.name and not fact_audit._is_ignored_file(f)
        ]
    # Main carriers first: 汇总/统计 then 明细/登记; other attachments only as weak evidence.
    def _rank(p: Path) -> tuple[int, int, str]:
        name = p.name
        if ("汇总" in name or "统计" in name) and "明细" not in name:
            return (0, -len(p.parts), name)
        if "明细" in name or "登记" in name:
            return (1, -len(p.parts), name)
        return (2, -len(p.parts), name)

    votes: dict[str, list[str]] = {}
    rank_of: dict[str, int] = {}
    for p in sorted(carriers, key=_rank):
        blob = _header_blob(p)
        if not blob.strip():
            continue  # empty / unreadable carrier never blocks the main material
        kind = _classify_carrier(blob)
        if kind:
            votes.setdefault(kind, []).append(p.name)
            rank_of[p.name] = _rank(p)[0]

    if not votes:
        # No structured spreadsheet evidence: fall back to the delivered carrier names.
        joined = " ".join(f.name for f in files)
        if "坟墓" in joined:
            return "grave"
        if any(k in joined for k in ("构建物", "构筑物", "房屋")):
            return "building"
        return "land"
    if len(votes) == 1:
        return next(iter(votes))
    # Several structured readings: the main summary (rank 0) decides; attachments never do.
    primary = [k for k, names in votes.items() if any(rank_of.get(n) == 0 for n in names)]
    if len(primary) == 1:
        return primary[0]
    raise ValueError(
        "自动分类存在歧义（"
        + "；".join(f"{k}: {', '.join(v[:3])}" for k, v in sorted(votes.items()))
        + "），请用 --kind land|building|grave 明确指定"
    )


def _compute_land_overview(table_spec: dict, profile: dict, cats: list[str]) -> tuple[dict, str, list[dict]]:
    rows = table_spec.get("rows", [])
    cls_totals = [Decimal("0")] * 6
    total_area = Decimal("0")
    land_amt = Decimal("0")
    res_amt = Decimal("0")
    crop_area = Decimal("0")
    crop_amt = Decimal("0")
    pond_area = Decimal("0")
    pond_amt = Decimal("0")
    tree_area = Decimal("0")
    tree_qty = Decimal("0")
    tree_amt = Decimal("0")

    for r in rows:
        areas_norm = build_audit_table._normalize_areas(r.get("areas") if "areas" in r else r.get("area"))
        for k in range(6):
            cls_totals[k] += _dec(areas_norm[k])
        row_area = _dec(r.get("area_total")) if r.get("area_total") is not None else sum((_dec(x) for x in areas_norm), Decimal("0"))
        total_area += row_area
        land_amt += _dec(r.get("land_amt"))
        res_amt += _dec(r.get("res_amt"))
        crop_area += _dec(r.get("crop_area"))
        crop_amt += _dec(r.get("crop_amt"))
        pond_area += _dec(r.get("pond_area") if "pond_area" in r else r.get("wat_area"))
        pond_amt += _dec(r.get("pond_amt") if "pond_amt" in r else r.get("wat_amt"))
        tree_area += _dec(r.get("tree_area"))
        tree_qty += _dec(r.get("tree_qty"))
        tree_amt += _dec(r.get("tree_amt"))

    land_amt = _q2(land_amt)
    res_amt = _q2(res_amt)
    crop_amt = _q2(crop_amt)
    pond_amt = _q2(pond_amt)
    tree_amt = _q2(tree_amt)
    land_res = land_amt + res_amt
    sub_total = land_res + crop_amt + pond_amt + tree_amt

    batch = table_spec["batch"]
    cls_names = build_audit_table.CLASS_NAMES
    cls_parts = [f"{cls_names[k]}{cls_totals[k]:.4f}亩" for k in range(6) if cls_totals[k] > 0]
    cls_phrase = f"其中{'、'.join(cls_parts)}，" if cls_parts else ""

    items: list[dict] = [
        {
            "text": f"（一）征收土地{total_area:.4f}亩，{cls_phrase}土地补偿{land_amt:.2f}元，留用地补偿{res_amt:.2f}元，合计{land_res:.2f}元。",
            "amount": f"{land_res:.2f}",
        }
    ]
    idx = 2
    if "crop" in cats or crop_amt > 0:
        items.append({
            "text": f"{CN_ITEM_NUMS[idx]}基础青苗{crop_area:.4f}亩，补偿{crop_amt:.2f}元。",
            "amount": f"{crop_amt:.2f}",
        })
        idx += 1
    if "pond" in cats or pond_amt > 0:
        items.append({
            "text": f"{CN_ITEM_NUMS[idx]}鱼塘水面{pond_area:.4f}亩，补偿{pond_amt:.2f}元。",
            "amount": f"{pond_amt:.2f}",
        })
        idx += 1
    if "tree" in cats or tree_amt > 0:
        qty_desc = f"{tree_area:.4f}亩" if tree_area > 0 else f"{int(tree_qty) if tree_qty == int(tree_qty) else tree_qty}棵"
        items.append({
            "text": f"{CN_ITEM_NUMS[idx]}竹果木{qty_desc}，补偿{tree_amt:.2f}元。",
            "amount": f"{tree_amt:.2f}",
        })
        idx += 1

    cat_meta = render_opinion.resolve_category_meta(cats, profile)
    if len(items) > 1 and idx < len(CN_ITEM_NUMS):
        items.append({
            "text": f"{CN_ITEM_NUMS[idx]}上述{cat_meta['opinion_category']}合计{sub_total:.2f}元。",
            "amount": f"{sub_total:.2f}",
            "is_total": True,
        })

    sub_str = f"{sub_total:.2f}"
    amounts = {"submitted": sub_str, "audited": sub_str, "delta": "0.00"}
    summary_text = f"根据本批送审资料，{batch}已完成征地面积{total_area:.4f}亩，送审补偿金额为{sub_str}元，其中："
    return amounts, summary_text, items


def _read_cached_workbook_amounts(audit_xlsx: Path, kind: str) -> dict[str, str] | None:
    wb = load_workbook(audit_xlsx, data_only=True)
    try:
        sum_name = next((n for n in wb.sheetnames if "汇总" in n and not n.startswith("打印_")), None)
        if not sum_name:
            return None
        ws = wb[sum_name]
        tot_r = next((r for r in range(1, ws.max_row + 1) if str(ws.cell(r, 1).value or "").strip() == "合计"), None)
        if tot_r is None:
            return None
        if kind == "land":
            s_col, a_col, d_col = "AD", "AE", "AF"
        elif kind == "building":
            s_col, a_col, d_col = "E", "F", "G"
        else:
            s_col, a_col, d_col = "D", "F", "G"
        sv = fact_audit._dec(ws[f"{s_col}{tot_r}"].value)
        av = fact_audit._dec(ws[f"{a_col}{tot_r}"].value)
        dv = fact_audit._dec(ws[f"{d_col}{tot_r}"].value)
        if sv is None or av is None:
            return None
        dv = dv if dv is not None else (av - sv)
        return {"submitted": f"{_q2(sv):.2f}", "audited": f"{_q2(av):.2f}", "delta": f"{_q2(dv):.2f}"}
    finally:
        wb.close()


def _detect_summary_title(summary_xlsx: Path | None, short_prefix: str, cats: set[str]) -> str:
    if summary_xlsx and summary_xlsx.is_file():
        wb = load_workbook(summary_xlsx, data_only=True)
        try:
            ws = wb.worksheets[0]
            a1 = str(ws["A1"].value or "").strip()
            if a1 and "【" not in a1 and "】" not in a1:
                return a1
        finally:
            wb.close()
        stem = re.sub(r"[（(][^）)]*[）)]$", "", summary_xlsx.stem).strip()
        if stem and "【" not in stem:
            return stem
    return fill_checklist._default_summary_name(short_prefix, cats)


# Match the requested carrier and subject together. Optional or embedded attachments
# need a reviewed source before they can receive a tick.
_SUBJECT = {
    "land": r"(?:征地|土地)", "crop": r"(?:基础青苗|青苗)",
    "tree": r"(?:竹|果木|果树|林木)", "pond": "鱼塘",
    "building": r"(?:构建物|构筑物|建筑物|房屋)", "grave": "坟墓",
}
_DETAIL_ROWS = {9: "land", 40: "land", 13: "tree", 46: "tree", 18: "pond",
                53: "pond", 24: "building", 61: "building", 30: "grave", 69: "grave"}
_REGISTER_ROWS = {10: "land", 42: "land", 14: "tree", 47: "tree", 19: "pond",
                  55: "pond", 26: "building", 63: "building", 31: "grave", 72: "grave"}
_AGREEMENT_ROWS = {38: "land", 39: "crop", 45: "tree", 52: "pond", 60: "building", 68: "grave"}
_MAP_ROWS = {11, 15, 20, 34, 41, 54}
_IMAGE_SUFFIXES = {".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tif", ".tiff", ".heic"}
_PHOTO_ROWS = {32, 33, 48, 70, 71}
# 扫描件资料行：只有扫描件载体，电子版列一律不适用（与 profile 默认 scan_only_rows 同口径）。
_SCAN_ONLY_ROWS = frozenset(render_opinion.DEFAULT_PROFILE["checklist"]["scan_only_rows"])
# 材料合并在“合卷 PDF”里、文件名不带行主语的行，按凭证关键词放行。
# 这些载体常以独立图片（.jpg/.png）报送，因此扫描件匹配同时看 PDF 与图片文件名。
_ROW_SCAN_KEYWORDS = {
    43: r"(?:登记证|集体经济组织|集体组织|经济组织|银行账号|开户许可|集体账户)",
    48: r"(?:照片|影像)",
    49: r"(?:银行卡|身份证|存折|银行账号)",
    56: r"(?:银行卡|身份证|存折|银行账号)",
    65: r"(?:银行卡|身份证|存折|银行账号)",
    73: r"(?:银行卡|身份证|存折|银行账号)",
    70: r"(?:现状照片|照片)",
    71: r"(?:管理人照片|坟墓管理人|持标记)",
    27: r"(?:不动产权证|房产权证|房产证|产权证|权属证明)",
    64: r"(?:不动产权证|房产权证|房产证|产权证|权属证明)",
}
# 第50行“关于…地块土地及地上…补偿协议书”是权属协议，不能顶第39行基础青苗协议。
_ROW50_OWNERSHIP_RE = re.compile(r"^\s*[\d.、．\-]*\s*关于.{0,12}地块土地及地上")


def _is_crop_agreement_name(name: str) -> bool:
    """第39行基础青苗协议：文件名同时写“青苗”“协议”即认。

    近 5 包合卷扫描件多命名为“…基础青苗及竹果木补偿协议书”，合卷里混装竹果木
    不能据此否决青苗协议；只有文件名不含“青苗”、且明确以竹果木为主语时才否决
    （该情形仍走后面的类别主干判断）。
    """
    if _ROW50_OWNERSHIP_RE.match(name):
        return False
    if re.match(r"^\s*[\d.、．\-]*\s*(?:权属|产权|附表|整改)", name):
        return False
    return "青苗" in name and "协议" in name


def _receipt_filename_matches(row: int, medium: str, name: str) -> bool:
    # 汇总表只有电子版来源（下发统计表/汇总表），扫描件列不适用。
    if row in fill_checklist.SUMMARY_ROWS:
        return medium == "electronic" and bool(re.search(r"(?:汇总|统计)表", name)) and "明细" not in name
    # 扫描件资料行不得被勾到电子版列。
    if medium == "electronic" and row in _SCAN_ONLY_ROWS:
        return False
    if medium == "scan" and row in _ROW_SCAN_KEYWORDS:
        return bool(re.search(_ROW_SCAN_KEYWORDS[row], name))
    # 第39行合卷名常同时写“青苗”和“竹果木”，含青苗+协议的扫描件直接认，
    # 不能再被后面的“竹果木”类别主干否决（近 5 包反复手改的误标点）。
    if row == 39 and medium == "scan" and _is_crop_agreement_name(name):
        return True
    subject = (_DETAIL_ROWS | _REGISTER_ROWS | _AGREEMENT_ROWS).get(row)
    # 文件名写了明确的类别主语时才校验主语：写了别类主语（如“竹果木原始登记表”对第 42 行土地）直接否决，
    # 一个类别主语都没写（如“1.原始登记扫描件”）则不因缺主语否决，交由后面的行规则判断。
    if subject:
        written = [key for key, pattern in _SUBJECT.items() if re.search(pattern, name)]
        if written and subject not in written:
            return False
    if row in _DETAIL_ROWS:
        if medium == "electronic":
            if "明细" in name:
                return True
            # “登记表”只对竹果木明细行放宽（源文件常命名“…征地果树、林木、竹登记表.xlsx”），
            # 土地/鱼塘/构建物/坟墓明细行仍要求“明细”。
            return row in {13, 46} and "登记表" in name
        return bool(re.search(r"(?:八方|七方|八方签字|七方签字)", name))
    if row in _REGISTER_ROWS:
        return "原始登记" in name or "原始清点" in name
    if row in _AGREEMENT_ROWS:
        # 以权属/产权/附表/整改开头的权属协议或附件是另一种载体，不是征收补偿协议。
        if re.match(r"^\s*[\d.、．\-]*\s*(?:权属|产权|附表|整改)", name):
            return False
        # 第50行载体“关于征地地块土地及地上竹果木补偿协议书”单列，不算第45行协议。
        if re.match(r"^\s*[\d.、．\-]*\s*关于.{0,12}地块土地及地上", name):
            return False
        if "协议" not in name:
            return False
        if row == 38:
            return bool(re.search(r"(?:征地|土地)(?:征收|补偿安置|补偿|安置)?协议", name))
        if row == 39:
            # 合卷名里的“竹果木”常出现在备注括号内，不据此否决青苗协议。
            core = re.sub(r"[（(][^）)]*[）)]", "", name)
            return not re.search(_SUBJECT["tree"], core)
        return True
    if row in _MAP_ROWS:
        if row in {20, 54} and "鱼塘" not in name:
            return False
        if row == 34 and "坟墓" not in name:
            return False
        if row == 41:
            # 合卷名常写“征收土地协议书、测绘拼图”，合卷内含红线图；名字含“协议”不再否决。
            return bool(re.search(r"红线图|测量拼图|测绘拼图|土地拼图|丈量拼图", name))
        return "协议" not in name and bool(re.search("红线图|测量拼图|测绘拼图|土地拼图", name))
    if row in {25, 62}:
        # 构建物测绘成果报告：文件名有“成果报告”即可，不强制带“测绘”二字。
        return bool(re.search(r"(?:测绘)?成果报告", name))
    return False


def _auto_checklist_rows(stage, cats, has_land_crop, hide_row39, files, source_dir):
    visible = fill_checklist._visible_rows_for(stage, cats, has_land_crop, hide_row39)
    tpl = load_workbook(ROOT_DIR / "templates" / "资料符合性核查表.xlsx", read_only=True)
    try:
        items = [(r, str(name)) for r, (number, name) in enumerate(
            tpl["资料符合性核查表"].iter_rows(min_row=1, min_col=2, max_col=3, values_only=True), 1
        ) if r in visible and str(number).isdigit()]
    finally:
        tpl.close()

    rows, review = {}, {}
    pdfs = [p for p in files if p.suffix.lower() == ".pdf"]
    images = [p for p in files if p.suffix.lower() in _IMAGE_SUFFIXES]
    documents = [p for p in files if p.suffix.lower() in {".doc", ".docx"}]
    sheets = [p for p in files if p.suffix.lower() in {".xls", ".xlsx"}]
    for row, label in items:
        key = str(row)
        rows[key], review[key] = {}, {}
        if stage == "INITIAL":
            # 初审：明细表行按电子表格收件，其余行只看扫描件。
            media = ["electronic"] if row in fill_checklist.SUMMARY_ROWS | _DETAIL_ROWS.keys() else []
            if row not in fill_checklist.SUMMARY_ROWS and row not in _DETAIL_ROWS:
                media.append("scan")
        else:
            # 请款/结算：只有汇总行走电子版列；“（八方签字）”这类登记明细表是签字扫描件，
            # 电子版列不参与判断、留空，不再写 “/”。
            media = ["electronic"] if row in fill_checklist.SUMMARY_ROWS else ["scan"]
        for medium in media:
            # 扫描件列同时看 PDF 与独立图片（原始登记表、集体经济组织登记证等常以
            # .jpg 报送）；电子版列仍只认电子表格。
            carriers = sheets if medium == "electronic" else pdfs + images
            matches = [p for p in carriers if _receipt_filename_matches(row, medium, p.stem)]
            rows[key][medium] = "√" if matches else "/"
            candidates = matches or carriers
            if not matches and medium == "scan":
                candidates = images + pdfs + documents if row in _PHOTO_ROWS else pdfs + images + documents
            review[key][medium] = {
                "item": label, "status": "identified_carrier" if matches else "pending",
                "sources": [p.relative_to(source_dir).as_posix() for p in candidates],
            }
    return rows, review


def _validate_reviewed_sources(evidence: list, source_dir: Path, mark: str) -> None:
    """Check the locator. The reviewer supplies the interpretation of the page."""
    for loc in evidence:
        if loc == {"scope": "batch"} and mark in {"/", "×"}:
            continue
        if not isinstance(loc, dict) or not isinstance(loc.get("file"), str):
            raise ValueError("收件依据须注明本批相对文件名")
        relative = Path(loc["file"])
        source = (source_dir / relative).resolve()
        if relative.is_absolute() or not source.is_relative_to(source_dir) or not source.is_file():
            raise ValueError(f"收件依据不在本批原件中: {relative}")
        if source.suffix.lower() == ".pdf":
            import pymupdf
            page = loc.get("page")
            with pymupdf.open(source) as doc:
                if type(page) is not int or not 1 <= page <= len(doc):
                    raise ValueError(f"收件依据须注明有效物理页: {relative}")


def _pending_receipts(spec):
    review = spec.get("receipt_review")
    if review is None:
        return {"status": "legacy_unverified"}
    pending = [f"{row}/{col}" for row, media in review.items() for col, item in media.items()
               if item["status"] == "pending"]
    return {"status": "pending" if pending else "recorded", "items": pending}


def cmd_stage1(args: argparse.Namespace) -> int:
    source = Path(args.source).resolve()
    out_dir = Path(args.out).resolve()
    work_dir = Path(args.work).resolve()
    if not source.exists():
        raise FileNotFoundError(f"Source not found: {source}")
    work_dir.mkdir(parents=True, exist_ok=True)
    out_dir.mkdir(parents=True, exist_ok=True)

    profile = render_opinion.load_profile(args.profile)
    project_cfg = profile.get("project") or {}
    project_full = str(project_cfg.get("full_name") or "")
    project_short = str(project_cfg.get("short_name") or "")
    if source.is_file() and source.suffix.lower() == ".zip":
        if work_dir == source.parent:
            raise ValueError("--work directory must be separate from zip directory")
        src_dir = work_dir / "source"
        src_dir.mkdir(parents=True, exist_ok=True)
        with stage_timings.stage("unpack"):
            extracted = unzip_gbk.extract(source, src_dir)
            for f in list(extracted):
                if f.suffix.lower() == ".zip":
                    unzip_gbk.extract(f, f.with_suffix(""))
    else:
        src_dir = source

    with stage_timings.stage("inspect"):
        all_files = sorted(
            p for p in src_dir.rglob("*")
            if p.is_file() and not fact_audit._is_ignored_file(p)
        )
        batch = args.batch.strip() if args.batch else _detect_batch_name(source, all_files, profile)
        # 显式 --batch 常写成“项目简称/全称 + 东段第一批”；先剥离重复前缀，
        # 落盘的 spec、审核表标题与意见标题才不会与项目全称连读成“全称 + 简称”。
        batch = render_opinion.strip_project_prefix(batch, project_full, project_short)
        # 1. Pick source spreadsheets first, then judge the batch kind from their structure.
        sum_xlsx, land_det_xlsx, tree_det_xlsx = _pick_source_spreadsheets(all_files, work_dir)
        kind = _infer_kind(args.kind, all_files, [p for p in (sum_xlsx, land_det_xlsx, tree_det_xlsx) if p])
    stage = args.stage.upper()
    recalc_mode = None if args.recalc == "none" else args.recalc

    # 2. Deterministic fact audit
    with stage_timings.stage("fact"):
        fact_rep = fact_audit.audit_batch(
            src_dir,
            standards_path=args.standards,
            profile_path=args.profile,
        )
        (work_dir / "fact_audit_report.json").write_text(json.dumps(fact_rep, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        (work_dir / "fact_audit_report.md").write_text(fact_audit.format_markdown(fact_rep), encoding="utf-8")

    # 3. Extract / load table spec & build audit workbook
    extract_started = stage_timings.begin()
    if args.table_spec:
        table_spec = render_opinion.load_json(args.table_spec)
        # 显式 table_spec 自带 batch 时同样规范化，保证 table_spec.json /
        # opinion_spec.json / checklist_spec.json / run_meta.json 与 overview_summary
        # 都不带重复前缀（文件名与审核表标题仍由 short 前缀补齐一次）。
        if table_spec.get("batch"):
            table_spec["batch"] = render_opinion.strip_project_prefix(
                str(table_spec["batch"]), project_full, project_short
            )
        table_spec.setdefault("batch", batch)
        # 显式 table_spec 常常只写 rows：用命令行/载体推断出的 kind 补齐本批类别，
        # 否则纯坟墓/纯房屋批次会被当成土地批次（第 10 条仍引用土地、青苗主协议）。
        spec_kind = str(table_spec.get("kind") or "").strip().lower() or str(kind or "").strip()
        if spec_kind and not str(table_spec.get("kind") or "").strip():
            table_spec["kind"] = spec_kind
        if spec_kind in {"grave", "building"} and not table_spec.get("categories"):
            table_spec["categories"] = [spec_kind]
    elif kind == "land":
        if sum_xlsx is None:
            raise FileNotFoundError(f"No submitted land summary spreadsheet found under {src_dir}")
        table_spec = build_audit_table.extract_land_summary_spec(
            sum_xlsx,
            land_detail_path=land_det_xlsx,
            tree_detail_path=tree_det_xlsx,
            batch=batch,
        )
    else:
        # 非土地批次（房屋/坟墓）没有可复用的自动抽表器：产出待核模板后明确停靠，
        # 不生成三件套、不把“阶段一完成”写在结果里。
        tpl_hint = work_dir / "table_spec.template.json"
        tpl_hint.write_text(
            json.dumps({"kind": kind, "categories": [kind], "batch": batch, "village": "", "rows": []}, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
        pending = {
            "stage": "stage1",
            "status": "pending_table_spec",
            "batch": batch,
            "kind": kind,
            "source_dir": str(src_dir),
            "work_dir": str(work_dir),
            "out_dir": str(out_dir),
            "reason": "TABLE_SPEC_REQUIRED",
            "template": str(tpl_hint),
            "deliverables_created": False,
            "fact_audit": {"errors": fact_rep["errors"], "warnings": fact_rep["warnings"],
                           "report_md": str(work_dir / "fact_audit_report.md")},
            "note": (
                f"{kind} 批次暂不支持自动抽表：已按类别写出待核模板 {tpl_hint.name}，"
                "三件套尚未生成。补齐 rows 后加 --table-spec 重跑 stage1；"
                "在此之前不得把本批称为“阶段一完成”。"
            ),
        }
        (work_dir / "stage1_pending.json").write_text(
            json.dumps(pending, ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
        )
        print(json.dumps(pending, ensure_ascii=False, indent=2))
        return 3

    (work_dir / "table_spec.json").write_text(json.dumps(table_spec, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    stage_timings.end("extract", extract_started)
    cats = list(table_spec.get("categories") or ([kind] if kind != "land" else ["land"]))
    all_files_text = [f.name for f in all_files] + [str(x) for x in cats] + [batch]
    cat_meta = render_opinion.resolve_category_meta(cats, profile)
    prefix, _ = build_audit_table._resolve_prefix_and_cat(table_spec, profile)

    audit_xlsx = out_dir / f"{prefix}{cat_meta['table_category']}审核表.xlsx"
    build_started = stage_timings.begin()
    build_res = build_audit_table.build_audit_table(
        table_spec,
        audit_xlsx,
        profile_path=args.profile,
        recalc=recalc_mode,
        force=args.force,
    )
    stage_timings.end("build", build_started)
    # build_audit_table reports its own exclusive build/recalc split; prefer it so
    # the COM recalc is not counted once inside build and again as recalc.
    if _is_number(build_res.get("build_seconds")):
        stage_timings.replace_stage("build", float(build_res["build_seconds"]))
    if recalc_mode is not None and _is_number(build_res.get("recalc_seconds")):
        # Charge the callee-reported recalc time to the enclosing ``total`` stage
        # as a child: the wall clock already contains it, so counting it again
        # would make total's exclusive share overlap recalc.
        stage_timings.record_child("recalc", float(build_res["recalc_seconds"]))

    # 3. Build checklist spec & generate checklist
    cat_set = {str(c).strip().lower() for c in cats}
    has_land_crop = bool(
        "crop" in cat_set
        or any((r.get("crop_amt") or 0) or (r.get("crop_area") or 0) for r in table_spec.get("rows", []))
    )
    chk_cfg = profile.get("checklist", {})
    hide_row39 = bool(chk_cfg.get("hide_row39_when_no_land_crop", True))
    short_proj = str(profile.get("project", {}).get("short_name") or "")
    short_prefix = batch if (not short_proj or batch.startswith(short_proj)) else (short_proj + batch)
    sum_title = _detect_summary_title(sum_xlsx, short_prefix, cat_set)

    rows, review = _auto_checklist_rows(stage, cat_set, has_land_crop, hide_row39, all_files, src_dir)
    checklist_spec = {
        "stage": stage,
        "categories": cats,
        "has_land_crop": has_land_crop,
        "batch": batch,
        "summary_table_name": sum_title,
        "rows": rows,
        "receipt_review": review,
    }
    (work_dir / "checklist_spec.json").write_text(json.dumps(checklist_spec, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    chk_xlsx = out_dir / "征地拆迁资料符合性核查表（改）.xlsx"
    checklist_started = stage_timings.begin()
    fill_checklist.fill_checklist(checklist_spec, chk_xlsx, profile_path=args.profile, force=args.force)
    stage_timings.end("checklist", checklist_started)

    # 4. Build opinion spec & render stage1 pending Word opinion
    audit_date = args.audit_date or date.today().isoformat()
    if stage == "INITIAL":
        op_name = f"{prefix}{cat_meta['opinion_category']}初审意见.docx"
        opinion_spec = {
            "stage": "INITIAL",
            "categories": cats,
            "batch": batch,
            "audit_date": audit_date,
            "findings": [],
            "findings_mode": "pending",
        }
    else:
        if kind == "land":
            amounts, overview_summary, overview_items = _compute_land_overview(table_spec, profile, cats)
        else:
            cached = _read_cached_workbook_amounts(audit_xlsx, kind) or {"submitted": "0.00", "audited": "0.00", "delta": "0.00"}
            amounts = cached
            overview_summary = f"根据本批送审资料，{batch}送审补偿金额为{amounts['submitted']}元。"
            overview_items = []
        bases = _resolve_bases(args.bases, args.gold_sample, args.profile, table_spec)
        op_name = f"{prefix}{cat_meta['opinion_category']}的审核意见.docx"
        opinion_spec = {
            "stage": stage,
            "categories": cats,
            "batch": batch,
            "audit_date": audit_date,
            "amounts": amounts,
            "overview_summary": overview_summary,
            "overview_items": overview_items,
            "bases": bases,
            "findings": [],
            "findings_mode": "pending",
        }

    (work_dir / "opinion_spec.json").write_text(json.dumps(opinion_spec, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    op_docx = out_dir / op_name
    render_started = stage_timings.begin()
    render_opinion.build_opinion(opinion_spec, op_docx, profile_path=args.profile, blank_findings=True, force=args.force)
    stage_timings.end("render", render_started)

    meta = {
        "batch": batch,
        "kind": kind,
        "stage": stage,
        "source_dir": str(src_dir),
        "out_dir": str(out_dir),
        "work_dir": str(work_dir),
        "audit_xlsx": str(audit_xlsx),
        "checklist_xlsx": str(chk_xlsx),
        "opinion_docx": str(op_docx),
        "artifacts": _artifact_records(
            {"audit": audit_xlsx, "checklist": chk_xlsx, "opinion": op_docx}, "stage1"
        ),
        "written_at": date.today().isoformat(),
    }
    (work_dir / "run_meta.json").write_text(json.dumps(meta, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    # batch_lint records its own sub-stages (lint_discover/lint_check). Wrapping the
    # call lets stage_timings subtract those nested spans from ``lint``, so the
    # parent reports only its own overhead and nothing is counted twice.
    with stage_timings.stage("lint"):
        lint_rep = batch_lint.lint_target(out_dir, profile_path=args.profile, stage=stage)
    (work_dir / "stage1_lint.json").write_text(json.dumps(lint_rep, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    summary = {
        "stage": "stage1",
        "batch": batch,
        "kind": kind,
        "outputs": {"audit": str(audit_xlsx), "checklist": str(chk_xlsx), "opinion": str(op_docx)},
        "recalc": build_res["recalc"],
        "checklist_receipts": _pending_receipts(checklist_spec),
        "amounts": opinion_spec.get("amounts"),
        "fact_audit": {"errors": fact_rep["errors"], "warnings": fact_rep["warnings"], "report_md": str(work_dir / "fact_audit_report.md")},
        "batch_lint": {"overall": lint_rep["overall"], "errors": lint_rep["errors"], "warnings": lint_rep["warnings"]},
    }
    # 主屋资格／安置人口材料：出现按人口或户数计价事项时，停靠汇报即点名待核项
    house_gaps = batch_lint.house_requirement_gaps(profile, all_files_text)
    if house_gaps:
        summary["pending_requirements"] = [
            {k: g[k] for k in ("id", "label", "evidence", "source", "named")} for g in house_gaps
        ]
        (work_dir / "pending_requirements.json").write_text(
            json.dumps(summary["pending_requirements"], ensure_ascii=False, indent=2) + "\n", encoding="utf-8"
        )
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0 if lint_rep["errors"] == 0 else 2


def _parse_findings_markdown(md_path: Path) -> dict:
    txt = md_path.read_text(encoding="utf-8-sig")
    section = "findings"
    out: dict = {
        "findings": [], "amount_findings": [], "checklist_cross": [], "other_notes": [], "bases": [],
        # 只写了标题、没有任何有效条目或明确“无”的 Markdown 不算已审结论
        "conclusion_explicit": False,
    }
    for raw_line in txt.splitlines():
        line = raw_line.strip()
        if not line:
            continue
        if line.startswith("#"):
            hdr = line.lstrip("#").strip()
            if "核减" in hdr or "补偿费用" in hdr:
                section = "amount_findings"
            elif "核查表" in hdr or "标叉" in hdr:
                section = "checklist_cross"
            elif "其他" in hdr:
                section = "other_notes"
            elif "依据" in hdr:
                section = "bases"
            else:
                section = "findings"
            continue
        body = re.sub(r"^(?:[-*+]\s+|\d+[.、．]\s*)", "", line).strip()
        if not body:
            continue
        if body in {"无", "无。", "经审查，未发现合规性问题。"}:
            out["conclusion_explicit"] = True  # 明确“无” = 已审且无问题
            continue
        if section == "checklist_cross":
            m = re.match(r"第?(\d+)行?[：:]\s*(.*)$", body)
            if m:
                out["conclusion_explicit"] = True
                out["checklist_cross"].append((m.group(1), m.group(2).strip()))
        else:
            out["conclusion_explicit"] = True
            out[section].append(body)
    return out


def cmd_stage2(args: argparse.Namespace) -> int:
    import shutil
    from datetime import datetime as _dt

    work_dir = Path(args.work).resolve()
    out_dir = Path(args.out).resolve()
    op_spec_p = work_dir / "opinion_spec.json"
    chk_spec_p = work_dir / "checklist_spec.json"
    meta_p = work_dir / "run_meta.json"
    if not op_spec_p.is_file() or not chk_spec_p.is_file() or not meta_p.is_file():
        raise FileNotFoundError(f"Missing stage1 specs in {work_dir}; run stage1 first")

    opinion_spec = render_opinion.load_json(op_spec_p)
    checklist_spec = render_opinion.load_json(chk_spec_p)
    meta = render_opinion.load_json(meta_p)
    recalc_mode = None if args.recalc == "none" else args.recalc
    stage1_out = Path(meta.get("out_dir") or out_dir).resolve()
    source_dir = Path(meta.get("source_dir") or stage1_out).resolve()

    # All three deliverables resolve into THIS run's --out directory (never back into stage1's
    # own directory when a different --out is given, and never onto a non-registered file).
    stage1_audit = Path(meta.get("audit_xlsx") or (meta.get("artifacts") or {}).get("audit", {}).get("path", ""))
    if not str(stage1_audit):
        raise FileNotFoundError("run_meta 缺少 stage1 审核表路径，无法定位自动成果")
    targets = {
        "audit": out_dir / stage1_audit.name,
        "checklist": out_dir / Path(meta["checklist_xlsx"]).name,
        "opinion": out_dir / Path(meta["opinion_docx"]).name,
    }
    registry = _resolve_registry(meta)
    problems = _precheck_targets(
        targets,
        out_dir=out_dir,
        source_dir=source_dir,
        registry=registry,
        force=bool(args.force),
    )
    if problems:
        report = {
            "stage": "stage2",
            "batch": meta.get("batch"),
            "status": "refused",
            "protected": problems,
            "hint": "默认拒绝覆盖；--force 只允许覆盖本次登记且哈希未变的自动成果。人工改动、历史稿或未登记文件请另存到新的 --out 目录。",
        }
        (work_dir / "stage2_refused.json").write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        print(json.dumps(report, ensure_ascii=False, indent=2))
        return 2

    out_dir.mkdir(parents=True, exist_ok=True)
    # 候选生成前的目标状态快照：发布前逐项比对，期间被人工或其它进程新建/改动即拒绝。
    target_state = {key: (_sha256(t) if t.is_file() else None) for key, t in targets.items()}
    stamp = _dt.now().strftime("%Y%m%dT%H%M%S")
    cand_dir = work_dir / "candidates" / stamp
    cand_batch = cand_dir / "batch"
    cand_batch.mkdir(parents=True, exist_ok=True)

    # Candidates never touch the existing deliverables: audit is copied or rebuilt here first.
    cand_audit = cand_batch / targets["audit"].name
    shutil.copy2(stage1_audit, cand_audit)

    if args.findings:
        fp = Path(args.findings).resolve()
        if not fp.is_file():
            raise FileNotFoundError(f"findings file not found: {fp}")
        explicit_findings = False
        declared_mode = None
        if fp.suffix.lower() == ".json":
            fdata = render_opinion.load_json(fp)
            explicit_findings = "findings" in fdata
            declared_mode = str(fdata.get("findings_mode") or "").strip().lower() or None
            if "findings" in fdata:
                opinion_spec["findings"] = list(fdata["findings"])
            if "amount_findings" in fdata:
                opinion_spec["amount_findings"] = list(fdata["amount_findings"])
            if "adjustment_reason" in fdata:
                opinion_spec["adjustment_reason"] = fdata["adjustment_reason"]
            if "hold_clause" in fdata:
                opinion_spec["hold_clause"] = fdata["hold_clause"]
            if "other_notes" in fdata:
                opinion_spec["other_notes"] = list(fdata["other_notes"])
            if "bases" in fdata:
                opinion_spec["bases"] = list(fdata["bases"])
            for rk, rv in (fdata.get("checklist_updates") or {}).items():
                row = str(rk)
                rows_now = checklist_spec.setdefault("rows", {})
                # Updating one medium must preserve the other medium's mark.
                previous = rows_now.get(row, {})
                current = dict(previous)
                if rv.get("scan") and rv["scan"] != current.get("scan"):
                    current.pop("opinion_ref", None)
                current.update({k: v for k, v in rv.items() if k != "reviewed_sources"})
                rows_now[row] = current
                for medium, record in checklist_spec.get("receipt_review", {}).get(row, {}).items():
                    evidence = (rv.get("reviewed_sources") or {}).get(medium)
                    if evidence:
                        if medium not in rv or not isinstance(evidence, list):
                            raise ValueError(f"第{row}行 {medium} 需附标记及核过的来源清单")
                        _validate_reviewed_sources(evidence, source_dir, rv[medium])
                        record.update(status="reviewed", sources=evidence)
                    elif medium in rv:
                        if rv[medium] in fill_checklist.TICKS and (
                            rv[medium] != previous.get(medium) or record["status"] == "pending"
                        ):
                            raise ValueError(f"第{row}行 {medium} 由待核改为勾选须附 reviewed_sources")
                        if rv[medium] != previous.get(medium):
                            record.update(status="pending")
        else:
            parsed = _parse_findings_markdown(fp)
            # 空文件或只写标题、没有任何有效条目/明确“无”的 Markdown 未给出审阅结论
            explicit_findings = bool(parsed["conclusion_explicit"])
            # 人工 findings 的书写顺序即交付顺序：带上 order 让 render 不再按页码重排。
            opinion_spec["findings"] = [
                {"text": t, "order": i} for i, t in enumerate(parsed["findings"])
            ]
            if parsed["amount_findings"]:
                opinion_spec["amount_findings"] = [
                    {"text": t, "order": i} for i, t in enumerate(parsed["amount_findings"])
                ]
            if parsed["other_notes"]:
                opinion_spec["other_notes"] = parsed["other_notes"]
            if parsed["bases"]:
                opinion_spec["bases"] = parsed["bases"]
            for rk, ref_note in parsed["checklist_cross"]:
                rows_now = checklist_spec.setdefault("rows", {})
                row_entry = dict(rows_now.get(str(rk)) or {})
                # 汇总行只有电子版来源，落标到电子版列；其余行落到扫描件列。
                try:
                    summary_row = int(rk) in fill_checklist.SUMMARY_ROWS
                except (TypeError, ValueError):
                    summary_row = False
                medium = "electronic" if summary_row else "scan"
                row_entry[medium] = "×"
                if ref_note:
                    row_entry["opinion_ref"] = ref_note
                rows_now[str(rk)] = row_entry
                medium_record = checklist_spec.get("receipt_review", {}).get(str(rk), {}).get(medium)
                if medium_record is not None:
                    medium_record.update(status="reported_missing", sources=[ref_note])
        opinion_spec["findings_source"] = {"path": str(fp), "sha256": _sha256(fp)}
        findings_now = [x for x in (opinion_spec.get("findings") or []) if x]
        # 只有“输入里显式给出 findings 且为空”才算已审无问题；文件缺失该键、
        # 或显式声明 pending/blank，都保持未审状态，绝不把空输入变成“无”。
        if declared_mode in {"pending", "blank"}:
            opinion_spec["findings_mode"] = declared_mode
            finalize = False
        elif findings_now:
            opinion_spec["findings_mode"] = "normal"
            finalize = True
        elif explicit_findings:
            opinion_spec["findings_mode"] = "confirmed_empty"
            finalize = True
        else:
            opinion_spec["findings_mode"] = "pending"
            finalize = False
    else:
        # No explicit audit input: keep the stage-1 pending state, never turn an empty
        # findings list into a "无" conclusion.
        opinion_spec["findings_mode"] = "pending"
        finalize = False

    if args.rebuild_table and (work_dir / "table_spec.json").is_file():
        table_spec = render_opinion.load_json(work_dir / "table_spec.json")
        build_started = stage_timings.begin()
        build_res = build_audit_table.build_audit_table(
            table_spec,
            cand_audit,
            profile_path=args.profile,
            recalc=recalc_mode,
            force=True,
        )
        stage_timings.end("build", build_started)
        # Same split as stage1: the callee's exclusive build/recalc values replace
        # the wall clock, and recalc is charged to the enclosing total as a child.
        if _is_number(build_res.get("build_seconds")):
            stage_timings.replace_stage("build", float(build_res["build_seconds"]))
        if recalc_mode is not None and _is_number(build_res.get("recalc_seconds")):
            stage_timings.record_child("recalc", float(build_res["recalc_seconds"]))
        cached = _read_cached_workbook_amounts(cand_audit, meta["kind"])
        if cached and "amounts" in opinion_spec:
            opinion_spec["amounts"] = cached

    cand_chk = cand_batch / targets["checklist"].name
    cand_op = cand_batch / targets["opinion"].name
    fill_checklist.fill_checklist(checklist_spec, cand_chk, profile_path=args.profile, force=True)
    render_opinion.build_opinion(
        opinion_spec, cand_op, profile_path=args.profile,
        blank_findings=not finalize, force=True,
    )

    # Candidate specs are kept next to the candidates so a failed lint can be retried as-is.
    (cand_dir / "opinion_spec.json").write_text(json.dumps(opinion_spec, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    (cand_dir / "checklist_spec.json").write_text(json.dumps(checklist_spec, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    lint_rep = batch_lint.lint_target(cand_batch, profile_path=args.profile, stage=meta.get("stage", "auto"))
    (work_dir / "stage2_lint.json").write_text(json.dumps(lint_rep, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    if lint_rep["errors"] != 0:
        pending = {
            "stage": "stage2",
            "batch": meta.get("batch"),
            "status": "candidate_pending",
            "candidates": {
                "dir": str(cand_dir),
                "audit": str(cand_audit),
                "checklist": str(cand_chk),
                "opinion": str(cand_op),
            },
            "reason": "lint_failed",
            "batch_lint": {"overall": lint_rep["overall"], "errors": lint_rep["errors"], "warnings": lint_rep["warnings"]},
            "note": "候选已保留，既有三件套与 spec 未被改动；修正意见/表后再跑 stage2 即可重试。",
        }
        meta["delivery_pending"] = pending
        (work_dir / "run_meta.json").write_text(json.dumps(meta, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        print(json.dumps(pending, ensure_ascii=False, indent=2))
        return 2

    # Publish: re-check immediately before promotion (a concurrent human edit must win),
    # then promote with rollback so a failed write never leaves a half-updated set.
    # 二次检查用本次真实的 --force 语义，不硬编码放行：新 --out 里在候选期间被别的
    # 进程新建出来的目标同样受保护（未登记即拒绝）。
    recheck: list[dict] = []
    for key, target in targets.items():
        was, now = target_state[key], (_sha256(target) if target.is_file() else None)
        if was == now:
            continue
        recheck.append({
            "artifact": key,
            "target": str(target),
            "reason": "TARGET_CREATED_DURING_GENERATION" if was is None else "TARGET_CHANGED_DURING_GENERATION",
            "message": (
                f"{ARTIFACT_META_KEYS.get(key, key)} 目标在候选生成期间被新建，未登记即受保护"
                if was is None
                else f"{ARTIFACT_META_KEYS.get(key, key)} 目标在候选生成期间被改动（原位 {str(was)[:12]}…，现 {str(now)[:12]}…）"
            ),
        })
    if not recheck:
        recheck = _precheck_targets(
            targets, out_dir=out_dir, source_dir=source_dir, registry=registry, force=bool(args.force)
        )
    if recheck:
        report = {
            "stage": "stage2",
            "batch": meta.get("batch"),
            "status": "refused",
            "reason": "changed_during_generation",
            "protected": recheck,
            "candidates": {"dir": str(cand_dir)},
            "note": "候选生成期间目标被改动（人工编辑或其它进程写入），已拒绝发布；既有成果与 spec 未动。",
        }
        (work_dir / "stage2_refused.json").write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        print(json.dumps(report, ensure_ascii=False, indent=2))
        return 2

    # ---- 发布事务：三件套 + 两份 spec + run_meta 视作一次发布 ----
    published_paths = {"audit": targets["audit"], "checklist": targets["checklist"], "opinion": targets["opinion"]}
    cand_paths = {"audit": cand_audit, "checklist": cand_chk, "opinion": cand_op}
    expected_sha = {k: _sha256(p) for k, p in cand_paths.items()}

    new_meta = json.loads(json.dumps(meta, ensure_ascii=False))
    readback_planned = dict(expected_sha)
    for key in ARTIFACT_KEYS:
        rec = (new_meta.setdefault("artifacts", {}) or {}).get(key) or {}
        rec.update({
            "path": str(published_paths[key].resolve()),
            "sha256": readback_planned[key],
            "stage": "stage2",
            "bytes": Path(cand_paths[key]).stat().st_size,
        })
        new_meta["artifacts"][key] = rec
    new_meta["audit_xlsx"] = str(published_paths["audit"])
    new_meta["checklist_xlsx"] = str(published_paths["checklist"])
    new_meta["opinion_docx"] = str(published_paths["opinion"])
    new_meta.setdefault("stage1_out_dir", str(stage1_out))
    new_meta["out_dir"] = str(out_dir)
    new_meta.pop("delivery_pending", None)
    new_meta["stage2"] = {
        "checklist_receipts": _pending_receipts(checklist_spec),
        "finalized": finalize,
        "findings_mode": opinion_spec.get("findings_mode"),
        "findings_source": opinion_spec.get("findings_source"),
        "candidates": str(cand_dir),
        "published_at": _dt.now().isoformat(timespec="seconds"),
        "readback_sha256": readback_planned,
    }
    sidecars = {
        op_spec_p: json.dumps(opinion_spec, ensure_ascii=False, indent=2) + "\n",
        chk_spec_p: json.dumps(checklist_spec, ensure_ascii=False, indent=2) + "\n",
        meta_p: json.dumps(new_meta, ensure_ascii=False, indent=2) + "\n",
    }

    staged: list[tuple[Path, Path]] = []
    backups: dict[Path, bytes | None] = {}
    lint_publication_error = None
    try:
        # 1) 先把全部临时文件准备好（任一失败都还没动正式文件）
        for key in ARTIFACT_KEYS:
            tmp = published_paths[key].with_suffix(published_paths[key].suffix + ".publishing")
            shutil.copy2(cand_paths[key], tmp)
            staged.append((tmp, published_paths[key]))
        for dest, text in sidecars.items():
            tmp = dest.with_name(dest.name + ".publishing")
            tmp.write_text(text, encoding="utf-8")
            staged.append((tmp, dest))
        # 2) 备份全部目标原字节（不存在记为 None，回滚时删除）
        for _tmp, dest in staged:
            backups[dest] = dest.read_bytes() if dest.is_file() else None
        # 3) 逐个原子替换
        for tmp, dest in staged:
            tmp.replace(dest)
        # 4) 读回校验：三份成果必须与候选逐字节一致
        for key in ARTIFACT_KEYS:
            actual = _sha256(published_paths[key])
            if actual != expected_sha[key]:
                raise RuntimeError(f"读回哈希与候选不一致: {key} {published_paths[key]}")
        # 5) 发布后整包 lint：不过就整包回滚，不把失败当已定稿
        final_lint = batch_lint.lint_target(out_dir, profile_path=args.profile, stage=meta.get("stage", "auto"))
        if final_lint["errors"] != 0:
            lint_publication_error = final_lint
            raise RuntimeError(f"发布后整包 lint 仍有 {final_lint['errors']} 个 ERROR")
    except Exception as exc:  # noqa: BLE001
        rollback_errors: list[str] = []
        for tmp, _dest in staged:
            if tmp.exists():
                try:
                    tmp.unlink()
                except OSError as cleanup_exc:
                    rollback_errors.append(f"临时文件未清理 {tmp}: {cleanup_exc}")
        for dest, original in backups.items():
            try:
                if original is None:
                    if dest.exists():
                        dest.unlink()
                elif not dest.is_file() or dest.read_bytes() != original:
                    dest.write_bytes(original)
            except OSError as rollback_exc:
                rollback_errors.append(f"未恢复 {dest}: {rollback_exc}")
        failure = {
            "stage": "stage2",
            "batch": meta.get("batch"),
            "status": "publish_failed",
            "reason": str(exc),
            "candidates": {"dir": str(cand_dir)},
            "rolled_back": sorted(str(p) for p in backups),
            "rollback_errors": rollback_errors,
            "publication_lint": (
                {"overall": lint_publication_error["overall"], "errors": lint_publication_error["errors"],
                 "warnings": lint_publication_error["warnings"]}
                if lint_publication_error else None
            ),
            "note": "发布事务失败，已按备份回滚三件套、spec 与 run_meta；未把本次结果标为已定稿。",
        }
        (work_dir / "stage2_failed.json").write_text(json.dumps(failure, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        if rollback_errors:
            raise RuntimeError(
                "发布失败且回滚未完全成功，需人工按 stage2_failed.json 恢复: "
                + "; ".join(rollback_errors)
            ) from exc
        print(json.dumps(failure, ensure_ascii=False, indent=2))
        return 2

    (work_dir / "stage2_lint_published.json").write_text(json.dumps(final_lint, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    readback = {k: _sha256(p) for k, p in published_paths.items()}

    summary = {
        "stage": "stage2",
        "batch": new_meta["batch"],
        "outputs": {k: str(p) for k, p in published_paths.items()},
        "readback_sha256": readback,
        "finalized": finalize,
        "findings_mode": opinion_spec.get("findings_mode"),
        "findings_count": len(opinion_spec.get("findings") or []),
        "checklist_receipts": _pending_receipts(checklist_spec),
        "batch_lint": {"overall": final_lint["overall"], "errors": final_lint["errors"], "warnings": final_lint["warnings"]},
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0 if final_lint["errors"] == 0 else 2


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="subcmd", required=True)

    p1 = sub.add_parser("stage1", help="Generate Stage-1 audit workbook, receipt checklist, pending opinion, and fact_audit")
    p1.add_argument("--source", required=True, help="Batch source folder or .zip")
    p1.add_argument("--out", required=True, help="Deliverable output directory")
    p1.add_argument("--work", required=True, help="Workpaper directory for intermediate specs & fact_audit")
    p1.add_argument("--batch", help="Batch name override")
    p1.add_argument("--kind", default="auto", choices=["auto", "land", "building", "grave"])
    p1.add_argument("--stage", default="PAYMENT", choices=["INITIAL", "PAYMENT", "SETTLEMENT"])
    p1.add_argument("--profile", help="Optional project_profile.json")
    p1.add_argument("--standards", help="Optional tree_standards.json")
    p1.add_argument("--table-spec", help="Optional explicit build_audit_table JSON spec")
    p1.add_argument("--bases", help="Optional JSON array of audit basis strings")
    p1.add_argument("--gold-sample", help="Optional latest confirmed Word .docx to reuse audit bases from")
    p1.add_argument("--recalc", default="wps", choices=["wps", "excel", "none"])
    p1.add_argument("--audit-date", help="ISO YYYY-MM-DD audit date")
    p1.add_argument("--force", action="store_true", help="Overwrite existing output files")

    p2 = sub.add_parser("stage2", help="Apply finalized findings/table adjustments and re-render Stage-2 deliverables")
    p2.add_argument("--work", required=True, help="Workpaper directory produced by stage1")
    p2.add_argument("--out", required=True, help="Deliverable output directory")
    p2.add_argument("--findings", help="Markdown/text/JSON file containing compliance findings & optional cross-marks")
    p2.add_argument("--profile", help="Optional project_profile.json")
    p2.add_argument("--rebuild-table", action="store_true", help="Rebuild audit workbook from work/table_spec.json")
    p2.add_argument("--recalc", default="wps", choices=["wps", "excel", "none"])
    p2.add_argument("--force", action="store_true")

    args = parser.parse_args(argv)
    # ``total`` is an outer stage, not a separate manual timer: nested stages are
    # subtracted from it, so the report never counts the same seconds twice.  The
    # flush runs *after* the block closes, so ``total`` itself is in the file.
    try:
        with stage_timings.stage("total"):
            return cmd_stage1(args) if args.subcmd == "stage1" else cmd_stage2(args)
    finally:
        stage_timings.flush()


if __name__ == "__main__":
    raise SystemExit(main())
