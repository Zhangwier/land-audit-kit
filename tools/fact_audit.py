"""Deterministic arithmetic, cross-table, crop/tree policy, and identity/bank/phone auditor."""
from __future__ import annotations

import argparse
from collections import defaultdict
from datetime import date, datetime, time as datetime_time
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
import io
import json
import math
from pathlib import Path
import re
import sys
from typing import Any

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

TOOLS_DIR = Path(__file__).resolve().parent
if str(TOOLS_DIR) not in sys.path:
    sys.path.insert(0, str(TOOLS_DIR))

CLASS_NAMES = ("农用地", "建设用地", "未利用地", "园地", "林地", "其他农用地")
RESIDENT_ID_WEIGHTS = (7, 9, 10, 5, 8, 4, 2, 1, 6, 3, 7, 9, 10, 5, 8, 4, 2)
RESIDENT_ID_CHECK = "10X98765432"
USCC_RE = re.compile(r"^[0-9A-HJ-NPQRTUWXY]{2}\d{6}[0-9A-HJ-NPQRTUWXY]{10}$")
PHONE_MOBILE_RE = re.compile(r"^1[3-9]\d{9}$")
PHONE_LANDLINE_RE = re.compile(r"^0\d{2,3}-?\d{7,8}$")

DEFAULT_STANDARDS = {
    # 不预置任何密度上限或档位：上限随树种、规格、单位及“成片/零星”变化，
    # 未在 --standards 或本机 .local/tree_standards.json 明确配置的一律记为“标准待核”，
    # 绝不回落其他地区的 100/200 或用“不检查”冒充“未超限”。
    "density_caps": {},
    "standards_source": "",
    "price_tiers": [],
    "fruit_keywords": [
        "荔枝", "龙眼", "芒果", "香蕉", "黄皮", "柑", "橘", "橙", "柚", "番石榴",
        "火龙果", "百香果", "菠萝", "菠萝蜜", "木瓜", "杨桃", "李", "桃", "梅",
        "柿", "枣", "梨", "葡萄", "橄榄", "果树", "果木", "橘红",
    ],
    "misc_keywords": [
        "杂木", "桉树", "松树", "杉树", "相思树", "苦楝", "樟树", "榕树",
        "杂树", "用材林", "林木",
    ],
    "bamboo_keywords": ["竹"],
}


class SheetData:
    """Normalized read-only table wrapper for both .xlsx and .xls sheets."""

    def __init__(
        self,
        file_name: str,
        title: str,
        nrows: int,
        ncols: int,
        values: dict[tuple[int, int], Any],
        formulas: dict[tuple[int, int], str],
        merged: list[tuple[int, int, int, int]],
        hidden_rows: set[int] | None = None,
    ):
        self.file_name = file_name
        self.title = title
        self.nrows = nrows
        self.ncols = ncols
        self.values = values
        self.formulas = formulas
        self.merged = merged
        self.hidden_rows = hidden_rows or set()
        self._merge_lookup: dict[tuple[int, int], tuple[int, int]] = {}
        for r1, c1, r2, c2 in merged:
            if (r2 - r1 + 1) * (c2 - c1 + 1) <= 2000:
                for rr in range(r1, r2 + 1):
                    for cc in range(c1, c2 + 1):
                        self._merge_lookup[(rr, cc)] = (r1, c1)

    def val(self, r: int, c: int, *, resolve_merge: bool = False) -> Any:
        v = self.values.get((r, c))
        if v in (None, "") and resolve_merge and (r, c) in self._merge_lookup:
            tr, tc = self._merge_lookup[(r, c)]
            v = self.values.get((tr, tc))
        return v

    def formula(self, r: int, c: int) -> str | None:
        return self.formulas.get((r, c))

    def loc(self, r: int, c: int) -> str:
        return f"{self.file_name}!{self.title}!R{r}C{c}({get_column_letter(c)}{r})"


def _dec(val: Any) -> Decimal | None:
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, Decimal):
        return val if val.is_finite() else None
    if isinstance(val, int):
        return Decimal(val)
    if isinstance(val, float):
        if not math.isfinite(val):
            return None
        return Decimal(str(val))
    s = str(val).strip().replace(",", "")
    if not s or s.startswith("="):
        return None
    try:
        d = Decimal(s)
        return d if d.is_finite() else None
    except InvalidOperation:
        return None


def _q2(val: Decimal) -> Decimal:
    return val.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def _q4(val: Decimal) -> Decimal:
    return val.quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)


def _clean_text(val: Any) -> str:
    if val is None or isinstance(val, (bool,)):
        return ""
    if isinstance(val, (date, datetime, datetime_time)):
        return val.isoformat()
    if isinstance(val, float):
        if not math.isfinite(val):
            return str(val)
        if abs(val) < 1e12 and val == int(val):
            return str(int(val))
        return str(val)
    return str(val).strip()


def _is_ignored_file(path: Path) -> bool:
    low = path.name.lower()
    return low.startswith("~$") or low.startswith("backup")


# 表尾说明/签章行：不是补偿对象，不能当地号、村名或权利人参与跨表比对。
_FOOTER_LABEL_RE = re.compile(
    r"^(?:小计|合计|总计|注[:：]|说明[:：]|制表|测绘(?:公司|单位)|审核|复核|签字|盖章|"
    r"村[（(]居[)）]委会|被征地集体|法定代表人|负责人)"
)
_NAME_LEAF_RE = re.compile(r"(?:权利人|管理人|户主|姓名|迁坟人|领款人|收款人|权属人|所有权人)$")
_LOCATION_LEAF_RE = re.compile(r"位置|山名|坐落|迁出地|安葬地|墓址|地名|所在村|所属村")


def _compact_text(text: Any) -> str:
    return re.sub(r"\s+", "", str(text or ""))


def _is_footer_label(text: Any) -> bool:
    compact = _compact_text(text)
    if not compact:
        return False
    if re.fullmatch(r"年?月?日?|年月日", compact):
        return True
    return bool(_FOOTER_LABEL_RE.match(compact))


def _row_is_footer(sh: "SheetData", row: int, max_col: int = 3) -> bool:
    for c in range(1, min(max_col, sh.ncols) + 1):
        if _is_footer_label(sh.val(row, c)):
            return True
    return False


def _parcel_key(text: Any) -> str:
    """跨表比对用地号键：去掉内部换行/空白（``LCLZLsbt\\n87-1`` → ``LCLZLsbt87-1``）。"""
    return re.sub(r"\s+", "", str(text or ""))


def _name_tokens(text: Any) -> set[str]:
    """共有人姓名按常见分隔符归一化，避免“甲、乙”与“甲 乙”被判成不同权利人。"""
    parts = [p for p in re.split(r"[、,，;；/\s\u3000]+", str(text or "")) if p]
    return set(parts) or ({str(text).strip()} if str(text or "").strip() else set())


def _name_key(text: Any) -> str:
    """姓名比对键：去掉顿号/逗号/分号/空白等分隔符，共有人顺序与分隔写法不影响相等判定。"""
    return re.sub(r"[、,，;；/\s\u3000]+", "", str(text or ""))


def _name_keys(text: Any) -> set[str]:
    return {_name_key(p) for p in _name_tokens(text) if _name_key(p)}


def _column_is_location(col_paths: dict[int, list[str]], col: int) -> bool:
    parts = col_paths.get(col) or []
    return bool(parts and _LOCATION_LEAF_RE.search(parts[-1]))


def _load_xlsx(path: Path) -> list[SheetData]:
    sheets: list[SheetData] = []
    wb_v = load_workbook(path, data_only=True)
    wb_f = load_workbook(path, data_only=False)
    try:
        for title in wb_v.sheetnames:
            ws_v = wb_v[title]
            ws_f = wb_f[title]
            nrows = ws_v.max_row or 0
            ncols = min(ws_v.max_column or 0, 75)
            values: dict[tuple[int, int], Any] = {}
            formulas: dict[tuple[int, int], str] = {}
            hidden_rows: set[int] = set()
            for r in range(1, nrows + 1):
                if ws_f.row_dimensions[r].hidden:
                    hidden_rows.add(r)
                for c in range(1, ncols + 1):
                    vv = ws_v.cell(r, c).value
                    fv = ws_f.cell(r, c).value
                    if vv not in (None, ""):
                        values[(r, c)] = vv
                    if isinstance(fv, str) and fv.startswith("="):
                        formulas[(r, c)] = fv
                        if (r, c) not in values:
                            # keep raw formula hint separate; cached value absent
                            pass
                    elif fv not in (None, "") and (r, c) not in values:
                        values[(r, c)] = fv
            merged = [(r.min_row, r.min_col, r.max_row, r.max_col) for r in ws_f.merged_cells.ranges]
            if values or formulas:
                sheets.append(SheetData(path.name, title, nrows, ncols, values, formulas, merged, hidden_rows))
    finally:
        wb_v.close()
        wb_f.close()
    return sheets


def _load_xls(path: Path) -> tuple[list[SheetData], str | None]:
    try:
        import xlrd  # type: ignore
    except ImportError:
        return [], f"{path.name}: 缺少 xlrd 依赖，无法读取旧版 .xls"

    raw_bytes = path.read_bytes()

    def _encrypted_hint(first_exc: Exception) -> str:
        return (
            f"{path.name}: 该 .xls 已加密（被密码保护，{type(first_exc).__name__}: {first_exc}），"
            "本工具无法读取；请用 WPS/Excel 打开后另存为“未加密”的只读副本再复核，"
            "不要直接据此认定缺件或金额为零"
        )

    book = None
    first_exc: Exception | None = None
    try:
        book = xlrd.open_workbook(file_contents=raw_bytes, formatting_info=True)
    except Exception as exc:
        first_exc = exc
        try:
            book = xlrd.open_workbook(file_contents=raw_bytes, formatting_info=False)
        except Exception:
            try:
                import msoffcrypto  # type: ignore

                bio_out = io.BytesIO()
                of = msoffcrypto.OfficeFile(io.BytesIO(raw_bytes))
                of.load_key(password="VelvetSweatshop")
                of.decrypt(bio_out)
                dec_bytes = bio_out.getvalue()
                try:
                    book = xlrd.open_workbook(file_contents=dec_bytes, formatting_info=True)
                except Exception:
                    book = xlrd.open_workbook(file_contents=dec_bytes, formatting_info=False)
            except ImportError as exc:
                if "encrypt" in str(first_exc).lower():
                    return [], _encrypted_hint(first_exc) + f"（缺 msoffcrypto 依赖：{exc}）"
                return [], f"{path.name}: 无法解密或读取 .xls ({type(exc).__name__}: {exc})"
            except Exception as exc:
                if "encrypt" in str(first_exc).lower():
                    return [], _encrypted_hint(first_exc)
                return [], f"{path.name}: 无法解密或读取 .xls ({type(exc).__name__}: {exc})"

    sheets: list[SheetData] = []
    for sh in book.sheets():
        values: dict[tuple[int, int], Any] = {}
        for r in range(sh.nrows):
            for c in range(min(sh.ncols, 75)):
                cell = sh.cell(r, c)
                v = cell.value
                if cell.ctype == xlrd.XL_CELL_DATE:
                    try:
                        v = datetime(*xlrd.xldate_as_tuple(v, book.datemode)).date().isoformat()
                    except Exception:
                        pass
                if v not in (None, ""):
                    values[(r + 1, c + 1)] = v
        merged = [(rlo + 1, clo + 1, rhi, chi) for (rlo, rhi, clo, chi) in getattr(sh, "merged_cells", [])]
        if values:
            sheets.append(SheetData(path.name, sh.name, sh.nrows, sh.ncols, values, {}, merged))
    return sheets, None


def _detect_header_region(sh: SheetData) -> tuple[int | None, int | None, int | None]:
    """Return (hdr_start, data_start, total_row) for a structured detail/summary table."""
    hdr_start = None
    for r in range(1, min(15, sh.nrows + 1)):
        row_prefix = " ".join(_clean_text(sh.val(r, c)) for c in range(1, min(6, sh.ncols + 1)))
        if any(k in row_prefix for k in ("地号", "墓号", "序号", "编号", "户主", "姓名", "项目名称")):
            if "被征地集体" in row_prefix or "镇/街道" in row_prefix or "协议书编号" in row_prefix:
                continue
            hdr_start = r
            break
    if hdr_start is None:
        return None, None, None

    merged_end = hdr_start
    for r1, c1, r2, c2 in sh.merged:
        # 只认从表头首行起始的纵向合并（父标题把列铺到各子行）。
        # 旧条件把明细区的“地号/面积”合并也算进来（如竹果木明细表 A5:A6、A7:A8），
        # data_start 被推到合并结束之后，前几行数据被整段跳过、金额读成 0。
        if r1 == hdr_start and r2 <= hdr_start + 3 and c1 <= 20:
            merged_end = max(merged_end, r2)
    data_start = merged_end + 1
    while data_start <= min(hdr_start + 5, sh.nrows):
        a_txt = _clean_text(sh.val(data_start, 1))
        probe = " ".join(_clean_text(sh.val(data_start, cc)) for cc in range(2, min(16, sh.ncols + 1)))
        if not a_txt and any(k in probe for k in ("农用地", "林地", "合计面积", "补偿标准", "补偿金额", "标准", "面积")):
            data_start += 1
        else:
            break

    total_row = None
    for r in range(data_start, sh.nrows + 1):
        for c in range(1, min(10, sh.ncols + 1)):
            if re.sub(r"[\s:：]+", "", _clean_text(sh.val(r, c))) == "合计":
                total_row = r
                break
        if total_row is not None:
            break
    return hdr_start, data_start, total_row


def _column_paths(sh: SheetData, hdr_start: int, data_start: int) -> dict[int, list[str]]:
    paths: dict[int, list[str]] = {}
    for c in range(1, sh.ncols + 1):
        seen: list[str] = []
        for r in range(hdr_start, data_start):
            txt = re.sub(r"\s+", "", _clean_text(sh.val(r, c, resolve_merge=True)))
            if txt and (not seen or seen[-1] != txt):
                seen.append(txt)
        if seen:
            paths[c] = seen
    return paths


def _classify_sheet(sh: SheetData, col_paths: dict[int, list[str]]) -> str:
    joined_all = " ".join("".join(v) for v in col_paths.values())
    fname = sh.file_name
    if "墓号" in joined_all:
        return "grave_detail"
    if any(k in joined_all for k in ("构筑物", "构建物", "檐高", "房屋")):
        return "building_detail"
    if ("品名" in joined_all or "树种" in joined_all) and ("数量" in joined_all) and ("农用地" not in joined_all):
        return "tree_detail"
    if "地号" in joined_all and "农用地" in joined_all and any(k in joined_all for k in ("林地", "建设用地", "园地", "未利用地")):
        if "竹果木" in joined_all or "汇总" in fname or "统计" in fname or "水面部分" in joined_all:
            return "land_summary"
        return "land_detail"
    return "generic"


def _map_columns(kind: str, col_paths: dict[int, list[str]]) -> dict[str, Any]:
    cols: dict[str, Any] = {"classes": {}}
    for c, parts in col_paths.items():
        full = "/".join(parts)
        leaf = parts[-1]
        if "地号" in full and "parcel" not in cols:
            cols["parcel"] = c
        # 权利人列只认明确的身份列头；位置/山名/坐落/迁出地点是地点列，
        # 绝不能当权利人（否则同山名多户的身份证/电话会被判成“同一人前后不一”）。
        if (
            "name" not in cols
            and _NAME_LEAF_RE.search(leaf)
            and not _LOCATION_LEAF_RE.search(leaf)
        ):
            cols["name"] = c
        if any(k in full for k in ("身份证", "公民身份号码")) and "id" not in cols:
            cols["id"] = c
        if any(k in full for k in ("联系电话", "手机号", "电话号码", "联系方式")) and "phone" not in cols:
            cols["phone"] = c
        if any(k in full for k in ("账号", "银行卡", "银行账户", "收款账户")) and "bank" not in cols:
            cols["bank"] = c

    if kind == "land_summary":
        for c, parts in col_paths.items():
            full = "/".join(parts)
            leaf = parts[-1]
            has_reserve_seg = any("留用地" in p and "征地及" not in p for p in parts)
            has_land_seg = any("土地补偿" in p or ("征地补偿" in p and "留用地" not in p) for p in parts)
            is_land_subtotal = (
                "小计金额" in leaf
                or (
                    "征地及留用地补偿" in full
                    and not has_reserve_seg
                    and not has_land_seg
                    and ("小计" in leaf or ("合计" in leaf and "面积" not in leaf))
                )
                or (leaf in {"小计", "小计（元）", "小计(元)"} and "青苗" not in full and "竹果木" not in full)
            )
            if leaf == "合计面积" or ("征地面积" in full and "面积" in leaf and "农用地" not in leaf and "area_total" not in cols):
                cols["area_total"] = c
            for cls_idx, cname in enumerate(CLASS_NAMES):
                if leaf == cname or (cname == "农用地" and leaf == "农用地"):
                    # 表头纵向合并时同一标题会被解析到多列（如“未利用地”G5:H5），
                    # 只取最左一列；否则右侧空列会覆盖真实数据列，地类和恒为 0。
                    cols["classes"].setdefault(cls_idx, c)
            if is_land_subtotal:
                cols["land_subtotal"] = c
            elif has_land_seg:
                if "标准" in leaf:
                    cols["land_std"] = c
                elif "金额" in leaf:
                    cols["land_amt"] = c
            elif has_reserve_seg:
                if "面积" in leaf:
                    cols["res_area"] = c
                elif "标准" in leaf:
                    cols["res_std"] = c
                elif "金额" in leaf:
                    cols["res_amt"] = c
            elif ("土地部分" in full or ("基础青苗" in full and "水面" not in full and "青苗补偿金额" not in leaf)):
                if "面积" in leaf:
                    cols["crop_area"] = c
                elif "标准" in leaf:
                    cols["crop_std"] = c
                elif "金额" in leaf:
                    cols["crop_amt"] = c
            elif "水面部分" in full:
                if "面积" in leaf:
                    cols["pond_area"] = c
                elif "标准" in leaf:
                    cols["pond_std"] = c
                elif "金额" in leaf:
                    cols["pond_amt"] = c
            elif "青苗补偿金额" in leaf:
                cols["crop_subtotal"] = c
            elif "竹果木" in full or "果树林木" in full or "林木竹" in full or "果树" in full:
                if "面积" in leaf:
                    cols["tree_area"] = c
                elif "品名" in leaf or "树种" in leaf:
                    cols["tree_name"] = c
                elif "规格" in leaf:
                    cols["tree_spec"] = c
                elif "标准" in leaf or "单价" in leaf:
                    cols["tree_std"] = c
                elif "数量" in leaf:
                    cols["tree_qty"] = c
                elif "金额" in leaf:
                    cols["tree_amt"] = c
            elif "合计金额" in full:
                cols["grand_total"] = c

    elif kind == "land_detail":
        for c, parts in col_paths.items():
            full = "/".join(parts)
            leaf = parts[-1]
            has_reserve_seg = any("留用地" in p and "征地及" not in p for p in parts)
            has_land_seg = any("土地补偿" in p or ("征地补偿" in p and "留用地" not in p) for p in parts)
            is_land_subtotal = (
                "小计金额" in leaf
                or (
                    "征地及留用地补偿" in full
                    and not has_reserve_seg
                    and not has_land_seg
                    and ("小计" in leaf or ("合计" in leaf and "面积" not in leaf))
                )
                or (leaf in {"小计", "小计（元）", "小计(元)"} and "青苗" not in full and "竹果木" not in full)
            )
            if ("征地面积" in full and "面积" in leaf) or leaf in {"合计面积", "征地面积（亩）", "征地面积(亩)"}:
                if "area_total" not in cols and "地类" not in full:
                    cols["area_total"] = c
            for cls_idx, cname in enumerate(CLASS_NAMES):
                if leaf == cname:
                    # 同上：纵向合并表头会重复解析，取最左列，避免右侧空列覆盖
                    cols["classes"].setdefault(cls_idx, c)
            if is_land_subtotal:
                cols["land_subtotal"] = c
            elif has_land_seg:
                if "标准" in leaf:
                    cols["land_std"] = c
                elif "金额" in leaf:
                    cols["land_amt"] = c
            elif has_reserve_seg:
                if "面积" in leaf:
                    cols["res_area"] = c
                elif "标准" in leaf:
                    cols["res_std"] = c
                elif "金额" in leaf:
                    cols["res_amt"] = c
            elif "基础青苗" in full:
                if "面积" in leaf:
                    cols["crop_area"] = c
                elif "标准" in leaf:
                    cols["crop_std"] = c
                elif "类别" in leaf or "品名" in leaf:
                    cols["crop_type"] = c
                elif "金额" in leaf:
                    cols["crop_amt"] = c
            elif "合计金额" in full:
                cols["grand_total"] = c

    elif kind == "tree_detail":
        for c, parts in col_paths.items():
            full = "/".join(parts)
            leaf = parts[-1]
            if "土地面积" in full or ("面积" in leaf and "area" not in cols):
                cols["area"] = c
            elif leaf in {"品名", "树种"}:
                cols["item_name"] = c
            elif "规格" in leaf:
                cols["spec"] = c
            elif "单价" in leaf or "标准" in leaf:
                cols["std"] = c
            elif "数量" in leaf:
                cols["qty"] = c
            elif "单位" in leaf:
                cols["unit"] = c
            elif "金额" in leaf:
                cols["amt"] = c
    return cols


def validate_cn_id(raw_token: str) -> tuple[bool, str, str]:
    """Validate Resident ID (18 digits + MOD 11-2 + birthdate) or 18-char USCC.

    Returns (is_valid, kind, reason).
    """
    tok = re.sub(r"[\s]+", "", raw_token).upper()
    if not tok or tok in {"无", "/", "-", "—"}:
        return True, "EMPTY", ""
    # Collective USCC (e.g. starts with letter N1..., or entity prefixes 91/92/93)
    if len(tok) == 18 and USCC_RE.match(tok):
        if any(not ch.isdigit() for ch in tok[:-1]) or tok[:2] in {"91", "92", "93"}:
            return True, "USCC", ""
    if not re.fullmatch(r"\d{17}[\dX]", tok):
        if re.fullmatch(r"\d+", tok):
            return False, "RESIDENT_ID", f"位数为 {len(tok)} 位（应为 18 位）"
        return False, "RESIDENT_ID", "格式不符合 18 位身份证或统一社会信用代码"
    try:
        bd = datetime.strptime(tok[6:14], "%Y%m%d").date()
        if not (1900 <= bd.year <= 2035):
            return False, "RESIDENT_ID", f"出生年份异常({tok[6:14]})"
    except ValueError:
        return False, "RESIDENT_ID", f"出生日期无效({tok[6:14]})"
    total = sum(int(tok[i]) * RESIDENT_ID_WEIGHTS[i] for i in range(17))
    expected = RESIDENT_ID_CHECK[total % 11]
    if tok[17] != expected:
        return False, "RESIDENT_ID", f"第18位校验码应为 {expected}，实为 {tok[17]}"
    return True, "RESIDENT_ID", ""


def _split_tokens(raw_text: str) -> list[str]:
    return [t.strip() for t in re.split(r"[/\\、,，;\n\r\t ]+", raw_text) if t.strip() and t.strip() not in {"无", "/", "-", "—"}]


def _classify_tree_category(item_name: str, stds: dict) -> str:
    txt = item_name.strip()
    if any(k in txt for k in stds.get("fruit_keywords", [])):
        return "fruit"
    if any(k in txt for k in stds.get("misc_keywords", [])):
        return "misc"
    if any(k in txt for k in stds.get("bamboo_keywords", [])):
        return "bamboo"
    return "other"


# --- 规格条件解析：把一行“规格”读成可核对的度量条件（维度＋范围/比较符＋单位＋否定） ---

NEGATION_PREFIXES = ("并非", "不是", "非", "不", "未", "无", "没")

DIMENSION_WORDS = (
    ("crown", ("树冠", "冠幅", "冠径", "冠丛")),
    ("height", ("树高", "高度", "苗高", "株高")),
    ("girth", ("米高围", "高围", "基围", "胸径", "地径", "围径")),
    ("occupied_area", ("占地面积", "占地", "面积")),
)

UNIT_ALIASES = (
    ("平方米", ("平方米", "平方", "㎡", "m²", "m2")),
    ("厘米", ("厘米", "公分", "cm")),
    ("米", ("米", "m")),
    ("年", ("年",)),
)
UNIT_FACTORS = {("米", "厘米"): Decimal("100"), ("厘米", "米"): Decimal("0.01")}
CLAUSE_BREAKS = "，,、;；。:：()（）【】[]"
RANGE_SEPARATORS = ("至", "到", "—", "–", "－", "-", "~", "～", "〜")
COMPARATOR_AFTER = (
    ("ge", ("及以上", "以上")),
    ("le", ("及以下", "以下", "以内", "不超过")),
)
COMPARATOR_BEFORE = (
    ("lt", ("不足", "低于", "小于")),
    ("gt", ("超过", "大于", "高于")),
)
NUMBER_RE = re.compile(r"\d+(?:\.\d+)?")


def _normalize_spec_text(text: str) -> str:
    s = str(text or "")
    for ch in ("\u00a0", "\u3000", " "):
        s = s.replace(ch, "")
    return s.replace("＋", "+").replace("．", ".")


def _unit_at(text: str, pos: int) -> tuple[str | None, int]:
    """Return (canonical unit, length) for a unit token starting at pos."""
    for canon, aliases in UNIT_ALIASES:
        for alias in aliases:
            if text.startswith(alias, pos):
                return canon, len(alias)
    return None, 0


def _dimension_before(text: str, pos: int) -> str | None:
    """Nearest dimension word between the previous clause break and pos."""
    start = pos
    while start > 0 and text[start - 1] not in CLAUSE_BREAKS:
        start -= 1
    window = text[start:pos]
    best: tuple[int, str] | None = None
    for canon, words in DIMENSION_WORDS:
        for word in words:
            idx = window.rfind(word)
            if idx >= 0 and (best is None or idx > best[0]):
                best = (idx, canon)
    return best[1] if best else None


def _comparator_after(text: str, pos: int) -> str | None:
    for kind, words in COMPARATOR_AFTER:
        for word in words:
            if text.startswith(word, pos):
                return kind
    return None


def _comparator_before(text: str, pos: int) -> tuple[str | None, int]:
    for kind, words in COMPARATOR_BEFORE:
        for word in words:
            if pos >= len(word) and text[pos - len(word):pos] == word:
                return kind, len(word)
    return None, 0


def parse_spec_measurements(spec: str) -> list[dict]:
    """Read one 规格 string into measurements: dimension, unit, and an interval.

    '树冠4.51米至7米' -> crown [4.51, 7] 米；'树冠7.01米以下' -> crown (-inf, 7.01]；
    '高度6—8米' -> height [6, 8] 米；'占地6—8平方米' -> occupied_area [6, 8] 平方米；
    '米高围15厘米以下' -> girth (-inf, 15] 厘米；'栽植2年，非新种' -> 年 精确 2。
    Measurements whose dimension is not stated are reported as 'unknown' and may satisfy
    any dimension, so plain numbers written the usual way still match.
    """
    text = _normalize_spec_text(spec)
    numbers = list(NUMBER_RE.finditer(text))
    out: list[dict] = []
    i = 0
    while i < len(numbers):
        m = numbers[i]
        start, end = m.start(), m.end()
        before_kind, _before_len = _comparator_before(text, start)
        dimension = _dimension_before(text, start)
        unit, unit_len = _unit_at(text, end)
        lo: Decimal | None = Decimal(m.group(0))
        hi: Decimal | None = lo
        lo_excl = before_kind == "gt"
        hi_excl = before_kind == "lt"
        tail = end + unit_len
        consumed = 1
        nxt = numbers[i + 1] if i + 1 < len(numbers) else None
        if nxt is not None:
            between = text[tail:nxt.start()]
            if between and all(ch in RANGE_SEPARATORS for ch in between):
                hi = Decimal(nxt.group(0))
                unit_b, unit_len_b = _unit_at(text, nxt.end())
                unit = unit or unit_b
                tail = nxt.end() + unit_len_b
                consumed = 2
        after_kind = _comparator_after(text, tail)
        if after_kind == "ge":
            lo = Decimal(numbers[i].group(0))
            hi = None
            lo_excl = hi_excl = False
        elif after_kind == "le":
            lo = None
            hi = Decimal(numbers[i + consumed - 1].group(0))
            lo_excl = hi_excl = False
        out.append({
            "dimension": dimension or "unknown",
            "unit": unit,
            "lo": lo,
            "lo_excl": lo_excl,
            "hi": hi,
            "hi_excl": hi_excl,
            "text": text[start:tail],
        })
        i += consumed
    # 否定标记：'非新种' 之类由 _keyword_asserted 处理，这里只记录规格里出现的否定词
    return out


def _interval_within(lo, lo_excl, hi, hi_excl, clo, clo_excl, chi, chi_excl) -> bool:
    if clo is not None:
        if lo is None:
            return False
        if lo < clo:
            return False
        if lo == clo and not lo_excl and clo_excl:
            return False
    if chi is not None:
        if hi is None:
            return False
        if hi > chi:
            return False
        if hi == chi and not hi_excl and chi_excl:
            return False
    return True


def _unit_factor(meas_unit: str, want_unit: str) -> Decimal | None:
    if meas_unit == want_unit:
        return Decimal("1")
    return UNIT_FACTORS.get((meas_unit, want_unit))


def _condition_satisfied(cond: dict, measurements: list[dict]) -> bool:
    want_dim = cond.get("dimension")
    want_unit = cond.get("unit")
    clo = None if cond.get("min") is None else Decimal(str(cond["min"]))
    chi = None if cond.get("max") is None else Decimal(str(cond["max"]))
    clo_excl = bool(cond.get("min_exclusive"))
    chi_excl = bool(cond.get("max_exclusive"))
    if clo is None and chi is None:
        return True
    for meas in measurements:
        if want_dim and meas["dimension"] not in (want_dim, "unknown"):
            continue
        lo, hi = meas["lo"], meas["hi"]
        lo_excl, hi_excl = meas["lo_excl"], meas["hi_excl"]
        if want_unit:
            if meas["unit"]:
                factor = _unit_factor(meas["unit"], want_unit)
                if factor is None:
                    continue
                lo = None if lo is None else lo * factor
                hi = None if hi is None else hi * factor
            # 未标单位按目标条件的单位读，正常写法（'4.51米至7米'）不受影响
        elif meas["unit"]:
            continue
        if _interval_within(lo, lo_excl, hi, hi_excl, clo, clo_excl, chi, chi_excl):
            return True
    return False


def _spec_matches_conditions(rule: dict, spec: str) -> bool:
    conditions = rule.get("spec_conditions") or []
    if not conditions:
        return True
    measurements = parse_spec_measurements(spec)
    if not measurements:
        return False
    return all(_condition_satisfied(cond, measurements) for cond in conditions)


def _keyword_in(keyword: str, text: str) -> bool:
    """左侧不允许紧邻数字：'4.51米' 不得命中 '树冠14.51米至17米'，'1米以下' 不得命中 '7.01米以下'。"""
    if not keyword or not text:
        return False
    return re.search(r"(?<!\d)" + re.escape(keyword), text) is not None


def _keyword_asserted(keyword: str, text: str) -> bool:
    """关键词出现且未被否定：'非新种'/'不是新种' 不算命中 '新种'。"""
    if not keyword or not text:
        return False
    for match in re.finditer(r"(?<!\d)" + re.escape(keyword), text):
        head = text[: match.start()]
        if any(head.endswith(prefix) for prefix in NEGATION_PREFIXES):
            continue
        return True
    return False


def _unit_matches(rule_unit_keywords: list[str], unit: str) -> bool:
    """计量单位按整值比较：'万棵' 不是 '棵'，避免合成单位套用单棵单价。"""
    cleaned = re.sub(r"[\s（）()]", "", unit or "")
    return any(cleaned == re.sub(r"[\s（）()]", "", k) for k in rule_unit_keywords)


def _rule_matches(rule: dict, item_name: str, spec: str, unit: str) -> bool:
    ik = rule.get("item_keywords", [])
    if ik and not any(_keyword_in(k, item_name) for k in ik):
        return False
    sk_in = rule.get("spec_keywords", [])
    if sk_in and not any(_keyword_asserted(k, spec) for k in sk_in):
        return False
    if not _spec_matches_conditions(rule, spec):
        return False
    sk_ex = rule.get("spec_exclude_keywords", [])
    if sk_ex and any(_keyword_asserted(k, spec) for k in sk_ex):
        return False
    patterns = rule.get("spec_patterns") or []
    if patterns and not all(re.search(pat, spec or "") for pat in patterns):
        return False
    equals = rule.get("spec_equals")
    if equals and _normalize_spec_text(spec) != _normalize_spec_text(equals):
        return False
    uk = rule.get("unit_keywords", [])
    if uk:
        if not unit:
            return False
        if not _unit_matches(uk, unit):
            return False
    return True


def _rule_specificity(rule: dict, item_name: str, spec: str, unit: str) -> int:
    """Specific rules outrank generic ones: 树种+规格+单位 > 树种+单位 > 树种。"""
    score = 0
    spec_in = [k for k in rule.get("spec_keywords", []) if _keyword_asserted(k, spec)]
    if spec_in:
        score += 100 + max(len(k) for k in spec_in)
    conditions = rule.get("spec_conditions") or []
    if conditions:
        score += 100 + 5 * len(conditions)
    if rule.get("spec_exclude_keywords"):
        score += 5
    uk = rule.get("unit_keywords", [])
    if uk and unit and _unit_matches(uk, unit):
        score += 10
    ik = [k for k in rule.get("item_keywords", []) if _keyword_in(k, item_name)]
    if ik:
        score += 20 + max(len(k) for k in ik)
    return score


def _item_specificity(rule: dict, item_name: str) -> int:
    """树种专属程度：命中的树种关键词最长者最具体（'柑橘' 比 '柑' 具体）。"""
    ik = [k for k in rule.get("item_keywords", []) if _keyword_in(k, item_name)]
    return max((len(k) for k in ik), default=0)



def _match_price_tiers(item_name: str, spec: str, unit: str, stds: dict) -> list[dict]:
    """Every configured tier that matches 树种+规格+单位 (broad rules included)."""
    return [r for r in stds.get("price_tiers", []) if _rule_matches(r, item_name, spec, unit)]


def _is_price_rule(rule: dict) -> bool:
    """价格档与密度档分开选：密度专用档不得被当成“未标规格也允许所有价格”。"""
    return bool(rule.get("allowed_prices")) and not rule.get("density_only")


def _select_price_rules(item_name: str, spec: str, unit: str, stds: dict) -> list[dict]:
    """Only the most specific matching tiers; a generic tier never overrides a spec-specific one."""
    hits = [r for r in _match_price_tiers(item_name, spec, unit, stds) if _is_price_rule(r)]
    if not hits:
        return []
    scored = [(_rule_specificity(r, item_name, spec, unit), r) for r in hits]
    best = max(s for s, _ in scored)
    return [r for s, r in scored if s == best]


def _density_rule(rules: list[dict], item_name: str = "", spec: str = "", unit: str = "") -> dict | None:
    """密度上限取“树种最具体”且带上限的档位，避免被更宽泛树种的价格档稀释。

    例：同一树种按说明另给的密度口径，不能被“其他果木成片”之类更宽泛档位覆盖；
    同一树种同具体度时，带规格约束的档位优先。
    """
    capped = [r for r in rules if r.get("density_cap") is not None]
    if not capped:
        return None
    scored = [((_item_specificity(r, item_name), _rule_specificity(r, item_name, spec, unit)), r) for r in capped]
    best = max(s for s, _ in scored)
    return next(r for s, r in scored if s == best)


def _density_bucket_key(rule: dict | None, cap: Decimal, cat: str) -> tuple[str, str]:
    """同一面积可否合并核算，只看政策是否明确同一计数口径（density_group）。

    有出处的共同上限（如同一说明同一条给出的每亩棵数）才共用一个桶；没有声明共同
    计数口径的档位各算各的，另出 shared-area 待核，不按 cap 数值硬合桶。
    """
    group = str((rule or {}).get("density_group") or "")
    if group:
        return ("group", group)
    if rule is not None:
        return ("rule", str(rule.get("name") or "") or f"cap:{cap}")
    return ("caps", cat)


def _is_contiguous(spec: str, unit: str) -> bool:
    return any(k in spec for k in ("成片", "连片", "片植")) or "亩" in unit



def _group_non_overlapping_sheets(sheet_map: dict[str, dict[str, list[dict]]]) -> list[dict]:
    """Group multi-sheet/multi-file extracts: disjoint parcels merge; overlapping sheets stay separate."""
    if not sheet_map:
        return []
    ordered_keys = sorted(
        sheet_map.keys(),
        key=lambda k: (0 if ("明细" in k and "附表" not in k) else 1, 0 if ".xlsx!" in k.lower() else 1, k),
    )
    groups: list[dict] = []
    for skey in ordered_keys:
        pids_map = sheet_map[skey]
        if not pids_map:
            continue
        p_set = set(pids_map.keys())
        placed = False
        for grp in groups:
            if p_set.isdisjoint(grp["parcels"].keys()):
                grp["sources"].append(skey)
                for pid, recs in pids_map.items():
                    grp["parcels"][pid].extend(recs)
                placed = True
                break
        if not placed:
            merged_pids: dict[str, list[dict]] = defaultdict(list)
            for pid, recs in pids_map.items():
                merged_pids[pid].extend(recs)
            groups.append({"sources": [skey], "parcels": merged_pids})
    return groups


def audit_batch(
    source_dir: str | Path,
    *,
    standards_path: str | Path | None = None,
    profile_path: str | Path | None = None,
    preflight_json: str | Path | None = None,
    reserve_ratio: float = 0.15,
) -> dict:
    src = Path(source_dir).resolve()
    if not src.exists():
        raise FileNotFoundError(f"Source directory not found: {src}")

    stds = dict(DEFAULT_STANDARDS)
    stds_origin = "none"
    if standards_path:
        loaded = json.loads(Path(standards_path).read_text(encoding="utf-8-sig"))
        stds.update(loaded)
        stds_origin = str(Path(standards_path).resolve())
    elif (TOOLS_DIR.parent / ".local" / "tree_standards.json").is_file() and profile_path is None:
        # Never auto-load .local unless caller asks or profile is under .local
        pass
    elif profile_path and Path(profile_path).resolve().parent.name == ".local":
        cand_std = Path(profile_path).resolve().parent / "tree_standards.json"
        if cand_std.is_file():
            stds.update(json.loads(cand_std.read_text(encoding="utf-8-sig")))
            stds_origin = str(cand_std.resolve())

    files = sorted(
        p for p in src.rglob("*")
        if p.is_file() and not _is_ignored_file(p) and p.suffix.lower() in {".xlsx", ".xls"}
    )

    all_sheets: list[SheetData] = []
    findings: list[dict] = []

    def add(cat: str, sev: str, code: str, msg: str, location: str = "", **extra) -> None:
        item = {"category": cat, "severity": sev, "code": code, "message": msg, "location": location}
        if extra:
            item.update(extra)
        findings.append(item)

    for fp in files:
        if fp.suffix.lower() == ".xlsx":
            try:
                all_sheets.extend(_load_xlsx(fp))
            except Exception as exc:
                add("SYSTEM", "WARN", "UNREADABLE_XLSX", f"无法读取 {fp.name}: {exc}", fp.name)
        else:
            shs, err = _load_xls(fp)
            all_sheets.extend(shs)
            if err:
                add("SYSTEM", "WARN", "UNREADABLE_XLS", err, fp.name)

    # Track structured extractions for cross-table checks & policy checks (scoped per workbook!sheet)
    parcel_records: dict[str, dict[str, dict[str, list[dict]]]] = defaultdict(lambda: defaultdict(lambda: defaultdict(list)))
    parcel_best_area: dict[str, Decimal] = {}
    tree_rows_from_detail: list[dict] = []
    tree_rows_from_summary: list[dict] = []

    # Track identities / banks / phones for cross conflict check
    id_by_name: dict[str, list[tuple[str, str]]] = defaultdict(list)
    id_by_parcel: dict[str, list[tuple[str, str]]] = defaultdict(list)
    bank_by_name: dict[str, list[tuple[str, str]]] = defaultdict(list)
    phone_by_name: dict[str, list[tuple[str, str]]] = defaultdict(list)

    ratio_dec = Decimal(str(reserve_ratio))
    summaries_meta: list[dict] = []

    for sh in all_sheets:
        sheet_key = f"{sh.file_name}!{sh.title}"
        hdr_start, data_start, total_row = _detect_header_region(sh)
        if hdr_start is None or data_start is None:
            continue
        col_paths = _column_paths(sh, hdr_start, data_start)
        kind = _classify_sheet(sh, col_paths)
        cols = _map_columns(kind, col_paths)
        end_row = (total_row - 1) if total_row else sh.nrows

        # Uncached formulas check
        uncached_locs = [
            f"{get_column_letter(c)}{r}"
            for (r, c), _f in sorted(sh.formulas.items())
            if data_start <= r <= (total_row or sh.nrows)
            and r not in sh.hidden_rows
            and (r, c) not in sh.values
        ]
        if uncached_locs:
            add(
                "ARITH",
                "WARN",
                "UNCACHED_FORMULA",
                f"{sh.file_name}!{sh.title} 有 {len(uncached_locs)} 个公式单元格缺少缓存值（示例: {', '.join(uncached_locs[:6])}），相关复算已按实测可见值跳过",
                f"{sh.file_name}!{sh.title}",
            )

        prev_parcel = ""
        prev_name = ""
        sum_acc: dict[str, Decimal] = defaultdict(lambda: Decimal("0"))
        row_count = 0

        for r in range(data_start, end_row + 1):
            if r in sh.hidden_rows:
                continue
            p_col = cols.get("parcel", 1)
            # 没有明确的权利人列才退回第 2 列；第 2 列是“位置/山名/坐落”等地点列时
            # 一律不取名（坟墓登记表第 2 列正是位置，曾被当成权利人）。
            if "name" in cols:
                n_col = cols["name"]
            elif not _column_is_location(col_paths, 2):
                n_col = 2
            else:
                n_col = None
            raw_pid = _clean_text(sh.val(r, p_col))
            raw_name = _clean_text(sh.val(r, n_col)) if n_col else ""
            if _row_is_footer(sh, r):
                continue
            pid_key = _parcel_key(raw_pid)

            # Check if village subheader inside table (only col 1 populated)
            if raw_pid and not raw_name and all(sh.val(r, cc) in (None, "") for cc in range(2, min(sh.ncols + 1, 30))):
                continue
            has_row_data = raw_pid or raw_name or any(sh.val(r, cc) not in (None, "") for cc in range(3, min(sh.ncols + 1, 30)))
            if not has_row_data:
                continue
            row_count += 1

            same_parcel = (not pid_key) or (pid_key == prev_parcel)
            pid = pid_key or prev_parcel
            pname = raw_name or (prev_name if same_parcel else "")
            if pid:
                prev_parcel = pid
            if pname:
                prev_name = pname

            # Identity / phone / bank checks on EVERY sheet that carries those columns
            if "id" in cols:
                id_val = _clean_text(sh.val(r, cols["id"]))
                for tok in _split_tokens(id_val):
                    ok, id_kind, reason = validate_cn_id(tok)
                    loc = sh.loc(r, cols["id"])
                    if not ok:
                        add("ID_BANK_PHONE", "ERROR", "INVALID_ID_NUMBER", f"{pid or pname or f'第{r}行'} 身份证号 '{tok}' 异常: {reason}", loc)
                    if pname and id_kind == "RESIDENT_ID":
                        id_by_name[pname].append((tok.upper(), loc))
                    if pid and id_kind == "RESIDENT_ID":
                        id_by_parcel[pid].append((tok.upper(), loc))

            if "phone" in cols:
                ph_raw = sh.val(r, cols["phone"])
                ph_txt = _clean_text(ph_raw)
                for tok in _split_tokens(ph_txt):
                    t_clean = re.sub(r"[\s]", "", tok)
                    loc = sh.loc(r, cols["phone"])
                    if not (PHONE_MOBILE_RE.match(t_clean) or PHONE_LANDLINE_RE.match(t_clean)):
                        add("ID_BANK_PHONE", "WARN", "INVALID_PHONE_NUMBER", f"{pid or pname or f'第{r}行'} 联系电话 '{tok}' 格式异常", loc)
                    if pname:
                        phone_by_name[pname].append((t_clean, loc))

            if "bank" in cols:
                raw_bk = sh.val(r, cols["bank"])
                loc = sh.loc(r, cols["bank"])
                if isinstance(raw_bk, (int, float)) and abs(float(raw_bk)) >= 1e14:
                    add("ID_BANK_PHONE", "ERROR", "BANK_ACCOUNT_PRECISION_RISK", f"{pid or pname or f'第{r}行'} 银行账号以数值存储，可能存在 15 位以上精度丢失: {raw_bk}", loc)
                bk_txt = _clean_text(raw_bk)
                for tok in _split_tokens(bk_txt):
                    if re.search(r"[Ee]\+", tok):
                        add("ID_BANK_PHONE", "ERROR", "BANK_ACCOUNT_PRECISION_RISK", f"{pid or pname or f'第{r}行'} 银行账号出现科学计数法 '{tok}'", loc)
                    digits_only = re.sub(r"[-\s]", "", tok)
                    if not re.fullmatch(r"\d{12,22}", digits_only):
                        add("ID_BANK_PHONE", "WARN", "BANK_ACCOUNT_FORMAT", f"{pid or pname or f'第{r}行'} 银行账号 '{tok}' 位数或字符异常", loc)
                    if pname:
                        bank_by_name[pname].append((digits_only, loc))

            # Structured checks by workbook kind
            if kind in {"land_summary", "land_detail"}:
                cls_vals = []
                for idx_c in range(6):
                    cc = cols["classes"].get(idx_c)
                    v = _dec(sh.val(r, cc)) if cc else None
                    cls_vals.append(v or Decimal("0"))
                cls_sum = sum(cls_vals, Decimal("0"))
                area_tot = _dec(sh.val(r, cols["area_total"])) if "area_total" in cols else None
                if area_tot is not None:
                    sum_acc["area_total"] += area_tot
                    if abs(cls_sum - area_tot) > Decimal("0.0002"):
                        add("ARITH", "ERROR", "AREA_SUM_MISMATCH", f"地号 {pid} 各地类之和({cls_sum:.4f})与总面积({area_tot:.4f})不平", sh.loc(r, cols["area_total"]))
                eff_area = area_tot if area_tot is not None else (cls_sum if cls_sum > 0 else None)
                if pid and eff_area is not None and eff_area > 0:
                    # 同一地号可能按地类分成多行，也可能在汇总/明细里重复登记；
                    # 取各行中的最大值作为该地号面积，既不重复累加也不取到某一地类的分项。
                    prev = parcel_best_area.get(pid)
                    if prev is None or eff_area > prev:
                        parcel_best_area[pid] = eff_area

                l_std = _dec(sh.val(r, cols["land_std"])) if "land_std" in cols else None
                l_amt = _dec(sh.val(r, cols["land_amt"])) if "land_amt" in cols else None
                if l_amt is not None:
                    sum_acc["land_amt"] += l_amt
                if eff_area is not None and l_std is not None and l_amt is not None:
                    exp_l = _q2(eff_area * l_std)
                    if abs(exp_l - l_amt) > Decimal("0.01"):
                        add("ARITH", "ERROR", "LAND_AMT_MISMATCH", f"地号 {pid} 土地补偿计算值({exp_l})与表内金额({l_amt})不平", sh.loc(r, cols["land_amt"]))

                r_area = _dec(sh.val(r, cols["res_area"])) if "res_area" in cols else None
                r_std = _dec(sh.val(r, cols["res_std"])) if "res_std" in cols else None
                r_amt = _dec(sh.val(r, cols["res_amt"])) if "res_amt" in cols else None
                if r_area is not None:
                    sum_acc["res_area"] += r_area
                if r_amt is not None:
                    sum_acc["res_amt"] += r_amt
                if eff_area is not None and r_area is not None and r_area > 0:
                    exp_ra_r4 = _q4(eff_area * ratio_dec)
                    exp_ra_ex = eff_area * ratio_dec
                    if min(abs(r_area - exp_ra_r4), abs(r_area - exp_ra_ex)) > Decimal("0.0002"):
                        add("ARITH", "WARN", "RESERVE_AREA_RATIO", f"地号 {pid} 留用地面积({r_area})与总面积×{ratio_dec}({exp_ra_r4})不符", sh.loc(r, cols["res_area"]))
                if r_area is not None and r_std is not None and r_amt is not None:
                    exp_ra = _q2(r_area * r_std)
                    if abs(exp_ra - r_amt) > Decimal("0.01"):
                        add("ARITH", "ERROR", "RESERVE_AMT_MISMATCH", f"地号 {pid} 留用地金额计算值({exp_ra})与表内({r_amt})不平", sh.loc(r, cols["res_amt"]))

                l_sub = _dec(sh.val(r, cols["land_subtotal"])) if "land_subtotal" in cols else None
                if l_sub is not None:
                    sum_acc["land_subtotal"] += l_sub
                    if l_amt is not None or r_amt is not None:
                        exp_sub = (l_amt or Decimal("0")) + (r_amt or Decimal("0"))
                        if abs(exp_sub - l_sub) > Decimal("0.01"):
                            add("ARITH", "ERROR", "LAND_SUBTOTAL_MISMATCH", f"地号 {pid} 土地及留用地小计({l_sub})与分项之和({exp_sub})不平", sh.loc(r, cols["land_subtotal"]))

                c_area = _dec(sh.val(r, cols["crop_area"])) if "crop_area" in cols else None
                c_std = _dec(sh.val(r, cols["crop_std"])) if "crop_std" in cols else None
                c_amt = _dec(sh.val(r, cols["crop_amt"])) if "crop_amt" in cols else None
                if c_amt is not None:
                    sum_acc["crop_amt"] += c_amt
                if c_area is not None and c_std is not None and c_amt is not None:
                    exp_ca = _q2(c_area * c_std)
                    if abs(exp_ca - c_amt) > Decimal("0.01"):
                        add("ARITH", "ERROR", "CROP_AMT_MISMATCH", f"地号 {pid} 青苗计算值({exp_ca})与表内({c_amt})不平", sh.loc(r, cols["crop_amt"]))

                # Check CROP_ON_NON_FARM (建设用地 / 其他农用地 claiming basic crop)
                non_farm_area = cls_vals[1] + cls_vals[5]
                if non_farm_area > 0 and ((c_area is not None and c_area > 0) or (c_amt is not None and c_amt > 0)):
                    add(
                        "CROP_ON_NON_FARM",
                        "WARN",
                        "CROP_ON_NON_FARM",
                        f"地号 {pid} ({pname}) 含建设用地({cls_vals[1]:.4f}亩)/其他农用地({cls_vals[5]:.4f}亩)，同时申报基础青苗({c_area or 0}亩, {c_amt or 0}元)，请核红线图及清点依据",
                        sh.loc(r, cols.get("crop_amt") or p_col),
                    )

                p_area = _dec(sh.val(r, cols["pond_area"])) if "pond_area" in cols else None
                p_std = _dec(sh.val(r, cols["pond_std"])) if "pond_std" in cols else None
                p_amt = _dec(sh.val(r, cols["pond_amt"])) if "pond_amt" in cols else None
                if p_amt is not None:
                    sum_acc["pond_amt"] += p_amt
                if p_area is not None and p_std is not None and p_amt is not None:
                    exp_pa = _q2(p_area * p_std)
                    if abs(exp_pa - p_amt) > Decimal("0.01"):
                        add("ARITH", "ERROR", "POND_AMT_MISMATCH", f"地号 {pid} 鱼塘计算值({exp_pa})与表内({p_amt})不平", sh.loc(r, cols["pond_amt"]))

                c_sub = _dec(sh.val(r, cols["crop_subtotal"])) if "crop_subtotal" in cols else None
                if c_sub is not None:
                    sum_acc["crop_subtotal"] += c_sub
                    exp_cs = (c_amt or Decimal("0")) + (p_amt or Decimal("0"))
                    if abs(exp_cs - c_sub) > Decimal("0.01"):
                        add("ARITH", "ERROR", "CROP_SUBTOTAL_MISMATCH", f"地号 {pid} 青苗及鱼塘小计({c_sub})与分项之和({exp_cs})不平", sh.loc(r, cols["crop_subtotal"]))

                t_amt = _dec(sh.val(r, cols["tree_amt"])) if "tree_amt" in cols else None
                t_std = _dec(sh.val(r, cols["tree_std"])) if "tree_std" in cols else None
                t_qty = _dec(sh.val(r, cols["tree_qty"])) if "tree_qty" in cols else None
                t_area = _dec(sh.val(r, cols["tree_area"])) if "tree_area" in cols else None
                t_name = _clean_text(sh.val(r, cols["tree_name"])) if "tree_name" in cols else ""
                t_spec = _clean_text(sh.val(r, cols["tree_spec"])) if "tree_spec" in cols else ""
                if t_amt is not None:
                    sum_acc["tree_amt"] += t_amt
                if t_std is not None and t_qty is not None and t_amt is not None:
                    exp_ta = _q2(t_std * t_qty)
                    if abs(exp_ta - t_amt) > Decimal("0.01"):
                        add("ARITH", "ERROR", "TREE_AMT_MISMATCH", f"地号 {pid} 竹果木计算值({exp_ta})与表内({t_amt})不平", sh.loc(r, cols["tree_amt"]))
                if kind == "land_summary" and (t_name or t_amt is not None or t_qty is not None):
                    if re.sub(r"[\s:：]+", "", pid or "") == "合计":
                        continue  # 合计行不是业务明细行，不参与档位或密度判定
                    # Header may show （元/棵） / （棵）; fallback when no separate tree_detail workbook
                    t_unit = ""
                    if "tree_qty" in cols:
                        q_hdr = "/".join(col_paths[cols["tree_qty"]])
                        if "亩" in q_hdr:
                            t_unit = "亩"
                        elif "棵" in q_hdr:
                            t_unit = "棵"
                    tree_rows_from_summary.append({
                        "source_key": sheet_key,
                        "parcel_id": pid, "name": pname, "area": t_area or eff_area,
                        "item_name": t_name, "spec": t_spec, "std": t_std, "qty": t_qty,
                        "unit": t_unit, "amt": t_amt, "loc": sh.loc(r, cols.get("tree_amt") or p_col),
                    })

                g_tot = _dec(sh.val(r, cols["grand_total"])) if "grand_total" in cols else None
                if g_tot is not None:
                    sum_acc["grand_total"] += g_tot
                    comp_gt = (l_amt or Decimal("0")) + (r_amt or Decimal("0")) + (c_amt or Decimal("0")) + (p_amt or Decimal("0")) + (t_amt or Decimal("0"))
                    if abs(comp_gt - g_tot) > Decimal("0.01"):
                        add("ARITH", "ERROR", "GRAND_TOTAL_MISMATCH", f"地号 {pid} 合计金额({g_tot})与各分项之和({comp_gt})不平", sh.loc(r, cols["grand_total"]))

                if pid:
                    parcel_records[kind][sheet_key][pid].append({
                        "name": pname,
                        "area": eff_area or Decimal("0"),
                        "land_amt": (l_amt or Decimal("0")) + (r_amt or Decimal("0")),
                        "crop_amt": (c_amt or Decimal("0")) + (p_amt or Decimal("0")),
                        "pond_amt": p_amt or Decimal("0"),
                        "tree_amt": t_amt or Decimal("0"),
                        "grand_total": g_tot if g_tot is not None else ((l_amt or Decimal("0")) + (r_amt or Decimal("0")) + (c_amt or Decimal("0")) + (p_amt or Decimal("0")) + (t_amt or Decimal("0"))),
                        "loc": sh.loc(r, p_col),
                    })

            elif kind == "tree_detail":
                t_area = _dec(sh.val(r, cols["area"])) if "area" in cols else None
                t_name = _clean_text(sh.val(r, cols["item_name"])) if "item_name" in cols else ""
                t_spec = _clean_text(sh.val(r, cols["spec"])) if "spec" in cols else ""
                t_std = _dec(sh.val(r, cols["std"])) if "std" in cols else None
                t_qty = _dec(sh.val(r, cols["qty"])) if "qty" in cols else None
                t_unit = _clean_text(sh.val(r, cols["unit"])) if "unit" in cols else ""
                t_amt = _dec(sh.val(r, cols["amt"])) if "amt" in cols else None
                if t_amt is not None:
                    sum_acc["tree_amt"] += t_amt
                if t_std is not None and t_qty is not None and t_amt is not None:
                    exp_ta = _q2(t_std * t_qty)
                    if abs(exp_ta - t_amt) > Decimal("0.01"):
                        add("ARITH", "ERROR", "TREE_AMT_MISMATCH", f"地号 {pid} ({t_name}) 金额计算值({exp_ta})与表内({t_amt})不平", sh.loc(r, cols["amt"]))
                if pid and t_area is not None and t_area > 0:
                    prev = parcel_best_area.get(pid)
                    if prev is None or t_area > prev:
                        parcel_best_area[pid] = t_area
                if pid:
                    parcel_records["tree_detail"][sheet_key][pid].append({
                        "name": pname,
                        "area": t_area or Decimal("0"),
                        "tree_amt": t_amt or Decimal("0"),
                        "loc": sh.loc(r, p_col),
                    })
                if t_name or t_amt is not None or t_qty is not None:
                    # 合计行不是业务明细行，不能参与单价档位或密度判定
                    if re.sub(r"[\s:：]+", "", pid or "") in {"合计", "合计："}:
                        continue
                    tree_rows_from_detail.append({
                        "source_key": sheet_key,
                        "parcel_id": pid, "name": pname, "area": t_area,
                        "item_name": t_name, "spec": t_spec, "std": t_std, "qty": t_qty,
                        "unit": t_unit, "amt": t_amt, "loc": sh.loc(r, cols.get("amt") or p_col),
                    })

        # Total row check against sum of data rows
        if total_row and row_count > 0:
            check_pairs = []
            if kind in {"land_summary", "land_detail"}:
                check_pairs = [
                    ("area_total", "总面积"), ("land_amt", "土地补偿金额"),
                    ("res_amt", "留用地金额"), ("crop_amt", "青苗金额"),
                    ("pond_amt", "鱼塘金额"), ("tree_amt", "竹果木金额"),
                    ("grand_total", "总金额"),
                ]
            elif kind == "tree_detail" and "amt" in cols:
                tot_amt = _dec(sh.val(total_row, cols["amt"]))
                if tot_amt is not None and abs(tot_amt - sum_acc["tree_amt"]) > Decimal("0.02"):
                    add("ARITH", "ERROR", "TOTAL_ROW_MISMATCH", f"{sh.file_name} 合计行竹果木金额({tot_amt})与明细累加({sum_acc['tree_amt']})不平", sh.loc(total_row, cols["amt"]))
            for field, label in check_pairs:
                if field in cols:
                    tot_v = _dec(sh.val(total_row, cols[field]))
                    if tot_v is not None:
                        tol = Decimal("0.001") if field == "area_total" else Decimal("0.02")
                        if abs(tot_v - sum_acc[field]) > tol:
                            add("ARITH", "ERROR", "TOTAL_ROW_MISMATCH", f"{sh.file_name} 合计行{label}({tot_v})与明细累加({sum_acc[field]})不平", sh.loc(total_row, cols[field]))
            if kind == "land_summary":
                summaries_meta.append({
                    "file": sh.file_name,
                    "sheet": sh.title,
                    "rows": row_count,
                    "area_total": str(sum_acc["area_total"]),
                    "grand_total": str(sum_acc["grand_total"]),
                })

    # Check 2: Cross-table reconciliation across land_summary / land_detail / tree_detail (without double-counting duplicate workbooks)
    sum_groups = _group_non_overlapping_sheets(parcel_records["land_summary"])
    det_groups = _group_non_overlapping_sheets(parcel_records["land_detail"])
    tr_groups = _group_non_overlapping_sheets(parcel_records["tree_detail"])

    if sum_groups and det_groups:
        sum_map = sum_groups[0]["parcels"]
        multi_det = len(det_groups) > 1
        det_sets = [set(g["parcels"]) for g in det_groups]
        for gi, grp in enumerate(det_groups):
            det_map = grp["parcels"]
            # 同一批的“八方签字打印”页只印部分地号，是正表的子集，不能据此判
            # “汇总表有而明细表缺”；只有独立正表才做完整性比对。
            partial_subset = any(det_sets[gi] < other for other in det_sets)
            src_tag = f"（来源: {', '.join(grp['sources'])}）" if multi_det else ""
            for pid in sorted(set(sum_map) | set(det_map)):
                if _is_footer_label(pid):
                    continue
                if pid not in sum_map:
                    add("CROSS_TABLE", "ERROR", "PARCEL_ONLY_IN_DETAIL", f"地号 {pid} 存在于土地明细表，但汇总表缺失{src_tag}", det_map[pid][0]["loc"])
                    continue
                if pid not in det_map:
                    if partial_subset:
                        continue
                    add("CROSS_TABLE", "ERROR", "PARCEL_ONLY_IN_SUMMARY", f"地号 {pid} 存在于汇总表，但土地明细表缺失{src_tag}", sum_map[pid][0]["loc"])
                    continue
                s_area = sum((x["area"] for x in sum_map[pid]), Decimal("0"))
                d_area = sum((x["area"] for x in det_map[pid]), Decimal("0"))
                if abs(s_area - d_area) > Decimal("0.0005"):
                    add("CROSS_TABLE", "ERROR", "CROSS_AREA_MISMATCH", f"地号 {pid} 汇总表总面积({s_area:.4f})与土地明细表({d_area:.4f})不一致{src_tag}", sum_map[pid][0]["loc"])
                s_land = sum((x["land_amt"] for x in sum_map[pid]), Decimal("0"))
                d_land = sum((x["land_amt"] for x in det_map[pid]), Decimal("0"))
                if abs(s_land - d_land) > Decimal("0.02"):
                    add("CROSS_TABLE", "ERROR", "CROSS_LAND_AMT_MISMATCH", f"地号 {pid} 汇总表土地留用地金额({s_land:.2f})与土地明细表({d_land:.2f})不一致{src_tag}", sum_map[pid][0]["loc"])
                s_crop = sum((x["crop_amt"] for x in sum_map[pid]), Decimal("0"))
                d_crop = sum((x["crop_amt"] for x in det_map[pid]), Decimal("0"))
                crop_gap = s_crop - d_crop
                if abs(crop_gap) > Decimal("0.02"):
                    # 鱼塘水面并入青苗列：汇总表青苗金额 = 明细青苗 + 汇总表水面部分金额。
                    s_pond = sum((x.get("pond_amt") or Decimal("0") for x in sum_map[pid]), Decimal("0"))
                    if s_pond and abs(crop_gap - s_pond) <= Decimal("0.02"):
                        add(
                            "CROSS_TABLE",
                            "INFO",
                            "CROSS_CROP_AMT_POND_MERGED",
                            f"地号 {pid} 汇总表青苗金额({s_crop:.2f})比土地明细表({d_crop:.2f})多出的 {crop_gap:.2f} 与汇总表鱼塘水面金额({s_pond:.2f})一致，按“鱼塘水面并入青苗列”理解，不记硬错误；请核水面部分是否另行列示",
                            sum_map[pid][0]["loc"],
                        )
                    else:
                        add("CROSS_TABLE", "ERROR", "CROSS_CROP_AMT_MISMATCH", f"地号 {pid} 汇总表青苗金额({s_crop:.2f})与土地明细表({d_crop:.2f})不一致{src_tag}", sum_map[pid][0]["loc"])
                s_names = set().union(*(_name_keys(x["name"]) for x in sum_map[pid]))
                d_names = set().union(*(_name_keys(x["name"]) for x in det_map[pid]))
                if s_names and d_names and not (s_names & d_names):
                    add("CROSS_TABLE", "ERROR", "CROSS_OWNER_MISMATCH", f"地号 {pid} 汇总表户主({','.join(sorted(s_names))})与明细表({','.join(sorted(d_names))})不一致{src_tag}", sum_map[pid][0]["loc"])

    if sum_groups and tr_groups:
        sum_map = sum_groups[0]["parcels"]
        multi_tr = len(tr_groups) > 1
        for grp in tr_groups:
            tr_map = grp["parcels"]
            src_tag = f"（来源: {', '.join(grp['sources'])}）" if multi_tr else ""
            for pid in sorted(set(tr_map) | {k for k, v in sum_map.items() if any(x["tree_amt"] > 0 for x in v)}):
                s_tree = sum((x["tree_amt"] for x in sum_map.get(pid, [])), Decimal("0"))
                t_tree = sum((x["tree_amt"] for x in tr_map.get(pid, [])), Decimal("0"))
                if abs(s_tree - t_tree) > Decimal("0.02"):
                    loc = (tr_map.get(pid) or sum_map.get(pid))[0]["loc"]
                    add("CROSS_TABLE", "ERROR", "CROSS_TREE_AMT_MISMATCH", f"地号 {pid} 汇总表竹果木金额({s_tree:.2f})与竹果木明细表({t_tree:.2f})不一致{src_tag}", loc)

    # Check 3: Bamboo / tree dual mandatory checks (prefer tree_detail over land_summary; scope per source_key)
    tree_rows = tree_rows_from_detail if tree_rows_from_detail else tree_rows_from_summary
    explicit_caps = {k: v for k, v in (stds.get("density_caps") or {}).items() if v is not None}
    price_tiers_configured = bool(stds.get("price_tiers"))
    if tree_rows and not price_tiers_configured:
        add(
            "TREE_STANDARD",
            "WARN",
            "TREE_STANDARD_MISSING",
            f"未配置竹果木单价档位与密度上限（来源: {stds_origin or '未提供 --standards'}），本次仅做表内算术与跨表勾稽，单价与数量上限一律记“标准待核”，不按其他项目或地区标准推断",
            f"{len(tree_rows)} 行竹果木明细",
        )
    qty_by_parcel_cat: dict[tuple[str, str, tuple[str, str]], dict[str, Any]] = {}

    def _cap_from_caps(cat: str) -> tuple[Decimal, str] | None:
        if cat in explicit_caps:
            return Decimal(str(explicit_caps[cat])), f"显式 density_caps.{cat}"
        return None

    for tr in tree_rows:
        src_key = tr.get("source_key", "")
        pid = tr["parcel_id"]
        unit = tr["unit"]
        spec = tr["spec"]
        iname = tr["item_name"]
        qty = tr["qty"]
        std = tr["std"]
        p_area = tr["area"] or parcel_best_area.get(pid)

        matched_rules = _select_price_rules(iname, spec, unit, stds) if price_tiers_configured else []

        # Price tier check (specific tier wins; unmatched tier is 待核, never "passed")
        if std is not None and price_tiers_configured:
            if matched_rules:
                allowed = sorted({float(p) for rule in matched_rules for p in rule.get("allowed_prices", [])})
                if allowed and all(abs(float(std) - p) > 0.01 for p in allowed):
                    rule_names = "/".join(r.get("name", "") for r in matched_rules[:2])
                    add("TREE_PRICE", "WARN", "TREE_PRICE_OUT_OF_TIER", f"地号 {pid} {iname}({spec}, {unit or '未标单位'}) 单价 {std} 不在适用档位 {allowed} [{rule_names}]", tr["loc"])
            else:
                add("TREE_PRICE", "WARN", "TREE_PRICE_STANDARD_PENDING", f"地号 {pid} {iname}({spec or '未标规格'}, {unit or '未标单位'}) 未匹配到已配置的单价档位，标准待核", tr["loc"])

        if qty is None or p_area is None or p_area <= 0:
            continue

        is_mu_mode = "亩" in unit
        if is_mu_mode:
            if qty - p_area > Decimal("0.0002"):
                add("TREE_CAP", "WARN", "TREE_AREA_OVER_PARCEL", f"地号 {pid} ({iname}) 成片/按亩数量 {qty} 大于地号面积 {p_area}", tr["loc"])
            continue

        # 簇/丛 按占地面积分档、条 按单价分档，均不进入“每亩×棵”上限口径。
        if not unit:
            add(
                "TREE_CAP",
                "WARN",
                "TREE_DENSITY_STANDARD_PENDING",
                f"地号 {pid} {iname}({spec or '未标规格'}) 未标计量单位，无法判断该按亩、棵/株、柱、簇/丛还是条核算，数量上限待核",
                tr["loc"],
            )
            continue
        if not any(u in unit for u in ("棵", "株", "柱")):
            continue

        cat = _classify_tree_category(iname, stds)
        # 密度上限对所有匹配档位（而非仅最具体价格档）求最具体树种，避免价格档稀释密度口径
        cap_source_rules = _match_price_tiers(iname, spec, unit, stds) if price_tiers_configured else matched_rules
        rule = _density_rule(cap_source_rules, iname, spec, unit)
        cap: Decimal | None = None
        cap_label = ""
        applies = "always"
        if rule is not None:
            cap = Decimal(str(rule["density_cap"]))
            cap_label = str(rule.get("name") or "已配置档位")
            applies = str(rule.get("density_applies") or "always")
        else:
            fallback = _cap_from_caps(cat)
            if fallback is not None:
                cap, cap_label = fallback

        if cap is None:
            note = next((str(r.get("density_note")) for r in cap_source_rules if r.get("density_note")), "")
            add(
                "TREE_CAP",
                "WARN",
                "TREE_DENSITY_STANDARD_PENDING",
                f"地号 {pid} {iname}({spec or '未标规格'}, {unit or '未标单位'}) 无适用密度上限（未命中带上限的档位，且未配置 density_caps.{cat}），数量上限待核"
                + (f"；依据说明：{note}" if note else ""),
                tr["loc"],
            )
            continue
        if applies == "contiguous" and not _is_contiguous(spec, unit):
            add(
                "TREE_CAP",
                "WARN",
                "TREE_DENSITY_STANDARD_PENDING",
                f"地号 {pid} {iname}({spec or '未标规格'}, {unit or '未标单位'}) 的 {cap} 棵/亩上限仅适用成片栽种，本行未标成片/连片，须按本批依据确认密度口径后再判超限，现记待核",
                tr["loc"],
            )
            continue
        bucket_key = _density_bucket_key(rule, cap, cat)
        bucket = qty_by_parcel_cat.setdefault(
            (src_key, pid, bucket_key),
            {
                "qty": Decimal("0"), "area": p_area, "loc": tr["loc"], "items": [],
                "cap": cap, "label": cap_label, "group": bucket_key[1],
                "group_declared": bool((rule or {}).get("density_group")),
            },
        )
        bucket["qty"] += qty
        bucket["items"].append(f"{iname}({spec})" if spec else iname)

    for (_src_key, pid, _bucket), b in sorted(qty_by_parcel_cat.items(), key=lambda kv: (kv[0][0], kv[0][1], str(kv[0][2]))):
        cap = b["cap"]
        limit = int((b["area"] * cap).to_integral_value(rounding="ROUND_FLOOR"))
        actual = b["qty"]
        if actual > Decimal(limit):
            excess = actual - Decimal(limit)
            add(
                "TREE_CAP",
                "WARN",
                "TREE_DENSITY_OVER_CAP",
                f"地号 {pid} {'/'.join(sorted(set(b['items']))[:3])} 共 {actual} 棵，按面积 {b['area']} 亩×{cap} 棵/亩向下取整上限为 {limit} 棵，超出 {excess} 棵（上限档位: {b['label']}）",
                b["loc"],
            )

    # 不同规格/树种共用同一地号面积时，各自上限分别核算，但不得无依据合并成一个总数。
    area_buckets: dict[tuple[str, str], list[dict]] = defaultdict(list)
    for (src_key, pid, _bucket), b in qty_by_parcel_cat.items():
        area_buckets[(src_key, pid)].append(b)
    for (src_key, pid), buckets in sorted(area_buckets.items()):
        caps = sorted({b["cap"] for b in buckets})
        if len(caps) > 1:
            add(
                "TREE_CAP",
                "WARN",
                "TREE_DENSITY_MIXED_AREA",
                f"地号 {pid} 存在 {len(caps)} 种不同密度上限({', '.join(str(c) for c in caps)} 棵/亩)共用同一面积，已分别按各自档位核算；合计密度是否超限须按本批依据确认，不得混算",
                pid,
            )
        elif len(buckets) > 1 and not all(b.get("group_declared") for b in buckets):
            labels = "、".join(sorted({b["label"] for b in buckets}))
            add(
                "TREE_CAP",
                "WARN",
                "TREE_DENSITY_SHARED_AREA_PENDING",
                f"地号 {pid} 有 {len(buckets)} 个档位（{labels}）共用同一面积且上限同为 {caps[0]} 棵/亩，但政策未明确共同计数口径，未按上限数值合并核算；请回源确认是否可合并计棵",
                pid,
            )

    # Check 5b: Cross-row/cross-file conflicts on ID / Bank / Phone + optional preflight OCR records
    if preflight_json and Path(preflight_json).is_file():
        try:
            pf = json.loads(Path(preflight_json).read_text(encoding="utf-8-sig"))
            for pdf_rec in pf.get("pdfs", []):
                fname = pdf_rec.get("file", "PDF")
                for pg in pdf_rec.get("pages", []):
                    pno = pg.get("page")
                    for id_hit in pg.get("id_hits", []):
                        ok, id_kind, reason = validate_cn_id(id_hit)
                        if not ok:
                            add("ID_BANK_PHONE", "WARN", "OCR_ID_SUSPECT", f"{fname} P{pno} OCR 识别证件号 '{id_hit}' 疑误: {reason}", f"{fname}!P{pno}")
        except Exception as exc:
            add("SYSTEM", "WARN", "PREFLIGHT_READ_ERROR", f"读取 preflight JSON 失败: {exc}", str(preflight_json))

    for kind_lbl, code, mapping in (
        ("身份证号", "CROSS_CONFLICT_ID", id_by_name),
        ("银行账号", "CROSS_CONFLICT_BANK", bank_by_name),
        ("联系电话", "CROSS_CONFLICT_PHONE", phone_by_name),
    ):
        for owner, entries in sorted(mapping.items()):
            distinct_vals = defaultdict(list)
            for val_s, loc_s in entries:
                distinct_vals[val_s].append(loc_s)
            if len(distinct_vals) > 1:
                detail = "；".join(f"{val_s}({locs[0]})" for val_s, locs in sorted(distinct_vals.items()))
                add("ID_BANK_PHONE", "ERROR", code, f"权利人 {owner} 在不同位置登记的{kind_lbl}不一致：{detail}", next(iter(distinct_vals.values()))[0])

    for pid, entries in sorted(id_by_parcel.items()):
        distinct_vals = defaultdict(list)
        for val_s, loc_s in entries:
            distinct_vals[val_s].append(loc_s)
        if len(distinct_vals) > 1:
            detail = "；".join(f"{val_s}({locs[0]})" for val_s, locs in sorted(distinct_vals.items()))
            add("ID_BANK_PHONE", "WARN", "PARCEL_MULTI_IDS", f"地号 {pid} 出现多个不同身份证号（共有/更名或不一致，请核实）：{detail}", next(iter(distinct_vals.values()))[0])

    by_cat: dict[str, int] = defaultdict(int)
    for f in findings:
        by_cat[f["category"]] += 1

    return {
        "source_dir": str(src),
        "workbooks_scanned": len(files),
        "sheets_scanned": len(all_sheets),
        "summaries": summaries_meta,
        "standards": {
            "source": stds_origin,
            "price_tiers": [
                {
                    "name": r.get("name", ""),
                    "allowed_prices": r.get("allowed_prices", []),
                    "density_cap": r.get("density_cap"),
                    "density_applies": r.get("density_applies", "always"),
                    "source": r.get("source", ""),
                }
                for r in (stds.get("price_tiers") or [])
            ],
            "density_caps": dict(stds.get("density_caps") or {}),
            "policy_basis": stds.get("source_basis", ""),
        },
        "errors": sum(1 for f in findings if f["severity"] == "ERROR"),
        "warnings": sum(1 for f in findings if f["severity"] == "WARN"),
        "counts_by_category": dict(sorted(by_cat.items())),
        "findings": findings,
    }


def format_markdown(report: dict) -> str:
    lines = [
        "# 确定性事实与算账核查底稿（fact_audit）",
        "",
        f"- 扫描工作簿：{report['workbooks_scanned']} 个（工作表 {report['sheets_scanned']} 张）",
        f"- 硬错误（ERROR）：**{report['errors']}** 条；提示/复核项（WARN）：**{report['warnings']}** 条",
        "",
    ]
    std = report.get("standards") or {}
    if std:
        tiers = std.get("price_tiers") or []
        caps = std.get("density_caps") or {}
        lines.append("## 竹果木标准来源")
        lines.append("")
        lines.append(f"- 标准文件：{std.get('source') or '未提供（单价档位与密度上限均记“标准待核”）'}")
        if std.get("policy_basis"):
            lines.append(f"- 政策出处：{std['policy_basis']}")
        lines.append(f"- 已配置档位：{len(tiers)} 条" + (
            "（" + "；".join(
                f"{t.get('name','')}：{'/'.join(str(p) for p in t.get('allowed_prices', []))}"
                + (f"，≤{t['density_cap']} 棵/亩（{'仅成片' if t.get('density_applies') == 'contiguous' else '不限栽种方式'}）"
                   if t.get("density_cap") is not None else "，未设密度上限")
                for t in tiers[:12]
            ) + "）" if tiers else "")
        )
        lines.append(f"- 兜底 density_caps：{caps if caps else '未配置（不回落其他项目 100/200）'}")
        lines.append("")
    if report["summaries"]:
        lines.append("## 汇总表识别概况")
        lines.append("| 工作簿 | 工作表 | 数据行 | 合计面积（亩） | 合计金额（元） |")
        lines.append("|---|---|---:|---:|---:|")
        for s in report["summaries"]:
            lines.append(f"| {s['file']} | {s['sheet']} | {s['rows']} | {s['area_total']} | {s['grand_total']} |")
        lines.append("")

    if not report["findings"]:
        lines.append("> 未检出算术、跨表、竹果木上限/档位、非农用地青苗或证件账号格式异常（仍需人工回看扫描协议与签章原件）。")
        return "\n".join(lines) + "\n"

    lines.append("## 检出异常清单")
    lines.append("| 级别 | 类别 | 代码 | 位置 | 说明 |")
    lines.append("|---|---|---|---|---|")
    for f in report["findings"]:
        msg = f["message"].replace("|", "｜")
        loc = f["location"].replace("|", "｜")
        lines.append(f"| {f['severity']} | {f['category']} | `{f['code']}` | {loc} | {msg} |")
    lines.append("")
    lines.append("> 注：本底稿仅覆盖电子表格及已有 OCR 文本中的确定性计算与规则比对；签字指印、红线压线与附卡原图仍须看图确认。")
    return "\n".join(lines) + "\n"


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source_dir", help="Batch source folder containing submitted .xlsx/.xls files")
    parser.add_argument("--out", help="Optional output folder to write fact_audit_report.json and .md")
    parser.add_argument("--standards", help="Optional JSON defining tree density caps & price tiers")
    parser.add_argument("--profile", help="Optional project_profile.json path")
    parser.add_argument("--preflight-json", help="Optional intake_preflight JSON path")
    parser.add_argument("--reserve-ratio", type=float, default=0.15, help="Reserve land ratio (default 0.15)")
    args = parser.parse_args(argv)

    rep = audit_batch(
        args.source_dir,
        standards_path=args.standards,
        profile_path=args.profile,
        preflight_json=args.preflight_json,
        reserve_ratio=args.reserve_ratio,
    )
    if args.out:
        out_dir = Path(args.out).resolve()
        out_dir.mkdir(parents=True, exist_ok=True)
        (out_dir / "fact_audit_report.json").write_text(json.dumps(rep, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        (out_dir / "fact_audit_report.md").write_text(format_markdown(rep), encoding="utf-8")
    summary = {k: v for k, v in rep.items() if k != "findings"}
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
