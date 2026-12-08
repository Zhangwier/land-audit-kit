"""Read-only batch intake: spreadsheet facts, physical PDF pages and optional OCR.

Reports are evidence locators, not audit conclusions. Originals are never saved.
"""
from __future__ import annotations

import argparse
from collections import Counter, defaultdict
from datetime import date, datetime, time as datetime_time
from decimal import Decimal, InvalidOperation
import hashlib
import io
import json
import math
import os
from pathlib import Path, PurePosixPath
import re
import shutil
import stat
import struct
import subprocess
import time
import zipfile

import pymupdf
from PIL import Image, ImageChops, ImageStat
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
try:  # openpyxl >= 3.1：数组公式单元格的 value 是 ArrayFormula 对象而非 str
    from openpyxl.worksheet.formula import ArrayFormula
except ImportError:  # pragma: no cover - 老版本 openpyxl 没有该类
    ArrayFormula = ()  # type: ignore[assignment]

import stage_timings  # noqa: E402

SCHEMA_VERSION = 1
FIELD_PATTERNS = {
    "parcel": r"地号|宗地编号|地块编号",
    "name": r"姓\s*名|户主|权属人|权利人|所有权人|收款人",
    "identity": r"身份证|公民身份号码",
    "phone": r"手机号|联系电话|电话号码|联系方式",
    "area": r"面积|亩数",
    "amount": r"金额|费用|补偿款|补偿费|总价|总额",
}
OCR_DOCUMENTS = r"协议|开户|账户|变更|说明|证|卡|agreement|account|certificate"
NUMERALS = {ch: n for n, ch in enumerate("零一二三四五六七八九")}
NUMERALS.update({"〇": 0, "两": 2})


def digest(path):
    with Path(path).open("rb") as stream:
        return hashlib.file_digest(stream, "sha256").hexdigest()


def clean(value):
    if isinstance(value, (date, datetime, datetime_time)):
        return value.isoformat()
    if isinstance(value, float) and not math.isfinite(value):
        return str(value)
    return value


def number(value):
    if isinstance(value, bool) or value is None:
        return None
    try:
        result = Decimal(str(value).replace(",", "").strip())
        return result if result.is_finite() else None
    except InvalidOperation:
        return None


def serial(value):
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def valid_identity(value):
    value = serial(value).upper()
    if not re.fullmatch(r"\d{17}[\dX]", value):
        return False
    weights = (7, 9, 10, 5, 8, 4, 2, 1, 6, 3, 7, 9, 10, 5, 8, 4, 2)
    return "10X98765432"[sum(int(a) * b for a, b in zip(value[:17], weights)) % 11] == value[-1]


def batch_number(text):
    found = re.search(r"第([零〇一二三四五六七八九十百两\d]+)批", text)
    if not found:
        return None
    word = found[1]
    if word.isdigit():
        return int(word)
    total = part = 0
    for ch in word:
        if ch in NUMERALS:
            part = NUMERALS[ch]
        else:
            total += (part or 1) * {"十": 10, "百": 100}[ch]
            part = 0
    return total + part


def disjoint(source, destination):
    source, destination = Path(source).resolve(), Path(destination).resolve()
    return source != destination and not source.is_relative_to(destination) and not destination.is_relative_to(source)


def safe_extract(source, destination, depth=0, remaining=None):
    """GBK-compatible extraction with traversal, link, collision and size guards."""
    from unzip_gbk import fix_name
    if depth > 3:
        raise ValueError("Nested zip depth exceeds 3")
    remaining = remaining if remaining is not None else [2 * 1024**3]
    destination = Path(destination).resolve()
    destination.mkdir(parents=True, exist_ok=False)
    files = []
    with zipfile.ZipFile(source) as archive:
        for member in archive.infolist():
            name = fix_name(member).replace("\\", "/")
            parts = PurePosixPath(name)
            if parts.is_absolute() or ".." in parts.parts or ":" in name or "\x00" in name:
                raise ValueError("Unsafe zip member path")
            if stat.S_ISLNK(member.external_attr >> 16):
                raise ValueError("Zip symlink refused")
            target = (destination / name).resolve()
            if not target.is_relative_to(destination):
                raise ValueError("Zip member escapes extraction directory")
            if member.is_dir():
                target.mkdir(parents=True, exist_ok=True)
                continue
            remaining[0] -= member.file_size
            if remaining[0] < 0 or member.file_size > 512 * 1024**2:
                raise ValueError("Zip extraction size limit exceeded")
            target.parent.mkdir(parents=True, exist_ok=True)
            with archive.open(member) as incoming, target.open("xb") as outgoing:
                shutil.copyfileobj(incoming, outgoing, 1024**2)
            files.append(target)
    for path in files:
        if path.suffix.lower() == ".zip":
            safe_extract(path, path.with_name(path.name + ".contents"), depth + 1, remaining)
    return destination


def workbook_bytes(path):
    data = Path(path).read_bytes()
    decrypted = False
    try:
        import msoffcrypto
        office = msoffcrypto.OfficeFile(io.BytesIO(data))
        if office.is_encrypted():
            office.load_key(password="VelvetSweatshop")
            output = io.BytesIO()
            office.decrypt(output)
            data, decrypted = output.getvalue(), True
    except ImportError:
        # Normal XLSX remains usable; encrypted input will be reported as unread.
        pass
    return data, decrypted


def xls_formulas(data, book):
    """Read BIFF8 FORMULA tokens; xlrd exposes caches but not formula strings."""
    import olefile
    import xlrd.formula
    formulas, failures = {}, []
    with olefile.OleFileIO(io.BytesIO(data)) as compound:
        name = "Workbook" if compound.exists("Workbook") else "Book"
        stream = compound.openstream(name).read()
    offsets = {}
    pos = 0
    while pos + 4 <= len(stream):
        opcode, size = struct.unpack_from("<HH", stream, pos)
        payload = stream[pos + 4:pos + 4 + size]
        if opcode == 0x0085 and size >= 8:
            offsets[struct.unpack_from("<I", payload)[0]] = len(offsets)
        pos += 4 + size
    for start, sheet_index in offsets.items():
        pos = start
        while pos + 4 <= len(stream):
            opcode, size = struct.unpack_from("<HH", stream, pos)
            payload = stream[pos + 4:pos + 4 + size]
            pos += 4 + size
            if opcode == 0x000A:
                break
            if opcode != 0x0006 or size < 22:
                continue
            row, col = struct.unpack_from("<HH", payload)
            length = struct.unpack_from("<H", payload, 20)[0]
            try:
                formula = xlrd.formula.decompile_formula(book, payload[22:], length,
                    fmlatype=xlrd.formula.FMLA_TYPE_CELL, browx=row, bcolx=col)
                if formula is not None:
                    formulas[(sheet_index, row + 1, col + 1)] = "=" + formula
                else:
                    failures.append(f"{sheet_index}:{row + 1}:{col + 1}")
            except Exception:
                failures.append(f"{sheet_index}:{row + 1}:{col + 1}")
    return formulas, failures


def load_sheets(path):
    data, decrypted = workbook_bytes(path)
    sheets, formula_unread = [], []
    # BIFF OLE files can contain an embedded theme ZIP ending in EOCD;
    # is_zipfile alone would mistake the whole workbook for that theme.
    if data.startswith(b"PK\x03\x04"):
        raw = load_workbook(io.BytesIO(data), data_only=False, keep_links=False)
        cached = load_workbook(io.BytesIO(data), data_only=True, keep_links=False)
        try:
            for ws in raw:
                cells = {}
                if ws.max_row * ws.max_column > 2_000_000:
                    raise ValueError("Spreadsheet cell limit exceeded")
                for row in ws:
                    for c in row:
                        raw_value = c.value
                        if isinstance(raw_value, ArrayFormula):
                            # 数组公式对象不能 JSON 序列化；取公式文本再 clean()，
                            # 否则整本预检因读取异常落成 incomplete。
                            raw_value = getattr(raw_value, "text", None)
                        if raw_value is not None:
                            formula = raw_value if c.data_type == "f" else None
                            cells[(c.row, c.column)] = {"value": clean(cached[ws.title][c.coordinate].value if formula else raw_value), "formula": formula, "format": c.number_format}
                sheets.append({"name": ws.title, "rows": ws.max_row, "cols": ws.max_column,
                    "state": ws.sheet_state, "cells": cells,
                    "hidden_rows": sorted(r for r, d in ws.row_dimensions.items() if d.hidden),
                    "filter": {"ref": ws.auto_filter.ref, "criteria_active": bool(ws.auto_filter.filterColumn),
                        "sort_active": ws.auto_filter.sortState is not None},
                    "merges": [(m.min_row, m.max_row, m.min_col, m.max_col) for m in ws.merged_cells.ranges]})
        finally:
            raw.close()
            cached.close()
    else:
        import xlrd
        book = xlrd.open_workbook(file_contents=data, formatting_info=True)
        try:
            formulas, formula_unread = xls_formulas(data, book)
            for si, ws in enumerate(book.sheets()):
                cells = {}
                for r in range(ws.nrows):
                    for c in range(ws.ncols):
                        v = ws.cell_value(r, c)
                        if v == "":
                            continue
                        fmt = book.format_map[book.xf_list[ws.cell_xf_index(r, c)].format_key].format_str
                        cells[(r + 1, c + 1)] = {"value": clean(v), "formula": formulas.get((si, r + 1, c + 1)), "format": fmt}
                # BIFF AUTOFILTERINFO identifies a filter range/count. xlrd doesn't
                # expose its criteria, so that state is explicitly unknown.
                sheets.append({"name": ws.name, "rows": ws.nrows, "cols": ws.ncols,
                    "state": {0: "visible", 1: "hidden", 2: "veryHidden"}.get(ws.visibility, "unknown"),
                    "cells": cells, "hidden_rows": sorted(r + 1 for r, d in ws.rowinfo_map.items() if d.hidden),
                    "filter": xls_filter(data, si),
                    "merges": [(r1 + 1, r2, c1 + 1, c2) for r1, r2, c1, c2 in ws.merged_cells]})
        finally:
            book.release_resources()
    return sheets, decrypted, formula_unread


def xls_filter(data, index):
    import olefile
    with olefile.OleFileIO(io.BytesIO(data)) as compound:
        stream = compound.openstream("Workbook" if compound.exists("Workbook") else "Book").read()
    worksheet = -1
    pos = 0
    present = False
    while pos + 4 <= len(stream):
        opcode, size = struct.unpack_from("<HH", stream, pos)
        payload = stream[pos + 4:pos + 4 + size]
        pos += size + 4
        if opcode == 0x0809 and size >= 4 and struct.unpack_from("<H", payload, 2)[0] == 0x0010:
            worksheet += 1
        if worksheet == index and opcode in (0x009D, 0x009E):
            present = True
    return {"ref": None, "present": present, "criteria_active": "unknown" if present else False}


def expanded_cells(sheet):
    """Expand merged values for labels, retaining an anchor for counting once."""
    cells = {key: {**value, "anchor": key} for key, value in sheet["cells"].items()}
    for r1, r2, c1, c2 in sheet["merges"]:
        if (r2 - r1 + 1) * (c2 - c1 + 1) > 2_000_000:
            raise ValueError("Merged cell expansion limit exceeded")
        origin = cells.get((r1, c1), {"value": None, "formula": None, "format": "General", "anchor": (r1, c1)})
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                cells[(r, c)] = origin
    return cells


def columns_for(sheet, cells):
    headers = {}
    # A header is a short label, not a long merged title or a data value.
    for c in range(1, sheet["cols"] + 1):
        labels = []
        anchors = set()
        for r in range(1, min(sheet["rows"], 15) + 1):
            item = cells.get((r, c), {})
            value = item.get("value")
            if not isinstance(value, str) or len(value) > 40 or item.get("formula"):
                continue
            if item.get("anchor") in anchors:
                continue
            compact = re.sub(r"\s+", "", value)
            if any(re.search(pattern, compact) for pattern in FIELD_PATTERNS.values()) or re.search(r"合计|小计|万元|亩|平方米|单价|标准", compact):
                anchors.add(item.get("anchor"))
                labels.append((r, value.strip()))
        if labels:
            label = " / ".join(dict.fromkeys(v for _, v in labels))
            compact = re.sub(r"\s+", "", label)
            kinds = [k for k, pattern in FIELD_PATTERNS.items() if re.search(pattern, compact)]
            if "identity" in kinds or "phone" in kinds:
                kinds = [k for k in kinds if k != "name"]
            if "单价" in label or "标准" in label:
                kinds = [k for k in kinds if k != "amount"]
            if kinds:
                headers[c] = {"column": get_column_letter(c), "label": label,
                    "kinds": kinds, "header_end": max(r for r, _ in labels if not re.search(r"合计|小计", _)) if any(not re.search(r"合计|小计", v) for _, v in labels) else min(r for r, _ in labels)}
    return headers


def inspect_excel(path, relative):
    sheets, decrypted, formula_unread = load_sheets(path)
    result = {"file": relative, "default_password_decrypted": decrypted, "sheets": [], "findings": [], "formula_unread": formula_unread}
    expected_batch = batch_number(relative)
    for sheet in sheets:
        cells = expanded_cells(sheet)
        headers = columns_for(sheet, cells)
        findings = []
        def finding(code, **kwargs):
            findings.append({"code": code, "sheet": sheet["name"], **kwargs})
        if re.search(r"XX|ＸＸ|待填|【.*?】", sheet["name"], re.I):
            finding("SHEET_PLACEHOLDER", value=sheet["name"])
        metadata = []
        for (r, c), item in sheet["cells"].items():
            value, formula = item["value"], item["formula"]
            location = f"{get_column_letter(c)}{r}"
            if isinstance(value, str) and r <= 5:
                metadata.append({"cell": location, "text": value})
                batch = batch_number(value)
                if batch is not None and expected_batch is not None and batch != expected_batch:
                    finding("BATCH_METADATA_CONFLICT", cell=location, filename_batch=expected_batch, header_batch=batch, value=value)
                if re.search(r"XX|ＸＸ|【[^】]+】|待填", value, re.I):
                    finding("HEADER_PLACEHOLDER", cell=location, value=value)
                # Match village declarations, excluding a long project title prefix.
                villages = re.findall(r"(?:^|[\s：:、（(])([\u4e00-\u9fff]{2,10}村)(?:[\s）)]|$)", value)
                for village in villages:
                    filename_villages = re.findall(r"(?:[-_（(\s]|^)([\u4e00-\u9fff]{2,10}村)", Path(relative).stem)
                    if filename_villages and village not in filename_villages:
                        finding("VILLAGE_METADATA_CONFLICT", cell=location, value=village, filename_villages=filename_villages)
                collective = re.search(r"被征地集体\s*[:：]\s*([^\s]+?)村(?:\s|$)", value)
                administrative = re.search(r"村[（(]居[）)]委会\s*[:：]?\s*([^\s]+?)(?:村委会|村)(?:\s|$)", value)
                if collective and administrative and collective[1] != administrative[1]:
                    finding("VILLAGE_HEADER_INTERNAL_CONFLICT", cell=location, collective=collective[1] + "村", administrative=administrative[1] + "村")
            if formula and re.search(r"(?:^=|[+(,])\s*\d+(?:\.\d+)?\s*\*\s*\$?[A-Z]+\$?\d+|\$?[A-Z]+\$?\d+\s*\*\s*\d", formula, re.I):
                finding("HARDCODED_MULTIPLIER", cell=location, formula=formula)
        totals = defaultdict(list)
        total_rows = set()
        for (r, c), item in sheet["cells"].items():
            if isinstance(item["value"], str) and re.fullmatch(r"\s*(?:合\s*计|总\s*计|小\s*计)\s*[:：]?\s*", item["value"]):
                total_rows.add(r)
                row_values = [v for (rr, cc), v in sheet["cells"].items() if rr == r and cc != c]
                if not any(v["formula"] or number(v["value"]) is not None for v in row_values):
                    finding("EMPTY_TOTAL_ROW", row=r)
        for (r, c), item in sheet["cells"].items():
            formula = item["formula"]
            if not formula:
                continue
            for match in re.finditer(r"SUM\(\s*\$?([A-Z]*)\$?(\d+)\s*:\s*\$?([A-Z]*)\$?(\d+)\s*\)", formula, re.I):
                if r in total_rows or int(match[4]) < r:
                    totals[r].append({"cell": f"{get_column_letter(c)}{r}", "formula": formula, "start_row": int(match[2]), "end_row": int(match[4])})
        for r, formulas in totals.items():
            spans = Counter((x["start_row"], x["end_row"]) for x in formulas)
            if len(spans) > 1:
                finding("FORMULA_RANGE_INCONSISTENT", row=r, formulas=formulas)
            if r in total_rows and any(x["end_row"] >= r for x in formulas):
                finding("TOTAL_FORMULA_SELF_REFERENCE", row=r, formulas=formulas)
            # Formula ends above the preceding numeric detail row.
            for formula in formulas:
                col = re.match(r"[A-Z]+", formula["cell"])[0]
                from openpyxl.utils import column_index_from_string
                c = column_index_from_string(col)
                missing = [rr for rr in range(formula["end_row"] + 1, r) if rr not in total_rows and number(cells.get((rr, c), {}).get("value")) is not None]
                if missing:
                    finding("FORMULA_RANGE_OMITS_DATA", **formula, omitted_rows=missing)
        metrics, records = {}, {k: [] for k in ("parcel", "name", "identity", "phone")}
        # The final total closes the table. Signature/date footer merges can
        # extend into identity/phone columns but are not payment records.
        data_end = max(total_rows) - 1 if total_rows else sheet["rows"]
        for c, header in headers.items():
            numeric, hidden = Decimal(0), Decimal(0)
            unknown, hidden_unknown = [], []
            counted = set()
            entries = 0
            for r in range(header["header_end"] + 1, data_end + 1):
                if r in total_rows:
                    continue
                item = cells.get((r, c), {})
                anchor = item.get("anchor")
                if anchor in counted:
                    continue
                counted.add(anchor)
                value = item.get("value")
                cell = f"{get_column_letter(c)}{r}"
                for kind in header["kinds"]:
                    if kind in records and value is not None and str(value).strip():
                        text = serial(value)
                        record = {"cell": cell, "value": text, "hidden": r in sheet["hidden_rows"]}
                        if kind == "identity":
                            candidates = re.findall(r"(?<!\d)\d{17}[\dXx](?!\d)", text)
                            record["identities"] = [{"value": token.upper(), "checksum_valid": valid_identity(token)} for token in candidates]
                            record["length"] = len(text)
                            record["checksum_valid"] = bool(candidates) and all(valid_identity(token) for token in candidates)
                            record["numeric_precision_risk"] = isinstance(value, (float, int)) and len(text) > 15
                            if not record["checksum_valid"] or record["numeric_precision_risk"]:
                                finding("IDENTITY_INVALID_OR_PRECISION_LOST", **record)
                        if kind == "phone":
                            record["valid"] = bool(re.fullmatch(r"1[3-9]\d{9}", text))
                            if not record["valid"]:
                                finding("PHONE_INVALID", **record)
                        records[kind].append(record)
                if not any(k in header["kinds"] for k in ("area", "amount")):
                    continue
                n = number(value)
                if n is not None:
                    entries += 1
                    numeric += n
                    if r in sheet["hidden_rows"]:
                        hidden += n
                elif item.get("formula") and value is None:
                    unknown.append(cell)
                    if r in sheet["hidden_rows"]:
                        hidden_unknown.append(cell)
            if any(k in header["kinds"] for k in ("area", "amount")):
                scale = Decimal(10000) if "amount" in header["kinds"] and "万元" in header["label"] else Decimal(1)
                metrics[header["column"]] = {**header, "known_sum": str(numeric), "hidden_known_sum": str(hidden), "numeric_cells": entries,
                    "unknown_formula_cells": unknown, "hidden_unknown_formula_cells": hidden_unknown,
                    "sum_complete": not unknown, "hidden_sum_complete": not hidden_unknown,
                    "unit": "万元" if scale == 10000 else ("元" if "amount" in header["kinds"] else ("亩" if "亩" in header["label"] else "原表单位")),
                    "known_yuan": str(numeric * scale) if "amount" in header["kinds"] else None,
                    "hidden_known_yuan": str(hidden * scale) if "amount" in header["kinds"] else None}
        if sheet["hidden_rows"]:
            finding("HIDDEN_ROWS", rows=sheet["hidden_rows"], metrics=metrics)
        if sheet["filter"].get("ref") or sheet["filter"].get("present"):
            finding("AUTO_FILTER", **sheet["filter"])
        result["sheets"].append({"sheet": sheet["name"], "rows": sheet["rows"], "columns": sheet["cols"], "state": sheet["state"],
            "merged_ranges": sheet["merges"], "metadata": metadata, "hidden_rows": sheet["hidden_rows"], "filter": sheet["filter"],
            "metrics": metrics, "records": records, "record_counts": {k: {"occurrences": len(v), "unique": len({x["value"] for x in v})} for k, v in records.items()}, "findings": findings})
        result["findings"].extend(findings)
    return result


def image_facts(pix, dark_threshold=200):
    img = Image.frombytes("L", (pix.width, pix.height), pix.samples)
    histogram = img.histogram()
    darkness = sum(histogram[:dark_threshold]) / (pix.width * pix.height)
    thumbnail = img.resize((128, 128), Image.Resampling.LANCZOS)
    diff = img.resize((17, 16), Image.Resampling.LANCZOS)
    bits = 0
    for y in range(16):
        for x in range(16):
            bits = (bits << 1) | int(diff.getpixel((x, y)) > diff.getpixel((x + 1, y)))
    return {"ink_ratio": darkness, "exact_hash": hashlib.sha256(struct.pack("<II", pix.width, pix.height) + pix.samples).hexdigest(), "dhash": f"{bits:064x}"}, thumbnail


def duplicate_match(facts, thumbnail, seen, current_file=None):
    for prior in seen:
        if facts["exact_hash"] == prior["exact_hash"]:
            return prior, "exact_pixels"
    ordered = sorted(seen, key=lambda p: p["file"] != current_file)
    for prior in ordered:
        distance = (int(facts["dhash"], 16) ^ int(prior["dhash"], 16)).bit_count()
        # Similar hashes are candidates only: require near-identical small raster.
        # Uncertain matches are rendered and reported, never silently removed.
        if distance <= 16 and abs(facts["ink_ratio"] - prior["ink_ratio"]) <= 0.002:
            diff = ImageStat.Stat(ImageChops.difference(thumbnail, prior["thumbnail"])).mean[0]
            ink_mean = min(255 - ImageStat.Stat(thumbnail).mean[0], 255 - ImageStat.Stat(prior["thumbnail"]).mean[0])
            if diff <= 2.2 and ink_mean > 0 and diff / ink_mean <= 0.13:
                return prior, "similar_candidate"
    return None, None


def extract_identifiers(text, page_id):
    # Join whitespace inside digit runs (OCR may place a space at a middle digit).
    text = re.sub(r"(?<=\d)[ \t]+(?=\d)", "", text)
    found = []
    for match in re.finditer(r"(?<!\d)(\d{17}[\dXx]|\d{15,20}|1[3-9]\d{9})(?![\dXx])", text):
        value = match[0].upper()
        context = text[max(0, match.start() - 40): min(len(text), match.end() + 20)]
        if len(value) == 11:
            kind = "phone"
        elif re.search(r"身份证|身份号码|公民身份", context) or value.endswith("X"):
            kind = "identity"
        elif re.search(r"账号|帐号|账户|卡号|银行", context):
            kind = "bank_account"
        else:
            kind = "long_number_unclassified"
        found.append({"kind": kind, "value": value, "length": len(value), "page_id": page_id,
            "checksum_valid": valid_identity(value) if kind == "identity" else None,
            "context": context})
    return found


def identifier_conflicts(records):
    """Only near-matching numbers are candidates; different payees are not errors."""
    conflicts, compared = [], set()
    for i, a in enumerate(records):
        if a["kind"] == "long_number_unclassified":
            continue
        for b in records[i + 1:]:
            if a["kind"] != b["kind"] or a["page_id"] == b["page_id"] or a["value"] == b["value"]:
                continue
            x, y = a["value"], b["value"]
            positions = [n + 1 for n, (left, right) in enumerate(zip(x, y)) if left != right]
            # One-character insertion/deletion, or up to two changed digits.
            if len(x) == len(y):
                near = len(positions) <= 2
            elif abs(len(x) - len(y)) == 1:
                short, long = sorted((x, y), key=len)
                near = any(short == long[:n] + long[n + 1:] for n in range(len(long)))
            else:
                near = False
            key = (a["kind"], *sorted((x, y)), *sorted((a["page_id"], b["page_id"])))
            if near and key not in compared:
                compared.add(key)
                conflicts.append({"code": "IDENTIFIER_LENGTH_CONFLICT" if len(x) != len(y) else "IDENTIFIER_DIGIT_CONFLICT",
                    "kind": a["kind"], "left": a, "right": b, "different_positions": positions,
                    "requires_same_owner_verification": True})
    return conflicts


def ocr_text(path, timeout, command="img2excel"):
    executable = shutil.which(command)
    if not executable:
        return {"status": "unavailable", "text": ""}
    try:
        process = subprocess.Popen([executable, str(path), "--text"], stdout=subprocess.PIPE, stderr=subprocess.PIPE,
            encoding="utf-8", errors="replace", creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        try:
            stdout, _ = process.communicate(timeout=timeout)
        except subprocess.TimeoutExpired:
            # Kill the owned .cmd launcher and Python child together on Windows.
            # Killing just cmd.exe would leave the OCR HTTP request alive.
            if os.name == "nt":
                subprocess.run(["taskkill", "/PID", str(process.pid), "/T", "/F"], capture_output=True, timeout=5,
                    creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
            else:
                process.kill()
            process.communicate(timeout=5)
            return {"status": "timeout", "text": ""}
        if process.returncode:
            return {"status": "failed", "text": "", "returncode": process.returncode}
        lines = []
        for line in stdout.splitlines():
            match = re.match(r"\s*\d\.\d+\s+(.+)", line)
            if match:
                lines.append(re.sub(r"\s*\[.*?\]\s*$", "", match[1]))
        return {"status": "ok" if lines else "no_text", "text": "\n".join(lines)}
    except subprocess.TimeoutExpired:
        return {"status": "timeout", "text": ""}
    except OSError:
        return {"status": "failed", "text": ""}


MAX_RENDER_PIXELS = 25_000_000


def effective_render_dpi(width_pt: float, height_pt: float, dpi: int) -> tuple[int, bool]:
    """按页面物理尺寸与像素上限折算实际渲染 DPI。

    大幅面图件（A0/A1、长图、全景扫描）按 144dpi 会超过 25MP，以前直接抛错
    中断整批预检。这里按比例下调该页 DPI 到上限以内，并回报是否降档。
    """
    if width_pt <= 0 or height_pt <= 0:
        return dpi, False
    if width_pt * height_pt * (dpi / 72) ** 2 <= MAX_RENDER_PIXELS:
        return dpi, False
    scale = math.sqrt(MAX_RENDER_PIXELS / (width_pt * height_pt))
    effective = max(1, min(int(math.floor(72 * scale)), dpi))
    return effective, effective != dpi


def inspect_pdfs(paths, source_root, output, dpi, blank_ratio, ocr=False, ocr_timeout=45, ocr_total_timeout=300):
    documents, all_pages, seen, identifiers = [], [], [], []
    ocr_started = time.monotonic()
    for doc_index, path in enumerate(paths, 1):
        relative = path.relative_to(source_root).as_posix()
        with pymupdf.open(path) as doc:
            if doc.needs_pass:
                raise ValueError(f"Encrypted PDF: {relative}")
            pages = []
            for n, page in enumerate(doc, 1):
                page_id = f"doc-{doc_index:03d}-p-{n:04d}"
                page_dpi, dpi_clamped = effective_render_dpi(page.rect.width, page.rect.height, dpi)
                pix = page.get_pixmap(dpi=72, colorspace=pymupdf.csGRAY, alpha=False)
                facts, thumbnail = image_facts(pix)
                text = page.get_text()
                blank = facts["ink_ratio"] < blank_ratio and not text.strip()
                prior, method = duplicate_match(facts, thumbnail, seen, relative) if not blank else (None, None)
                duplicate = None
                if prior:
                    duplicate = {"page_id": prior["page_id"], "file": prior["file"], "physical_page": prior["physical_page"],
                        "scope": "within_document" if prior["file"] == relative else "cross_document", "method": method}
                row = {"page_id": page_id, "file": relative, "physical_page": n, "width_pt": page.rect.width, "height_pt": page.rect.height,
                    **facts, "blank_candidate": blank, "duplicate": duplicate, "render": None, "text_layer": bool(text.strip()), "ocr_status": "not_requested",
                    "effective_dpi": page_dpi, "dpi_clamped": dpi_clamped}
                # Suppress only exact cross-document repeats. Retain all within-document
                # repeats and near matches so stamps/handwriting remain reviewable.
                suppress = duplicate and duplicate["scope"] == "cross_document" and method == "exact_pixels"
                if not blank and not suppress:
                    destination = output / "pages" / f"{page_id}.png"
                    page.get_pixmap(dpi=page_dpi, colorspace=pymupdf.csRGB, alpha=False).save(destination)
                    row["render"] = destination.relative_to(output).as_posix()
                if not blank:
                    seen.append({**facts, "thumbnail": thumbnail, "page_id": page_id, "file": relative, "physical_page": n})
                if ocr and not blank and re.search(OCR_DOCUMENTS, relative + " " + text, re.I):
                    if not text.strip() and row["render"]:
                        remaining = ocr_total_timeout - (time.monotonic() - ocr_started)
                        if remaining <= 0:
                            row["ocr_status"] = "total_timeout"
                        else:
                            extracted = ocr_text(output / row["render"], min(ocr_timeout, remaining))
                            text, row["ocr_status"] = extracted["text"], extracted["status"]
                    elif text.strip():
                        row["ocr_status"] = "pdf_text_layer"
                    elif suppress:
                        row["ocr_status"] = "duplicate_uses_source"
                    identifiers.extend(extract_identifiers(text, page_id))
                pages.append(row)
                all_pages.append(row)
            documents.append({"file": relative, "physical_pages": len(doc), "pages": pages})
    return documents, all_pages, identifiers


def markdown(report):
    summary = report["summary"]
    lines = ["# 审前确定性预检", "", f"状态：{report['status']}；耗时 {report['elapsed_seconds']:.2f} 秒。",
        "仅供定位和回源；空白、相似页及跨页号码冲突需核原图和同一对象。已渲染不等于已审。", "",
        f"电子表 {summary['excel_files']} 本；PDF {summary['pdf_files']} 本 / {summary['physical_pages']} 物理页；",
        f"空白候选 {summary['blank_pages']} 页；文内重复 {summary['within_document_duplicates']} 页；跨文档重复 {summary['cross_document_duplicates']} 页；PNG {summary['rendered_pages']} 页。", "",
        "## 电子表", ""]
    for workbook in report["excel"]:
        lines.append(f"### {workbook['file']}")
        for sheet in workbook["sheets"]:
            lines.append(f"- {sheet['sheet']}：{sheet['rows']} 行；隐藏行 {sheet['hidden_rows']}；筛选 {sheet['filter']}；字段统计 {sheet['record_counts']}")
            for metric in sheet["metrics"].values():
                lines.append(f"  - {metric['column']} {metric['label']}：已知合计 {metric['known_sum']} {metric['unit']}；隐藏行 {metric['hidden_known_sum']} {metric['unit']}" + (f"（{metric['hidden_known_yuan']} 元）" if metric['hidden_known_yuan'] is not None else "") + ("；含未缓存公式，合计未完成" if not metric['sum_complete'] else ""))
        for finding in workbook["findings"]:
            detail = {k: v for k, v in finding.items() if k not in {"code", "sheet", "metrics"}}
            lines.append(f"- **{finding['code']}** {finding['sheet']}：{json.dumps(detail, ensure_ascii=False)}")
        if workbook["formula_unread"]:
            lines.append(f"- 旧格式公式未解析：{len(workbook['formula_unread'])} 处，须回源。")
        lines.append("")
    lines += ["## PDF 页码索引", "", "每轮并行读取 4–8 张 PNG；重复页回看代表页并核原件映射。", "", "| 页ID | 文件 / 物理页 | 标记 | PNG / 代表页 |", "|---|---|---|---|"]
    for page in report["pages"]:
        duplicate = page["duplicate"]
        flag = "空白候选" if page["blank_candidate"] else (duplicate["scope"] + ":" + duplicate["method"] if duplicate else "内容页")
        render = f"[{page['render']}]({page['render']})" if page["render"] else (duplicate["page_id"] if duplicate else "—")
        filename = page["file"].replace("|", "\\|")
        lines.append(f"| {page['page_id']} | {filename} P{page['physical_page']} | {flag} | {render} |")
    lines += ["", "## 号码核对", ""]
    for finding in report["identifier_findings"]:
        lines.append("- <span style=\"color:red\">" + json.dumps(finding, ensure_ascii=False) + "</span>")
    lines += [f"- 号码记录 {len(report['identifiers'])} 条；OCR 状态 {summary['ocr_status_counts']}。未分类长号保留在 JSON，不能自动认作银行账号。", "", "## 未完成 / 错误", ""]
    lines.extend("- " + json.dumps(error, ensure_ascii=False) for error in report["errors"])
    return "\n".join(lines) + "\n"


def run(source, output, work_dir=None, *, dpi=144, blank_ratio=0.001, ocr=False, ocr_timeout=45, ocr_total_timeout=300):
    started = time.monotonic()
    source, output = Path(source).resolve(), Path(output).resolve()
    if not source.exists() or not disjoint(source, output):
        raise ValueError("Input must exist; output must be disjoint from input")
    if output.exists():
        raise FileExistsError("Output exists; use a new directory")
    if not 72 <= dpi <= 200 or not 0 <= blank_ratio <= 0.02 or min(ocr_timeout, ocr_total_timeout) <= 0:
        raise ValueError("Invalid render / blank / timeout settings")
    zip_hash = digest(source) if source.is_file() else None
    if source.is_file():
        if source.suffix.lower() != ".zip" or work_dir is None:
            raise ValueError("Zip input requires --work-dir")
        work_dir = Path(work_dir).resolve()
        if not disjoint(source, work_dir) or not disjoint(output, work_dir):
            raise ValueError("Extraction directory must be disjoint from source and output")
        root = safe_extract(source, work_dir)
    else:
        root = source
    files = sorted(p for p in root.rglob("*") if p.is_file())
    if any(p.is_symlink() or not p.resolve().is_relative_to(root) for p in files):
        raise ValueError("Input symlinks escaping the batch are refused")
    inventory_started = stage_timings.begin()
    inventory = [{"file": p.relative_to(root).as_posix(), "bytes": p.stat().st_size, "sha256": digest(p)} for p in files]
    stage_timings.end("inventory", inventory_started)
    output.mkdir(parents=True)
    (output / "pages").mkdir()
    excel, errors = [], []
    pdf_paths = []
    excel_started = stage_timings.begin()
    for path in files:
        relative = path.relative_to(root).as_posix()
        if path.suffix.lower() in (".xlsx", ".xls", ".xlsm"):
            try:
                excel.append(inspect_excel(path, relative))
            except Exception as exc:
                errors.append({"file": relative, "stage": "excel", "error_type": type(exc).__name__, "message": str(exc)})
        elif path.suffix.lower() == ".pdf":
            pdf_paths.append(path)
    stage_timings.end("inspect_excel", excel_started)
    # Isolate unreadable PDFs so one bad carrier does not hide the remaining batch.
    readable = []
    pdf_gate_started = stage_timings.begin()
    for path in pdf_paths:
        try:
            with pymupdf.open(path) as doc:
                if doc.needs_pass:
                    raise ValueError("Encrypted PDF")
            readable.append(path)
        except Exception as exc:
            errors.append({"file": path.relative_to(root).as_posix(), "stage": "pdf", "error_type": type(exc).__name__})
    stage_timings.end("pdf_gate", pdf_gate_started)
    pdf_started = stage_timings.begin()
    documents, pages, identifiers = inspect_pdfs(readable, root, output, dpi, blank_ratio, ocr, ocr_timeout, ocr_total_timeout)
    stage_timings.end("inspect_pdf", pdf_started)
    changed_started = stage_timings.begin()
    changed = [entry["file"] for path, entry in zip(files, inventory) if digest(path) != entry["sha256"]]
    stage_timings.end("integrity", changed_started)
    if zip_hash and digest(source) != zip_hash:
        changed.append(source.name)
    if changed:
        errors.append({"stage": "source_integrity", "changed": changed})
    conflicts = identifier_conflicts(identifiers)
    conflicts.extend({"code": "OCR_IDENTITY_CHECKSUM_INVALID", **record} for record in identifiers if record["kind"] == "identity" and not record["checksum_valid"])
    report = {"schema_version": SCHEMA_VERSION, "status": "incomplete" if errors else "complete_preflight", "source": str(source),
        "source_sha256": zip_hash, "source_unchanged": not changed, "parameters": {"dpi": dpi, "blank_ratio": blank_ratio, "ocr": ocr},
        "inventory": inventory, "excel": excel, "pdf": documents, "pages": pages, "identifiers": identifiers, "identifier_findings": conflicts, "errors": errors,
        "elapsed_seconds": round(time.monotonic() - started, 3),
        "summary": {"excel_files": len(excel), "excel_unread": sum(e["stage"] == "excel" for e in errors), "pdf_files": len(documents),
            "physical_pages": len(pages), "blank_pages": sum(p["blank_candidate"] for p in pages),
            "within_document_duplicates": sum(bool(p["duplicate"] and p["duplicate"]["scope"] == "within_document") for p in pages),
            "cross_document_duplicates": sum(bool(p["duplicate"] and p["duplicate"]["scope"] == "cross_document") for p in pages),
            "rendered_pages": sum(p["render"] is not None for p in pages), "excel_findings": sum(len(w["findings"]) for w in excel),
            "identifier_conflicts": len(conflicts), "ocr_status_counts": dict(Counter(p["ocr_status"] for p in pages))}}
    (output / "preflight_report.json").write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    (output / "preflight_report.md").write_text(markdown(report), encoding="utf-8")
    return report


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path)
    parser.add_argument("--out", "--output", dest="out", type=Path, required=True)
    parser.add_argument("--work-dir", type=Path, help="New extraction directory for read-only zip input")
    parser.add_argument("--dpi", type=int, default=144)
    parser.add_argument("--blank-ratio", type=float, default=0.001, help="Ink fraction below which a textless page is a blank candidate")
    parser.add_argument("--ocr", action="store_true", help="Use PDF text or installed img2excel --text for relevant content pages")
    parser.add_argument("--ocr-timeout", type=float, default=45)
    parser.add_argument("--ocr-total-timeout", type=float, default=300)
    args = parser.parse_args()
    try:
        report = run(args.input, args.out, args.work_dir, dpi=args.dpi, blank_ratio=args.blank_ratio,
            ocr=args.ocr, ocr_timeout=args.ocr_timeout, ocr_total_timeout=args.ocr_total_timeout)
        print(json.dumps({"status": report["status"], "elapsed_seconds": report["elapsed_seconds"], **report["summary"]}, ensure_ascii=False))
        return 2 if report["errors"] else 0
    except (OSError, ValueError, zipfile.BadZipFile, pymupdf.FileDataError) as exc:
        print(f"Preflight failed: {exc}")
        return 1
    finally:
        stage_timings.flush()


if __name__ == "__main__":
    raise SystemExit(main())
