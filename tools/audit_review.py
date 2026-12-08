"""Evidence contracts and conservative gates between model review and deterministic output."""
from __future__ import annotations

import csv
import hashlib
import json
from decimal import Decimal, InvalidOperation
from pathlib import Path
import re


ROOT = Path(__file__).resolve().parents[1]
ALWAYS_INTERNAL = {'id_expiry', 'blank_sign_date', 'minor_typo', 'raw_form_8party',
                   '8party_cmd_company', 'uppercase_amount_blank', 'no_bank_branch',
                   'protocol_number_blank', 'raw_form_blank_price'}


def obj(properties):
    return {'type': 'object', 'properties': properties, 'required': list(properties),
            'additionalProperties': False}


def arr(items):
    return {'type': 'array', 'items': items}


def enum(*values):
    return {'type': 'string', 'enum': list(values)}


STRING = {'type': 'string'}
INTEGER = {'type': 'integer'}
EVIDENCE = obj({'file': STRING, 'page': {'type': ['integer', 'null']},
                'sheet': {'type': ['string', 'null']}, 'cell': {'type': ['string', 'null']}, 'quote': STRING})
FINDING = obj({'id': STRING, 'text': STRING, 'object_id': STRING,
               'kind': enum('difference', 'missing', 'policy', 'other'), 'evidence': arr(EVIDENCE)})
GEMINI_SCHEMA = obj({'batch': STRING, 'findings': arr(FINDING), 'unreviewed': arr(STRING)})
REVIEW_SCHEMA = obj({
    'batch': STRING,
    'input_sha256': STRING,
    'decisions': arr(obj({'candidate_id': STRING, 'verdict': enum('keep', 'internal', 'reject', 'pending'),
                          'reason': STRING, 'text': STRING, 'policy_rule': {'type': ['string', 'null']},
                          'evidence': arr(EVIDENCE)})),
    'additional_findings': arr(FINDING),
    'file_checks': arr(obj({'file': STRING, 'status': enum('reviewed', 'blocked', 'na'), 'reason': STRING})),
    'page_checks': arr(obj({'file': STRING, 'page': INTEGER, 'status': enum('reviewed', 'blocked'), 'reason': STRING})),
    'object_checks': arr(obj({'object_id': STRING, 'check_id': STRING, 'status': enum('pass', 'finding', 'blocked', 'na'),
                             'reason': STRING, 'evidence': arr(EVIDENCE)})),
    'amount_status': enum('confirmed', 'pending'),
    'amount_updates': arr(obj({'row_index': INTEGER, 'object_id': STRING, 'column': STRING, 'before': STRING, 'after': STRING,
                              'reason': STRING, 'kind': enum('unit_price', 'density_cap', 'other'),
                              'requires_confirmation': {'type': 'boolean'}, 'evidence': arr(EVIDENCE)})),
    'checklist_updates': arr(obj({'row': INTEGER, 'medium': enum('electronic', 'scan'),
                                 'mark': enum('√', '×', '/'), 'scope': enum('whole', 'partial', 'na'),
                                 'finding_ids': arr(STRING), 'reason': STRING, 'evidence': arr(EVIDENCE)})),
    'unreviewed': arr(STRING),
})
PRINT_SCHEMA = obj({'batch': STRING, 'pages': arr(obj({'file': STRING, 'page': INTEGER, 'pdf_sha256': STRING,
                    'status': enum('pass', 'fail'), 'reason': STRING})), 'unreviewed': arr(STRING)})


def enforce_schema(value, schema, path='$'):
    kind = schema['type']
    kinds = kind if isinstance(kind, list) else [kind]
    valid = any((k == 'null' and value is None) or
                (k == 'object' and isinstance(value, dict)) or
                (k == 'array' and isinstance(value, list)) or
                (k == 'string' and isinstance(value, str)) or
                (k == 'integer' and isinstance(value, int) and not isinstance(value, bool)) or
                (k == 'boolean' and isinstance(value, bool)) for k in kinds)
    if not valid:
        raise ValueError(f'{path}: 类型不符合审核契约')
    if value is None:
        return
    if 'enum' in schema and value not in schema['enum']:
        raise ValueError(f'{path}: 非法状态')
    if isinstance(value, dict):
        if set(value) != set(schema['properties']):
            raise ValueError(f'{path}: 缺少或多出字段 {set(value) ^ set(schema["properties"])}')
        for key, item in value.items():
            enforce_schema(item, schema['properties'][key], path + '.' + key)
    if isinstance(value, list):
        for n, item in enumerate(value):
            enforce_schema(item, schema['items'], f'{path}[{n}]')


def expected_checks(table_spec, stage):
    categories = set(table_spec.get('categories', [table_spec['kind']]))
    aliases = {'land': 'land', 'crop': 'crop', 'tree': 'tree', 'pond': 'pond',
               'building': 'building', 'grave': 'grave'}
    modules = {'common'} | {aliases[c] for c in categories if c in aliases}
    if table_spec['kind'] == 'building':
        modules |= {'decoration', 'ancillary', 'facility', 'business'}
    if stage != 'INITIAL':
        modules.add('payment')
    with (ROOT / 'catalog/check_catalog.csv').open(encoding='utf-8-sig', newline='') as stream:
        checks = [row for row in csv.DictReader(stream) if row['module'] in modules and 'FULL' in row['modes']]
    objects = [{'object_id': f'row:{i}:{r.get("id", r.get("name", ""))}', 'row_index': i,
                'source_row': r} for i, r in enumerate(table_spec['rows'])]
    return {'objects': objects, 'checks': checks,
            'pairs': [[o['object_id'], c['check_id']] for o in objects for c in checks]}


class EvidenceIndex:
    def __init__(self, root, files, pdf_pages):
        self.root = Path(root).resolve()
        self.files = set(files)
        self.pdf_pages = pdf_pages

    @property
    def digest(self):
        from audit_io import sha
        return hashlib.sha256(json.dumps([[f, sha(self.root / f)] for f in sorted(self.files)],
                                         ensure_ascii=False).encode('utf-8')).hexdigest()

    def validate(self, records, *, required=True):
        if required and not records:
            raise ValueError('缺少回源记录')
        for record in records:
            enforce_schema(record, EVIDENCE)
            name = record['file']
            if name not in self.files or not (self.root / name).resolve().is_relative_to(self.root):
                raise ValueError('来源未在本批登记: ' + name)
            if not record['quote'].strip():
                raise ValueError('回源记录缺少实际读到的内容或图面描述')
            if record['page'] is not None:
                if name not in self.pdf_pages or not 1 <= record['page'] <= self.pdf_pages[name]:
                    raise ValueError('引用不是原件物理页或页码越界: ' + name)
            elif record['sheet'] is not None or record['cell'] is not None:
                if not record['sheet'] or not record['cell'] or not re.fullmatch(r'[A-Z]{1,3}[1-9][0-9]*', record['cell']):
                    raise ValueError('工作表或单元格定位不完整')
                suffix = Path(name).suffix.lower()
                if suffix in ('.xlsx', '.xlsm'):
                    from openpyxl import load_workbook
                    book = load_workbook(self.root / name, read_only=True, data_only=False)
                    try:
                        if record['sheet'] not in book.sheetnames:
                            raise ValueError('来源工作表不存在')
                        sheet = book[record['sheet']]
                        cell = sheet[record['cell']]
                        if cell.row > sheet.max_row or cell.column > sheet.max_column:
                            raise ValueError('来源单元格超出实际范围')
                    finally:
                        book.close()
                elif suffix != '.xls':
                    raise ValueError('单元格来源不是工作簿')
            elif name in self.pdf_pages:
                raise ValueError('PDF 回源须写原物理页')


def validate_candidates(data, batch, index):
    enforce_schema(data, GEMINI_SCHEMA)
    if data['batch'] != batch:
        raise ValueError('Gemini 输出批次串名')
    seen = set()
    for finding in data['findings']:
        if not finding['id'].strip() or finding['id'] in seen or not finding['text'].strip():
            raise ValueError('候选意见ID重复、为空或意见正文为空')
        seen.add(finding['id'])
        # Invalid candidates may be rejected by the independent reviewer. Retain them as
        # candidates; their invalid locations can never be used as confirmed evidence.
    return data


def internal_rule(text, profile):
    for rule in profile.get('opinion', {}).get('suppressed_findings', []):
        if rule['id'] in ALWAYS_INTERNAL and any(re.search(p, text) for p in rule.get('patterns', [])):
            return rule['id']
    return None


def verify_review(data, candidates, batch, index, expected, profile):
    enforce_schema(data, REVIEW_SCHEMA)
    if data['batch'] != batch:
        raise ValueError('复核批次串名')
    if data['input_sha256'] != index.digest:
        raise ValueError('复核结果与本批原件哈希版本不一致')
    ids = {f['id'] for f in candidates['findings']}
    decided = [d['candidate_id'] for d in data['decisions']]
    if len(decided) != len(set(decided)) or set(decided) != ids:
        raise ValueError('复核未逐条处理全部候选，或存在重复、未知ID')
    pending = list(data['unreviewed'])
    notes, retained = [], []
    rules = {r['id'] for r in profile.get('opinion', {}).get('suppressed_findings', [])}
    for decision in data['decisions']:
        if not decision['reason'].strip():
            raise ValueError('复核决定缺少理由')
        if decision['verdict'] in ('keep', 'internal', 'reject'):
            index.validate(decision['evidence'])
        if decision['verdict'] == 'pending':
            pending.append(decision['candidate_id'] + ': ' + decision['reason'])
        elif decision['verdict'] == 'keep':
            rule = internal_rule(decision['text'], profile)
            if rule:
                notes.append({**decision, 'verdict': 'internal', 'policy_rule': rule})
            else:
                if not decision['text'].strip():
                    raise ValueError('保留意见缺少定稿文字')
                retained.append({'id': decision['candidate_id'], 'text': decision['text'],
                                 'evidence': decision['evidence']})
        else:
            if decision['verdict'] == 'internal' and decision['policy_rule'] not in rules:
                raise ValueError('仅留底稿须引用本项目存在的抑制规则')
            notes.append(decision)
    for finding in data['additional_findings']:
        if not finding['id'] or finding['id'] in ids or not finding['text'].strip():
            raise ValueError('补查意见 ID 重复或正文为空')
        ids.add(finding['id'])
        index.validate(finding['evidence'])
        rule = internal_rule(finding['text'], profile)
        if rule:
            notes.append({**finding, 'verdict': 'internal', 'policy_rule': rule})
        else:
            retained.append(finding)
    file_keys = [x['file'] for x in data['file_checks']]
    if len(file_keys) != len(set(file_keys)) or set(file_keys) != index.files:
        raise ValueError('文件覆盖与本批文件清单不一致')
    for item in data['file_checks']:
        if item['status'] != 'reviewed':
            if not item['reason'].strip():
                raise ValueError('未读或不适用文件缺少理由')
            if item['status'] == 'blocked':
                pending.append('文件未核: ' + item['file'])
    page_keys = [(x['file'], x['page']) for x in data['page_checks']]
    needed_pages = {(name, n) for name, count in index.pdf_pages.items() for n in range(1, count + 1)}
    if len(page_keys) != len(set(page_keys)) or set(page_keys) != needed_pages:
        raise ValueError('原件物理页未全部复核，或出现重复、额外页码')
    for item in data['page_checks']:
        if item['status'] == 'blocked':
            pending.append(f"页未核: {item['file']} P{item['page']}")
    pairs = [(x['object_id'], x['check_id']) for x in data['object_checks']]
    if len(pairs) != len(set(pairs)) or set(pairs) != {tuple(p) for p in expected['pairs']}:
        raise ValueError('对象必查项有遗漏、重复或额外项目')
    for item in data['object_checks']:
        if not item['reason'].strip():
            raise ValueError('必查项缺少核查说明')
        if item['status'] == 'blocked':
            pending.append(item['object_id'] + '/' + item['check_id'])
        elif item['status'] != 'na':
            index.validate(item['evidence'])
    if data['amount_status'] != 'confirmed':
        pending.append('采用金额仍待核')
    for update in data['amount_updates']:
        index.validate(update['evidence'])
        if not any(e['file'].startswith('reference/') for e in update['evidence']):
            pending.append('金额调整缺本次适用依据原文: ' + update['reason'])
        if update['requires_confirmation'] or update['kind'] == 'other' or re.search('红线|图件.*(?:矛盾|分歧)|大额|争议|口径待', update['reason']):
            pending.append('金额调整需确认: ' + update['reason'])
    references = {f['id']: i for i, f in enumerate(retained, 1)}
    updates = {}
    for item in data['checklist_updates']:
        index.validate(item['evidence'], required=item['mark'] == '√')
        if not item['reason'].strip():
            raise ValueError('核查表收件判断缺少理由')
        if item['mark'] == '×' and (item['scope'] != 'whole' or not item['finding_ids']):
            raise ValueError('× 仅用于整批缺件且必须对应保留的正式意见')
        if any(f not in references for f in item['finding_ids']):
            raise ValueError('核查表引用了被删除或仅留底稿的意见')
        key = str(item['row'])
        update = updates.setdefault(key, {'reviewed_sources': {}})
        medium = item['medium']
        if medium in update:
            raise ValueError('同一核查表行及载体重复更新')
        update[medium] = item['mark']
        if any(not e['file'].startswith('source/') for e in item['evidence']):
            raise ValueError('核查表收件依据必须来自本批原件，不能以政策文件代替')
        update['reviewed_sources'][medium] = [
            {'file': e['file'].removeprefix('source/'), **({'page': e['page']} if e['page'] is not None else {})}
            for e in item['evidence']
        ] or [{'scope': 'batch'}]
        if item['mark'] == '×':
            update['opinion_ref'] = '见合规性审查意见第' + '、'.join(str(references[f]) for f in item['finding_ids']) + '条'
    findings = {'findings': [f['text'] for f in retained], 'findings_mode': 'normal' if retained else 'confirmed_empty',
                'checklist_updates': updates}
    return {'ready': not pending, 'pending': pending, 'retained': retained, 'notes': notes,
            'stage2_findings': findings, 'coverage': {'files': len(file_keys), 'pages': len(page_keys),
                                                     'object_checks': len(pairs)}}


INPUT_FIELDS = {'W': 'land_std', 'Z': 'res_std', 'AL': 'crop_area', 'AN': 'crop_std',
                'AP': 'pond_area', 'AQ': 'pond_std', 'BA': 'tree_area', 'BD': 'tree_std', 'BE': 'tree_qty'}


def apply_amount_updates(spec, updates):
    """Only numeric audit inputs; submitted fields, formulas and totals are protected."""
    import copy
    result = copy.deepcopy(spec)
    seen = set()
    for item in updates:
        if result['kind'] != 'land' or item['column'] not in INPUT_FIELDS:
            raise ValueError('该金额调整不在土地审核输入白名单；请单独核定')
        key = (item['row_index'], item['column'])
        if key in seen or not 0 <= key[0] < len(result['rows']):
            raise ValueError('金额调整行越界或重复')
        seen.add(key)
        row = result['rows'][key[0]]
        if item['object_id'] != f'row:{key[0]}:{row.get("id", row.get("name", ""))}':
            raise ValueError('金额调整对象与行号不一致')
        old = row.get('audit_overrides', {}).get(key[1], row.get(INPUT_FIELDS[key[1]]))
        try:
            before, after = Decimal(item['before']), Decimal(item['after'])
            if old is None or Decimal(str(old)) != before or not after.is_finite() or after < 0:
                raise ValueError('金额调整原值不符、未知或新值非法')
        except InvalidOperation:
            raise ValueError('金额调整必须是有效十进制数') from None
        if item['kind'] == 'unit_price' and key[1] not in {'W', 'Z', 'AN', 'AQ', 'BD'}:
            raise ValueError('单价调整列不符')
        if item['kind'] == 'density_cap' and key[1] != 'BE':
            raise ValueError('数量上限调整列不符')
        if item['kind'] == 'density_cap' and (after > before or after != after.to_integral_value()):
            raise ValueError('密度上限调整须为不大于送审数量的整数')
        row.setdefault('audit_overrides', {})[key[1]] = float(after)
    return result


def validate_print(data, batch, pdf_pages, pdf_hashes):
    enforce_schema(data, PRINT_SCHEMA)
    if data['batch'] != batch or data['unreviewed']:
        raise ValueError('打印检查串批或有未核事项')
    needed = {(f, n) for f, count in pdf_pages.items() for n in range(1, count + 1)}
    keys = [(p['file'], p['page']) for p in data['pages']]
    if len(keys) != len(set(keys)) or set(keys) != needed or not needed:
        raise ValueError('打印页未全部检查')
    if any(p['status'] != 'pass' or not p['reason'].strip() for p in data['pages']):
        raise ValueError('打印页面未通过检查')
    if any(p['pdf_sha256'] != pdf_hashes[p['file']] for p in data['pages']):
        raise ValueError('打印检查引用的是其他PDF版本')
    return data
