"""Stage-timed benchmark driver for the land-audit tool chain.

Two trees (``--baseline`` and ``--candidate``) are measured with the same
manifest, so a change can be attributed to one stage instead of one wall clock.

Comparability rules
-------------------
* **Same node set.** Node ids are collected from both trees before any timing
  starts and only the intersection is run in both.  The candidate's explicit
  ``fast`` list is reported as a separate scenario and restricted to nodes the
  baseline also has.
* **Per-node outcomes.** Every pytest run writes JUnit XML and the per-test
  outcome is recorded.  If the two trees skip different tests, the scenario is
  *not comparable*: it is marked failed and no speed-up is computed.
* **Candidate regression gate.** The candidate's full suite runs once, untimed,
  and any failure makes the whole benchmark exit non-zero.
* **Cold/warm by observation.** A PDF run is classified by its own ``cache_hit``
  value, never by the plan: the no-cache control, the cold build and the warm hit
  are timed separately and paired per sample.
* **Failures are loud.** A failed scenario keeps full detail, is excluded from
  the comparison table and makes ``main`` return non-zero.  A placeholder for an
  entry point that does not exist yet is reported as ``skipped``, never as a
  zero-duration success.

Scenarios
---------
``pdf-fit``       one PDF per ``pdf-small`` sample, ``size_policy=fit``
``pdf-large``     one PDF per ``pdf-large`` sample, split plan + parts
``pytest``        identical node id list in both trees
``pytest-fast``   identical ``fast``/``ast`` subset in both trees
``stage1``        ``run_batch.py stage1 --recalc none`` on a synthetic batch
``patch``         placeholder: needs the Wave 2 ``run_batch.py patch`` entry
``stage1-5/10``   placeholder: needs the Wave 3 ``stage1-many`` entry
"""
from __future__ import annotations

import argparse
import json
import os
import shutil
import statistics
import subprocess
import sys
import time
import uuid
from pathlib import Path
from xml.etree import ElementTree

SCENARIOS = ('patch', 'stage1-5', 'stage1-10', 'pdf-fit', 'pdf-large', 'pytest',
             'pytest-fast', 'stage1')
PLACEHOLDERS = {
    'patch': 'run_batch.py patch（Wave 2 小修快轨）尚未提供',
    'stage1-5': 'run_batch.py stage1-many（Wave 3 批量 Stage 1）尚未提供',
    'stage1-10': 'run_batch.py stage1-many（Wave 3 批量 Stage 1）尚未提供',
}
STAGE_KEYS = ('unpack', 'inspect', 'inventory', 'inspect_excel', 'pdf_gate', 'inspect_pdf',
              'extract', 'fact', 'build', 'recalc', 'checklist', 'office_start', 'export',
              'export_pdf_only', 'export_print', 'export_word', 'render', 'render_pages',
              'lint', 'lint_discover', 'lint_check', 'integrity', 'open', 'lossless',
              'validate_lossless', 'balanced', 'validate_balanced', 'validate_fit_fallback',
              'select', 'split', 'verify', 'fit_copy', 'cache_lookup', 'pdf_prepare',
              'snapshot', 'prepare', 'attachments', 'gemini', 'review', 'finalize',
              'print', 'publish', 'total')
TIMINGS_ENV = 'LAND_AUDIT_TIMINGS'


def tree_root(path):
    root = Path(path).resolve()
    if not (root / 'tools').is_dir():
        raise ValueError(f'不是工具树根目录: {root}')
    return root


def load_manifest(path):
    data = json.loads(Path(path).read_text(encoding='utf-8-sig'))
    if data.get('schema_version') != 1:
        raise ValueError('基准清单 schema_version 必须为 1')
    samples = data.get('samples', {})
    for key in ('pdf-small', 'pdf-large'):
        for record in samples.get(key, []):
            if 'synthetic' in record:
                continue
            if not (Path(path).parent / record['file']).is_file():
                raise ValueError(f'{key} 样本不存在: {record["file"]}')
    return data


def sample_path(manifest_path, record):
    return (Path(manifest_path).parent / record['file']).resolve()


def build_synthetic(record, folder):
    """Materialize a synthetic PDF fixture; business originals stay untouched.

    ``synthetic.images`` embeds seeded random JPEGs so an over-limit, multi-volume
    split can be benchmarked without any business carrier.  Text is written line by
    line up to what actually fits, then the saved file is re-opened and every page
    is required to carry the banner plus body text: a silently empty page would
    make the fixture a lie.
    """
    import io
    import random
    import pymupdf
    from PIL import Image
    spec = record['synthetic']
    pages = int(spec.get('pages', 2))
    lines = int(spec.get('lines', 400))
    folder.mkdir(parents=True, exist_ok=True)
    target = folder / (Path(record['file']).name if record.get('file') else f'synthetic-{pages}p.pdf')
    if target.is_file():
        return target
    images = int(spec.get('images', 0))
    side = int(spec.get('size', 800))
    generator = random.Random(int(spec.get('seed', 1731)))
    top, bottom, line_height = 80.0, 790.0, 12.0
    capacity = max(1, int((bottom - top) // line_height))
    per_page = max(1, min(capacity, -(-max(lines, 1) // max(pages, 1))))
    with pymupdf.open() as document:
        for index in range(pages):
            page = document.new_page()
            page.insert_text((40, 60), 'SYNTHETIC BENCH FIXTURE — NOT A BUSINESS DOCUMENT')
            for n in range(per_page):
                y = top + n * line_height
                page.insert_text((40, y), f'Synthetic line {index * per_page + n} '
                                           'of benchmark fixture text.', fontsize=9)
            for n in range(images):
                image = Image.frombytes('RGB', (side, side), generator.randbytes(side * side * 3))
                stream = io.BytesIO()
                image.save(stream, format='JPEG', quality=90)
                image_top = 120 + n * 220
                page.insert_image(pymupdf.Rect(40, image_top, 320, image_top + 200),
                                  stream=stream.getvalue())
        document.save(target, deflate=not spec.get('uncompressed', False))
    if target.stat().st_size == 0:
        raise ValueError('合成样本写入为空文件')
    with pymupdf.open(target) as check:
        if len(check) != pages:
            raise ValueError('合成样本页数不符')
        for page in check:
            text = page.get_text()
            if 'SYNTHETIC BENCH FIXTURE' not in text or len(text.splitlines()) < 2:
                raise ValueError('合成样本存在无正文页')
    return target


def _environment(timings_path=None, test_dir=None):
    env = {**os.environ, 'PYTHONDONTWRITEBYTECODE': '1'}
    if timings_path is None:
        env.pop(TIMINGS_ENV, None)
    else:
        env[TIMINGS_ENV] = str(timings_path)
    if test_dir is not None:
        Path(test_dir).mkdir(parents=True, exist_ok=True)
        env['LAND_AUDIT_TEST_DIR'] = str(test_dir)
    return env


def read_timings(path):
    if path is None or not Path(path).is_file():
        return {}
    try:
        data = json.loads(Path(path).read_text(encoding='utf-8'))
    except (OSError, ValueError):
        return {}
    return data if isinstance(data, dict) else {}


def probe_size_policy(root):
    """One untimed probe: does this tree's pdf_prepare know ``--size-policy``?"""
    result = subprocess.run([sys.executable, '-B', str(root / 'tools/pdf_prepare.py'), '--help'],
                            capture_output=True, text=True, cwd=str(root), env=_environment())
    return result.returncode == 0 and '--size-policy' in result.stdout


def timed_pdf(root, sample, work, *, size_policy, max_bytes, cache_dir=None,
              verification='auto', extended=True, timings_path=None):
    """Run pdf_prepare in the target tree; the capability probe already happened."""
    command = [sys.executable, '-B', str(root / 'tools/pdf_prepare.py'), str(sample),
               '--out', str(work), '--mode', 'lossless', '--max-bytes', str(max_bytes)]
    if extended:
        command += ['--size-policy', size_policy, '--verification', verification]
        if cache_dir:
            command += ['--cache-dir', str(cache_dir)]
    started = time.perf_counter()
    result = subprocess.run(command, capture_output=True, text=True, cwd=str(root),
                            env=_environment(timings_path))
    elapsed = time.perf_counter() - started
    if result.returncode != 0:
        raise RuntimeError(f'pdf_prepare 失败({result.returncode}): {result.stderr.strip()[-400:]}')
    report = json.loads((work / 'manifest.json').read_text(encoding='utf-8'))
    timings = dict(report.get('timings') or {})
    timings.update({k: v for k, v in read_timings(timings_path).items() if k in STAGE_KEYS})
    return {'seconds': round(elapsed, 4), 'report': report, 'timings': timings}


def _split_parameter_suffix(text):
    """Split ``<node head>[...]`` so bracket contents are never rewritten.

    A pytest parameter id may itself contain ``::`` or Windows separators; only
    the part before the first ``[`` is a path/class name and may be normalised.
    """
    index = text.find('[')
    if index < 0:
        return text, ''
    return text[:index], text[index:]


def collect_nodes(root, *, marker=None, timeout=300, test_dir=None):
    """Collected node ids, optionally restricted to one marker."""
    command = [sys.executable, '-B', '-m', 'pytest', '-p', 'no:cacheprovider',
               '--collect-only', '-q', 'tools/tests']
    if marker:
        command += ['-m', marker]
    result = subprocess.run(command, capture_output=True, text=True, cwd=str(root),
                            timeout=timeout, env=_environment(test_dir=test_dir))
    if result.returncode not in (0, 5):
        raise RuntimeError(f'收集用例失败({result.returncode}): {result.stderr.strip()[-400:]}')
    nodes = []
    for line in result.stdout.splitlines():
        line = line.strip()
        if '::' in line and not line.startswith(('<', '=')):
            head, suffix = _split_parameter_suffix(line)
            # Only the path/class head is normalised; parameter text stays verbatim.
            nodes.append(head.replace('\\', '/') + suffix)
    return sorted(set(nodes))


def node_to_junit_key(node):
    """Map a pytest node id to the JUnit ``classname::name`` pair pytest writes.

    ``tools/tests/a.py::Cls::test_x`` becomes ``tools.tests.a.Cls::test_x`` and a
    module-level ``tools/tests/a.py::test_y`` becomes ``tools.tests.a::test_y``.
    Parametrized ids (``test_y[a-b]``) keep their bracket suffix in ``name``,
    which is exactly what pytest puts in the XML; anything inside ``[...]`` —
    including ``::`` or backslashes — is preserved untouched.
    """
    text = str(node)
    head, suffix = _split_parameter_suffix(text)
    if '::' not in head:
        raise ValueError(f'不是 pytest 用例节点: {node}')
    path, *rest = head.split('::')
    module = path[:-3] if path.endswith('.py') else path
    module = module.replace('\\', '/').replace('/', '.')
    name, owners = rest[-1], rest[:-1]
    classname = '.'.join([module, *owners]) if module else '.'.join(owners)
    return f'{classname}::{name}{suffix}'


def parse_junit(path):
    """Per-test outcomes from JUnit XML, keyed by ``classname::name``.

    The key is tree-independent, so the same test compares directly across trees
    even though the absolute file paths differ.  A missing or malformed report is
    a hard error: silently returning an empty mapping would let an exit code stand
    in for per-node evidence.
    """
    outcomes = {}
    try:
        root = ElementTree.parse(path).getroot()
        for case in root.iter('testcase'):
            identity = f"{case.get('classname') or ''}::{case.get('name') or ''}"
            children = {child.tag for child in case}
            if 'skipped' in children:
                outcomes[identity] = 'skipped'
            elif 'failure' in children:
                outcomes[identity] = 'failed'
            elif 'error' in children:
                outcomes[identity] = 'error'
            else:
                outcomes[identity] = 'passed'
    except (ElementTree.ParseError, OSError, ValueError, LookupError) as exc:
        # LookupError covers an unknown XML encoding declaration; it must become
        # the same loud failure, not escape as an uncaught exception.
        raise RuntimeError(f'解析 JUnit 失败: {exc}') from exc
    return outcomes


def run_pytest_nodes(root, nodes, *, timeout=1800, timings_path=None, test_dir=None,
                     report_dir=None):
    """Run an explicit node list; return wall time plus per-test outcomes.

    The JUnit report must cover exactly the requested nodes: a missing node means
    the run did not execute what was asked, and an unexpected node means the node
    set drifted, so both are reported for the caller to fail the round.
    """
    if not nodes:
        raise ValueError('没有可运行的用例节点')
    report_dir = Path(report_dir or (Path(timings_path).parent if timings_path else Path.cwd()))
    report_dir.mkdir(parents=True, exist_ok=True)
    junit = report_dir / f'junit-{uuid.uuid4().hex}.xml'
    command = [sys.executable, '-B', '-m', 'pytest', '-p', 'no:cacheprovider', '-q',
               f'--junitxml={junit}', *nodes]
    started = time.perf_counter()
    result = subprocess.run(command, capture_output=True, text=True, cwd=str(root),
                            timeout=timeout, env=_environment(timings_path, test_dir=test_dir))
    elapsed = time.perf_counter() - started
    lines = result.stdout.strip().splitlines()
    tail = [line for line in lines if line.strip()][-1:]
    outcomes = parse_junit(junit) if junit.is_file() else {}
    expected = {node_to_junit_key(node) for node in nodes}
    actual = set(outcomes)
    skipped = sorted(name for name, value in outcomes.items() if value == 'skipped')
    failed = sorted(name for name, value in outcomes.items() if value in ('failed', 'error'))
    return {'seconds': round(elapsed, 4), 'exit': result.returncode,
            'summary': tail[0] if tail else '',
            'node_count': len(nodes), 'outcomes': outcomes,
            'missing_nodes': sorted(expected - actual),
            'unexpected_nodes': sorted(actual - expected),
            'skipped_nodes': skipped, 'failed_nodes': failed,
            'stdout_tail': lines[-12:], 'stderr_tail': result.stderr.strip().splitlines()[-8:]}


def _median(values):
    return round(statistics.median(values), 4) if values else None


def sample_id(record, max_bytes, index, key):
    """Stable sample identity: explicit id, else ``<file>@<max_bytes>``.

    Two manifest entries may point at the same file with different limits; the
    limit is part of the identity so their timings never blur into one metric.
    """
    explicit = record.get('id')
    if explicit:
        return str(explicit)
    file = record.get('file')
    if file:
        return f'{file}@{max_bytes}'
    return f'{key}-{index:02d}@{max_bytes}'


def scenario_pdf(root, manifest_path, manifest, work_root, scenario, repeat, *, extended):
    """Cold/warm are decided by each run's own ``cache_hit``, never by plan."""
    key = 'pdf-small' if scenario == 'pdf-fit' else 'pdf-large'
    samples = manifest.get('samples', {}).get(key, [])
    if not samples:
        return {'status': 'skipped', 'reason': f'清单未提供 {key} 样本'}
    size_policy = 'fit' if scenario == 'pdf-fit' else manifest.get('pdf_large_policy', 'fit')
    verification = manifest.get('verification', 'auto')
    runs, errors = [], []
    for index, record in enumerate(samples):
        file = record.get('file') or f'{key}-{index:02d}'
        max_bytes = record.get('max_bytes', manifest.get('max_bytes', 90_000_000))
        name = sample_id(record, max_bytes, index, key)
        source = (build_synthetic(record, work_root / 'fixtures') if 'synthetic' in record
                  else sample_path(manifest_path, record))
        use_cache = bool(record.get('cache')) and extended
        for repeat_index in range(repeat):
            # Each repeat starts from a truly cold cache: the warm pass must reuse
            # exactly the directory the cold pass filled in this same repeat.
            cache_dir = work_root / 'cache' / f'{scenario}-{repeat_index:02d}-{index:02d}'
            attempts = [('no-cache', None)]
            if use_cache:
                shutil.rmtree(cache_dir, ignore_errors=True)
                attempts += [('cold', cache_dir), ('warm', cache_dir)]
            for planned, attempt_cache in attempts:
                work = work_root / f'{scenario}-{planned}-{repeat_index:02d}-{index:02d}'
                work.mkdir(parents=True, exist_ok=True)
                timings_path = work / 'timings.json'
                try:
                    result = timed_pdf(root, source, work / 'out', size_policy=size_policy,
                                       max_bytes=max_bytes, cache_dir=attempt_cache,
                                       verification=verification, extended=extended,
                                       timings_path=timings_path)
                except RuntimeError as exc:
                    errors.append({'sample': name, 'planned': planned, 'repeat': repeat_index,
                                   'error': str(exc)})
                    continue
                report = result['report']
                # Cold/warm is evidence, not a guess: on a tree that supports the
                # extended contract the report must carry a real boolean.  A
                # missing field, a string ("false"), 0/1 or None is a broken
                # contract and fails the scenario instead of being coerced.
                if extended:
                    if 'cache_hit' not in report or not isinstance(report['cache_hit'], bool):
                        errors.append({'sample': name, 'planned': planned,
                                       'repeat': repeat_index,
                                       'error': '报告缺少布尔 cache_hit 字段，无法判定冷暖',
                                       'report_cache_hit': report.get('cache_hit')})
                        continue
                    hit = report['cache_hit']
                else:
                    # A legacy tree predates ``--size-policy`` and therefore never
                    # runs a cache attempt here; the field is simply absent.
                    hit = bool(report.get('cache_hit'))
                # Actual classification: no cache dir -> control; real hit -> warm.
                actual = 'no-cache' if attempt_cache is None else ('warm' if hit else 'cold')
                # The plan is only a plan: a mismatch in *either* direction is a
                # real defect (a cold run that hits means the cache was not cold,
                # a warm run that misses means the reuse story is false).
                if planned == 'no-cache' and hit:
                    errors.append({'sample': name, 'planned': planned, 'repeat': repeat_index,
                                   'error': '无缓存对照却报告 cache_hit=true',
                                   'report_cache_hit': report.get('cache_hit')})
                elif planned == 'cold' and hit:
                    errors.append({'sample': name, 'planned': planned, 'repeat': repeat_index,
                                   'error': '计划冷建缓存却报告 cache_hit=true（缓存未真正清空）',
                                   'report_cache_hit': report.get('cache_hit')})
                elif planned == 'warm' and not hit:
                    errors.append({'sample': name, 'planned': planned, 'repeat': repeat_index,
                                   'error': '预期热命中但报告 cache_hit=false',
                                   'report_cache_hit': report.get('cache_hit')})
                runs.append({'sample': name, 'file': file, 'max_bytes': max_bytes,
                             'planned': planned, 'mode': actual,
                             'repeat': repeat_index, 'seconds': result['seconds'],
                             'parts': len(report['parts']),
                             'trial_writes': report.get('trial_writes'),
                             'pixmap_calls': report.get('pixmap_calls'),
                             'cache_hit': report.get('cache_hit'),
                             'selected_mode': report.get('selected_mode'),
                             'verification_method': report.get('verification_method'),
                             'timings': result['timings']})
    # Every <sample>::<mode> must have exactly one successful run per repeat.
    counted = {}
    for run in runs:
        counted.setdefault(f"{run['sample']}::{run['mode']}", []).append(run['repeat'])
    for metric, repeats in sorted(counted.items()):
        expected = sorted(range(repeat))
        if sorted(repeats) != expected:
            errors.append({'sample': metric.split('::')[0], 'mode': metric.split('::')[1],
                           'error': f'成功轮数与 repeat 不符：期望 {expected}，实际 {sorted(repeats)}',
                           'repeats': sorted(repeats)})
    if errors:
        return {'status': 'failed', 'errors': errors, 'runs': runs}
    grouped = {}
    for run in runs:
        grouped.setdefault(f"{run['sample']}::{run['mode']}", []).append(run['seconds'])
    metrics = {name: _median(values) for name, values in sorted(grouped.items())}
    modes = sorted({run['mode'] for run in runs})
    return {'status': 'ok', 'runs': runs, 'metrics': metrics, 'modes': modes,
            'mode_medians': {mode: _median([r['seconds'] for r in runs if r['mode'] == mode])
                             for mode in modes},
            'trial_writes': sum(run['trial_writes'] or 0 for run in runs),
            'pixmap_calls': sum(run['pixmap_calls'] or 0 for run in runs),
            'reports_without_counters': sum(1 for run in runs if run['trial_writes'] is None)}


def _outcome_problem(runs, repeat):
    """Per-repeat node state must be identical inside one tree."""
    if not runs:
        return None
    base = runs[0]['outcomes']
    for index, run in enumerate(runs[1:], 1):
        if run['outcomes'] != base:
            changed = sorted(node for node in set(base) | set(run['outcomes'])
                             if base.get(node) != run['outcomes'].get(node))
            return {'error': f'同一棵树的第 1 轮与第 {index + 1} 轮节点状态不一致',
                    'changed_nodes': changed[:20], 'changed_count': len(changed)}
    if len(runs) != repeat:
        return {'error': f'成功轮数 {len(runs)} 与 repeat {repeat} 不一致'}
    return None


def scenario_pytest(root, nodes, repeat, *, timings_root, label, test_root=None):
    runs, errors = [], []
    for repeat_index in range(repeat):
        timings_path = timings_root / f'{label}-{repeat_index:02d}.json'
        timings_path.parent.mkdir(parents=True, exist_ok=True)
        test_dir = (Path(test_root) / f'{label}-{repeat_index:02d}') if test_root else None
        try:
            result = run_pytest_nodes(root, nodes, timings_path=timings_path, test_dir=test_dir,
                                      report_dir=timings_root / 'junit')
        except (RuntimeError, ValueError, subprocess.TimeoutExpired) as exc:
            errors.append({'repeat': repeat_index, 'error': str(exc)})
            continue
        result['timings'] = {k: v for k, v in read_timings(timings_path).items() if k in STAGE_KEYS}
        if not result['outcomes']:
            # Exit code alone is not evidence: without per-test results the run
            # cannot be compared, so it is a failure rather than a pass.
            errors.append({'repeat': repeat_index,
                           'error': '缺少可解析的 JUnit 逐节点结果（不能凭退出码 0 放行）',
                           'exit': result['exit'], 'summary': result['summary'],
                           'stdout_tail': result['stdout_tail']})
            runs.append(result)
            continue
        runs.append(result)
        if result.get('missing_nodes'):
            errors.append({'repeat': repeat_index,
                           'error': '本轮 JUnit 缺少请求的用例节点，覆盖不完整',
                           'missing_nodes': result['missing_nodes'][:20],
                           'missing_count': len(result['missing_nodes'])})
        if result.get('unexpected_nodes'):
            errors.append({'repeat': repeat_index,
                           'error': '本轮 JUnit 出现未请求的用例节点，节点集合漂移',
                           'unexpected_nodes': result['unexpected_nodes'][:20],
                           'unexpected_count': len(result['unexpected_nodes'])})
        if result['exit'] != 0:
            errors.append({'repeat': repeat_index, 'error': 'pytest 退出码非零',
                           'exit': result['exit'], 'summary': result['summary'],
                           'failed_nodes': result['failed_nodes'],
                           'stdout_tail': result['stdout_tail'],
                           'stderr_tail': result['stderr_tail']})
    if not errors:
        problem = _outcome_problem(runs, repeat)
        if problem:
            errors.append(problem)
    if errors:
        return {'status': 'failed', 'errors': errors, 'runs': runs, 'node_count': len(nodes)}
    skipped = sorted({name for run in runs for name in run['skipped_nodes']})
    return {'status': 'ok', 'runs': runs, 'node_count': len(nodes),
            'skipped_nodes': skipped,
            'metrics': {'serial': _median([r['seconds'] for r in runs])}}


def build_stage1_batch(spec, folder):
    """Synthetic land batch so stage1 can be timed without touching business files."""
    from openpyxl import Workbook
    folder.mkdir(parents=True, exist_ok=True)
    source = folder / 'source'
    source.mkdir(exist_ok=True)
    target = source / '示例高速东段第一批土地补偿统计表.xlsx'
    if target.is_file():
        return source
    rows = int(spec.get('rows', 3))
    book = Workbook()
    sheet = book.active
    sheet.title = '明细'
    sheet['A1'] = spec.get('title', '示例高速东段第一批土地补偿统计表')
    sheet['A3'] = '村（居）委会：' + spec.get('village', '示例村委会')
    sheet['A4'], sheet['B4'] = '土地测量地号', '户主'
    sheet['C4'] = '征地及留用地补偿'
    sheet['C5'] = '征地面积（亩）'
    for cell, value in {'C6': '合计面积', 'D6': '农用地', 'J6': '补偿标准', 'K6': '补偿金额',
                        'L6': '留用地面积', 'M6': '留用地标准', 'N6': '留用地金额',
                        'O6': '小计', 'AC4': '合计金额'}.items():
        sheet[cell] = value
    sheet.merge_cells('A4:A6')
    sheet.merge_cells('B4:B6')
    for n in range(rows):
        row = 7 + n
        sheet[f'A{row}'] = f'SYN{n + 1:03d}'
        sheet[f'B{row}'] = f'合成户{n + 1}'
        sheet[f'C{row}'] = 1.0
        sheet[f'D{row}'] = 1.0
        sheet[f'J{row}'] = 10000.0
        sheet[f'K{row}'] = 10000.0
        sheet[f'L{row}'] = 0.15
        sheet[f'M{row}'] = 20000.0
        sheet[f'N{row}'] = 3000.0
        sheet[f'O{row}'] = 13000.0
        sheet[f'AC{row}'] = 13000.0
    sheet[f'A{7 + rows}'] = '合计'
    sheet[f'AC{7 + rows}'] = 13000.0 * rows
    book.save(target)
    book.close()
    return source


def scenario_stage1(root, manifest, work_root, repeat, *, extended):
    spec = manifest.get('stage1_batch')
    if not spec:
        return {'status': 'skipped', 'reason': '清单未提供 stage1_batch 合成批次配置'}
    profile = manifest.get('stage1_profile')
    runs, errors = [], []
    for repeat_index in range(repeat):
        folder = work_root / f'stage1-{repeat_index:02d}'
        folder.mkdir(parents=True, exist_ok=True)
        source = build_stage1_batch(spec, folder)
        timings_path = folder / 'timings.json'
        command = [sys.executable, '-B', str(root / 'tools/run_batch.py'), 'stage1',
                   '--source', str(source), '--work', str(folder / 'work'),
                   '--out', str(folder / 'out'), '--recalc', 'none']
        if profile:
            command += ['--profile', str(profile)]
        started = time.perf_counter()
        result = subprocess.run(command, capture_output=True, text=True, cwd=str(root),
                                env=_environment(timings_path))
        elapsed = time.perf_counter() - started
        timings = {k: v for k, v in read_timings(timings_path).items() if k in STAGE_KEYS}
        runs.append({'repeat': repeat_index, 'seconds': round(elapsed, 4),
                     'exit': result.returncode, 'timings': timings,
                     'stdout_tail': result.stdout.strip().splitlines()[-8:],
                     'stderr_tail': result.stderr.strip().splitlines()[-8:]})
        if result.returncode != 0:
            errors.append({'repeat': repeat_index, 'error': 'stage1 退出码非零',
                           'exit': result.returncode,
                           'stderr_tail': result.stderr.strip().splitlines()[-8:]})
    if errors:
        return {'status': 'failed', 'errors': errors, 'runs': runs}
    return {'status': 'ok', 'runs': runs,
            'metrics': {'serial': _median([r['seconds'] for r in runs])}}


def collect_stage_totals(scenario):
    """Sum exclusive per-stage seconds; parent stages already exclude children."""
    totals = {}
    for run in scenario.get('runs', []):
        for key, value in (run.get('timings') or {}).items():
            if key in STAGE_KEYS and isinstance(value, (int, float)):
                totals[key] = round(totals.get(key, 0.0) + value, 4)
    return totals


def run_tree(root, manifest_path, manifest, work_root, scenarios, repeat, *, node_sets):
    root = tree_root(root)
    extended = probe_size_policy(root)  # once, outside every timing window
    results = {}
    for scenario in scenarios:
        if scenario in PLACEHOLDERS:
            results[scenario] = {'status': 'skipped', 'reason': PLACEHOLDERS[scenario]}
            continue
        if scenario in ('pdf-fit', 'pdf-large'):
            results[scenario] = scenario_pdf(root, manifest_path, manifest, work_root, scenario,
                                             repeat, extended=extended)
        elif scenario == 'stage1':
            results[scenario] = scenario_stage1(root, manifest, work_root, repeat,
                                                extended=extended)
        elif scenario in ('pytest', 'pytest-fast'):
            results[scenario] = scenario_pytest(root, node_sets[scenario], repeat,
                                                timings_root=work_root / 'timings',
                                                label=scenario, test_root=work_root / 'test-tmp')
        else:
            raise ValueError(f'未知场景: {scenario}')
        # Stage timings are single-run measurements.  A pytest run accumulates
        # stages across every test, so it does not report them as one batch cost.
        results[scenario]['stages'] = ({} if scenario.startswith('pytest')
                                       else collect_stage_totals(results[scenario]))
    return {'root': str(root), 'supports_size_policy': extended, 'scenarios': results}


def shared_coverage(baseline_root, candidate_root, scenarios, *, test_root=None, exclude=()):
    """Node ids both trees actually carry, collected before any timing starts.

    ``pytest`` runs the intersection of the two full suites.  ``pytest-fast`` runs
    the candidate's explicit decision-test list restricted to nodes the baseline
    also has, so both trees execute one identical id list.

    ``exclude`` lists node ids that are already unstable in the *baseline* (a
    pre-existing defect, not a regression).  They are dropped from both trees, so
    coverage stays identical; the excluded ids are reported verbatim.
    """
    baseline_root, candidate_root = tree_root(baseline_root), tree_root(candidate_root)
    base_all = collect_nodes(baseline_root, test_dir=test_root)
    cand_all = collect_nodes(candidate_root, test_dir=test_root)
    excluded = set(exclude)
    base_set = set(base_all) - excluded
    cand_set = set(cand_all) - excluded
    fast_candidates = (collect_nodes(candidate_root, marker='fast', test_dir=test_root)
                       if 'pytest-fast' in scenarios else [])
    node_sets = {
        'pytest': sorted(base_set & cand_set),
        'pytest-fast': sorted(node for node in fast_candidates if node in base_set),
    }
    coverage = {
        'baseline_count': len(base_all), 'candidate_count': len(cand_all),
        'shared_full_count': len(node_sets['pytest']),
        'candidate_fast_count': len(fast_candidates),
        'shared_fast_count': len(node_sets['pytest-fast']),
        'excluded_flaky_in_baseline': sorted(excluded),
        'only_in_baseline': sorted(base_set - cand_set),
        'only_in_candidate': sorted(cand_set - base_set),
    }
    return node_sets, coverage


def coverage_problem(coverage):
    """Report-only note: differing suites are trimmed to the intersection."""
    problems = []
    if coverage.get('only_in_baseline') or coverage.get('only_in_candidate'):
        problems.append({
            'kind': 'node_set_mismatch',
            'only_in_baseline': coverage.get('only_in_baseline', [])[:20],
            'only_in_candidate': coverage.get('only_in_candidate', [])[:20],
            'baseline_count': coverage.get('baseline_count'),
            'candidate_count': coverage.get('candidate_count'),
            'shared_full_count': coverage.get('shared_full_count'),
            'shared_fast_count': coverage.get('shared_fast_count'),
            'note': '两棵树用例集合有差异；pytest 只跑交集节点，差异在此单列，不参与加速比。'})
    return problems


def compare(baseline, candidate, node_sets):
    """Compare only scenarios that succeeded in both trees with equal skips."""
    table = {}
    for name, current in candidate['scenarios'].items():
        previous = baseline['scenarios'].get(name, {})
        if current.get('status') != 'ok' or previous.get('status') != 'ok':
            both_skipped = current.get('status') == previous.get('status') == 'skipped'
            # Any non-ok, non-both-skipped pair is not comparable.  Never borrow
            # the other tree's 'ok': a failed side must fail the comparison even
            # when the other side succeeded (the candidate-ok/baseline-failed
            # order used to leak 'ok').
            table[name] = {'status': 'skipped' if both_skipped else 'failed',
                           'reason': ((current.get('reason') or previous.get('reason') or '已跳过')
                                      if both_skipped
                                      else 'baseline 或 candidate 未成功，不参与加速比'),
                           'baseline_status': previous.get('status') or 'missing',
                           'candidate_status': current.get('status') or 'missing'}
            continue
        if name in ('pytest', 'pytest-fast') and not node_sets.get(name):
            table[name] = {'status': 'failed', 'reason': '两棵树没有共同的用例节点，不可比'}
            continue
        if name in ('pytest', 'pytest-fast'):
            base_runs = previous.get('runs') or []
            cand_runs = current.get('runs') or []
            if len(base_runs) != len(cand_runs):
                table[name] = {'status': 'failed',
                               'reason': '两棵树成功轮数不同，不可比',
                               'baseline_repeats': len(base_runs),
                               'candidate_repeats': len(cand_runs)}
                continue
            mismatch = None
            for index, (before_run, after_run) in enumerate(zip(base_runs, cand_runs), 1):
                if before_run.get('outcomes') != after_run.get('outcomes'):
                    changed = sorted(node for node in
                                     set(before_run.get('outcomes') or {})
                                     | set(after_run.get('outcomes') or {})
                                     if (before_run.get('outcomes') or {}).get(node)
                                     != (after_run.get('outcomes') or {}).get(node))
                    mismatch = {'repeat': index, 'changed_nodes': changed[:20],
                                'changed_count': len(changed)}
                    break
            if mismatch:
                table[name] = {'status': 'failed',
                               'reason': '同一轮次两棵树的逐节点状态不一致，覆盖面不可比',
                               'mismatch': mismatch}
                continue
            base_skips = set(previous.get('skipped_nodes') or [])
            cand_skips = set(current.get('skipped_nodes') or [])
            if base_skips != cand_skips:
                table[name] = {
                    'status': 'failed',
                    'reason': '两棵树跳过集合不同，覆盖面不可比',
                    'skipped_only_in_baseline': sorted(base_skips - cand_skips)[:20],
                    'skipped_only_in_candidate': sorted(cand_skips - base_skips)[:20]}
                continue
        metrics = {}
        for metric, after in (current.get('metrics') or {}).items():
            before = (previous.get('metrics') or {}).get(metric)
            if before is None or after is None:
                continue
            metrics[metric] = {'baseline_seconds': before, 'candidate_seconds': after,
                               'delta_percent': None if not before else round((after - before) / before * 100, 2)}
        if not metrics:
            table[name] = {'status': 'failed',
                           'reason': '没有共同可比的计时指标（样本或冷暖分组不配对）'}
            continue
        entry = {'status': 'ok', 'metrics': metrics}
        if name.startswith('pdf-'):
            entry['trial_writes'] = {'baseline': counters(previous, 'trial_writes'),
                                     'candidate': counters(current, 'trial_writes')}
            entry['pixmap_calls'] = {'baseline': counters(previous, 'pixmap_calls'),
                                     'candidate': counters(current, 'pixmap_calls')}
            entry['modes'] = {'baseline': previous.get('modes'), 'candidate': current.get('modes')}
        if name in ('pytest', 'pytest-fast'):
            entry['node_count'] = len(node_sets.get(name) or [])
            entry['skipped_count'] = len(current.get('skipped_nodes') or [])
        table[name] = entry
    return table


def counters(scenario, key):
    """Counters are ``None`` when the tree's report predates them: no fake zero."""
    if scenario.get('reports_without_counters'):
        return None
    return scenario.get(key)


def regression_gate(root, nodes, *, test_root=None):
    """Untimed candidate full-suite run; any failure must reach the exit code.

    A zero exit code alone is not proof: the run must also produce per-node JUnit
    results covering exactly the collected nodes.  An unparsable report, an empty
    one or a missing node is a failure, never a silent pass.
    """
    if not nodes:
        # Zero collected nodes means the gate proved nothing; that is a failure,
        # not a skip, or an empty candidate suite would pass silently.
        return {'status': 'failed', 'node_count': 0,
                'errors': [{'error': '候选树没有收集到用例节点，回归门无法证明覆盖'}]}
    try:
        result = run_pytest_nodes(root, nodes, test_dir=test_root,
                                  report_dir=Path(test_root or Path.cwd()) / 'junit-regression')
    except (RuntimeError, ValueError, subprocess.TimeoutExpired) as exc:
        return {'status': 'failed', 'errors': [{'error': str(exc)}]}
    problems = []
    if result['exit'] != 0:
        problems.append('pytest 退出码非零')
    if not result['outcomes']:
        problems.append('缺少可解析的 JUnit 逐节点结果（不能凭退出码 0 放行）')
    if result.get('missing_nodes'):
        problems.append('JUnit 缺少请求的用例节点，回归覆盖不完整')
    if result.get('unexpected_nodes'):
        problems.append('JUnit 出现未请求的用例节点，节点集合漂移')
    status = 'ok' if not problems else 'failed'
    payload = {'status': status, 'exit': result['exit'], 'summary': result['summary'],
               'node_count': result['node_count'], 'seconds': result['seconds'],
               'failed_nodes': result['failed_nodes'],
               'skipped_nodes': result['skipped_nodes'],
               'missing_nodes': result.get('missing_nodes') or [],
               'unexpected_nodes': result.get('unexpected_nodes') or []}
    if status != 'ok':
        payload['errors'] = [{'error': problem} for problem in problems]
        payload['stdout_tail'] = result['stdout_tail']
        payload['stderr_tail'] = result['stderr_tail']
    return payload


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__,
                                     formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument('--baseline', type=Path, required=True, help='改前工作树快照根目录')
    parser.add_argument('--candidate', type=Path, required=True, help='改后工作树根目录')
    parser.add_argument('--manifest', type=Path, required=True, help='基准清单 JSON')
    parser.add_argument('--work-dir', type=Path, required=True, help='基准工作目录（新目录）')
    parser.add_argument('--scenarios', default=','.join(SCENARIOS),
                        help='逗号分隔，可选: ' + ', '.join(SCENARIOS))
    parser.add_argument('--repeat', type=int, default=3)
    parser.add_argument('--exclude-nodes', default='',
                        help='逗号分隔的用例节点：基线自身不稳定（非本次回归），两棵树都不跑，'
                             '差异在 coverage.excluded_flaky_in_baseline 中原样列出')
    parser.add_argument('--skip-regression', action='store_true',
                        help='跳过候选全量回归门（默认会跑一次不计时的全量，失败即非零）')
    parser.add_argument('--report', type=Path)
    args = parser.parse_args(argv)
    if args.repeat < 1 or args.repeat > 50:
        raise ValueError('repeat 须为 1 至 50')
    scenarios = [name.strip() for name in args.scenarios.split(',') if name.strip()]
    unknown = [name for name in scenarios if name not in SCENARIOS]
    if unknown:
        raise ValueError('未知场景: ' + ', '.join(unknown))
    manifest = load_manifest(args.manifest)
    if manifest.get('stage1_profile'):
        profile = Path(manifest['stage1_profile'])
        if not profile.is_absolute():
            profile = Path(args.manifest).parent / profile
        manifest['stage1_profile'] = str(profile.resolve())
    work_root = Path(args.work_dir).resolve()
    if work_root.exists() and any(work_root.iterdir()):
        raise ValueError('--work-dir 必须是新的空目录，避免混入上一轮基准')
    work_root.mkdir(parents=True, exist_ok=True)
    started = time.perf_counter()
    excluded = [node.strip() for node in args.exclude_nodes.split(',') if node.strip()]
    excluded += [str(node).strip() for node in (manifest.get('exclude_nodes') or []) if str(node).strip()]
    excluded = sorted(set(excluded))
    if any(name in scenarios for name in ('pytest', 'pytest-fast')):
        node_sets, coverage = shared_coverage(args.baseline, args.candidate, scenarios,
                                              test_root=work_root / 'coverage-tmp',
                                              exclude=excluded)
    else:
        node_sets = {'pytest': [], 'pytest-fast': []}
        coverage = {'baseline_count': 0, 'candidate_count': 0, 'shared_full_count': 0,
                    'candidate_fast_count': 0, 'shared_fast_count': 0,
                    'excluded_flaky_in_baseline': excluded,
                    'only_in_baseline': [], 'only_in_candidate': []}
    baseline = run_tree(args.baseline, args.manifest, manifest,
                        work_root / 'baseline', scenarios, args.repeat, node_sets=node_sets)
    candidate = run_tree(args.candidate, args.manifest, manifest,
                         work_root / 'candidate', scenarios, args.repeat, node_sets=node_sets)
    comparison = compare(baseline, candidate, node_sets)
    regression = {'status': 'skipped', 'reason': '已用 --skip-regression 关闭候选全量回归门'}
    if not args.skip_regression:
        candidate_root = tree_root(args.candidate)
        regression_nodes = collect_nodes(candidate_root, test_dir=work_root / 'regression-tmp')
        regression = regression_gate(candidate_root, regression_nodes,
                                     test_root=work_root / 'regression-tmp')
    failed = [name for name, result in candidate['scenarios'].items() if result.get('status') == 'failed']
    failed += [name for name, result in baseline['scenarios'].items() if result.get('status') == 'failed']
    failed += [name for name, result in comparison.items() if result.get('status') == 'failed']
    if regression.get('status') == 'failed':
        failed.append('regression')
    failed = sorted(set(failed))
    report = {'schema_version': 3, 'manifest': str(Path(args.manifest).resolve()),
              'repeat': args.repeat, 'scenarios': scenarios,
              'coverage': coverage, 'coverage_problems': coverage_problem(coverage),
              'baseline': baseline, 'candidate': candidate,
              'comparison': comparison, 'regression': regression,
              'failed_scenarios': failed, 'ok': not failed,
              'elapsed_seconds': round(time.perf_counter() - started, 3)}
    text = json.dumps(report, ensure_ascii=False, indent=2)
    if args.report:
        Path(args.report).parent.mkdir(parents=True, exist_ok=True)
        Path(args.report).write_text(text + '\n', encoding='utf-8')
    print(text)
    return 0 if not failed else 2


if __name__ == '__main__':
    raise SystemExit(main())
