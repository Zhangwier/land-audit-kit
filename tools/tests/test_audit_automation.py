"""Synthetic end-to-end and adversarial tests; never invoke browser/models/user Office."""
from __future__ import annotations

import copy
import json
import os
import shutil
import subprocess
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch
import zipfile

import pymupdf
from openpyxl import Workbook

TOOLS = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(TOOLS))
import audit_automation as automation
import audit_review as review
from audit_io import RunLock, parse_response, read_json, sha, write_json
import pdf_prepare
import run_local_audit


class AutomationTests(unittest.TestCase):
    def setUp(self):
        parent = os.environ.get('LAND_AUDIT_TEST_DIR')
        if not parent:
            raise RuntimeError('Set LAND_AUDIT_TEST_DIR to the current scratch session')
        self.tmp = tempfile.TemporaryDirectory(dir=parent)
        self.root = Path(self.tmp.name)
        self.source = self.root / 'source'
        self.source.mkdir()
        book = Workbook()
        sheet = book.active
        sheet.title = '明细'
        for cell, value in {'A1': '示例高速东段第一批土地补偿统计表', 'A5': '土地测量地号',
                            'B5': '户主', 'C5': '合计面积', 'D5': '农用地', 'J5': '补偿标准',
                            'K5': '补偿金额', 'A6': 'SYN001', 'B6': '合成户主', 'C6': 1,
                            'D6': 1, 'J6': 10000, 'K6': 10000, 'AC6': 10000,
                            'A7': '合计', 'AC7': 10000}.items():
            sheet[cell] = value
        book.save(self.source / '土地补偿统计表.xlsx')
        book.close()
        with pymupdf.open() as doc:
            page = doc.new_page()
            page.insert_text((40, 40), 'SYN001 amount 10000; account proof attached; phone 40002')
            doc.save(self.source / '协议及开户证明.pdf')
        profile = read_json(TOOLS.parent / 'examples/project_profile.example.json')
        profile['opinion']['suppressed_findings'] = [{'id': 'id_expiry', 'patterns': ['身份证有效期'], 'note': '仅内部'}]
        self.profile = self.root / 'profile.json'
        write_json(self.profile, profile)
        self.spec = self.root / 'table.json'
        write_json(self.spec, {'kind': 'land', 'categories': ['land'], 'batch': '东段第一批',
                   'village': '合成村', 'reserve_ratio': 0, 'rows': [{'id': 'SYN001', 'name': '合成户主',
                   'village': '合成村', 'areas': [1, 0, 0, 0, 0, 0], 'land_std': 10000,
                   'land_amt': 10000, 'res_area': 0, 'res_std': 0, 'res_amt': 0}]})
        self.bases = self.root / 'bases.json'
        write_json(self.bases, ['合成测试依据，仅用于流水线验证。'])
        self.argv = ['--source', str(self.source), '--work', str(self.root / 'work'), '--out', str(self.root / 'out'),
                     '--batch', '东段第一批', '--kind', 'land', '--profile', str(self.profile),
                     '--table-spec', str(self.spec), '--bases', str(self.bases), '--recalc', 'none', '--pdf-mode', 'lossless']
        self.browser_calls = 0

    def tearDown(self):
        self.tmp.cleanup()

    def evidence(self):
        return {'file': 'source/协议及开户证明.pdf', 'page': 1, 'sheet': None, 'cell': None,
                'quote': 'account proof attached; phone 40002'}

    def fake_gemini(self, pipeline, directory, prepared, attachments):
        self.browser_calls += 1
        data = {'batch': prepared['batch'], 'findings': [
            {'id': 'F1', 'text': '开户证明缺失，请补充完善。', 'object_id': 'SYN001', 'kind': 'missing', 'evidence': []},
            {'id': 'F2', 'text': '身份证有效期过期。', 'object_id': 'SYN001', 'kind': 'other', 'evidence': []}], 'unreviewed': []}
        path = directory / 'candidates.json'
        write_json(path, data)
        return {'file': str(path), 'origin': {'kind': 'synthetic_browser'}}

    def review_data(self, pipeline, *, pending=False):
        snapshot = pipeline.state['steps']['snapshot']['result']
        prepared = pipeline.state['steps']['prepare']['result']
        index = review.EvidenceIndex(snapshot['root'], [r['file'] for r in snapshot['files']], snapshot['pdf_pages'])
        expected = read_json(prepared['expected_checks'])
        evidence = self.evidence()
        checklist = read_json(Path(prepared['batch_work']) / 'checklist_spec.json')
        updates = []
        for row, media in checklist['receipt_review'].items():
            for medium, record in media.items():
                if record['status'] == 'pending':
                    updates.append({'row': int(row), 'medium': medium, 'mark': '/', 'scope': 'na',
                                    'finding_ids': [], 'reason': '合成测试中此资料不适用', 'evidence': []})
        return {'batch': prepared['batch'], 'input_sha256': index.digest,
                'decisions': [
                    {'candidate_id': 'F1', 'verdict': 'reject', 'reason': '原页已附开户证明，候选不成立',
                     'text': '', 'policy_rule': None, 'evidence': [evidence]},
                    {'candidate_id': 'F2', 'verdict': 'internal', 'reason': '本项目抑制口径',
                     'text': '身份证有效期过期。', 'policy_rule': 'id_expiry', 'evidence': [evidence]}],
                'additional_findings': [],
                'file_checks': [{'file': r['file'], 'status': 'reviewed', 'reason': '合成读取记录'} for r in snapshot['files']],
                'page_checks': [{'file': f, 'page': n, 'status': 'reviewed', 'reason': '合成页检查'}
                                for f, count in snapshot['pdf_pages'].items() for n in range(1, count + 1)],
                'object_checks': [{'object_id': o, 'check_id': c, 'status': 'pass', 'reason': '合成回源结果',
                                   'evidence': [evidence]} for o, c in expected['pairs']],
                'amount_status': 'pending' if pending else 'confirmed', 'amount_updates': [],
                'checklist_updates': updates, 'unreviewed': []}

    def fake_export(self, pipeline, directory, final):
        # Only the Office adapter is replaced. Real generated DOCX/XLSX, stage2,
        # evidence validation, printed PDF hashes and publication guards are used.
        path = directory / 'synthetic-print.pdf'
        with pymupdf.open() as doc:
            for kind in final['files']:
                doc.new_page().insert_text((40, 40), 'SYNTHETIC OFFICE ADAPTER: ' + kind)
            doc.save(path)
        data = {'files': final['files'], 'pdfs': {str(path): {'pages': 3, 'sha256': sha(path), 'images': []}}, 'office': []}
        write_json(directory / 'print_manifest.json', data)
        return {'report': str(directory / 'print_manifest.json'), 'manifest': data}

    def run_pipeline(self, *, resume=False, pending=False, prepare_only=False):
        args = automation.parser().parse_args(self.argv + (['--resume'] if resume else []) + (['--prepare-only'] if prepare_only else []))
        pipeline = automation.Pipeline(args)
        def fake_model(prompt, schema, directory, unused):
            if schema is review.REVIEW_SCHEMA:
                return self.review_data(pipeline, pending=pending)
            printed = pipeline.state['steps']['export_print']['result']['manifest']
            return {'batch': pipeline.state['steps']['prepare']['result']['batch'], 'unreviewed': [],
                    'pages': [{'file': f, 'page': n, 'pdf_sha256': p['sha256'], 'status': 'pass',
                               'reason': '合成打印检查'} for f, p in printed['pdfs'].items() for n in range(1, p['pages'] + 1)]}
        with patch.object(automation.Pipeline, 'gemini', lambda p, d, pr, a: self.fake_gemini(p, d, pr, a)), \
             patch.object(automation.Pipeline, 'export_print', lambda p, d, f: self.fake_export(p, d, f)), \
             patch.object(automation, 'call_codex', side_effect=fake_model):
            return pipeline.run()

    def test_end_to_end_and_idempotent_resume(self):
        original = {p.name: sha(p) for p in self.source.iterdir()}
        result = self.run_pipeline()
        self.assertEqual(result['status'], 'completed')
        self.assertEqual(len(result['outputs']), 3)
        self.assertEqual(self.browser_calls, 1)
        self.assertEqual(original, {p.name: sha(p) for p in self.source.iterdir()})
        self.assertEqual(self.run_pipeline(resume=True)['status'], 'completed')
        self.assertEqual(self.browser_calls, 1)
        from docx import Document
        opinion = next((self.root / 'out').glob('*.docx'))
        text = '\n'.join(p.text for p in Document(opinion).paragraphs)
        self.assertNotIn('身份证有效期', text)
        self.assertNotIn('开户证明缺失', text)

    def test_pending_review_resumes_without_reupload(self):
        with self.assertRaises(automation.Pending):
            self.run_pipeline(pending=True)
        self.assertFalse((self.root / 'out').exists())
        self.assertEqual(self.run_pipeline(resume=True)['status'], 'completed')
        self.assertEqual(self.browser_calls, 1)

    def test_manual_output_edit_protected(self):
        self.run_pipeline()
        target = next((self.root / 'out').glob('*.docx'))
        target.write_bytes(b'USER EDIT')
        with self.assertRaisesRegex(ValueError, '人工修改'):
            self.run_pipeline(resume=True)
        self.assertEqual(target.read_bytes(), b'USER EDIT')

    def test_changed_input_requires_new_version(self):
        self.run_pipeline(prepare_only=True)
        (self.source / 'new.txt').write_text('supplement', encoding='utf-8')
        with self.assertRaisesRegex(ValueError, '发生变化'):
            self.run_pipeline(resume=True)

    def test_invalid_checklist_update_does_not_freeze_review(self):
        self.run_pipeline(prepare_only=True)
        args = automation.parser().parse_args(self.argv + ['--resume'])
        pipeline = automation.Pipeline(args)
        pipeline.initialize()
        prepared = pipeline.state['steps']['prepare']['result']
        snapshot = pipeline.state['steps']['snapshot']['result']
        folder = self.root / 'model-input'
        folder.mkdir()
        candidates = self.fake_gemini(pipeline, folder, prepared, {'files': []})
        data = self.review_data(pipeline)
        data['checklist_updates'].append({'row': 1, 'medium': 'scan', 'mark': '/', 'scope': 'na',
                                         'finding_ids': [], 'reason': '不存在的资料行', 'evidence': []})
        with patch.object(automation, 'call_codex', return_value=data):
            with self.assertRaisesRegex(ValueError, '可见资料行'):
                pipeline.step('review', lambda d: pipeline.independent_review(d, snapshot, prepared, candidates))
        self.assertEqual(pipeline.state['steps']['review']['status'], 'failed')

    def test_prepare_only_continues_without_rebuilding(self):
        self.assertEqual(self.run_pipeline(prepare_only=True)['status'], 'prepared')
        self.assertEqual(self.browser_calls, 0)
        self.assertEqual(self.run_pipeline(resume=True)['status'], 'completed')

    def test_scanned_reference_pages_have_readonly_review_images(self):
        references = self.root / 'references'
        references.mkdir()
        with pymupdf.open() as document:
            for n in range(2):
                page = document.new_page()
                page.draw_rect(pymupdf.Rect(50, 50, 200, 200), fill=(n / 2, 0.2, 0.3))
            document.save(references / 'scanned-policy.pdf')
        self.argv += ['--reference', str(references)]
        self.run_pipeline(prepare_only=True)
        state = read_json(self.root / 'work/automation.json')
        mapping = read_json(state['steps']['prepare']['result']['page_images'])
        self.assertEqual(len(mapping['reference/001/scanned-policy.pdf']), 2)
        self.assertEqual([p['page'] for p in mapping['reference/001/scanned-policy.pdf']], [1, 2])
        self.assertTrue(all(Path(p['image']).is_file() for images in mapping.values() for p in images))

    def test_path_overlap_rejected(self):
        args = automation.parser().parse_args(self.argv)
        args.work = self.source / 'work'
        with self.assertRaisesRegex(ValueError, '互不包含'):
            automation.Pipeline(args)

    def test_pdf_cache_dir_validated_against_real_business_paths(self):
        # A cache inside the real source tree must be refused at construction time,
        # not silently accepted because the attachment stage only sees snapshots.
        args = automation.parser().parse_args(self.argv)
        args.pdf_cache_dir = self.source / 'cache'
        with self.assertRaisesRegex(ValueError, '--pdf-cache-dir'):
            automation.Pipeline(args)
        args = automation.parser().parse_args(self.argv)
        args.pdf_cache_dir = self.root / 'out' / 'cache'
        with self.assertRaisesRegex(ValueError, '--pdf-cache-dir'):
            automation.Pipeline(args)
        args = automation.parser().parse_args(self.argv)
        args.pdf_cache_dir = self.root / 'work' / 'cache'
        with self.assertRaisesRegex(ValueError, '--pdf-cache-dir'):
            automation.Pipeline(args)
        # A disjoint sibling cache is accepted and later used as-is.
        args = automation.parser().parse_args(self.argv)
        args.pdf_cache_dir = self.root / 'pdf-cache'
        self.assertEqual(automation.Pipeline(args).args.pdf_cache_dir, self.root / 'pdf-cache')

    def test_pdf_cache_dir_rejects_a_reference_tree(self):
        reference = self.root / 'reference'
        reference.mkdir()
        (reference / 'policy.pdf').write_bytes(b'%PDF-1.4\n')
        args = automation.parser().parse_args(self.argv + ['--reference', str(reference)])
        args.pdf_cache_dir = reference / 'cache'
        with self.assertRaisesRegex(ValueError, '--pdf-cache-dir'):
            automation.Pipeline(args)

    def test_pdf_cache_dir_rejects_a_single_reference_file(self):
        # A reference may be one PDF rather than a folder. Its own path must not be
        # a link, and the folder holding it is protected too, so a cache cannot be
        # parked beside the evidence.
        reference_dir = self.root / 'policy-set'
        reference_dir.mkdir()
        reference = reference_dir / 'policy.pdf'
        reference.write_bytes(b'%PDF-1.4\n')
        args = automation.parser().parse_args(self.argv + ['--reference', str(reference)])
        args.pdf_cache_dir = reference_dir / 'cache'
        with self.assertRaisesRegex(ValueError, '--pdf-cache-dir'):
            automation.Pipeline(args)
        # A cache beside the reference *file* but outside its folder is fine.
        args = automation.parser().parse_args(self.argv + ['--reference', str(reference)])
        args.pdf_cache_dir = self.root / 'pdf-cache-ok'
        self.assertEqual(automation.Pipeline(args).args.pdf_cache_dir,
                         self.root / 'pdf-cache-ok')

    def test_pdf_cache_dir_rejects_a_linked_reference_folder(self):
        target = self.root / 'policy-target'
        target.mkdir()
        (target / 'policy.pdf').write_bytes(b'%PDF-1.4\n')
        linked = self.root / 'policy-link'
        if not self._link_dir(target, linked):
            self.skipTest('本机不允许创建目录联接')
        args = automation.parser().parse_args(self.argv + ['--reference', str(linked)])
        args.pdf_cache_dir = self.root / 'cache-linked-ref'
        with self.assertRaisesRegex(ValueError, '受保护路径'):
            automation.Pipeline(args)

    def test_exclusive_live_run_lock(self):
        with RunLock(self.root / 'lock'):
            with self.assertRaises(RuntimeError):
                with RunLock(self.root / 'lock'):
                    pass

    def test_browser_lock_does_not_follow_session_temp(self):
        bridge = TOOLS.parent.parent / 'gemini-web-bridge'
        script = 'import sys; sys.path.insert(0, sys.argv[1]); import gemini_task; print(gemini_task.LOCK)'
        paths = []
        for name in ('session-a', 'session-b'):
            folder = self.root / name
            folder.mkdir()
            env = {**os.environ, 'TEMP': str(folder), 'TMP': str(folder), 'TMPDIR': str(folder)}
            result = subprocess.run([sys.executable, '-c', script, str(bridge)], env=env,
                                    capture_output=True, text=True, check=True)
            paths.append(result.stdout.strip())
        self.assertEqual(paths[0], paths[1])
        self.assertNotIn('session-a', paths[0])

    def test_zip_traversal_refused(self):
        archive = self.root / 'bad.zip'
        with zipfile.ZipFile(archive, 'w') as z:
            z.writestr('../escape.txt', 'bad')
        with self.assertRaises(ValueError):
            automation.copy_input(archive, self.root / 'extracted')
        self.assertFalse((self.root / 'escape.txt').exists())

    def test_incomplete_json_not_salvaged(self):
        with self.assertRaises(ValueError):
            parse_response('```json\n{"batch":"X"}')
        with self.assertRaises(ValueError):
            parse_response('{"batch":"X"}\n{"findings":[]}')

    def test_evidence_page_and_file_boundaries(self):
        index = review.EvidenceIndex(self.root, ['source/协议及开户证明.pdf'], {'source/协议及开户证明.pdf': 1})
        evidence = self.evidence()
        evidence['page'] = 2
        with self.assertRaises(ValueError):
            index.validate([evidence])
        evidence['file'] = '../other.pdf'
        with self.assertRaises(ValueError):
            index.validate([evidence])

    def test_amount_updates_preserve_submission_and_reject_formulas(self):
        spec = read_json(self.spec)
        update = {'row_index': 0, 'object_id': 'row:0:SYN001', 'column': 'W', 'before': '10000', 'after': '9000', 'kind': 'unit_price'}
        adjusted = review.apply_amount_updates(spec, [update])
        self.assertEqual(adjusted['rows'][0]['land_std'], 10000)
        self.assertEqual(adjusted['rows'][0]['audit_overrides']['W'], 9000)
        for column, after in [('K', '0'), ('W', '=0'), ('W', 'NaN'), ('W', '-1')]:
            with self.assertRaises(ValueError):
                review.apply_amount_updates(spec, [{**update, 'column': column, 'after': after}])

    def test_print_report_must_bind_current_pdf_hashes(self):
        result = {'batch': 'B', 'unreviewed': [], 'pages': [{'file': 'p.pdf', 'page': 1,
                  'pdf_sha256': 'old', 'status': 'pass', 'reason': 'reviewed'}]}
        with self.assertRaises(ValueError):
            review.validate_print(result, 'B', {'p.pdf': 1}, {'p.pdf': 'current'})

    def test_pdf_lossless_mapping_and_original_preservation(self):
        source = self.source / '协议及开户证明.pdf'
        before = sha(source)
        report = pdf_prepare.prepare_pdf(source, self.root / 'pdf', mode='lossless')
        self.assertEqual(report['physical_pages'], 1)
        self.assertEqual(report['parts'][0]['original_from'], 1)
        self.assertEqual(report['parts'][0]['original_to'], 1)
        self.assertEqual(sha(source), before)
        with self.assertRaises(ValueError):
            pdf_prepare.prepare_pdf(source, self.root / 'pdf', mode='lossless')

    def test_pdf_balanced_and_actual_size_splitting(self):
        from PIL import Image
        import io
        import random
        generator = random.Random(42)
        source = self.root / 'image-heavy.pdf'
        with pymupdf.open() as doc:
            for n in range(4):
                image = Image.frombytes('RGB', (1280, 1280), generator.randbytes(1280 * 1280 * 3))
                stream = io.BytesIO()
                image.save(stream, format='JPEG', quality=90)
                page = doc.new_page(width=350, height=400)
                page.insert_image(pymupdf.Rect(20, 50, 320, 350), stream=stream.getvalue())
                page.insert_text((20, 30), f'ORIGINAL PAGE {n + 1}')
            doc.save(source)
        original = sha(source)
        limit = source.stat().st_size // 2 + 5000
        split = pdf_prepare.prepare_pdf(source, self.root / 'split', mode='lossless', max_bytes=limit)
        self.assertGreater(len(split['parts']), 1)
        pages = [n for p in split['parts'] for n in range(p['original_from'], p['original_to'] + 1)]
        self.assertEqual(pages, [1, 2, 3, 4])
        self.assertTrue(all(p['bytes'] <= limit for p in split['parts']))
        compressed = pdf_prepare.prepare_pdf(source, self.root / 'balanced', mode='balanced')
        self.assertLess(compressed['compressed_bytes'], source.stat().st_size)
        self.assertEqual(sha(source), original)

    def test_pdf_fit_passthrough_within_limit(self):
        source = self.source / '协议及开户证明.pdf'
        before = sha(source)
        report = pdf_prepare.prepare_pdf(source, self.root / 'fit', size_policy='fit')
        self.assertEqual(report['size_policy'], 'fit')
        self.assertEqual(report['selected_mode'], 'original')
        self.assertEqual(report['trial_writes'], 0)
        self.assertEqual(report['pixmap_calls'], 0)
        self.assertEqual(report['verification_method'], 'sha256-copy')
        self.assertFalse(report['cache_hit'])
        self.assertTrue(report['content_verified'])
        self.assertEqual(len(report['parts']), 1)
        part = report['parts'][0]
        self.assertEqual((part['original_from'], part['original_to']), (1, 1))
        self.assertEqual(part['bytes'], source.stat().st_size)
        self.assertEqual(part['sha256'], before)
        self.assertEqual(Path(part['file']).read_bytes(), source.read_bytes())
        self.assertEqual(sha(source), before)
        self.assertIn('timings', report)
        self.assertIn('total', report['timings'])

    def test_pdf_fit_boundary_at_max_bytes(self):
        # Same-cap boundary semantics with a small cap; the literal 90,000,000
        # byte case lives in the serial test below because it writes 90 MB.
        self.assertEqual(pdf_prepare.MAX_BYTES, 90_000_000)
        source = self.root / 'exact.pdf'
        with pymupdf.open() as doc:
            doc.new_page().insert_text((40, 40), 'BOUNDARY PAGE 1')
            doc.new_page().insert_text((40, 40), 'BOUNDARY PAGE 2')
            doc.save(source)
        cap = source.stat().st_size
        self.assertGreater(cap, 1024)
        exact = pdf_prepare.prepare_pdf(source, self.root / 'exact-out', size_policy='fit',
                                        max_bytes=cap)
        self.assertEqual(exact['max_bytes'], cap)
        self.assertEqual(exact['selected_mode'], 'original')
        self.assertEqual((exact['trial_writes'], exact['pixmap_calls']), (0, 0))
        self.assertEqual(exact['physical_pages'], 2)
        self.assertEqual(exact['parts'][0]['sha256'], sha(source))
        self.assertEqual(exact['parts'][0]['bytes'], cap)
        self.assertEqual((exact['parts'][0]['original_from'], exact['parts'][0]['original_to']), (1, 2))

    def test_pdf_fit_exact_90mb_boundary_is_passthrough(self):
        source = self.root / 'padded.pdf'
        with pymupdf.open() as doc:
            doc.new_page().insert_text((40, 40), 'MAX BYTES PAGE 1')
            doc.new_page().insert_text((40, 40), 'MAX BYTES PAGE 2')
            doc.save(source)
        body = source.read_bytes()
        pad = pdf_prepare.MAX_BYTES - len(body) - 3
        self.assertGreater(pad, 0)
        with source.open('ab') as stream:
            stream.write(b'\n%' + b'0' * pad + b'\n')
        self.assertEqual(source.stat().st_size, pdf_prepare.MAX_BYTES)
        report = pdf_prepare.prepare_pdf(source, self.root / 'max-out', size_policy='fit')
        self.assertEqual(report['selected_mode'], 'original')
        self.assertEqual((report['trial_writes'], report['pixmap_calls']), (0, 0))
        self.assertEqual(report['parts'][0]['bytes'], pdf_prepare.MAX_BYTES)
        self.assertEqual(report['parts'][0]['sha256'], sha(source))
        self.assertEqual(report['physical_pages'], 2)
        self.assertTrue(report['content_verified'])

    def test_pdf_fit_one_byte_over_the_cap_leaves_passthrough(self):
        source = self.root / 'tiny.pdf'
        with pymupdf.open() as doc:
            doc.new_page().insert_text((40, 40), 'TINY PAGE')
            doc.new_page().insert_text((40, 40), 'TINY PAGE 2')
            doc.save(source)
        padded = source.read_bytes() + b'\n%' + b'0' * 4096 + b'\n'
        source.write_bytes(padded)
        limit = source.stat().st_size - 1
        self.assertGreater(limit, 1024)
        over = pdf_prepare.prepare_pdf(source, self.root / 'over', size_policy='fit',
                                       max_bytes=limit)
        self.assertNotEqual(over['verification_method'], 'sha256-copy')
        self.assertNotEqual(over['selected_mode'], 'original')
        self.assertEqual(over['size_policy'], 'fit')
        self.assertEqual(over['max_bytes'], limit)
        self.assertTrue(all(p['bytes'] <= limit for p in over['parts']))
        self.assertEqual([n for p in over['parts'] for n in range(p['original_from'],
                         p['original_to'] + 1)], [1, 2])

    def test_pdf_fit_large_file_falls_back_to_split(self):
        from PIL import Image
        import io
        import random
        generator = random.Random(7)
        source = self.root / 'heavy.pdf'
        with pymupdf.open() as doc:
            for n in range(3):
                image = Image.frombytes('RGB', (900, 900), generator.randbytes(900 * 900 * 3))
                stream = io.BytesIO()
                image.save(stream, format='JPEG', quality=92)
                page = doc.new_page(width=350, height=400)
                page.insert_image(pymupdf.Rect(20, 50, 320, 350), stream=stream.getvalue())
                page.insert_text((20, 30), f'PAGE {n + 1}')
            doc.save(source)
        original = sha(source)
        limit = source.stat().st_size // 2 + 5000
        report = pdf_prepare.prepare_pdf(source, self.root / 'heavy-fit', size_policy='fit',
                                         max_bytes=limit)
        self.assertGreater(len(report['parts']), 1)
        self.assertGreater(report['trial_writes'], 0)
        pages = [n for p in report['parts'] for n in range(p['original_from'], p['original_to'] + 1)]
        self.assertEqual(pages, [1, 2, 3])
        self.assertTrue(all(p['bytes'] <= limit for p in report['parts']))
        self.assertTrue(all(Path(p['file']).is_file() for p in report['parts']))
        self.assertEqual(sha(source), original)

    def test_pdf_fit_cache_hit_reuses_verified_parts(self):
        source = self.source / '协议及开户证明.pdf'
        cache = self.root / 'cache'
        cold = pdf_prepare.prepare_pdf(source, self.root / 'cold', size_policy='fit', cache_dir=cache)
        self.assertFalse(cold['cache_hit'])
        warm = pdf_prepare.prepare_pdf(source, self.root / 'warm', size_policy='fit', cache_dir=cache)
        self.assertTrue(warm['cache_hit'])
        # The within-limit hit is proven byte-identical to *this* source.
        self.assertEqual(warm['verification_method'], 'cache-byte-identical')
        self.assertTrue(warm['content_verified'])
        self.assertEqual(Path(warm['parts'][0]['file']).read_bytes(), source.read_bytes())
        self.assertEqual(warm['parts'][0]['sha256'], cold['parts'][0]['sha256'])
        self.assertTrue(Path(warm['parts'][0]['file']).is_file())
        self.assertEqual(sha(source), cold['original_sha256'])
        # A corrupted cache entry is rebuilt instead of being trusted.
        entries = [p for p in (cache / 'pdf-parts').iterdir() if p.is_dir()]
        self.assertEqual(len(entries), 1)
        cached_part = next(entries[0].glob('part_*.pdf'))
        cached_part.write_bytes(b'CORRUPT')
        rebuilt = pdf_prepare.prepare_pdf(source, self.root / 'rebuilt', size_policy='fit',
                                          cache_dir=cache)
        self.assertFalse(rebuilt['cache_hit'])
        self.assertEqual(rebuilt['parts'][0]['sha256'], cold['parts'][0]['sha256'])
        self.assertEqual(Path(rebuilt['parts'][0]['file']).read_bytes(), source.read_bytes())

    def test_pdf_fit_cache_hit_must_equal_this_source_bytes(self):
        # Within the limit the guarantee is byte identity. An entry holding a
        # valid-but-different PDF (right page count, self-consistent hashes) must
        # not be accepted: the copy is compared to *this* source, not to the
        # record's own hash.
        source = self.source / '协议及开户证明.pdf'
        cache = self.root / 'cache'
        pdf_prepare.prepare_pdf(source, self.root / 'b0', size_policy='fit', cache_dir=cache)
        folder = next(p for p in (cache / 'pdf-parts').iterdir() if p.is_dir())
        payload = read_json(folder / 'manifest.json')
        impostor = self.root / 'impostor.pdf'
        with pymupdf.open() as doc:
            doc.new_page().insert_text((40, 40), 'IMPOSTOR CONTENT')
            doc.save(impostor)
        stored = folder / 'part_0001.pdf'
        shutil.copy2(impostor, stored)
        forged = copy.deepcopy(payload)
        forged['parts'][0]['bytes'] = stored.stat().st_size
        forged['parts'][0]['sha256'] = sha(stored)
        write_json(folder / 'manifest.json', forged)
        report = pdf_prepare.prepare_pdf(source, self.root / 'b1', size_policy='fit',
                                         cache_dir=cache)
        self.assertFalse(report['cache_hit'])
        self.assertEqual(Path(report['parts'][0]['file']).read_bytes(), source.read_bytes())
        # Same-shape entry, but the volume link target is not byte-identical either.
        self.assertNotEqual(report['parts'][0]['sha256'], sha(impostor))

    def test_pdf_cache_hit_never_claims_content_verified_for_over_limit_fit(self):
        # A cache entry cannot prove pixel equality, so an over-limit ``fit`` hit
        # reports content_verified=False even though the cold run verified it.
        from PIL import Image
        import io
        import random
        generator = random.Random(23)
        source_dir = self.root / 'over-src'
        source_dir.mkdir()
        source = source_dir / 'over.pdf'
        with pymupdf.open() as doc:
            for n in range(2):
                image = Image.frombytes('RGB', (700, 700), generator.randbytes(700 * 700 * 3))
                stream = io.BytesIO()
                image.save(stream, format='JPEG', quality=95)
                page = doc.new_page(width=350, height=400)
                page.insert_image(pymupdf.Rect(20, 50, 320, 350), stream=stream.getvalue())
            doc.save(source, deflate=False, garbage=0)
        limit = source.stat().st_size // 2 + 5000
        cache = self.root / 'cache'
        cold = pdf_prepare.prepare_pdf(source, self.root / 'ov-cold', size_policy='fit',
                                       max_bytes=limit, cache_dir=cache)
        self.assertFalse(cold['cache_hit'])
        self.assertTrue(cold['content_verified'])
        warm = pdf_prepare.prepare_pdf(source, self.root / 'ov-warm', size_policy='fit',
                                       max_bytes=limit, cache_dir=cache)
        self.assertTrue(warm['cache_hit'])
        self.assertFalse(warm['content_verified'])
        self.assertEqual(warm['verification_method'], 'cache')
        self.assertEqual([p['sha256'] for p in warm['parts']],
                         [p['sha256'] for p in cold['parts']])

    def test_pdf_policy_rejects_unknown_values(self):
        source = self.source / '协议及开户证明.pdf'
        with self.assertRaisesRegex(ValueError, '尺寸策略'):
            pdf_prepare.prepare_pdf(source, self.root / 'bad-policy', size_policy='turbo')
        with self.assertRaisesRegex(ValueError, '校验强度'):
            pdf_prepare.prepare_pdf(source, self.root / 'bad-verification', verification='paranoid')
        with self.assertRaisesRegex(ValueError, 'SHA256'):
            pdf_prepare.prepare_pdf(source, self.root / 'bad-hash', size_policy='fit',
                                    expected_sha256='0' * 64)

    def test_pdf_cache_hit_reinstantiates_names_from_current_call(self):
        source = self.source / '协议及开户证明.pdf'
        cache = self.root / 'cache'
        first = pdf_prepare.prepare_pdf(source, self.root / 'n1', size_policy='fit',
                                        cache_dir=cache, original_name='第一次/协议.pdf',
                                        filename_prefix='原件0001_第一次')
        self.assertFalse(first['cache_hit'])
        second = pdf_prepare.prepare_pdf(source, self.root / 'n2', size_policy='fit',
                                         cache_dir=cache, original_name='第二次/协议.pdf',
                                         filename_prefix='原件0002_第二次')
        self.assertTrue(second['cache_hit'])
        # Names come from this call, not from the cached manifest.
        self.assertEqual(second['original'], '第二次/协议.pdf')
        self.assertIn('原件0002_第二次_0001-0001.pdf', Path(second['parts'][0]['file']).name)
        self.assertNotIn('第一次', second['parts'][0]['file'])
        self.assertTrue(Path(second['parts'][0]['file']).is_file())
        self.assertEqual(second['parts'][0]['sha256'], first['parts'][0]['sha256'])

    def test_pdf_cache_stores_only_whitelisted_content(self):
        source = self.source / '协议及开户证明.pdf'
        cache = self.root / 'cache'
        pdf_prepare.prepare_pdf(source, self.root / 'w0', size_policy='fit', cache_dir=cache,
                                original_name='真实原件/协议.pdf', filename_prefix='原件0007_协议')
        folder = next(p for p in (cache / 'pdf-parts').iterdir() if p.is_dir())
        payload = read_json(folder / 'manifest.json')
        self.assertEqual(set(payload), set(pdf_prepare.CACHE_FIELDS))
        for forbidden in ('original', 'original_name', 'filename_prefix', 'content_verified',
                          'verification_method', 'cache_hit', 'note', 'timings'):
            self.assertNotIn(forbidden, payload)
        # Volume names are fixed ordinals, never the caller's prefix.
        self.assertEqual([r['file'] for r in payload['parts']], ['part_0001.pdf'])
        self.assertTrue((folder / 'part_0001.pdf').is_file())
        self.assertEqual(sorted(p.name for p in folder.glob('*.pdf')), ['part_0001.pdf'])
        self.assertEqual(payload['original_sha256'], sha(source))

    def test_pdf_cache_hit_revalidates_every_field(self):
        source = self.source / '协议及开户证明.pdf'
        cache = self.root / 'cache'
        pdf_prepare.prepare_pdf(source, self.root / 'c0', size_policy='fit', cache_dir=cache)
        folder = next(p for p in (cache / 'pdf-parts').iterdir() if p.is_dir())
        payload = read_json(folder / 'manifest.json')
        # 1) A different max_bytes must miss.
        self.assertFalse(pdf_prepare.prepare_pdf(
            source, self.root / 'c-max', size_policy='fit', cache_dir=cache,
            max_bytes=pdf_prepare.MAX_BYTES - 1)['cache_hit'])
        # 2) A wrong recorded page range must miss.
        broken = copy.deepcopy(payload)
        broken['parts'][0]['original_to'] = 2
        write_json(folder / 'manifest.json', broken)
        self.assertFalse(pdf_prepare.prepare_pdf(
            source, self.root / 'c-range', size_policy='fit', cache_dir=cache)['cache_hit'])
        # 3) upload_pages must equal original_to - original_from + 1.
        broken = copy.deepcopy(payload)
        broken['parts'][0]['upload_pages'] = 2
        write_json(folder / 'manifest.json', broken)
        self.assertFalse(pdf_prepare.prepare_pdf(
            source, self.root / 'c-pages', size_policy='fit', cache_dir=cache)['cache_hit'])
        # 4) A stale original hash must miss.
        broken = copy.deepcopy(payload)
        broken['original_sha256'] = '0' * 64
        write_json(folder / 'manifest.json', broken)
        self.assertFalse(pdf_prepare.prepare_pdf(
            source, self.root / 'c-hash', size_policy='fit', cache_dir=cache)['cache_hit'])
        # 5) A stale physical page count must miss.
        broken = copy.deepcopy(payload)
        broken['physical_pages'] = 99
        write_json(folder / 'manifest.json', broken)
        self.assertFalse(pdf_prepare.prepare_pdf(
            source, self.root / 'c-phys', size_policy='fit', cache_dir=cache)['cache_hit'])
        # 6) A missing volume file must miss and be rebuilt.
        write_json(folder / 'manifest.json', payload)
        next(folder.glob('*.pdf')).unlink()
        rebuilt = pdf_prepare.prepare_pdf(source, self.root / 'c-missing', size_policy='fit',
                                          cache_dir=cache)
        self.assertFalse(rebuilt['cache_hit'])
        self.assertEqual(rebuilt['parts'][0]['sha256'], payload['parts'][0]['sha256'])

    def test_pdf_cache_survives_malformed_entries(self):
        source = self.source / '协议及开户证明.pdf'
        cache = self.root / 'cache'
        pdf_prepare.prepare_pdf(source, self.root / 'm0', size_policy='fit', cache_dir=cache)
        folder = next(p for p in (cache / 'pdf-parts').iterdir() if p.is_dir())
        good = read_json(folder / 'manifest.json')
        corruptions = [
            b'not json at all',
            b'[]',
            b'null',
            b'"text"',
            json.dumps({**good, 'parts': None}).encode('utf-8'),
            json.dumps({**good, 'parts': []}).encode('utf-8'),
            json.dumps({**good, 'parts': [None]}).encode('utf-8'),
            json.dumps({**good, 'parts': [{'file': 'part_0001.pdf'}]}).encode('utf-8'),
            json.dumps({**good, 'max_bytes': '90000000'}).encode('utf-8'),
            json.dumps({**good, 'physical_pages': None}).encode('utf-8'),
            json.dumps({k: v for k, v in good.items() if k != 'parts'}).encode('utf-8'),
            json.dumps({**good, 'unexpected': 1}).encode('utf-8'),
        ]
        for index, blob in enumerate(corruptions):
            (folder / 'manifest.json').write_bytes(blob)
            try:
                report = pdf_prepare.prepare_pdf(source, self.root / f'bad-{index:02d}',
                                                 size_policy='fit', cache_dir=cache)
            except Exception as exc:  # noqa: BLE001 - the point is "never raises"
                self.fail(f'损坏条目 #{index} 抛了异常: {type(exc).__name__}: {exc}')
            self.assertFalse(report['cache_hit'], f'损坏条目 #{index} 被当成命中')
            self.assertEqual(report['parts'][0]['sha256'], good['parts'][0]['sha256'])
            write_json(folder / 'manifest.json', good)

    def test_pdf_cache_survives_a_volume_that_is_not_a_pdf(self):
        # A cached volume that matches its recorded bytes/hash but cannot be opened
        # as a PDF must be a miss (pymupdf raises FileDataError, a RuntimeError).
        source = self.source / '协议及开户证明.pdf'
        cache = self.root / 'cache'
        pdf_prepare.prepare_pdf(source, self.root / 'nb0', size_policy='fit', cache_dir=cache)
        folder = next(p for p in (cache / 'pdf-parts').iterdir() if p.is_dir())
        payload = read_json(folder / 'manifest.json')
        stored = folder / 'part_0001.pdf'
        stored.write_bytes(b'%PDF-1.4\nthis is not really a pdf\n')
        forged = copy.deepcopy(payload)
        forged['parts'][0]['bytes'] = stored.stat().st_size
        forged['parts'][0]['sha256'] = sha(stored)
        write_json(folder / 'manifest.json', forged)
        report = pdf_prepare.prepare_pdf(source, self.root / 'nb1', size_policy='fit',
                                         cache_dir=cache)
        self.assertFalse(report['cache_hit'])
        self.assertEqual(Path(report['parts'][0]['file']).read_bytes(), source.read_bytes())

    def test_pdf_cache_store_replaces_a_plain_file_on_the_key(self):
        # A junk *file* squatting on the entry path must be removed with unlink();
        # an rmtree-only publish would raise and lose the whole batch.
        source = self.source / '协议及开户证明.pdf'
        cache = self.root / 'cache'
        first = pdf_prepare.prepare_pdf(source, self.root / 'k0', size_policy='fit',
                                        cache_dir=cache)
        self.assertFalse(first['cache_hit'])
        root = cache / 'pdf-parts'
        entry = next(p for p in root.iterdir() if p.is_dir())
        shutil.rmtree(entry)
        entry.write_bytes(b'i am a stray file')
        report = pdf_prepare.prepare_pdf(source, self.root / 'k1', size_policy='fit',
                                         cache_dir=cache)
        self.assertFalse(report['cache_hit'])
        self.assertTrue(entry.is_dir())
        self.assertTrue((entry / 'manifest.json').is_file())
        hit = pdf_prepare.prepare_pdf(source, self.root / 'k2', size_policy='fit',
                                      cache_dir=cache)
        self.assertTrue(hit['cache_hit'])
        self.assertEqual(hit['verification_method'], 'cache-byte-identical')

    def test_pdf_cache_store_failure_keeps_the_previous_entry(self):
        # A failed publish must not leave the cache empty: the old entry is restored.
        source = self.source / '协议及开户证明.pdf'
        cache = self.root / 'cache'
        pdf_prepare.prepare_pdf(source, self.root / 'p0', size_policy='fit', cache_dir=cache)
        folder = next(p for p in (cache / 'pdf-parts').iterdir() if p.is_dir())
        before = read_json(folder / 'manifest.json')
        real_replace = os.replace

        def failing_replace(src, dst):
            if Path(src).name.endswith('.tmp'):
                raise OSError('模拟发布失败')
            return real_replace(src, dst)

        with patch.object(pdf_prepare.os, 'replace', side_effect=failing_replace):
            with self.assertRaises(OSError):
                pdf_prepare.prepare_pdf(source, self.root / 'p1', size_policy='fit',
                                        cache_dir=cache)
        self.assertTrue(folder.is_dir())
        self.assertEqual(read_json(folder / 'manifest.json'), before)
        self.assertFalse([p for p in (cache / 'pdf-parts').iterdir() if p.name.endswith('.old')])
        self.assertTrue(pdf_prepare.prepare_pdf(
            source, self.root / 'p2', size_policy='fit', cache_dir=cache)['cache_hit'])

    def test_pdf_cache_lock_file_must_not_be_a_link(self):
        source = self.source / '协议及开户证明.pdf'
        cache = self.root / 'cache'
        pdf_prepare.prepare_pdf(source, self.root / 'l0', size_policy='fit', cache_dir=cache)
        root = cache / 'pdf-parts'
        entry = next(p for p in root.iterdir() if p.is_dir())
        lock = root / (entry.name + '.lock')
        lock.unlink(missing_ok=True)
        outside = self.root / 'outside.lock'
        outside.write_bytes(b'0')
        if not self._link_file(outside, lock):
            self.skipTest('本机不允许创建文件符号链接')
        with self.assertRaisesRegex(ValueError, '缓存锁'):
            pdf_prepare.prepare_pdf(source, self.root / 'l1', size_policy='fit',
                                    cache_dir=cache)

    def test_pdf_cache_lookup_takes_the_same_key_lock(self):
        # A reader must not observe the delete-and-replace window of a publish, so
        # the lookup refuses to read while the key lock is held.
        source = self.source / '协议及开户证明.pdf'
        cache = self.root / 'cache'
        pdf_prepare.prepare_pdf(source, self.root / 'c0', size_policy='fit', cache_dir=cache)
        root = cache / 'pdf-parts'
        entry = next(p for p in root.iterdir() if p.is_dir())
        key = pdf_prepare._cache_key(sha(source), size_policy='fit', mode='balanced',
                                     max_bytes=pdf_prepare.MAX_BYTES, dpi=200, quality=85,
                                     verification='auto')
        self.assertEqual(entry.name, key)
        out = self.root / 'c1'
        out.mkdir()
        with pdf_prepare._CacheLock(entry, wait=0):
            miss = pdf_prepare._cache_lookup(
                root, key, out, source=source, original_hash=sha(source), page_count=1,
                max_bytes=pdf_prepare.MAX_BYTES, prefix='p', original_name=None,
                size_policy='fit', requested_mode='balanced', dpi=200, quality=85,
                verification='auto', stats=pdf_prepare.Stats())
        self.assertIsNone(miss)
        hit = pdf_prepare._cache_lookup(
            root, key, out, source=source, original_hash=sha(source), page_count=1,
            max_bytes=pdf_prepare.MAX_BYTES, prefix='p', original_name=None,
            size_policy='fit', requested_mode='balanced', dpi=200, quality=85,
            verification='auto', stats=pdf_prepare.Stats())
        self.assertIsNotNone(hit)
        self.assertTrue(hit['cache_hit'])

    def test_pdf_cache_entry_must_match_this_request_parameters(self):
        # A structurally valid entry sitting on this key path must still miss when
        # its size_policy/mode/dpi/quality/verification differ from this request.
        source = self.source / '协议及开户证明.pdf'
        cache = self.root / 'cache'
        pdf_prepare.prepare_pdf(source, self.root / 'r0', mode='balanced', size_policy='compact',
                                dpi=200, quality=85, verification='auto', cache_dir=cache)
        root = cache / 'pdf-parts'
        balanced_key = pdf_prepare._cache_key(
            sha(source), size_policy='compact', mode='balanced',
            max_bytes=pdf_prepare.MAX_BYTES, dpi=200, quality=85, verification='auto')
        self.assertTrue((root / balanced_key).is_dir())
        other_key = pdf_prepare._cache_key(
            sha(source), size_policy='compact', mode='lossless',
            max_bytes=pdf_prepare.MAX_BYTES, dpi=300, quality=85, verification='strict')
        shutil.copytree(root / balanced_key, root / other_key)
        payload = read_json(root / other_key / 'manifest.json')
        self.assertFalse(pdf_prepare._valid_cache_entry(
            payload, original_hash=sha(source), page_count=1,
            max_bytes=pdf_prepare.MAX_BYTES, size_policy='compact',
            requested_mode='lossless', dpi=300, quality=85, verification='strict'))
        report = pdf_prepare.prepare_pdf(source, self.root / 'r1', mode='lossless',
                                         size_policy='compact', dpi=300, quality=85,
                                         verification='strict', cache_dir=cache)
        self.assertFalse(report['cache_hit'])
        self.assertEqual((report['requested_mode'], report['dpi'], report['verification']),
                         ('lossless', 300, 'strict'))
        rebuilt = read_json(root / other_key / 'manifest.json')
        self.assertEqual((rebuilt['requested_mode'], rebuilt['dpi'], rebuilt['verification']),
                         ('lossless', 300, 'strict'))
        self.assertEqual(rebuilt['size_policy'], 'compact')

    def test_pdf_cache_lookup_locks_before_checking_the_entry(self):
        # The reader must take the key lock before it decides the folder/manifest
        # is absent: a publish finishing during the wait would otherwise be missed.
        source = self.source / '协议及开户证明.pdf'
        seed_cache = self.root / 'seed-cache'
        pdf_prepare.prepare_pdf(source, self.root / 'seed', size_policy='fit',
                                cache_dir=seed_cache)
        seeded = next(p for p in (seed_cache / 'pdf-parts').iterdir() if p.is_dir())
        key = pdf_prepare._cache_key(sha(source), size_policy='fit', mode='balanced',
                                     max_bytes=pdf_prepare.MAX_BYTES, dpi=200, quality=85,
                                     verification='auto')
        root = self.root / 'cache' / 'pdf-parts'
        root.mkdir(parents=True)
        out = self.root / 'locked-out'
        out.mkdir()

        class PublishingLock:
            def __init__(self, folder, **kwargs):
                self.folder = Path(folder)

            def __enter__(self):
                entered.append(self.folder)
                shutil.copytree(seeded, self.folder)  # publish while reader waits
                return self

            def __exit__(self, *exc):
                return False

        entered = []
        with patch.object(pdf_prepare, '_CacheLock', PublishingLock):
            hit = pdf_prepare._cache_lookup(
                root, key, out, source=source, original_hash=sha(source), page_count=1,
                max_bytes=pdf_prepare.MAX_BYTES, prefix='p', original_name=None,
                size_policy='fit', requested_mode='balanced', dpi=200, quality=85,
                verification='auto', stats=pdf_prepare.Stats())
        self.assertIsNotNone(hit)
        self.assertTrue(hit['cache_hit'])
        self.assertEqual(entered, [root / key])

        class QuietLock(PublishingLock):
            def __enter__(self):
                entered.append(self.folder)
                return self

        missing_key = pdf_prepare._cache_key(sha(source), size_policy='fit', mode='balanced',
                                             max_bytes=pdf_prepare.MAX_BYTES - 1, dpi=200,
                                             quality=85, verification='auto')
        self.assertFalse((root / missing_key).exists())
        entered.clear()
        with patch.object(pdf_prepare, '_CacheLock', QuietLock):
            miss = pdf_prepare._cache_lookup(
                root, missing_key, out, source=source, original_hash=sha(source), page_count=1,
                max_bytes=pdf_prepare.MAX_BYTES - 1, prefix='p', original_name=None,
                size_policy='fit', requested_mode='balanced', dpi=200, quality=85,
                verification='auto', stats=pdf_prepare.Stats())
        self.assertIsNone(miss)
        self.assertEqual(entered, [root / missing_key])

    def test_pdf_cache_rejects_overlapping_or_linked_cache_dir(self):
        source = self.source / '协议及开户证明.pdf'
        with self.assertRaisesRegex(ValueError, '互不包含'):
            pdf_prepare.prepare_pdf(source, self.root / 'o1', size_policy='fit',
                                    cache_dir=self.source)
        with self.assertRaisesRegex(ValueError, '互不包含'):
            pdf_prepare.prepare_pdf(source, self.root / 'o2', size_policy='fit',
                                    cache_dir=self.root / 'o2')
        linked = self.root / 'linked-cache'
        if not self._link_dir(self.root, linked):
            self.skipTest('本机不允许创建目录符号链接或目录联接')
        self.assertTrue(linked.exists())
        with self.assertRaisesRegex(ValueError, '符号链接'):
            pdf_prepare.prepare_pdf(source, self.root / 'o3', size_policy='fit',
                                    cache_dir=linked)

    def test_pdf_missing_path_is_not_a_link_and_prepare_still_writes(self):
        # A path that does not exist yet must not be classified as a junction:
        # Python 3.11 has no Path.is_junction, and a FileNotFoundError from lstat
        # would otherwise reject every brand-new output directory and cache key.
        source = self.source / '协议及开户证明.pdf'
        cache = self.root / 'fresh-cache'
        out = self.root / 'fresh-out'
        with patch.object(pdf_prepare.Path, 'is_junction', None, create=True):
            # No Path.is_junction at all: the lstat fallback decides.
            self.assertFalse(pdf_prepare._is_link(out))
            self.assertFalse(pdf_prepare._is_link(cache / 'pdf-parts' / ('0' * 64)))
            self.assertFalse(out.exists())
            report = pdf_prepare.prepare_pdf(source, out, size_policy='fit', cache_dir=cache)
        self.assertFalse(report['cache_hit'])
        self.assertTrue(out.is_dir())
        self.assertTrue(any((cache / 'pdf-parts').iterdir()))
        self.assertTrue(report['parts'][0]['file'].endswith('.pdf'))

    def test_pdf_is_link_detects_junction_without_path_is_junction(self):
        # Python 3.11 and earlier have no Path.is_junction; the lstat reparse
        # attributes must still classify a junction/mount point as a link.
        import stat
        from types import SimpleNamespace
        if os.name != 'nt':
            self.skipTest('Windows junction 检测仅在本机可验')

        class LegacyPath:
            def __init__(self, value):
                self.value = value

            def is_symlink(self):
                return False

        reparse = getattr(stat, 'FILE_ATTRIBUTE_REPARSE_POINT', 0x400)
        mount = getattr(stat, 'IO_REPARSE_TAG_MOUNT_POINT', 0xA0000003)
        with patch.object(pdf_prepare, 'Path', LegacyPath):
            with patch.object(pdf_prepare.os, 'lstat',
                              return_value=SimpleNamespace(st_file_attributes=reparse,
                                                           st_reparse_tag=mount)):
                self.assertTrue(pdf_prepare._is_link(self.root / 'junction'))
            with patch.object(pdf_prepare.os, 'lstat',
                              return_value=SimpleNamespace(st_file_attributes=0,
                                                           st_reparse_tag=0)):
                self.assertFalse(pdf_prepare._is_link(self.root / 'plain'))

    def test_pdf_rejects_linked_source_and_output(self):
        source = self.source / '协议及开户证明.pdf'
        linked_source = self.root / 'source-link.pdf'
        if not self._link_file(source, linked_source):
            self.skipTest('本机不允许创建文件符号链接')
        with self.assertRaisesRegex(ValueError, '符号链接'):
            pdf_prepare.prepare_pdf(linked_source, self.root / 'ls', size_policy='fit')
        target = self.root / 'real-out'
        target.mkdir()
        linked_out = self.root / 'out-link'
        if not self._link_dir(target, linked_out):
            self.skipTest('本机不允许创建目录符号链接或目录联接')
        with self.assertRaisesRegex(ValueError, '符号链接'):
            pdf_prepare.prepare_pdf(source, linked_out, size_policy='fit')

    def test_pdf_cache_rejects_linked_volume_inside_cache(self):
        source = self.source / '协议及开户证明.pdf'
        cache = self.root / 'cache-link'
        pdf_prepare.prepare_pdf(source, self.root / 'l0', size_policy='fit', cache_dir=cache)
        folder = next(p for p in (cache / 'pdf-parts').iterdir() if p.is_dir())
        payload = read_json(folder / 'manifest.json')
        victim = self.root / 'outside.pdf'
        shutil.copy2(source, victim)
        stored = folder / Path(payload['parts'][0]['file']).name
        stored.unlink()
        if not self._link_file(victim, stored):
            self.skipTest('本机不允许创建文件符号链接')
        # A link at the cached volume is refused: it is rebuilt, not followed.
        rebuilt = pdf_prepare.prepare_pdf(source, self.root / 'l1', size_policy='fit',
                                          cache_dir=cache)
        self.assertFalse(rebuilt['cache_hit'])
        self.assertFalse(stored.is_symlink())
        self.assertEqual(rebuilt['parts'][0]['sha256'], payload['parts'][0]['sha256'])

    @staticmethod
    def _link_dir(target, link):
        try:
            os.symlink(target, link, target_is_directory=True)
            return True
        except (OSError, NotImplementedError):
            pass
        if os.name != 'nt':
            return False
        result = subprocess.run(['cmd', '/c', 'mklink', '/J', str(link), str(target)],
                                capture_output=True, text=True)
        return result.returncode == 0 and link.exists()

    @staticmethod
    def _link_file(target, link):
        try:
            os.symlink(target, link)
            return True
        except (OSError, NotImplementedError):
            return False

    def test_pdf_aes_empty_password_is_rejected(self):
        # needs_pass is 0 for an AES file with an empty user password.
        source = self.root / 'aes.pdf'
        with pymupdf.open() as doc:
            doc.new_page().insert_text((40, 40), 'SECRET')
            doc.save(source, encryption=pymupdf.PDF_ENCRYPT_AES_256,
                     owner_pw='owner', user_pw='')
        with pymupdf.open(source) as doc:
            self.assertFalse(doc.needs_pass)
            self.assertNotEqual(doc.xref_get_key(-1, 'Encrypt')[0], 'null')
        for policy in ('fit', 'compact'):
            with self.assertRaisesRegex(ValueError, '加密'):
                pdf_prepare.prepare_pdf(source, self.root / f'aes-{policy}', size_policy=policy)

    def test_pdf_with_encryption_note_key_is_not_rejected(self):
        # A legal PDF may carry an unrelated /EncryptionNote string. A substring
        # test for '/Encrypt' would reject it; the exact trailer key must not.
        clean = self.root / 'clean.pdf'
        with pymupdf.open() as doc:
            doc.new_page().insert_text((40, 40), 'LEGAL PAGE')
            doc.save(clean)
        noted = self.root / 'noted.pdf'
        data = clean.read_bytes().replace(b'/Size ', b'/EncryptionNote (note only) /Size ', 1)
        self.assertIn(b'/EncryptionNote', data)
        noted.write_bytes(data)
        with pymupdf.open(noted) as doc:
            self.assertEqual(doc.xref_get_key(-1, 'Encrypt'), ('null', 'null'))
            self.assertIn('/EncryptionNote', doc.pdf_trailer())
        report = pdf_prepare.prepare_pdf(noted, self.root / 'noted-out', size_policy='fit')
        self.assertEqual(report['physical_pages'], 1)
        self.assertEqual(report['selected_mode'], 'original')
        self.assertEqual(report['parts'][0]['sha256'], sha(noted))

    def test_pdf_fit_over_limit_fallback_keeps_lossless_pixel_check(self):
        from PIL import Image
        import io
        import random
        generator = random.Random(11)
        source = self.root / 'fallback.pdf'
        with pymupdf.open() as doc:
            for n in range(2):
                image = Image.frombytes('RGB', (700, 700), generator.randbytes(700 * 700 * 3))
                stream = io.BytesIO()
                image.save(stream, format='JPEG', quality=95)
                page = doc.new_page(width=350, height=400)
                page.insert_image(pymupdf.Rect(20, 50, 320, 350), stream=stream.getvalue())
            doc.save(source, deflate=False, garbage=0)
        # The lossless rewrite fits, so this is the single-part fallback path.
        report = pdf_prepare.prepare_pdf(source, self.root / 'fallback-out', size_policy='fit',
                                         max_bytes=source.stat().st_size - 1)
        self.assertEqual(len(report['parts']), 1)
        self.assertEqual(report['verification_method'], 'lossless-fit')
        self.assertGreater(report['pixmap_calls'], 0)
        self.assertTrue(report['content_verified'])

    def test_pdf_fit_auto_does_not_claim_verified_without_pixel_check(self):
        from PIL import Image
        import io
        import random
        generator = random.Random(13)
        source = self.root / 'auto-check.pdf'
        with pymupdf.open() as doc:
            for n in range(2):
                image = Image.frombytes('RGB', (600, 600), generator.randbytes(600 * 600 * 3))
                stream = io.BytesIO()
                image.save(stream, format='JPEG', quality=95)
                page = doc.new_page(width=350, height=400)
                page.insert_image(pymupdf.Rect(20, 50, 320, 350), stream=stream.getvalue())
            doc.save(source, deflate=False, garbage=0)
        report = pdf_prepare.prepare_pdf(source, self.root / 'auto-out', size_policy='fit',
                                         max_bytes=source.stat().st_size - 1)
        # Whatever the selected mode, the fallback must have rendered pages.
        self.assertGreater(report['pixmap_calls'], 0)
        self.assertNotEqual(report['verification_method'], 'sha256-copy')

    def test_pdf_policy_defaults_keep_compact_for_standalone_tool(self):
        source = self.source / '协议及开户证明.pdf'
        report = pdf_prepare.prepare_pdf(source, self.root / 'default')
        self.assertEqual(report['size_policy'], 'compact')
        self.assertEqual(report['verification'], 'auto')
        self.assertFalse(report['cache_hit'])
        self.assertIn(report['verification_method'], {'pixel-72dpi', 'lossless-fit'})

    def test_automation_cli_accepts_pdf_policy_flags(self):
        args = automation.parser().parse_args(
            self.argv + ['--pdf-policy', 'fit', '--pdf-verification', 'strict',
                         '--pdf-cache-dir', str(self.root / 'cache')])
        self.assertEqual(args.pdf_policy, 'fit')
        self.assertEqual(args.pdf_verification, 'strict')
        self.assertEqual(args.pdf_cache_dir, self.root / 'cache')
        self.assertEqual(automation.parser().parse_args(self.argv).pdf_policy, 'fit')

    def test_attachments_pass_fit_policy_and_expected_hash(self):
        args = automation.parser().parse_args(self.argv)
        pipeline = automation.Pipeline(args)
        snapshot = {'root': str(self.source), 'pdf_pages': {'协议及开户证明.pdf': 1},
                    'files': [{'file': '协议及开户证明.pdf',
                               'sha256': sha(self.source / '协议及开户证明.pdf')}]}
        folder = self.root / 'attachments'
        folder.mkdir()
        prepared = {'batch_work': str(self.root / 'batch-work')}
        batch_work = self.root / 'batch-work'
        batch_work.mkdir()
        (batch_work / 'fact_audit_report.md').write_text('合成核查底稿', encoding='utf-8')
        result = pipeline.attachments(folder, snapshot, prepared)
        mapping = result['mapping'][0]
        self.assertEqual(mapping['size_policy'], 'fit')
        self.assertEqual((mapping['trial_writes'], mapping['pixmap_calls']), (0, 0))
        self.assertEqual(mapping['parts'][0]['sha256'], snapshot['files'][0]['sha256'])
        self.assertEqual(result['files'][0], mapping['parts'][0]['file'])
        self.assertEqual(len(result['files']), 2)

    def test_local_entry_uses_config_and_unique_run_directories(self):
        config = {'source_root': str(self.source), 'output_root': str(self.root / 'results'),
                  'evidence_root': str(self.root / 'evidence'), 'project_profile_file': str(self.profile)}
        a = run_local_audit.build_command(self.source, config, references=[])
        b = run_local_audit.build_command(self.source, config, references=[])
        first, second = automation.parser().parse_args(a), automation.parser().parse_args(b)
        self.assertNotEqual(first.work, second.work)
        self.assertTrue(first.out.is_relative_to(self.root / 'results'))
        self.assertEqual(first.profile, self.profile)

    def test_existing_gemini_format_repaired_without_changing_original(self):
        args = automation.parser().parse_args(self.argv)
        original = self.root / 'existing.md'
        original.write_text('已有Gemini报告：开户资料尚需核对。', encoding='utf-8')
        args.gemini_result = original
        pipeline = automation.Pipeline(args)
        folder = self.root / 'normalize'
        folder.mkdir()
        structured = {'batch': '东段第一批', 'findings': [], 'unreviewed': ['原报告缺少来源定位，需独立回源']}
        before = sha(original)
        with patch.object(automation, 'call_codex', return_value=structured) as model:
            result = pipeline.gemini(folder, {'batch': '东段第一批'}, {'files': []})
        self.assertEqual(model.call_args.args[1], review.GEMINI_SCHEMA)
        self.assertEqual(read_json(result['file']), structured)
        self.assertTrue(result['origin']['format_normalized_by_codex'])
        self.assertEqual(sha(original), before)

    def test_browser_timeout_resumes_original_url_without_attachments(self):
        args = automation.parser().parse_args(self.argv)
        pipeline = automation.Pipeline(args)
        old_output = self.root / 'old' / 'response.md'
        old_meta = old_output.with_suffix('.meta.json')
        write_json(old_meta, {'status': 'timeout', 'final_sent': True, 'url': 'https://gemini.google.com/app/abcdef123456'})
        pipeline.state = {'gemini_checkpoint': str(old_output)}
        folder = self.root / 'browser-resume'
        folder.mkdir()
        def process(command, directory, **kwargs):
            self.assertIn('--resume-url', command)
            self.assertNotIn('--prompt-file', command)
            self.assertNotIn('original-attachment.pdf', command)
            old_output.write_text(json.dumps({'batch': '东段第一批', 'findings': [], 'unreviewed': []}, ensure_ascii=False), encoding='utf-8')
            write_json(old_meta, {'status': 'completed', 'final_sent': True, 'url': 'https://gemini.google.com/app/abcdef123456', 'skipped': []})
        with patch.object(automation, 'run_process', side_effect=process):
            result = pipeline.gemini(folder, {'batch': '东段第一批'}, {'files': ['original-attachment.pdf']})
        self.assertEqual(read_json(result['file'])['batch'], '东段第一批')

    def test_receipt_only_checkpoint_never_becomes_final_review(self):
        args = automation.parser().parse_args(self.argv)
        pipeline = automation.Pipeline(args)
        old_output = self.root / 'old' / 'response.md'
        write_json(old_output.with_suffix('.meta.json'), {'status': 'timeout', 'final_sent': False,
                   'submitted_group': 1, 'url': 'https://gemini.google.com/app/abcdef123456'})
        pipeline.state = {'gemini_checkpoint': str(old_output)}
        folder = self.root / 'receipt-resume'
        folder.mkdir()
        with patch.object(automation, 'run_process') as process:
            with self.assertRaises(automation.Pending):
                pipeline.gemini(folder, {'batch': '东段第一批'}, {'files': []})
        process.assert_not_called()

    def test_group_review_resumes_only_unfinished_group(self):
        args = automation.parser().parse_args(self.argv + ['--review-group-size', '1'])
        pipeline = automation.Pipeline(args)
        pipeline.state = {'review_fragments': {}}
        snapshot = {'root': str(self.root), 'files': [
            {'file': 'source/协议及开户证明.pdf'}, {'file': 'source/土地补偿统计表.xlsx'}],
            'pdf_pages': {'source/协议及开户证明.pdf': 1}}
        index = review.EvidenceIndex(snapshot['root'], [r['file'] for r in snapshot['files']], snapshot['pdf_pages'])
        spec = read_json(self.spec)
        spec['rows'].append({**spec['rows'][0], 'id': 'SYN002'})
        expected = review.expected_checks(spec, 'PAYMENT')
        prepared = {'batch': '东段第一批', 'batch_work': str(self.root), 'preflight': str(self.root)}
        candidates = {'batch': '东段第一批', 'findings': [], 'unreviewed': []}
        calls = []
        def model(prompt, schema, directory, unused):
            n = int(directory.name.split('-')[-1])
            calls.append(n)
            pending = n == 1 and calls.count(1) == 1
            rows = [] if not n else [p for p in expected['pairs'] if p[0] == expected['objects'][n - 1]['object_id']]
            return {'batch': '东段第一批', 'input_sha256': index.digest, 'decisions': [], 'additional_findings': [],
                    'file_checks': [] if n else [{'file': f, 'status': 'reviewed', 'reason': '合成读取'} for f in index.files],
                    'page_checks': [] if n else [{'file': 'source/协议及开户证明.pdf', 'page': 1, 'status': 'reviewed', 'reason': '合成读取'}],
                    'object_checks': [{'object_id': o, 'check_id': c, 'status': 'pass', 'reason': '合成复核',
                                       'evidence': [self.evidence()]} for o, c in rows],
                    'amount_status': 'pending' if pending else 'confirmed', 'amount_updates': [],
                    'checklist_updates': [], 'unreviewed': []}
        with patch.object(automation, 'call_codex', side_effect=model):
            first = pipeline.model_review(self.root / 'first', snapshot, prepared, candidates, expected)
            second = pipeline.model_review(self.root / 'second', snapshot, prepared, candidates, expected)
        self.assertEqual(calls, [0, 1, 2, 1])
        self.assertFalse(review.verify_review(first, candidates, '东段第一批', index, expected, read_json(self.profile))['ready'])
        self.assertTrue(review.verify_review(second, candidates, '东段第一批', index, expected, read_json(self.profile))['ready'])
        truncated = copy.deepcopy(second)
        truncated['object_checks'].pop()
        with self.assertRaises(ValueError):
            review.verify_review(truncated, candidates, '东段第一批', index, expected, read_json(self.profile))
        replay = copy.deepcopy(second)
        replay['input_sha256'] = 'another input version'
        with self.assertRaises(ValueError):
            review.verify_review(replay, candidates, '东段第一批', index, expected, read_json(self.profile))


if __name__ == '__main__':
    unittest.main()
