"""Benchmark driver decisions: manifest, coverage, per-node outcomes, cold/warm, timings."""
from __future__ import annotations

import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from unittest.mock import patch

TOOLS = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(TOOLS))
import bench_performance as bench


class BenchTests(unittest.TestCase):
    def setUp(self):
        parent = os.environ.get('LAND_AUDIT_TEST_DIR')
        if not parent:
            raise RuntimeError('Set LAND_AUDIT_TEST_DIR to the current scratch session')
        self.tmp = tempfile.TemporaryDirectory(dir=parent)
        self.root = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def manifest(self, data):
        path = self.root / 'manifest.json'
        path.write_text(json.dumps(data, ensure_ascii=False), encoding='utf-8')
        return path

    # ---- manifest -------------------------------------------------------
    def test_manifest_requires_schema_and_existing_samples(self):
        path = self.manifest({'schema_version': 1, 'samples': {'pdf-small': [{'file': 'missing.pdf'}]}})
        with self.assertRaisesRegex(ValueError, '样本不存在'):
            bench.load_manifest(path)
        with self.assertRaisesRegex(ValueError, 'schema_version'):
            bench.load_manifest(self.manifest({'samples': {}}))

    def test_synthetic_sample_skips_file_existence_check(self):
        path = self.manifest({'schema_version': 1, 'samples': {
            'pdf-small': [{'file': 'fixtures/a.pdf', 'synthetic': {'pages': 2}}]}})
        self.assertEqual(bench.load_manifest(path)['schema_version'], 1)
        built = bench.build_synthetic({'file': 'fixtures/a.pdf', 'synthetic': {'pages': 2}},
                                      self.root / 'fixtures')
        self.assertTrue(built.is_file())
        self.assertTrue(built.stat().st_size > 0)

    def test_synthetic_fixture_actually_writes_text(self):
        built = bench.build_synthetic(
            {'file': 'fixtures/t.pdf', 'synthetic': {'pages': 2, 'lines': 120}},
            self.root / 'fixtures')
        import pymupdf
        with pymupdf.open(built) as document:
            self.assertEqual(len(document), 2)
            for page in document:
                self.assertIn('SYNTHETIC BENCH FIXTURE', page.get_text())
                # Paginated boxes must not silently produce a text-free page.
                self.assertGreater(len(page.get_text().splitlines()), 10)

    def test_placeholders_are_skipped_with_reason_not_zero(self):
        manifest = self.manifest({'schema_version': 1, 'samples': {}})
        work = self.root / 'work'
        work.mkdir()
        result = bench.run_tree(TOOLS.parent, manifest, {'schema_version': 1},
                                work, ['patch', 'stage1-5'], 1,
                                node_sets={'pytest': [], 'pytest-fast': []})
        for name in ('patch', 'stage1-5'):
            self.assertEqual(result['scenarios'][name]['status'], 'skipped')
            self.assertIn('尚未提供', result['scenarios'][name]['reason'])
            self.assertNotIn('metrics', result['scenarios'][name])

    def test_unknown_scenario_rejected(self):
        manifest = self.manifest({'schema_version': 1, 'samples': {}})
        with self.assertRaisesRegex(ValueError, '未知场景'):
            bench.main(['--baseline', str(TOOLS.parent), '--candidate', str(TOOLS.parent),
                        '--manifest', str(manifest), '--work-dir', str(self.root / 'w'),
                        '--scenarios', 'turbo'])

    def test_work_dir_must_be_new_and_empty(self):
        manifest = self.manifest({'schema_version': 1, 'samples': {}})
        work = self.root / 'dirty'
        work.mkdir()
        (work / 'leftover.txt').write_text('x', encoding='utf-8')
        with self.assertRaisesRegex(ValueError, '新的空目录'):
            bench.main(['--baseline', str(TOOLS.parent), '--candidate', str(TOOLS.parent),
                        '--manifest', str(manifest), '--work-dir', str(work),
                        '--scenarios', 'patch', '--skip-regression'])

    # ---- comparison -----------------------------------------------------
    def test_compare_reports_missing_counters_as_null(self):
        baseline = {'scenarios': {'pdf-fit': {'status': 'ok', 'metrics': {'cold': 2.0},
                                              'trial_writes': 6, 'pixmap_calls': 8,
                                              'reports_without_counters': 0}}}
        candidate = {'scenarios': {'pdf-fit': {'status': 'ok', 'metrics': {'cold': 1.0},
                                               'trial_writes': 0, 'pixmap_calls': 0,
                                               'reports_without_counters': 0}}}
        table = bench.compare(baseline, candidate, {})
        self.assertEqual(table['pdf-fit']['metrics']['cold']['delta_percent'], -50.0)
        self.assertEqual(table['pdf-fit']['trial_writes'], {'baseline': 6, 'candidate': 0})
        legacy = {'scenarios': {'pdf-fit': {'status': 'ok', 'metrics': {'cold': 2.0},
                                            'reports_without_counters': 2}}}
        self.assertIsNone(bench.compare(legacy, candidate, {})['pdf-fit']['trial_writes']['baseline'])

    def test_failed_scenario_is_not_compared_and_marked_failed(self):
        baseline = {'scenarios': {'pytest': {'status': 'ok', 'metrics': {'serial': 5.0}}}}
        candidate = {'scenarios': {'pytest': {'status': 'failed',
                                              'errors': [{'error': 'pytest 退出码非零'}]}}}
        table = bench.compare(baseline, candidate, {'pytest': ['a', 'b']})
        self.assertEqual(table['pytest']['status'], 'failed')
        self.assertNotIn('metrics', table['pytest'])

    def test_compare_keeps_skipped_scenarios_out_of_the_delta_table(self):
        baseline = {'scenarios': {'patch': {'status': 'skipped', 'reason': 'x'}}}
        candidate = {'scenarios': {'patch': {'status': 'skipped', 'reason': 'x'}}}
        self.assertEqual(bench.compare(baseline, candidate, {})['patch']['status'], 'skipped')

    def test_empty_shared_node_set_is_not_comparable(self):
        baseline = {'scenarios': {'pytest': {'status': 'ok', 'metrics': {'serial': 5.0}}}}
        candidate = {'scenarios': {'pytest': {'status': 'ok', 'metrics': {'serial': 3.0}}}}
        table = bench.compare(baseline, candidate, {'pytest': []})
        self.assertEqual(table['pytest']['status'], 'failed')
        self.assertIn('没有共同', table['pytest']['reason'])

    def test_matching_node_sets_compare_normally(self):
        nodes = ['t.py::a', 't.py::b']
        baseline = {'scenarios': {'pytest': {'status': 'ok', 'metrics': {'serial': 5.0},
                                             'skipped_nodes': []}}}
        candidate = {'scenarios': {'pytest': {'status': 'ok', 'metrics': {'serial': 3.0},
                                              'skipped_nodes': []}}}
        table = bench.compare(baseline, candidate, {'pytest': nodes})
        self.assertEqual(table['pytest']['metrics']['serial']['delta_percent'], -40.0)
        self.assertEqual(table['pytest']['node_count'], 2)

    def test_different_skip_sets_are_not_comparable(self):
        baseline = {'scenarios': {'pytest': {'status': 'ok', 'metrics': {'serial': 5.0},
                                             'skipped_nodes': ['t.py::needs_gemini']}}}
        candidate = {'scenarios': {'pytest': {'status': 'ok', 'metrics': {'serial': 3.0},
                                              'skipped_nodes': []}}}
        table = bench.compare(baseline, candidate, {'pytest': ['a', 'b']})
        self.assertEqual(table['pytest']['status'], 'failed')
        self.assertIn('跳过集合', table['pytest']['reason'])
        self.assertEqual(table['pytest']['skipped_only_in_baseline'], ['t.py::needs_gemini'])
        self.assertNotIn('metrics', table['pytest'])

    def test_equal_skip_sets_compare_normally(self):
        skips = ['t.py::needs_gemini']
        baseline = {'scenarios': {'pytest': {'status': 'ok', 'metrics': {'serial': 5.0},
                                             'skipped_nodes': skips}}}
        candidate = {'scenarios': {'pytest': {'status': 'ok', 'metrics': {'serial': 4.0},
                                              'skipped_nodes': skips}}}
        table = bench.compare(baseline, candidate, {'pytest': ['a', 'b']})
        self.assertEqual(table['pytest']['status'], 'ok')
        self.assertEqual(table['pytest']['skipped_count'], 1)

    def test_unpaired_cold_warm_metrics_are_not_compared(self):
        baseline = {'scenarios': {'pdf-fit': {'status': 'ok',
                                              'metrics': {'s::no-cache': 2.0}}}}
        candidate = {'scenarios': {'pdf-fit': {'status': 'ok',
                                               'metrics': {'s::warm': 1.0}}}}
        table = bench.compare(baseline, candidate, {})
        self.assertEqual(table['pdf-fit']['status'], 'failed')
        self.assertIn('冷暖分组不配对', table['pdf-fit']['reason'])

    def test_paired_cold_and_warm_are_compared_per_mode(self):
        baseline = {'scenarios': {'pdf-fit': {'status': 'ok',
                                              'metrics': {'s::cold': 2.0, 's::warm': 1.0}}}}
        candidate = {'scenarios': {'pdf-fit': {'status': 'ok',
                                               'metrics': {'s::cold': 1.0, 's::warm': 0.5}}}}
        table = bench.compare(baseline, candidate, {})
        self.assertEqual(table['pdf-fit']['metrics']['s::cold']['delta_percent'], -50.0)
        self.assertEqual(table['pdf-fit']['metrics']['s::warm']['delta_percent'], -50.0)

    # ---- coverage -------------------------------------------------------
    def test_coverage_problem_lists_differences_without_failing_the_run(self):
        coverage = {'baseline_count': 210, 'candidate_count': 238, 'shared_full_count': 210,
                    'candidate_fast_count': 111, 'shared_fast_count': 110,
                    'only_in_baseline': [], 'only_in_candidate': ['t.py::new']}
        problems = bench.coverage_problem(coverage)
        self.assertEqual(problems[0]['kind'], 'node_set_mismatch')
        self.assertEqual(problems[0]['only_in_candidate'], ['t.py::new'])
        self.assertEqual(problems[0]['shared_full_count'], 210)
        self.assertEqual(bench.coverage_problem({'only_in_baseline': [], 'only_in_candidate': []}), [])

    def test_shared_coverage_uses_intersection_and_candidate_fast_subset(self):
        base_nodes = ['t.py::a', 't.py::b', 't.py::legacy']
        cand_nodes = ['t.py::a', 't.py::b', 't.py::new']
        fast_nodes = ['t.py::a', 't.py::new']
        with patch.object(bench, 'tree_root', side_effect=lambda p: Path(p)), \
             patch.object(bench, 'collect_nodes', side_effect=lambda root, marker=None, **kw: (
                 fast_nodes if marker == 'fast' else
                 (base_nodes if str(root) == 'base' else cand_nodes))):
            node_sets, coverage = bench.shared_coverage('base', 'cand', ['pytest', 'pytest-fast'])
        self.assertEqual(node_sets['pytest'], ['t.py::a', 't.py::b'])
        self.assertEqual(node_sets['pytest-fast'], ['t.py::a'])
        self.assertEqual(coverage['only_in_candidate'], ['t.py::new'])
        self.assertEqual(coverage['shared_fast_count'], 1)

    def test_excluded_baseline_flaky_nodes_are_dropped_from_both_trees(self):
        nodes = ['t.py::stable', 't.py::flaky']
        with patch.object(bench, 'tree_root', side_effect=lambda p: Path(p)), \
             patch.object(bench, 'collect_nodes', side_effect=lambda root, marker=None, **kw: nodes):
            node_sets, coverage = bench.shared_coverage('base', 'cand', ['pytest'],
                                                        exclude=['t.py::flaky'])
        self.assertEqual(node_sets['pytest'], ['t.py::stable'])
        self.assertEqual(coverage['excluded_flaky_in_baseline'], ['t.py::flaky'])
        self.assertEqual(coverage['only_in_baseline'], [])

    # ---- per-node outcomes ---------------------------------------------
    def test_junit_outcomes_are_parsed_per_node(self):
        xml = self.root / 'junit.xml'
        xml.write_text(
            '<testsuites><testsuite name="pytest">'
            '<testcase classname="t.A" name="passes"/>'
            '<testcase classname="t.A" name="fails"><failure message="x"/></testcase>'
            '<testcase classname="t.A" name="errors"><error message="y"/></testcase>'
            '<testcase classname="t.A" name="skips"><skipped type="pytest.skip" message="z"/></testcase>'
            '</testsuite></testsuites>', encoding='utf-8')
        outcomes = bench.parse_junit(xml)
        self.assertEqual(outcomes['t.A::passes'], 'passed')
        self.assertEqual(outcomes['t.A::fails'], 'failed')
        self.assertEqual(outcomes['t.A::errors'], 'error')
        self.assertEqual(outcomes['t.A::skips'], 'skipped')

    def test_pytest_scenario_records_skipped_and_failed_nodes(self):
        with patch.object(bench, 'run_pytest_nodes', return_value={
                'seconds': 1.0, 'exit': 0, 'summary': '1 passed, 1 skipped',
                'node_count': 2, 'outcomes': {'t.A::a': 'passed', 't.A::b': 'skipped'},
                'skipped_nodes': ['t.A::b'], 'failed_nodes': [],
                'stdout_tail': [], 'stderr_tail': []}):
            result = bench.scenario_pytest(TOOLS.parent, ['t.A::a', 't.A::b'], 1,
                                           timings_root=self.root / 'timings', label='pytest')
        self.assertEqual(result['status'], 'ok')
        self.assertEqual(result['skipped_nodes'], ['t.A::b'])
        self.assertEqual(result['runs'][0]['outcomes']['t.A::a'], 'passed')

    def test_pytest_repeat_without_junit_outcomes_fails(self):
        with patch.object(bench, 'run_pytest_nodes', return_value={
                'seconds': 1.0, 'exit': 0, 'summary': '2 passed', 'node_count': 2,
                'outcomes': {}, 'skipped_nodes': [], 'failed_nodes': [],
                'stdout_tail': [], 'stderr_tail': []}):
            result = bench.scenario_pytest(TOOLS.parent, ['t.A::a', 't.A::b'], 1,
                                           timings_root=self.root / 'timings2', label='pytest')
        self.assertEqual(result['status'], 'failed')
        self.assertIn('JUnit', result['errors'][0]['error'])

    def test_pytest_repeats_with_different_node_states_fail(self):
        per_repeat = [
            {'seconds': 1.0, 'exit': 0, 'summary': '2 passed', 'node_count': 2,
             'outcomes': {'t.A::a': 'passed', 't.A::b': 'passed'},
             'skipped_nodes': [], 'failed_nodes': [], 'stdout_tail': [], 'stderr_tail': []},
            {'seconds': 1.0, 'exit': 0, 'summary': '1 passed, 1 skipped', 'node_count': 2,
             'outcomes': {'t.A::a': 'passed', 't.A::b': 'skipped'},
             'skipped_nodes': ['t.A::b'], 'failed_nodes': [], 'stdout_tail': [],
             'stderr_tail': []},
        ]
        with patch.object(bench, 'run_pytest_nodes', side_effect=per_repeat):
            result = bench.scenario_pytest(TOOLS.parent, ['t.A::a', 't.A::b'], 2,
                                           timings_root=self.root / 'timings3', label='pytest')
        self.assertEqual(result['status'], 'failed')
        self.assertIn('节点状态不一致', result['errors'][0]['error'])
        self.assertEqual(result['errors'][0]['changed_nodes'], ['t.A::b'])

    def test_cross_tree_repeat_mismatch_is_not_comparable(self):
        base_run = {'seconds': 5.0, 'exit': 0, 'outcomes': {'t.A::a': 'passed'},
                    'skipped_nodes': []}
        cand_run = {'seconds': 3.0, 'exit': 0, 'outcomes': {'t.A::a': 'skipped'},
                    'skipped_nodes': ['t.A::a']}
        baseline = {'scenarios': {'pytest': {'status': 'ok', 'metrics': {'serial': 5.0},
                                             'runs': [base_run], 'skipped_nodes': []}}}
        candidate = {'scenarios': {'pytest': {'status': 'ok', 'metrics': {'serial': 3.0},
                                              'runs': [cand_run],
                                              'skipped_nodes': ['t.A::a']}}}
        table = bench.compare(baseline, candidate, {'pytest': ['t.A::a']})
        self.assertEqual(table['pytest']['status'], 'failed')
        self.assertIn('逐节点状态不一致', table['pytest']['reason'])
        self.assertEqual(table['pytest']['mismatch']['changed_nodes'], ['t.A::a'])

    def test_different_successful_repeat_counts_are_not_comparable(self):
        baseline = {'scenarios': {'pytest': {'status': 'ok', 'metrics': {'serial': 5.0},
                                             'runs': [{'outcomes': {'a': 'passed'}}]}}}
        candidate = {'scenarios': {'pytest': {'status': 'ok', 'metrics': {'serial': 3.0},
                                              'runs': []}}}
        table = bench.compare(baseline, candidate, {'pytest': ['a']})
        self.assertEqual(table['pytest']['status'], 'failed')
        self.assertIn('成功轮数不同', table['pytest']['reason'])

    def test_regression_gate_failure_is_reported(self):
        with patch.object(bench, 'run_pytest_nodes', return_value={
                'seconds': 3.0, 'exit': 1, 'summary': '1 failed, 1 passed',
                'node_count': 2, 'outcomes': {'t.A::a': 'failed', 't.A::b': 'passed'},
                'skipped_nodes': [], 'failed_nodes': ['t.A::a'],
                'stdout_tail': ['FAILED t.A::a'], 'stderr_tail': []}):
            gate = bench.regression_gate(TOOLS.parent, ['t.A::a', 't.A::b'],
                                        test_root=self.root / 'reg')
        self.assertEqual(gate['status'], 'failed')
        self.assertEqual(gate['failed_nodes'], ['t.A::a'])
        self.assertIn('FAILED t.A::a', gate['stdout_tail'])

    def test_regression_gate_passes_on_clean_run(self):
        with patch.object(bench, 'run_pytest_nodes', return_value={
                'seconds': 3.0, 'exit': 0, 'summary': '2 passed', 'node_count': 2,
                'outcomes': {'t.A::a': 'passed', 't.A::b': 'passed'},
                'skipped_nodes': [], 'failed_nodes': [],
                'stdout_tail': [], 'stderr_tail': []}):
            gate = bench.regression_gate(TOOLS.parent, ['t.A::a', 't.A::b'],
                                        test_root=self.root / 'reg')
        self.assertEqual(gate['status'], 'ok')
        self.assertNotIn('stdout_tail', gate)

    # ---- cold/warm by observation --------------------------------------
    def test_pdf_modes_follow_reported_cache_hit(self):
        manifest = {'max_bytes': 90_000_000, 'verification': 'auto',
                    'samples': {'pdf-small': [{'file': 's.pdf', 'synthetic': {'pages': 2},
                                               'cache': True}]}}
        control = {'cache_hit': False, 'parts': [{'file': 'a'}], 'trial_writes': 0,
                   'pixmap_calls': 0, 'selected_mode': 'original',
                   'verification_method': 'sha256-copy'}
        cold = {'cache_hit': False, 'parts': [{'file': 'b'}], 'trial_writes': 0,
                'pixmap_calls': 0, 'selected_mode': 'original',
                'verification_method': 'sha256-copy'}
        warm = {'cache_hit': True, 'parts': [{'file': 'c'}], 'trial_writes': 0,
                'pixmap_calls': 0, 'selected_mode': 'original',
                'verification_method': 'cache-byte-identical'}
        work = self.root / 'pdf-work'
        work.mkdir()
        seen_cache_dirs = []

        def fake(root, source, out, **kwargs):
            seen_cache_dirs.append(kwargs.get('cache_dir'))
            index = len(seen_cache_dirs) - 1
            return {'seconds': [1.2, 1.0, 0.5][index],
                    'report': [control, cold, warm][index], 'timings': {}}

        with patch.object(bench, 'timed_pdf', side_effect=fake):
            result = bench.scenario_pdf(TOOLS.parent, self.root / 'm.json', manifest,
                                        work, 'pdf-fit', 1, extended=True)
        self.assertEqual(result['status'], 'ok')
        self.assertEqual([r['mode'] for r in result['runs']], ['no-cache', 'cold', 'warm'])
        self.assertEqual(result['modes'], ['cold', 'no-cache', 'warm'])
        warm_key = bench.sample_id({'file': 's.pdf'}, 90_000_000, 0, 'pdf-small') + '::warm'
        self.assertEqual(result['metrics'][warm_key], 0.5)
        # The warm pass reuses exactly the directory the cold pass filled.
        self.assertIsNone(seen_cache_dirs[0])
        self.assertEqual(seen_cache_dirs[1], seen_cache_dirs[2])

    def test_planned_warm_without_a_hit_is_an_error(self):
        manifest = {'max_bytes': 90_000_000, 'verification': 'auto',
                    'samples': {'pdf-small': [{'file': 's.pdf', 'synthetic': {'pages': 2},
                                               'cache': True}]}}
        miss = {'cache_hit': False, 'parts': [{'file': 'a'}], 'trial_writes': 0,
                'pixmap_calls': 0, 'selected_mode': 'original',
                'verification_method': 'sha256-copy'}
        work = self.root / 'pdf-work2'
        work.mkdir()
        with patch.object(bench, 'timed_pdf', return_value={'seconds': 1.0, 'report': miss,
                                                           'timings': {}}):
            result = bench.scenario_pdf(TOOLS.parent, self.root / 'm.json', manifest,
                                        work, 'pdf-fit', 1, extended=True)
        self.assertEqual(result['status'], 'failed')
        self.assertIn('cache_hit=false', result['errors'][0]['error'])

    def test_cold_cache_dir_is_recreated_per_repeat(self):
        manifest = {'max_bytes': 90_000_000, 'verification': 'auto',
                    'samples': {'pdf-small': [{'file': 's.pdf', 'synthetic': {'pages': 2},
                                               'cache': True}]}}
        work = self.root / 'pdf-work3'
        work.mkdir()
        dirs = []
        planned_hits = []

        def fake(root, source, out, **kwargs):
            cache_dir = kwargs.get('cache_dir')
            dirs.append(cache_dir)
            # Only the warm attempt (second use of the same dir in a repeat) hits.
            planned_hits.append(cache_dir is not None and dirs.count(cache_dir) > 1)
            stub = {'cache_hit': planned_hits[-1], 'parts': [{'file': 'a'}],
                    'trial_writes': 0, 'pixmap_calls': 0, 'selected_mode': 'original',
                    'verification_method': 'cache'}
            return {'seconds': 1.0, 'report': stub, 'timings': {}}

        with patch.object(bench, 'timed_pdf', side_effect=fake):
            result = bench.scenario_pdf(TOOLS.parent, self.root / 'm.json', manifest,
                                        work, 'pdf-fit', 2, extended=True)
        self.assertEqual(result['status'], 'ok')
        # Repeat 0 and repeat 1 never share a cold cache directory, while the warm
        # pass inside a repeat reuses that repeat's cold directory.
        self.assertIsNone(dirs[0])
        self.assertIsNone(dirs[3])
        self.assertEqual(dirs[1], dirs[2])
        self.assertEqual(dirs[4], dirs[5])
        self.assertNotEqual(dirs[1], dirs[4])

    def test_planned_cold_that_hits_is_an_error(self):
        manifest = {'max_bytes': 90_000_000, 'verification': 'auto',
                    'samples': {'pdf-small': [{'file': 's.pdf', 'synthetic': {'pages': 2},
                                               'cache': True}]}}
        work = self.root / 'pdf-cold-hit'
        work.mkdir()

        def fake(root, source, out, **kwargs):
            # The control run behaves; only the "cold" run wrongly reports a hit.
            hit = kwargs.get('cache_dir') is not None
            stub = {'cache_hit': hit, 'parts': [{'file': 'a'}], 'trial_writes': 0,
                    'pixmap_calls': 0, 'selected_mode': 'original',
                    'verification_method': 'cache-byte-identical'}
            return {'seconds': 1.0, 'report': stub, 'timings': {}}

        with patch.object(bench, 'timed_pdf', side_effect=fake):
            result = bench.scenario_pdf(TOOLS.parent, self.root / 'm.json', manifest,
                                        work, 'pdf-fit', 1, extended=True)
        self.assertEqual(result['status'], 'failed')
        reasons = ' '.join(str(entry.get('error')) for entry in result['errors'])
        self.assertIn('计划冷建缓存却报告 cache_hit=true', reasons)

    def test_control_run_with_a_hit_is_an_error(self):
        manifest = {'max_bytes': 90_000_000, 'verification': 'auto',
                    'samples': {'pdf-small': [{'file': 's.pdf', 'synthetic': {'pages': 2},
                                               'cache': False}]}}
        work = self.root / 'pdf-control-hit'
        work.mkdir()
        hit = {'cache_hit': True, 'parts': [{'file': 'a'}], 'trial_writes': 0,
               'pixmap_calls': 0, 'selected_mode': 'original',
               'verification_method': 'cache'}
        with patch.object(bench, 'timed_pdf', return_value={'seconds': 1.0, 'report': hit,
                                                           'timings': {}}):
            result = bench.scenario_pdf(TOOLS.parent, self.root / 'm.json', manifest,
                                        work, 'pdf-fit', 1, extended=True)
        self.assertEqual(result['status'], 'failed')
        self.assertIn('无缓存对照却报告 cache_hit=true', result['errors'][0]['error'])

    def test_mode_without_one_run_per_repeat_is_an_error(self):
        manifest = {'max_bytes': 90_000_000, 'verification': 'auto',
                    'samples': {'pdf-small': [{'file': 's.pdf', 'synthetic': {'pages': 2},
                                               'cache': True}]}}
        work = self.root / 'pdf-partial'
        work.mkdir()
        calls = []

        def fake(root, source, out, **kwargs):
            cache_dir = kwargs.get('cache_dir')
            calls.append(cache_dir)
            # Drop the second repeat entirely, mimicking a crashed repeat.
            if cache_dir is not None and len(calls) > 3:
                raise RuntimeError('模拟某轮未产出结果')
            hit = cache_dir is not None and calls.count(cache_dir) > 1
            stub = {'cache_hit': hit, 'parts': [{'file': 'a'}], 'trial_writes': 0,
                    'pixmap_calls': 0, 'selected_mode': 'original',
                    'verification_method': 'cache'}
            return {'seconds': 1.0, 'report': stub, 'timings': {}}

        with patch.object(bench, 'timed_pdf', side_effect=fake):
            result = bench.scenario_pdf(TOOLS.parent, self.root / 'm.json', manifest,
                                        work, 'pdf-fit', 2, extended=True)
        self.assertEqual(result['status'], 'failed')
        reasons = ' '.join(str(entry.get('error')) for entry in result['errors'])
        self.assertIn('成功轮数', reasons)

    def test_sample_identity_keeps_limit_for_same_file(self):
        self.assertEqual(bench.sample_id({'file': 'a.pdf'}, 4000000, 0, 'pdf-large'),
                         'a.pdf@4000000')
        self.assertEqual(bench.sample_id({'file': 'a.pdf', 'id': 'split-6p'}, 10, 0, 'pdf-large'),
                         'split-6p')
        manifest = {'max_bytes': 90_000_000, 'verification': 'auto',
                    'samples': {'pdf-small': [
                        {'file': 's.pdf', 'synthetic': {'pages': 1}, 'max_bytes': 5_000_000},
                        {'file': 's.pdf', 'synthetic': {'pages': 1}, 'max_bytes': 9_000_000}]}}
        work = self.root / 'pdf-limits'
        work.mkdir()

        def fake(root, source, out, **kwargs):
            stub = {'cache_hit': False, 'parts': [{'file': 'a'}], 'trial_writes': 0,
                    'pixmap_calls': 0, 'selected_mode': 'original',
                    'verification_method': 'sha256-copy'}
            return {'seconds': kwargs['max_bytes'] / 1_000_000, 'report': stub, 'timings': {}}

        with patch.object(bench, 'timed_pdf', side_effect=fake):
            result = bench.scenario_pdf(TOOLS.parent, self.root / 'm.json', manifest,
                                        work, 'pdf-fit', 1, extended=True)
        self.assertEqual(result['status'], 'ok')
        self.assertEqual(sorted(result['metrics']),
                         ['s.pdf@5000000::no-cache', 's.pdf@9000000::no-cache'])
        self.assertEqual(result['runs'][0]['max_bytes'], 5_000_000)

    # ---- stage timings --------------------------------------------------
    def test_stage_totals_only_sum_known_stage_keys(self):
        scenario = {'runs': [{'timings': {'split': 0.5, 'total': 1.5, 'noise': 99}},
                             {'timings': {'split': 0.25, 'open': 0.1}}]}
        totals = bench.collect_stage_totals(scenario)
        self.assertEqual(totals, {'split': 0.75, 'total': 1.5, 'open': 0.1})

    def test_timings_file_is_read_and_filtered(self):
        path = self.root / 'timings.json'
        path.write_text(json.dumps({'lint': 1.25, 'noise': 9}), encoding='utf-8')
        self.assertEqual(bench.read_timings(path), {'lint': 1.25, 'noise': 9})
        self.assertEqual(bench.read_timings(self.root / 'missing.json'), {})
        path.write_text('not json', encoding='utf-8')
        self.assertEqual(bench.read_timings(path), {})
        path.write_text('[]', encoding='utf-8')
        self.assertEqual(bench.read_timings(path), {})

    def test_environment_only_sets_timings_when_asked(self):
        os.environ.pop(bench.TIMINGS_ENV, None)
        self.assertNotIn(bench.TIMINGS_ENV, bench._environment())
        target = self.root / 't.json'
        self.assertEqual(bench._environment(target)[bench.TIMINGS_ENV], str(target))

    def test_stage_timings_flush_commits_only_the_delta(self):
        import stage_timings
        stage_timings.reset()
        path = self.root / 'flush.json'
        with stage_timings.stage('unit'):
            sum(range(200_000))
        stage_timings.flush(path)
        first = json.loads(path.read_text(encoding='utf-8'))
        # Flushing again without new work must not add the same segment twice.
        stage_timings.flush(path)
        again = json.loads(path.read_text(encoding='utf-8'))
        self.assertAlmostEqual(first['unit'], again['unit'], places=4)
        with stage_timings.stage('unit2'):
            sum(range(50_000))
        stage_timings.flush(path)
        merged = json.loads(path.read_text(encoding='utf-8'))
        self.assertIn('unit', merged)
        self.assertIn('unit2', merged)
        self.assertAlmostEqual(merged['unit'], first['unit'], places=4)
        # A third stage that reuses a name adds only its own new increment.
        with stage_timings.stage('unit'):
            sum(range(50_000))
        stage_timings.flush(path)
        third = json.loads(path.read_text(encoding='utf-8'))
        self.assertGreater(third['unit'], first['unit'])
        stage_timings.reset()

    def test_stage_timings_excludes_nested_children(self):
        import stage_timings
        stage_timings.reset()
        with stage_timings.stage('build'):
            with stage_timings.stage('recalc'):
                sum(range(200_000))
        snap = stage_timings.snapshot()
        # recalc is carved out of build, so the two never double count.
        self.assertGreater(snap['recalc'], 0)
        self.assertLess(snap['build'], snap['recalc'] + 0.05)
        stage_timings.reset()

    def test_stage_timings_manual_child_is_not_counted_twice(self):
        import stage_timings
        stage_timings.reset()
        with stage_timings.stage('lint'):
            started = stage_timings.begin()
            sum(range(200_000))
            stage_timings.end('lint_check', started)
        snap = stage_timings.snapshot()
        self.assertGreater(snap['lint_check'], 0)
        # The manual child was charged to its parent, so no double counting.
        self.assertLess(snap['lint'], snap['lint_check'])
        self.assertLess(snap['lint'] + snap['lint_check'], 1.0)
        stage_timings.reset()

    def test_stage_timings_reset_stage_replaces_measurement(self):
        import stage_timings
        stage_timings.reset()
        with stage_timings.stage('build'):
            sum(range(100_000))
        stage_timings.reset_stage('build')
        stage_timings.record('build', 0.25)
        self.assertAlmostEqual(stage_timings.snapshot()['build'], 0.25, places=4)
        stage_timings.reset()

    def test_stage_timings_replace_stage_keeps_parent_consistent(self):
        import stage_timings
        stage_timings.reset()
        with stage_timings.stage('publish'):
            with stage_timings.stage('build'):
                sum(range(300_000))
            stage_timings.replace_stage('build', 0.01)
        snap = stage_timings.snapshot()
        self.assertAlmostEqual(snap['build'], 0.01, places=4)
        # publish is the wall clock minus the corrected child, never negative.
        self.assertGreaterEqual(snap['publish'], 0)
        self.assertLess(snap['publish'] + snap['build'], 1.0)
        stage_timings.reset()

    def test_stage_timings_two_segments_both_reach_the_file(self):
        import stage_timings
        stage_timings.reset()
        path = self.root / 'segments.json'
        with stage_timings.stage('build'):
            sum(range(150_000))
        stage_timings.flush(path)
        first = json.loads(path.read_text(encoding='utf-8'))['build']
        with stage_timings.stage('build'):
            sum(range(150_000))
        stage_timings.flush(path)
        second = json.loads(path.read_text(encoding='utf-8'))['build']
        # The second segment is added, never dropped and never double counted.
        self.assertGreater(second, first)
        self.assertAlmostEqual(second, first * 2, delta=max(0.05, first))
        stage_timings.reset()

    def test_stage_timings_failed_write_does_not_commit(self):
        import stage_timings
        stage_timings.reset()
        blocker = self.root / 'blocked'
        blocker.write_text('not a directory', encoding='utf-8')
        with stage_timings.stage('unit'):
            sum(range(150_000))
        with self.assertRaises(OSError):
            stage_timings.flush(blocker / 'timings.json')
        # Nothing was written, so the value is still pending for the next flush.
        self.assertNotIn('unit', stage_timings.COMMITTED)
        good = self.root / 'timings-ok.json'
        stage_timings.flush(good)
        self.assertIn('unit', json.loads(good.read_text(encoding='utf-8')))
        stage_timings.reset()

    # ---- node/JUnit coverage and strict cold/warm -----------------------
    def test_node_ids_map_to_junit_classname_and_name(self):
        self.assertEqual(bench.node_to_junit_key('tools/tests/a.py::Cls::test_x'),
                         'tools.tests.a.Cls::test_x')
        self.assertEqual(bench.node_to_junit_key('tools/tests/a.py::test_y'),
                         'tools.tests.a::test_y')
        self.assertEqual(bench.node_to_junit_key('tools/tests/a.py::test_y[a-b]'),
                         'tools.tests.a::test_y[a-b]')
        self.assertEqual(bench.node_to_junit_key(r'tools\tests\a.py::Cls::test_x'),
                         'tools.tests.a.Cls::test_x')
        with self.assertRaisesRegex(ValueError, 'pytest 用例节点'):
            bench.node_to_junit_key('not-a-node')

    def test_parameterised_node_suffix_is_never_rewritten(self):
        self.assertEqual(
            bench.node_to_junit_key(r'tools\tests\a.py::Cls::test_x[p::q\r]'),
            r'tools.tests.a.Cls::test_x[p::q\r]')

        def fake_run(command, **kwargs):
            return subprocess.CompletedProcess(
                command, 0, 'tools\\tests\\a.py::Cls::test_x[p::q\\r]\n', '')

        with patch.object(bench.subprocess, 'run', side_effect=fake_run):
            nodes = bench.collect_nodes(TOOLS.parent)
        self.assertEqual(nodes, [r'tools/tests/a.py::Cls::test_x[p::q\r]'])

    def test_unknown_junit_encoding_is_a_runtime_error(self):
        with patch.object(bench.ElementTree, 'parse',
                          side_effect=LookupError('unknown encoding')):
            with self.assertRaisesRegex(RuntimeError, '解析 JUnit 失败'):
                bench.parse_junit(self.root / 'unknown-encoding.xml')

    def test_compare_never_borrows_ok_from_the_other_tree(self):
        ok_side = {'scenarios': {'pytest': {'status': 'ok', 'metrics': {'serial': 1.0}}}}
        failed_side = {'scenarios': {'pytest': {'status': 'failed',
                                                'errors': [{'error': 'x'}]}}}
        table = bench.compare(failed_side, ok_side, {'pytest': ['a']})
        self.assertEqual(table['pytest']['status'], 'failed')
        self.assertEqual(table['pytest']['baseline_status'], 'failed')
        self.assertEqual(table['pytest']['candidate_status'], 'ok')
        skipped_side = {'scenarios': {'pytest': {'status': 'skipped', 'reason': 'x'}}}
        table = bench.compare(skipped_side, ok_side, {'pytest': ['a']})
        self.assertEqual(table['pytest']['status'], 'failed')
        self.assertNotIn('metrics', table['pytest'])

    def test_regression_gate_with_no_collected_nodes_fails(self):
        gate = bench.regression_gate(TOOLS.parent, [])
        self.assertEqual(gate['status'], 'failed')
        self.assertIn('没有收集到用例节点', gate['errors'][0]['error'])

    def test_corrupt_junit_is_a_runtime_error(self):
        broken = self.root / 'broken.xml'
        broken.write_text('<testsuites><testsuite>', encoding='utf-8')
        with self.assertRaisesRegex(RuntimeError, '解析 JUnit 失败'):
            bench.parse_junit(broken)
        with self.assertRaisesRegex(RuntimeError, '解析 JUnit 失败'):
            bench.parse_junit(self.root / 'absent.xml')

    def test_run_pytest_nodes_reports_missing_and_unexpected_nodes(self):
        nodes = ['tools/tests/t.py::Cls::a', 'tools/tests/t.py::Cls::b']
        payload = ('<testsuites><testsuite>'
                   '<testcase classname="tools.tests.t.Cls" name="a"/>'
                   '<testcase classname="tools.tests.t.Other" name="z"/>'
                   '</testsuite></testsuites>')

        def fake_run(command, **kwargs):
            target = Path(next(arg.split('=', 1)[1] for arg in command
                               if arg.startswith('--junitxml=')))
            target.write_text(payload, encoding='utf-8')
            return subprocess.CompletedProcess(command, 0, '1 passed', '')

        with patch.object(bench.subprocess, 'run', side_effect=fake_run):
            result = bench.run_pytest_nodes(TOOLS.parent, nodes,
                                            report_dir=self.root / 'junit-partial')
        self.assertEqual(result['missing_nodes'], ['tools.tests.t.Cls::b'])
        self.assertEqual(result['unexpected_nodes'], ['tools.tests.t.Other::z'])

    def test_pytest_scenario_fails_when_a_requested_node_is_missing(self):
        partial = {'seconds': 1.0, 'exit': 0, 'summary': '1 passed', 'node_count': 2,
                   'outcomes': {'t.A::a': 'passed'}, 'missing_nodes': ['t.A::b'],
                   'unexpected_nodes': [], 'skipped_nodes': [], 'failed_nodes': [],
                   'stdout_tail': [], 'stderr_tail': []}
        with patch.object(bench, 'run_pytest_nodes', return_value=partial):
            result = bench.scenario_pytest(TOOLS.parent, ['t.A::a', 't.A::b'], 1,
                                           timings_root=self.root / 'tj-missing', label='pytest')
        self.assertEqual(result['status'], 'failed')
        self.assertIn('缺少请求的用例节点',
                      ' '.join(entry['error'] for entry in result['errors']))
        table = bench.compare(
            {'scenarios': {'pytest': {'status': 'ok', 'metrics': {'serial': 2.0}}}},
            {'scenarios': {'pytest': result}}, {'pytest': ['t.A::a', 't.A::b']})
        self.assertEqual(table['pytest']['status'], 'failed')

    def test_pytest_scenario_survives_a_corrupt_junit_report(self):
        with patch.object(bench, 'run_pytest_nodes',
                          side_effect=RuntimeError('解析 JUnit 失败: 模拟损坏')):
            result = bench.scenario_pytest(TOOLS.parent, ['t.A::a'], 1,
                                           timings_root=self.root / 'tj-broken', label='pytest')
        self.assertEqual(result['status'], 'failed')
        self.assertIn('解析 JUnit 失败', result['errors'][0]['error'])

    def test_regression_gate_refuses_empty_or_partial_junit(self):
        empty = {'seconds': 1.0, 'exit': 0, 'summary': '0 passed', 'node_count': 2,
                 'outcomes': {}, 'missing_nodes': ['t.A::a', 't.A::b'],
                 'unexpected_nodes': [], 'skipped_nodes': [], 'failed_nodes': [],
                 'stdout_tail': [], 'stderr_tail': []}
        with patch.object(bench, 'run_pytest_nodes', return_value=empty):
            gate = bench.regression_gate(TOOLS.parent, ['t.A::a', 't.A::b'],
                                         test_root=self.root / 'reg-empty')
        self.assertEqual(gate['status'], 'failed')
        self.assertIn('JUnit', ' '.join(entry['error'] for entry in gate['errors']))
        partial = {**empty, 'summary': '1 passed', 'outcomes': {'t.A::a': 'passed'},
                   'missing_nodes': ['t.A::b']}
        with patch.object(bench, 'run_pytest_nodes', return_value=partial):
            gate = bench.regression_gate(TOOLS.parent, ['t.A::a', 't.A::b'],
                                         test_root=self.root / 'reg-partial')
        self.assertEqual(gate['status'], 'failed')
        self.assertIn('缺少请求的用例节点',
                      ' '.join(entry['error'] for entry in gate['errors']))

    def test_regression_gate_corrupt_junit_becomes_failed_status(self):
        with patch.object(bench, 'run_pytest_nodes',
                          side_effect=RuntimeError('解析 JUnit 失败: 模拟损坏')):
            gate = bench.regression_gate(TOOLS.parent, ['t.A::a'],
                                         test_root=self.root / 'reg-broken')
        self.assertEqual(gate['status'], 'failed')
        self.assertIn('解析 JUnit 失败', gate['errors'][0]['error'])

    def test_missing_cache_hit_field_fails_the_pdf_scenario(self):
        manifest = {'max_bytes': 90_000_000, 'verification': 'auto',
                    'samples': {'pdf-small': [{'file': 's.pdf',
                                               'synthetic': {'pages': 1}}]}}
        work = self.root / 'pdf-no-hit-field'
        work.mkdir()
        stub = {'parts': [{'file': 'a'}], 'trial_writes': 0, 'pixmap_calls': 0,
                'selected_mode': 'original', 'verification_method': 'sha256-copy'}
        with patch.object(bench, 'timed_pdf',
                          return_value={'seconds': 1.0, 'report': stub, 'timings': {}}):
            result = bench.scenario_pdf(TOOLS.parent, self.root / 'm.json', manifest,
                                        work, 'pdf-fit', 1, extended=True)
        self.assertEqual(result['status'], 'failed')
        self.assertIn('布尔 cache_hit', result['errors'][0]['error'])

    def test_string_cache_hit_is_never_coerced_to_true(self):
        manifest = {'max_bytes': 90_000_000, 'verification': 'auto',
                    'samples': {'pdf-small': [{'file': 's.pdf', 'synthetic': {'pages': 1},
                                               'cache': True}]}}
        work = self.root / 'pdf-string-hit'
        work.mkdir()
        reports = [
            {'cache_hit': False, 'parts': [{'file': 'a'}], 'trial_writes': 0,
             'pixmap_calls': 0, 'selected_mode': 'original',
             'verification_method': 'sha256-copy'},
            {'cache_hit': False, 'parts': [{'file': 'a'}], 'trial_writes': 0,
             'pixmap_calls': 0, 'selected_mode': 'original',
             'verification_method': 'sha256-copy'},
            {'cache_hit': 'false', 'parts': [{'file': 'a'}], 'trial_writes': 0,
             'pixmap_calls': 0, 'selected_mode': 'original',
             'verification_method': 'cache'},
        ]
        sequence = iter(reports)

        def fake(root, source, out, **kwargs):
            return {'seconds': 1.0, 'report': next(sequence), 'timings': {}}

        with patch.object(bench, 'timed_pdf', side_effect=fake):
            result = bench.scenario_pdf(TOOLS.parent, self.root / 'm.json', manifest,
                                        work, 'pdf-fit', 1, extended=True)
        self.assertEqual(result['status'], 'failed')
        errors = [entry for entry in result['errors'] if '布尔 cache_hit' in entry['error']]
        self.assertEqual(len(errors), 1)
        self.assertEqual(errors[0]['report_cache_hit'], 'false')

    # ---- commit-aware stage timings -------------------------------------
    def test_stage_timings_total_does_not_double_count_reported_recalc(self):
        import stage_timings
        stage_timings.reset()
        state = {'now': 0.0}
        with patch.object(stage_timings.time, 'perf_counter',
                          side_effect=lambda: state['now']):
            with stage_timings.stage('total'):
                started = stage_timings.begin()
                state['now'] = 4.0
                stage_timings.end('build', started)
                stage_timings.replace_stage('build', 1.0)
                stage_timings.record_child('recalc', 3.0)
        snap = stage_timings.snapshot()
        self.assertAlmostEqual(snap['build'], 1.0, places=4)
        self.assertAlmostEqual(snap['recalc'], 3.0, places=4)
        self.assertAlmostEqual(snap['total'], 0.0, places=4)
        self.assertAlmostEqual(sum(snap.values()), 4.0, places=4)
        stage_timings.reset()

    def test_stage_timings_replace_keeps_committed_value(self):
        import stage_timings
        stage_timings.reset()
        path = self.root / 'segments-replace.json'
        state = {'now': 0.0}
        with patch.object(stage_timings.time, 'perf_counter',
                          side_effect=lambda: state['now']):
            with stage_timings.stage('build'):
                state['now'] = 1.0
            stage_timings.flush(path)
            self.assertAlmostEqual(json.loads(path.read_text(encoding='utf-8'))['build'],
                                   1.0, places=4)
            with stage_timings.stage('build'):
                state['now'] = 3.0
            stage_timings.replace_stage('build', 0.2)
            stage_timings.flush(path)
        data = json.loads(path.read_text(encoding='utf-8'))
        self.assertAlmostEqual(data['build'], 1.2, places=4)
        with self.assertRaises(RuntimeError):
            stage_timings.replace_stage('build', 0.5)
        stage_timings.reset()

    def test_stage_timings_failed_atomic_replace_keeps_existing_file(self):
        import stage_timings
        stage_timings.reset()
        path = self.root / 'atomic.json'
        state = {'now': 0.0}
        with patch.object(stage_timings.time, 'perf_counter',
                          side_effect=lambda: state['now']):
            with stage_timings.stage('build'):
                state['now'] = 1.0
            stage_timings.flush(path)
            self.assertEqual(json.loads(path.read_text(encoding='utf-8')), {'build': 1.0})
            state['now'] = 2.0
            with stage_timings.stage('inspect'):
                state['now'] = 7.0
        real_replace = stage_timings.os.replace

        def failing_replace(source, destination):
            if Path(source).name.endswith('.tmp'):
                raise OSError('模拟写盘中途失败')
            return real_replace(source, destination)

        with patch.object(stage_timings.os, 'replace', side_effect=failing_replace):
            with self.assertRaises(OSError):
                stage_timings.flush(path)
        self.assertEqual(json.loads(path.read_text(encoding='utf-8')), {'build': 1.0})
        self.assertFalse([p for p in path.parent.iterdir() if p.name.endswith('.tmp')])
        stage_timings.flush(path)
        data = json.loads(path.read_text(encoding='utf-8'))
        self.assertEqual(data, {'build': 1.0, 'inspect': 5.0})
        stage_timings.reset()

    def test_stage_timings_corrupt_existing_file_is_not_silently_emptied(self):
        import stage_timings
        stage_timings.reset()
        path = self.root / 'corrupt.json'
        path.write_text('{not json', encoding='utf-8')
        with stage_timings.stage('unit'):
            sum(range(1000))
        with self.assertRaises(RuntimeError):
            stage_timings.flush(path)
        self.assertEqual(path.read_text(encoding='utf-8'), '{not json')
        self.assertNotIn('unit', stage_timings.COMMITTED)
        stage_timings.reset()

    def test_stage_timings_whitespace_only_file_is_corrupt(self):
        import stage_timings
        stage_timings.reset()
        path = self.root / 'blank.json'
        path.write_text('   \n\t', encoding='utf-8')
        with stage_timings.stage('unit'):
            sum(range(1000))
        with self.assertRaises(RuntimeError):
            stage_timings.flush(path)
        self.assertEqual(path.read_text(encoding='utf-8'), '   \n\t')
        # A truly zero-byte file is still an empty merge target.
        path.write_text('', encoding='utf-8')
        stage_timings.flush(path)
        self.assertIn('unit', json.loads(path.read_text(encoding='utf-8')))
        stage_timings.reset()

    def test_stage_timings_flush_without_target_does_not_commit(self):
        import stage_timings
        stage_timings.reset()
        path = self.root / 'deferred.json'
        state = {'now': 0.0}
        with patch.object(stage_timings.time, 'perf_counter',
                          side_effect=lambda: state['now']):
            with patch.dict(os.environ, {bench.TIMINGS_ENV: ''}):
                with stage_timings.stage('unit'):
                    state['now'] = 0.5
                self.assertIsNone(stage_timings.flush())
        self.assertEqual(stage_timings.COMMITTED, {})
        # The deferred measurement is still pending, so the next real flush
        # writes it in full.
        stage_timings.flush(path)
        data = json.loads(path.read_text(encoding='utf-8'))
        self.assertAlmostEqual(data['unit'], 0.5, places=4)
        stage_timings.reset()

    # ---- exit codes -----------------------------------------------------
    def test_failed_main_returns_non_zero(self):
        manifest = self.manifest({'schema_version': 1, 'samples': {}})
        work = self.root / 'bench-work'
        work.mkdir()
        failing = {'root': 'x', 'scenarios': {
            'pytest': {'status': 'failed', 'errors': [{'error': 'pytest 退出码非零'}],
                       'runs': [], 'stages': {}}}}
        with patch.object(bench, 'run_tree', return_value=failing), \
             patch.object(bench, 'shared_coverage',
                          return_value=({'pytest': ['t.py::a'], 'pytest-fast': []},
                                        {'baseline_count': 1, 'candidate_count': 1,
                                         'shared_full_count': 1, 'candidate_fast_count': 0,
                                         'shared_fast_count': 0, 'only_in_baseline': [],
                                         'only_in_candidate': []})), \
             patch.object(bench, 'collect_nodes', return_value=['t.py::a']), \
             patch.object(bench, 'regression_gate', return_value={'status': 'ok'}):
            code = bench.main(['--baseline', str(TOOLS.parent), '--candidate', str(TOOLS.parent),
                               '--manifest', str(manifest), '--work-dir', str(work),
                               '--scenarios', 'pytest'])
        self.assertEqual(code, 2)

    def test_all_green_main_returns_zero(self):
        manifest = self.manifest({'schema_version': 1, 'samples': {}})
        work = self.root / 'bench-ok'
        work.mkdir()
        good = {'root': 'x', 'scenarios': {'pytest': {'status': 'ok', 'runs': [], 'stages': {},
                                                      'metrics': {'serial': 1.0},
                                                      'skipped_nodes': []}}}
        with patch.object(bench, 'run_tree', return_value=good), \
             patch.object(bench, 'shared_coverage',
                          return_value=({'pytest': ['t.py::a'], 'pytest-fast': []},
                                        {'baseline_count': 1, 'candidate_count': 1,
                                         'shared_full_count': 1, 'candidate_fast_count': 0,
                                         'shared_fast_count': 0, 'only_in_baseline': [],
                                         'only_in_candidate': []})), \
             patch.object(bench, 'collect_nodes', return_value=['t.py::a']), \
             patch.object(bench, 'regression_gate', return_value={'status': 'ok'}):
            code = bench.main(['--baseline', str(TOOLS.parent), '--candidate', str(TOOLS.parent),
                               '--manifest', str(manifest), '--work-dir', str(work),
                               '--scenarios', 'pytest'])
        self.assertEqual(code, 0)

    def test_regression_failure_makes_main_non_zero(self):
        manifest = self.manifest({'schema_version': 1, 'samples': {}})
        work = self.root / 'bench-reg'
        work.mkdir()
        good = {'root': 'x', 'scenarios': {'patch': {'status': 'skipped', 'reason': 'x'}}}
        with patch.object(bench, 'run_tree', return_value=good), \
             patch.object(bench, 'collect_nodes', return_value=['t.py::a']), \
             patch.object(bench, 'regression_gate',
                          return_value={'status': 'failed', 'failed_nodes': ['t.py::a']}):
            code = bench.main(['--baseline', str(TOOLS.parent), '--candidate', str(TOOLS.parent),
                               '--manifest', str(manifest), '--work-dir', str(work),
                               '--scenarios', 'patch'])
        self.assertEqual(code, 2)

    def test_skip_regression_flag_bypasses_the_gate(self):
        manifest = self.manifest({'schema_version': 1, 'samples': {}})
        work = self.root / 'bench-skip'
        work.mkdir()
        good = {'root': 'x', 'scenarios': {'patch': {'status': 'skipped', 'reason': 'x'}}}
        with patch.object(bench, 'run_tree', return_value=good), \
             patch.object(bench, 'collect_nodes', return_value=['t.py::a']), \
             patch.object(bench, 'regression_gate',
                          return_value={'status': 'failed'}) as gate:
            code = bench.main(['--baseline', str(TOOLS.parent), '--candidate', str(TOOLS.parent),
                               '--manifest', str(manifest), '--work-dir', str(work),
                               '--scenarios', 'patch', '--skip-regression'])
        self.assertEqual(code, 0)
        gate.assert_not_called()


if __name__ == '__main__':
    unittest.main()
