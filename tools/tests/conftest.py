"""Test layering for ``tools/tests``.

Three markers, registered in ``pytest.ini``:

* ``fast`` / ``ast`` — decision tests only (patch semantics, state machine,
  version binding, PDF split plan and within-limit pass-through, rule and format
  verdicts).  These must run in under 8 seconds and never touch Office, a
  browser, a subprocess or a real lock wait.  ``ast`` is kept as an alias so both
  spellings select the same subset.
* ``serial`` — tests that must not run concurrently: Windows file ownership and
  exclusive handles, the shared browser lock, child processes, real waiting.
* ``office_real`` — real Office/WPS acceptance entry points; skipped unless
  ``LAND_AUDIT_OFFICE_REAL=1``.

Marking is done here by stable node ids, so no test module has to import pytest
and ``python -m unittest discover -s tools/tests`` keeps working unchanged.
"""
from __future__ import annotations

import os

import pytest

# Decision tests.  Keep this list explicit: a test that starts a subprocess,
# touches a real lock or renders Office output belongs in the integration layer.
FAST_TESTS = (
    # rule and format verdicts
    'test_tree_standards.py',
    'test_wrap_check.py',
    'test_public_gate.py',
    # benchmark driver decisions
    'test_bench_performance.py',
    # spreadsheet ProgID contract (no Office needed)
    'test_office_real.py::EngineProgIdTests',
    'test_office_real.py::MissingEnvironmentTests',
    # repair / blank-row decisions
    'test_repair_tools.py',
    # land summary decisions
    'test_land_summary.py',
    # 第 10 条按批次类别切换（纯逻辑 + 一次 docx 渲染）
    'test_kit_v12.py::KitV12Tests::test_protocol_basis_switch_by_kind',
    # 打印缩放口径（百分比 scale 与 fitToPage 互斥）与期望打印段数
    'test_kit_v12.py::KitV12Tests::test_page_setup_helpers_keep_single_scale_mode',
    # 重算软件省略默认属性后的分页口径回写（纯 bag XML，不碰 Office）
    'test_kit_v12.py::KitV12Tests::test_restore_page_setup_after_external_save',
    # workflow state machine and input-version decisions (no locks, no waits)
    'test_automation.py::WorkflowTests::test_init_is_idempotent_and_preserves_state',
    'test_automation.py::WorkflowTests::test_cannot_reset_changed_input_version',
    'test_automation.py::WorkflowTests::test_roles_wait_for_dependencies',
    'test_automation.py::WorkflowTests::test_writer_starts_before_verifier',
    'test_automation.py::WorkflowTests::test_user_records_allow_draft_without_gemini',
    'test_automation.py::WorkflowTests::test_historical_file_never_claimed_or_overwritten',
    'test_automation.py::WorkflowTests::test_historical_file_moved_after_registration_is_not_recreated',
    'test_automation.py::WorkflowTests::test_publish_then_human_edit_is_preserved',
    'test_automation.py::WorkflowTests::test_automatic_revision_has_backup',
    'test_automation.py::WorkflowTests::test_manual_deletion_is_not_recreated',
    'test_automation.py::WorkflowTests::test_wrong_role_cannot_publish_word',
    'test_automation.py::WorkflowTests::test_done_requires_actual_published_files',
    'test_automation.py::WorkflowTests::test_pending_items_block_done',
    'test_automation.py::WorkflowTests::test_cancel_before_replacement_including_waiting_agent',
    'test_automation.py::WorkflowTests::test_input_change_only_blocks_affected_batch',
    'test_automation.py::WorkflowTests::test_missing_current_readback_receipt_blocks_done',
    'test_automation.py::WorkflowTests::test_partial_batch_keeps_existing_file_and_publishes_only_missing',
    # intake preflight index/blank/duplicate decisions
    'test_intake_preflight.py::IntakeTests::test_pdf_physical_blank_duplicates_and_index',
    'test_intake_preflight.py::IntakeTests::test_pdf_text_keeps_faint_content_page',
    'test_intake_preflight.py::IntakeTests::test_near_hash_match_is_never_suppressed',
    'test_intake_preflight.py::IntakeTests::test_zip_traversal_absolute_and_windows_drive_refused',
    'test_intake_preflight.py::IntakeTests::test_zip_member_collision_refused',
    'test_intake_preflight.py::IntakeTests::test_identity_checksum_and_numeric_precision',
    'test_intake_preflight.py::IntakeTests::test_village_declarations_conflict',
    'test_intake_preflight.py::IntakeTests::test_signature_footer_is_not_an_identity_or_phone',
    'test_intake_preflight.py::IntakeTests::test_output_inside_source_or_existing_refused',
    # lint layout decisions (the full-batch cross-row variant stays in the
    # integration layer: it runs a real stage1 + lint round)
    'test_lint_layout_mapping.py::AuditLayoutTests',
    # PDF plan, fit pass-through and mapping decisions
    'test_audit_automation.py::AutomationTests::test_pdf_lossless_mapping_and_original_preservation',
    'test_audit_automation.py::AutomationTests::test_pdf_fit_passthrough_within_limit',
    'test_audit_automation.py::AutomationTests::test_pdf_fit_boundary_at_max_bytes',
    'test_audit_automation.py::AutomationTests::test_pdf_fit_one_byte_over_the_cap_leaves_passthrough',
    'test_audit_automation.py::AutomationTests::test_pdf_fit_large_file_falls_back_to_split',
    'test_audit_automation.py::AutomationTests::test_pdf_fit_cache_hit_reuses_verified_parts',
    'test_audit_automation.py::AutomationTests::test_pdf_cache_entry_must_match_this_request_parameters',
    'test_audit_automation.py::AutomationTests::test_pdf_cache_lookup_locks_before_checking_the_entry',
    'test_audit_automation.py::AutomationTests::test_pdf_is_link_detects_junction_without_path_is_junction',
    'test_audit_automation.py::AutomationTests::test_pdf_policy_rejects_unknown_values',
    'test_audit_automation.py::AutomationTests::test_pdf_policy_defaults_keep_compact_for_standalone_tool',
    'test_audit_automation.py::AutomationTests::test_automation_cli_accepts_pdf_policy_flags',
    'test_audit_automation.py::AutomationTests::test_incomplete_json_not_salvaged',
    'test_audit_automation.py::AutomationTests::test_evidence_page_and_file_boundaries',
    'test_audit_automation.py::AutomationTests::test_amount_updates_preserve_submission_and_reject_formulas',
    'test_audit_automation.py::AutomationTests::test_print_report_must_bind_current_pdf_hashes',
    'test_audit_automation.py::AutomationTests::test_local_entry_uses_config_and_unique_run_directories',
    'test_audit_automation.py::AutomationTests::test_path_overlap_rejected',
    'test_audit_automation.py::AutomationTests::test_browser_timeout_resumes_original_url_without_attachments',
    'test_audit_automation.py::AutomationTests::test_receipt_only_checkpoint_never_becomes_final_review',
    'test_audit_automation.py::AutomationTests::test_existing_gemini_format_repaired_without_changing_original',
    'test_audit_automation.py::AutomationTests::test_group_review_resumes_only_unfinished_group',
    'test_audit_automation.py::AutomationTests::test_zip_traversal_refused',
)

# Tests that must stay serial: locks, busy files, child processes, browser bridge.
SERIAL_TESTS = (
    'test_audit_automation.py::AutomationTests::test_exclusive_live_run_lock',
    'test_audit_automation.py::AutomationTests::test_browser_lock_does_not_follow_session_temp',
    'test_audit_automation.py::AutomationTests::test_pdf_fit_exact_90mb_boundary_is_passthrough',
    'test_audit_automation.py::AutomationTests::test_end_to_end_and_idempotent_resume',
    'test_audit_automation.py::AutomationTests::test_manual_output_edit_protected',
    'test_audit_automation.py::AutomationTests::test_pending_review_resumes_without_reupload',
    'test_audit_automation.py::AutomationTests::test_prepare_only_continues_without_rebuilding',
    'test_audit_automation.py::AutomationTests::test_pdf_balanced_and_actual_size_splitting',
    'test_audit_automation.py::AutomationTests::test_scanned_reference_pages_have_readonly_review_images',
    'test_automation.py::WorkflowTests::test_owner_lock_is_respected',
    'test_automation.py::WorkflowTests::test_windows_exclusive_handle_prevents_racing_write',
    'test_automation.py::WorkflowTests::test_partial_delivery_and_busy_file_keep_table_unfinished',
    'test_automation.py::WorkflowTests::test_process_updates_do_not_lose_events',
    'test_automation.py::GeminiTests',
    'test_intake_preflight.py::IntakeTests::test_cmd_ocr_launcher_and_text_parser',
    'test_lint_layout_mapping.py::CrossRowMappingTests',
)

# Real Office/WPS acceptance entry point: it starts a desktop application only
# when LAND_AUDIT_OFFICE_REAL=1, and is skipped otherwise.  The ProgID contract
# class in the same file needs no Office and stays in the fast subset.
OFFICE_REAL_TESTS = ('test_office_real.py::RealOfficeTests',)


def _matches(nodeid, patterns):
    return any(nodeid.endswith(pattern) or pattern in nodeid for pattern in patterns)


def pytest_collection_modifyitems(config, items):
    office_real_enabled = os.environ.get('LAND_AUDIT_OFFICE_REAL') == '1'
    skip_office = pytest.mark.skip(reason='真实 Office 验收需设置 LAND_AUDIT_OFFICE_REAL=1')
    for item in items:
        nodeid = item.nodeid.replace('\\', '/')
        if _matches(nodeid, FAST_TESTS):
            item.add_marker(pytest.mark.fast)
            item.add_marker(pytest.mark.ast)
        if _matches(nodeid, SERIAL_TESTS):
            item.add_marker(pytest.mark.serial)
        if _matches(nodeid, OFFICE_REAL_TESTS):
            item.add_marker(pytest.mark.office_real)
        if item.get_closest_marker('office_real') and not office_real_enabled:
            item.add_marker(skip_office)
