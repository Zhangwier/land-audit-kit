"""One-path local entry; project paths/settings come from private .local/config.json."""
from __future__ import annotations

import argparse
from datetime import datetime
from pathlib import Path
import re
import secrets

from audit_io import read_json
import audit_automation

ROOT = Path(__file__).resolve().parents[1]


def slugify(source):
    return re.sub(r'[<>:"/\\|?*\x00-\x1f]', '_', Path(source).stem)[:100]


def unique_run_name(source):
    """Timestamp plus random hex, so two calls in the same microsecond still differ."""
    return (datetime.now().strftime('%Y%m%d_%H%M%S_%f') + '_' + secrets.token_hex(3)
            + '_' + slugify(source))


def build_command(source, config, *, work=None, out=None, references=None, stage='PAYMENT'):
    source = Path(source).resolve()
    run_name = unique_run_name(source)
    work = Path(work) if work else Path(config['evidence_root']) / '指定批次自动审核' / run_name
    out = Path(out) if out else Path(config['output_root']) / ('自动审核_' + run_name)
    if references is None:
        paths = config.get('automation_reference_paths')
        if paths is None:
            shared = Path(config['source_root']).parent / '项目共享文件'
            paths = [str(shared)] if shared.is_dir() else []
        references = [Path(p) for p in paths]
    command = ['--source', str(source), '--work', str(work), '--out', str(out), '--stage', stage]
    for path in references:
        command += ['--reference', str(path)]
    for key, flag in [('project_profile_file', 'profile'), ('tree_standards_file', 'standards'),
                      ('gemini_bridge', 'gemini-bridge'), ('gold_sample_opinion', 'gold-sample')]:
        if config.get(key):
            path = Path(config[key])
            if not path.is_absolute():
                path = ROOT / path
            if path.is_file():
                command += ['--' + flag, str(path)]
    return command


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('source', type=Path)
    parser.add_argument('--config', type=Path, default=ROOT / '.local/config.json')
    parser.add_argument('--work', type=Path)
    parser.add_argument('--out', type=Path)
    parser.add_argument('--reference', type=Path, action='append')
    parser.add_argument('--stage', choices=['INITIAL', 'PAYMENT', 'SETTLEMENT'], default='PAYMENT')
    parser.add_argument('--prepare-only', action='store_true')
    parser.add_argument('--resume', action='store_true')
    args, extra = parser.parse_known_args(argv)
    if args.resume and (not args.work or not args.out):
        parser.error('恢复须显式给上次 --work 和 --out，不能自动创建新运行目录')
    command = build_command(args.source, read_json(args.config), work=args.work, out=args.out,
                            references=args.reference, stage=args.stage)
    command += extra + (['--resume'] if args.resume else []) + (['--prepare-only'] if args.prepare_only else [])
    return audit_automation.main(command)


if __name__ == '__main__':
    raise SystemExit(main())
