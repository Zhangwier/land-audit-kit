"""Small file/JSON primitives shared by the specified-batch automation."""
from __future__ import annotations

import hashlib
import json
import os
from pathlib import Path
import uuid


def sha(path):
    with Path(path).open('rb') as stream:
        return hashlib.file_digest(stream, 'sha256').hexdigest()


def read_json(path):
    return json.loads(Path(path).read_text(encoding='utf-8-sig'))


def write_json(path, value):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_name(path.name + '.' + uuid.uuid4().hex + '.writing')
    try:
        temporary.write_text(json.dumps(value, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
        os.replace(temporary, path)
    finally:
        temporary.unlink(missing_ok=True)


def parse_response(text):
    """Accept one JSON document or one fenced JSON block; never salvage a fragment."""
    text = text.strip()
    if text.startswith('```'):
        lines = text.splitlines()
        if lines[0].strip() not in ('```', '```json') or lines[-1].strip() != '```':
            raise ValueError('模型输出的 JSON 围栏不完整')
        text = '\n'.join(lines[1:-1])
    result = json.loads(text)
    if not isinstance(result, dict):
        raise ValueError('模型必须返回一个 JSON 对象')
    return result


def inventory(root):
    root = Path(root).resolve()
    result = []
    for path in sorted(root.rglob('*')):
        if path.is_symlink() or path.is_junction():
            raise ValueError('批次内不接受符号链接或目录联接: ' + str(path))
        if path.is_file():
            if not path.resolve().is_relative_to(root):
                raise ValueError('文件越出批次目录')
            if path.name.startswith('~$') or path.name.lower() in ('thumbs.db', 'desktop.ini'):
                continue
            result.append({'file': path.relative_to(root).as_posix(), 'sha256': sha(path),
                           'bytes': path.stat().st_size})
    return result


def disjoint(left, right):
    left, right = Path(left).resolve(), Path(right).resolve()
    return not left.is_relative_to(right) and not right.is_relative_to(left)


class RunLock:
    """An OS lock; a crash releases it, a slow live process cannot be displaced."""
    def __init__(self, path):
        self.path = Path(path)

    def __enter__(self):
        self.stream = self.path.open('a+b')
        if self.path.stat().st_size == 0:
            self.stream.write(b'0')
            self.stream.flush()
        self.stream.seek(0)
        try:
            if os.name == 'nt':
                import msvcrt
                msvcrt.locking(self.stream.fileno(), msvcrt.LK_NBLCK, 1)
            else:
                import fcntl
                fcntl.flock(self.stream, fcntl.LOCK_EX | fcntl.LOCK_NB)
        except OSError:
            self.stream.close()
            raise RuntimeError('本批次已有活跃进程；请等待该进程结束') from None
        return self

    def __exit__(self, *unused):
        if os.name == 'nt':
            import msvcrt
            self.stream.seek(0)
            msvcrt.locking(self.stream.fileno(), msvcrt.LK_UNLCK, 1)
        else:
            import fcntl
            fcntl.flock(self.stream, fcntl.LOCK_UN)
        self.stream.close()
