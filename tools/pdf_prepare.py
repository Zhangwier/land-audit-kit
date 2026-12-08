"""Compress upload copies, split by actual byte size, and retain original page mapping.

Lossless optimization and page-range splitting follow the historical workflow.
Balanced image recompression is optional; the audit verifier always reads originals.

``size_policy='fit'`` keeps an upload-ready PDF byte-for-byte: one write, no trial
splitting and no per-page raster comparison.  ``compact`` keeps the previous
"try to compress, then split" behaviour and ``legacy`` keeps its old garbage level
for same-input comparison.

Cache contract
--------------
The cache stores *content only*: a fixed, whitelisted set of fields plus volumes
named ``part_0001.pdf``, ``part_0002.pdf`` … in page order.  Original identifiers,
volume names, ``content_verified`` and every boundary are re-derived from the
current call, so a cache hit can never smuggle a previous run's names, coverage or
verification claim.  A malformed entry (bad JSON, wrong types, ``null``, missing or
unreadable volume) is treated as a miss and rebuilt — it never raises.

Every path is checked for symlinks/junctions **before** ``.resolve()``, so a link
cannot be laundered into a normal-looking absolute path.  A cache write takes a
per-key lock, stages the whole entry in a private temporary directory and only
then publishes it atomically.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import shutil
import stat
import time
import uuid
from pathlib import Path

import pymupdf

from audit_io import disjoint, sha, write_json

MAX_BYTES = 90_000_000
SIZE_POLICIES = ('fit', 'compact', 'legacy')
VERIFICATIONS = ('auto', 'strict')
GARBAGE = {'fit': 2, 'compact': 3, 'legacy': 4}
CACHE_SUFFIX = 'pdf-parts'
CACHE_SCHEMA = 2
CACHE_FIELDS = ('schema_version', 'algorithm', 'original_sha256', 'physical_pages',
                'max_bytes', 'size_policy', 'requested_mode', 'selected_mode',
                'compressed_bytes', 'dpi', 'quality', 'verification', 'parts')
CACHE_PART_FIELDS = ('file', 'sha256', 'bytes', 'original_from', 'original_to', 'upload_pages')
# A contended per-key lock waits briefly (another process may be publishing the
# same entry) instead of failing the whole batch on a momentary overlap.  The
# window is configurable so a caller can choose "fail fast" instead.
DEFAULT_LOCK_WAIT = 30.0


def _lock_wait():
    try:
        return max(0.0, float(os.environ.get('LAND_AUDIT_PDF_LOCK_WAIT', DEFAULT_LOCK_WAIT)))
    except (TypeError, ValueError):
        return DEFAULT_LOCK_WAIT


class Stats:
    """Per-run counters: speculative writes, pixmap renders and stage timings."""

    def __init__(self):
        self.trial_writes = 0
        self.pixmap_calls = 0
        self.timings = {}

    def stage(self, name, started):
        self.timings[name] = round(time.perf_counter() - started, 4)

    def pixmap(self, page):
        self.pixmap_calls += 1
        return page.get_pixmap(dpi=72, colorspace=pymupdf.csRGB, alpha=False)


FILE_ATTRIBUTE_REPARSE_POINT = getattr(stat, 'FILE_ATTRIBUTE_REPARSE_POINT', 0x400)
IO_REPARSE_TAG_MOUNT_POINT = getattr(stat, 'IO_REPARSE_TAG_MOUNT_POINT', 0xA0000003)


def _is_reparse_point(path):
    """Windows fallback for a junction when ``Path.is_junction`` is unavailable.

    Python 3.11 and earlier have no ``Path.is_junction``.  A directory junction is
    a reparse point, so ``lstat`` exposes ``FILE_ATTRIBUTE_REPARSE_POINT`` (and,
    where available, the mount-point reparse tag).  A plain symlink was already
    returned by ``Path.is_symlink`` and must not be re-classified here.
    """
    if os.name != 'nt':
        return False
    try:
        info = os.lstat(path)
    except (FileNotFoundError, NotADirectoryError):
        # A path that does not exist yet cannot be a junction.  Treating it as a
        # link would reject every brand-new output directory and first cache key.
        return False
    except OSError:
        return True
    attributes = getattr(info, 'st_file_attributes', 0)
    if not attributes & FILE_ATTRIBUTE_REPARSE_POINT:
        return False
    tag = getattr(info, 'st_reparse_tag', 0)
    # Without a tag we still refuse the reparse point: refusing is the safe side.
    return not tag or tag == IO_REPARSE_TAG_MOUNT_POINT


def _is_link(path):
    """True for a symlink or a Windows directory junction, without resolving it."""
    path = Path(path)
    try:
        if path.is_symlink():
            return True
        is_junction = getattr(path, 'is_junction', None)
        if is_junction is not None:
            return bool(is_junction())
        return _is_reparse_point(path)
    except OSError:
        return True


def _assert_no_links(path, *, label):
    """Refuse a link at ``path`` or at any existing ancestor, before resolving."""
    path = Path(path)
    for candidate in (path, *path.parents):
        if candidate.exists() or _is_link(candidate):
            if _is_link(candidate):
                raise ValueError(f'{label}不能是符号链接或目录联接: {candidate}')


def _atomic_copy(source, destination):
    """Copy through a UUID temp file so a link at the target is never followed."""
    destination = Path(destination)
    temporary = destination.with_name(f'.{destination.name}.{uuid.uuid4().hex}.tmp')
    try:
        shutil.copy2(source, temporary)
        os.replace(temporary, destination)
    finally:
        temporary.unlink(missing_ok=True)


def validate_copy(original, candidate, *, lossless=False, stats=None):
    with pymupdf.open(original) as source, pymupdf.open(candidate) as target:
        if len(source) != len(target):
            raise ValueError('压缩副本页数改变')
        for a, b in zip(source, target):
            if tuple(a.rect) != tuple(b.rect) or a.rotation != b.rotation:
                raise ValueError('压缩副本页面尺寸或旋转改变')
            if a.get_text() != b.get_text():
                raise ValueError('压缩副本文本层改变')
            if len(list(a.annots() or [])) != len(list(b.annots() or [])):
                raise ValueError('压缩副本批注数量改变')
            if lossless:
                if stats is None:
                    x = a.get_pixmap(dpi=72, colorspace=pymupdf.csRGB, alpha=False)
                    y = b.get_pixmap(dpi=72, colorspace=pymupdf.csRGB, alpha=False)
                else:
                    x, y = stats.pixmap(a), stats.pixmap(b)
                if (x.width, x.height, x.samples) != (y.width, y.height, y.samples):
                    raise ValueError('无损副本逐页像素不一致')


def _part_entry(destination, *, first_page, last_page, upload_pages):
    return {'file': str(destination), 'sha256': sha(destination),
            'bytes': destination.stat().st_size, 'original_from': first_page,
            'original_to': last_page, 'upload_pages': upload_pages}


def _part_name(prefix, *, first_page, last_page):
    return f'{prefix}_{first_page:04d}-{last_page:04d}.pdf'


def _cache_part_name(index):
    """Fixed volume name inside the cache: never derived from a caller prefix."""
    return f'part_{index:04d}.pdf'


def _encryption_state(document):
    """True when the PDF is protected, including AES with an empty user password.

    ``needs_pass`` is 0 for an AES file whose user password is empty (PyMuPDF
    authenticates it while opening), so the trailer's ``Encrypt`` entry is the
    authoritative marker.  It is queried as an exact key: a substring test would
    also match an unrelated ``/EncryptionNote`` string and reject a legal PDF.
    """
    if document.needs_pass or document.is_encrypted:
        return True
    try:
        kind, _value = document.xref_get_key(-1, 'Encrypt')
    except (RuntimeError, ValueError):
        return True
    return kind != 'null'


def _require_page_count(destination, page_count, *, label='上传卷'):
    with pymupdf.open(destination) as document:
        if _encryption_state(document):
            raise ValueError(label + '加密')
        if len(document) != page_count:
            raise ValueError(label + '页数与原件不一致')


def _verify_single_part(source, destination, *, original_hash, page_count, max_bytes, stats):
    """Size, hash and page-count proof for a one-part upload copy."""
    started = time.perf_counter()
    if destination.stat().st_size > max_bytes:
        raise ValueError('上传卷实际体积超过上限')
    if destination.stat().st_size != source.stat().st_size:
        raise ValueError('上传卷字节数与来源不一致')
    if sha(destination) != original_hash:
        raise ValueError('上传卷SHA256与原件不一致')
    _require_page_count(destination, page_count)
    stats.stage('verify', started)


def _single_part(output, prefix, page_count, source, *, stats, stats_name='fit_copy'):
    destination = output / _part_name(prefix, first_page=1, last_page=page_count)
    started = time.perf_counter()
    _atomic_copy(source, destination)
    stats.stage(stats_name, started)
    return destination


def _split(document, output, *, prefix, max_bytes, stats, garbage, reference=None,
           text_check=False):
    """Split an open PDF into parts that each fit ``max_bytes`` by actual trial writes."""
    reference = reference if reference is not None else document
    parts = []
    start = 0
    while start < len(document):
        best = None
        lo, hi = start + 1, len(document)
        while lo <= hi:
            stop = (lo + hi) // 2
            trial = output / 'trial.pdf'
            with pymupdf.open() as fragment:
                fragment.insert_pdf(document, from_page=start, to_page=stop - 1)
                fragment.save(trial, garbage=garbage, deflate=True)
            stats.trial_writes += 1
            if trial.stat().st_size <= max_bytes:
                best = stop
                lo = stop + 1
            else:
                hi = stop - 1
            trial.unlink()
        if best is None:
            raise ValueError(f'原物理P{start + 1}单页仍超过上传上限；须单独处理')
        destination = output / _part_name(prefix, first_page=start + 1, last_page=best)
        with pymupdf.open() as fragment:
            fragment.insert_pdf(document, from_page=start, to_page=best - 1)
            fragment.save(destination, garbage=garbage, deflate=True)
        if destination.stat().st_size > max_bytes:
            raise ValueError('分卷实际体积超过上限')
        with pymupdf.open(destination) as fragment:
            if len(fragment) != best - start:
                raise ValueError('分卷页数与页范围不一致')
            for offset, page in enumerate(fragment):
                other = reference[start + offset]
                x, y = stats.pixmap(page), stats.pixmap(other)
                if (x.width, x.height, x.samples) != (y.width, y.height, y.samples):
                    raise ValueError('拆分后的页图不一致')
                if text_check and page.get_text() != other.get_text():
                    raise ValueError('拆分后文本层改变')
        parts.append(_part_entry(destination, first_page=start + 1, last_page=best,
                                 upload_pages=best - start))
        start = best
    return parts


def _cache_key(original_hash, *, size_policy, mode, max_bytes, dpi, quality, verification):
    material = json.dumps({'original_sha256': original_hash, 'size_policy': size_policy,
                           'mode': mode, 'max_bytes': max_bytes, 'dpi': dpi,
                           'quality': quality, 'verification': verification,
                           'algorithm': 'pdf_prepare-v4'}, sort_keys=True)
    return hashlib.sha256(material.encode('utf-8')).hexdigest()


def _protected_boundaries(*paths):
    """Directories a cache must stay out of.

    A source *file* contributes its parent directory: the cache may not live
    inside the folder that holds the originals, nor contain it.  Directories
    contribute themselves, including ones that do not exist yet (a work or
    output directory), which is why the check runs on the unresolved arguments.
    """
    boundaries = []
    for path in paths:
        if path is None:
            continue
        path = Path(path)
        boundaries.append(path.parent if path.is_file() else path)
    return boundaries


def assert_cache_dir(cache_dir, *, protected, label='缓存目录'):
    """Validate a cache directory against real, unresolved business paths.

    Links are rejected before ``.resolve()`` on the cache path, on its ancestors,
    and on every protected path **and** its directory boundary; the cache may
    neither sit inside nor contain any protected directory.  A protected *file*
    (a single reference PDF, say) is therefore checked twice: the file itself may
    not be a link, and the folder that holds it may not overlap the cache.
    Returns the resolved ``<cache>/pdf-parts`` root.
    """
    _assert_no_links(cache_dir, label=label)
    root = Path(cache_dir).resolve()
    for original in protected:
        if original is None:
            continue
        original = Path(original)
        _assert_no_links(original, label='受保护路径')
        for boundary in _protected_boundaries(original):
            _assert_no_links(boundary, label='受保护路径')
            if not disjoint(root, boundary.resolve()):
                raise ValueError(f'{label}必须与原件、参考资料、底稿和成果目录互不包含: {original}')
    _assert_no_links(root / CACHE_SUFFIX, label=label)
    return root / CACHE_SUFFIX


def _cache_root(cache_dir, *, source, output):
    """Resolve the cache root and refuse links or overlap with the source/output.

    Links are rejected on the *unresolved* path and on every ancestor, so
    ``.resolve()`` cannot turn a link into an innocent-looking real path.
    """
    return assert_cache_dir(cache_dir, protected=[*_protected_boundaries(source), output])


class _CacheLock:
    """Exclusive per-key lock so two processes cannot interleave one entry.

    Readers take the same lock as writers: publishing deletes and replaces the
    entry directory, so a read that raced a publish could otherwise see a
    half-published entry.  A contended lock waits briefly instead of failing a
    whole batch, and refuses a linked lock file before opening it.
    """

    def __init__(self, folder, *, wait=None):
        self.path = Path(folder).with_name(Path(folder).name + '.lock')
        self.wait = _lock_wait() if wait is None else wait

    def __enter__(self):
        # A linked lock file would redirect the lock outside the cache directory.
        _assert_no_links(self.path, label='缓存锁')
        self.path.parent.mkdir(parents=True, exist_ok=True)
        self.stream = self.path.open('a+b')
        if self.stream.tell() == 0:
            self.stream.write(b'0')
            self.stream.flush()
        self.stream.seek(0)
        deadline = time.monotonic() + self.wait
        while True:
            try:
                if os.name == 'nt':
                    import msvcrt
                    msvcrt.locking(self.stream.fileno(), msvcrt.LK_NBLCK, 1)
                else:
                    import fcntl
                    fcntl.flock(self.stream.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
                return self
            except OSError:
                if time.monotonic() >= deadline:
                    self.stream.close()
                    raise RuntimeError('同一缓存键正被另一个进程写入；请稍后重试') from None
                time.sleep(0.05)

    def __exit__(self, *unused):
        if os.name == 'nt':
            import msvcrt
            self.stream.seek(0)
            msvcrt.locking(self.stream.fileno(), msvcrt.LK_UNLCK, 1)
        else:
            import fcntl
            fcntl.lockf(self.stream.fileno(), fcntl.LOCK_UN)
        self.stream.close()


def _is_int(value):
    return isinstance(value, int) and not isinstance(value, bool)


def _valid_part_record(record):
    if not isinstance(record, dict):
        return False
    if set(record) != set(CACHE_PART_FIELDS):
        return False
    if not isinstance(record['file'], str) or Path(record['file']).name != record['file']:
        return False
    if not isinstance(record['sha256'], str) or len(record['sha256']) != 64:
        return False
    if not all(_is_int(record[key]) and record[key] > 0
               for key in ('bytes', 'original_from', 'original_to', 'upload_pages')):
        return False
    return record['original_to'] - record['original_from'] + 1 == record['upload_pages']


def _valid_cache_entry(cached, *, original_hash, page_count, max_bytes, size_policy,
                       requested_mode, dpi, quality, verification):
    """Structural validation: right type, right fields, right ranges.

    The request parameters are compared, not merely type-checked: the key already
    encodes them, but a hand-edited or misplaced entry could still sit on this
    key path, and serving it would answer a different question (another policy,
    mode, DPI, quality or verification strength) from the one this call asked.
    """
    if not isinstance(cached, dict):
        return False
    if set(cached) != set(CACHE_FIELDS):
        return False
    if cached['schema_version'] != CACHE_SCHEMA or cached['algorithm'] != 'pdf_prepare-v4':
        return False
    if not isinstance(cached['original_sha256'], str) or cached['original_sha256'] != original_hash:
        return False
    if cached['max_bytes'] != max_bytes or not _is_int(cached['max_bytes']):
        return False
    if cached['physical_pages'] != page_count or not _is_int(cached['physical_pages']):
        return False
    if cached['size_policy'] not in SIZE_POLICIES or cached['size_policy'] != size_policy:
        return False
    if cached['requested_mode'] not in ('lossless', 'balanced'):
        return False
    if cached['requested_mode'] != requested_mode:
        return False
    if cached['selected_mode'] not in ('original', 'lossless', 'balanced'):
        return False
    if not _is_int(cached['compressed_bytes']) or cached['compressed_bytes'] <= 0:
        return False
    if not _is_int(cached['dpi']) or not _is_int(cached['quality']):
        return False
    if cached['dpi'] != dpi or cached['quality'] != quality:
        return False
    if cached['verification'] not in VERIFICATIONS:
        return False
    if cached['verification'] != verification:
        return False
    parts = cached['parts']
    if not isinstance(parts, list) or not parts:
        return False
    if not all(_valid_part_record(record) for record in parts):
        return False
    expected = 1
    for record in parts:
        if record['original_from'] != expected:
            return False
        if record['bytes'] > max_bytes:
            return False
        expected = record['original_to'] + 1
    return expected - 1 == page_count


class _SourceChanged(Exception):
    """Internal marker: the original changed while the entry was being verified."""


CACHE_MISS_ERRORS = (OSError, ValueError, KeyError, TypeError, IndexError, AttributeError,
                     RuntimeError, pymupdf.FileDataError, json.JSONDecodeError)


def _cache_lookup(cache_root, key, output, *, source, original_hash, page_count, max_bytes,
                  prefix, original_name, size_policy, requested_mode, dpi, quality,
                  verification, stats):
    """Re-verify a cache entry against *this* call; return a fresh report or ``None``.

    The read takes the **same per-key lock as the publisher**, so it can never
    observe the delete-and-replace window of an atomic publish.  The existence of
    the entry directory and its manifest is therefore checked *inside* the lock:
    checking first would let a reader return a miss while a publish is between
    "move the old directory aside" and "replace it with the new one".  Every
    failure mode (bad JSON, wrong types, ``null``, missing/linked volume, a volume
    that is not a readable PDF, a hash or page mismatch, a lock timeout) is a miss,
    never an exception.  The one thing that must surface is the original changing
    underneath us, which is a data-integrity error rather than a stale entry.
    """
    cache_root = Path(cache_root)
    if _is_link(cache_root) or not cache_root.is_dir():
        return None
    folder = cache_root / key
    manifest = folder / 'manifest.json'
    started = time.perf_counter()
    try:
        with _CacheLock(folder):
            if _is_link(folder) or not folder.is_dir():
                return None
            if _is_link(manifest) or not manifest.is_file():
                return None
            cached = json.loads(manifest.read_text(encoding='utf-8'))
            if not _valid_cache_entry(cached, original_hash=original_hash,
                                      page_count=page_count, max_bytes=max_bytes,
                                      size_policy=size_policy, requested_mode=requested_mode,
                                      dpi=dpi, quality=quality, verification=verification):
                return None
            folder_real = folder.resolve()
            parts = []
            for index, record in enumerate(cached['parts'], 1):
                stored = folder / _cache_part_name(index)
                if record['file'] != _cache_part_name(index):
                    return None
                if _is_link(stored) or not stored.is_file():
                    return None
                if not stored.resolve().is_relative_to(folder_real):
                    return None
                if stored.stat().st_size != record['bytes'] or sha(stored) != record['sha256']:
                    return None
                _require_page_count(stored, record['upload_pages'], label='缓存卷')
                destination = output / _part_name(prefix, first_page=record['original_from'],
                                                  last_page=record['original_to'])
                _atomic_copy(stored, destination)
                # Read the copy back: a failed write must not be reported as a hit.
                if destination.stat().st_size != record['bytes']:
                    return None
                if sha(destination) != record['sha256']:
                    return None
                _require_page_count(destination, record['upload_pages'], label='缓存副本')
                parts.append({'file': str(destination), 'sha256': record['sha256'],
                              'bytes': record['bytes'],
                              'original_from': record['original_from'],
                              'original_to': record['original_to'],
                              'upload_pages': record['upload_pages']})
            if sha(source) != original_hash:
                raise _SourceChanged
            # The within-limit fit guarantee is byte identity, and a cache entry
            # cannot prove it: the copy must equal this run's source, not merely
            # its own record.  That direct comparison is this run's own evidence,
            # so it may set ``content_verified``; nothing else in a cache hit can.
            byte_identical = False
            if size_policy == 'fit' and source.stat().st_size <= max_bytes:
                if (len(parts) != 1 or parts[0]['original_from'] != 1
                        or parts[0]['original_to'] != page_count):
                    return None
                copy = Path(parts[0]['file'])
                if copy.stat().st_size != source.stat().st_size or sha(copy) != original_hash:
                    return None
                _require_page_count(copy, page_count, label='缓存副本')
                byte_identical = True
    except _SourceChanged:
        raise ValueError('处理期间原件发生变化') from None
    except CACHE_MISS_ERRORS:
        return None
    stats.stage('cache_lookup', started)
    return {'original': original_name or str(source), 'original_sha256': original_hash,
            'original_bytes': source.stat().st_size, 'physical_pages': page_count,
            'requested_mode': cached['requested_mode'], 'selected_mode': cached['selected_mode'],
            'compressed_bytes': cached['compressed_bytes'], 'dpi': cached['dpi'],
            'quality': cached['quality'], 'max_bytes': max_bytes,
            'size_policy': size_policy, 'verification': cached['verification'],
            'verification_method': 'cache-byte-identical' if byte_identical else 'cache',
            'cache_hit': True, 'trial_writes': 0, 'pixmap_calls': 0,
            'timings': {'cache_lookup': round(time.perf_counter() - started, 4)},
            'parts': parts, 'content_verified': byte_identical,
            'note': '缓存命中：卷字节与页范围已按本次调用重验；有损副本只供初审，实质复核回到原件。'}


def _cache_store(cache_root, key, report):
    """Publish one entry atomically: whitelisted content, fixed volume names.

    The staging directory deliberately has a short name: a cache path already
    carries the 64-character key, and ``.staging-<key>-<uuid>`` pushed nested
    test/benchmark roots past the Windows 260-character limit (``WinError 3``).
    """
    folder = cache_root / key
    if _is_link(folder):
        raise ValueError('缓存目录不能是符号链接或目录联接')
    cache_root.mkdir(parents=True, exist_ok=True)
    with _CacheLock(folder):
        staging = cache_root / f'.{uuid.uuid4().hex}.tmp'
        staging.mkdir(parents=True)
        try:
            records = []
            for index, record in enumerate(report['parts'], 1):
                name = _cache_part_name(index)
                target = staging / name
                _atomic_copy(record['file'], target)
                if target.stat().st_size != record['bytes'] or sha(target) != record['sha256']:
                    raise ValueError('缓存暂存卷与来源不一致')
                records.append({'file': name, 'sha256': record['sha256'],
                                'bytes': record['bytes'],
                                'original_from': record['original_from'],
                                'original_to': record['original_to'],
                                'upload_pages': record['upload_pages']})
            payload = {'schema_version': CACHE_SCHEMA, 'algorithm': 'pdf_prepare-v4',
                       'original_sha256': report['original_sha256'],
                       'physical_pages': report['physical_pages'],
                       'max_bytes': report['max_bytes'],
                       'size_policy': report['size_policy'],
                       'requested_mode': report['requested_mode'],
                       'selected_mode': report['selected_mode'],
                       'compressed_bytes': report['compressed_bytes'],
                       'dpi': report['dpi'], 'quality': report['quality'],
                       'verification': report['verification'], 'parts': records}
            if set(payload) != set(CACHE_FIELDS):
                raise ValueError('缓存字段与白名单不一致')
            write_json(staging / 'manifest.json', payload)
            # Re-read the staged entry before publishing: a bad write must not land.
            if not _valid_cache_entry(json.loads((staging / 'manifest.json').read_text(encoding='utf-8')),
                                      original_hash=report['original_sha256'],
                                      page_count=report['physical_pages'],
                                      max_bytes=report['max_bytes'],
                                      size_policy=report['size_policy'],
                                      requested_mode=report['requested_mode'],
                                      dpi=report['dpi'], quality=report['quality'],
                                      verification=report['verification']):
                raise ValueError('缓存暂存条目校验失败')
            _publish_entry(cache_root, staging, folder)
        finally:
            if staging.exists():
                shutil.rmtree(staging, ignore_errors=True)


def _publish_entry(cache_root, staging, folder):
    """Replace ``folder`` with ``staging`` without ever losing a good entry.

    A junk *file* squatting on the key path is removed with ``unlink()`` (a
    directory-only ``rmtree`` would raise and abort the whole batch).  An existing
    directory is first moved aside, and if the final ``os.replace`` fails it is
    restored, so a failed publish leaves the previous entry usable.
    """
    if _is_link(folder):
        raise ValueError('缓存目录不能是符号链接或目录联接')
    backup = None
    if folder.is_file():
        folder.unlink()
    elif folder.is_dir():
        backup = cache_root / f'.{uuid.uuid4().hex}.old'
        os.replace(folder, backup)
    try:
        os.replace(staging, folder)
    except OSError:
        if backup is not None and not folder.exists():
            try:
                os.replace(backup, folder)
            except OSError:
                pass
        raise
    if backup is not None:
        shutil.rmtree(backup, ignore_errors=True)


def prepare_pdf(source, output, *, mode='balanced', max_bytes=MAX_BYTES,
                dpi=200, quality=85, original_name=None, filename_prefix=None,
                size_policy='compact', verification='auto',
                cache_dir=None, expected_sha256=None):
    # Links are refused before .resolve(), so a link cannot be laundered.
    _assert_no_links(source, label='原件')
    _assert_no_links(output, label='输出目录')
    source, output = Path(source).resolve(), Path(output).resolve()
    if not disjoint(source, output) or output.exists():
        raise ValueError('必须使用与原件分离的新输出目录')
    if mode not in ('lossless', 'balanced') or not 120 <= dpi <= 300 or not 60 <= quality <= 100 or max_bytes < 1024:
        raise ValueError('无效压缩参数')
    if size_policy not in SIZE_POLICIES:
        raise ValueError('无效 PDF 尺寸策略')
    if verification not in VERIFICATIONS:
        raise ValueError('无效 PDF 校验强度')
    overall = time.perf_counter()
    stats = Stats()
    original_hash = sha(source)
    if expected_sha256 and expected_sha256.lower() != original_hash:
        raise ValueError('原件SHA256与登记不符')
    prefix = filename_prefix or source.stem
    if Path(prefix).name != prefix or '/' in prefix or '\\' in prefix:
        raise ValueError('上传卷名前缀不能含路径')
    output.mkdir(parents=True)
    cache_root, cache_key = None, None
    if cache_dir is not None:
        cache_root = _cache_root(cache_dir, source=source, output=output)
        cache_key = _cache_key(original_hash, size_policy=size_policy, mode=mode,
                               max_bytes=max_bytes, dpi=dpi, quality=quality,
                               verification=verification)

    # The encryption gate runs before any cache lookup: an AES PDF with an empty
    # user password reports needs_pass=0, so the trailer key decides.
    started = time.perf_counter()
    with pymupdf.open(source) as document:
        if _encryption_state(document) or not len(document):
            raise ValueError('PDF 加密或没有页面')
        page_count = len(document)
        stats.stage('open', started)
        if cache_root is not None:
            cached = _cache_lookup(
                cache_root, cache_key, output, source=source, original_hash=original_hash,
                page_count=page_count, max_bytes=max_bytes, prefix=prefix,
                original_name=original_name, size_policy=size_policy, requested_mode=mode,
                dpi=dpi, quality=quality, verification=verification, stats=stats)
            if cached is not None:
                cached['timings']['total'] = round(time.perf_counter() - overall, 4)
                write_json(output / 'manifest.json', cached)
                return cached

        selected_mode, selected_bytes = 'original', source.stat().st_size
        verification_method = 'sha256-copy'
        content_verified = True
        if size_policy == 'fit' and source.stat().st_size <= max_bytes:
            # Within the limit the upload copy is the original bytes: no trial
            # split, no image rewrite, no 72dpi raster comparison.
            destination = _single_part(output, prefix, page_count, source, stats=stats)
            _verify_single_part(source, destination, original_hash=original_hash,
                                page_count=page_count, max_bytes=max_bytes, stats=stats)
            parts = [_part_entry(destination, first_page=1, last_page=page_count,
                                 upload_pages=page_count)]
            selected_bytes = source.stat().st_size
        else:
            started = time.perf_counter()
            lossless = output / 'lossless.pdf'
            document.save(lossless, garbage=GARBAGE[size_policy], deflate=True)
            stats.stage('lossless', started)
            started = time.perf_counter()
            validate_copy(source, lossless, lossless=verification == 'strict' and size_policy != 'fit',
                          stats=stats)
            stats.stage('validate_lossless', started)
            choices = [(source.stat().st_size, source, 'original'),
                       (lossless.stat().st_size, lossless, 'lossless')]
            if mode == 'balanced' and size_policy != 'fit':
                started = time.perf_counter()
                balanced = output / 'balanced.pdf'
                with pymupdf.open(lossless) as intermediate:
                    if not hasattr(intermediate, 'rewrite_images'):
                        raise ValueError('balanced 模式需要支持 rewrite_images 的 PyMuPDF')
                    intermediate.rewrite_images(dpi_threshold=round(dpi * 1.25), dpi_target=dpi,
                                                quality=quality, bitonal=False, set_to_gray=False)
                    intermediate.save(balanced, garbage=GARBAGE[size_policy], deflate=True)
                stats.stage('balanced', started)
                started = time.perf_counter()
                validate_copy(source, balanced, stats=stats)
                stats.stage('validate_balanced', started)
                choices.append((balanced.stat().st_size, balanced, 'balanced'))
            selected_bytes, selected, selected_mode = min(choices, key=lambda item: item[0])
            verification_method = 'pixel-72dpi'
            content_verified = selected_mode != 'balanced'
            if size_policy == 'fit' and selected_mode != 'balanced' and selected_bytes <= max_bytes:
                # Over-limit fallback that the lossless rewrite brought under the cap.
                # Until the typed structural digest lands (Wave 5) the copy keeps the
                # full lossless pixel comparison; a size/text/annot check is not enough
                # to claim content_verified.
                destination = _single_part(output, prefix, page_count, selected, stats=stats,
                                           stats_name='fit_copy')
                selected_hash = sha(selected)
                _verify_single_part(selected, destination, original_hash=selected_hash,
                                    page_count=page_count, max_bytes=max_bytes, stats=stats)
                started = time.perf_counter()
                validate_copy(source, destination, lossless=True, stats=stats)
                stats.stage('validate_fit_fallback', started)
                parts = [_part_entry(destination, first_page=1, last_page=page_count,
                                     upload_pages=page_count)]
                verification_method = 'lossless-fit'
            else:
                started = time.perf_counter()
                upload = output / 'upload.pdf'
                _atomic_copy(selected, upload)
                stats.stage('select', started)
                started = time.perf_counter()
                with pymupdf.open(upload) as upload_document:
                    reference = upload_document if selected_mode == 'balanced' else document
                    parts = _split(upload_document, output, prefix=prefix, max_bytes=max_bytes,
                                   stats=stats, garbage=GARBAGE[size_policy], reference=reference,
                                   text_check=verification == 'strict')
                stats.stage('split', started)
    if sha(source) != original_hash:
        raise ValueError('处理期间原件发生变化')
    report = _report(source, output, original_name, original_hash, page_count, mode,
                     selected_mode, selected_bytes, dpi, quality, max_bytes, size_policy,
                     verification, verification_method, False, stats, parts, content_verified,
                     overall)
    write_json(output / 'manifest.json', report)
    if cache_root is not None:
        _cache_store(cache_root, cache_key, report)
    return report


def _report(source, output, original_name, original_hash, page_count, mode, selected_mode,
            selected_bytes, dpi, quality, max_bytes, size_policy, verification,
            verification_method, cache_hit, stats, parts, content_verified, overall):
    stats.timings['total'] = round(time.perf_counter() - overall, 4)
    return {'original': original_name or str(source), 'original_sha256': original_hash,
            'original_bytes': source.stat().st_size, 'physical_pages': page_count,
            'requested_mode': mode, 'selected_mode': selected_mode,
            'compressed_bytes': selected_bytes, 'dpi': dpi, 'quality': quality,
            'max_bytes': max_bytes,
            'size_policy': size_policy, 'verification': verification,
            'verification_method': verification_method, 'cache_hit': cache_hit,
            'trial_writes': stats.trial_writes, 'pixmap_calls': stats.pixmap_calls,
            'timings': dict(stats.timings), 'parts': parts,
            'content_verified': content_verified,
            'note': '页序、尺寸、文本层保留；有损副本只供初审，实质复核回到原件。'}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('source', type=Path)
    parser.add_argument('--out', type=Path, required=True)
    parser.add_argument('--mode', choices=['balanced', 'lossless'], default='balanced')
    parser.add_argument('--max-bytes', type=int, default=MAX_BYTES)
    parser.add_argument('--dpi', type=int, default=200)
    parser.add_argument('--quality', type=int, default=85)
    parser.add_argument('--size-policy', choices=list(SIZE_POLICIES), default='compact',
                        help='fit=限额内原字节直通；compact=先压缩再分卷；legacy=旧压缩级别')
    parser.add_argument('--verification', choices=list(VERIFICATIONS), default='auto')
    parser.add_argument('--cache-dir', type=Path)
    parser.add_argument('--expected-sha256')
    args = parser.parse_args()
    report = prepare_pdf(args.source, args.out, mode=args.mode, max_bytes=args.max_bytes,
                         dpi=args.dpi, quality=args.quality, size_policy=args.size_policy,
                         verification=args.verification, cache_dir=args.cache_dir,
                         expected_sha256=args.expected_sha256)
    print(f"{report['physical_pages']}页，{report['original_bytes']}→{report['compressed_bytes']}字节，"
          f"{len(report['parts'])}卷，策略={report['size_policy']}，"
          f"trial_writes={report['trial_writes']}，pixmap_calls={report['pixmap_calls']}")
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
