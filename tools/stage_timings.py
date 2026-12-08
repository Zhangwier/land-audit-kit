"""Shared per-stage timers for the tool chain.

Each tool wraps its own sub-stages (unpack, inspect, fact, build, recalc, export,
render, lint, integrity) in ``with stage('name'):``.  Timings accumulate in this
process and are flushed to the JSON path in ``LAND_AUDIT_TIMINGS`` when set, so a
benchmark driver can read real per-stage numbers instead of guessing from wall
clock.  With the variable unset nothing is written and the overhead is one
``perf_counter`` call per stage.

Two accounting rules keep the numbers honest:

* **No double counting between parent and child.** ``stage()`` measures nested
  spans; a child's inclusive time is subtracted from its parent, so ``build`` and
  ``recalc`` never both claim the recalc seconds.  ``record()`` takes an
  already-exclusive duration.
* **Flush commits the delta only.** ``flush()`` may be called several times in one
  process (a tool nested inside another tool, repeated scenario runs); each call
  writes only what has not been written yet, so earlier segments are never added
  twice.  ``reset()`` starts a genuinely new run.
"""
from __future__ import annotations

import json
import os
import time
import uuid
from contextlib import contextmanager
from pathlib import Path

ENV_VAR = 'LAND_AUDIT_TIMINGS'
TIMINGS: dict[str, float] = {}     # inclusive per stage name
NESTED: dict[str, float] = {}      # inclusive time of children inside a stage
STACK: list[list] = []             # [[name, child_inclusive_total], ...]
COMMITTED: dict[str, float] = {}   # exclusive values already flushed


def record(name: str, seconds: float, *, charge_parent: bool = False) -> None:
    """Record an already-exclusive duration (e.g. a library's own measurement).

    ``charge_parent=True`` also counts the span as a child of the enclosing
    ``stage()`` block, so a duration that is part of the parent's wall clock is
    not counted twice by the parent.
    """
    if seconds < 0:
        return
    TIMINGS[name] = TIMINGS.get(name, 0.0) + seconds
    if charge_parent and STACK:
        STACK[-1][1] += seconds


def record_child(name: str, seconds: float) -> None:
    """Record an exclusive child span and subtract it from its enclosing stage."""
    record(name, seconds, charge_parent=True)


@contextmanager
def stage(name: str):
    started = time.perf_counter()
    STACK.append([name, 0.0])
    try:
        yield
    finally:
        elapsed = time.perf_counter() - started
        entry = STACK.pop()
        TIMINGS[name] = TIMINGS.get(name, 0.0) + elapsed
        NESTED[name] = NESTED.get(name, 0.0) + entry[1]
        if STACK:
            # The whole child span (including its own children) belongs to the parent.
            STACK[-1][1] += elapsed


def begin() -> float:
    """Manual timer for code that cannot be wrapped in a ``with`` block."""
    return time.perf_counter()


def end(name: str, started: float) -> None:
    """Close a ``begin()`` timer and charge it to the enclosing ``stage()`` parent.

    A manually timed span is still a child of whatever ``with stage(...)`` block
    is open, so the parent's exclusive total subtracts it exactly like an
    auto-measured child.  Without this, a manual ``begin/end`` measurement inside
    a parent block would be counted twice.
    """
    elapsed = time.perf_counter() - started
    record(name, elapsed)
    if STACK:
        STACK[-1][1] += elapsed


def snapshot() -> dict[str, float]:
    """Exclusive per-stage seconds: parents exclude their measured children."""
    return {name: round(value - NESTED.get(name, 0.0), 4) for name, value in TIMINGS.items()}


def reset_stage(name: str) -> None:
    """Drop a stage's *unflushed* measurement before recording an external value.

    Used when a callee reports its own exclusive split (for example
    ``build_audit_table`` returning ``build_seconds``/``recalc_seconds``): the
    caller's wall-clock span would otherwise double count the nested work.

    What has already been flushed is **not** touched: ``COMMITTED`` stays
    monotonic, so an earlier segment keeps its value and a later segment of the
    same stage is still fully credited.  Replacing a stage that was already
    written would silently lose the replacement, so that is refused.
    """
    committed = COMMITTED.get(name, 0.0)
    unflushed = round(TIMINGS.get(name, 0.0) - NESTED.get(name, 0.0) - committed, 4)
    if committed > 0 and unflushed <= 0:
        raise RuntimeError(f'阶段 {name} 的上一段已落盘，不能再替换本段计时')
    if committed > 0:
        # Keep the committed value as the stage's current exclusive measurement.
        TIMINGS[name] = committed
        NESTED.pop(name, None)
    else:
        TIMINGS.pop(name, None)
        NESTED.pop(name, None)


def replace_stage(name: str, seconds: float) -> None:
    """Set a stage's *unflushed* measurement to a callee-reported exclusive value.

    An earlier segment may already be on disk.  Only the part that has not been
    flushed may be replaced: ``TIMINGS[name]`` becomes ``COMMITTED[name] +
    seconds`` so the committed value never moves backwards, and the replacement
    value is exactly the new segment's share.  Trying to replace a stage that has
    no unflushed measurement would silently drop the reported value, so that is
    refused.

    The enclosing ``stage()`` block (if any) already charged the wall-clock span
    to its parent, so the parent's child total is corrected by the difference.
    """
    committed = COMMITTED.get(name, 0.0)
    unflushed = round(TIMINGS.get(name, 0.0) - NESTED.get(name, 0.0) - committed, 4)
    if committed > 0 and unflushed <= 0:
        raise RuntimeError(f'阶段 {name} 的上一段已落盘，不能再替换本段计时')
    TIMINGS[name] = committed + seconds
    NESTED.pop(name, None)
    if STACK:
        # Only as much child time as the parent actually contained in this
        # segment can be handed back, so the parent never goes negative.
        chargeable = max(unflushed, 0.0)
        STACK[-1][1] += min(seconds, chargeable) - chargeable


def reset() -> None:
    TIMINGS.clear()
    NESTED.clear()
    STACK.clear()
    COMMITTED.clear()


def _read_existing(destination: Path) -> dict:
    """Merge source, refusing to silently discard data already on disk.

    Only a truly zero-byte file is "no timings yet".  A non-empty file that is
    pure whitespace is corrupt and must raise, not be treated as an empty merge
    target and overwritten.
    """
    if not destination.is_file():
        return {}
    text = destination.read_text(encoding='utf-8')
    if text == '':
        return {}
    try:
        merged = json.loads(text)
    except ValueError as exc:
        raise RuntimeError(f'计时文件已损坏，拒绝覆盖丢数: {destination}: {exc}') from exc
    if not isinstance(merged, dict):
        raise RuntimeError(f'计时文件内容不是对象，拒绝覆盖丢数: {destination}')
    return merged


def _atomic_write(destination: Path, text: str) -> None:
    """Write via a same-directory temp file and ``os.replace``; never truncate."""
    temporary = destination.with_name(f'.{destination.name}.{uuid.uuid4().hex}.tmp')
    try:
        temporary.write_text(text, encoding='utf-8')
        os.replace(temporary, destination)
    except BaseException:
        try:
            temporary.unlink()
        except OSError:
            pass
        raise


def flush(path=None) -> Path | None:
    """Write the *new* timings to ``path`` or ``$LAND_AUDIT_TIMINGS``.

    Only the increment since the previous successful write is added, so calling
    this twice never double counts an earlier segment, and a failed write leaves
    the bookkeeping untouched so the next flush still carries the full amount.
    An existing file is merged, which lets several tools in one benchmark run add
    up instead of overwriting.  The merge is written to a same-directory temp file
    and published with ``os.replace``: a failure preserves both the file already
    on disk and the in-process measurement, and a corrupt existing file raises
    instead of being silently emptied.
    """
    target = path or os.environ.get(ENV_VAR)
    current = snapshot()
    delta: dict[str, float] = {}
    for name, value in current.items():
        increment = round(value - COMMITTED.get(name, 0.0), 4)
        # A first appearance is always committed, even when the rounded duration is
        # 0.0: a sub-microsecond stage must still show up rather than vanish.
        if name not in COMMITTED or increment > 0:
            delta[name] = max(increment, 0.0)
    destination = None
    if target:
        destination = Path(target)
        destination.parent.mkdir(parents=True, exist_ok=True)
        merged = _read_existing(destination)
        for name, seconds in delta.items():
            try:
                previous = float(merged.get(name, 0.0))
            except (TypeError, ValueError):
                previous = 0.0
            merged[name] = round(previous + seconds, 4)
        _atomic_write(destination,
                      json.dumps(merged, ensure_ascii=False, indent=2, sort_keys=True) + '\n')
        # Commit only after the write actually landed.  A flush without a target
        # wrote nothing, so it must not advance COMMITTED either.
        COMMITTED.clear()
        COMMITTED.update(current)
    return destination
