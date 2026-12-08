"""Recalculate new candidates and export registered print sheets in private Office instances."""
from __future__ import annotations

import argparse
import inspect
import json
from pathlib import Path
import shutil
import sys

from print_layout import load, sha

MATERIALS_FILENAME = '征地拆迁资料符合性核查表（改）.xlsx'


def candidate_name(kind, suffix):
    return MATERIALS_FILENAME if kind == 'materials' and suffix == '.xlsx' else kind + suffix


class OfficeOwnershipError(RuntimeError):
    """A dispatched Office object's process ownership could not be proven."""


def _declares_count(collection):
    """True when ``Count`` is a statically declared member or a real COM object.

    A COM collection exposes members dynamically, so ``getattr_static`` cannot see
    ``Count``; the ``_oleobj_`` handle identifies it instead.  Only a plain test
    double that genuinely never defines ``Count`` may be treated as "no count":
    an AttributeError raised *by a Count getter* must stay a real failure.
    """
    try:
        if inspect.getattr_static(collection, 'Count', None) is not None:
            return True
    except (AttributeError, TypeError):
        pass
    return hasattr(collection, '_oleobj_')


# pywin32 把 COM 类型库编译成 gen_py 缓存放在临时目录；缓存损坏时典型报错是
# ``module 'win32com.gen_py.xxxx' has no attribute 'CLSIDToClassMap'``。
_GEN_PY_ERROR_HINTS = ('CLSIDToClassMap', 'gen_py', "win32com.gen_py")


def is_gen_py_cache_error(exc):
    """pywin32 生成的 COM 绑定缓存损坏（可清理后重建）判据。"""
    text = f'{type(exc).__name__}: {exc}'
    return any(hint in text for hint in _GEN_PY_ERROR_HINTS)


def gen_py_cache_dir():
    """win32com 的 gen_py 缓存目录；定位不到时返回 None。"""
    try:
        import win32com
        return Path(str(win32com.__gen_path__))
    except Exception:
        return None


def clear_gen_py_cache():
    """清理可再生的 gen_py 缓存，返回处理结果说明（不抛异常）。"""
    path = gen_py_cache_dir()
    if path is None:
        return '（无法定位 gen_py 缓存目录）'
    if path.name != 'gen_py':
        return f'{path}（不是 gen_py 缓存目录，未清理）'
    try:
        shutil.rmtree(path, ignore_errors=True)
        return str(path)
    except OSError as exc:  # pragma: no cover - 权限/占用时仍给出路径
        return f'{path}（清理失败：{exc}）'


def _dispatch_ex(progid):
    """Create a fresh COM instance; a corrupt gen_py cache is cleared and retried once."""
    import win32com.client
    try:
        return win32com.client.DispatchEx(progid)
    except Exception as exc:
        if not is_gen_py_cache_error(exc):
            raise
        cache = clear_gen_py_cache()
        try:
            return win32com.client.DispatchEx(progid)
        except Exception as retry_exc:
            raise RuntimeError(
                f'COM 绑定缓存（gen_py）疑似损坏：{cache}；清理后仍无法创建 {progid} 实例：'
                f'{type(retry_exc).__name__}: {retry_exc}'
            ) from retry_exc


def _enum_processes():
    import win32process
    return set(win32process.EnumProcesses())


def _window_pid(hwnd):
    """Process id behind a window handle (0 when the handle is already gone)."""
    import win32process
    _thread, pid = win32process.GetWindowThreadProcessId(hwnd)
    return pid


def _checked_pid(pid, before):
    """Accept a window's process only when it is real and was not there before."""
    if not pid:
        raise OfficeOwnershipError('无法从窗口句柄取得进程号；未关闭也未操作任何实例')
    if pid in before:
        raise OfficeOwnershipError('Office returned an existing user process; left untouched')
    return pid


def _existing_window_hwnd(application):
    """A document window handle already owned by this COM object, if any.

    Word/WPS Writer have no ``Application.Hwnd``; when the object nevertheless
    already carries a document window it belongs to a pre-existing user session,
    so its PID is checked **before** any sentinel document is opened.  A visible
    window/document count without a usable handle is itself an ownership failure:
    silently falling through would open a sentinel document in somebody else's
    session.
    """
    windows = None
    try:
        windows = application.Windows
    except AttributeError:
        # The property does not exist on this application object: no window info.
        windows = None
    except Exception as exc:
        raise OfficeOwnershipError('无法读取 Office 窗口集合；未关闭也未操作任何实例') from exc
    count = 0
    if windows is not None:
        try:
            count = int(windows.Count)
        except Exception as exc:
            # The Windows collection is present but its count is unreadable:
            # falling through would open a sentinel document in an unknown
            # session, so this is an ownership failure, never a silent zero.
            raise OfficeOwnershipError('无法读取 Office 窗口数量；未关闭也未操作任何实例') from exc
    if count > 0:
        try:
            hwnd = windows(1).Hwnd
        except Exception as exc:
            raise OfficeOwnershipError('已有文档窗口但取不到窗口句柄；'
                                       '未关闭也未操作任何实例') from exc
        if not hwnd:
            raise OfficeOwnershipError('已有文档窗口但窗口句柄为空；未关闭也未操作任何实例')
        return hwnd
    documents = None
    try:
        documents = application.Documents
    except AttributeError:
        documents = None
    except Exception as exc:
        raise OfficeOwnershipError('无法读取 Office 文档集合；未关闭也未操作任何实例') from exc
    document_count = 0
    if documents is not None:
        if _declares_count(documents):
            try:
                document_count = int(documents.Count)
            except Exception as exc:
                # The Count member exists (statically or via COM) but cannot be
                # read.  An AttributeError from its getter is *not* "no Count".
                raise OfficeOwnershipError('无法读取 Office 文档数量；'
                                           '未关闭也未操作任何实例') from exc
    if document_count > 0:
        raise OfficeOwnershipError('已有文档但取不到文档窗口句柄；未关闭也未操作任何实例')
    try:
        hwnd = application.ActiveWindow.Hwnd
        return hwnd or None
    except Exception:
        return None


def _application_pid(application, progid, before):
    """The PID that provably owns ``application``; never inferred from process names.

    Excel/WPS Spreadsheet expose ``Application.Hwnd`` directly.  Word/WPS Writer do
    not, so an already-open document window is checked first (it would belong to a
    user session and is rejected without touching ``Documents.Add()``); only when
    there is genuinely no window is a sentinel document opened inside this COM
    object.  Its window PID is taken **before** the document is closed, because a
    closed document's handle no longer resolves to a process.
    """
    hwnd = None
    try:
        hwnd = application.Hwnd
    except AttributeError:
        hwnd = None
    if hwnd:
        return _checked_pid(_window_pid(hwnd), before)
    if progid not in ('Word.Application', 'KWPS.Application'):
        raise OfficeOwnershipError('无法证明 Office 进程归属（既无 Application.Hwnd 也无文档窗口）；'
                                   '未关闭也未操作任何实例')
    existing = _existing_window_hwnd(application)
    if existing:
        return _checked_pid(_window_pid(existing), before)
    document = None
    window = None
    reference = None
    existing = None
    ownership_proven = False
    close_error = None
    try:
        document = application.Documents.Add()
        window = document.ActiveWindow
        hwnd = window.Hwnd if window is not None else None
        # A Word Window keeps its Document: drop the local window before anything
        # can raise, or the traceback frame would keep the sentinel alive.
        window = None
        if not hwnd:
            raise OfficeOwnershipError('哨兵文档没有窗口句柄；未关闭也未操作任何实例')
        pid = _checked_pid(_window_pid(hwnd), before)
        ownership_proven = True
    finally:
        window = None
        existing = None
        if document is not None:
            reference, document = document, None
            try:
                reference.Close(False)
            except Exception as exc:
                # A proven private instance must not hide a failed close; an
                # unproven one must not let Close mask the ownership failure.
                if ownership_proven:
                    # Format to a plain string only: keeping the exception (or its
                    # traceback) alive would keep the Close frame's ``self`` — the
                    # sentinel document — reachable.
                    close_error = f'哨兵文档关闭失败：{type(exc).__name__}: {exc}'
            finally:
                reference = None
        document = None
        # The application holds Application.Documents, which may still retain the
        # unclosed sentinel.  Drop it as well before any close_error is raised, so
        # this frame cannot keep the document alive through ``application``.
        application = None
    if close_error is not None:
        raise OfficeOwnershipError(close_error) from None
    return pid


def private_instance(progid):
    """Start a *new* Office process and prove the returned object owns it.

    ``DispatchEx`` creates a fresh process, but identification can still fail.
    Ownership is only accepted through the application's own ``Hwnd`` (directly,
    or via a sentinel document window opened *inside this COM object*); a merely
    new same-named process is never accepted, because quitting it could close a
    user's own session.  Once ``DispatchEx`` has returned an object, *any* failure
    while proving ownership releases the reference **without** ``Quit()`` and is
    raised as ``OfficeOwnershipError`` (chained to the original cause), so the
    caller never touches an unknown application.

    The process snapshot is taken *before* dispatch.  Every failure there — even a
    missing pywin32 ``ImportError`` — is an ownership failure, not a "host lacks
    Office" signal: the environment check belongs to the acceptance entry point
    (``com_environment()``), so ``DispatchEx`` was never called and must not be
    reported as a skipped test.
    """
    try:
        before = _enum_processes()
    except BaseException as exc:
        raise OfficeOwnershipError(f'无法枚举进程以核对 Office 归属（{exc}）；'
                                   '未创建也未操作任何实例') from exc
    app = _dispatch_ex(progid)
    try:
        pid = _application_pid(app, progid, before)
    except BaseException as exc:
        # Ownership was not proven, so this object is only dropped, never quit.
        app = None
        if isinstance(exc, OfficeOwnershipError):
            raise
        raise OfficeOwnershipError(f'无法证明 Office 进程归属（{exc}）；'
                                   '未关闭也未操作任何实例') from exc
    return app, pid


def calibrated_width(sheet, col, mm):
    column = sheet.Columns(col)
    desired = mm * 72 / 25.4
    for _ in range(4):
        current = float(column.Width)
        if abs(current - desired) < .6:
            break
        column.ColumnWidth = float(column.ColumnWidth) * desired / current
    if abs(float(column.Width) - desired) > 1.5:
        raise ValueError('Could not set physical column width')


def prepare_land_print(sheet, spec):
    if spec['category'] == 'summary':
        return  # already configured as one page wide and one page tall
    total = spec['total_row']
    intended = [s['first'] for s in spec['sections'][1:]]
    # The active printer may insert a break before a manual break. Reduce
    # scale only when that actually happens in the selected Office host.
    for scale in range(int(sheet.PageSetup.Zoom), 9, -1):
        sheet.PageSetup.Zoom = scale
        actual = [br.Location.Column for br in sheet.VPageBreaks]
        if actual == intended:
            break
    else:
        raise ValueError(f"{sheet.Name}: print columns cannot fit in the planned sections")
    if any(br.Location.Row == total for br in sheet.HPageBreaks):
        sheet.HPageBreaks.Add(sheet.Cells(total - 1, 1))


def land_pages(sheet, spec):
    start, total = spec['data_start'], spec['total_row']
    breaks = [] if spec['category'] == 'summary' else sorted({
        br.Location.Row for br in sheet.HPageBreaks if start < br.Location.Row <= total})
    bounds = [start, *breaks, total + 1]
    def text(row, col):
        cell = sheet.Cells(row, col)
        value = cell.Value2
        return '' if type(value) in (int, float) and value == 0 else str(cell.Text or '')
    return [
        {'rows': [[text(row, col) for col in section['columns']]
                  for row in range(first, stop)],
         'total': stop == total + 1, 'headers': section['headers']}
        for section in spec['sections'] for first, stop in zip(bounds, bounds[1:])
    ]


def export(config, output, engine='excel'):
    if engine not in {'excel', 'wps'}:
        raise ValueError('Unsupported Office engine')
    output = Path(output).resolve()
    if output.exists():
        raise FileExistsError('Use a new export directory')
    entries = config['files']
    kinds = [entry['kind'] for entry in entries]
    if len(kinds) != len(set(kinds)) or any(k not in {'audit', 'materials', 'opinion'} for k in kinds):
        raise ValueError('Distinct audit/materials/opinion kinds required')
    for entry in entries:
        file = Path(entry['file']).resolve()
        if file.suffix.lower() not in {'.xlsx', '.docx'}:
            raise ValueError('Only xlsx and docx candidates supported')
        if file.suffix.lower() == '.xlsx':
            layout = load(entry['layout'])
            if layout['workbook_sha256'] != sha(file) or Path(layout['workbook']).resolve() != file:
                raise ValueError('Layout belongs to another workbook version')
    output.mkdir(parents=True)
    result = {'schema_version': 2, 'batch': config['batch'], 'tool': engine,
              'files': {}, 'source_hashes': {}, 'exports': [], 'recalculated': False}
    spreadsheet = word = None
    try:
        for entry in entries:
            source = Path(entry['file']).resolve()
            before = sha(source)
            candidate = output / candidate_name(entry['kind'], source.suffix.lower())
            shutil.copy2(source, candidate)
            kind = entry['kind']
            if candidate.suffix == '.xlsx':
                if spreadsheet is None:
                    spreadsheet, pid = private_instance('Excel.Application' if engine == 'excel' else 'KET.Application')
                    spreadsheet.Visible = False
                    spreadsheet.DisplayAlerts = False
                    # Disable macros and external link updates when opening candidates.
                    spreadsheet.AutomationSecurity = 3
                    result['spreadsheet_version'] = str(spreadsheet.Version)
                    result['spreadsheet_pid'] = pid
                book = spreadsheet.Workbooks.Open(str(candidate), 0, False)
                layout = load(entry['layout'])
                try:
                    for spec in layout['sheets']:
                        sheet = book.Worksheets(spec['sheet'])
                        if spec.get('land_layout'):
                            sheet.Select(True)
                            prepare_land_print(sheet, spec)
                            continue
                        for col, width in enumerate(spec['widths_mm'], 1):
                            calibrated_width(sheet, col, width)
                        sheet.PageSetup.PaperSize = 9
                        sheet.PageSetup.Orientation = 2 if spec['orientation'] == 'landscape' else 1
                        sheet.PageSetup.Zoom = 100
                    spreadsheet.CalculateFull()
                    book.Worksheets(layout['sheets'][0]['sheet']).Select(True)
                    book.Save()
                    book.Close(False)
                    book = None
                    book = spreadsheet.Workbooks.Open(str(candidate), 0, True)
                    for index, spec in enumerate(layout['sheets'], 1):
                        sheet = book.Worksheets(spec['sheet'])
                        pdf = output / f'{kind}-{index:02d}.pdf'
                        # Worksheet.ExportAsFixedFormat can include every
                        # grouped tab. Select only this sheet before exporting.
                        sheet.Select(True)
                        sheet.ExportAsFixedFormat(0, str(pdf))
                        if spec.get('land_layout'):
                            expected_pages = land_pages(sheet, spec)
                        else:
                            expected_pages = []
                            for first, last in spec['page_rows']:
                                rows = []
                                for row in range(first, last + 1):
                                    rows.append([str(sheet.Cells(row, col).Text or '') for col in range(1, len(spec['columns']) + 1)])
                                expected_pages.append({'rows': rows, 'total': spec['total_row'] is not None and first <= spec['total_row'] <= last})
                        result['exports'].append({'kind': kind, 'source': str(candidate), 'pdf': str(pdf),
                            'pdf_sha256': sha(pdf), 'sheet': spec['sheet'], 'category': spec['category'],
                            'orientation': spec['orientation'], 'title': spec['title'],
                            'headers': spec.get('labels', []), 'expected_pages': expected_pages,
                            'land_layout': bool(spec.get('land_layout')),
                            'font_pt': None if spec.get('land_layout') else 12,
                            'title_pt': None if spec.get('land_layout') else 22,
                            'margins_mm': spec['margins_mm']})
                finally:
                    if book is not None:
                        book.Close(False)
                # Read from disk after the producing instance has released the file.
                from openpyxl import load_workbook
                readback = load_workbook(candidate, data_only=True)
                try:
                    if any(spec.get('land_layout') for spec in layout['sheets']):
                        if readback.sheetnames != [spec['sheet'] for spec in layout['sheets']]:
                            raise ValueError('Land workbook must contain exactly the summary and detail sheets')
                    for spec in layout['sheets']:
                        sheet = readback[spec['sheet']]
                        if spec.get('land_layout') and (
                            sheet['A1'].font.sz != 22 or not sheet['A1'].font.bold
                            or sheet['A1'].value != spec['title']
                            or sheet.oddHeader.center.text != spec['title']
                            or sheet.oddHeader.center.size != 22
                            or 'Bold' not in (sheet.oddHeader.center.font or '')
                            or sheet.sheet_view.view != 'pageBreakPreview'
                            or sheet.sheet_view.showZeros is not False
                        ):
                            raise ValueError(f'{sheet.title}: expected 22 pt bold matching titles, page-break preview and hidden zeros')
                        for row in sheet:
                            for cell in row:
                                if cell.data_type == 'e':
                                    raise ValueError(f'Formula error in {spec["sheet"]}!{cell.coordinate}')
                    layout['workbook'] = str(candidate)
                    layout['workbook_sha256'] = sha(candidate)
                    layout_path = output / f'{kind}.layout.json'
                    layout_path.write_text(json.dumps(layout, ensure_ascii=False, indent=2), encoding='utf8')
                finally:
                    readback.close()
            else:
                if word is None:
                    word, pid = private_instance('Word.Application' if engine == 'excel' else 'KWPS.Application')
                    word.Visible = False
                    word.DisplayAlerts = 0
                    word.AutomationSecurity = 3
                    result['word_version'] = str(word.Version)
                    result['word_pid'] = pid
                doc = word.Documents.Open(str(candidate), ReadOnly=False, AddToRecentFiles=False)
                try:
                    doc.Fields.Update()
                    doc.Repaginate()
                    for section in doc.Sections:
                        for part in list(section.Headers) + list(section.Footers):
                            if part.Exists:
                                part.Range.Fields.Update()
                    doc.Save()
                    pdf = output / f'{kind}.pdf'
                    doc.ExportAsFixedFormat(str(pdf), 17)
                    result['exports'].append({'kind': kind, 'source': str(candidate), 'pdf': str(pdf),
                        'pdf_sha256': sha(pdf), 'orientation': 'portrait', 'font_pt': entry.get('font_pt', 12),
                        'title_pt': None, 'headers': [], 'expected_pages': [],
                        'margins_mm': entry.get('margins_mm', {'left': 10, 'right': 10, 'top': 10, 'bottom': 10})})
                finally:
                    doc.Close(SaveChanges=False)
                from docx import Document
                Document(candidate)  # fresh package readback
            if sha(source) != before:
                raise ValueError('Original candidate changed during export')
            result['files'][kind] = str(candidate)
            result['source_hashes'][str(candidate)] = sha(candidate)
            print(f'{kind}: saved, read back and exported', flush=True)
        result['recalculated'] = True
    finally:
        if word is not None:
            word.Quit()
        if spreadsheet is not None:
            spreadsheet.Quit()
    result_path = output / 'export.json'
    result_path.write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding='utf8')
    return result


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--config', required=True); parser.add_argument('--output', required=True)
    parser.add_argument('--engine', choices=['excel', 'wps'], default='excel')
    args = parser.parse_args()
    export(load(args.config), args.output, args.engine)


if __name__ == '__main__':
    main()
