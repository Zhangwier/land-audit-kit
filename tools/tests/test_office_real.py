"""Real Office/WPS acceptance entry point; opt in with LAND_AUDIT_OFFICE_REAL=1.

The default suite replaces the Office adapter, so this file is the only place that
starts a real desktop spreadsheet application.  It is skipped unless the operator
explicitly asks for it and it never touches a business workbook.

Ownership rules (the same ones the production tools follow):

* the application is started through ``office_export.private_instance()``, which
  proves a **new** process was created and refuses to hand back a user's existing
  session, so ``Visible``/``DisplayAlerts`` are only ever set on a private process;
* ``Quit()`` runs only on that confirmed private instance;
* only a genuinely missing environment (no pywin32, no COM, no installed
  application) is skipped.  An application that *did* start but cannot open the
  synthetic workbook is a **failure**, never a skip.
"""
from __future__ import annotations

import os
from pathlib import Path
import sys
import tempfile
import types
import unittest
from unittest.mock import patch

TOOLS = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(TOOLS))

ENABLED = os.environ.get('LAND_AUDIT_OFFICE_REAL') == '1'
# KET is the WPS spreadsheet application; KWPS is the word processor.
PROGIDS = {'wps': 'KET.Application', 'et': 'KET.Application', 'excel': 'Excel.Application'}

# Only these prove "this host simply lacks the application".  Any other COM
# failure means an application *did* start (or failed for a real reason) and must
# be reported as a failure, never skipped.
MISSING_ENVIRONMENT = {
    0x80040154,  # REGDB_E_CLASSNOTREG  — ProgID not registered
    0x800401F3,  # CO_E_CLASSSTRING     — invalid class string
    0x80080005,  # CO_E_SERVER_EXEC_FAILURE — executable could not be started
    0x80070002,  # HRESULT_FROM_WIN32(ERROR_FILE_NOT_FOUND)
}


def engine_progid():
    engine = os.environ.get('LAND_AUDIT_OFFICE_ENGINE', 'wps').lower()
    if engine not in PROGIDS:
        raise ValueError('LAND_AUDIT_OFFICE_ENGINE 只支持 wps/et/excel')
    return PROGIDS[engine]


def is_missing_environment(exc):
    """True only for 'no such application on this machine' HRESULTs."""
    hresult = getattr(exc, 'hresult', None)
    if hresult is None:
        args = getattr(exc, 'args', ())
        hresult = args[0] if args and isinstance(args[0], int) else None
    if hresult is None:
        return False
    return (hresult & 0xFFFFFFFF) in MISSING_ENVIRONMENT


class EngineProgIdTests(unittest.TestCase):
    """Runs without Office: the spreadsheet ProgID must be KET, never the word processor."""

    def setUp(self):
        # Pin the environment explicitly; never inherit an operator's engine choice.
        self.previous = os.environ.get('LAND_AUDIT_OFFICE_ENGINE')

    def tearDown(self):
        if self.previous is None:
            os.environ.pop('LAND_AUDIT_OFFICE_ENGINE', None)
        else:
            os.environ['LAND_AUDIT_OFFICE_ENGINE'] = self.previous

    def test_wps_spreadsheet_progid_is_ket(self):
        os.environ['LAND_AUDIT_OFFICE_ENGINE'] = 'wps'
        self.assertEqual(engine_progid(), 'KET.Application')
        self.assertNotIn('KWPS', engine_progid())

    def test_engine_aliases_and_rejection(self):
        for name in ('et', 'WPS', 'Excel'):
            os.environ['LAND_AUDIT_OFFICE_ENGINE'] = name
            self.assertIn(engine_progid(), {'KET.Application', 'Excel.Application'})
        os.environ['LAND_AUDIT_OFFICE_ENGINE'] = 'word'
        with self.assertRaisesRegex(ValueError, 'wps/et/excel'):
            engine_progid()


@unittest.skipUnless(ENABLED, '真实 Office 验收需设置 LAND_AUDIT_OFFICE_REAL=1')
class RealOfficeTests(unittest.TestCase):
    def setUp(self):
        parent = os.environ.get('LAND_AUDIT_TEST_DIR')
        if not parent:
            raise RuntimeError('Set LAND_AUDIT_TEST_DIR to the current scratch session')
        self.tmp = tempfile.TemporaryDirectory(dir=parent)
        self.root = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def com_environment(self):
        """Return (office_export, com_error) or skip when the host genuinely lacks COM.

        This is the **only** place pywin32 availability is decided.  Everything
        after it — including the process snapshot inside ``private_instance`` — is
        a real failure when it raises, so an ``ImportError`` there must never turn
        into a skip.
        """
        try:
            import win32com.client  # noqa: F401
            import win32process  # noqa: F401
            from pywintypes import com_error
        except ImportError:  # pragma: no cover - depends on the host
            self.skipTest('本机未安装 pywin32，无法运行真实 Office 验收')
        import office_export
        return office_export, com_error

    def private_application(self, office_export, com_error):
        """Start a provably private instance, skipping only if the app is absent.

        Only a ``DispatchEx`` failure that *is* an absent environment (one of the
        four "no such application" HRESULTs) may skip.  ``ImportError`` is *not*
        handled here: ``com_environment()`` already proved pywin32 is installed, so
        an import failure now is a real defect and must fail.  Once an application
        object exists, an ownership failure is an ``OfficeOwnershipError`` — never
        a skip, even when its ``__cause__`` is a ``com_error`` carrying
        ``CO_E_SERVER_EXEC_FAILURE``.  Any other ordinary ``OSError``/``com_error``
        is a failure too.
        """
        try:
            return office_export.private_instance(engine_progid())
        except com_error as exc:  # pragma: no cover - host specific
            if is_missing_environment(exc):
                self.skipTest(f'本机未注册所选 Office 应用（{engine_progid()}）: {exc}')
            raise
        except OSError as exc:  # pragma: no cover - host specific
            raise AssertionError(f'本机 Office 启动失败，不是缺应用: {exc}') from exc

    def test_engine_round_trip_on_synthetic_workbook(self):
        office_export, com_error = self.com_environment()
        from openpyxl import Workbook
        book = Workbook()
        sheet = book.active
        sheet['A1'] = 'REAL OFFICE SYNTHETIC CHECK'
        sheet['B1'] = 42
        source = self.root / 'synthetic.xlsx'
        book.save(source)
        book.close()
        application, pid = self.private_application(office_export, com_error)
        self.assertIsInstance(pid, int)
        try:
            # Safe: private_instance proved this process is new.
            application.Visible = False
            application.DisplayAlerts = False
            workbook = application.Workbooks.Open(str(source), ReadOnly=True)
            try:
                value = workbook.Worksheets(1).Range('B1').Value
            finally:
                workbook.Close(SaveChanges=False)
            # Outside any except: an assertion failure must stay a failure.
            self.assertEqual(float(value), 42.0)
        finally:
            application.Quit()

    def test_started_application_that_cannot_open_the_workbook_fails(self):
        # A real instance exists, so a broken open is a failure, not a skip.
        office_export, com_error = self.com_environment()
        from openpyxl import Workbook
        book = Workbook()
        book.active['A1'] = 'x'
        source = self.root / 'broken.xlsx'
        book.save(source)
        book.close()
        source.write_bytes(b'NOT AN OFFICE PACKAGE')
        application, _pid = self.private_application(office_export, com_error)
        try:
            application.Visible = False
            application.DisplayAlerts = False
            with self.assertRaises(Exception):
                application.Workbooks.Open(str(source), ReadOnly=True)
        finally:
            application.Quit()


class MissingEnvironmentTests(unittest.TestCase):
    """HRESULT classification runs without Office and pins the skip boundary."""

    class _Error(Exception):
        def __init__(self, hresult):
            super().__init__(hresult)
            self.hresult = hresult

    def test_registered_missing_applications_skip(self):
        for code in (0x80040154, 0x800401F3, 0x80080005, 0x80070002):
            self.assertTrue(is_missing_environment(self._Error(code - (1 << 32)
                                                              if code & 0x80000000 else code)))

    def test_real_failures_are_not_treated_as_missing(self):
        for code in (0x800A03EC, 0x80004005, 0x80010108, 0x80020009):
            signed = code - (1 << 32) if code & 0x80000000 else code
            self.assertFalse(is_missing_environment(self._Error(signed)))
        self.assertFalse(is_missing_environment(RuntimeError('无法证明 Office 进程归属')))
        self.assertFalse(is_missing_environment(OSError('disk full')))

    # ---- ownership probes, no real COM object ---------------------------
    @staticmethod
    def _office():
        import office_export
        return office_export

    def test_sentinel_pid_is_taken_before_the_document_is_closed(self):
        # GetWindowThreadProcessId stops resolving a handle once its document is
        # closed, so the PID must be read before Close(False).  The fake makes the
        # handle die on close: reading it afterwards would yield 0 and fail.
        office = self._office()
        closed = []
        window = types.SimpleNamespace(Hwnd=4242)

        class Document:
            @property
            def ActiveWindow(self):
                return window

            def Close(self, save):
                closed.append(save)
                window.Hwnd = 0

        class Documents:
            def Add(self):
                return Document()

        app = types.SimpleNamespace(Documents=Documents())
        with patch.object(office, '_enum_processes', return_value={1, 2}), \
             patch.object(office, '_window_pid', side_effect=lambda hwnd: hwnd or 0), \
             patch.object(office, '_dispatch_ex', return_value=app):
            instance, pid = office.private_instance('Word.Application')
        self.assertIs(instance, app)
        self.assertEqual(pid, 4242)
        self.assertEqual(closed, [False])

    def test_existing_user_window_is_rejected_without_a_sentinel_document(self):
        office = self._office()
        events = []

        class WindowsCollection:
            Count = 1

            def __call__(self, index):
                return types.SimpleNamespace(Hwnd=99)

        class DocumentsStub:
            def Add(self):
                events.append('Documents.Add')
                raise AssertionError('已有用户会话时不得打开哨兵文档')

        class App:
            Windows = WindowsCollection()
            Documents = DocumentsStub()
            Hwnd = property(lambda self: (_ for _ in ()).throw(AttributeError('Hwnd')))

            def Quit(self):
                events.append('Quit')

        app = App()
        with patch.object(office, '_enum_processes', return_value={42}), \
             patch.object(office, '_window_pid', return_value=42), \
             patch.object(office, '_dispatch_ex', return_value=app):
            with self.assertRaises(office.OfficeOwnershipError):
                office.private_instance('Word.Application')
        self.assertEqual(events, [])
        self.assertNotIn('Documents.Add', events)
        self.assertNotIn('Quit', events)

    def test_user_window_count_without_a_usable_handle_never_opens_a_document(self):
        office = self._office()
        events = []

        class BadWindows:
            Count = 1

            def __call__(self, index):
                raise OSError('no usable handle')

        class DocumentsStub:
            Count = 0

            def Add(self):
                events.append('Documents.Add')
                raise AssertionError('不得打开哨兵文档')

        class App:
            Windows = BadWindows()
            Documents = DocumentsStub()
            Hwnd = property(lambda self: (_ for _ in ()).throw(AttributeError('Hwnd')))

            def Quit(self):
                events.append('Quit')

        with patch.object(office, '_enum_processes', return_value=set()), \
             patch.object(office, '_dispatch_ex', return_value=App()):
            with self.assertRaises(office.OfficeOwnershipError):
                office.private_instance('Word.Application')
        self.assertEqual(events, [])

        class DocumentsWithItems:
            Count = 1

            def Add(self):
                events.append('Documents.Add')
                raise AssertionError('不得打开哨兵文档')

        class AppWithDocuments:
            Documents = DocumentsWithItems()
            Hwnd = property(lambda self: (_ for _ in ()).throw(AttributeError('Hwnd')))

        with patch.object(office, '_enum_processes', return_value=set()), \
             patch.object(office, '_dispatch_ex', return_value=AppWithDocuments()):
            with self.assertRaises(office.OfficeOwnershipError):
                office.private_instance('Word.Application')
        self.assertEqual(events, [])

        class UnreadableCountWindows:
            @property
            def Count(self):
                raise OSError('cannot read window count')

        class AppWithUnreadableWindowCount:
            Windows = UnreadableCountWindows()
            Documents = DocumentsStub()
            Hwnd = property(lambda self: (_ for _ in ()).throw(AttributeError('Hwnd')))

        with patch.object(office, '_enum_processes', return_value=set()), \
             patch.object(office, '_dispatch_ex',
                          return_value=AppWithUnreadableWindowCount()):
            with self.assertRaisesRegex(office.OfficeOwnershipError, '窗口数量'):
                office.private_instance('Word.Application')
        self.assertEqual(events, [])

        class UnreadableCountDocuments:
            @property
            def Count(self):
                raise OSError('cannot read document count')

            def Add(self):
                events.append('Documents.Add')
                raise AssertionError('不得打开哨兵文档')

        class AppWithUnreadableDocumentCount:
            Documents = UnreadableCountDocuments()
            Hwnd = property(lambda self: (_ for _ in ()).throw(AttributeError('Hwnd')))

        with patch.object(office, '_enum_processes', return_value=set()), \
             patch.object(office, '_dispatch_ex',
                          return_value=AppWithUnreadableDocumentCount()):
            with self.assertRaisesRegex(office.OfficeOwnershipError, '文档数量'):
                office.private_instance('Word.Application')
        self.assertEqual(events, [])

    def test_documents_count_getter_attribute_error_is_not_swallowed(self):
        # A Count *getter* raising AttributeError is a real read failure, not
        # "this object has no Count": falling through would open a sentinel
        # document in an unknown session.
        office = self._office()
        events = []

        class BrokenCountDocuments:
            @property
            def Count(self):
                raise AttributeError('broken Count getter')

            def Add(self):
                events.append('Documents.Add')
                raise AssertionError('不得打开哨兵文档')

        class App:
            Documents = BrokenCountDocuments()
            Hwnd = property(lambda self: (_ for _ in ()).throw(AttributeError('Hwnd')))

        with patch.object(office, '_enum_processes', return_value=set()), \
             patch.object(office, '_dispatch_ex', return_value=App()):
            with self.assertRaisesRegex(office.OfficeOwnershipError, '文档数量'):
                office.private_instance('Word.Application')
        self.assertEqual(events, [])

    def test_failed_close_after_proven_ownership_releases_the_sentinel_reference(self):
        import gc
        import weakref

        office = self._office()
        refs = []

        class Document:
            def __init__(self):
                # Word's Window.Document points back at the document.  This cycle
                # is what a lingering ``window`` local would keep alive.
                self._window = types.SimpleNamespace(Hwnd=4242, Document=self)

            @property
            def ActiveWindow(self):
                return self._window

            def Close(self, save):
                # Raise a fresh exception: keeping one in a local would keep this
                # frame's ``self`` alive through its traceback and make the
                # weakref assertion below meaningless.
                raise OSError('close failed')

        class DocumentsStub:
            Count = 0

            def __init__(self):
                # The COM collection still holds the document when Close fails.
                self.items = []

            def Add(self):
                document = Document()
                self.items.append(document)
                refs.append(weakref.ref(document))
                return document

        class App:
            def __init__(self):
                # Own the collection on the instance (not the class): once the
                # application reference is dropped, this whole chain must be
                # collectable even while the exception stays alive.
                self.Documents = DocumentsStub()
            Hwnd = property(lambda self: (_ for _ in ()).throw(AttributeError('Hwnd')))

        with patch.object(office, '_enum_processes', return_value=set()), \
             patch.object(office, '_window_pid', return_value=777), \
             patch.object(office, '_dispatch_ex', return_value=App()):
            try:
                office.private_instance('Word.Application')
            except office.OfficeOwnershipError as exc:
                # Keep the exception *with* its traceback: unittest's
                # assertRaises context strips it, which would hide the very
                # frame-reference leak this test exists to catch.
                error = exc
            else:
                self.fail('未抛 OfficeOwnershipError')
        # The Close failure is reported as text only: keeping the original
        # exception (or its traceback) would keep the Close frame's ``self`` — the
        # sentinel document — reachable.
        self.assertIsNone(error.__cause__)
        self.assertIsNone(error.__context__)
        self.assertIn('哨兵文档关闭失败', str(error))
        self.assertIn('OSError', str(error))
        self.assertEqual(len(refs), 1)
        # Keep the exception (and its traceback) alive while asserting: the frame
        # must not reach the document through ``application`` -> Documents either.
        gc.collect()
        self.assertIsNone(refs[0](), '哨兵文档仍经 application/Documents 被引用，未释放')
        self.assertIsNotNone(error.__traceback__)

    def test_process_snapshot_failure_is_an_ownership_error_and_never_skips(self):
        office = self._office()
        events = []

        def failing_enum():
            events.append('enum')
            raise OSError('cannot enumerate processes')

        with patch.object(office, '_enum_processes', side_effect=failing_enum), \
             patch.object(office, '_dispatch_ex',
                          side_effect=AssertionError('DispatchEx must not run')):
            with self.assertRaises(office.OfficeOwnershipError) as caught:
                office.private_instance('Word.Application')
        self.assertIsInstance(caught.exception.__cause__, OSError)
        self.assertEqual(events, ['enum'])

        class FakeComError(Exception):
            def __init__(self, hresult):
                super().__init__(hresult)
                self.hresult = hresult - (1 << 32) if hresult & 0x80000000 else hresult

        def failing_com_enum():
            raise FakeComError(0x80080005)

        with patch.object(office, '_enum_processes', side_effect=failing_com_enum), \
             patch.object(office, '_dispatch_ex',
                          side_effect=AssertionError('DispatchEx must not run')):
            with self.assertRaises(office.OfficeOwnershipError) as caught:
                office.private_instance('Word.Application')
        self.assertTrue(is_missing_environment(caught.exception.__cause__))

        case = RealOfficeTests('test_engine_round_trip_on_synthetic_workbook')

        def ownership_error(progid):
            raise office.OfficeOwnershipError('无法枚举进程') from OSError('x')

        with self.assertRaises(office.OfficeOwnershipError):
            case.private_application(types.SimpleNamespace(private_instance=ownership_error),
                                     FakeComError)

        def no_pywin32():
            events.append('import-error')
            raise ImportError('No module named win32process')

        # pywin32 availability is decided by com_environment(), so an ImportError
        # from the snapshot phase is a real failure: DispatchEx never ran.
        with patch.object(office, '_enum_processes', side_effect=no_pywin32), \
             patch.object(office, '_dispatch_ex',
                          side_effect=AssertionError('DispatchEx must not run')):
            with self.assertRaises(office.OfficeOwnershipError) as caught:
                office.private_instance('Word.Application')
        self.assertIsInstance(caught.exception.__cause__, ImportError)
        self.assertEqual(events[-1], 'import-error')
        with patch.object(office, '_enum_processes', side_effect=no_pywin32), \
             patch.object(office, '_dispatch_ex',
                          side_effect=AssertionError('DispatchEx must not run')):
            with self.assertRaises(office.OfficeOwnershipError):
                case.private_application(office, FakeComError)

    def test_ownership_failure_with_missing_environment_hresult_fails_not_skips(self):
        # DispatchEx succeeds, then Hwnd / Documents.Add fails with
        # CO_E_SERVER_EXEC_FAILURE.  That is an ownership failure, so the real
        # acceptance entry point must fail — never skip on the wrapped cause.
        office = self._office()

        class FakeComError(Exception):
            def __init__(self, hresult):
                super().__init__(hresult)
                self.hresult = hresult - (1 << 32) if hresult & 0x80000000 else hresult

        failure = FakeComError(0x80080005)

        class ExcelApp:
            @property
            def Hwnd(self):
                raise failure

        with patch.object(office, '_enum_processes', return_value=set()), \
             patch.object(office, '_dispatch_ex', return_value=ExcelApp()):
            with self.assertRaises(office.OfficeOwnershipError) as caught:
                office.private_instance('Excel.Application')
        self.assertIs(caught.exception.__cause__, failure)
        self.assertTrue(is_missing_environment(caught.exception.__cause__))

        class FailingDocuments:
            def Add(self):
                raise failure

        class WordApp:
            Hwnd = property(lambda self: (_ for _ in ()).throw(AttributeError('Hwnd')))
            Documents = FailingDocuments()

        with patch.object(office, '_enum_processes', return_value=set()), \
             patch.object(office, '_dispatch_ex', return_value=WordApp()):
            with self.assertRaises(office.OfficeOwnershipError) as caught:
                office.private_instance('Word.Application')
        self.assertIs(caught.exception.__cause__, failure)

        case = RealOfficeTests('test_engine_round_trip_on_synthetic_workbook')

        def ownership_error(progid):
            raise office.OfficeOwnershipError('无法证明 Office 进程归属') from failure

        with self.assertRaises(office.OfficeOwnershipError):
            case.private_application(types.SimpleNamespace(private_instance=ownership_error),
                                     FakeComError)

        def dispatch_missing(progid):
            raise failure

        # Only a DispatchEx failure that *is* the missing environment may skip.
        with self.assertRaises(unittest.SkipTest):
            case.private_application(types.SimpleNamespace(private_instance=dispatch_missing),
                                     FakeComError)


if __name__ == '__main__':
    unittest.main()
