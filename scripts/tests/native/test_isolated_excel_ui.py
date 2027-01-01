from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
import unittest
from unittest.mock import patch
from xml.etree import ElementTree
from zipfile import ZipFile

from isolated_excel_ui import (
    ExcelOwner, ProbeError, bounded_points, check_synthetic_compile_dialog, color_state, confirm_excel_exit,
    OPEN_SHAPE, SOURCE_SHEET, click_synthetic_shape, connect_startup, double_click_cell, failure_record, write_startup_book,
)


class IsolatedExcelUiTests(unittest.TestCase):
    def test_late_exit_requires_the_same_handle_and_a_confirmed_zero_code(self):
        for worker, observations, code, error in (
                (0, [0], 0, None), (0, [258, 0], 0, None),
                (0, [258, 0], 1, "excel_exit_nonzero"),
                (0, [258, 258], None, "excel_exit_unconfirmed"),
                (1, [258], None, "excel_exit_unconfirmed"),
                (0, [-1], None, "excel_exit_unconfirmed")):
            with self.subTest(worker=worker, observations=observations, code=code):
                report = {"workerExitCode": worker, "excelExitCode": None}
                handle, observed, waits = object(), iter(observations), []

                def wait(target, duration):
                    self.assertIs(handle, target)
                    waits.append(duration)
                    return next(observed)

                def exit_code(target):
                    self.assertIs(handle, target)
                    self.assertIsNotNone(code)
                    return code

                api = SimpleNamespace(event=SimpleNamespace(WAIT_TIMEOUT=258, WAIT_OBJECT_0=0,
                                                           WaitForSingleObject=wait),
                                      process=SimpleNamespace(GetExitCodeProcess=exit_code))
                if error:
                    with self.assertRaisesRegex(ProbeError, "^" + error + "$"):
                        confirm_excel_exit(api, handle, report)
                else:
                    confirm_excel_exit(api, handle, report)
                self.assertEqual(waits, [10000, 60000][:len(observations)])
                self.assertEqual(report.get("excelExitDelayed", False), observations[0] == 258)
                self.assertEqual(report["excelExitCode"], code)

    def test_startup_timeout_distinguishes_owned_dialog_without_interacting(self):
        for windows, expected in (([42], "startup_timeout_with_owned_dialog"),
                                  ([], "startup_excel_window_unavailable"),
                                  (None, "startup_excel_window_unavailable")):
            def observe(kind):
                self.assertEqual(kind, "#32770")
                if windows is None:
                    raise ProbeError("excel_process_identity_changed")
                return windows

            with self.subTest(windows=windows), patch("isolated_excel_ui.bounded_wait",
                                                      side_effect=ProbeError("startup_excel_window_unavailable")):
                with self.assertRaisesRegex(ProbeError, "^" + expected + "$"):
                    connect_startup(SimpleNamespace(top_windows=observe), Path("startup.xlsx"))

    def menu_target(self):
        clicks = []
        book = Path("fixture.xlsm")
        shape = SimpleNamespace(ID=42, Name=OPEN_SHAPE, Left=110, Top=80, Width=72, Height=24,
                                Parent=SimpleNamespace(Name=SOURCE_SHEET, Parent=SimpleNamespace(FullName=str(book))))
        app = SimpleNamespace(ActiveSheet=SimpleNamespace(Shapes=SimpleNamespace(Item=lambda _: shape)))

        def wrong_pane(_):
            raise AssertionError("Only pane 2 contains the synthetic shape")

        panes = [SimpleNamespace(VisibleRange=SimpleNamespace(Left=x, Top=y, Width=w, Height=h),
                                 PointsToScreenPixelsX=wrong_pane, PointsToScreenPixelsY=wrong_pane)
                 for x, y, w, h in ((0, 0, 50, 110), (50, 0, 200, 110),
                                    (0, 110, 50, 100), (50, 110, 200, 100))]
        panes[1].PointsToScreenPixelsX = lambda x: 2 * x + 10
        panes[1].PointsToScreenPixelsY = lambda y: 2 * y + 20
        window = SimpleNamespace(Hwnd=10, Zoom=125, FreezePanes=True, RangeFromPoint=lambda x, y: shape,
                                 Panes=SimpleNamespace(Count=4, Item=lambda index: panes[index-1]))
        gui = SimpleNamespace(ScreenToClient=lambda hwnd, pt: (pt[0]-10, pt[1]-20),
                              GetClientRect=lambda hwnd: (0, 0, 400, 300))
        owner = SimpleNamespace(windows=SimpleNamespace(gui=gui), client=lambda frame: 11,
                                assert_active=lambda *_: None, check_hit=lambda hwnd, pt: (hwnd, pt),
                                click=lambda hwnd, pt: clicks.append((hwnd, pt)))
        return owner, app, window, book, clicks

    def test_header_double_click_requires_verified_cell_and_window(self):
        for fault in (None, "wrong_cell", "wrong_sheet", "another_book", "occlusion", "client_change", "panes"):
            with self.subTest(fault=fault):
                owner, app, window, book, clicks = self.menu_target()
                cell = SimpleNamespace(Left=100, Top=0, Width=48, Height=16, Address="$C$1",
                                       Parent=SimpleNamespace(Name=SOURCE_SHEET, Parent=SimpleNamespace(FullName=str(book))))
                pane = window.Panes.Item(2)
                window.Panes = SimpleNamespace(Count=2 if fault == "panes" else 1, Item=lambda _: pane)
                window.RangeFromPoint = lambda x, y: cell
                owner.click = lambda hwnd, pt, double: clicks.append((hwnd, pt, double))
                if fault == "wrong_cell":
                    cell.Address = "$C$2"
                elif fault == "wrong_sheet":
                    cell.Parent.Name = "Another"
                elif fault == "another_book":
                    cell.Parent.Parent.FullName = "another.xlsm"
                elif fault == "occlusion":
                    owner.check_hit = lambda hwnd, pt: (12, pt)
                elif fault == "client_change":
                    clients = iter((11, 12))
                    owner.client = lambda frame: next(clients)
                if fault:
                    with self.assertRaises(ProbeError):
                        double_click_cell(owner, app, window, book, cell, "$C$1")
                    self.assertEqual(clicks, [])
                else:
                    double_click_cell(owner, app, window, book, cell, "$C$1")
                    self.assertEqual(clicks, [(11, (248, 16), True)])

    def test_click_messages_recheck_owner_before_each_dispatch(self):
        for stale in (False, True):
            with self.subTest(stale=stale):
                sent = []
                gui = SimpleNamespace(GetClientRect=lambda hwnd: (0, 0, 200, 200),
                                      PostMessage=lambda *args: sent.append(args))
                con = SimpleNamespace(WM_MOUSEMOVE=1, WM_LBUTTONDOWN=2, WM_LBUTTONUP=3, WM_LBUTTONDBLCLK=4)

                def verify(hwnd):
                    if stale and len(sent) >= 3:
                        raise ProbeError("owner_changed")

                owner = SimpleNamespace(assert_window=verify, windows=SimpleNamespace(gui=gui, con=con))
                if stale:
                    with self.assertRaisesRegex(ProbeError, "owner_changed"):
                        ExcelOwner.click(owner, 11, (32, 13), double=True)
                else:
                    ExcelOwner.click(owner, 11, (32, 13), double=True)
                messages = [(1, 0), (2, 1), (3, 0)] + ([] if stale else [(4, 1), (3, 0)])
                self.assertEqual(sent, [(11, msg, flags, 32 | (13 << 16)) for msg, flags in messages])

    def test_pane_hit_checks_shape_before_single_client_click(self):
        owner, app, window, book, clicks = self.menu_target()
        observed = []
        window.RangeFromPoint = lambda x, y: observed.append((x, y)) or app.ActiveSheet.Shapes.Item(OPEN_SHAPE)
        hit = click_synthetic_shape(owner, app, window, book)
        self.assertEqual(hit, {"pane": 2, "zoom": 125, "frozen": True, "shapeId": 42})
        self.assertEqual(len(set(observed)), 5)
        self.assertEqual(observed[-1], (302, 204))
        self.assertEqual(clicks, [(11, (292, 184))])

    def test_legacy_rectangle_requires_one_matching_shape(self):
        for count, shape_id in ((1, 42), (1, 43), (2, 42)):
            with self.subTest(count=count, shape_id=shape_id):
                owner, app, window, book, clicks = self.menu_target()
                shape = app.ActiveSheet.Shapes.Item(OPEN_SHAPE)
                wrapped = SimpleNamespace(ID=shape_id, Name=shape.Name, Parent=shape.Parent)
                legacy = SimpleNamespace(Name=shape.Name,
                                         ShapeRange=SimpleNamespace(Count=count, Item=lambda index: wrapped))
                window.RangeFromPoint = lambda x, y: legacy
                if count == 1 and shape_id == 42:
                    click_synthetic_shape(owner, app, window, book)
                    self.assertEqual(clicks, [(11, (292, 184))])
                else:
                    with self.assertRaises(ProbeError):
                        click_synthetic_shape(owner, app, window, book)
                    self.assertEqual(clicks, [])

    def test_ambiguous_clipped_and_obscured_targets_never_click(self):
        for case in ("ambiguous", "clipped", "range", "obscured", "missing_center", "wrong_book",
                     "wrong_sheet", "child", "shifted_point", "changed_client", "client"):
            with self.subTest(case=case):
                owner, app, window, book, clicks = self.menu_target()
                shape = app.ActiveSheet.Shapes.Item(OPEN_SHAPE)
                if case == "ambiguous":
                    window.Panes.Item(1).VisibleRange = window.Panes.Item(2).VisibleRange
                elif case == "clipped":
                    window.Panes.Item(2).VisibleRange.Width = 110
                elif case == "range":
                    window.RangeFromPoint = lambda x, y: SimpleNamespace(Address="C4")
                elif case == "obscured":
                    window.RangeFromPoint = lambda x, y: shape if x == 302 else SimpleNamespace(ID=43)
                elif case == "missing_center":
                    window.RangeFromPoint = lambda x, y: None if (x, y) == (302, 204) else shape
                elif case == "wrong_book":
                    shape.Parent.Parent.FullName = "another.xlsm"
                elif case == "wrong_sheet":
                    shape.Parent.Name = "Another"
                elif case == "child":
                    owner.check_hit = lambda hwnd, pt: (12, pt)
                elif case == "shifted_point":
                    owner.check_hit = lambda hwnd, pt: (hwnd, (pt[0] - 1, pt[1] - 1))
                elif case == "changed_client":
                    handles = iter((11, 12))
                    owner.client = lambda frame: next(handles)
                else:
                    owner.windows.gui.GetClientRect = lambda hwnd: (0, 0, 310, 300)
                with self.assertRaises(ProbeError):
                    click_synthetic_shape(owner, app, window, book)
                self.assertEqual(clicks, [])

    def test_startup_fixture_has_one_synthetic_sheet_and_no_macro_or_links(self):
        with TemporaryDirectory() as temp:
            source = Path(temp) / "startup.xlsx"
            write_startup_book(source)
            with ZipFile(source) as archive:
                self.assertEqual(
                    set(archive.namelist()),
                    {"[Content_Types].xml", "_rels/.rels", "xl/workbook.xml",
                     "xl/_rels/workbook.xml.rels", "xl/worksheets/sheet1.xml"})
                sheet = ElementTree.fromstring(archive.read("xl/workbook.xml")).find(".//{*}sheet")
                self.assertEqual(sheet.attrib["name"], "Origin")
                for name in ("_rels/.rels", "xl/_rels/workbook.xml.rels"):
                    for relationship in ElementTree.fromstring(archive.read(name)):
                        self.assertNotIn("TargetMode", relationship.attrib)
            with self.assertRaises(FileExistsError):
                write_startup_book(source)

    def test_bounds_reject_empty_large_outside_and_non_integer_points(self):
        self.assertEqual(bounded_points(((0, 0), (31, 31)), 32, 32), ((0, 0), (31, 31)))
        for points in ((), ((0, 0),) * 17, ((32, 0),), ((0, -1),), ((True, 0),), ((1.5, 0),)):
            with self.subTest(points=points), self.assertRaises(ProbeError):
                bounded_points(points, 32, 32)

    def test_clipped_pixels_do_not_count_as_transient_color(self):
        allowed = {(10, 20), (30, 40)}
        self.assertEqual(color_state((10, 20), allowed), "expected")
        self.assertEqual(color_state((30, 40), allowed), "expected")
        self.assertEqual(color_state((30, 20), allowed), "other")
        self.assertEqual(color_state((30, 0xFFFFFFFF), allowed), "invalid")

    def test_window_must_match_process_and_private_desktop(self):
        owner = object.__new__(ExcelOwner)
        owner.pid, owner.desktop = 17, "Private"
        api = owner.windows = SimpleNamespace(
            gui=SimpleNamespace(IsWindow=lambda hwnd: hwnd != 0),
            process=SimpleNamespace(GetWindowThreadProcessId=lambda hwnd: (hwnd, 17 if hwnd != 3 else 18)),
            user=SimpleNamespace(GetThreadDesktop=lambda thread: thread),
            desktop_name=lambda desktop: "Private" if desktop == 1 else "Default")
        self.assertTrue(owner.matches(1))
        self.assertFalse(owner.matches(0))
        self.assertFalse(owner.matches(2))
        self.assertFalse(owner.matches(3))
        mutations = []
        owner.assert_process = lambda: None
        api.input_desktop_name = lambda: "Private"
        api.gui.PostMessage = lambda *arguments: mutations.append(arguments)
        with self.assertRaisesRegex(ProbeError, "private_desktop_became_input_desktop"):
            owner.click(1, (0, 0))
        self.assertEqual(mutations, [])

    def test_drawing_release_does_not_hide_primary_failure(self):
        owner = object.__new__(ExcelOwner)
        owner.assert_window = lambda hwnd: None
        calls = []
        owner.windows = SimpleNamespace(
            gui=SimpleNamespace(GetClientRect=lambda hwnd: (0, 0, 32, 32)),
            user=SimpleNamespace(GetDC=lambda hwnd: 7,
                                 ReleaseDC=lambda hwnd, dc: calls.append((hwnd, dc)) or 0))

        def fail(_):
            raise ProbeError("observation_failed")

        with self.assertRaises(ExceptionGroup) as caught:
            owner.get_pixels(1, ((0, 0),), fail)
        self.assertEqual(calls, [(1, 7)])
        data = failure_record("sample_hover", caught.exception)
        self.assertEqual([item["code"] for item in data["errors"]],
                         ["observation_failed", "window_device_context_not_released"])

    def test_receipt_does_not_copy_untrusted_error_text(self):
        data = failure_record("invoke", RuntimeError("a private workbook/path"))
        self.assertEqual(data, {"phase": "invoke", "type": "RuntimeError"})

    def test_compile_dialog_requires_exact_owner_label_and_unique_button(self):
        labels = {10: "Microsoft Visual Basic for Applications",
                  11: "Compile error:\n\nSub or Function not defined", 12: "OK", 13: "OK"}
        children = [11, 12]
        owner = SimpleNamespace(assert_window=lambda hwnd: None, matches=lambda hwnd: True)
        owner.windows = SimpleNamespace(
            con=SimpleNamespace(GW_OWNER=4),
            gui=SimpleNamespace(
                GetClassName=lambda hwnd: {10: "#32770", 11: "Static", 12: "Button", 13: "Button"}[hwnd],
                GetWindow=lambda hwnd, command: 9,
                GetWindowText=labels.__getitem__,
                IsWindowVisible=lambda hwnd: True,
                IsWindowEnabled=lambda hwnd: True,
                GetParent=lambda hwnd: 10,
                GetDlgCtrlID=lambda hwnd: 2,
                EnumChildWindows=lambda hwnd, callback, arg: [callback(child, arg) for child in children]))
        self.assertEqual(check_synthetic_compile_dialog(owner, 10, 9), 12)
        self.assertIsNone(check_synthetic_compile_dialog(owner, 10, 8))
        original = labels[11]
        labels[11] = "Compile error: Variable not defined"
        self.assertIsNone(check_synthetic_compile_dialog(owner, 10, 9))
        self.assertEqual(check_synthetic_compile_dialog(owner, 10, 9, variable_error=True), 12)
        labels[11] = "Compile error: Syntax error"
        self.assertIsNone(check_synthetic_compile_dialog(owner, 10, 9))
        labels[11] = original
        children.append(13)
        self.assertIsNone(check_synthetic_compile_dialog(owner, 10, 9))


if __name__ == "__main__":
    unittest.main()
