"""Excel-free failure injection for the private-desktop navigation scenario."""

import hashlib
from pathlib import Path
import struct
from types import SimpleNamespace
import unittest
from unittest.mock import Mock, patch

import isolated_excel_ui as ui
from verify_navigation_frame import verify_frame


class NavigationTests(unittest.TestCase):
    def setUp(self):
        self.path = Path("fixture.xlsm")
        self.first = Mock(Hwnd=10)
        self.second = Mock(Hwnd=20)
        self.second.Panes.Count = 4
        self.book = Mock(FullName=str(self.path))
        self.book.NewWindow.return_value = self.second
        self.sheet = self.book.Worksheets(ui.SOURCE_SHEET)
        self.sheet.Name = ui.SOURCE_SHEET
        self.marker = self.sheet.Range("A1")
        self.marker.ClearContents.side_effect = lambda: setattr(self.marker, "Value", None)
        self.app = SimpleNamespace(ActiveWindow=self.first, ActiveWorkbook=self.book, ActiveSheet=self.sheet)
        self.first.Activate.side_effect = lambda: setattr(self.app, "ActiveWindow", self.first)
        self.second.Activate.side_effect = lambda: setattr(self.app, "ActiveWindow", self.second)
        self.sheet.Activate.side_effect = lambda: setattr(self.app, "ActiveSheet", self.sheet)
        self.owner = Mock(spec=ui.ExcelOwner, windows=Mock())
        self.owner.assert_active.side_effect = lambda *args: ui.ExcelOwner.assert_active(self.owner, *args)
        gui = self.owner.windows.gui
        gui.GetWindowText.return_value = ui.MENU_CAPTION
        gui.GetClientRect.return_value = (0, 0, 200, 120)
        gui.GetWindow.side_effect = lambda *_: self.app.ActiveWindow.Hwnd
        self.owner.top_windows.return_value = []
        self.owner.check_hit.side_effect = lambda hwnd, point: (hwnd, point)
        self.owner.read_pixels.return_value = (245 | 230 << 8 | 190 << 16,)
        self.owner.sample.side_effect = self.calibrated_sample
        self.owner.click.side_effect = self.select
        self.owner.escape.side_effect = self.escape
        self.book.SaveAs.side_effect = lambda path, _: setattr(self.book, "FullName", path)
        self.owner.windows.native_window.return_value.Application = self.app
        self.opens = []
        self.fault = None

    def calibrated_sample(self, hwnd, points, allowed, on_tick, calibration, seconds=0.35):
        # Allow 25 ms per sample on a busy desktop, including a frame after the final move.
        ticks = int(seconds / 0.025)
        self.assertGreater(ticks, 16)
        for index in range(ticks):
            on_tick(index)
        gold = self.owner.read_pixels.return_value
        return {"first": gold, "last": next(iter(allowed - {gold})), "calibrationSamples": 1,
                "expectedStates": [{"samples": 1}, {"samples": 1}]}

    def open_shape(self, owner, app, window, path):
        self.opens.append(window.Hwnd)
        if len(self.opens) == 2 and self.fault == "lost":
            return
        self.owner.top_windows.return_value = [30]
        if len(self.opens) == 2 and self.fault == "owner":
            owner.windows.gui.GetWindow.side_effect = lambda *_: self.first.Hwnd
        return {"shapeId": 42}

    def select(self, hwnd, point):
        self.assertEqual((hwnd, point), (30, (100, 40)))
        fault = self.fault if len(self.opens) == 2 else None
        if fault != "pending":
            self.owner.top_windows.return_value = []
        if fault != "marker":
            self.marker.Value = ui.TARGET_CONTROL
        if fault != "sheet":
            self.app.ActiveSheet = SimpleNamespace(Name=ui.TARGET_SHEET)
        if fault == "window":
            self.app.ActiveWindow = self.first

    def escape(self, hwnd):
        self.owner.top_windows.return_value = []
        if self.fault != "escape":
            self.marker.Value = "CancelMenu"

    def navigate(self):
        def observe(read, seconds, code):
            result = read()
            ui.require(result, code)
            return result

        with (patch.object(ui, "click_synthetic_shape", self.open_shape),
              patch.object(ui, "bounded_wait", observe), patch.object(ui, "write_json"),
              patch.object(ui.time, "monotonic", side_effect=[1.0, 1.04])):
            return ui.run_navigation(self.owner, self.app, self.path.parent, self.book, self.path)

    def test_completed_actions_exclude_cancel_and_include_rebound_window(self):
        result = self.navigate()
        self.assertEqual(self.opens, [10, 20, 10, 20, 20])
        self.assertEqual([action["window"] for action in result["actions"]], [10, 20, 10, 20])
        self.assertEqual(self.owner.click.call_count, 4)
        self.owner.escape.assert_called_once_with(30)
        self.assertTrue(result["escapeConfirmed"])
        self.assertTrue(result["stalePathRejectedAfterSaveAs"])

    def test_first_click_after_switch_must_work_without_replay(self):
        for fault, error, clicks in (
            ("lost", "synthetic_menu_did_not_open", 1),
            ("owner", "menu_not_owned_by_active_workbook_window", 1),
            ("pending", "synthetic_menu_did_not_close", 2),
            ("window", "active_excel_window_changed", 2),
            ("sheet", "active_sheet_changed", 2),
            ("marker", "synthetic_named_control_did_not_run", 2),
        ):
            with self.subTest(fault=fault):
                self.setUp()
                self.fault = fault
                with self.assertRaisesRegex(ui.ProbeError, error):
                    self.navigate()
                self.assertEqual(self.opens, [10, 20])
                self.assertEqual(self.owner.click.call_count, clicks)
                self.book.SaveAs.assert_not_called()

    def test_closed_menu_alone_does_not_confirm_escape(self):
        self.fault = "escape"
        with self.assertRaisesRegex(ui.ProbeError, "synthetic_escape_handler_did_not_run"):
            self.navigate()
        self.book.SaveAs.assert_not_called()

    def test_stale_native_binding_after_save_as_blocks_next_click(self):
        self.owner.windows.native_window.return_value.Application = SimpleNamespace(
            ActiveWindow=self.second, ActiveWorkbook=SimpleNamespace(FullName=str(self.path)))
        with self.assertRaisesRegex(ui.ProbeError, "active_workbook_changed"):
            self.navigate()
        self.assertEqual(self.opens, [10, 20, 10, 20])
        self.assertEqual(self.owner.click.call_count, 3)


class MenuFrameTests(unittest.TestCase):
    def test_frame_requires_match_to_hover_sample_and_distinct_button(self):
        width, height = 40, 36
        pixels = bytearray((230, 185, 140, 0)) * (width * height)
        header = struct.pack("<2sIHHIIiiHHI", b"BM", 54 + len(pixels), 0, 0, 54, 40, width, -height, 1, 32, 0)
        data = bytearray(header.ljust(54, b"\x00")) + pixels
        frame = {"width": width, "height": height, "sha256": hashlib.sha256(data).hexdigest()}
        trace = {"last": [140 | 185 << 8 | 230 << 16], "controlFrame": frame}
        with self.assertRaisesRegex(ui.ProbeError, "menu_button_contrast_missing"):
            verify_frame(data, trace)
        data[54 + 4 * (12 * width + 20)] = 0
        with self.assertRaisesRegex(ui.ProbeError, "menu_frame_hash_mismatch"):
            verify_frame(data, trace)
        frame["sha256"] = hashlib.sha256(data).hexdigest()
        verify_frame(data, trace)
        data[54 + 4 * (10 * width + 7)] = 0
        frame["sha256"] = hashlib.sha256(data).hexdigest()
        with self.assertRaisesRegex(ui.ProbeError, "menu_frame_hover_mismatch"):
            verify_frame(data, trace)
