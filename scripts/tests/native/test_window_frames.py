from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import Mock, patch

from isolated_excel_ui import ProbeError
from window_frames import _visual, observe_transition


class WindowFramesTests(unittest.TestCase):
    def setUp(self):
        directory = TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.root = Path(directory.name) / "trace"
        self.owner = Mock(assert_window=Mock(), desktop="private", pid=7, created=42)
        api = self.owner.windows
        api.own_thread_desktop.return_value = "private"
        api.gui.GetClassName.return_value = "ThunderDFrame"
        api.gui.IsWindowVisible.return_value = True
        api.gui.GetClientRect.return_value = (0, 0, 300, 240)
        api.gui.ClientToScreen.side_effect = lambda _, p: p
        api.gui.WindowFromPoint.return_value = 10
        api.process.GetWindowThreadProcessId.return_value = (19, 7)
        context = patch("window_frames._thread_context", return_value={"dpi": 120, "focus": 10})
        context.start()
        self.addCleanup(context.stop)
        blank = patch("window_frames._visual", side_effect=lambda path, frame: {"blank": False, "rgbSha256": frame["sha256"]})
        blank.start()
        self.addCleanup(blank.stop)
        self.action = Mock()
        clock = patch("window_frames.time")
        self.clock = clock.start()
        self.addCleanup(clock.stop)
        self.clock.monotonic.return_value = 0.0
        self.clock.sleep.side_effect = self.advance

    def advance(self, seconds):
        self.clock.monotonic.return_value += seconds

    def test_slow_dispatch_has_no_intermediate_samples_and_independent_results(self):
        def capture(hwnd, path, *, max_size):
            changed = hwnd == 20 and self.action.called
            return {"width": 300, "height": 240, "sha256": "B" if changed else "A"}

        self.owner.capture_control.side_effect = capture
        self.owner.windows.gui.IsChild.return_value = False
        self.action.side_effect = lambda: self.advance(1.0)
        report = observe_transition(self.owner, {"panel": 10, "excel": 20}, self.root, self.action)
        self.assertEqual(report["samples"], [])
        self.assertFalse(report["contentVerified"])
        self.assertFalse(report["continuousObservation"])
        self.assertEqual(report["dispatchMs"], 1000)
        self.assertIsNone(report["summary"]["panel"]["firstDifferentMs"])
        self.assertEqual(report["summary"]["excel"]["firstDifferentMs"], 1000)
        self.assertEqual(report["after"]["panel"]["clientHitsOfFive"], 5)
        self.assertEqual(report["after"]["excel"]["clientHitsOfFive"], 0)

    def test_large_windows_obey_storage_limit_and_keep_last_sample(self):
        size = (3840, 2160)
        self.owner.windows.gui.GetClientRect.return_value = (0, 0, *size)
        self.owner.capture_control.return_value = {"width": size[0], "height": size[1], "sha256": "A"}
        report = observe_transition(self.owner, {"panel": 10, "excel": 20}, self.root, self.action, confirm=Mock())
        count = self.owner.capture_control.call_count
        self.assertGreaterEqual(count, 6)
        self.assertLessEqual(count * (54 + size[0] * size[1] * 4), 256 * 1024 * 1024)
        self.assertGreaterEqual(report["after"]["excel"]["completedMs"], 450)

    def observe(self, **options):
        return observe_transition(self.owner, {"panel": 10}, self.root, self.action, **options)

    def test_delayed_click_is_confirmed_before_last_pair(self):
        def confirm():
            self.advance(1.0)

        def capture(hwnd, path, *, max_size):
            return {"width": 300, "height": 240, "sha256": "B" if self.clock.monotonic() >= 1 else "A"}

        self.owner.capture_control.side_effect = capture
        report = self.observe(confirm=confirm)
        self.action.assert_called_once_with()
        self.assertTrue(all(row["panel"]["sha256"] == "A" for row in report["samples"]))
        self.assertEqual(report["confirmed"]["panel"]["sha256"], "B")
        self.assertEqual(report["after"]["panel"]["sha256"], "B")
        self.assertGreater(report["after"]["panel"]["completedMs"], report["confirmed"]["panel"]["completedMs"])
        self.assertTrue(report["summary"]["panel"]["postOutcomeFramesMatch"])

    def test_continuing_changes_after_outcome_are_reported(self):
        def capture(hwnd, path, *, max_size):
            return {"width": 300, "height": 240, "sha256": path.name}

        self.owner.capture_control.side_effect = capture
        report = self.observe(confirm=Mock())
        self.assertFalse(report["summary"]["panel"]["postOutcomeFramesMatch"])

    def test_return_to_original_is_reported_without_claiming_smoothness(self):
        def capture(hwnd, path, *, max_size):
            self.assertEqual(hwnd, 10)
            self.assertEqual(max_size, (300, 240))
            self.assertEqual(self.action.call_count, int(len(files) != 0))
            files.append(path)
            return {"width": 300, "height": 240, "sha256": "B" if len(files) == 2 else "A"}

        files = []
        self.owner.capture_control.side_effect = capture
        report = self.observe(seconds=0.1, period=0.02)
        self.action.assert_called_once_with()
        self.assertEqual(len(files), len(set(files)))
        self.assertEqual(report["before"]["panel"]["dpi"], 120)
        self.assertEqual(report["after"]["panel"]["sha256"], "A")
        self.assertGreaterEqual(report["summary"]["panel"]["firstDifferentMs"], 0)
        self.assertEqual(report["summary"]["panel"]["singleFrameReversions"], 1)
        self.assertLessEqual(len(files), 10)

    def test_uniform_rgb_is_blank_even_when_unused_channel_differs(self):
        path = self.root.with_suffix(".bmp")
        path.write_bytes(bytes(54) + bytes.fromhex("ffffff00 ffffffff"))
        frame = {"width": 2, "height": 1}
        first = _visual(path, frame)
        self.assertTrue(first["blank"])
        path.write_bytes(bytes(54) + bytes.fromhex("ffffffff ffffffff"))
        self.assertEqual(first, _visual(path, frame))
        path.write_bytes(bytes(54) + bytes.fromhex("ffffff00 feffffff"))
        self.assertFalse(_visual(path, frame)["blank"])
        self.assertNotEqual(first["rgbSha256"], _visual(path, frame)["rgbSha256"])
        with self.assertRaises(ProbeError):
            _visual(path, {"width": 3, "height": 1})

    def test_print_window_targets_owned_excel_and_checks_each_render(self):
        api = self.owner.windows
        api.gui.GetClassName.return_value = "XLMAIN"

        def capture(hwnd, path, *, max_size, draw):
            draw(hwnd, 999)
            return {"width": 300, "height": 240, "sha256": "A"}

        self.owner.capture_control.side_effect = capture
        api.user.PrintWindow.side_effect = [True, False]
        with self.assertRaisesRegex(ProbeError, "frame_render_failed"):
            observe_transition(self.owner, {"excel": 10}, self.root, self.action)
        self.assertEqual([call.args for call in api.user.PrintWindow.call_args_list],
                         [(10, 999, 1), (10, 999, 3)])
        self.action.assert_not_called()

    def test_owner_lost_after_capture_blocks_input(self):
        def lost(*args, **kwargs):
            self.owner.assert_window.side_effect = ProbeError("changed")
            return {"width": 300, "height": 240, "sha256": "A"}

        self.owner.capture_control.side_effect = lost
        with self.assertRaisesRegex(ProbeError, "changed"):
            self.observe()
        self.action.assert_not_called()

    def test_class_change_after_input_blocks_second_capture(self):
        self.owner.capture_control.return_value = {"width": 300, "height": 240, "sha256": "A"}
        self.action.side_effect = lambda: setattr(self.owner.windows.gui.GetClassName, "return_value", "#32770")
        with self.assertRaisesRegex(ProbeError, "frame_target_changed"):
            self.observe()
        self.assertEqual(self.owner.capture_control.call_count, 1)
        self.action.assert_called_once_with()

    def test_invalid_budget_desktop_dimensions_and_duplicates_block_capture(self):
        with self.assertRaises(ProbeError):
            self.observe(seconds=float("nan"))
        with self.assertRaises(ProbeError):
            observe_transition(self.owner, {"excel": 10, "panel": 10}, self.root, self.action)
        self.owner.windows.own_thread_desktop.return_value = "Default"
        with self.assertRaises(ProbeError):
            self.observe()
        self.owner.windows.own_thread_desktop.return_value = "private"
        self.owner.windows.gui.GetClientRect.return_value = (0, 0, 100000, 100000)
        with self.assertRaises(ProbeError):
            self.observe()
        self.action.assert_not_called()
        self.owner.capture_control.assert_not_called()
