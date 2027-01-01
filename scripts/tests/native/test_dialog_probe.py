from types import SimpleNamespace
import unittest
from unittest.mock import Mock, patch

from dialog_probe import modal_input, respond
from isolated_excel_ui import ProbeError


class DialogTests(unittest.TestCase):
    def setUp(self):
        self.clicks = []
        self.dialogs = [20]
        self.ids = {31: 1, 32: 2}
        self.editors = []
        self.parent = 10
        self.title = "unique"
        self.disabled = set()
        self.foreign = set()
        gui = SimpleNamespace(
            GetWindow=lambda hwnd, kind: self.parent,
            GetWindowText=lambda hwnd: self.title,
            GetClassName=lambda hwnd: "Edit" if hwnd in self.editors else "ComboBox" if hwnd == 40 else "Button",
            GetParent=lambda hwnd: 40 if hwnd in self.editors else 20,
            IsWindowVisible=lambda hwnd: True,
            IsWindowEnabled=lambda hwnd: hwnd not in self.disabled,
            GetDlgCtrlID=lambda hwnd: 1148 if hwnd == 40 else self.ids.get(hwnd),
            EnumChildWindows=lambda hwnd, visit, arg: [visit(item, arg) for item in (*self.ids, *self.editors)],
            SendMessageTimeout=Mock(return_value=(1, 1)),
            PostMessage=self.post)
        self.owner = SimpleNamespace(
            windows=SimpleNamespace(gui=gui, con=SimpleNamespace(GW_OWNER=4, BM_CLICK=245, WM_SETTEXT=12)),
            top_windows=lambda kind: self.dialogs,
            assert_window=self.check_window)

    def post(self, *args):
        self.clicks.append(args)
        self.dialogs.clear()

    def check_window(self, hwnd):
        if hwnd in self.foreign:
            raise ProbeError("wrong_window")

    def test_only_the_expected_response_is_posted_once(self):
        for action, button in (("pick", 31), ("cancel", 32), ("question", 32)):
            if action == "question":
                self.ids = {32: 2, 36: 6, 37: 7}
            self.dialogs = [20]
            self.clicks.clear()
            respond(self.owner, 10, "unique", action)
            self.assertEqual(self.clicks, [(button, 245, 0, 0)])

    def test_rejects_unknown_stale_ambiguous_disabled_and_unowned_targets(self):
        for change in ({"dialogs": []}, {"dialogs": [20, 21]}, {"parent": 11},
                       {"title": "different"}, {"disabled": {31}},
                       {"ids": {31: 1, 32: 2, 33: 1}}, {"ids": {32: 2, 36: 6, 37: 7}},
                       {"foreign": {10}}, {"foreign": {20}}, {"foreign": {31}}):
            with self.subTest(change=change), patch.multiple(self, **change):
                with self.assertRaises(ProbeError):
                    respond(self.owner, 10, "unique", "pick", timeout=0)
                self.assertEqual(self.clicks, [])

    def test_changed_handle_during_recheck_cannot_be_clicked(self):
        def replace_button(hwnd, visit, arg):
            for item in self.ids:
                visit(item, arg)
            self.ids = {34: 1, 32: 2}

        self.owner.windows.gui.EnumChildWindows = replace_button
        with self.assertRaises(ExceptionGroup) as failure:
            respond(self.owner, 10, "unique", "pick")
        self.assertEqual([str(error) for error in failure.exception.exceptions],
                         ["dialog_target_changed", "dialog_cleanup_target_changed"])
        self.assertEqual(self.clicks, [])

    def test_refuses_arbitrary_confirmation(self):
        self.ids = {32: 2, 36: 6, 37: 7}
        with self.assertRaises(ProbeError):
            respond(self.owner, 10, "unique", "yes", timeout=0)
        self.assertEqual(self.clicks, [])

    def test_multiple_uses_only_the_unique_owned_filename_editor(self):
        send = self.owner.windows.gui.SendMessageTimeout
        for change in ({"editors": []}, {"editors": [41, 42]}, {"editors": [41], "foreign": {41}},
                       {"editors": [41], "disabled": {41}}):
            with self.subTest(change=change), patch.multiple(self, **change):
                with self.assertRaises(ProbeError):
                    respond(self.owner, 10, "unique", "multiple", timeout=0)
                send.assert_not_called()
                self.assertEqual(self.clicks, [])
        self.editors = [41]
        respond(self.owner, 10, "unique", "multiple")
        send.assert_called_once_with(41, 12, 0, '"startup.xlsx" "fixture.xlsm"', 0x23, 1000)
        self.assertEqual(self.clicks, [(31, 245, 0, 0)])

    def test_failed_edit_cancels_only_original_picker_and_preserves_input_error(self):
        self.editors = [41]
        gui = self.owner.windows.gui
        gui.SendMessageTimeout.return_value = (1, 0)
        with self.assertRaisesRegex(ProbeError, "file_picker_input_unconfirmed"):
            respond(self.owner, 10, "unique", "multiple")
        self.assertEqual(self.clicks, [(32, 245, 0, 0)])

    def test_cancel_is_not_replayed_after_timeout(self):
        self.owner.windows.gui.PostMessage = lambda *args: self.clicks.append(args)
        with patch("isolated_excel_ui.time.monotonic", side_effect=[0, 0, 6]):
            with self.assertRaisesRegex(ProbeError, "dialog_still_open"):
                respond(self.owner, 10, "unique", "cancel")
        self.assertEqual(self.clicks, [(32, 245, 0, 0)])

    def test_replaced_picker_never_receives_cancel(self):
        self.editors = [41]

        def replace(*args):
            self.dialogs = [21]
            return 1, 0

        self.owner.windows.gui.SendMessageTimeout.side_effect = replace
        with self.assertRaises(ExceptionGroup) as failure:
            respond(self.owner, 10, "unique", "multiple")
        self.assertEqual(str(failure.exception.exceptions[1]), "dialog_cleanup_target_changed")
        self.assertEqual(self.clicks, [])

    def test_changed_cancel_button_preserves_both_failures_without_click(self):
        self.editors = [41]

        def changed(*args):
            self.ids = {31: 1, 35: 2}
            return 1, 0

        self.owner.windows.gui.SendMessageTimeout.side_effect = changed
        with self.assertRaises(ExceptionGroup) as failure:
            respond(self.owner, 10, "unique", "multiple")
        self.assertEqual([str(error) for error in failure.exception.exceptions],
                         ["file_picker_input_unconfirmed", "dialog_cleanup_target_changed"])
        self.assertEqual(self.clicks, [])

    def test_editor_replaced_after_input_does_not_confirm_or_repeat(self):
        self.editors = [41]
        send = self.owner.windows.gui.SendMessageTimeout

        def replace_editor(*args):
            self.editors = [42]
            return 1, 1

        send.side_effect = replace_editor
        with self.assertRaisesRegex(ProbeError, "file_picker_input_unconfirmed"):
            respond(self.owner, 10, "unique", "multiple")
        send.assert_called_once()
        self.assertEqual(self.clicks, [(32, 245, 0, 0)])


class ModalInputTests(unittest.TestCase):
    def setUp(self):
        self.events = []
        gui = SimpleNamespace(GetWindow=lambda hwnd, kind: 10, GetWindowText=lambda hwnd: "unique",
                              GetClientRect=lambda hwnd: (0, 0, 200, 120), IsWindowEnabled=lambda hwnd: hwnd != 10,
                              IsChild=lambda parent, child: parent == 20 and child == 30,
                              PostMessage=lambda *args: self.events.append(args))
        api = SimpleNamespace(gui=gui, con=SimpleNamespace(GW_OWNER=4, WM_CHAR=258),
                              process=SimpleNamespace(GetWindowThreadProcessId=lambda hwnd: (99, 123)))
        self.owner = SimpleNamespace(windows=api, assert_window=Mock(),
                                     top_windows=lambda kind: [20] if kind == "ThunderDFrame" else [],
                                     check_hit=lambda hwnd, point: (30, point),
                                     click=lambda hwnd, point: self.events.append((hwnd, point)))

    @patch("dialog_probe._thread_context", return_value={"focus": 30})
    def test_addressed_text_then_toggle_and_submit(self, context):
        modal_input(self.owner, 10, 20, "unique")
        self.assertEqual(self.events, [(30, (100, 20)), (30, 258, ord("T"), 1), (30, 258, ord("1"), 1),
                                       (30, 258, ord("6"), 1), (30, (100, 60)), (30, (100, 100))])

    @patch("dialog_probe._thread_context", side_effect=[{"focus": 30}, {"focus": 30}, {"focus": 40}])
    def test_stops_on_lost_focus_without_sending_the_remaining_text_or_submit(self, context):
        with self.assertRaises(ProbeError):
            modal_input(self.owner, 10, 20, "unique")
        self.assertEqual(self.events, [(30, (100, 20)), (30, 258, ord("T"), 1)])

    def test_no_input_after_owner_change_ambiguity_or_another_dialog(self):
        for windows in (lambda kind: [21] if kind == "ThunderDFrame" else [],
                        lambda kind: [20, 21] if kind == "ThunderDFrame" else [],
                        lambda kind: [20] if kind == "ThunderDFrame" else [25]):
            self.owner.top_windows = windows
            with self.assertRaises(ProbeError):
                modal_input(self.owner, 10, 20, "unique")
            self.assertEqual(self.events, [])
