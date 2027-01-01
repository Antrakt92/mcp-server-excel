"""Failure injection for the modeless panel without launching Excel."""

import unittest
from unittest.mock import Mock

import panel_probe as panel
from isolated_excel_ui import ExcelOwner, ProbeError


class PanelTests(unittest.TestCase):
    def setUp(self):
        self.owner = Mock(spec=ExcelOwner, windows=Mock())
        self.owner.top_windows.return_value = [20]
        gui = self.owner.windows.gui
        gui.GetWindowText.return_value = panel.CAPTION
        gui.GetWindow.return_value = 10
        gui.GetClientRect.return_value = (0, 0, 440, 520)
        gui.IsWindowEnabled.return_value = True
        self.owner.check_hit.side_effect = lambda hwnd, point: (hwnd, point)
        self.rows = ["220|260"]
        for i in range(19):
            caption = "Origin" if i == 18 else f"TK {i + 1}"
            x, y = 10 + i % 2 * 100, 5 + i // 2 * 25
            active = int(i == 18)
            self.rows.append(f"Back{i + 1}||{caption}|1|1|{active}|{x}|{y}|90|20")
            self.rows.append(f"Route{i + 1}|{caption}|{caption}|1|1|{active}|{x + 5}|{y + 2}|65|16")

    def test_exact_named_label_and_uncovered_background(self):
        inventory = panel.read_layout("\n".join(self.rows), "Origin")
        self.assertEqual(panel.find_panel(self.owner, 10), 20)
        self.assertEqual(panel.resolve_hit(self.owner, 20, inventory, "Route16"), (20, (295, 380)))
        self.assertEqual(panel.resolve_hit(self.owner, 20, inventory, "Back16"), (20, (380, 380)))

    def test_reject_ambiguous_window_or_wrong_parent(self):
        self.owner.top_windows.return_value = [20, 30]
        with self.assertRaisesRegex(ProbeError, "ambiguous"):
            panel.find_panel(self.owner, 10)
        self.owner.top_windows.return_value = [20]
        with self.assertRaisesRegex(ProbeError, "owner"):
            panel.find_panel(self.owner, 11)

    def test_layout_drift(self):
        for changed in ("Route17|TK 16|TK 16|1|1|0|115|182|65|16", "Route16|TK 16|TK 17|1|1|0|115|182|65|16",
                        "Route16|TK 16|TK 16|1|0|0|115|182|65|16", "Route16|TK 16|TK 16|1|1|0|15|182|65|16"):
            with self.subTest(changed=changed), self.assertRaises(ProbeError):
                panel.read_layout("\n".join(self.rows[:32] + [changed] + self.rows[33:]), "Origin")

    def test_reject_stale_active_highlight(self):
        with self.assertRaisesRegex(ProbeError, "highlight"):
            panel.read_layout("\n".join(self.rows), "TK 16")

    def test_child_window_occludes_windowless_label(self):
        self.owner.check_hit.side_effect = lambda hwnd, point: (21, point)
        with self.assertRaisesRegex(ProbeError, "occluded"):
            panel.resolve_hit(self.owner, 20, panel.read_layout("\n".join(self.rows), "Origin"), "Route16")

    def test_owned_msforms_host_receives_child_coordinates(self):
        gui = self.owner.windows.gui
        gui.GetParent.return_value = 20
        gui.GetClassName.return_value = "F3 Server b1090000"
        self.owner.check_hit.side_effect = lambda hwnd, point: (21, (145, 180))
        inventory = panel.read_layout("\n".join(self.rows), "Origin")
        self.assertEqual(panel.resolve_hit(self.owner, 20, inventory, "Route16"), (21, (145, 180)))
