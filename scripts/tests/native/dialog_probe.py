"""Private-desktop synthetic file picker and cancellation checks. Never attach to a user's workbook."""

from pathlib import Path
import uuid

from isolated_excel_ui import (COMPILE_MODULE, SOURCE_SHEET, bounded_wait, click_synthetic_shape,
                               failure_record, require, write_json)
from window_frames import _thread_context


def respond(owner, frame, title, action, timeout=10, diagnostic=None):
    """Only these synthetic dialogs can receive an addressed button message."""
    require(action in ("question", "cancel", "pick", "multiple"), "unsupported_dialog_action")
    gui, con = owner.windows.gui, owner.windows.con
    expected = {2, 6, 7} if action == "question" else {1, 2}
    target = 1 if action in ("pick", "multiple") else 2

    def identify(*, cleanup=False):
        owner.assert_window(frame)
        windows = owner.top_windows("#32770")
        require(len(windows) <= 1, "ambiguous_synthetic_dialog")
        if not windows:
            return None
        hwnd = windows[0]
        owner.assert_window(hwnd)
        parent = gui.GetWindow(hwnd, con.GW_OWNER)
        matches_title = gui.GetWindowText(hwnd) == title
        if diagnostic is not None:
            diagnostic.update(dialog=hwnd, parent=parent, frame=frame, matchesTitle=matches_title)
        if parent != frame or not matches_title or not gui.IsWindowEnabled(hwnd):
            return None
        controls = {}
        editors = []

        def visit(child, _):
            if (action == "multiple" and gui.GetClassName(child) == "Edit" and gui.IsWindowVisible(child)
                    and gui.IsWindowEnabled(child) and gui.GetClassName(gui.GetParent(child)) == "ComboBox"
                    and gui.GetDlgCtrlID(gui.GetParent(child)) == 1148):
                owner.assert_window(child)
                editors.append(child)
            if (gui.GetParent(child) == hwnd and gui.GetClassName(child) == "Button"
                    and gui.IsWindowVisible(child) and gui.GetDlgCtrlID(child) in (1, 2, 6, 7)):
                owner.assert_window(child)
                button_id = gui.GetDlgCtrlID(child)
                require(button_id not in controls, "ambiguous_dialog_button")
                controls[button_id] = child
            return True

        gui.EnumChildWindows(hwnd, visit, None)
        if diagnostic is not None:
            diagnostic.update(buttonIds=sorted(controls), editorCount=len(editors))
        if set(controls) != expected or not gui.IsWindowEnabled(controls[2 if cleanup else target]):
            return None
        if not cleanup and action == "multiple" and len(editors) != 1:
            return None
        return hwnd, controls[target], editors, controls[2]

    identity = bounded_wait(identify, timeout, "expected_dialog_not_ready")
    dialog, button, editors, cancel = identity
    cancel_posted = False
    try:
        require(identify() == identity, "dialog_target_changed")
        if editors:
            # Standard explorer filename combo. Only the two synthetic inputs in this fixture directory.
            _, accepted = gui.SendMessageTimeout(editors[0], con.WM_SETTEXT, 0,
                                                 '"startup.xlsx" "fixture.xlsm"', 0x23, 1000)
            require(accepted and identify() == identity, "file_picker_input_unconfirmed")
        gui.PostMessage(button, con.BM_CLICK, 0, 0)
        cancel_posted = button == cancel
        bounded_wait(lambda: not owner.top_windows("#32770"), 5, "dialog_still_open")
    except Exception as error:
        try:
            if not cancel_posted and owner.top_windows("#32770"):
                current = identify(cleanup=True)
                require(current and current[:2] == (dialog, button) and current[3] == cancel
                        and identify(cleanup=True) == current, "dialog_cleanup_target_changed")
                gui.PostMessage(cancel, con.BM_CLICK, 0, 0)
                bounded_wait(lambda: not owner.top_windows("#32770"), 3, "dialog_cleanup_unconfirmed")
        except Exception as cleanup:
            raise ExceptionGroup("dialog response and cleanup failed", [error, cleanup]) from None
        raise
    return {"dialog": dialog, "button": button, "action": action}


def run_dialogs(owner, app, workbook, path, project, component, directory):
    frame = app.ActiveWindow.Hwnd
    owner.assert_active(app, frame, path, SOURCE_SHEET)
    require(Path(project.FileName).resolve() == path.resolve() and component.Name == COMPILE_MODULE,
            "dialog_fixture_changed")
    sheet = workbook.Worksheets(SOURCE_SHEET)
    anchor = sheet.Range("C4")
    shape = sheet.Shapes.AddShape(1, anchor.Left, anchor.Top, 86, 28)
    shape.Name = "SyntheticAddFiles"
    shape.TextFrame.Characters().Text = "Add Files"
    shape.OnAction = f"'{workbook.Name}'!{COMPILE_MODULE}.SyntheticAddFiles"
    source = """
Public Sub SyntheticAddFiles()
    Dim ws As Worksheet, picker As FileDialog, title As String, probeMode As String
    Dim answer As Long, item As Variant, count As Long
    On Error GoTo Failed
    Set ws = ThisWorkbook.Worksheets("Origin")
    title = ws.Range("B1").Value2
    probeMode = ws.Range("C1").Value2
    ws.Range("D1").Value2 = ws.Range("D1").Value2 + 1
    If probeMode = "question" Then
        answer = MsgBox("Add Files?", vbYesNoCancel Or vbDefaultButton3, title)
        ws.Range("A1").Value2 = "answer-" & CStr(answer)
        Exit Sub
    End If
    If probeMode = "folder" Then
        Set picker = Application.FileDialog(msoFileDialogFolderPicker)
        picker.InitialFileName = ThisWorkbook.Path & Application.PathSeparator
    Else
        Set picker = Application.FileDialog(msoFileDialogFilePicker)
        picker.AllowMultiSelect = True
        picker.InitialFileName = ThisWorkbook.Path & Application.PathSeparator & "startup.xlsx"
    End If
    picker.Title = title
    If picker.Show = 0 Then
        ws.Range("A1").Value2 = "cancelled"
        Exit Sub
    End If
    For Each item In picker.SelectedItems
        count = count + 1
        If count <= 2 Then ws.Cells(2, count).Value2 = CStr(item)
    Next
    ws.Range("A1").Value2 = "selected-" & CStr(count)
    Exit Sub
Failed:
    ThisWorkbook.Worksheets("Origin").Range("A1").Value2 = "failed"
End Sub
"""
    module = component.CodeModule
    module.InsertLines(module.CountOfLines + 1, source.strip().replace("\n", "\r\n"))
    require("Public Sub SyntheticAddFiles()" in module.Lines(1, module.CountOfLines),
            "dialog_source_unconfirmed")
    workbook.Save()
    receipts = {}
    for mode, action, expected, paths in (
            ("question", "question", "answer-2", []),
            ("cancel", "cancel", "cancelled", []),
            ("single", "pick", "selected-1", [directory / "startup.xlsx"]),
            ("folder", "pick", "selected-1", [directory]),
            ("multiple", "multiple", "selected-2", [directory / "startup.xlsx", path])):
        diagnostic = {}
        try:
            owner.assert_active(app, frame, path, SOURCE_SHEET)
            require(not owner.top_windows("#32770"), "preexisting_dialog")
            title = "Add Files " + uuid.uuid4().hex
            sheet.Range("A1:D2").ClearContents()
            sheet.Range("B1").Value2 = title
            sheet.Range("C1").Value2 = mode
            hit = click_synthetic_shape(owner, app, app.ActiveWindow, path, shape.Name)
            receipt = respond(owner, frame, title, action, diagnostic=diagnostic)
            owner.assert_active(app, frame, path, SOURCE_SHEET)
            outcome = bounded_wait(lambda: sheet.Range("A1").Value2, 3, "dialog_outcome_missing")
            require(outcome == expected and sheet.Range("D1").Value2 == 1, "dialog_outcome_mismatch")
            selected = sheet.Range("A2:B2").Value2[0]
            require({Path(value) for value in selected if value} == set(paths), "dialog_selection_mismatch")
            receipts[mode] = {**receipt, "shapeHit": hit, "outcome": outcome, "closed": True}
        except Exception as error:
            write_json(directory / "dialog-failure.json", {"completed": receipts, "mode": mode, "dialog": diagnostic,
                                                          "failure": failure_record(mode, error)})
            raise
    receipts["modal"] = run_modal(owner, app, workbook, path, project, component)
    return receipts


def verify_modal(owner, frame, hwnd, title):
    gui = owner.windows.gui
    owner.assert_window(frame)
    owner.assert_window(hwnd)
    require(owner.top_windows("ThunderDFrame") == [hwnd] and not owner.top_windows("#32770")
            and gui.GetWindow(hwnd, owner.windows.con.GW_OWNER) == frame and gui.GetWindowText(hwnd) == title
            and gui.IsWindowEnabled(hwnd) and not gui.IsWindowEnabled(frame), "modal_identity_changed")


def modal_input(owner, frame, hwnd, title):
    """Address three stacked controls in this fixed fixture. VBA independently checks each event."""
    api = owner.windows
    verify_modal(owner, frame, hwnd, title)
    thread, _ = api.process.GetWindowThreadProcessId(hwnd)
    size = api.gui.GetClientRect(hwnd)
    _, _, width, height = size

    def hit(row):
        verify_modal(owner, frame, hwnd, title)
        require(api.gui.GetClientRect(hwnd) == size, "modal_bounds_changed")
        return owner.check_hit(hwnd, (width // 2, round(height * (2 * row + 1) / 6)))

    def click(row):
        target = hit(row)
        require(hit(row) == target and api.gui.IsWindowEnabled(target[0]), "modal_hit_changed")
        owner.click(*target)

    def focus():
        verify_modal(owner, frame, hwnd, title)
        focused = _thread_context(owner, hwnd, thread)["focus"]
        if focused and (focused == hwnd or api.gui.IsChild(hwnd, focused)):
            owner.assert_window(focused)
            return focused
        return None

    click(0)
    editor = bounded_wait(focus, 2, "modal_text_focus_missing")
    for character in "T16":
        require(focus() == editor, "modal_text_focus_changed")
        api.gui.PostMessage(editor, api.con.WM_CHAR, ord(character), 1)
    click(1)
    click(2)
    return editor


def run_modal(owner, app, workbook, path, project, component):
    frame = app.ActiveWindow.Hwnd
    owner.assert_active(app, frame, path, SOURCE_SHEET)
    require(not owner.top_windows("ThunderDFrame") and not owner.top_windows("#32770"), "modal_already_open")
    title = "Input " + uuid.uuid4().hex
    form = project.VBComponents.Add(3)
    form.Name = "SyntheticInput"
    for name, value in (("Caption", title), ("Width", 200), ("Height", 145)):
        form.Properties.Item(name).Value = value
    for index, (kind, name) in enumerate((("TextBox", "RouteText"), ("ToggleButton", "IncludeRoute"),
                                          ("CommandButton", "SubmitRoute"))):
        control = form.Designer.Controls.Add(f"Forms.{kind}.1", name, True)
        control.Left, control.Top, control.Width, control.Height = 15, 6 + 40 * index, 160, 28
        if index:
            control.Caption = name
    form.CodeModule.AddFromString("""
Option Explicit
Private eventLog As String
Private Sub RouteText_Change()
    eventLog = eventLog & "T"
End Sub
Private Sub IncludeRoute_Click()
    eventLog = eventLog & "I"
End Sub
Private Sub SubmitRoute_Click()
    With ThisWorkbook.Worksheets("Origin")
        .Range("A1").Value2 = Me.RouteText.Value
        .Range("B1").Value2 = Me.IncludeRoute.Value
        .Range("C1").Value2 = eventLog & "S"
    End With
    Unload Me
End Sub
""".replace("\n", "\r\n"))
    module = component.CodeModule
    module.InsertLines(module.CountOfLines + 1, "Public Sub ShowSyntheticInput()\r\n"
                       "    SyntheticInput.Show vbModal\r\nEnd Sub")
    sheet = workbook.Worksheets(SOURCE_SHEET)
    sheet.Range("A1:D2").ClearContents()
    shape = sheet.Shapes.Item("SyntheticAddFiles")
    shape.Name = "SyntheticEditRoute"
    shape.TextFrame.Characters().Text = "Edit Route"
    shape.OnAction = f"'{workbook.Name}'!{COMPILE_MODULE}.ShowSyntheticInput"
    hit = click_synthetic_shape(owner, app, app.ActiveWindow, path, shape.Name)
    forms = bounded_wait(lambda: owner.top_windows("ThunderDFrame"), 5, "modal_not_shown")
    require(len(forms) == 1, "ambiguous_modal")
    hwnd = forms[0]
    try:
        editor = modal_input(owner, frame, hwnd, title)
        bounded_wait(lambda: not owner.top_windows("ThunderDFrame"), 5, "modal_not_closed")
    except Exception as error:
        try:
            verify_modal(owner, frame, hwnd, title)
            owner.windows.gui.PostMessage(hwnd, owner.windows.con.WM_CLOSE, 0, 0)
            bounded_wait(lambda: not owner.top_windows("ThunderDFrame"), 3, "modal_cleanup_unconfirmed")
        except Exception as cleanup:
            raise ExceptionGroup("modal input and cleanup failed", [error, cleanup]) from None
        raise
    owner.assert_active(app, frame, path, SOURCE_SHEET)
    text, toggled, events = sheet.Range("A1:C1").Value2[0]
    require(text == "T16", "modal_text_unconfirmed")
    require(toggled is True, "modal_toggle_unconfirmed")
    require(events == "TTTIS", "modal_event_order_unconfirmed")
    return {"dialog": hwnd, "textFocus": editor, "shapeHit": hit, "closed": True,
            "textChanges": 3, "toggleClicks": 1, "submitClicks": 1, "outcome": "submitted"}
