"""Synthetic modeless MSForms panel. Only for the private-desktop worker."""

from window_frames import observe_transition
from isolated_excel_ui import COMPILE_MODULE, SOURCE_SHEET, bounded_wait, read_form_code, require

CAPTION = "ExcelMcp synthetic routes"
PANEL = "SyntheticPanel"
SINK = "RouteHandler"
DESTINATION = "TK 16"

HANDLER_CODE = """
Option Explicit
Public WithEvents RouteLabel As MSForms.Label

Private Sub RouteLabel_Click()
    With ThisWorkbook.Worksheets("Origin")
        .Range("A1").Value = RouteLabel.Name
        .Range("A2").Value = .Range("A2").Value + 1
    End With
    ThisWorkbook.Worksheets(RouteLabel.Tag).Activate
    SyntheticPanel.HighlightRoute RouteLabel.Tag
End Sub
"""

FORM_CODE = r"""
Option Explicit
Private handlers As Collection

Private Sub BindLabel(ByVal item As MSForms.Label, ByVal target As String)
    Dim listener As RouteHandler
    item.Tag = target
    Set listener = New RouteHandler
    Set listener.RouteLabel = item
    handlers.Add listener
End Sub

Public Sub HighlightRoute(ByVal target As String)
    Dim item As MSForms.Label
    For Each item In Me.Controls
        item.BackColor = IIf(item.Tag = target, RGB(100, 220, 150), RGB(180, 218, 250))
    Next item
    Me.Repaint
End Sub

Private Sub UserForm_Initialize()
    Dim i As Long, item As MSForms.Label, backing As MSForms.Label, target As String
    Set handlers = New Collection
    For i = 1 To 19
        target = IIf(i = 19, "Origin", "TK " & i)
        Set backing = Me.Controls.Add("Forms.Label.1", "Back" & i, True)
        backing.Caption = ""
        backing.Left = 10 + ((i - 1) Mod 2) * 100
        backing.Top = 5 + ((i - 1) \ 2) * 25
        backing.Width = 90
        backing.Height = 20
        BindLabel backing, target
        Set item = Me.Controls.Add("Forms.Label.1", "Route" & i, True)
        item.Caption = target
        item.Left = backing.Left + 5
        item.Top = backing.Top + 2
        item.Width = 65
        item.Height = 16
        BindLabel item, target
    Next i
    HighlightRoute "Origin"
End Sub
"""

MODULE_CODE = """
Public Sub ShowPanel()
    SyntheticPanel.Show vbModeless
End Sub

Public Function PanelState() As String
    Dim item As MSForms.Label, state As String
    With SyntheticPanel
        If Not .Visible Then Exit Function
        state = CLng(.InsideWidth) & "|" & CLng(.InsideHeight)
        For Each item In .Controls
            state = state & vbLf & item.Name & "|" & item.Caption & "|" & item.Tag & "|" & _
                Abs(CInt(item.Enabled)) & "|" & Abs(CInt(item.Visible)) & "|" & _
                Abs(CInt(item.BackColor = RGB(100, 220, 150))) & "|" & _
                CLng(item.Left) & "|" & CLng(item.Top) & "|" & CLng(item.Width) & "|" & CLng(item.Height)
        Next item
    End With
    PanelState = state
End Function

Public Sub ClosePanel()
    Unload SyntheticPanel
End Sub
"""


def read_layout(state, sheet):
    """Match the live windowless labels against the complete paired fixture layout."""
    rows = state.splitlines()
    require(len(rows) == 39, "unexpected_panel_control_count")
    width, height = map(int, rows[0].split("|"))
    labels = {}
    for number, row in enumerate(rows[1:]):
        index, foreground = divmod(number, 2)
        name, caption, tag, enabled, visible, active, *bounds = row.split("|")
        expected = SOURCE_SHEET if index == 18 else f"TK {index + 1}"
        key = ("Route" if foreground else "Back") + str(index + 1)
        require(name == key and caption == (expected if foreground else "") and tag == expected
                and enabled == visible == "1", "panel_label_identity_or_state_changed")
        require(active == str(int(expected == sheet)), "panel_highlight_changed")
        x, y, w, h = map(int, bounds)
        left, top = 10 + index % 2 * 100, 5 + index // 2 * 25
        rect = (left + 5, top + 2, 65, 16) if foreground else (left, top, 90, 20)
        require((x, y, w, h) == rect and x + w <= width and y + h <= height, "panel_label_bounds_changed")
        labels[name] = {"caption": caption, "tag": tag, "enabled": True, "visible": True, "bounds": [x, y, w, h]}
    return {"insideWidth": width, "insideHeight": height, "labels": labels}


def find_panel(owner, frame):
    api = owner.windows
    panels = [hwnd for hwnd in owner.top_windows("ThunderDFrame") if api.gui.GetWindowText(hwnd) == CAPTION]
    require(len(panels) <= 1, "panel_window_ambiguous")
    if not panels:
        return None
    hwnd = panels[0]
    owner.assert_window(hwnd)
    require(api.gui.GetWindow(hwnd, api.con.GW_OWNER) == frame, "panel_owner_changed")
    require(api.gui.IsWindowEnabled(hwnd), "panel_disabled")
    return hwnd


def resolve_hit(owner, hwnd, layout, name):
    x, y, w, h = layout["labels"][name]["bounds"]
    _, _, width, height = owner.windows.gui.GetClientRect(hwnd)
    # Only the rightmost 20 points of the background are clear of the caption.
    hit_x = x + w - 10 if name.startswith("Back") else x + w / 2
    point = (round(hit_x * width / layout["insideWidth"]),
             round((y + h / 2) * height / layout["insideHeight"]))
    hit, client = owner.check_hit(hwnd, point)
    # MSForms hosts windowless labels in a direct F3 Server child on desktop Excel.
    gui = owner.windows.gui
    require(hit == hwnd or (gui.GetParent(hit) == hwnd and gui.GetClassName(hit).startswith("F3 Server ")
                            and gui.IsWindowEnabled(hit)), "panel_label_occluded")
    return hit, client


def build_panel(workbook, project, component):
    origin = workbook.Worksheets(SOURCE_SHEET)
    for index in range(1, 19):
        workbook.Worksheets.Add(After=workbook.Worksheets(workbook.Worksheets.Count)).Name = f"TK {index}"
    workbook.Worksheets(DESTINATION).Range("A1:F10").Interior.ColorIndex = 6
    origin.Activate()
    form = project.VBComponents.Add(3)
    form.Name = PANEL
    for key, value in (("Caption", CAPTION), ("Width", 225), ("Height", 290)):
        form.Properties.Item(key).Value = value
    handler = project.VBComponents.Add(2)
    handler.Name = SINK
    handler.CodeModule.AddFromString(HANDLER_CODE.replace("\n", "\r\n"))
    form.CodeModule.AddFromString(FORM_CODE.replace("\n", "\r\n"))
    component.CodeModule.AddFromString(MODULE_CODE.replace("\n", "\r\n"))
    return {entry.Name: read_form_code(entry) for entry in (component, form, handler)}


def run_panel(owner, app, workbook, path, project, component, directory):
    gui = owner.windows.gui
    window = app.ActiveWindow
    frame = window.Hwnd
    owner.assert_active(app, frame, path, SOURCE_SHEET)
    source = build_panel(workbook, project, component)
    origin = workbook.Worksheets(SOURCE_SHEET)
    prefix = f"'{workbook.Name}'!{COMPILE_MODULE}."
    owner.assert_active(app, frame, path, SOURCE_SHEET)
    require(not find_panel(owner, frame), "panel_already_open")
    app.Run(prefix + "ShowPanel")
    hwnd = bounded_wait(lambda: find_panel(owner, frame), 5, "panel_not_open")
    layout = read_layout(app.Run(prefix + "PanelState"), SOURCE_SHEET)
    initial = gui.GetWindowRect(hwnd)

    def verify_panel(sheet, rect):
        owner.assert_active(app, frame, path, sheet)
        require(find_panel(owner, frame) == hwnd and gui.GetWindowRect(hwnd) == rect, "panel_window_changed")
        require(read_layout(app.Run(prefix + "PanelState"), sheet) == layout, "panel_layout_changed")

    views = []
    for zoom in (80, 120):
        window.Zoom = zoom
        window.ScrollRow = 900
        verify_panel(SOURCE_SHEET, initial)
        require(window.Zoom == zoom and window.ScrollRow == 900, "panel_view_changed")
        views.append({"zoom": zoom, "scrollRow": 900, "panelRect": initial})

    flags = owner.windows.con
    moved = tuple(value + 32 for value in initial)
    gui.SetWindowPos(hwnd, 0, *moved[:2], 0, 0, flags.SWP_NOSIZE | flags.SWP_NOZORDER | flags.SWP_NOACTIVATE)
    verify_panel(SOURCE_SHEET, moved)
    actions = []
    order = [16, 19, *range(1, 16), 17, 18]
    names = [f"Route{i}" for i in order] + [f"Back{i}" for i in range(1, 20)]
    before = SOURCE_SHEET
    for count, name in enumerate(names, 1):
        after = layout["labels"][name]["tag"]
        verify_panel(before, moved)
        target, point = resolve_hit(owner, hwnd, layout, name)

        def dispatch():
            verify_panel(before, moved)
            require(resolve_hit(owner, hwnd, layout, name) == (target, point), "panel_hit_changed")
            owner.click(target, point)

        def confirm():
            bounded_wait(lambda: origin.Range("A1").Value == name and app.ActiveSheet.Name == after,
                         4, "panel_click_not_observed")
            verify_panel(after, moved)
            require(origin.Range("A2").Value == count, "panel_click_count_mismatch")

        if count == 1:
            transition = observe_transition(owner, {"panel": hwnd, "excel": owner.client(frame)},
                                            directory / "tk16-frames", dispatch, confirm=confirm)
        else:
            dispatch()
            confirm()
        actions.append({"name": name, "target": target, "point": point, "before": before,
                        "after": after, "clickCount": count, "highlightVerified": True})
        before = after

    app.Run(prefix + "ClosePanel")
    bounded_wait(lambda: not find_panel(owner, frame), 3, "panel_not_closed")
    owner.assert_active(app, frame, path, SOURCE_SHEET)
    workbook.Save()
    require(workbook.Saved, "panel_save_unconfirmed")
    workbook.Close(False)
    owner.assert_process()
    require(app.Workbooks.Count == 0, "panel_close_unconfirmed")
    app.AutomationSecurity = 3
    reopened = app.Workbooks.Open(str(path), UpdateLinks=0, ReadOnly=True)
    owner.assert_active(app, app.ActiveWindow.Hwnd, path, SOURCE_SHEET)
    saved = reopened.Worksheets(SOURCE_SHEET)
    require(reopened.ReadOnly and saved.Range("A1").Value == "Back19" and saved.Range("A2").Value == 38,
            "panel_markers_not_saved")
    for name, code in source.items():
        require(read_form_code(reopened.VBProject.VBComponents.Item(name)) == code, "panel_source_not_saved")
    reopened.Close(False)
    return {"hwnd": hwnd, "layout": layout, "views": views, "movedRect": moved, "actions": actions,
            "transition": transition, "input": "addressedMessages", "physicalInputObserved": False, "reopenedReadOnly": True,
            "persistedSourceAndMarkers": True}
