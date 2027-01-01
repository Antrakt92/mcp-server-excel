# Screenshots and Visual Verification

Use screenshots when appearance matters and an interactive desktop is available.
They are optional for data-only tasks and are not a prerequisite for successful
unattended work.

Current capture commands, quality choices, and output options come from CLI
help or MCP tool descriptions.

## Choose the capture scope {#actions}

For an already visible modeless VBA UserForm, request `file_read` with
`action="process-diagnostics"`, `workbook_session_id` and `include_windows=true`.
Select the intended visible `vba-user-form` by its current `windowId`. Stop if
the target is ambiguous. Use `screenshot` with `action="capture-form"`,
`workbook_session_id`, `form_window_id` and optionally `quality="High"`.
The response includes `formWindowId` instead of a worksheet address, including
when the CLI writes the image to a file. Rediscover after closing or reopening a form. Windows can reuse handles.

```powershell
excelcli session process-diagnostics -s $sessionId --include-windows
excelcli screenshot capture-form -s $sessionId --form-window-id $windowId --quality High --output panel.png
```

This captures the form alone without activating it. It requires the session's
original active workbook, no other open workbooks or protected views, a matching
owner window and a responsive, owned session. It cannot interrupt a blocked
VBA call. A frame can contain sensitive form values. Keep it private.

To check whether a panel moved during a scroll or zoom, compare the same live
window and owner in consecutive [window snapshots](window.md). Check the coordinate
space and DPI before comparing bounds. Windows can virtualize screen coordinates.
For example, at 125% scaling a 300 × 386 window rectangle produced a 375 × 483
pixel PNG at High quality. Use the returned image dimensions for pixel checks.
Compare the controls separately from the title bar, whose color can change
when focus moves. Individual frames cannot rule out flicker between captures.

For worksheet images, choose a bounded range for the requested layout, or inspect used cells and
embedded charts together. Capture photographs the live Excel window, briefly
showing it and bringing it forward. It requires an unlocked interactive desktop;
disconnected Remote Desktop sessions can prevent capture.

Protected sheets and initially hidden windows are supported. After capturing
a different workbook, Excel MCP restores the original sheet in the capture
window before returning to the previously active window. Capture writes no cells
and leaves the clipboard alone. With events enabled, activating a sheet or restoring
the original view can run VBA that edits the workbook. If Excel redirects either
step, check the active window and sheet before retrying. Capture handles Windows display scaling without
changing the application's display settings. Large ranges can be zoomed and
stitched. If the result reports truncation, capture smaller areas rather than
claiming that the whole sheet was checked.

## Layout Checks

For a requested chart, inspect its source and intended destination, create or
move it, then check overlap warnings and the visible result. This example
assumes the session and `Sales` sheet already exist and the placement is authorized:

```mcp
chart(action: 'create-from-range', workbook_session_id: sessionId, sheet_name: 'Sales',
      source_range_address: 'A1:D20', chart_type: 'ColumnClustered',
      target_range: 'F2:K15')
screenshot(action: 'capture', workbook_session_id: sessionId, sheet_name: 'Sales',
           range_address: 'A1:M25')
```

```cli
excelcli -q chart create-from-range --session $sessionId --sheet-name Sales --source-range-address A1:D20 --chart-type ColumnClustered --target-range F2:K15
excelcli -q screenshot capture --session $sessionId --sheet-name Sales --range-address A1:M25 --quality High --output screenshot.png
```

Check each result. Leave room between charts and check again after meaningful
layout fixes, not every routine write. Configure PivotTable fields and refresh
its data before judging its layout.

If capture is unavailable, inspect chart bounds and data and state the visual
limitation. Do not repeatedly retry an unavailable desktop or prevent an
authorized save/close solely because capture failed.
