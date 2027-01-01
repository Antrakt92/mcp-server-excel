---
"excelmcp": minor
---

Capture a visible modeless VBA UserForm by window ID in a dedicated Excel session with `screenshot capture-form` in the CLI or `screenshot(action="capture-form")` in MCP. Process diagnostics now include window ownership, enabled state and DPI. Capture checks the original workbook and form before and after rendering without bringing Excel forward.

Expanded private-desktop regression scenarios for dynamic VBA panels, cell double-clicks, modal controls, file selection, transition frames and recovery from a known compile error. Packaged checks cover a hidden dynamic name whose size changes even when Excel cannot return a range.
