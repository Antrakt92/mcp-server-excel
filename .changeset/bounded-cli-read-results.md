---
"excelmcp": patch
---

CLI batch keeps the short deadline for daemon diagnostics and controls, even after it has started workbook work. Read commands report a missing result when the service returns JSON `null`. If a read returns malformed JSON, batch identifies the failed entry and follows the selected stop-on-error setting.
