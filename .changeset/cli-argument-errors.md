---
"excelmcp": patch
---

`excelcli` now reports `InvalidInput` for command-line parsing errors such as an unknown option or an unexpected argument. Scripts can identify these mistakes before retrying a command.
