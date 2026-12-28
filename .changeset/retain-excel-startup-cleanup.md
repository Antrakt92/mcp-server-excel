---
"excelmcp": patch
---

When both Excel startup and shutdown fail, diagnostics now retain the cleanup error alongside the original failure. After confirmed Excel and automation thread exit, startup recovery also releases the process lock.
