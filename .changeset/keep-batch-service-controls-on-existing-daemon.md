---
"excelmcp": patch
---

`excelcli batch` no longer starts a daemon to check its status, ping it, or shut it down. If the daemon is unavailable, those entries report the control failure with their normal batch index. If the shutdown response is lost, the CLI leaves the outcome unconfirmed instead of sending shutdown to a potentially different daemon.
