---
"excelmcp": patch
---

**Session recovery.** When a busy controller has a control pipe but no CLI startup marker, `session list` and `service status` wait within their normal deadline. A busy endpoint no longer looks like a stopped service with no sessions. The CLI flags a lost inventory reply, and both CLI and MCP reject incomplete or malformed session lists. Discovery in a batch no longer inherits the current session. Mixed-case commands now update the default session consistently in both interfaces.
