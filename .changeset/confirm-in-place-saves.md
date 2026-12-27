---
"excelmcp": patch
---

The CLI and MCP now stop a batch before the next command if Excel returns an incomplete or conflicting save confirmation. Look up a tracked save to check for a late reply. Its receipt retains the original error and any failure to record that reply.
