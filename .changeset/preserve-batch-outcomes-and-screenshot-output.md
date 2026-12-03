---
"excelmcp": patch
---

MCP batch reports malformed read replies at the affected entry. CLI and MCP batch both retain valid execution state from these replies and stop if it says the outcome is unknown. A malformed write reply preserves earlier results, marks that write as unconfirmed, and stops the batch. The CLI checks screenshot metadata before writing the output file.
