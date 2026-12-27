---
"excelmcp": patch
---

The CLI and MCP reject malformed text files and prevent formulas and ISO dates from silently becoming text in Text-formatted destinations. Named ranges now work with formula checks and writes, patches handle Excel's letter casing, and searches and table reads distinguish Excel errors from ordinary values. Search and replace also accepts spaces and explicit empty replacements.
