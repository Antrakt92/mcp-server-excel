---
"excelmcp": patch
---

**Queries and connections.** When a query needs a new worksheet, Power Query checks its name and starting cell before creating the query. Cancelling a legacy query refresh now returns `Cancelled` and stops Refresh All. Refreshing one query now updates each linked worksheet table, even when a refresh event reorders the sheets, and counts rows across those tables. If Excel cancels the refresh after accepting new M code, the error flags the changed definition so you can check which tables still need updating.
