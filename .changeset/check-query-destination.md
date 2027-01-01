---
"excelmcp": patch
---

**Queries and connections.** When a query needs a new worksheet, Power Query checks its name and starting cell before creating the query. Cancelling a legacy query refresh now returns `Cancelled` and stops Refresh All. Refreshing one query now updates each linked worksheet table, even when a refresh event reorders the sheets, and counts rows across those tables. If Excel cancels the refresh after accepting new M code, the error flags the changed definition so you can check which tables still need updating.

When cleaning up Power Query connections, Excel MCP rechecks the provider and query name immediately before deletion. If the name now belongs to a different source, Excel MCP stops deleting connections and leaves the replacement in place. Earlier tables or connections may already have been removed. The connection delete and load commands also verify the original connection after removing its tables. A missing OLE DB source stops a load before Excel creates a sheet or removes a table.
