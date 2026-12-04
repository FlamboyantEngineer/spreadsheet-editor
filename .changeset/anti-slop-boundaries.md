---
'@flamboyantengineer/spreadsheet-editor': patch
---

Boundaries decode instead of asserting: calculation requests, responses, snapshots and results are read as candidates and checked field by field; the Excel process's import output and reports are validated; numeric provenance and unit tables use maps. The engine reads its vendor instance, rows and change arguments through checks, and a blank calculation result reads as blank rather than `undefined`.
