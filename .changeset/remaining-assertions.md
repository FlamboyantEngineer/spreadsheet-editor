---
'@flamboyantengineer/spreadsheet-editor': patch
---

Grid cells, spacer rows, border strokes and memoized formula values are narrowed through checks instead of assertions; failure callbacks name their parameter `cause`.
