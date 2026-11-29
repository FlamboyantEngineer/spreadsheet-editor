---
'@flamboyantengineer/spreadsheet-editor': patch
---

Excel export keeps an edge with a fractional width such as `0.5px` as a thin border instead of dropping it; only `none`, `hidden` or a whole zero width removes it. The memory host tracks its newest version explicitly instead of deriving it from revision names.
