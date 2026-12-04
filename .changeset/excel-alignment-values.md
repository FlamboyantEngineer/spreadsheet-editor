---
'@flamboyantengineer/spreadsheet-editor': patch
---

Excel export writes only the text and vertical alignments Excel defines; other CSS alignments fall back to the centered default instead of being written verbatim. External values are narrowed with shared predicates instead of inline `typeof` checks.
