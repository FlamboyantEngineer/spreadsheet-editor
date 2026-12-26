---
'@flamboyantengineer/spreadsheet-editor': patch
---

Build on ui-components' current names: comment threads take `menuItems`, banners `onClose` and `closeLabel`, avatar groups `onPersonAction`, and `getColorIndex` comes from `ui-components/utils`. A host that overrides glyphs passes them to `UiProvider` as `glyphs`. Switching worksheets keeps the reader's selection, scroll position and open edit: the pinned tabs report a selection to the handler of the latest render.
