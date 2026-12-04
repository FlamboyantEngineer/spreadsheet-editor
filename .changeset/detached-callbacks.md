---
'@flamboyantengineer/spreadsheet-editor': patch
---

Declare the callbacks that hosts and the editor pass around on their own, such as a session's `subscribe` and `getSnapshot` and the `getCommentLink` and `subscribeWindowBlur` options, as function properties rather than methods, so their types state that they never depend on `this`.
