---
'@flamboyantengineer/spreadsheet-editor': minor
---

Adds `WorkbookLimits.maxIntegerDigits`, the digit budget for canonical inputs. Authored and suggested canonical inputs are now bounded by it (never below 10,000 digits per numerator or denominator) instead of by `maxCellLength`, so a host's cell-text limit no longer changes how many digits a canonical value may have. A host that raised `maxCellLength` to admit longer canonical values now raises `maxIntegerDigits` instead.
