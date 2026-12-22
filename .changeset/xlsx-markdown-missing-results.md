---
"@betteroffice/rust-crates": patch
"@betteroffice/xlsx": patch
"@betteroffice/xlsx-native": patch
"@betteroffice/python-xlsx": patch
---

The Markdown export of a workbook shows the formula, as inline code, in a cell whose formula was saved without a result, instead of an empty cell. A formula whose result is empty text still gives an empty cell.
