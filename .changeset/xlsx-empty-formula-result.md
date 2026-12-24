---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

Before any edits or recalculation, structured XLSX export now reports `formulaResult` as `"missing"` instead of `"unverified"` for formulas with an empty numeric `<v>` and emits the `formula-result-missing` diagnostic.
