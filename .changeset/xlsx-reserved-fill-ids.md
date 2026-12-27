---
"@betteroffice/rust-crates": patch
"@betteroffice/xlsx": patch
"@betteroffice/xlsx-native": patch
"@betteroffice/python-xlsx": patch
---

The first fill colour added to a workbook without fills is stored after the `none` and `gray125` entries, as Excel writes them.
