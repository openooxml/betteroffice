---
"@betteroffice/rust-crates": patch
"@betteroffice/xlsx": patch
"@betteroffice/xlsx-native": patch
"@betteroffice/python-xlsx": patch
---

VALUE and arithmetic now recognize text amounts such as "+1,234.56". Formulas using IFERROR no longer silently drop those amounts from totals.
