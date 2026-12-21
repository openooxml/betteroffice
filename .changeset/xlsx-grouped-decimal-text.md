---
"@betteroffice/rust-crates": patch
"@betteroffice/xlsx": patch
"@betteroffice/xlsx-native": patch
"@betteroffice/python-xlsx": patch
---

`VALUE`, arithmetic and numeric function arguments now read amounts such as "+1,234.56" stored as text. Functions such as `ROUND`, `YEAR` and `DAYS` no longer interpret amounts such as "1,001.50" as dates.
