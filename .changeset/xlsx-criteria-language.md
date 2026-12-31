---
'@betteroffice/xlsx-react': patch
'@betteroffice/xlsx': patch
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

`COUNTIF`, `SUMIF`, the `...IFS` and the database functions read Dutch conditions such as `">0,5"`, `"WAAR"` and `">31-7-2023"` in workbooks saved by a Dutch Excel, and with `formulaLocale="nl"`.
