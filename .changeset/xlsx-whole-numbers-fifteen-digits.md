---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

`INT`, `TRUNC`, `ROUNDDOWN` and `ROUNDUP` take a calculated number at fifteen digits before they cut it, as Excel does. The minutes from 7:45 to 8:34, `INT((B1-A1)*1440)`, are 49.
