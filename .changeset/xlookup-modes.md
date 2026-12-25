---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

XLOOKUP over ranges honours its match mode (next smaller, next larger, wildcard) and its search mode (last match first), and gives #N/A when nothing is found and the fourth argument is left out. Ranges of different shape give #VALUE!.
