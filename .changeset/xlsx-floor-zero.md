---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

`FLOOR` with a step of 0 is `#DIV/0!`, as in Excel. Before, it was 0. `FLOOR(0,0)` stays 0.
