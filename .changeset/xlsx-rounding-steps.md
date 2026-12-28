---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

`ROUNDUP`, `ROUNDDOWN`, `TRUNC`, `FLOOR`, `CEILING` and, in rare cases, `CEILING.MATH`, `FLOOR.MATH`, `CEILING.PRECISE`, `FLOOR.PRECISE` and `ISO.CEILING` no longer change amounts that need no rounding. Before, `ROUNDDOWN(19.99,2)` was 19.98 and `ROUNDUP(1.1,2)` was 1.11.
