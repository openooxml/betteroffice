---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

`HOUR`, `TEXT` and other functions read the time of a date written as text, such as `7/18/2011 7:45`; `TIME` takes whole parts, a time below 0 is `#NUM!`, and `DATEDIF` with `"yd"` counts as Excel does.
