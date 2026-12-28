---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

`0^0` and `POWER(0,0)` are now `#NUM!`, as in Excel. Before, they were 1. A negative power that is too large, such as `0^-1` or `0.1^-400`, is `#DIV/0!` instead of `#NUM!`.
