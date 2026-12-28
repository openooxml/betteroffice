---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

`*` and `?` work as wildcards, with `~` to look for the character itself, in `MATCH`, `VLOOKUP` and `HLOOKUP` with exact matching, in `XMATCH` with match mode 2, and in `SEARCH`. `VLOOKUP` gives `#VALUE!` for a text of more than 255 characters, as Excel does.
