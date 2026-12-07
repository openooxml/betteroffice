---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
---

On screen, a row with no stored height keeps the sheet's declared `defaultRowHeight` when its text is smaller, as Excel draws it; only taller text grows the row.
