---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
---

Excel charts now draw series from local worksheet cells when the file contains only range references and no cached points. Rendering leaves the original chart XML intact.
