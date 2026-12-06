---
'@betteroffice/xlsx-react': patch
---

With `remoteFonts="off"`, the spreadsheet editor draws a font family with no bundled face, and none on the machine, in the fonts package's width-matched last resort face instead of the browser's default font.
