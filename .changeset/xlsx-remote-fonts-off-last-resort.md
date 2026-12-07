---
'@betteroffice/xlsx-react': patch
---

With `remoteFonts="off"`, the spreadsheet editors and viewer draw a font family with no bundled or host face, missing from the machine, in the fonts package's last resort face. PNG exports of sheets that also use a bundled family draw such families in that face.
