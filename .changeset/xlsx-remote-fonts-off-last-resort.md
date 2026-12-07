---
'@betteroffice/xlsx-react': patch
---

With `remoteFonts="off"`, the spreadsheet editor draws a font family with no bundled or host face, missing from the machine, in the fonts package's last resort face, not the browser's default font. PNG exports with a bundled family use it for families the editor drew.
