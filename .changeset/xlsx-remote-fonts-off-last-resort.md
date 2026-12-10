---
'@betteroffice/xlsx-react': patch
---

With `remoteFonts="off"`, spreadsheet editors and the viewer can draw missing families with a bundled last resort face. Only in-thread PNG exports can supply this face, when the sheet also uses a bundled family and every requested style of the missing family matches.
