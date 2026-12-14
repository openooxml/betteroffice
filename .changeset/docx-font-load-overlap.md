---
'@betteroffice/docx-react': patch
'@betteroffice/fonts': patch
---

With default fonts, the DOCX editor loads its font module while the file is being read instead of afterwards. The font files requested stay the same. The fonts README shows how a page can preload faces.
