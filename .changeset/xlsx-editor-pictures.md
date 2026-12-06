---
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-react': patch
---

The worker editor paints PNG, JPEG, GIF, BMP, and WebP worksheet pictures by default and skips other formats. A workbook session gains `mediaBytes(assetId)` to read a worksheet picture's image part.
