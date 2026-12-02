---
'@betteroffice/pptx-react': minor
'@betteroffice/xlsx-react': minor
'@betteroffice/pptx': patch
---

The PowerPoint and Excel editors accept `fontFamilies`, which sets the font menu's families, and `loadFontFace` (with its `FontFaceRequest` type), which supplies a missing face before bundled or remote faces. Both are optional; without them the editors behave as before.
