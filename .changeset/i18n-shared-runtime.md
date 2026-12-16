---
'@betteroffice/docx-i18n': patch
'@betteroffice/xlsx-i18n': patch
'@betteroffice/pptx-i18n': patch
'@betteroffice/vsdx-i18n': patch
---

Moves `deepMerge` and `createT` into one shared i18n runtime used by the docx, xlsx, pptx and vsdx locale packages. Public API is unchanged; vsdx now shares the same ICU plural and interpolation handling.
