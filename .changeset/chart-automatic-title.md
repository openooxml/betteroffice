---
'@betteroffice/rust-crates': patch
'@betteroffice/pptx': patch
'@betteroffice/pptx-native': patch
'@betteroffice/python-pptx': patch
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

Automatic x axes of scatter charts start at zero as in Office. In workbooks and presentations, scatter charts whose x values are text draw their points, and a chart title without text shows the name of the only series, at Office's larger title size.
