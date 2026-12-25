---
'@betteroffice/agents': patch
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/fonts': patch
'@betteroffice/python-docx': patch
'@betteroffice/python-xlsx': patch
'@betteroffice/rust-crates': patch
'@betteroffice/wopi': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
---

Without Aptos Narrow installed, its text is drawn with a narrow font in Word documents, most pictures of sheets and the WOPI app; the sheet editor needs `remoteFonts: 'off'`. In those documents and pictures, signs the narrow font lacks still come from Liberation Sans.
