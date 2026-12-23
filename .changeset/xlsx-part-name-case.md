---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

Fix workbooks that lost all their text when saved after an edit because the file spells a part name, such as `xl/SharedStrings.xml`, with other capitals than the places that refer to it.
