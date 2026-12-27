---
'@betteroffice/rust-crates': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
---

Workbooks whose cells store ISO 8601 dates (`t="d"`) open: dates and times become numbers, unreadable ones text. Saving other edits keeps these dates.
