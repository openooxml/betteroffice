---
"@betteroffice/docx": patch
"@betteroffice/docx-native": patch
"@betteroffice/pptx": patch
"@betteroffice/pptx-native": patch
"@betteroffice/python-docx": patch
"@betteroffice/python-pptx": patch
"@betteroffice/python-xlsx": patch
"@betteroffice/rust-crates": patch
"@betteroffice/xlsx": patch
"@betteroffice/xlsx-native": patch
---

xlsx-parse and ooxml-opc now borrow XML events straight from the input slice
instead of copying every event into an owned one, removing a per-event
allocation on the parse and sanitize paths.
