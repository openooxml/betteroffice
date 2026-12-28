---
"@betteroffice/docx": patch
"@betteroffice/docx-native": patch
"@betteroffice/python-docx": patch
"@betteroffice/rust-crates": patch
---

Changing a page margin together with another edit no longer rewrites the whole body in most documents. Tracked changes, comments and fields in other paragraphs of the body then stay as they were. In Strict documents a margin change alone no longer rewrites the body.
