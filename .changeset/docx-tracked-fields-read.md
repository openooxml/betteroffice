---
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

Reading the pages of a document no longer leaves out the text of a page number or other field inside a tracked insertion. Saving an edit session after a change in such a paragraph still reports an error.
