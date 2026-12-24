---
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

`SaveReport.structure_dropped` now names the structure and text effects lost when a DOCX save writes the whole document from the model, including those in paragraphs you did not edit. Before, it was `None` there.
