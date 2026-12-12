---
'@betteroffice/rust-crates': patch
---

`betteroffice-docx` can export a document to PDF with `Document::export_pdf`, behind the opt-in cargo feature `pdf`. The PDF is painted from the same layout as `render_png` and returns typed warnings for anything it drops or approximates.
