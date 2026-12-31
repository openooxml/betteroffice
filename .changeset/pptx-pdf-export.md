---
'@betteroffice/rust-crates': minor
---

The opt-in `pdf` feature adds `Presentation::export_pdf` to `betteroffice-pptx`. `PdfOptions` selects slides, includes hidden ones and sets `title`, `author` and `max_bytes`; `PdfExport` carries typed `PdfWarning`s (`PdfWarningKind`). In `betteroffice-pptx-render`, `PdfBuilder` turns each `PdfSlide` into a page.
