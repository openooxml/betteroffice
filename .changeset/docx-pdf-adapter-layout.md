---
"@betteroffice/rust-crates": minor
---

The DOCX PDF adapter moves into docx-layout behind a pdf feature (PdfPainter), so engines other than the facade can export PDF; the facade's export_pdf is unchanged and produces identical files.
