---
'@betteroffice/rust-crates': minor
---

`betteroffice-pptx` can export slides as vector PDF pages behind the new opt-in `pdf` feature: `Presentation::export_pdf(&PdfOptions::default())` writes one page per slide at the slide size with selectable text, embedded fonts, shapes, gradients, pictures and hyperlinks, and takes an optional slide selection and hidden-slide handling. `betteroffice-pptx-render` gains a matching `pdf` feature.
