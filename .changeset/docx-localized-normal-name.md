---
'@betteroffice/rust-crates': patch
---

In Rust, `docx_parse::styles::with_localized_normal_name` applies the font size, and only that, of a localized Normal style to the built-in Normal on import. Opt-in; source builds can set a default name with `BETTEROFFICE_DOCX_NORMAL_STYLE_NAME`.
