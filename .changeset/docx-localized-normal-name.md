---
'@betteroffice/agents': patch
'@betteroffice/docx': minor
'@betteroffice/docx-native': minor
'@betteroffice/docx-react': minor
'@betteroffice/rust-crates': patch
---

The opt-in `localizedNormalName` prop of `DocxEditor` names a localized Normal style, such as `Normalny`, whose font size, and only that, the built-in Normal takes over on open. Rust: `docx_parse::styles::with_localized_normal_name`, or `BETTEROFFICE_DOCX_NORMAL_STYLE_NAME` for source builds.
