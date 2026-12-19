---
'@betteroffice/docx': patch
'@betteroffice/docx-native': patch
'@betteroffice/python-docx': patch
'@betteroffice/rust-crates': patch
---

Use `with_localized_normal_name` to match Word’s localized Normal style on import. Matching is opt-in. A host can also configure its default display name with `BETTEROFFICE_DOCX_NORMAL_STYLE_NAME` at build time.
