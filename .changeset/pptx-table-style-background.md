---
'@betteroffice/rust-crates': minor
'@betteroffice/pptx': patch
'@betteroffice/python-pptx': patch
---

PPTX tables now paint their table style's theme background behind the cells, so text styled for it no longer lands on the bare slide. Breaking: Rust `TableStyle` gains a public `table_bg` field, so struct literals must set it.
