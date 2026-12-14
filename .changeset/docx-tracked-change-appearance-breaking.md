---
"@betteroffice/rust-crates": patch
---

**Breaking:** For new tracked change fields, use `..Default::default()` in `betteroffice-docx-layout`’s `LayoutOptions`, `ParagraphAttrs` and `RunFormatting` literals and `betteroffice-docx-edit`’s `RenderEnv` literals, and set `Revision.revision_color` and `ImageRun.revision_paint` to `None` in `betteroffice-docx-layout`.
