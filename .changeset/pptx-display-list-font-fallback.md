---
'@betteroffice/rust-crates': minor
---

PPTX `render_slide` and `render_proposal` now fall back to a built-in face when no fonts are registered, and `font_substitutions` lists stand-ins, with bundled ones as `MetricCompatible`. `render_slide_with_fonts` with `FontPolicy::Strict` restores the error.
