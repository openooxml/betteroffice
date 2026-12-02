---
"@betteroffice/rust-crates": minor
---

`Document` adds `version`, `validate_edits`, `apply_edits`, `accept_change` and `reject_change`, saved through the native session save. A suggesting `EditCtx` on `replace_paragraph_text_with` now records tracked changes instead of returning `Error::SuggestingEditUnsupported`.
