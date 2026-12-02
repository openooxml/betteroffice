---
'@betteroffice/rust-crates': minor
---

Adds `betteroffice-ooxml-edit`, holding `DocumentVersion`, `EditFailure`, `EditRefusal`, `EditValidation`, `outcome_json` and proposal ids for all formats; old paths keep working. PPTX and XLSX `EditFailure` gain an always-empty `reason` field, and DOCX proposals rename `author` to `agent_id`.
