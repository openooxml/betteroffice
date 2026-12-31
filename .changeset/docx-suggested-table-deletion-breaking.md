---
'@betteroffice/rust-crates': minor
---

**Breaking:** In `betteroffice-docx-edit`, `EditSessionCore::delete_table` takes an optional author name and date, as `delete_row` does. Pass `None, None` for an untracked deletion. `EditingDoc::delete_column` now refuses a suggesting context.
