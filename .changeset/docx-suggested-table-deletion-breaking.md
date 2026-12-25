---
'@betteroffice/rust-crates': minor
---

**Breaking:** In `betteroffice-docx-edit`, `EditSessionCore::delete_table` and `delete_column` take an optional author name and date, as `delete_row` does. Pass `None, None` for an untracked deletion.
