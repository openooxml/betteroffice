---
'@betteroffice/docx': minor
'@betteroffice/docx-react': minor
'@betteroffice/docx-i18n': minor
'@betteroffice/rust-crates': minor
---

In the DOCX editor, clicking beside a table row or on its top border now selects the row or column; dragging selects several. The table menu selects them too, and `selectTableCells` takes an optional `cells` range. **Breaking:** `LocaleStrings` gains two required keys under `table`.
