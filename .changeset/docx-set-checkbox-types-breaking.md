---
'@betteroffice/docx': minor
'@betteroffice/docx-react': minor
'@betteroffice/docx-native': minor
---

**Breaking:** `DocxEditStep` and `DocxEditOperation` gain `setCheckbox`, which has no `expect` or `suggest`, and `DocxContentControlValue` gains `{ kind: 'checkbox'; checked: boolean }`. Handle both in exhaustive switches, and check `value.kind === 'text'` before reading `value.text`.
