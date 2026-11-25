---
'@betteroffice/agents': minor
---

`docx_edit` `insert_paragraphs` now accepts `runs` (`text` with optional `bold`, `italic`, `underline`) instead of `text` for mixed-format paragraphs in one edit, including with `runFormat` and `list: continue`. Opt-in per paragraph; `text` is unchanged.
