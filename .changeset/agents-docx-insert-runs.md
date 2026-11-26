---
'@betteroffice/agents': minor
---

`docx_edit` `insert_paragraphs` now accepts `runs` (`text` with optional `bold`, `italic`, `underline`) instead of `text`, including in `runFormat: 'anchor'` or `list: 'continue'` modes, typed via `DocxAgentEditInput` and `DocxAgentBatchInput`. Opt-in per paragraph; `text` and `DocxAgentEdit` are unchanged.
