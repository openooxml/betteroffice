---
'@betteroffice/docx': patch
'@betteroffice/agents': patch
---

In documents whose text goes on after the last section break, files that a server saves with `saveYrsDocx` have the headers and footers people added to any section, without those they removed. Agents comment after a removal too, and `verify()` counts it as an edit.
