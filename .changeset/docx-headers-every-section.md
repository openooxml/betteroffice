---
'@betteroffice/docx': patch
'@betteroffice/agents': patch
---

In documents that keep their section breaks and whose text goes on after the last one, files that a server saves with `saveYrsDocx` have the headers and footers people added to any section, without those they removed. Agents comment after a removal too.
