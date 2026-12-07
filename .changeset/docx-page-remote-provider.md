---
'@betteroffice/docx': patch
---

`setRemoteFontProvider` previously had no effect and now sets the page-wide provider used by default by spreadsheet editors and viewers on the same page. Invalid values are ignored with a warning, and DOCX still fetches no remote open fonts.
