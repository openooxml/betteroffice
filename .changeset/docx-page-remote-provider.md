---
'@betteroffice/docx': patch
---

`setRemoteFontProvider` (no effect before) now sets the page-wide remote font provider of spreadsheet editors and viewers on the same page: `setRemoteFontProvider('off')` and the deprecated `setGoogleFontsEnabled(false)` now stop their remote fonts; pass `remoteFonts` to keep them. Invalid values are ignored. DOCX fetches none.
