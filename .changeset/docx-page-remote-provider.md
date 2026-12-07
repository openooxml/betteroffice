---
'@betteroffice/docx': patch
---

`setRemoteFontProvider` (before: changed only `getRemoteFontProvider`) now sets the page-wide default of spreadsheet editors and viewers: `'off'` or the deprecated `setGoogleFontsEnabled(false)` stops their new remote font loads; pass `remoteFonts` to keep them. Invalid values are ignored. DOCX fetches no remote open fonts.
