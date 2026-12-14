---
'@betteroffice/xlsx-react': patch
---

Uses the page-wide remote font provider as the default for `remoteFonts`. An explicit `remoteFonts` prop takes precedence.

**Breaking:** `setRemoteFontProvider` now sets the default for spreadsheet editors and viewers too, so pass `remoteFonts` explicitly to keep their previous provider.
