---
'@betteroffice/docx-i18n': minor
'@betteroffice/docx-react': patch
---

`createT`, `deepMerge` and `TFunction` are now exported from `@betteroffice/docx-i18n/runtime` as well as the package root. The editor uses the new entry, which loads no locale data.

**Breaking:** `@betteroffice/docx-react` now imports `@betteroffice/docx-i18n/runtime` and `@betteroffice/docx-i18n/en`, so add both entries to your import map.
