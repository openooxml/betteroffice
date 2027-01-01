---
'@betteroffice/xlsx': minor
'@betteroffice/xlsx-react': patch
---

Sheets with many large photos show every one, each decoded as large as it is drawn. `paintDisplayList` passes that size to `resolveImage` as an optional second argument.
