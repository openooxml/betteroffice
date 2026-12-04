---
'@betteroffice/pptx': patch
---

A font face without `bytes` now throws a `TypeError` naming the family, instead of failing inside the wasm binding with an unattributable message that refused the whole presentation.
