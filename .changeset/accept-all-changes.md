---
'@betteroffice/cli': patch
---

`betteroffice accept --all` and `reject --all` no longer stop in a DOCX file when one decision also settles later changes, such as those inside a deleted table row. A change left undecided is an error.
