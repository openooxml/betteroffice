---
'@betteroffice/docx-react': minor
'@betteroffice/xlsx-react': minor
'@betteroffice/pptx-react': minor
---

All three React editors take a `File`, `Blob`, `ArrayBuffer`, `Uint8Array` or `null` as `file`, and `onError` says in `info.recoverable` whether the editor keeps working. In Word, `documentBuffer` and `documentName` are deprecated: use `file` and `fileName`.
