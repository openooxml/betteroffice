---
'@betteroffice/docx': minor
---

`openPart`, `ensurePart` and `removePart` name a header or footer by its section and variant, without a page number. Adding a first-page header also sets that page apart, in a shared document only in the last section. Adding one for even pages is refused with `even-pages-off` while the document does not set them apart.
