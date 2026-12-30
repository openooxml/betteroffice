---
'@betteroffice/docx': minor
---

`openPart`, `ensurePart` and `removePart` name a header or footer by its section and variant, without a page number. Adding a first-page header also sets the first page of the section apart. Adding one for even pages is refused with `even-pages-off` while the document does not set them apart.
