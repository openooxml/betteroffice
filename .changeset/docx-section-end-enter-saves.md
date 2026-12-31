---
'@betteroffice/docx': patch
'@betteroffice/docx-react': patch
---

In a document with text boxes, Enter or pasted lines in front of a picture, a field, an equation or a content control in the last line of a section show a notice and leave the line as it is. `splitParagraph` throws a `DocxSectionError` there that says why.
