---
'@betteroffice/agents': patch
---

`merge_cells` in `docx_edit` drops the plain blank paragraph of an empty cell unless nothing else is left. The merged cell gets the summed width of its top row if every cell there has a positive width in twips. References to dropped paragraphs end.
