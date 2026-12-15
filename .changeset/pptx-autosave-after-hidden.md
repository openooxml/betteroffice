---
'@betteroffice/pptx-react': patch
---

Slides autosave now saves an edit made while the page was hidden once the page is shown again. Before, autosave stopped retrying while the slides were not painted and left the document dirty.
