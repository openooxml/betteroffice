---
'@betteroffice/docx': patch
'@betteroffice/docx-react': patch
'@betteroffice/pptx': patch
'@betteroffice/pptx-react': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-react': patch
---

When the download of the editor engine fails on the network, it is tried once more. If the engine still cannot be loaded, the editor says so and offers to reload the page, instead of saying that the file may be damaged.
