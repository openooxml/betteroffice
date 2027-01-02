---
'@betteroffice/fonts': patch
'@betteroffice/docx-react': patch
'@betteroffice/pptx-react': patch
'@betteroffice/vsdx-react': patch
'@betteroffice/xlsx-react': patch
---

Build the fonts package and the four -react packages with tsdown instead of tsup. The published entries, file names and exported data match the tsup build, and packageBoundary now runs as a Rolldown plugin.
