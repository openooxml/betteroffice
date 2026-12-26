---
'@betteroffice/docx': patch
'@betteroffice/docx-react': patch
'@betteroffice/pptx': patch
'@betteroffice/pptx-react': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-react': patch
'@betteroffice/vsdx': patch
'@betteroffice/vsdx-react': patch
'@betteroffice/fonts': patch
'@betteroffice/agents': patch
'@betteroffice/cli': patch
---

`shared/` is now the internal workspace package `@betteroffice/shared`, imported by package specifier instead of deep relative paths. Bundled output is unchanged: `tsup` still inlines the shared sources into every package.
