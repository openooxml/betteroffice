---
'@betteroffice/docx-react': minor
'@betteroffice/docx': patch
'@betteroffice/fonts': patch
---

Adds `preloadFontScripts` to the worker editor: the bundled sliced fallback face for the named scripts loads whole in the background, so newly typed text in those scripts does not wait for its outlines. Off by default.
