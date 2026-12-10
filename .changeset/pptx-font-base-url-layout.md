---
'@betteroffice/pptx-react': patch
'@betteroffice/pptx': patch
---

The presentation editor loads `fontSource.bundled.baseUrl` packs in the versioned layout on screen, when preloading and in PNG export, and reports a missing pack file once per open through `onError`.
