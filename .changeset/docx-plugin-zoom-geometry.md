---
'@betteroffice/docx-react': patch
---

Plugin overlays keep reading anchor geometry after a zoom change when the editor runs without the worker (`experimentalWorkerOpen={false}`).
