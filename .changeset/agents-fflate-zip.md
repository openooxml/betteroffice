---
'@betteroffice/agents': patch
---

`@betteroffice/agents` now reads and writes OOXML zip packages with `fflate` instead of `jszip`, removing `jszip`, `pako` and `readable-stream` from its published browser path.
