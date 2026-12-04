---
'@betteroffice/pptx': patch
---

A font face with missing or non-byte-array `bytes` now throws a `TypeError` naming its family before engine registration, and peer opens report it as a peer error. Byte views from other realms are accepted.
