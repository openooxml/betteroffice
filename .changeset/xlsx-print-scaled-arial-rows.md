---
'@betteroffice/xlsx': patch
'@betteroffice/rust-crates': patch
---

Printing worksheets with a 10 pt Arial Normal style now refits tall, unpinned defaults to the natural row height with fit-to-page or custom scaling. A larger font in a visible row without a stored height still prevents refitting.
