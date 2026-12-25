---
'@betteroffice/docx': patch
'@betteroffice/rust-crates': patch
---

Tab stops added, moved or removed with the ruler are now saved in paragraphs that have a style or other formatting. Before, the saved file kept the old stops. With several paragraphs selected, each keeps its other stops.
