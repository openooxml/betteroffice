---
'@betteroffice/xlsx-react': patch
'@betteroffice/xlsx': patch
'@betteroffice/xlsx-native': patch
'@betteroffice/python-xlsx': patch
'@betteroffice/rust-crates': patch
---

Dates typed with `/` into cells that show a weekday and the month before the day, like `Sunday, February 1, 2026`, are read month first: `2/1/2026` is stored as 1 February, not 2 January, and `31/1/2026` stays text.
