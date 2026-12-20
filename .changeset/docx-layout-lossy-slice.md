---
"@betteroffice/docx": patch
"@betteroffice/docx-native": patch
"@betteroffice/python-docx": patch
"@betteroffice/rust-crates": patch
---

The docx line resolver no longer re-encodes a whole run to UTF-16 per clipped line when a line cuts through a surrogate pair; it decodes only the clipped window from the run's index.
