---
"@betteroffice/docx-native": patch
"@betteroffice/rust-crates": patch
---

`compareDocx` runs on the calling thread in the native engine, so the engine's memory limit covers it.
