---
'@betteroffice/rust-crates': minor
'@betteroffice/python-xlsx': minor
---

**Breaking:** `betteroffice-xlsx-parse`, `betteroffice-xlsx` and the crates that use them build for 64-bit x86, 64-bit ARM and WebAssembly with SIMD only. On another processor the build stops and says so, also when `pip` builds `betteroffice-xlsx` itself because no wheel fits.
