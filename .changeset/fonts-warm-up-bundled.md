---
'@betteroffice/fonts': minor
---

`warmUpBundledFonts(provider, { families?, strict? })` starts loading a bundled provider's faces as soon as the host has a provider, instead of waiting for a document to be parsed and laid out before the renderer asks for them. It goes through the provider, so the bytes land in the same caches the renderer reads — a host-side `preload`/`fetch` of the pack files is not reused by the loader (see #3244). Defaults to the four families a Word document inherits from the default theme; failures are collected rather than thrown, and `strict` surfaces the first one.
