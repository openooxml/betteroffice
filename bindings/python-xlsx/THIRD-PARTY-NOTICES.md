# Third-party notices

This wheel embeds third-party material in the compiled extension module. The
package itself is Apache-2.0; the notices below apply to the bundled material.

---

## Carlito (metric-compatible with Calibri)

`Carlito-Regular.ttf` is vendored unmodified from the google/fonts repository,
`ofl/carlito` (https://github.com/google/fonts); upstream project
https://github.com/googlefonts/carlito. The bytes are compiled into the
`betteroffice-xlsx-raster` crate via `include_bytes!` and are therefore present
inside this wheel's extension module. The renderer uses the face to measure and
draw cell text.

Copyright 2013 The Carlito Project Authors, with Reserved Font Name "Carlito".

License: SIL Open Font License, Version 1.1 — the full text is distributed with
this package as `licenses/Carlito-OFL.txt`. The OFL applies to the font asset
only, not to this package's code.

---

## Zstandard decoder

The decompression-only amalgamation of `facebook/zstd` v1.5.7 is compiled into
the extension through the `betteroffice-fonts` crate to decode compressed font
packs. Copyright (c) Meta Platforms, Inc. and affiliates. License: BSD-3-Clause
(`licenses/BSD-3-Clause-Zstandard.txt`).

---

## wuff

The extension links `wuff` 0.2.9 (WOFF2 reconstruction for woff2t font packs).
Copyright (c) 2013-2017 by the WOFF2 Authors. Copyright (c) 2025 by Nico Burns.
License: MIT (`licenses/MIT-wuff.txt`).

---

## Hyperfly

The extension links `hyperfly-core` and `hyperfly-derive`, with which the
document model is read. Copyright 2025-2026 Elia Hilse. License: Apache-2.0
(`licenses/Apache-2.0-Hyperfly.txt`).
