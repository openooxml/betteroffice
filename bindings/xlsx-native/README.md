# @betteroffice/xlsx-native

The `@betteroffice/xlsx` API on the native Rust engine, for Node.js, Bun and Deno.
Prebuilt binaries cover macOS arm64/x64, GNU and musl Linux arm64/x64, and Windows arm64/x64.
PNG export renders with the installed Latin, international and CJK font packs; nothing is fetched. A `fonts` list passed to
`renderPng`, even an empty one, replaces them for that export: a family it does not cover is painted with the engine's
built-in substitute, and a supplied face that fails to load rejects with `PngExportError` code `font-unavailable`.

An installed font pack that cannot be used (another release, missing files, an unreadable manifest) is skipped and its
faces substituted; the process warns once per pack with code `BETTEROFFICE_FONT_PACK`, and `fontPackDiagnostics()`
lists each one with the pack and the reason.

Worker sessions on Node.js >= 20.19 / 22.12 run on `worker_threads`, keeping the process alive until the session is disposed.

```sh
npm install @betteroffice/xlsx-native
```

This package has the same entry points (`.`, `./headless`, `./worker`, `./collaboration`), exports
and type declarations as `@betteroffice/xlsx`, so code written for one runs on the other; pick the
engine by the package you import. `initWasm()` needs no WebAssembly input here and ignores any it is given.

```ts
import { initWasm, openWorkbook } from '@betteroffice/xlsx-native';

export async function updateWorkbook(bytes: Uint8Array): Promise<Uint8Array> {
  await initWasm();
  const workbook = openWorkbook(bytes);
  try {
    workbook.editCell(0, 9, 2, '=SUM(C1:C9)');
    return workbook.save();
  } finally {
    workbook.dispose();
  }
}
```

Browsers need the WebAssembly engine: the `browser` export condition of this package throws, so
use `@betteroffice/xlsx` there. Main-thread edit peers hydrated from a worker session
(`retainPeerHydration`) also need the WebAssembly engine.

## Native vs WebAssembly

Choose native for Node.js, Bun or Deno servers and CLIs that can load the prebuilt addon. Use WebAssembly in browsers or when the addon is unavailable.

Native is faster for every measured operation and uses less peak memory on all three workbooks. On the 50,000-row workbook, edits took about one-quarter as long and peak memory at the end was about 3% lower. The repository fixtures are small, on the order of tens of kB, so their timing rows mostly reflect fixed per-call overhead.[^native-benchmark]

| Document | Operation | WebAssembly | Native | Native / WebAssembly (95% CI) |
|---|---|---:|---:|---:|
| 50,000-row workbook | Init | 43.64 ms | 14.85 ms | 0.34 (0.28 to 0.42) |
| 50,000-row workbook | Open | 537.24 ms | 357.89 ms | 0.66 (0.60 to 0.71) |
| 50,000-row workbook | Edits | 295.36 ms | 76.48 ms | 0.26 (0.24 to 0.29) |
| 50,000-row workbook | Save | 197.38 ms | 142.96 ms | 0.71 (0.68 to 0.76) |
| 50,000-row workbook | Layout | 6.68 ms | 4.47 ms | 0.66 (0.57 to 0.79) |
| 50,000-row workbook | Export | 483.80 ms | 277.68 ms | 0.59 (0.56 to 0.64) |
| 50,000-row workbook | Peak RSS after warm-up | 238.86 MiB | 229.03 MiB | 0.96 (0.94 to 0.98) |
| 50,000-row workbook | Peak RSS at end | 241.75 MiB | 233.61 MiB | 0.97 (0.95 to 0.98) |
| `sample.xlsx` (19.7 kB) | Init | 43.73 ms | 13.57 ms | 0.29 (0.26 to 0.31) |
| `sample.xlsx` (19.7 kB) | Open | 2.39 ms | 0.93 ms | 0.39 (0.32 to 0.42) |
| `sample.xlsx` (19.7 kB) | Edits | 4.11 ms | 1.47 ms | 0.39 (0.30 to 0.47) |
| `sample.xlsx` (19.7 kB) | Save | 1.82 ms | 0.81 ms | 0.48 (0.41 to 0.53) |
| `sample.xlsx` (19.7 kB) | Layout | 9.98 ms | 5.07 ms | 0.55 (0.46 to 0.65) |
| `sample.xlsx` (19.7 kB) | Export | 3.85 ms | 1.52 ms | 0.40 (0.33 to 0.43) |
| `sample.xlsx` (19.7 kB) | Peak RSS after warm-up | 130.92 MiB | 67.30 MiB | 0.52 (0.50 to 0.53) |
| `sample.xlsx` (19.7 kB) | Peak RSS at end | 130.92 MiB | 68.57 MiB | 0.53 (0.50 to 0.54) |
| `column-style-undo.xlsx` (8.9 kB) | Init | 43.53 ms | 14.54 ms | 0.35 (0.28 to 0.40) |
| `column-style-undo.xlsx` (8.9 kB) | Open | 0.74 ms | 0.36 ms | 0.46 (0.39 to 0.59) |
| `column-style-undo.xlsx` (8.9 kB) | Edits | 2.22 ms | 1.29 ms | 0.60 (0.53 to 0.73) |
| `column-style-undo.xlsx` (8.9 kB) | Save | 0.96 ms | 0.69 ms | 0.69 (0.56 to 0.82) |
| `column-style-undo.xlsx` (8.9 kB) | Layout | 4.86 ms | 2.48 ms | 0.51 (0.29 to 0.53) |
| `column-style-undo.xlsx` (8.9 kB) | Export | 2.58 ms | 0.91 ms | 0.35 (0.30 to 0.43) |
| `column-style-undo.xlsx` (8.9 kB) | Peak RSS after warm-up | 120.91 MiB | 65.80 MiB | 0.55 (0.53 to 0.57) |
| `column-style-undo.xlsx` (8.9 kB) | Peak RSS at end | 132.35 MiB | 66.79 MiB | 0.51 (0.49 to 0.52) |

[^native-benchmark]: Measured in November 2026 on `main` at `20d5f7959` on one 6-vCPU AMD EPYC Linux machine with Node.js v24.22.3. The harness ran 9 interleaved rounds in fresh processes (162 samples across all three formats), timing cold initialization and operations after warm-up, and reports engine medians and median paired ratios with 95% bootstrap intervals from 9 pairs per metric. [Reproduce the benchmark](../../scripts/compare/native-vs-wasm/README.md).

## Memory and untrusted input

The native engine runs inside the calling process. In `@betteroffice/xlsx` each engine runs in a
WebAssembly memory of at most 4 GiB; the native engine gives each thread the same 4 GiB budget. It
counts the engine's live allocations on that thread, and a call that takes them past the budget
fails: a worker session fails with a typed out-of-memory error, a workbook handle throws and then
refuses every call except `dispose()`, and the process keeps running.

Both engines bound their input the same way. A package is refused above 512 MiB uncompressed or
5,000 parts, and XML nested deeper than 256 levels is refused. Worksheets are read up to 10,000,000 cells and the shared string table up to 10,000,000 entries.

The budget counts live engine allocations, not process memory, and allocations are checked as the
engine works, so process memory can exceed it: in a measurement with the budget lowered to 1 GiB,
opening a 1,000,000-row workbook peaked about 40% above the budget, from allocator overhead and the
JavaScript side. When you open
documents from untrusted sources with this package on a server, set the container or cgroup memory
limit above the budget of every thread that opens documents, with headroom for that overshoot, or
open them in a separate process.
