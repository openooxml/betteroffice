# @betteroffice/pptx-native

The `@betteroffice/pptx` API on the native Rust engine, for Node.js, Bun and Deno.
Prebuilt binaries cover macOS arm64/x64, GNU and musl Linux arm64/x64, and Windows arm64/x64.

Worker sessions on Node.js >= 20.19 / 22.12 run on `worker_threads`, keeping the process alive until the session is disposed.

```sh
npm install @betteroffice/pptx-native
```

This package has the same entry points (`.`, `./worker`, `./collaboration`), exports
and type declarations as `@betteroffice/pptx`, so code written for one runs on the other; pick the
engine by the package you import. `initWasm()` needs no WebAssembly input here and ignores any it is given.

```ts
import { initWasm, openPresentation } from '@betteroffice/pptx-native';

export async function updatePresentation(bytes: Uint8Array): Promise<Uint8Array> {
  await initWasm();
  const presentation = openPresentation(bytes);
  try {
    const slideId = presentation.snapshot().slides[0].id;
    presentation.addTextBox(slideId, {
      name: 'Title', rect: { x: 100000, y: 200000, width: 3000000, height: 1000000 },
      text: 'Hello', style: { fontFamily: 'Arial', fontSizePt: 18 },
    });
    return presentation.save();
  } finally {
    presentation.dispose();
  }
}
```

Default fonts need no setup: the Latin, international and CJK font packs install with this
package and each face is read from disk the first time a slide needs it; nothing is fetched.

An installed font pack that cannot be used (another release, missing files, an unreadable manifest) is skipped and its
faces substituted; the process warns once per pack with code `BETTEROFFICE_FONT_PACK`, and `fontPackDiagnostics()`
lists each one with the pack and the reason.

Browsers need the WebAssembly engine: the `browser` export condition of this package throws, so
use `@betteroffice/pptx` there.

## Native vs WebAssembly

Choose native for Node.js, Bun or Deno servers and CLIs that can load the prebuilt addon. Use WebAssembly in browsers or when the addon is unavailable.

Native uses less peak memory on all three decks and is faster for every measured operation except edits on the 150-slide deck, where there is no clear difference. The repository fixtures are small, on the order of tens of kB, so their timing rows mostly reflect fixed per-call overhead.[^native-benchmark]

| Document | Operation | WebAssembly | Native | Native / WebAssembly (95% CI) |
|---|---|---:|---:|---:|
| 150-slide deck | Init | 44.18 ms | 17.55 ms | 0.37 (0.32 to 0.45) |
| 150-slide deck | Open | 46.31 ms | 26.84 ms | 0.56 (0.47 to 0.60) |
| 150-slide deck | Edits | 20.22 ms | 13.37 ms | 0.53 (0.49 to 1.17, no clear difference) |
| 150-slide deck | Save | 14.51 ms | 9.36 ms | 0.58 (0.38 to 0.64) |
| 150-slide deck | Layout | 66.60 ms | 38.94 ms | 0.59 (0.51 to 0.70) |
| 150-slide deck | Export | 58.68 ms | 36.31 ms | 0.62 (0.50 to 0.67) |
| 150-slide deck | Peak RSS after warm-up | 171.66 MiB | 116.91 MiB | 0.68 (0.67 to 0.72) |
| 150-slide deck | Peak RSS at end | 173.90 MiB | 118.20 MiB | 0.68 (0.65 to 0.69) |
| `picture-crop-mask.pptx` (29.5 kB) | Init | 44.25 ms | 13.59 ms | 0.29 (0.27 to 0.38) |
| `picture-crop-mask.pptx` (29.5 kB) | Open | 7.44 ms | 3.17 ms | 0.41 (0.33 to 0.54) |
| `picture-crop-mask.pptx` (29.5 kB) | Edits | 4.49 ms | 1.99 ms | 0.45 (0.22 to 0.50) |
| `picture-crop-mask.pptx` (29.5 kB) | Save | 3.73 ms | 1.41 ms | 0.39 (0.34 to 0.49) |
| `picture-crop-mask.pptx` (29.5 kB) | Layout | 9.99 ms | 4.61 ms | 0.41 (0.38 to 0.58) |
| `picture-crop-mask.pptx` (29.5 kB) | Export | 10.05 ms | 3.93 ms | 0.39 (0.34 to 0.49) |
| `picture-crop-mask.pptx` (29.5 kB) | Peak RSS after warm-up | 131.11 MiB | 78.32 MiB | 0.60 (0.58 to 0.60) |
| `picture-crop-mask.pptx` (29.5 kB) | Peak RSS at end | 152.10 MiB | 79.51 MiB | 0.52 (0.52 to 0.54) |
| `chart-legend.pptx` (21.2 kB) | Init | 44.09 ms | 13.34 ms | 0.28 (0.27 to 0.39) |
| `chart-legend.pptx` (21.2 kB) | Open | 2.92 ms | 0.93 ms | 0.31 (0.28 to 0.37) |
| `chart-legend.pptx` (21.2 kB) | Edits | 1.96 ms | 0.71 ms | 0.37 (0.27 to 0.47) |
| `chart-legend.pptx` (21.2 kB) | Save | 0.95 ms | 0.39 ms | 0.39 (0.36 to 0.49) |
| `chart-legend.pptx` (21.2 kB) | Layout | 5.73 ms | 2.78 ms | 0.48 (0.44 to 0.57) |
| `chart-legend.pptx` (21.2 kB) | Export | 3.17 ms | 1.13 ms | 0.35 (0.32 to 0.39) |
| `chart-legend.pptx` (21.2 kB) | Peak RSS after warm-up | 111.03 MiB | 73.45 MiB | 0.66 (0.65 to 0.66) |
| `chart-legend.pptx` (21.2 kB) | Peak RSS at end | 123.89 MiB | 74.13 MiB | 0.60 (0.60 to 0.61) |

[^native-benchmark]: Measured in November 2026 on `main` at `20d5f7959` on one 6-vCPU AMD EPYC Linux machine with Node.js v24.22.3. The harness ran 9 interleaved rounds in fresh processes (162 samples across all three formats), timing cold initialization and operations after warm-up, and reports engine medians and median paired ratios with 95% bootstrap intervals from 9 pairs per metric. [Reproduce the benchmark](../../scripts/compare/native-vs-wasm/README.md).

## Memory and untrusted input

The native engine runs inside the calling process. In `@betteroffice/pptx` each engine runs in a
WebAssembly memory of at most 4 GiB: a document that needs more makes that engine fail (worker
sessions report it as an error, in some APIs a typed out-of-memory error) while the process keeps
running. The native engine has no such cap: a document that needs more memory than the machine has
makes the whole process run out of memory.

Both engines bound their input the same way. A package is refused above 512 MiB uncompressed or
5,000 parts, and XML nested deeper than 256 levels is refused. Rendering refuses decks that need more than 256 font faces.

When you open documents from untrusted sources with this package on a server, run it under a
memory limit (a container or cgroup limit, or a separate process) so an oversized document cannot
take the server down.
