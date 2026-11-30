# @betteroffice/docx-native

The `@betteroffice/docx` API backed by native Rust in Node.js, Bun and Deno.
Prebuilt binaries cover macOS arm64/x64, GNU and musl Linux arm64/x64, and Windows arm64/x64.

Worker sessions on Node.js >= 20.19 / 22.12 run on `worker_threads`, keeping the process alive until the session is disposed. Outside browsers the DOCX worker opens, reads and saves documents; for headless editing use the in-thread edit session (`createYrsSession` from `@betteroffice/docx-native/yrs`, then `session.openDocx`), which is fully supported, because the worker editor session paints frames and needs `OffscreenCanvas`.

```sh
npm install @betteroffice/docx-native
```

```ts
import { readFile, writeFile } from 'node:fs/promises';
import { createYrsSession, saveYrsDocx } from '@betteroffice/docx-native/yrs';

const session = await createYrsSession();
try {
  session.seedFromDocx(await readFile('input.docx'));
  const first = session.paragraphs('body')[0];
  session.insertText({ story: 'body', paraId: first.paraId, offset: 0 }, 'Edited ');
  await writeFile('output.docx', (await saveYrsDocx(session)).bytes);
} finally {
  session.destroy();
}
```

All 28 public entry points, exports and declarations match `@betteroffice/docx`.
Select the engine by importing `@betteroffice/docx-native` or `@betteroffice/docx`;
there is no runtime engine switch. Native initialization needs no WebAssembly assets.
Default fonts need no setup: the Latin, international and CJK font packs install with this
package and each face is read from disk the first time a document needs it; nothing is fetched.

An installed font pack that cannot be used (another release, missing files, an unreadable manifest) is skipped and its
faces substituted; the process warns once per pack with code `BETTEROFFICE_FONT_PACK`, and `fontPackDiagnostics()`
lists each one with the pack and the reason.

The previous `Document` and `openDocument` facade has been removed. Use the
[DOCX API](https://docs.betteroffice.dev/docs/javascript) with the native package name.
Browser imports throw; use `@betteroffice/docx` in browsers.

## Native vs WebAssembly

Choose native for Node.js, Bun or Deno servers and CLIs that can load the prebuilt addon. Use WebAssembly in browsers or when the addon is unavailable.

Native initializes, edits and saves faster and uses less peak memory on all three documents. On the 3,000-paragraph document, native had higher median layout and export times. The intervals show no clear difference for open, layout or export on that document. The repository fixtures are small, on the order of tens of kB, so their timing rows mostly reflect fixed per-call overhead.[^native-benchmark]

| Document | Operation | WebAssembly | Native | Native / WebAssembly (95% CI) |
|---|---|---:|---:|---:|
| 3,000-paragraph document | Init | 111.53 ms | 41.71 ms | 0.38 (0.32 to 0.45) |
| 3,000-paragraph document | Open | 119.25 ms | 92.94 ms | 0.77 (0.71 to 1.10, no clear difference) |
| 3,000-paragraph document | Edits | 253.56 ms | 160.02 ms | 0.63 (0.58 to 0.73) |
| 3,000-paragraph document | Save | 680.90 ms | 435.99 ms | 0.68 (0.53 to 0.75) |
| 3,000-paragraph document | Layout | 397.27 ms | 424.30 ms | 1.09 (0.66 to 1.14, no clear difference) |
| 3,000-paragraph document | Export | 96.45 ms | 137.54 ms | 1.30 (0.98 to 1.56, no clear difference) |
| 3,000-paragraph document | Peak RSS after warm-up | 559.21 MiB | 448.16 MiB | 0.80 (0.79 to 0.82) |
| 3,000-paragraph document | Peak RSS at end | 603.21 MiB | 504.25 MiB | 0.84 (0.83 to 0.85) |
| `structure.docx` (39.8 kB) | Init | 102.33 ms | 41.73 ms | 0.40 (0.35 to 0.43) |
| `structure.docx` (39.8 kB) | Open | 43.76 ms | 32.82 ms | 0.68 (0.60 to 0.93) |
| `structure.docx` (39.8 kB) | Edits | 5.96 ms | 3.73 ms | 0.63 (0.54 to 0.77) |
| `structure.docx` (39.8 kB) | Save | 109.30 ms | 77.74 ms | 0.72 (0.58 to 0.84) |
| `structure.docx` (39.8 kB) | Layout | 8.46 ms | 4.63 ms | 0.55 (0.50 to 0.63) |
| `structure.docx` (39.8 kB) | Export | 39.83 ms | 26.73 ms | 0.66 (0.51 to 0.95) |
| `structure.docx` (39.8 kB) | Peak RSS after warm-up | 244.00 MiB | 159.68 MiB | 0.65 (0.64 to 0.67) |
| `structure.docx` (39.8 kB) | Peak RSS at end | 289.71 MiB | 166.75 MiB | 0.58 (0.55 to 0.59) |
| `continuous-title-page-at-page-break.docx` (23.1 kB) | Init | 105.55 ms | 41.21 ms | 0.38 (0.35 to 0.42) |
| `continuous-title-page-at-page-break.docx` (23.1 kB) | Open | 12.60 ms | 8.34 ms | 0.66 (0.59 to 0.75) |
| `continuous-title-page-at-page-break.docx` (23.1 kB) | Edits | 29.69 ms | 18.42 ms | 0.63 (0.59 to 0.64) |
| `continuous-title-page-at-page-break.docx` (23.1 kB) | Save | 124.65 ms | 83.40 ms | 0.68 (0.61 to 0.77) |
| `continuous-title-page-at-page-break.docx` (23.1 kB) | Layout | 14.80 ms | 8.63 ms | 0.57 (0.49 to 0.66) |
| `continuous-title-page-at-page-break.docx` (23.1 kB) | Export | 10.60 ms | 7.22 ms | 0.72 (0.59 to 0.82) |
| `continuous-title-page-at-page-break.docx` (23.1 kB) | Peak RSS after warm-up | 293.05 MiB | 130.76 MiB | 0.45 (0.43 to 0.49) |
| `continuous-title-page-at-page-break.docx` (23.1 kB) | Peak RSS at end | 333.75 MiB | 143.54 MiB | 0.43 (0.42 to 0.45) |

[^native-benchmark]: Measured in November 2026 on `main` at `20d5f7959` on one 6-vCPU AMD EPYC Linux machine with Node.js v24.22.3. The harness ran 9 interleaved rounds in fresh processes (162 samples across all three formats), timing cold initialization and operations after warm-up, and reports engine medians and median paired ratios with 95% bootstrap intervals from 9 pairs per metric. [Reproduce the benchmark](../../scripts/compare/native-vs-wasm/README.md).

## Memory and untrusted input

The native engine runs inside the calling process. In `@betteroffice/docx` each engine runs in a
WebAssembly memory of at most 4 GiB: a document that needs more makes that engine fail (worker
sessions report it as an error, in some APIs a typed out-of-memory error) while the process keeps
running. The native engine has no such cap: a document that needs more memory than the machine has
makes the whole process run out of memory.

Both engines bound their input the same way. A package is refused above 512 MiB uncompressed or
5,000 parts, and XML nested deeper than 256 levels is refused.

When you open documents from untrusted sources with this package on a server, run it under a
memory limit (a container or cgroup limit, or a separate process) so an oversized document cannot
take the server down.
