# Native vs WebAssembly benchmark

This measures the in-process Node APIs in `@betteroffice/{xlsx,docx,pptx}-native` and `@betteroffice/{xlsx,docx,pptx}`. Each format runs against one synthetic document and two checked-in fixtures listed in [`run.mjs`](run.mjs). The synthetic inputs use the fixed-date ZIP approach from [`sheets/gen.mjs`](../sheets/gen.mjs) and contain 50,000 worksheet rows with one formula each, 3,000 body paragraphs, or 150 slides.

Run from the repository root with Node.js 24, Bun, Rust, and `wasm-pack` 0.15.0. Build both sets of packages from the same checkout.

```sh
bun install --frozen-lockfile
bun run build:fonts
bun run --filter '@betteroffice/xlsx' --filter '@betteroffice/docx' --filter '@betteroffice/pptx' build
for format in xlsx docx pptx; do
  bunx napi build --cwd "bindings/$format-native" --platform --release -- --locked
  NODE_OPTIONS=--max-old-space-size=8192 bun run --cwd "bindings/$format-native" build:js
done

bench=scripts/compare/native-vs-wasm
node "$bench/generate.mjs" /tmp/betteroffice-bench-docs
BENCH_COMMIT=your-checkout-revision node "$bench/run.mjs" /tmp/betteroffice-bench-docs /tmp/betteroffice-bench.jsonl --rounds 9
node "$bench/summarize.mjs" /tmp/betteroffice-bench.jsonl > /tmp/betteroffice-bench.md
```

`run.mjs` creates a new JSONL file and appends samples as they finish. `summarize.mjs` prints Markdown and writes `betteroffice-bench.summary.json` beside the input. The commit label is optional. Raw records carry load averages, CPU model, and any sample errors.

Each of the nine rounds runs the engines back to back on each document, reversing the order every round. Each sample starts a fresh process, reads its input and font, and times the cold package import and engine init once. It opens, edits, saves, lays out and exports twice, reopening the original bytes for each iteration. The first iteration's timings are discarded. Peak RSS is the process high-water mark sampled after the warm-up and after the measured iteration.

- XLSX makes 200 single-cell writes in column A of the active sheet, fixing the calculation clock and random seed. Layout requests 20 display lists of 800 × 600 pixels, scrolling 40 pixels each time.
- DOCX waits for font-pack diagnostics during init, inserts text 200 times across plain body paragraphs, and lays out the whole document with one pinned Liberation Sans face.
- PPTX adds a text box to the first slide, makes 100 inserts into it, and lays out every slide with the same pinned face available as a fallback.
- Export measures each package's bytes-to-Markdown API on the saved bytes, with default export bounds and DOCX's accepted revision view.

The summary reports both engine medians and the median native/WebAssembly ratio over the same paired rounds. With at least six pairs, the 95% percentile interval uses 10,000 bootstrap resamples with a fixed seed. An interval containing 1 is reported as “no clear difference.” A step must complete in both warm-up and measurement to contribute a timing. Incomplete RSS readings are excluded. Pair counts and errors remain visible in the JSON summary.
