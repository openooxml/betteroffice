<p align="center">
  <a href="https://betteroffice.dev">
    <img src="./.github/assets/header.svg" alt="BetterOffice: the open-source office suite, built on native OOXML engines in Rust" width="100%">
  </a>
</p>

<p align="center">
  Rust-native OOXML engines with collaboration and agent editing at the core.<br>
  WebAssembly for browsers. Headless APIs for servers. Native Rust where you need it.
</p>

<p align="center">
  <a href="./LICENSE"><img src="https://betteroffice.dev/api/badge?label=license&amp;message=Apache-2.0&amp;color=4ade80" alt="license"></a>
  <a href="https://www.npmjs.com/org/betteroffice"><img src="https://betteroffice.dev/api/npm-downloads-badge" alt="npm downloads: 4,440,154/month (snapshot 2026-11-25)"></a>
  <a href="https://crates.io/search?q=betteroffice"><img src="https://betteroffice.dev/api/crates-downloads-badge" alt="crates.io downloads: 77,018/month (snapshot 2026-11-25)"></a>
  <a href="https://pypi.org/project/betteroffice-xlsx/"><img src="https://betteroffice.dev/api/pypi-downloads-badge" alt="PyPI downloads: 70,844/month (snapshot 2026-11-25)"></a>
  <a href="https://betteroffice.dev"><img src="https://betteroffice.dev/api/badge?label=&amp;message=betteroffice.dev&amp;color=0a0a0a" alt="betteroffice.dev"></a>
  <a href="https://betteroffice.dev/blog"><img src="https://betteroffice.dev/api/badge?label=&amp;message=blog&amp;color=0a0a0a" alt="BetterOffice blog"></a>
</p>

## Features

- **Documents, spreadsheets, and slides.** Open, edit, render, and save DOCX,
  XLSX and PPTX files with high fidelity. Native OOXML editing preserves untouched
  file parts losslessly when round-tripping.

- **Agent editing with human review.** Review attributed agent edits through
  tracked changes, inline diffs, and before-and-after previews. Accept or
  reject DOCX proposals in the optional proposal sidebar.

- **Real-time collaboration.** People and agents edit the same file together,
  with live cursors and selections. Concurrent changes merge automatically,
  and offline edits sync when peers reconnect.

- **Undo and redo.** Navigate editing history and undo accepted agent
  proposals as a single step.

- **Embed or automate.** Drop React editors into your app, build on the
  framework-free JavaScript cores, or use Rust and Python APIs for headless
  processing and agent workflows.

- **Open source and self-hostable.** Apache-2.0 licensed, with control over
  your document storage, deployment, and collaboration infrastructure.

[Try it out](https://demo.betteroffice.dev), or
[explore the docs](https://docs.betteroffice.dev) for setup, APIs, and format support.

## Packages

| | Rust | Core | Core (native) | React | Python |
|---|---|---|---|---|---|
| DOCX | [`betteroffice-docx`](https://crates.io/crates/betteroffice-docx) | [`docx`](https://www.npmjs.com/package/@betteroffice/docx) | [`docx-native`](https://www.npmjs.com/package/@betteroffice/docx-native) | [`docx-react`](https://www.npmjs.com/package/@betteroffice/docx-react) | [`betteroffice-docx`](https://pypi.org/project/betteroffice-docx/) |
| XLSX | [`betteroffice-xlsx`](https://crates.io/crates/betteroffice-xlsx) | [`xlsx`](https://www.npmjs.com/package/@betteroffice/xlsx) | [`xlsx-native`](https://www.npmjs.com/package/@betteroffice/xlsx-native) | [`xlsx-react`](https://www.npmjs.com/package/@betteroffice/xlsx-react) | [`betteroffice-xlsx`](https://pypi.org/project/betteroffice-xlsx/) |
| PPTX | [`betteroffice-pptx`](https://crates.io/crates/betteroffice-pptx) | [`pptx`](https://www.npmjs.com/package/@betteroffice/pptx) | [`pptx-native`](https://www.npmjs.com/package/@betteroffice/pptx-native) | [`pptx-react`](https://www.npmjs.com/package/@betteroffice/pptx-react) | [`betteroffice-pptx`](https://pypi.org/project/betteroffice-pptx/) |

**Rust:** typed engine API. **Core:** `@betteroffice/<format>`, the framework-free core through WebAssembly. **Core (native):** the same engine as prebuilt native bindings for Node.js, Bun and Deno on macOS, Linux and Windows. **React:** drop-in editor. **Python:** read, edit, render, save.

More packages:

- **Agent tools:** [`@betteroffice/agents`](https://www.npmjs.com/package/@betteroffice/agents), the TypeScript SDK and `betteroffice-mcp` server.
- **WOPI app (alpha):** a self-hosted container that serves the BetterOffice editors to a WOPI host (your file platform), so it can open DOCX, XLSX and PPTX files in them and save them back. See [WOPI app](https://docs.betteroffice.dev/docs/wopi) for running it and for setup notes for OpenCloud, Nextcloud and Seafile.
- **Fonts:** [`@betteroffice/fonts`](https://www.npmjs.com/package/@betteroffice/fonts), [`@betteroffice/fonts-cjk`](https://www.npmjs.com/package/@betteroffice/fonts-cjk), [`@betteroffice/fonts-intl`](https://www.npmjs.com/package/@betteroffice/fonts-intl), [`@betteroffice/fonts-latin`](https://www.npmjs.com/package/@betteroffice/fonts-latin).
- **i18n:** [`@betteroffice/docx-i18n`](https://www.npmjs.com/package/@betteroffice/docx-i18n), [`@betteroffice/xlsx-i18n`](https://www.npmjs.com/package/@betteroffice/xlsx-i18n), [`@betteroffice/pptx-i18n`](https://www.npmjs.com/package/@betteroffice/pptx-i18n).

What to install for which language, with a first example each:
[npm](https://docs.betteroffice.dev/docs/javascript),
[crates.io](https://docs.betteroffice.dev/docs/rust),
[PyPI](https://docs.betteroffice.dev/docs/python).

**Canary builds.** The npm packages above that don't need a native package (all but the `-native` bindings and `@betteroffice/agents`) are also published from main under the `canary` tag as changes accumulate, after main's CI passes: `npm i @betteroffice/docx@canary`. Versions look like `0.7.0-canary.20261206033253`; `latest` is not affected.

Upgrading from 0.4? See [Migrating to 0.5](https://docs.betteroffice.dev/docs/migrating-to-0-5).

## Fonts

BetterOffice ships open fonts with the same advance widths as the Microsoft core fonts, so line breaks and pagination match Office.

- **Loads only what a document needs.** Browser editors fetch fonts as a document needs them, and the DOCX and PPTX editors can load CJK fonts in slices. A small preflight WebAssembly module (`fontPreflight`, experimental) estimates the fonts a document opens with, without the full engine.
- **Small packs.** Compressed with zstd, each bold or italic stored against its family's Regular; the Latin pack adds a WOFF2-style glyph transform.
- **Yours to control.** Browser editors load packs from jsDelivr by default, and the spreadsheet editor fetches open fonts outside the packs from Bunny Fonts. Call `configureFontCdn({ baseUrl: false, remote: 'off' })` from `@betteroffice/fonts` before the first editor mounts and, with packs installed, no font request goes to another origin; installed packs and your own font URLs still load. `remote` also takes `'google'` or `{ cssUrl }`; a spreadsheet `remoteFonts` prop overrides it.
- **Headless (`-native`, Python, Rust).** All fonts are included by default, nothing is fetched.

**Resolution order:** fonts embedded in the document, fonts supplied by your app, BetterOffice's packs, then a fallback face. More in [Fonts](https://docs.betteroffice.dev/docs/fonts).

<!-- BEGIN GENERATED VISUAL FIDELITY -->
## Benchmarks

*Generated by the [Benchmarks action](.github/workflows/visual-fidelity.yml); per-document results are on the [benchmarks site](https://benchmarks.betteroffice.dev).*

<picture>
<source media="(prefers-color-scheme: dark)" srcset="https://betteroffice.dev/api/charts/benchmarks.svg?theme=dark">
<img src="https://betteroffice.dev/api/charts/benchmarks.svg" alt="Scored against Microsoft Office, BetterOffice vs LibreOffice: DOCX SSIM 0.8519 vs 0.7694, DOCX Exact page counts 63/63 vs 44/63, PPTX SSIM 0.9170 vs 0.9030, XLSX SSIM 0.7661 vs 0.6892, XLSX Recalc accuracy 99.60% vs 85.87%; average time per file, lower is better: DOCX Render time (avg) 430 ms vs 773 ms, PPTX Render time (avg) 159 ms vs 1351 ms, XLSX Recalc time (avg) 64 ms vs 405 ms." width="100%">
</picture>

<details>
<summary>Data</summary>

### DOCX

Page agreement is reported separately from SSIM.

<table>
<tr><th width="180"></th><th width="230" align="right">BetterOffice (<a href="https://github.com/openooxml/betteroffice/commit/3a49caad7db3114258669913e6eda9a066c50dd8">3a49caad</a>)</th><th width="230" align="right">LibreOffice (26.2.3.2)</th></tr>
<tr><td>Exact page counts</td><td align="right">63/63</td><td align="right">44/63</td></tr>
<tr><td>Absolute page error</td><td align="right">0</td><td align="right">57</td></tr>
<tr><td>SSIM</td><td align="right">0.8519</td><td align="right">0.7694</td></tr>
<tr><td>Scored/total</td><td align="right">63/63</td><td align="right">63/63</td></tr>
<tr><td>Render time (avg)</td><td align="right">430 ms</td><td align="right">773 ms</td></tr>
<tr><td>Parse success</td><td align="right">100.00%</td><td align="right">100.00%</td></tr>
</table>


### PPTX

<table>
<tr><th width="180"></th><th width="230" align="right">BetterOffice (<a href="https://github.com/openooxml/betteroffice/commit/3a49caad7db3114258669913e6eda9a066c50dd8">3a49caad</a>)</th><th width="230" align="right">LibreOffice (26.2.3.2)</th></tr>
<tr><td>SSIM</td><td align="right">0.9170</td><td align="right">0.9030</td></tr>
<tr><td>Scored/total</td><td align="right">103/103</td><td align="right">103/103</td></tr>
<tr><td>Render time (avg)</td><td align="right">159 ms</td><td align="right">1351 ms</td></tr>
<tr><td>Parse success</td><td align="right">100.00%</td><td align="right">100.00%</td></tr>
</table>

### XLSX

<table>
<tr><th width="180"></th><th width="230" align="right">BetterOffice (<a href="https://github.com/openooxml/betteroffice/commit/3a49caad7db3114258669913e6eda9a066c50dd8">3a49caad</a>)</th><th width="230" align="right">LibreOffice (26.2.3.2)</th></tr>
<tr><td>SSIM</td><td align="right">0.7661</td><td align="right">0.6892</td></tr>
<tr><td>Scored/total</td><td align="right">207/208</td><td align="right">195/208</td></tr>
<tr><td>Recalc accuracy</td><td align="right">99.60%</td><td align="right">85.87%</td></tr>
<tr><td>Recalc time (avg)</td><td align="right">64 ms</td><td align="right">405 ms</td></tr>
<tr><td>Parse success</td><td align="right">100.00%</td><td align="right">100.00%</td></tr>
</table>

</details>

For how scores, timings and coverage are measured, see the [benchmark methodology](scripts/office-quality/README.md).

<!-- END GENERATED VISUAL FIDELITY -->

<!-- BEGIN GENERATED LARGE SET -->
## Benchmarks: large set

*Generated by the [Benchmarks action](.github/workflows/visual-fidelity.yml) from 1,776 DOCX, 656 PPTX and 3,297 XLSX documents measured at commit <a href="https://github.com/openooxml/betteroffice/commit/bc445066e8d9830b12de73360ba2fe737c1bbe0a">bc445066</a> by [run 47606319637](https://github.com/openooxml/betteroffice/actions/runs/47606319637/attempts/1) on 2026-12-06; documents are not public.*

Corpus: 1,776 DOCX documents (20,204 pages), 656 PPTX presentations (12,477 slides) and 3,297 XLSX workbooks (5,384 printed pages), each with a Microsoft Office reference. Every page is rendered and scored against Office's PDF at 150 DPI with page-penalized SSIM, and each mean covers the documents that engine scored. XLSX is compared per Excel print range, one range per page, so its page counts always match and are not reported.

<details>
<summary>Data</summary>

### DOCX

Page agreement is reported separately from SSIM.

<table>
<tr><th width="180"></th><th width="230" align="right">BetterOffice (<a href="https://www.npmjs.com/package/@betteroffice/docx/v/0.6.1">0.6.1</a>)</th><th width="230" align="right">BetterOffice (<a href="https://github.com/openooxml/betteroffice/commit/bc445066e8d9830b12de73360ba2fe737c1bbe0a">bc445066</a>)</th><th width="230" align="right">LibreOffice (26.2.3.2)</th></tr>
<tr><td>Exact page counts</td><td align="right">1516/1776</td><td align="right">1537/1776</td><td align="right">1353/1776</td></tr>
<tr><td>Absolute page error</td><td align="right">540</td><td align="right">457</td><td align="right">1030</td></tr>
<tr><td>SSIM</td><td align="right">0.8098</td><td align="right">0.8239</td><td align="right">0.7762</td></tr>
<tr><td>Scored/total</td><td align="right">1776/1776</td><td align="right">1776/1776</td><td align="right">1776/1776</td></tr>
<tr><td>Render time (avg)</td><td align="right">251 ms</td><td align="right">248 ms</td><td align="right">575 ms</td></tr>
<tr><td>Parse success</td><td align="right">100.00%</td><td align="right">100.00%</td><td align="right">100.00%</td></tr>
</table>

- Published fonts: @betteroffice/fonts@0.5.0 and @betteroffice/fonts-cjk@0.5.0 (local release copy)
- Commit fonts: @betteroffice/fonts@0.5.0 (workspace)

Reference: Word 16.114


### PPTX

<table>
<tr><th width="180"></th><th width="230" align="right">BetterOffice (<a href="https://www.npmjs.com/package/@betteroffice/pptx/v/0.6.1">0.6.1</a>)</th><th width="230" align="right">BetterOffice (<a href="https://github.com/openooxml/betteroffice/commit/bc445066e8d9830b12de73360ba2fe737c1bbe0a">bc445066</a>)</th><th width="230" align="right">LibreOffice (26.2.3.2)</th></tr>
<tr><td>Exact page counts</td><td align="right">656/656</td><td align="right">656/656</td><td align="right">637/656</td></tr>
<tr><td>Absolute page error</td><td align="right">0</td><td align="right">0</td><td align="right">52</td></tr>
<tr><td>SSIM</td><td align="right">0.9199</td><td align="right">0.9202</td><td align="right">0.8958</td></tr>
<tr><td>Scored/total</td><td align="right">656/656</td><td align="right">656/656</td><td align="right">656/656</td></tr>
<tr><td>Render time (avg)</td><td align="right">233 ms</td><td align="right">233 ms</td><td align="right">1701 ms</td></tr>
<tr><td>Parse success</td><td align="right">100.00%</td><td align="right">100.00%</td><td align="right">100.00%</td></tr>
</table>

- Published fonts: @betteroffice/fonts@0.5.0 and @betteroffice/fonts-cjk@0.5.0 (local release copy)
- Commit fonts: @betteroffice/fonts@0.5.0 (workspace)

Reference: PowerPoint 16.114

### XLSX

<table>
<tr><th width="180"></th><th width="230" align="right">BetterOffice (<a href="https://www.npmjs.com/package/@betteroffice/xlsx/v/0.6.1">0.6.1</a>)</th><th width="230" align="right">BetterOffice (<a href="https://github.com/openooxml/betteroffice/commit/bc445066e8d9830b12de73360ba2fe737c1bbe0a">bc445066</a>)</th><th width="230" align="right">LibreOffice (26.2.3.2)</th></tr>
<tr><td>SSIM</td><td align="right">0.7875</td><td align="right">0.8023</td><td align="right">0.6926</td></tr>
<tr><td>Scored/total</td><td align="right">3192/3297</td><td align="right">3266/3297</td><td align="right">3020/3297</td></tr>
<tr><td>Parse success</td><td align="right">100.00%</td><td align="right">100.00%</td><td align="right">99.97%</td></tr>
</table>

- Published fonts: @betteroffice/fonts@0.5.0 and @betteroffice/fonts-cjk@0.5.0 (local release copy)
- Commit fonts: @betteroffice/fonts@0.5.0 (workspace)

Reference: Excel 16.114

Times: mean per document over a seeded sample of up to 200 documents per format. A document counts only when every engine timed it in every round: DOCX 200 of 200 sampled (timed per engine: BetterOffice 0.6.1 200, BetterOffice at bc445066 200, LibreOffice 200, 2 of them with notes whose layout did not converge, timed as the product renders them); PPTX 199 of 200 sampled (timed per engine: BetterOffice 0.6.1 199, BetterOffice at bc445066 199, LibreOffice 200). They run one after another on one machine per format with the engine order rotated per document, 3 rounds, each after a warm-up. Every run is a fresh process, so process start is included. DOCX and PPTX time a first-page render, XLSX a full recalculation and save.

</details>

For how scores, timings and coverage are measured, see the [benchmark methodology](scripts/office-quality/README.md).

<!-- END GENERATED LARGE SET -->

## Evals

Model: `gpt-6-luna`, Harness: `codex`, three runs per task, on the v3 [format eval suite](eval/README.md): 96 basic and 33 complex editing tasks on pinned public real-world documents. A run passes only if the requested edit is correct, the rest of the file is untouched, and the input is unchanged.

<picture>
<source media="(prefers-color-scheme: dark)" srcset="https://betteroffice.dev/api/charts/evals.svg?theme=dark">
<img src="https://betteroffice.dev/api/charts/evals.svg" alt="Agent edit pass rates with gpt-6-luna: basic 91% with BetterOffice MCP vs 61% with generic file tools; complex 82% with BetterOffice MCP vs 36% with generic file tools." width="100%">
</picture>

<details>
<summary>Data</summary>

Basic tier: 96 single edits, 32 per format.

| | Generic file tools | BetterOffice MCP |
|---|---|---|
| DOCX | 43/96 | **76/96** |
| XLSX | 49/96 | **94/96** |
| PPTX | 84/96 | **92/96** |

Basic: 262/288 for BetterOffice, 176/288 for generic file tools.

Complex tier: 33 multi-step tasks, 11 per format.

| | Generic file tools | BetterOffice MCP |
|---|---|---|
| DOCX | 2/33 | **19/33** |
| XLSX | 13/33 | **31/33** |
| PPTX | 21/33 | **31/33** |

Complex: 81/99 for BetterOffice, 36/99 for generic file tools.

Generic: shell and Python with python-docx, openpyxl and python-pptx, no network. BetterOffice: only the `@betteroffice/agents` MCP server.

</details>

[Per-task results and methodology](https://evals.betteroffice.dev).

## Structure

- `crates/`: the Rust engines
- `packages/`: the TypeScript editor packages
- `bindings/`: the Python bindings
- `e2e/`: browser tests, corpus scenarios, and the shared test harness
- `apps/web`: [betteroffice.dev](https://betteroffice.dev) (Next.js on Cloudflare Workers)
- `apps/demo`: editor playground
- `apps/docs`: documentation

## Development

```bash
bun install
bun run dev:demo     # editor playground; builds the wasm bundles on first run
bun run dev          # betteroffice.dev site (no wasm needed)
bun run dev:docs     # documentation site
bun run rust:check   # fmt + clippy + tests for the engines
```

Run `bun run test:e2e:browser` for headless browser tests of all three editors.
The [E2E guide](e2e/README.md) also covers pinned corpus scenarios,
cross-SDK checks, and operation profiles.

Use the [Office visual quality harness](scripts/office-quality/README.md) to export Word, PowerPoint, and Excel references, compare local renders, or refresh the fidelity scores with the manual action.

## Contributing

Contributions are welcome. We ask for a one-time signature of the [Contributor License Agreement](CLA.md) on your first pull request ([corporate version](CCLA.md)).

## License

[Apache-2.0](LICENSE). Third-party attribution in [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md).
