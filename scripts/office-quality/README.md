# Office visual quality harness

Compare DOCX, PPTX, and XLSX renders against Microsoft Office. Inputs and generated files stay in ignored `.source/office-quality/`; references come from the public corpus.

## Scoring

SSIM is the mean page-penalized grayscale score at 150 DPI, without resampling or alignment correction. DOCX uses recorded page bounds with at most a one-pixel edge adjustment. Missing or extra pages are penalized. Exact page counts are the documents whose rendered page count equals the reference; absolute page error sums the per-document difference. BetterOffice browser renders use pinned CDN fonts; native DOCX and LibreOffice share bundled fonts in CI. XLSX uses recorded print ranges and scale; its score measures range rendering, not automatic print pagination. Means cover successful comparisons only; failed or missing comparisons have no score. Compare coverage alongside SSIM because the channels may score different subsets.

A rendered page that differs from the reference page at the same index by more than one pixel on either axis scores zero. The document stays in the average so the wrong-size page counts against the engine that produced it. BetterOffice and LibreOffice use the same rule.

## Private DOCX layout gate

`node scripts/office-quality/private-ssim.mjs --source <docx> --reference-pdf <word.pdf> --reference-dir <dir> --package-root packages/docx --react-root packages/docx-react --fonts-dist packages/fonts/dist --out <dir> [--baseline <score.json>]` scores a local document against its Word PDF without leaving the machine: page-penalized and text-aligned SSIM at 150 DPI, page and break agreement, and the first diverging page; it exits 1 when a baseline comparison regresses.

## Local benchmark

Run from the repository root with Bun, Node.js, Python 3.13, and the project's Rust/Wasm toolchain installed:

```sh
bun install --frozen-lockfile
bun run build:packages
bunx playwright install chromium
python3 -m venv .source/office-quality/venv
.source/office-quality/venv/bin/pip install -r scripts/office-quality/requirements.txt

QUALITY_PYTHON=.source/office-quality/venv/bin/python \
QUALITY_OUTPUT=.source/office-quality/run \
  node scripts/office-quality/run.mjs
```

The runner compares the latest npm releases with the checked-out source using pinned CDN fonts. Commit source changes first and choose an empty output directory. The single [`office-quality` collection](https://corpus.betteroffice.dev/collections/office-quality.json) contains all three formats, including PPTArena. Set `QUALITY_FORMAT=docx`, `pptx`, or `xlsx` to measure one format, `QUALITY_COLLECTION=<id>` to measure another collection, or `QUALITY_SAMPLES='["betteroffice-demo"]'` for explicit samples. `QUALITY_CORPUS_ORIGIN` points every step at another corpus origin with the same layout (https, or http on a loopback host for a local mirror); sample metadata must link assets under that origin. Runs support up to 8,000 samples.

DOCX references and page-bounds profiles support 1 to 250 pages. PPTX, XLSX, and VSDX references remain limited to 100 pages, matching their capture harness. Extra rendered DOCX pages retain their native dimensions and contribute to the page-count penalty. Source documents may be up to 128 MiB; individual reference images remain limited to 32 MiB. Assets are verified against their recorded sizes and SHA-256 hashes before capture.

Corpus downloads retry transient failures (HTTP 408/429/5xx plus connection and body interruptions) with bounded attempts, exponential backoff with jitter, and capped `Retry-After` waits. Set `QUALITY_ASSET_CACHE` to a directory outside `QUALITY_OUTPUT` to reuse verified source and reference assets across runs; collection, metadata, and npm registry responses are always fetched fresh, and each cached blob is re-verified by exact size and SHA-256 on every hit. CI restores and saves this cache under runner temp storage, keyed per format and measure shard, and only for runs of the `office-quality` collection from the default corpus. Every other run, private or not, fetches each asset fresh, so a large collection never fills the repository's Actions cache and evicts the caches of pull-request builds. A persistent repair marker changes the archive key when corrupt blobs are replaced; unchanged warm caches retain their key.

Capture and comparison failures are recorded per sample and channel without stopping the remaining samples. The report includes scored/total coverage and concise failure reasons; the generated README shows scores and coverage. Failed comparisons have no SSIM and are excluded from the means; differing coverage can make channel means incomparable. Source/reference metadata, downloads, and hash validation still fail the run before capture. Invalid successful comparison records cannot be published.

XLSX capture uses `printDisplayList` when available, with font metrics measured
at 72 layout DPI for the frozen Mac Office capture and the worksheet's explicit defaults.
The Normal style resolves through its built-in ID and `xfId`; missing declarations fall back to style XF zero, then font zero.
Older packages use the screen-range capture. Both keep the recorded ranges,
150-DPI output, page margins, and SSIM scoring. Per-capture metadata identifies
the mode and metrics. Unspecified column defaults, locale-specific dates, and
chart typography can still differ from Excel.

## Manual CI and generated README

Run the [workflow](../../.github/workflows/visual-fidelity.yml) from **Actions → Benchmarks → Run workflow**, or:

```sh
gh workflow run visual-fidelity.yml --ref main -f branch=main
```

Keep `--ref main`; set `branch` to the repository branch to measure. The optional `samples` input selects explicit samples. A preparation job freezes the source revision, package versions, each published package's npm `gitHead`, and corpus metadata. DOCX, PPTX, and XLSX then evaluate in parallel in measure shards: `measure-shards.mjs` estimates each document's capture time from its reference page count (DOCX 10 s + 2.2 s per page, PPTX 5 s + 1.1 s, XLSX 4 s + 1 s, both channels, fitted on the showcase run) and gives each format as many shards as its total needs at 45 minutes per shard, balancing the longest documents first. The showcase collection keeps one shard per format; the full corpus needs about 24 DOCX, 7 PPTX and 7 XLSX shards. Each shard runs in its own 90-minute job and uploads `visual-fidelity-report-<format>-<shard>`; the final job requires every planned shard and checks that each holds exactly its planned documents. Each browser capture retains its 600-second deadline. Two independent native build jobs feed the DOCX benchmark jobs, with whole documents distributed by reference page count. The DOCX, PPTX, XLSX fidelity and XLSX calculation benchmark jobs are sized the same way by `shards.mjs`: an estimated cost per document (DOCX 10 s + 0.6 s per page, PPTX 6 s + 1.5 s per slide, XLSX fidelity 1 s + 1.5 s per rendered page, XLSX calculation 4 s + 0.005 s per result cell; fitted on the showcase run with margin, and for PPTX and XLSX at least as high as the run's time divided per page or per document, whichever is larger) sets the shard count so that no shard is planned above 60 minutes of its 90-minute job, never fewer than before (four, PPTX one), so the showcase collection keeps its shards. Planning prints each job's shard count and planned minutes per shard in the step summary, each benchmark job ends by printing its wall time next to its planned minutes, and a single document planned above the budget stops the run in planning. Every timed competitor for a document runs sequentially on the same worker; browser capture and compilation run on other workers.

The final job requires every selected format and sample and combines the original comparisons. Public runs publish their generated section in the run summary and artifact. Runs are manual only. Score JSON, generated Markdown and `aggregate.json` are retained for 30 days; per-format reports and optional commit PNGs are transferred as seven-day artifacts.

`private_corpus` uploads `section.md` and `aggregate.json` in `visual-fidelity`. It also publishes numbered commit results for each format in the Actions step summaries and in the `visual-fidelity-numbered` artifact for 30 days. The run summary links to the run attempt. Numbered results omit document names, paths, and sample IDs. A reader with a named public benchmark document can match its values at the same commit to identify it in the private set, revealing nothing about any other private document, and setting `DETAIL` to `'coarse'` in `numbered.mjs` reduces the chance of a match. Private runs refuse `samples` lists and the public `publish_renders` mode, skip the asset cache, and use `private-step.mjs` to keep detailed script output in private logs.

The numbering key needs no setup. By default it is derived from the private-store read credential. To use a dedicated key, run `openssl rand -hex 32 | gh secret set BENCHMARK_NUMBERING_KEY -R openooxml/betteroffice`. A blank dedicated key uses the default. A dedicated key with fewer than 32 characters after trimming whitespace skips numbered results. Changing the credential when it supplies the key, or changing the dedicated secret, reshuffles the numbers. Numbers are stable only while the key and the document set stay the same. Adding a document can shift later ranks in its format. Without either key, the run publishes aggregates only.

To refresh the large-set numbers, dispatch **Benchmarks** with your private `collection` slug.

```sh
gh workflow run visual-fidelity.yml --ref main -f private_corpus=true -f publish_readme=true -f publish_renders=false -f collection=YOUR_COLLECTION
```

The README chart uses the benchmark table from the last [**Deploy**](../../.github/workflows/deploy.yml). Deploy after the README update lands to refresh the chart.

With `publish_readme=true`, the run commits the refreshed README benchmark section and `scripts/office-quality/large-set.json` and `scripts/office-quality/large-set-numbered.json` as `openooxml-bot[bot]`. Set `readme_pr=true` to open a pull request instead. Confirm that the bot app has `Pull requests: write` before using this option. Unchanged results create no commit. Rerun if branch changes conflict with the update.

If README publishing fails, download `aggregate.json` from the run's `visual-fidelity` artifact and `large-set-numbered.json` from the same attempt's `visual-fidelity-numbered` artifact. Use the UTC date from the `prepare` job's "Record the run date" step and the base Actions run URL and attempt number from the run page. From the repository root, render and validate the pair before copying the compact file into place.

```sh
QUALITY_LARGE_SET_SUMMARY=scripts/office-quality/large-set.json \
QUALITY_LARGE_SET_NUMBERED=large-set-numbered.json \
node scripts/office-quality/readme.mjs --as large aggregate.json --date YYYY-MM-DD --run-url RUN_URL --run-attempt ATTEMPT README.md &&
cp large-set-numbered.json scripts/office-quality/large-set-numbered.json
```

Commit `README.md` together with both refreshed JSON files in `scripts/office-quality`.

To regenerate the numbered export for the run recorded in `scripts/office-quality/large-set.json`, dispatch Benchmarks on main with `private_corpus=true` and `renumber_run` set to that run ID, then download `large-set-numbered.json` from the new run's `visual-fidelity-numbered` artifact into the repository root. Run `node scripts/office-quality/readme.mjs --as numbered scripts/office-quality/large-set.json large-set-numbered.json`, then copy the validated file to `scripts/office-quality/large-set-numbered.json` and commit it.

A private run also takes `max_parallel` (default 12): the most benchmark jobs it holds at once, so pull request CI keeps the rest of the plan's concurrent jobs (20 on GitHub's free plan). Planning gives each matrix the run uses one slot, then hands out the rest one at a time to the matrix with the most planned runner-minutes per slot, never more slots than it has jobs, so the longest matrix finishes as early as the cap allows. The step summary prints each matrix's slots, runner-minutes and projected wall time, and the run's projected wall. For the full private collection (419 benchmark-matrix jobs) the projection is about 9.1 hours at 12, 8.1 at 13, 7.5 at 14 and 6.9 at 16; the default of 12 leaves 8 of the free plan's 20 concurrent jobs to pull request CI, and a run dispatched in a quiet window can take more; a value below the number of matrices the plan runs stops the run in planning. Public runs are not bounded.

`report_only` keeps a run's results in its artifacts: the README is not committed, and a dispatch that also asks for `publish_renders` fails before planning. `aggregate.json` holds per-format counts and means only (sample counts, SSIM with scored/total and page agreement per channel, mean render and recalculation times, recalculation and roundtrip counts), with no sample names, URLs or hashes; it is uploaded by every run. It also counts failures per format by area (render, timing, recalc, parse, roundtrip, probe), channel and stage, without their messages. `failures.json` groups the same failures into clusters by reason, largest first, each with its documents. A reason is the failure message with sample names, source hashes, URLs, file paths, other hashes and numbers removed, so the same cause on many documents forms one cluster. `failures.json` names documents, so private runs keep it in the private bucket only.

A private run reads the corpus from the `betteroffice-corpus-private` R2 bucket and keeps document identities, full reports and diagnostics there. Its jobs use the `private-corpus` GitHub environment (main branch only, no deployment records), whose secrets are `PRIVATE_R2_ENDPOINT` (`https://<account>.r2.cloudflarestorage.com`), a bucket-scoped read key pair `PRIVATE_R2_READ_KEY_ID`/`PRIVATE_R2_READ_SECRET` and a bucket-scoped read-write pair `PRIVATE_R2_WRITE_KEY_ID`/`PRIVATE_R2_WRITE_SECRET`. Without them every private step fails before reading anything. A private run measures only main: it checks out the commit the workflow was dispatched from and refuses another `branch`, so the bucket keys only ever reach code already on main. Requests are signed in-repo with AWS Signature Version 4 (`sigv4.mjs`, checked against the AWS test suite), and only requests to that bucket carry a signature. The bucket uses the public corpus layout, with metadata URLs of the form `<PRIVATE_R2_ENDPOINT>/betteroffice-corpus-private/<sample>/<file>`. Jobs hand the plan, per-shard reports, diagnostics and private logs to each other through `private-store.mjs`, which keeps one signed, hash-checked `runs/<run id>/<name>.tar.gz` per artifact name the public run would upload; re-running failed jobs replaces their bundles. The reconciled `report.json` lands at `runs/<run id>/visual-fidelity.tar.gz`.

## Native DOCX and LibreOffice

The DOCX table adds LibreOffice fidelity and a native CLI render-time row. BetterOffice fidelity still measures the browser renderer at 150 DPI. Native timings exercise the Rust rasterizer at 96 DPI; they do not claim that it has the browser renderer's fidelity or feature coverage. PPTX adds the same render-time comparison; XLSX adds LibreOffice SSIM, recalculation accuracy and recalculation time.

Both BetterOffice executables use the same [`native/main.rs`](native/main.rs) host, compiled in release mode (`opt-level=3`, thin LTO), against the frozen current source and the exact source of the published npm version. The host reads the original DOCX, imports it into the engine, loads fonts, lays out the document, constructs the display list, rasterizes page one, PNG-encodes it, and writes the file. All of that work and process startup are timed. No prepared layout, display list, resident engine, Wasm, or browser is supplied to the executable. Unsupported raster operations, skipped images, blank output for a nonblank reference, and invalid output dimensions count as failures.

LibreOffice uses the official prebuilt Linux 26.2.3.2 release, verified against its pinned SHA-256, on Ubuntu 24.04. Its native CLI imports the same DOCX and exports page one directly through [`writer_png_Export`](https://help.libreoffice.org/latest/en-US/text/shared/guide/graphic_export_params.html). Each document has an isolated LibreOffice profile, initialized during the discarded warmup. No resident office server is used. PNG export requests the reference page's physical size at 96 DPI; validation permits the native exporters' one-pixel rounding difference without resampling.

The native DOCX harness builds the layout request from the parsed package in Rust. The parser carries some integer OOXML values (note ids, note numbering starts, chapter styles) as floats, which the request types as integers, so the harness writes every whole number in the request as an integer, as a JavaScript host's `JSON.stringify` does. The engine measures note heights itself (the request names the resident body). When its note layout does not converge, the harness renders and times that layout, as the product shows it, and reports `notes_converged: false`; the timing job counts such documents and the published DOCX line states how many of the timed documents they are.

The driver discards one warmup per engine/document, then starts five fresh processes per engine, rotating execution order. Timings include process startup and file I/O; validation, scoring, installation, and builds are outside the timer. OS file caches remain warm. The row is an arithmetic mean of per-document means, using only documents that complete every trial in all three engines. Per-engine timing coverage and the common subset are recorded in the report artifacts. A failed trial removes that document from all three aggregate means; it never becomes a zero or a partial average. There are no speedup thresholds or cached timing results. Hosted-runner timing varies, so compare columns within the same run rather than treating small changes between runs as regressions.

Private corpus runs measure time in a separate `timing` job instead, because the benchmark shards run many documents at once. Each format with documents gets one runner, which times a seeded sample of at most 200 documents (XLSX: workbooks with an Excel calculation reference) one after another. The sample is the 200 lowest SHA-256 ranks of the seed, format and sample id, so it does not depend on corpus order. There are three rounds over the whole sample; within each round every document gets one warmup and one timed fresh process per engine, with the engine order rotated per document and round. A document counts only when every engine succeeds in every round. The private run's `section.md` uses the timing job's arithmetic mean of per-document means and omits the time rows when no timing report exists. The README writer takes DOCX and PPTX `Render time (avg)` and XLSX `Recalc time (avg)` from `timing.channels[engine].mean_ms` in `aggregate.json` when the format has a timing report. Otherwise, render time uses `render_ms[engine]` and recalculation time uses `recalc[engine].mean_ms`. If the aggregate has no XLSX recalculation results, the writer carries forward the recalculation summary from the checked-out `scripts/office-quality/large-set.json`. `aggregate.json` adds the medians of per-document medians, the per-round means with their relative spread, and the geometric mean of each BetterOffice build's per-document ratio to LibreOffice with a seeded 95% bootstrap interval. The reconciler refuses a timing report whose sample, rounds, builds, plan or LibreOffice release differ from the run's.

The current source's bundled fonts are frozen once and shared by both native builds and LibreOffice. Linux workers use a Fontconfig configuration restricted to that bundle, including its Word-family aliases. Build metadata records source/binary/host hashes, Rust version and optimization settings; reports record fonts, LibreOffice build, runner image, architecture, and comparison-library versions. Local macOS LibreOffice uses system font discovery and reports that distinction.

LibreOffice fidelity separately exports the entire document to PDF, rasterizes every page with the pinned pypdfium2 (PDFium) version at 150 DPI on white, and uses the same Word references, grayscale SSIM, page penalties, and at-most-one-pixel edge adjustment as the existing DOCX comparison. It does not replace the Office references. Sources and references are hash-verified. Scoring omits redundant HTML-gallery PNGs and logs page progress; individual LibreOffice renders remain in artifacts. All selected documents are attempted on every run. Failures stay visible in coverage and diagnostics.

After timing, DOCX benchmarks with the commit probe built using `--lines` align text bands from 150 DPI native renders with the Word reference. The numbered artifact records the first page with evidence that body text moved across a page boundary, along with category, script, and offset buckets. The workflow summary shows document counts, and the probe's temporary pages and line positions are deleted after comparison.

Browser captures load fonts per channel: the published channel uses the font package of the published release. The plan records, per format, the `@betteroffice/fonts` release published from the same release commit (npm `gitHead`) as the published format package, and the `@betteroffice/fonts-cjk` release from the commit of that fonts release (else the one published most recently before it), which is the CJK package its CDN provider points at; the plan records both choices and their basis. The measure job unpacks both, checks each unpacked tarball, and the format packages, against the registry's `dist.integrity`, and serves their assets from the capture server; the published channel takes the provider and manifest of that fonts release, passes it the local asset roots, and fetches no font remotely. The commit channel uses this checkout's font packages. Planning prints the fonts release in the step summary and fails if a published font package cannot be resolved. DOCX captures record, until the last page is drawn, each face their provider offers and loads, base Latin included where the release ships it. Only completed captures are measured: a capture that timed out or errored is never scored, so its fonts are counted as not measured, by timed out and errored, in the arm line and the aggregate. In a completed capture, a face in the provider's advertised set that does not load (an error, an HTTP status or a refused request) fails the measure job after the report is written, as does a completed capture that recorded no font loads, or an arm with no completed capture (nothing was measured); a family the pack does not carry falls back without a failure, and a load that cannot be named from the advertised set is counted as unattributed. The generated section names each channel's font source only. The measure job's log line and `aggregate.json` carry each channel's count of failed faces among those the documents requested, by reason. Face loads are counted for DOCX captures only. The reconciler fails the run when any channel that ran for a format (published, commit or LibreOffice) scored none of that format's documents, naming the format, channel and failed stages, so an empty column never publishes. The step summary starts with the scored and total counts per format and channel, written even when the run fails, so a partial loss is visible before the tables. The reconciler requires every planned shard and document, matching plan hashes, builds, font bundles, versions, and measurement settings before updating the README or R2. Download `docx-benchmark-diagnostics-*` for per-trial durations, commands, logs, first-page native PNGs, and full LibreOffice renders. These artifacts expire after seven days. `docx-native-*` contains the executable builds and font bundle. Artifacts are never committed.

To run a local shard after preparing `plan.json` and checking out its published `gitHead`:

```sh
bun scripts/office-quality/native-fonts.ts .source/native-fonts
node scripts/office-quality/build-native.mjs . .source/native/commit
node scripts/office-quality/build-native.mjs /path/to/published-checkout .source/native/published
QUALITY_PLAN=.source/office-quality/plan/plan.json QUALITY_SHARD=0 \
  QUALITY_OUTPUT=.source/docx-benchmark node scripts/office-quality/docx-benchmark.mjs
QUALITY_OUTPUT=.source/docx-benchmark QUALITY_NATIVE=.source/native \
  QUALITY_FONTS=.source/native-fonts/manifest.json \
  python3 scripts/office-quality/docx_benchmark.py
```

Set `SOFFICE` to the native LibreOffice executable when it is not available as `libreoffice`. Use a fresh output directory for each run. `docxShards(plan)` in `docx-benchmark.mjs` lists the complete shard assignment; small explicit selections create fewer workers automatically.

## Published renders and the viewer

With `publish_renders` left on, the final job uploads the reconciled `commit` channel to the
`betteroffice-fidelity` R2 bucket, keyed by the measured commit:

```text
renders/<sha>/<sample>/page_0001.png
renders/<sha>/report.json
renders/latest.json
```

Uploads use Bun’s S3 client with the existing `CLOUDFLARE_ACCOUNT_ID` and
`CLOUDFLARE_API_TOKEN` secrets. The publisher verifies the account or user token,
then derives its S3 credentials as [documented by Cloudflare](https://developers.cloudflare.com/r2/api/tokens/#get-s3-api-credentials-from-an-api-token).
Bucket-scoped Object Read & Write access to `betteroffice-fidelity` is sufficient.

`latest.json` names the current SHA, its report key, and the published page count per sample. It is
written last, so it never points at an incomplete upload. Every published SHA is kept.

Missing format reports or incomplete render artifacts prevent publication. An R2 upload failure
also stops the final job before the README update. The [public render viewer](https://benchmarks.betteroffice.dev/compare)
shows those renders next to the public Office references using a swipe divider or a difference blend.

### Large-set page images

Private runs can publish paired BetterOffice and Office PNGs when `publish_large_images=true`
and the repository variable `BENCHMARK_LARGE_IMAGES` is `true`. The checked-in
`large-images-scope.json` defaults to `none`. Use `all` or `allow-list` to opt in,
and list stable tokens by format for an allow-list. Set `max_width_px` to a positive integer
to cap image width or leave it `null` for the original width. A redeploy applies scope
withdrawals to the current manifest. The benchmarks site serves images for the commit,
run ID, and attempt in the deployed manifest. Each upload uses keys under
`large/<sha>/<run-id>-<attempt>/`. Reruns must complete all measurement shards in the
same attempt before attaching their images to the manifest.

Set an object lifecycle rule in the `betteroffice-fidelity` R2 bucket to expire objects
under `large/` after N days. Allow enough time for the next private run and site deploy
(for example, 30 days). The action never deletes objects. Each full attempt can add about 15 GB.

## Office references

Requires macOS and desktop Word, PowerPoint, or Excel. Office exports a PDF, which is kept as `reference.pdf` and is the source of truth: the PNGs are rasterized from it with pypdfium2 at 150 DPI, each page sized to its points × DPI / 72 rounded up (with a 0.001 px tolerance), so references can be rebuilt reproducibly from the stored PDFs. Run exports serially into fresh directories:

```sh
.source/office-quality/venv/bin/python scripts/office-quality/reference.py \
  /path/to/example.docx --out .source/office-quality/example/office
```

The extension selects the app. Output includes `reference.pdf`, numbered PNGs at 150 DPI, and `result.json` with source hashes, Office/macOS versions, font names, UTC timestamps, and export status. The timeout defaults to 120 seconds; override it with `--timeout`.

For XLSX comparisons, add `--xlsx-profile /path/to/profile.json`. The profile specifies `scale_percent`, `margin_pt`, and `pages` with zero-based `sheet` indices and A1 `range` values. Each range must fit one page. The demo's nine-page profile is stored in its metadata under `reference.capture_profile`. This measures worksheet range rendering, not automatic print pagination. The print API ignores frozen panes; the screen-range fallback rejects them. Print settings apply only to the temporary workbook, leaving source bytes unchanged.

Set `BO_XLSX_PAGINATE=1` for `run.mjs` to capture physical pages from each XLSX sample's first visible sheet.
The native companion writes 150 DPI `page_####.png` files and `result.json` in each sample's `commit-paginated` directory.

## macOS permissions

Verified with Office 16.112.3 on macOS 26.2.

- In **System Settings → Privacy & Security → Automation**, allow the app running the command to control Word, PowerPoint, or Excel.
- Allow Office-container access if prompted. The exporter stages both input and PDF inside `~/Library/Containers/<Office bundle>/Data/Documents/BetterOfficeBenchmark/`. This avoided Word's repeated per-file grants without changing Full Disk Access. Successful staging directories are removed; failed exports retain them for inspection.
- Complete Office's first-run screens before exporting. PowerPoint's welcome screen can cause errors `-9074` or `-2710`. Check for open dialogs after a timeout.

The scripts use local PDF export. For manual Word exports, choose **Best for printing** or **Print → Save as PDF** to keep processing local.

## Compare local captures

Capture BetterOffice using the [DOCX instructions](../docx-quality/README.md). For PPTX/XLSX/VSDX, set `QUALITY_FORMAT=pptx`, `xlsx`, or `vsdx` on the shared server and use the matching `?format=` in the capture URL. Document bytes stay local; external browser requests are limited to pinned font files.

Add `&pptxWorker=arial`, `bundled` or `none` to a PPTX capture URL to render through the default editor's command worker instead of an in-thread presentation, with the app supplying four Arial faces, every bundled face, or none; the worker loads default fonts for the other families as the editor does (`&defaultFonts=0` turns that off). Use it to measure changes to editor font loading.

`reference.py` exports no Visio references and the benchmark run covers DOCX, PPTX, and XLSX only, so captured VSDX pages have no baseline to score against. `apps/demo/public/betteroffice-demo.vsdx` is a committed diagram to capture. Pages composite onto white because Visio pages carry no painted background.

DOCX references record each PDF page's physical and raster bounds. The capture profile permits a one-pixel canvas extent difference on each axis, adding white space or clipping at the right/bottom edge without moving or resampling rendered content. Pages with larger differences and extra renderer pages retain their native bounds. Captures record the original and output dimensions for each page.

For DOCX and XLSX, load the reference profile before running the capture command. Collection runs do this automatically:

```sh
export QUALITY_CAPTURE_CONFIG="$(jq -c '.capture_profile // null' .source/office-quality/example/office/result.json)"
```

```sh
.source/office-quality/venv/bin/python scripts/office-quality/compare.py \
  .source/office-quality/example/office .source/office-quality/example/betteroffice \
  --out .source/office-quality/example/diff
open .source/office-quality/example/diff/index.html
```

Inputs may be PDFs or directories of `page_0001.png`, etc. The comparator checks available source hashes, render status, page counts, and DPI, then writes `score.json` and an HTML image diff. For differences of up to one pixel per axis, the comparator pads or crops the rendered page at the right or bottom edge. Larger differences score zero and the gallery shows the two pages at their original sizes. For local comparisons, `--resize` explicitly resamples pages to match the reference dimensions.

## Public corpus

The `betteroffice-corpus` R2 bucket is served at **https://corpus.betteroffice.dev**. Each sample has its own folder:

```text
<sample>/
  source.<format>
  metadata.json
  reference/page_0001.png
  reference/page_0002.png
  ...
```

Browse the [corpus index](https://corpus.betteroffice.dev/) for current samples, source downloads, Office references, provenance, and third-party notices. Collection manifests record the exact sample IDs selected for each benchmark.

`bo-corpus-2` uses Arial throughout, resolved by the renderer to the registry's metric-compatible Liberation Sans. Its Word reference was regenerated from that converted source; the pair uses different font files, and the metadata records the font normalization and previous reference.

Collection manifests live at `collections/<id>.json` with `schema_version: 1`, the collection `id`, and a `samples` array of folder names. Sample metadata links the source and PNGs and records capture provenance, hashes, comparisons, and licensing. Public sample files, references, and license notices live in the bucket; original private inputs stay local. Publishing additional authorized samples requires authenticated Wrangler:

```sh
bunx wrangler r2 object put betteroffice-corpus/<key> --file <local-file> --remote
```

## Spreadsheet calculations

The 2026-12-07 large-set recalculation accuracy measurement cleared formula caches in the 667-workbook cohort and compared the recalculated results with Excel's saved values. It matched numbers to 15 significant digits and required exact matches for text, booleans, and errors. Volatile and nondeterministic cells were set apart, and the cohort and exclusions were reported as aggregate counts. Runs with Excel calculation references score against those references.

The sequential timing job ran a seeded sample of 200 workbooks from that cohort on one machine. The mean times cover the 199 workbooks timed by both engines in all three rounds. Each round had one warm-up and one measured pass per workbook and engine, with engine order rotated. Wall time includes process startup, XLSX import, recalculation, and XLSX export.

The README rows show accuracy percentages and average times. The summary in `large-set.json` records its own source commit in `formats.xlsx.recalc.source_commit` and its measurement date in `formats.xlsx.recalc.measured`. The measurement and its source commit can predate the benchmark run and its commit until recalculation is measured again.

XLSX calculation accuracy compares independently recomputed formula results against Microsoft Excel references. The corpus references are captured on macOS with `xlsx_calc_reference.py`: formula caches and declared array-result caches are cleared, automatic calculation is enabled, and two full dependency rebuilds must produce identical values. Volatile, external-data, and macro-bearing inputs require a separate controlled oracle and are rejected by this capture tool. Original corpus workbooks remain unchanged. References record the source and prepared-input hashes, Excel version, worksheet identities, and result cells; empty reference outputs are recorded but excluded from scoring.

The [Sheetpedia calculation manifest](https://corpus.betteroffice.dev/datasets/sheetpedia/calculation.json) records the published Excel reference coverage.

The corpus stores the exact cache-cleared XLSX that Excel evaluated, with its hash in the reference record. CI verifies its package contents against the original workbook with formula caches cleared, so ZIP compression differences between platforms cannot change the input identity.

The benchmark gives the same prepared XLSX to the compiled BetterOffice published and commit versions and LibreOffice Calc. The numeric comparison accepts an absolute difference of at most the larger of `1e-9` and `1e-12 × max(|expected|, |actual|)`. Text, booleans, and Excel error codes must match exactly by type and value. Accuracy is the fraction of reference result cells that match, including declared array outputs. Missing results and failed workbook calculations count as incorrect; unsupported formulas cannot earn credit from imported caches. Per-workbook results and up to 100 mismatches per channel are retained in the artifacts. Reference coverage, workbooks without formulas, and workbooks without calculation references are reported separately in `xlsx_benchmark.reference_coverage`.

The recalculation shards time the complete native CLI operation from process startup through XLSX import, recalculation, and export. Both BetterOffice builds use the same harness, compiler, and release profile. Each workbook runs once for warmup and five times for measurement, rotating engine order. The shard timing means cover the same workbooks for which every engine matches every reference result on every trial. The run report's XLSX table note gives the number of workbooks and formula results, the workbooks each engine matches completely, and the workbooks left out for lack of an Excel calculation reference. Raw timings and accuracy remain available for other workbooks; they do not contribute to that speed comparison. Budgeted shards balance the workload by reference result count and run alongside rendering.

## LibreOffice presentations

PPTX has its own budgeted benchmark shards and two native build jobs. It renders the same frozen corpus files to PDF using `impress_pdf_Export`, rasterizes at 150 DPI, and uses the existing PowerPoint references, SSIM calculation, and slide-count penalties. It shares DOCX’s pinned LibreOffice release and font bundle. The existing one-pixel edge correction handles PDF raster rounding without resampling or image alignment. Failures and scored coverage are retained. Native render timing compares the published and current Rust crates against the prebuilt LibreOffice CLI, using the same warmup, five fresh processes, rotation, 96-DPI PNG validation, and common successful subset as DOCX. The BetterOffice host imports the original presentation, registers the frozen font bundle and aliases, renders slide one, and writes its PNG; LibreOffice uses [`impress_png_Export`](https://help.libreoffice.org/latest/en-US/text/shared/guide/graphic_export_params.html). The table shows exact slide counts and absolute slide-count error (as DOCX does for pages), SSIM, scored coverage, and render time. The reconciler requires this worker’s report before publishing the combined tables.


## LibreOffice spreadsheet fidelity

Budgeted independent workers (at least four) render every selected XLSX, including workbooks without formula references. They use the same frozen source, Excel PNG references, bundled fonts, pinned LibreOffice build, and 150-DPI grayscale SSIM as the other format comparisons. The XLSX table shows LibreOffice SSIM and scored/total alongside recalculation accuracy and time. Per-cell mismatches and reference coverage remain in the JSON artifacts.

Each recorded range is exported separately through `calc_pdf_Export`. A temporary copy selects its worksheet, hides the others, and applies the reference's print area, fixed scale, landscape paper size, margins, gridlines, and empty headers/footers and print titles. Source cells, formulas, and cached values are retained. LibreOffice may recalculate on import. [Print ranges](https://help.libreoffice.org/latest/en-GB/text/scalc/guide/printranges.html) constrain the export; whole-sheet export and fit-to-page scaling are disabled. Recorded Letter, Legal, A3 and A4 paper dimensions are supported; an unknown size fails explicitly.

Capture requires exactly one PDF page per recorded range at the recorded physical dimensions and checks the reference PNG against the profile. The rendered PNG must match the reference after at most one pixel of right/bottom edge adjustment per axis. A failed capture reduces scored/total. Successful captures use the shared SSIM comparator.

The final reconciler requires every XLSX render shard, including explicit failures, and matching plan, source, font and LibreOffice identities. It rejects a different LibreOffice build between fidelity and recalculation. `xlsx-fidelity-diagnostics-*` retains the prepared range workbooks, PDF exports, PNGs, logs and source/prepared hashes for seven days. No generated assets are committed.

## Parse success and edit/save preservation

The benchmark compares the published and current Rust facades with the pinned LibreOffice release for DOCX, PPTX and XLSX. Every selected corpus original is attempted, independently of its render or calculation result. Parse success is the percentage for which the normal native `open` API succeeds or LibreOffice loads the file as the correct document type. It does not establish complete feature support or rendering fidelity. A later edit, save, reopen or preservation failure cannot erase that parse success.

Preservation diagnostics are not displayed as a `Lossless roundtrip` percentage in the README. One deterministic probe is chosen from the original package and given unchanged to all three engines: append a marker to an unambiguous single-run paragraph/text box for DOCX/PPTX, or change the first finite numeric literal to zero (one if already zero) for XLSX. The original stays unchanged. Each engine must perform the edit, save, reopen its output and verify the new value. Files without an eligible probe, errors and timeouts remain non-passes in the raw full-corpus totals, with their reasons recorded. A no-op save cannot pass.

An independent ZIP/XML checker then compares the original with the saved package. Part names must match exactly; every part outside the edited XML part must retain identical uncompressed bytes, including unknown XML, relationships, custom parts and embedded files. The edited part must match the original XML tree with only the selected text/value replaced. Its other elements, attributes, namespace bindings, comments and text remain significant. Attribute ordering, XML declaration spelling, escaping and empty-element spelling in that one part do not affect the result. ZIP entry order, compression and timestamps are excluded.

This is a strict preservation probe, not a verdict that every non-pass lost user content: even benign serialization changes outside the edit, updated metadata, or dependent formula-cache recalculation fail it. No part, formula cache, extension or subtree is broadly exempted. One passing edit also does not prove all edits are lossless. The per-file artifacts distinguish parse/edit/save/reopen failures from added, removed or changed parts and an edited-part mismatch.

LibreOffice uses the bundled Python/UNO runtime from the same pinned Linux installation as the other comparisons. Each file gets its own headless process, profile and private UNO pipe. It loads the original with macros and external updates disabled, performs the same edit through Writer/Impress/Calc APIs, and saves with the [OOXML export filter](https://help.libreoffice.org/latest/en-US/text/shared/guide/convertfilters.html) before reopening. Runtime setup is checked before measuring any files. The original is never pre-edited on LibreOffice’s behalf.

The README shows only parse success from these probes. Preservation counts, exact edit footprints, source/output hashes and diagnostics stay in `roundtrip_benchmark` and per-sample `roundtrip`/`roundtrip_probe` report fields. SSIM, recalculation accuracy and timing comparisons continue separately.

Two native builds per selected format feed batches of at most 16 files, with four files processed concurrently per worker. Each file runs all three channels sequentially in fresh processes with independent 180-second limits. Probe selection and each preservation check run in separate processes with 30-second limits. Even if every engine and helper reaches its limit, one batch spends at most 44 minutes on those subprocesses, leaving room for installation, downloads and artifacts within the 90-minute job. The batches are split evenly across two identical matrix jobs, `roundtrip-a` and `roundtrip-b`, because one workflow matrix holds at most 256 jobs; together they cover the largest allowed plan, and `roundtrip-b` is skipped when a plan needs only one batch. Timeout cleanup kills the process group, including LibreOffice children; already recorded parse successes survive a later timeout. These probes do not contribute to timing metrics. The reconciler requires every planned shard and file, all three channels, matching source/build/checker/LibreOffice identities and explicit preservation evidence before publication. `roundtrip-diagnostics-*` retains saved documents, probe definitions and process logs for seven days. Runs remain manual.

Compile-check a host without executing measurements:

```sh
node scripts/office-quality/build-roundtrip.mjs docx /path/to/source .source/roundtrip-check --check
```
