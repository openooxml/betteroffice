# Editor end-to-end tests and corpus integration scenarios

This suite has two layers. Chromium drives the production DOCX, XLSX, and PPTX
React editors through the browser-capable desktop app. Bun and Python run a
larger set of engine integration scenarios against pinned corpus documents.

## Browser tests

```bash
bun install --frozen-lockfile
bunx playwright install chromium
bun run test:e2e:browser
```

The command builds the production packages and app, starts a local preview
server, and runs headless Chromium. Each format opens a committed demo document,
edits using browser input, verifies undo and redo, downloads the saved document,
reopens it, and checks that attempting to open a corrupt document preserves the
current editor. The tests inspect the saved OOXML as well as the editor state.
They use bundled fonts and reject external HTTP requests. No deployed service,
credentials, or desktop window is required.

Playwright manages server startup and shutdown. Tests run with one worker and no
retries. Failure screenshots, traces, reports, and saved files go under
`.source/e2e/browser` (`BETTEROFFICE_BROWSER_OUTPUT` overrides). After a build,
`bunx playwright test --config e2e/browser/playwright.config.ts` reruns
just the browser tests.

A few docx tests drive the editor through a browser harness that only a
`DOCX_PEERLESS_HARNESS=1` build of `@betteroffice/docx-react` and the desktop
app exposes. They are tagged `@harness` and skip unless the variable is set;
with it set, a preview built without it fails them at once. Build both and run
them with the variable set each time:
`DOCX_PEERLESS_HARNESS=1 bun run --filter @betteroffice/docx-react build`,
`DOCX_PEERLESS_HARNESS=1 bun run --filter @betteroffice/desktop build`, then
`DOCX_PEERLESS_HARNESS=1 bunx playwright test --config e2e/browser/playwright.config.ts --grep @harness`.
CI runs them in the third browser shard.

### Network profile

The network profile test opens the same DOCX twice in the desktop app served by
`vite preview` from `apps/desktop`. The cold open starts in a fresh browser context.
The warm open uses a new page in that context, sharing its HTTP cache and loading
modules in a fresh page. The test logs a summary for each open and attaches both
profiles as `network-profile.json`, including wire bytes by category, cache hits,
revalidations answered without a body (HTTP 304), opaque and unknown requests,
duplicate transfers, shared runtimes, and uncompressed assets.

By default the test records both profiles and only checks that both editors open.
Set `BETTEROFFICE_PERF_CONTRACT=1` to require that the warm open reuses at least
one cached response, from the cache or revalidated without a body. Both wire byte
totals are reported for reference. The contract also fails on duplicate transfers
or shared runtimes loaded through multiple URLs within a single page or worker,
large uncompressed assets, a full Resource Timing buffer, or a worker timeline
that could not be read. Under `vite preview` the contract currently fails: the
WebAssembly is served uncompressed.

Worker timelines are snapshots taken after the page timeline settles. Requests
from workers that have already ended and worker requests that start after the
snapshot are missing. A worker read that times out or fails sets
`workersIncomplete` in the profile.

Run the reducer unit tests with `bun test e2e/network-profile.test.ts`.

`e2e/browser/baseline.json` defines the merge gate. Its eight named ids cover
the core loop (open, edit, save, reload) for DOCX, XLSX and PPTX and PNG export
for all four formats. The native-pixel fidelity checks stay in the
`render-parity` job. To run just the manifest and verify every id passed, run
both commands below.

```bash
BETTEROFFICE_BROWSER_BASELINE=1 bunx playwright test --config e2e/browser/playwright.config.ts
bun e2e/browser/baseline.ts
```

`baseline.ts` reads the Playwright JSON report and exits non-zero when a
manifest id has no passing test, so a renamed or deleted test fails the gate.
CI runs the manifest in the first browser shard after that shard's own tests.
The other sharded browser tests form the regression tier.

CI splits both browser configs into shards by measured time per file
(`e2e/browser/shard-weights.json`), set with `BETTEROFFICE_BROWSER_SHARD=1/3`.
After the suite changes a lot, refresh the weights from a CI run's
`report.json` and `plugin-host-report.json` files:
`bun scripts/browser-shard-weights.ts <reports>...`.

This covers browser editing and persistence for all three formats. Browser
collaboration transport/reconnect, additional browsers, and visual fidelity
across the full corpus remain separate coverage areas. The existing
[visual-quality tooling](../scripts/office-quality/README.md) covers rendering comparisons.

## Corpus scenarios

```bash
uv tool install maturin==1.14.1
bun e2e/python-env.ts
bun run test:e2e
bun run test:e2e:harness
bun run typecheck:e2e
```

The Python bootstrap uses Python 3.13 and locked release builds of all three
bindings. The source fingerprint prevents a venv built from a different checkout
from silently satisfying cross-SDK tests. `BETTEROFFICE_E2E_VENV` overrides the
default `~/.cache/betteroffice/e2e-venv`.

There are 37 scenario definitions, each run against three pinned documents of its
format (111 cases, including 18 Python cases). `corpus.ts` records the document
identity, byte count, and SHA256; the asset cache verifies downloaded and cached
bytes. Set `QUALITY_ASSET_CACHE` to override `~/.cache/betteroffice/e2e-assets`.
The first run needs network access to fetch the samples.

The corpus suite exercises editing, formulas, formatting, tables, pagination,
slides, proposals, save/reopen, multi-replica updates, and cross-SDK behavior.
Its `web` actor names mean the WASM SDK running in Bun. Updates are exchanged
in-process; these scenarios do not exercise browser events or a relay. XLSX
`incremental-commits` measures repeated engine commits of string prefixes; the
browser test separately exercises draft typing and commit. DOCX native/WASM
layout parity compares page dimensions and fragment placement from the same
WASM-measured kernel; it does not claim independent native text measurement.

Missing Python bindings fail the standard run and CI. For exploratory local
runs only, `BETTEROFFICE_E2E_ALLOW_SKIP=1 bun run test:e2e` explicitly permits
reported skips. Such a run cannot record or compare baselines. Ordinary
`bun run test` skips the expensive corpus cases and runs the harness tests.

## Results and optional local comparisons

```bash
BETTEROFFICE_E2E_OUTPUT=/tmp/current-e2e bun run test:e2e
bun run test:e2e:record
bun run test:e2e:compare
bun e2e/report.ts /tmp/current-e2e
bun e2e/report.ts /tmp/current-e2e --json
bun e2e/report.ts --diff /tmp/before-e2e /tmp/current-e2e
```

Baselines live in ignored `.source/e2e/baseline`; set
`BETTEROFFICE_E2E_BASELINE` to choose another directory. They are local machine
measurements, not portable benchmark fixtures. Record promotion happens only
after all formats and all required scenarios succeed. Failed, skipped, filtered,
interrupted, or incomplete runs cannot replace the baseline. Partial failure
artifacts still include the expected scenario inventory and failure reasons.

Schema version 3 records the format, commit, dirty-worktree flag, timestamp, machine/runtime metadata,
pinned sample hash, case status, raw operation sequence, actor, stage timings,
and summaries. Failed operations retain their duration and error. Reports and
comparisons reject missing/empty files, unsupported schemas, duplicate cases,
invalid timings, and summaries inconsistent with their raw operations.

Comparison requires identical machine/runtime metadata, sample hashes, scenario
and participant inventories, actor/operation groups, operation counts, and error
counts. It compares each actor separately. A median regression must exceed 25%
and 10 ms (2 ms for operations with at least five observations); p95 is also
checked for groups with at least 20 observations. Stage means use only operations
that actually reported that stage.

These are diagnostic comparisons of scenario observations. Repeated operations
may have different document state or cold/warm behavior; they are not independent
benchmark trials. Run on a quiet machine and inspect raw timings. CI collects
profiles and gates correctness, including browser tests; it does not compare
Apple laptop baselines to Linux runners or claim a reliable performance gate.
A strict performance gate needs repeated base/PR runs on a controlled runner.

## CI

`.github/workflows/e2e.yml` runs independent jobs on every PR:

- **Corpus scenarios** checks the harness, builds Python and WASM, executes all
  111 required cases, and uploads results, including partial failures.
- **Browser editors (1/2)** and **(2/2)** each install Chromium with its Linux
  dependencies, build the production app, start the local servers, run their
  Playwright shard of both browser suites, and upload the report and failure traces.

The jobs fail on test failures, have a 40-minute deadline, and cancel superseded
runs. Repository branch protection must require their check names if they are to
block merges; workflow code does not change that repository setting.

On pushes to `main`, a green run also publishes the three corpus result files to
the `betteroffice-fidelity` R2 bucket as `e2e/<sha>/<format>.json`, then points
`e2e/latest.json` at them unless it already names a newer run. The benchmarks site in
[`apps/fidelity`](../apps/fidelity) charts the latest one.
`publish.ts` refuses partial, failed, skipped or dirty runs, and a failed upload does
not fail the workflow.
