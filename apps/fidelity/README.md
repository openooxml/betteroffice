# Benchmarks site

The benchmarks site shows the [large-set results](../../scripts/office-quality/README.md)
and charts SDK call latency from the latest green [end-to-end](../../e2e/README.md) run on `main`.

```sh
bun run dev:fidelity
```

Styling is Tailwind CSS v4, as in `apps/web`: the shared palette and page frame live in
`shared/site-tokens.css`, `src/styles.css` maps them onto the chart styles, and `bun run build`
compiles it into `dist/` next to the bundled scripts.

- `/` shows large-set aggregates and end-to-end timings. A same-origin `?e2e=` override
  can point to a directory of `docx.json`, `pptx.json` and `xlsx.json` timing files.
- `/large` lists numbered documents with their scores and any scoped page comparisons
  present in the deployed manifest.
- `/compare` is the viewer for the benchmark action's public mode. It pairs public corpus
  references with published renders under `renders/` in R2. `?doc=` and `?page=` open a
  document directly. Use a same-origin `?report=` override or open `report.json` in the file picker.

The old `fidelity` host redirects permanently to this site; its root lands on `/compare`.
