import { expect, test } from "bun:test";
import { parseLargeSet } from "../../../shared/large-set.ts";
import { GET } from "../app/api/charts/benchmarks-large.svg/route.ts";
import { largeSetFidelity } from "./fidelity.ts";

const commit = "abcd1234".repeat(5);
const runUrl = "https://github.com/openooxml/betteroffice/actions/runs/12345";
const request = new Request("https://betteroffice.dev/api/charts/benchmarks-large.svg?theme=dark");
const score = (ssim, scored, total, exact_pages, page_error) =>
  ({ ssim, scored, total, exact_pages, paged: total, page_error });
const engine = (commit, libreoffice, published) => ({ commit, libreoffice, published });
const formats = {
  docx: {
    samples: 30,
    corpus: { documents: 30, pages: 79 },
    libreoffice_version: "26.2.3",
    fidelity: engine(score(0.9123, 26, 30, 21, 12), score(0.7123, 24, 30, 17, 26), score(0.5, 23, 30, 10, 40)),
    timing: { channels: engine({ mean_ms: 163 }, { mean_ms: 417 }, { mean_ms: 548 }) },
  },
  pptx: {
    samples: 16,
    libreoffice_version: "26.2.3",
    fidelity: engine(score(0.8, 15, 16, 15, 1), score(null, 0, 16, 0, 0), score(0.64, 16, 16, 14, 2)),
  },
  xlsx: {
    samples: 47,
    libreoffice_version: "26.2.3",
    fidelity: engine(score(0.8321, 44, 47, 44, 0), score(0.5321, 42, 47, 42, 0), score(0.6, 43, 47, 43, 0)),
    timing: { channels: engine({ mean_ms: 39 }, { mean_ms: 281 }, { mean_ms: 999 }) },
    recalc: engine({ correct: 31, total: 32 }, { correct: 18, total: 32 }, { correct: 25, total: 32 }),
  },
};
const fixture = { schema_version: 1, commit, source_sha: null, run_kind: "private", run_url: runUrl, run_attempt: "2", run_date: "2026-03-04", formats };
const summary = (value = fixture) => JSON.stringify(parseLargeSet(value));

function requestLargeSet(value) {
  const saved = process.env.BETTEROFFICE_LARGE_SET;
  process.env.BETTEROFFICE_LARGE_SET = value;
  try {
    return GET(request);
  } finally {
    if (saved === undefined) delete process.env.BETTEROFFICE_LARGE_SET;
    else process.env.BETTEROFFICE_LARGE_SET = saved;
  }
}

test("draws the measured commit and LibreOffice aggregates with their caption and run attempt", async () => {
  const response = requestLargeSet(summary());
  expect(response.status).toBe(200);
  expect(response.headers.get("content-type")).toContain("image/svg+xml");
  const svg = await response.text();
  for (const [row, ours, theirs] of [
    ["docx:SSIM", "0.9123", "0.7123"],
    ["docx:Exact page counts", "21/30", "17/30"],
    ["docx:Absolute page error", "12", "26"],
    ["docx:Render time (avg)", "163 ms", "417 ms"],
    ["pptx:SSIM", "0.8000", "—"],
    ["xlsx:SSIM", "0.8321", "0.5321"],
    ["xlsx:Recalc accuracy", "96.88%", "56.25%"],
    ["xlsx:Recalc time (avg)", "39 ms", "281 ms"],
  ]) {
    const start = svg.indexOf(`data-row="${row}"`);
    const group = svg.slice(start, svg.indexOf("</g>", start));
    expect(group).toContain(`>${ours}<`);
    expect(group).toContain(`>${theirs}<`);
    expect(group.match(/<rect /g)).toHaveLength(theirs === "—" ? 3 : 4);
    if (/error|time/.test(row)) expect(group).toContain('<tspan fill="#8c8c8c">↓</tspan>');
  }
  expect(svg).not.toContain("Scored/total");
  expect(svg).toContain('Large set: DOCX 30, PPTX 16, XLSX 47 documents · commit abcd1234 · <a');
  expect(svg).toContain(`href="${runUrl}/attempts/2" text-decoration="underline">run 12345</a>`);
  expect(largeSetFidelity(summary()).runDate).toBe("2026-03-04");
});

test("captions all three formats and accepts an optional run link and attempt", async () => {
  const withoutAttempt = { ...fixture, run_attempt: undefined };
  const response = requestLargeSet(summary(withoutAttempt));
  const svg = await response.text();
  expect(svg).toContain("Large set: DOCX 30, PPTX 16, XLSX 47 documents · commit abcd1234");
  expect(svg).toContain(`href="${runUrl}"`);
  expect(largeSetFidelity(summary({ ...withoutAttempt, run_url: undefined })).runUrl).toBeNull();
});

test("rejects empty, malformed and invalid serialized summaries and serves an empty 404", () => {
  const valid = JSON.parse(summary());
  const [docx, ...others] = valid.formats;
  for (const value of [
    "",
    "{",
    JSON.stringify({ ...valid, runDate: undefined }),
    JSON.stringify({ ...valid, formats: [{ ...docx, samples: "30" }, ...others] }),
    JSON.stringify({ ...valid, formats: [{ ...docx, meanMs: { commit: {} } }, ...others] }),
    JSON.stringify({ ...valid, runId: 12345 }),
  ]) {
    expect(largeSetFidelity(value)).toBeNull();
    const response = requestLargeSet(value);
    expect(response.status).toBe(404);
    expect(response.body).toBeNull();
  }
});

test("draws the missing marker for every LibreOffice metric when its version is absent", async () => {
  const xlsx = { ...formats.xlsx, libreoffice_version: null };
  const response = requestLargeSet(summary({ ...fixture, formats: { ...formats, xlsx } }));
  expect(response.status).toBe(200);
  const svg = await response.text();
  const groups = [...svg.matchAll(/<g data-row="xlsx:[^"]+">.*?<\/g>/g)];
  expect(groups).toHaveLength(3);
  for (const [group] of groups) expect(group).toContain(">—<");
});
