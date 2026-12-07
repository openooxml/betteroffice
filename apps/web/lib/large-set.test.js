import { expect, test } from "bun:test";
import { readFile } from "node:fs/promises";
import { parseLargeSet } from "../../../shared/large-set.ts";
import { GET } from "../app/api/charts/benchmarks-large.svg/route.ts";
import { largeSetFidelity } from "./fidelity.ts";

const commit = "abcd1234".repeat(5);
const runUrl = "https://github.com/openooxml/betteroffice/actions/runs/12345";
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

test("redirects the old chart URL with a relative Location and preserves the query string", () => {
  for (const [origin, search] of [["https://betteroffice.dev", ""], ["http://attacker.example", "?theme=dark&other=a%20b"]]) {
    const response = GET(new Request(`${origin}/api/charts/benchmarks-large.svg${search}`, {
      headers: { Host: "attacker.example" },
    }));
    expect(response.status).toBe(308);
    const location = response.headers.get("location");
    expect(location).toBe(`/api/charts/benchmarks.svg${search}`);
    expect(location).not.toContain("attacker.example");
  }
});

test("parses the measured commit and LibreOffice aggregates and run attempt", () => {
  const parsed = largeSetFidelity(summary());
  for (const [format, label, ours, theirs] of [
    ["docx", "SSIM", "0.9123", "0.7123"],
    ["docx", "Exact page counts", "21/30", "17/30"],
    ["docx", "Absolute page error", "12", "26"],
    ["docx", "Render time (avg)", "163 ms", "417 ms"],
    ["pptx", "SSIM", "0.8000", "—"],
    ["xlsx", "SSIM", "0.8321", "0.5321"],
    ["xlsx", "Recalc accuracy", "96.88%", "56.25%"],
    ["xlsx", "Recalc time (avg)", "39 ms", "281 ms"],
  ]) {
    expect(parsed.formats.find((entry) => entry.format === format).rows).toContainEqual({ label, ours, theirs });
  }
  expect(parsed.runUrl).toBe(`${runUrl}/attempts/2`);
  expect(parsed.runDate).toBe("2026-03-04");
});

test("includes XLSX recalculation accuracy and time from the committed aggregate", async () => {
  const stored = JSON.parse(await readFile(new URL("../../../scripts/office-quality/large-set.json", import.meta.url), "utf8"));
  const parsed = largeSetFidelity(summary(stored));
  const rows = parsed?.formats.find(({ format }) => format === "xlsx")?.rows;
  expect(rows).toContainEqual({ label: "Recalc accuracy", ours: "99.96%", theirs: "96.71%" });
  expect(rows).toContainEqual({ label: "Recalc time (avg)", ours: "274 ms", theirs: "1103 ms" });
});

test("parses all three document counts and accepts an optional run link and attempt", () => {
  const withoutAttempt = { ...fixture, run_attempt: undefined };
  const parsed = largeSetFidelity(summary(withoutAttempt));
  expect(parsed.documents).toEqual([{ format: "docx", count: 30 }, { format: "pptx", count: 16 }, { format: "xlsx", count: 47 }]);
  expect(parsed.runUrl).toBe(runUrl);
  expect(largeSetFidelity(summary({ ...withoutAttempt, run_url: undefined })).runUrl).toBeNull();
});

test("rejects empty, malformed and invalid serialized summaries", () => {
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
  }
});

test("parses the missing marker for every LibreOffice metric when its version is absent", () => {
  const xlsx = { ...formats.xlsx, libreoffice_version: null };
  const parsed = largeSetFidelity(summary({ ...fixture, formats: { ...formats, xlsx } }));
  const { rows } = parsed.formats.find((entry) => entry.format === "xlsx");
  expect(rows).toHaveLength(3);
  for (const row of rows) expect(row.theirs).toBe("—");
});
