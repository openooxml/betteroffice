import { describe, expect, test } from "bun:test";
import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { parseAgentEvals, agentEvalsSection } from "./agent-evals.ts";
import { benchmarksChartSvg, benchmarksHeadline, evalsChartSvg, evalsHeadline, evalsModel, tableRows, themeOf } from "./charts.ts";
import { parseFidelity } from "./fidelity.ts";

const README = readFileSync(join(import.meta.dir, "..", "..", "..", "README.md"), "utf8");
const SECTION = agentEvalsSection(README);
const MODEL = evalsModel(SECTION);
const BASIC = parseAgentEvals(README, ["basic"]);
const COMPLEX = parseAgentEvals(README, ["complex"]);
const FORMATS = parseFidelity(README);

const altOf = (name) => README.match(new RegExp(`<img src="https://betteroffice\\.dev/api/charts/${name}\\.svg" alt="([^"]+)" width="\\d+%">`))?.[1];

const SVGS = () => {
  const out = [];
  for (const theme of ["light", "dark"]) {
    out.push(["evals", evalsChartSvg(BASIC, COMPLEX, theme, MODEL)], ["benchmarks", benchmarksChartSvg(FORMATS, theme)]);
  }
  return out;
};

describe("README chart embeds", () => {
  test("the data tables are still read from inside the collapsed blocks", () => {
    expect(BASIC.rows.map((row) => row.format)).toEqual(["docx", "xlsx", "pptx"]);
    expect(COMPLEX.rows.map((row) => row.format)).toEqual(["docx", "xlsx", "pptx"]);
    expect(FORMATS.map((f) => f.format)).toEqual(["docx", "pptx", "xlsx"]);
    for (const format of FORMATS) expect(format.rows.length).toBeGreaterThan(2);
    expect(agentEvalsSection(README)).toContain("<details>");
    expect(MODEL).toBe("gpt-6-luna");
  });

  test("each chart is a plain flush-left picture at full width, with a dark source and one-sentence alt", () => {
    for (const name of ["evals", "benchmarks"]) {
      expect(README).toContain(`<source media="(prefers-color-scheme: dark)" srcset="https://betteroffice.dev/api/charts/${name}.svg?theme=dark">`);
      const alt = altOf(name);
      expect(alt).toBeTruthy();
      expect(alt.split(/\.\s/)).toHaveLength(1);
      expect(alt).not.toMatch(/[–—]/);
      expect(README).toContain(`<img src="https://betteroffice.dev/api/charts/${name}.svg" alt="${alt}" width="100%">`);
    }
    expect(README.match(/<picture>[\s\S]*?<\/picture>/g)).toHaveLength(2);
    expect(README.match(/<details>\n<summary>Data<\/summary>/g)).toHaveLength(2);
    expect(README.match(/<\/details>/g)).toHaveLength(2);
    expect(README).not.toContain("perf.svg");
    expect(README).not.toMatch(/<p align="center">\s*<picture>/);
  });

  test("alt text carries the numbers of the tables next to it", () => {
    expect(altOf("evals")).toBe(evalsHeadline(BASIC, COMPLEX, MODEL));
    expect(altOf("benchmarks")).toBe(benchmarksHeadline(FORMATS));
  });
});

describe("chart SVGs", () => {
  /** @type {import("./fidelity.ts").FidelityFormat[]} */
  const PIN_FORMATS = [
    {
      format: "docx",
      commit: "abcd1234",
      commitUrl: "https://example.test/commit/abcd1234",
      libreoffice: "25.8",
      rows: [
        { label: "SSIM", ours: "0.9", theirs: "0.8" },
        { label: "Exact page counts", ours: "8/10", theirs: "—" },
        { label: "Render time (avg)", ours: "64 ms", theirs: "405 ms" },
      ],
    },
    {
      format: "xlsx",
      commit: "abcd1234",
      commitUrl: "https://example.test/commit/abcd1234",
      libreoffice: "25.8",
      rows: [{ label: "Recalc accuracy (public set)", ours: "99%", theirs: "97%" }],
    },
  ];
  const BENCHMARKS_MAIN_SHA256 = {
    light: "43007d776931a67bcd6be652277a79eafa697a8e58bc379887b7ea80c3af3d44",
    dark: "2b75a1a5238702e4e0b812d8ec6e4ea71c3f96c38044761c62c2da36140421de",
    lightCaption: "190959d5067f90043ddbceaeacf6c10ab3dfbf362aa067a43a39d5522e7f2a7f",
    darkCaption: "32cb4ebcbc9281197423e24d8bec83c0e1e3fb2f47e254b1b7a9bafd7b779619",
  };
  const evals = (theme) => evalsChartSvg(BASIC, COMPLEX, theme, MODEL);
  const headingsAndRows = (svg) => [...svg.matchAll(/font-size="13" font-weight="600"[^>]*>([^<]+)<\/text>|<g data-row="([^"]+)"/g)]
    .map(([, heading, key]) => heading ?? key);
  const evalValues = (svg, key) => {
    const [, pair] = svg.match(new RegExp(`<g data-row="${key}">(.*?)</g>`));
    return [...pair.matchAll(/text-anchor="end"[^>]*>([^<]+)<\/text>/g)].map(([, value]) => value);
  };

  test("the benchmarks SVG matches main byte for byte", () => {
    const caption = { text: "Large set", link: { label: "Details", href: "https://example.test/a?b&c" } };
    const sha256 = (svg) => createHash("sha256").update(svg.replace(/<defs>[\s\S]*?<\/defs>/, "")).digest("hex");
    expect({
      light: sha256(benchmarksChartSvg(PIN_FORMATS, "light")),
      dark: sha256(benchmarksChartSvg(PIN_FORMATS, "dark")),
      lightCaption: sha256(benchmarksChartSvg(PIN_FORMATS, "light", caption)),
      darkCaption: sha256(benchmarksChartSvg(PIN_FORMATS, "dark", caption)),
    }).toEqual(BENCHMARKS_MAIN_SHA256);
  });

  test("the public benchmarks SVG omits an unspecified caption", () => {
    for (const theme of ["light", "dark"]) {
      const svg = benchmarksChartSvg(FORMATS, theme);
      expect(svg).toBe(benchmarksChartSvg(FORMATS, theme, undefined));
      expect(svg).not.toMatch(/Large set|<a /);
    }
  });

  test("are well-formed, sized, transparent and free of invalid values", () => {
    for (const [, svg] of SVGS()) {
      expect(svg.startsWith("<svg xmlns=")).toBe(true);
      expect(svg.trimEnd().endsWith("</svg>")).toBe(true);
      expect(svg).toMatch(/viewBox="0 0 560 \d+"/);
      expect(svg).not.toMatch(/undefined|NaN|[–—]/);
      expect(svg).toMatch(/<title>[^<]+<\/title>/);
      expect(svg).not.toMatch(/<rect width="560"/);
    }
  });

  test("every text sits inside the canvas with padding, even in a wide fallback font", () => {
    for (const [name, svg] of SVGS()) {
      const width = Number(svg.match(/viewBox="0 0 (\d+) /)[1]);
      const height = Number(svg.match(/viewBox="0 0 \d+ (\d+)"/)[1]);
      const texts = [...svg.matchAll(/<text x="([\d.]+)" y="([\d.]+)" font-size="([\d.]+)"([^>]*)>(.*?)<\/text>/g)].map(([, x, y, size, attrs, inner]) => [x, y, size, attrs, inner.replace(/<[^>]+>/g, "")]);
      expect(texts.length).toBe((svg.match(/<text /g) ?? []).length);
      expect(texts.length).toBeGreaterThan(8);
      for (const [x, y, size, attrs, content] of texts) {
        const wide = content.replace(/&\w+;/g, "x").length * Number(size) * 0.62;
        const anchor = attrs.match(/text-anchor="(\w+)"/)?.[1] ?? "start";
        const from = anchor === "middle" ? Number(x) - wide / 2 : anchor === "end" ? Number(x) - wide : Number(x);
        expect({ name, content, ok: from >= 0 && from + wide <= width && Number(y) <= height - 2 && Number(y) >= 10 }).toEqual({ name, content, ok: true });
      }
    }
  });

  test("evals show the model and put all formats first, with Basic before Complex in each section", () => {
    const svg = evals("light");
    expect(svg).toContain(">Agent edits with gpt-6-luna</text>");
    expect(headingsAndRows(svg)).toEqual([
      "ALL FORMATS", "all:basic", "all:complex",
      "DOCX", "docx:basic", "docx:complex",
      "PPTX", "pptx:basic", "pptx:complex",
      "XLSX", "xlsx:basic", "xlsx:complex",
    ]);
    expect(evalValues(svg, "all:basic")).toEqual(["262/288", "176/288"]);
    expect(evalValues(svg, "all:complex")).toEqual(["81/99", "36/99"]);
    for (const [tier, data] of [["basic", BASIC], ["complex", COMPLEX]]) {
      for (const { format, ours, theirs } of data.rows) {
        expect(evalValues(svg, `${format}:${tier}`)).toEqual([ours, theirs]);
      }
    }
    expect(evalsChartSvg(BASIC, COMPLEX, "light")).toContain(">Agent edits</text>");
  });

  test("the evals legend has two swatches with BetterOffice first and the footnote fits on one line", () => {
    const svg = evals("light");
    expect(svg.match(/<rect [^>]*width="11" height="11"/g)).toHaveLength(2);
    const legend = [...svg.matchAll(/<rect x="[\d.]+" y="22" width="11" height="11" fill="([^"]+)"\/><text [^>]+>([^<]+)<\/text>/g)]
      .map(([, fill, label]) => [fill, label]);
    expect(legend).toEqual([["#047857", "BetterOffice MCP"], ["#6b6b6b", "Generic file tools"]]);
    const height = Number(svg.match(/viewBox="0 0 560 (\d+)"/)[1]);
    expect(svg).toContain(`<text x="0" y="${height - 6}" font-size="11" fill="#6b6b6b">Pass: right edit, nothing else changed. Basic: single edits.</text>`);
    expect(svg.match(/<text x="0" y="\d+" font-size="11" fill="#6b6b6b">[A-Z]/g)).toHaveLength(1);
  });

  test("evals and benchmarks start bars at x = 190 and right-align values at x = 560", () => {
    for (const [name, svg] of SVGS()) {
      const groups = [...svg.matchAll(/<g data-row="[^"]+">(.*?)<\/g>/g)];
      expect(groups.length).toBeGreaterThan(0);
      if (name === "evals") expect(groups).toHaveLength(8);
      for (const [, pair] of groups) {
        const bars = [...pair.matchAll(/<rect x="([\d.]+)"/g)].map(([, x]) => x);
        expect(bars).toEqual(["190", "190", "190", "190"]);
        const values = [...pair.matchAll(/<text x="([\d.]+)" y="[\d.]+" font-size="10\.5"([^>]*)>/g)];
        expect(values).toHaveLength(2);
        for (const [, x, attrs] of values) {
          expect(x).toBe("560");
          expect(attrs).toContain('text-anchor="end"');
        }
      }
    }
  });

  test("evals tier labels fit inside the label column in a wide fallback font", () => {
    const svg = evals("light");
    const labels = [...svg.matchAll(/<g data-row="[^"]+"><text x="([\d.]+)" y="[\d.]+" font-size="([\d.]+)"[^>]*>([^<]+)<tspan dx="([\d.]+)" fill="#6b6b6b" font-size="10">([^<]+)<\/tspan><\/text>/g)];
    expect(labels).toHaveLength(8);
    expect(new Set(labels.map(([, , , tier, , qualifier]) => `${tier} ${qualifier}`))).toEqual(new Set([
      "Basic · single edits", "Complex · multi-step tasks",
    ]));
    const ends = labels.map(([, x, size, tier, gap, qualifier]) => Number(x) + Number(gap) + (tier + qualifier).length * Number(size) * 0.62);
    expect(Math.max(...ends)).toBeLessThan(190);
  });

  test("the DOCX heading precedes Complex when Basic has no DOCX row", () => {
    const basic = { ...BASIC, rows: BASIC.rows.filter(({ format }) => format !== "docx") };
    expect(headingsAndRows(evalsChartSvg(basic, COMPLEX, "light"))).toEqual([
      "ALL FORMATS", "all:basic", "all:complex",
      "DOCX", "docx:complex",
      "PPTX", "pptx:basic", "pptx:complex",
      "XLSX", "xlsx:basic", "xlsx:complex",
    ]);
  });

  test("valid counts contribute to totals independently of malformed counts on the other side", () => {
    const rows = [
      { format: "docx", ours: "—/3", theirs: "1/3" },
      { format: "vsdx", ours: "2/3", theirs: "1/0" },
      { format: "pptx", ours: "2/3/4", theirs: "1/3" },
      { format: "odt", ours: "/3", theirs: "1/3" },
      { format: "csv", ours: "2/3", theirs: "Infinity/3" },
    ];
    const basic = { ...BASIC, rows };
    const svg = evalsChartSvg(basic, null, "light");
    expect(headingsAndRows(svg)).toEqual(["ALL FORMATS", "all:basic"]);
    expect(evalValues(svg, "all:basic")).toEqual(["4/6", "3/9"]);
    expect(evalsHeadline(basic, null)).toContain("67% with BetterOffice MCP vs 33% with generic file tools");
  });

  test("zero runs on one side preserve the other side's counts in All Formats", () => {
    const basic = { ...BASIC, rows: [
      { format: "docx", ours: "2/4", theirs: "2/4" },
      { format: "xlsx", ours: "0/0", theirs: "0/4" },
    ] };
    expect(evalsHeadline(basic, null)).toContain("25% with generic file tools");
    expect(evalValues(evalsChartSvg(basic, null, "light"), "all:basic")).toEqual(["2/4", "2/8"]);
  });

  test("invalid numeric counts produce safe bar widths and stay out of value labels", () => {
    const basic = { ...BASIC, rows: [
      { format: "docx", ours: "1e308/0.1", theirs: "1/4" },
      { format: "pptx", ours: "-1/3", theirs: "1/4" },
      { format: "odt", ours: "1.5/3", theirs: "1/4" },
      { format: "csv", ours: "4/3", theirs: "1/4" },
      { format: "xlsx", ours: "2/4", theirs: "2/4" },
    ] };
    const svg = evalsChartSvg(basic, null, "light");
    expect(svg).not.toMatch(/Infinity|NaN|width="-/);
    const values = [...svg.matchAll(/text-anchor="end"[^>]*>([^<]+)<\/text>/g)].map(([, value]) => value);
    expect(values).toEqual(["2/4", "6/20", "2/4", "2/4"]);
  });

  test("other formats have sections in first-seen order and count toward All Formats", () => {
    const vsdx = { format: "vsdx", ours: "2/3", theirs: "1/3" };
    const odt = { format: "odt", ours: "1/3", theirs: "0/3" };
    const csv = { ...odt, format: "csv" };
    const basic = { ...BASIC, rows: [vsdx, odt, ...BASIC.rows] };
    const complex = { ...COMPLEX, rows: [csv, vsdx, ...COMPLEX.rows] };
    const svg = evalsChartSvg(basic, complex, "light");
    expect(headingsAndRows(svg)).toEqual([
      "ALL FORMATS", "all:basic", "all:complex",
      "DOCX", "docx:basic", "docx:complex",
      "PPTX", "pptx:basic", "pptx:complex",
      "XLSX", "xlsx:basic", "xlsx:complex",
      "VSDX", "vsdx:basic", "vsdx:complex",
      "ODT", "odt:basic",
      "CSV", "csv:complex",
    ]);
    expect(evalValues(svg, "all:basic")).toEqual(["265/294", "177/294"]);
    expect(evalValues(svg, "all:complex")).toEqual(["84/105", "37/105"]);
  });

  const TABLE_ONLY = /^(scored\/total|parse success)$/i;

  test("every quality and timing row of the README tables has a bar pair, with both values; only scored/total and parse success stay in the tables", () => {
    const bench = benchmarksChartSvg(FORMATS, "light");
    for (const format of FORMATS) {
      for (const row of format.rows) {
        const marker = `data-row="${format.format}:${row.label}"`;
        if (TABLE_ONLY.test(row.label)) {
          expect(bench).not.toContain(marker);
          continue;
        }
        expect(bench).toContain(marker);
        const group = bench.slice(bench.indexOf(marker), bench.indexOf("</g>", bench.indexOf(marker)));
        expect(group).toContain(`>${row.ours}<`);
        expect(group).toContain(`>${row.theirs}<`);
        expect(group.match(/<rect /g)).toHaveLength(4);
        expect(group.match(/fill-opacity="0\.065"/g)).toHaveLength(2);
      }
      expect(bench).toContain(`>${format.format.toUpperCase()}<`);
    }
    const chartRows = FORMATS.flatMap(({ rows }) => rows.filter(({ label }) => !TABLE_ONLY.test(label)));
    expect(bench.match(/<g data-row="/g)).toHaveLength(chartRows.length);
  });

  test("within a format the quality rows come before the timing rows", () => {
    const bench = benchmarksChartSvg(FORMATS, "light");
    for (const format of FORMATS) {
      const at = (label) => bench.indexOf(`data-row="${format.format}:${label}"`);
      const time = format.rows.filter((row) => /time/i.test(row.label)).map((row) => at(row.label));
      const quality = format.rows.filter((row) => !/time/i.test(row.label) && !TABLE_ONLY.test(row.label)).map((row) => at(row.label));
      expect(quality.length).toBeGreaterThan(0);
      expect(quality.every((index) => index >= 0)).toBe(true);
      if (time.length > 0) {
        expect(Math.max(...quality)).toBeLessThan(Math.min(...time));
      } else {
        expect(bench).not.toMatch(new RegExp(`data-row="${format.format}:[^"]*time`, "i"));
      }
    }
  });

  test("SSIM is the first row of every format that reports it", () => {
    const rows = tableRows(FORMATS);
    for (const format of FORMATS) {
      const labels = rows.filter((row) => row.format === format.format).map((row) => row.label);
      if (labels.includes("SSIM")) expect(labels[0]).toBe("SSIM");
    }
  });

  const recalcReadme = (accuracy, time) => README
    .replace(/^<tr><td>Recalc time .*<\/tr>\n/gm, "")
    .replace(/<tr><td>Recalc accuracy.*?<\/td>(.*<\/tr>)/,
      `<tr><td>${accuracy}</td>$1\n<tr><td>${time}</td><td align="right">64 ms</td><td align="right">405 ms</td></tr>`);
  const unqualifiedReadme = recalcReadme("Recalc accuracy", "Recalc time (avg)");
  const qualifiedReadme = recalcReadme("Recalc accuracy (public set)", "Recalc time (avg, public set)");

  test("linked recalc commits become plain markers and keep the same SVG bars", () => {
    const link = `<a href="https://github.com/openooxml/betteroffice/commit/${"abcd1234".repeat(5)}">abcd1234</a>`;
    const formats = parseFidelity(recalcReadme(`Recalc accuracy (at ${link})`, `Recalc time (avg) (at ${link})`));
    const xlsx = formats.find(({ format }) => format === "xlsx");
    expect(xlsx.rows.filter(({ label }) => label.startsWith("Recalc")).map(({ label }) => label)).toEqual([
      "Recalc accuracy (at abcd1234)", "Recalc time (avg) (at abcd1234)",
    ]);
    expect(benchmarksHeadline(formats)).toContain("XLSX Recalc accuracy (at abcd1234)");
    expect(benchmarksHeadline(formats)).toContain("XLSX Recalc time (avg) (at abcd1234) 64 ms vs 405 ms");
    const svg = benchmarksChartSvg(formats, "light");
    expect(svg).toMatch(/>Recalc accuracy <tspan [^>]+>· at abcd1234<\/tspan><\/text>/);
    expect(svg).toMatch(/>Recalc time <tspan [^>]+>↓<\/tspan> <tspan [^>]+>· at abcd1234<\/tspan><\/text>/);
    expect(svg.match(/<rect [^>]+>/g)).toEqual(benchmarksChartSvg(parseFidelity(unqualifiedReadme), "light").match(/<rect [^>]+>/g));
  });

  test.each([
    ["README", FORMATS],
    ["public set recalc rows", parseFidelity(qualifiedReadme)],
    ["unqualified recalc rows", parseFidelity(unqualifiedReadme)],
  ])("lower-is-better rows are marked and sized against the larger value (%s)", (_, formats) => {
    const rows = tableRows(formats);
    const error = rows.find((row) => row.label === "Absolute page error");
    expect(error.better).toBe("lower");
    expect(error.ours.share).toBeCloseTo(457 / 1030, 4);
    expect(error.theirs.share).toBe(1);
    const bench = benchmarksChartSvg(formats, "light");
    const xlsxRows = formats.find(({ format }) => format === "xlsx").rows;
    const marker = (metric) => {
      const qualifier = xlsxRows.find(({ label }) => label.startsWith(metric))?.label.match(/public set|at [0-9a-f]{8}/)?.[0];
      return qualifier ? ` <tspan fill="#6b6b6b" font-size="10">· ${qualifier}</tspan>` : "";
    };
    for (const label of ["Absolute page error", "Render time"]) expect(bench).toContain(`>${label} <tspan fill="#6b6b6b">↓</tspan></text>`);
    if (xlsxRows.some(({ label }) => label.startsWith("Recalc time"))) {
      expect(bench).toContain(`>Recalc time <tspan fill="#6b6b6b">↓</tspan>${marker("Recalc time")}</text>`);
    } else {
      expect(bench).not.toContain(">Recalc time");
    }
    expect(bench.match(/>↓<\/tspan>/g)).toHaveLength(tableRows(formats).filter((row) => row.better === "lower").length);
    expect(bench).not.toMatch(/>(SSIM|Exact page counts|Recalc accuracy) <tspan [^>]+>↓/);
    expect(bench).toContain(`>Recalc accuracy${marker("Recalc accuracy")}</text>`);
    expect(bench.match(/>↓ lower is better<\/text>/g)).toHaveLength(1);
    expect(bench).not.toContain("italic");
    expect(bench).not.toContain("(lower)");
    expect(bench).not.toContain("marks rows");
    expect(rows.find((row) => row.label === "SSIM").ours.share).toBeCloseTo(0.8239, 4);
    expect(rows.find((row) => row.label === "Render time (avg)").theirs.share).toBe(1);
  });

  test("content is flush with the canvas edges: titles, legend and labels start at x = 0, nothing is end-anchored in the benchmarks chart", () => {
    for (const [name, svg] of SVGS()) {
      expect(svg).toMatch(/<text x="0" y="1[23]" font-size="1[23](\.8)?" font-weight="600"/);
      const xs = [...svg.matchAll(/<text x="([\d.]+)"/g)].map((m) => Number(m[1]));
      expect(Math.min(...xs)).toBe(0);
      if (name === "benchmarks") {
        const labels = [...svg.matchAll(/<text x="(\d+)" y="[\d.]+" font-size="10\.5" text-anchor="end"[^>]*>([^<]*)<\/text>/g)];
        expect(labels.length).toBe(tableRows(FORMATS).length * 2);
        expect(new Set(labels.map((m) => m[1]))).toEqual(new Set(["560"]));
        const trackEnds = [...svg.matchAll(/<rect x="190" y="[\d.]+" width="(\d+)" height="8" fill="#(?:000000|ffffff)"/g)].map((m) => 190 + Number(m[1]));
        expect(trackEnds.length).toBe(labels.length);
        expect(Math.max(...trackEnds)).toBeLessThanOrEqual(560 - 10.5 * 0.62 * "1351 ms".length);
        expect(svg).not.toMatch(/<text x="[\d.]+" y="[\d.]+" font-size="10\.5" fill="#[0-9a-f]{6}">(\d|1351)/);
      }
    }
  });

  test("the landing page font is embedded, with a system fallback, and each SVG stays small", () => {
    for (const [, svg] of SVGS()) {
      expect(svg).toContain("@font-face{font-family:Geist;");
      expect(svg).toMatch(/src:url\(data:font\/woff2;base64,[A-Za-z0-9+/=]{2000,}\)/);
      expect(svg).toContain("font-family=\"Geist, -apple-system");
      expect(svg.length).toBeLessThan(60_000);
    }
  });

  test("a value that is not a number is shown as text without a bar", () => {
    const formats = structuredClone(FORMATS);
    formats[0].rows[0] = { label: "SSIM", ours: "0.9000", theirs: "—" };
    const svg = benchmarksChartSvg(formats, "light");
    const start = svg.indexOf('data-row="docx:SSIM"');
    const group = svg.slice(start, svg.indexOf("</g>", start));
    expect(group.match(/<rect /g)).toHaveLength(3);
    expect(group).toContain(">—<");
  });

  test("a lone SSIM value keeps the fixed scale on either side", () => {
    const rows = [{ label: "SSIM", ours: "0.8", theirs: "—" }];
    const [row] = tableRows([{ ...FORMATS[0], rows }]);
    expect(row.ours.share).toBe(0.8);
    expect(row.theirs.share).toBeNull();
    const [reversed] = tableRows([{ ...FORMATS[0], rows: [{ label: "SSIM", ours: "—", theirs: "0.8" }] }]);
    expect(reversed.ours.share).toBeNull();
    expect(reversed.theirs.share).toBe(0.8);
  });

  test("light and dark evals render identical SVGs apart from the palette", () => {
    const light = evals("light");
    const dark = evals("dark");
    expect(dark).not.toBe(light);
    const lightColors = {
      "#f2f2f0": "#0b0b0b", "#8c8c8c": "#6b6b6b", "#262626": "#e4e4e4", "#34d399": "#047857", "#ffffff": "#000000",
    };
    expect(dark
      .replace(/(fill|stroke)="(#[\da-f]{6})"/g, (match, attr, color) => lightColors[color] ? `${attr}="${lightColors[color]}"` : match)
      .replaceAll('fill-opacity="0.07"', 'fill-opacity="0.065"')).toBe(light);
  });

  test("the theme changes the palette and anything unknown is light", () => {
    expect(evals("dark")).toContain("#34d399");
    expect(evals("dark")).not.toContain("#047857");
    const tokens = readFileSync(join(import.meta.dir, "..", "..", "..", "shared", "site-tokens.css"), "utf8");
    const styles = readFileSync(join(import.meta.dir, "..", "..", "..", "apps", "fidelity", "src", "styles.css"), "utf8");
    expect(styles).toContain("--ours: var(--bo-acc);");
    expect(styles).toContain("--lo: var(--bo-dim);");
    expect(styles).toContain("--track: var(--bo-line-soft);");
    const token = (name) => [...tokens.matchAll(new RegExp(`--bo-${name}: ([^;]+);`, "g"))].map((m) => m[1]);
    expect(token("acc")).toEqual(["#047857", "#34d399"]);
    expect(token("dim")).toEqual(["#6b6b6b", "#8c8c8c"]);
    expect(token("line-soft")).toEqual(["rgb(0 0 0 / 0.065)", "rgb(255 255 255 / 0.07)"]);
    const bench = (theme) => benchmarksChartSvg(FORMATS, theme);
    expect(bench("light")).toContain('fill="#047857"');
    expect(bench("light")).toContain('fill="#6b6b6b"');
    expect(bench("light")).toContain('fill="#000000" fill-opacity="0.065"');
    expect(bench("dark")).toContain('fill="#34d399"');
    expect(bench("dark")).toContain('fill="#8c8c8c"');
    expect(bench("dark")).toContain('fill="#ffffff" fill-opacity="0.07"');
    expect(evals("dark")).toContain('fill="#8c8c8c"');
    expect(evals("light")).toContain('fill="#6b6b6b"');
    expect(themeOf("dark")).toBe("dark");
    expect(themeOf("sepia")).toBe("light");
    expect(themeOf(null)).toBe("light");
  });

  test("no data draws nothing", () => {
    expect(evalsChartSvg(null, null, "light")).toBeNull();
    expect(benchmarksChartSvg([], "light")).toBeNull();
  });
});

describe("chart routes", () => {
  process.env.BETTEROFFICE_AGENT_EVALS = SECTION;
  process.env.BETTEROFFICE_BENCHMARKS = README.slice(README.indexOf("<!-- BEGIN GENERATED VISUAL FIDELITY -->"), README.indexOf("<!-- END GENERATED VISUAL FIDELITY -->") + "<!-- END GENERATED VISUAL FIDELITY -->".length);

  test("serve cacheable SVG per theme", async () => {
    for (const name of ["evals", "benchmarks"]) {
      const { GET } = await import(`../app/api/charts/${name}.svg/route.ts`);
      const light = await GET(new Request(`https://betteroffice.dev/api/charts/${name}.svg`));
      expect(light.status).toBe(200);
      expect(light.headers.get("content-type")).toContain("image/svg+xml");
      expect(light.headers.get("cache-control")).toContain("s-maxage=3600");
      const dark = await GET(new Request(`https://betteroffice.dev/api/charts/${name}.svg?theme=dark`));
      expect(await dark.text()).not.toBe(await light.text());
    }
    const { GET } = await import("../app/api/charts/evals.svg/route.ts");
    expect(await (await GET(new Request("https://betteroffice.dev/api/charts/evals.svg"))).text()).toContain("gpt-6-luna");
  });

  test("answer 404 without results", async () => {
    const saved = process.env.BETTEROFFICE_AGENT_EVALS;
    process.env.BETTEROFFICE_AGENT_EVALS = "";
    const { GET } = await import("../app/api/charts/evals.svg/route.ts");
    expect((await GET(new Request("https://betteroffice.dev/api/charts/evals.svg"))).status).toBe(404);
    process.env.BETTEROFFICE_AGENT_EVALS = saved;
  });
});
