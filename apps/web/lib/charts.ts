import { type AgentEvals, parseAgentEvals } from "./agent-evals";
import { CHART_FONT_B64 } from "./chart-font";
import { type FidelityFormat, fidelityCharts, quantity } from "./fidelity";

export type Theme = "light" | "dark";

// the same values as the benchmarks site (apps/fidelity, shared/site-tokens.css): ours is --bo-acc, the other
// engine --lo = --bo-dim, and each bar sits on a --bo-line-soft track; text and rules use the ink tokens
const PALETTE = {
  light: { fg: "#0b0b0b", dim: "#6b6b6b", line: "#e4e4e4", ours: "#047857", other: "#6b6b6b", track: "#000000", trackOpacity: 0.065 },
  dark: { fg: "#f2f2f0", dim: "#8c8c8c", line: "#262626", ours: "#34d399", other: "#8c8c8c", track: "#ffffff", trackOpacity: 0.07 },
} as const;

// the landing page's Geist, embedded because an SVG loaded through <img> cannot fetch fonts
const FONT = "Geist, -apple-system, BlinkMacSystemFont, 'Segoe UI', 'Noto Sans', Helvetica, Arial, sans-serif";
const FONT_FACE = CHART_FONT_B64
  ? `<defs><style>@font-face{font-family:Geist;font-weight:100 900;src:url(data:font/woff2;base64,${CHART_FONT_B64}) format("woff2")}</style></defs>`
  : "";

// no side margin: content starts at x = 0 and ends at the canvas edge, so the image lines up with the README text
const WIDTH = 560;

export const themeOf = (value: string | null): Theme => (value === "dark" ? "dark" : "light");

const esc = (value: string) => value.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const percent = (share: number) => `${Math.round(share * 100)}%`;

function frame(width: number, height: number, title: string, body: string) {
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}" role="img" aria-label="${esc(title)}" font-family="${FONT}">${FONT_FACE}<title>${esc(title)}</title>${body}</svg>\n`;
}

export function evalsModel(section: string): string | null {
  return section.match(/Model: `([^`]+)`/)?.[1] ?? null;
}

function counts(value: string): [number, number] | null {
  const match = value.match(/^\s*(\d+)\s*\/\s*(\d+)\s*$/);
  if (!match) return null;
  const [, passText, runsText] = match;
  const pass = Number(passText);
  const runs = Number(runsText);
  if (!Number.isFinite(pass) || !Number.isFinite(runs) || BigInt(passText) > BigInt(runsText)) return null;
  return [pass, runs];
}

function evalCounts(evals: AgentEvals | null, format: string | null = null) {
  const ours: [number, number] = [0, 0];
  const theirs: [number, number] = [0, 0];
  for (const row of evals?.rows ?? []) {
    if (format !== null && row.format !== format) continue;
    const oursCount = counts(row.ours);
    const theirsCount = counts(row.theirs);
    if (oursCount) {
      ours[0] += oursCount[0];
      ours[1] += oursCount[1];
    }
    if (theirsCount) {
      theirs[0] += theirsCount[0];
      theirs[1] += theirsCount[1];
    }
  }
  return ours[1] > 0 && theirs[1] > 0 && [...ours, ...theirs].every(Number.isFinite) ? { ours, theirs } : null;
}

export function evalsHeadline(basic: AgentEvals | null, complex: AgentEvals | null, model: string | null = null): string {
  const parts: string[] = [];
  for (const [evals, tier] of [[basic, "basic"], [complex, "complex"]] as const) {
    const totals = evalCounts(evals);
    if (!totals) continue;
    const [oursPass, oursRuns] = totals.ours;
    const [theirsPass, theirsRuns] = totals.theirs;
    parts.push(`${tier} ${percent(oursPass / oursRuns)} with BetterOffice MCP vs ${percent(theirsPass / theirsRuns)} with generic file tools`);
  }
  const subject = model ? `Agent edit pass rates with ${model}` : "Agent edit pass rates";
  return parts.length ? `${subject}: ${parts.join("; ")}.` : `${subject}.`;
}

// the headline rows the alt text quotes, in the order the tables carry them
function headlineRows(formats: FidelityFormat[], group: "quality" | "time") {
  return formats.flatMap((format) =>
    fidelityCharts(format)
      .filter((chart) => chart.group === group)
      .map((chart) => ({
        named: `${format.format.toUpperCase()} ${chart.row}`,
        ours: chart.bars.find((bar) => bar.ours)!,
        theirs: chart.bars.find((bar) => !bar.ours)!,
      })),
  );
}

const quote = (rows: ReturnType<typeof headlineRows>) => rows.map((row) => `${row.named} ${row.ours.text} vs ${row.theirs.text}`).join(", ");

export function benchmarksHeadline(formats: FidelityFormat[]): string {
  const quality = headlineRows(formats, "quality");
  const time = headlineRows(formats, "time");
  if (quality.length === 0 && time.length === 0) return "BetterOffice and LibreOffice scored against Microsoft Office.";
  const parts = [] as string[];
  if (quality.length) parts.push(`Scored against Microsoft Office, BetterOffice vs LibreOffice: ${quote(quality)}`);
  if (time.length) parts.push(`${quality.length ? "average" : "Average"} time per file, lower is better${quality.length ? "" : ", BetterOffice vs LibreOffice"}: ${quote(time)}`);
  return `${parts.join("; ")}.`;
}

export type TableRow = {
  format: string;
  label: string;
  better: "higher" | "lower";
  ours: { text: string; share: number | null };
  theirs: { text: string; share: number | null };
};

// rows that stay in the collapsed data tables only
const TABLE_ONLY = /^(scored\/total|parse success)$/i;
const QUALIFIER = / \((public set|at [0-9a-f]{8})\)$|, (public set)(?=\)$)/;
const lowerIsBetter = (label: string) => /error|time/i.test(label);
const isTime = (label: string) => /time/i.test(label);
const isSsim = (label: string) => /^ssim$/i.test(label.replace(QUALIFIER, ""));

// every other row the README publishes for each format, SSIM first, then the other quality rows, then timing rows, sized for a bar:
// ratios, percentages and SSIM sit on a fixed 0 to 1 scale, errors and times on the larger of the two
export function tableRows(formats: FidelityFormat[]): TableRow[] {
  return formats.flatMap((f) =>
    [
      ...f.rows.filter((row) => isSsim(row.label)),
      ...f.rows.filter((row) => !isSsim(row.label) && !isTime(row.label)),
      ...f.rows.filter((row) => isTime(row.label)),
    ]
      .filter((row) => !TABLE_ONLY.test(row.label.replace(QUALIFIER, "")))
      .map((row) => {
        const ours = quantity(row.ours);
        const theirs = quantity(row.theirs);
        const better = lowerIsBetter(row.label) ? "lower" : "higher";
        const largest = Math.max(ours ?? 0, theirs ?? 0);
        const full = better === "higher" && largest <= 1 ? 1 : largest;
        const share = (value: number | null) => (value === null ? null : full > 0 ? value / full : 0);
        return {
          format: f.format,
          label: row.label,
          better,
          ours: { text: row.ours, share: share(ours) },
          theirs: { text: row.theirs, share: share(theirs) },
        } satisfies TableRow;
      }),
  );
}

const shown = (row: TableRow) => row.label.replace(QUALIFIER, "").replace(/ \(avg\)$/, "");

type ChartCaption = { text: string; link?: { label: string; href: string } };

// the bar-pair grid every README chart shares: label column, bar plot, right-aligned value column
const GRID = { barX: 190, valueColumn: 60, barHeight: 8, barGap: 2, rowGap: 5, top: 40, section: 18 } as const;
const TYPE = { title: 12.8, legend: 12, section: 13, label: 12, qualifier: 10, value: 10.5, note: 11, caption: 10 } as const;
const PAIR = 2 * GRID.barHeight + GRID.barGap;
const PITCH = PAIR + GRID.rowGap;
const PLOT = WIDTH - GRID.barX - GRID.valueColumn;
const at = (value: number) => +value.toFixed(2);

type Legend = { label: string; fill?: string };
type PairValue = { text: string; share: number | null };

function chartHead(c: (typeof PALETTE)[Theme], title: string, legend: Legend[]) {
  let body = `<text x="0" y="12" font-size="${TYPE.title}" font-weight="600" fill="${c.fg}">${esc(title)}</text>`;
  let x = 0;
  for (const item of legend) {
    if (item.fill) {
      body += `<rect x="${at(x + 0.75)}" y="22" width="11" height="11" fill="${item.fill}"/><text x="${at(x + 16.4)}" y="32" font-size="${TYPE.legend}" fill="${c.dim}">${esc(item.label)}</text>`;
      x += 16.4 + item.label.length * 7.2 + 5.2;
    } else {
      body += `<text x="${at(x)}" y="32" font-size="${TYPE.legend}" fill="${c.dim}">${esc(item.label)}</text>`;
    }
  }
  return body;
}

function sectionRow(c: (typeof PALETTE)[Theme], y: number, label: string) {
  return `<text x="0" y="${y + 12}" font-size="${TYPE.section}" font-weight="600" fill="${c.fg}">${esc(label)}</text><line x1="${GRID.barX}" y1="${y + 8}" x2="${WIDTH}" y2="${y + 8}" stroke="${c.line}"/>`;
}

function pairRow(c: (typeof PALETTE)[Theme], y: number, key: string, label: string, ours: PairValue, theirs: PairValue) {
  let body = `<g data-row="${esc(key)}"><text x="0" y="${y + PAIR / 2 + 4}" font-size="${TYPE.label}" fill="${c.fg}">${label}</text>`;
  for (const [offset, bar, isOurs] of [[0, ours, true], [GRID.barHeight + GRID.barGap, theirs, false]] as const) {
    body += `<rect x="${GRID.barX}" y="${y + offset}" width="${PLOT}" height="${GRID.barHeight}" fill="${c.track}" fill-opacity="${c.trackOpacity}"/>`;
    if (bar.share !== null) {
      const w = Math.max(1, PLOT * Math.min(1, bar.share));
      body += `<rect x="${GRID.barX}" y="${y + offset}" width="${w.toFixed(1)}" height="${GRID.barHeight}" fill="${isOurs ? c.ours : c.other}"/>`;
    }
    body += `<text x="${WIDTH}" y="${y + offset + 8}" font-size="${TYPE.value}" text-anchor="end" fill="${isOurs && bar.share !== null ? c.fg : c.dim}">${esc(bar.text)}</text>`;
  }
  return `${body}</g>`;
}

const noteRow = (c: (typeof PALETTE)[Theme], y: number, text: string) => `<text x="0" y="${y + 6}" font-size="${TYPE.note}" fill="${c.dim}">${esc(text)}</text>`;

const benchmarksLegend = (c: (typeof PALETTE)[Theme], rows: TableRow[]): Legend[] => [
  { label: "BetterOffice", fill: c.ours },
  { label: "LibreOffice", fill: c.other },
  ...(rows.some((row) => row.better === "lower") ? [{ label: "↓ lower is better" }] : []),
];

function benchmarksRows(c: (typeof PALETTE)[Theme], rows: TableRow[], start: number) {
  let y = start;
  let body = "";
  let section = "";
  for (const row of rows) {
    if (row.format !== section) {
      section = row.format;
      body += sectionRow(c, y, section.toUpperCase());
      y += GRID.section;
    }
    const arrow = row.better === "lower" ? ` <tspan fill="${c.dim}">↓</tspan>` : "";
    const match = row.label.match(QUALIFIER);
    const qualifier = match?.[1] ?? match?.[2];
    const marker = qualifier ? ` <tspan fill="${c.dim}" font-size="${TYPE.qualifier}">· ${esc(qualifier)}</tspan>` : "";
    body += pairRow(c, y, `${row.format}:${row.label}`, `${esc(shown(row))}${arrow}${marker}`, row.ours, row.theirs);
    y += PITCH;
  }
  return { body, y };
}

// slim bar pairs; a down arrow after the label marks lower-is-better rows, explained once in the legend
export function benchmarksChartSvg(formats: FidelityFormat[], theme: Theme, caption?: ChartCaption): string | null {
  const rows = tableRows(formats);
  if (rows.length === 0) return null;
  const c = PALETTE[theme];
  const grid = benchmarksRows(c, rows, GRID.top);
  let y = grid.y;
  let body = chartHead(c, "Scored against Microsoft Office", benchmarksLegend(c, rows)) + grid.body;
  body += noteRow(c, y, "Same scorer and Office references for both engines.");
  if (caption) {
    y += 16;
    const link = caption.link
      ? ` · <a href="${esc(caption.link.href)}" text-decoration="underline">${esc(caption.link.label)}</a>`
      : "";
    body += `<text x="0" y="${y + 6}" font-size="${TYPE.caption}" fill="${c.dim}">${esc(caption.text)}${link}</text>`;
  }
  return frame(WIDTH, y + 12, benchmarksHeadline(formats), body);
}

const EVAL_FORMATS = ["docx", "pptx", "xlsx"];
const EVAL_VALUE: "count" | "percent" = "count";

function evalPair(evals: AgentEvals | null, format: string | null): { ours: PairValue; theirs: PairValue } | null {
  const totals = evalCounts(evals, format);
  if (!totals) return null;
  const value = ([pass, runs]: [number, number]): PairValue => {
    const share = pass / runs;
    return { text: { count: `${pass}/${runs}`, percent: percent(share) }[EVAL_VALUE], share };
  };
  return { ours: value(totals.ours), theirs: value(totals.theirs) };
}

const tierLabel = (c: (typeof PALETTE)[Theme], tier: "basic" | "complex") =>
  `${tier === "basic" ? "Basic" : "Complex"}<tspan dx="3" fill="${c.dim}" font-size="${TYPE.qualifier}">· ${tier === "basic" ? "single edits" : "multi-step tasks"}</tspan>`;

export function evalsChartSvg(basic: AgentEvals | null, complex: AgentEvals | null, theme: Theme, model: string | null = null): string | null {
  const c = PALETTE[theme];
  const tiers = [["basic", basic], ["complex", complex]] as const;
  const formats = new Set(EVAL_FORMATS);
  for (const [, evals] of tiers) {
    for (const row of evals?.rows ?? []) formats.add(row.format);
  }
  let y: number = GRID.top;
  let rows = "";
  for (const format of [null, ...formats]) {
    const pairs = tiers.flatMap(([tier, evals]) => {
      const pair = evalPair(evals, format);
      return pair ? [{ tier, ...pair }] : [];
    });
    if (pairs.length === 0) continue;
    rows += sectionRow(c, y, format === null ? "ALL FORMATS" : format.toUpperCase());
    y += GRID.section;
    for (const { tier, ours, theirs } of pairs) {
      rows += pairRow(c, y, `${format ?? "all"}:${tier}`, tierLabel(c, tier), ours, theirs);
      y += PITCH;
    }
  }
  if (!rows) return null;
  const title = model ? `Agent edits with ${model}` : "Agent edits";
  const head = chartHead(c, title, [
    { label: "BetterOffice MCP", fill: c.ours },
    { label: "Generic file tools", fill: c.other },
  ]);
  const note = noteRow(c, y, "Pass: right edit, nothing else changed. Basic: single edits.");
  return frame(WIDTH, y + 12, evalsHeadline(basic, complex, model), head + rows + note);
}

export const publishedEvalTiers = (section: string) => ({
  basic: parseAgentEvals(section, ["basic"]),
  complex: parseAgentEvals(section, ["complex"]),
});
