import { benchmarksChartSvg, themeOf } from "../../../../lib/charts";
import { largeSetFidelity } from "../../../../lib/fidelity";
import { CACHE_HIT, CACHE_MISS } from "../../../../lib/stats-cache";

export function GET(request: Request) {
  const summary = largeSetFidelity();
  const theme = themeOf(new URL(request.url).searchParams.get("theme"));
  const svg = summary && benchmarksChartSvg(summary.formats, theme, {
    text: `Large set: ${summary.documents.map(({ format, count }) => `${format.toUpperCase()} ${count.toLocaleString("en-US")}`).join(", ")} documents · commit ${summary.commit}`,
    link: summary.runUrl && summary.runId ? { href: summary.runUrl, label: `run ${summary.runId}` } : undefined,
  });
  if (!svg) return new Response(null, { status: 404, headers: { "Cache-Control": CACHE_MISS } });
  return new Response(svg, { headers: { "Content-Type": "image/svg+xml; charset=utf-8", "Cache-Control": CACHE_HIT } });
}
