export function GET(request: Request) {
  const { search } = new URL(request.url);
  return new Response(null, { status: 308, headers: { Location: "/api/charts/benchmarks.svg" + search } });
}
