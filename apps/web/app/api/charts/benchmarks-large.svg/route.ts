export function GET(request: Request) {
  const url = new URL(request.url);
  url.pathname = "/api/charts/benchmarks.svg";
  return Response.redirect(url, 308);
}
