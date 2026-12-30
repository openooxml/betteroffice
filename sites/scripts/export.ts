/** Splits the static export into one folder per host: dist/docx, dist/xlsx, dist/pptx. */
import { createHash } from "node:crypto";
import { cpSync, existsSync, mkdirSync, readFileSync, readdirSync, renameSync, rmSync, statSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { SITES, sitemap, type Site } from "../lib/sites";

const root = join(import.meta.dirname, "..");
const out = join(root, "out");
const dist = join(root, "dist");
const LARGEST_ASSET = 25 * 1024 * 1024;
const PART = 16 * 1024 * 1024;

const POLICY = [
  "default-src 'self'",
  "script-src 'self' 'unsafe-inline' 'wasm-unsafe-eval'",
  "style-src 'self' 'unsafe-inline'",
  "img-src 'self' blob: data:",
  "font-src 'self' blob: data:",
  "connect-src 'self' blob: data:",
  "worker-src 'self' blob:",
  "object-src 'none'",
  "base-uri 'self'",
  "form-action 'self'",
  "frame-ancestors 'self'",
].join("; ");

const HEADERS = `/*
  Content-Security-Policy: ${POLICY}
  Referrer-Policy: strict-origin-when-cross-origin
  Strict-Transport-Security: max-age=31536000
  X-Content-Type-Options: nosniff

/_next/static/*
  Cache-Control: public, max-age=31536000, immutable

/samples/*
  Cache-Control: public, max-age=86400

/img/*
  Cache-Control: public, max-age=86400
`;

/** The header allows inline scripts because it is one text for all pages; this tag allows only those of the page. */
function lockScripts(path: string) {
  const html = readFileSync(path, "utf8");
  const hashes = [...html.matchAll(/<script(?![^>]*\s(?:src=|type="application\/(?:ld\+)?json"))[^>]*>([\s\S]*?)<\/script>/g)].map(
    ([, code]) => `'sha256-${createHash("sha256").update(code!).digest("base64")}'`,
  );
  const policy = `script-src 'self' 'wasm-unsafe-eval' ${[...new Set(hashes)].join(" ")}`;
  if (!html.includes("<head>")) throw new Error(`${path} has no head`);
  writeFileSync(path, html.replace("<head>", `<head><meta http-equiv="Content-Security-Policy" content="${policy}"/>`));
}

/** Plain static files. Only a split engine needs the Worker that joins its parts. */
const deployment = (site: Site, split: boolean) => ({
  name: site.host.replace(".", "-"),
  compatibility_date: "2026-06-01",
  ...(split && { main: "../deploy/worker.js" }),
  assets: {
    directory: site.key,
    html_handling: "drop-trailing-slash",
    not_found_handling: "404-page",
    ...(split && { binding: "ASSETS", run_worker_first: ["/_next/static/media/*.wasm"] }),
  },
  routes: [{ pattern: site.host, custom_domain: true }],
});

const files = (folder: string): string[] =>
  readdirSync(folder, { recursive: true, encoding: "utf8" }).map((name) => join(folder, name)).filter((path) => statSync(path).isFile());

rmSync(dist, { recursive: true, force: true });
for (const site of SITES) {
  const target = join(dist, site.key);
  mkdirSync(target, { recursive: true });
  cpSync(join(out, site.key), target, { recursive: true });
  cpSync(join(out, `${site.key}.html`), join(target, "index.html"));
  cpSync(join(out, "_next"), join(target, "_next"), { recursive: true });
  cpSync(join(out, "img", site.key), join(target, "img", site.key), { recursive: true });
  cpSync(join(out, "img/icon.svg"), join(target, "img/icon.svg"));
  cpSync(join(out, "samples", site.key), join(target, "samples", site.key), { recursive: true });
  renameSync(join(target, "missing.html"), join(target, "404.html"));
  writeFileSync(join(target, "_headers"), HEADERS);
  // The static export of Next.js leaves out a sitemap.xml route that sits below a dynamic folder.
  writeFileSync(join(target, "sitemap.xml"), sitemap(site));

  const tooLarge = files(target).filter((path) => path.endsWith(".wasm") && statSync(path).size > LARGEST_ASSET);
  writeFileSync(join(dist, `${site.key}.json`), JSON.stringify(deployment(site, tooLarge.length > 0), null, 2) + "\n");
  for (const path of tooLarge) {
    const bytes = readFileSync(path);
    const count = Math.ceil(bytes.length / PART);
    writeFileSync(`${path}.parts`, String(count));
    for (let index = 0; index < count; index++) writeFileSync(`${path}.part${index}`, bytes.subarray(index * PART, (index + 1) * PART));
    rmSync(path);
  }

  const all = files(target);
  all.filter((path) => path.endsWith(".html")).forEach(lockScripts);
  const missing = [...site.pages.map(({ path }) => (path ? `${path}.html` : "index.html")), "robots.txt", "llms.txt", "sitemap.xml"].filter(
    (name) => !existsSync(join(target, name)),
  );
  const large = all.filter((path) => statSync(path).size > LARGEST_ASSET);
  if (missing.length || large.length || !readFileSync(join(target, "404.html"), "utf8").includes("This page does not exist")) {
    throw new Error(`${site.host}: missing ${missing.join(", ") || "none"}; over 25 MiB: ${large.join(", ") || "none"}`);
  }
  console.log(`${site.host}: ${all.length} files, ${(all.reduce((sum, path) => sum + statSync(path).size, 0) / 1e6).toFixed(1)} MB in dist/${site.key}`);
}
