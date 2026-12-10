/**
 * Network profile of one editor open — the "cache reuse" instrument listed as an
 * open measurement in the performance roadmap (#2967).
 *
 * Resource Timing is the only place that reports what the browser actually
 * received, so it is the only place these four regressions are visible: a URL
 * fetched twice in one load, one module reached through two different URLs (the
 * two-copies-of-React failure), a large text asset crossing the wire uncompressed,
 * and the byte weight each category contributes to a first open.
 *
 * The reduction is a pure function of the entries, so it is unit-tested without a
 * browser (`e2e/network-profile.test.ts`) and the Playwright layer only has to
 * hand it `performance.getEntriesByType('resource')`.
 */
import type { Page } from 'playwright/test';

export interface ResourceEntry {
  name: string;
  initiatorType: string;
  transferSize: number;
  encodedBodySize: number;
  decodedBodySize: number;
}

export interface NetworkProfile {
  /** Number of resource entries observed for the open. */
  requests: number;
  /** Sum of `transferSize`, i.e. bytes that crossed the socket. */
  transferBytes: number;
  /** Wire bytes per category (`js`, `wasm`, `fonts`, `css`, `api`, `other`). */
  byCategory: Record<string, number>;
  /** Heaviest resources, descending, at most `largestLimit`. */
  largest: { url: string; transferBytes: number }[];
  /** Same URL requested more than once in one open. */
  duplicateRequests: { url: string; count: number }[];
  /** Large text assets whose transfer size is ~their decoded size: served identity. */
  identityAssets: { url: string; transferBytes: number; decodedBytes: number }[];
  /** One shared runtime file reached through two different URLs. */
  sharedModules: { name: string; urls: string[] }[];
}

export interface ProfileOptions {
  /** Decoded size at which an asset is large enough that compression matters. */
  identityMinBytes?: number;
  /** `transferSize / decodedBodySize` above this means "served uncompressed". */
  identityRatio?: number;
  /** Filenames of runtimes that must exist once per page. */
  sharedRuntime?: RegExp;
  /** Path fragments whose duplicate requests are expected and uninteresting. */
  allowDuplicates?: RegExp;
  largestLimit?: number;
}

/** Runtimes that break (or merely cost) when two copies are alive. */
const DEFAULT_SHARED_RUNTIME =
  /^(?:react|react-dom|react-dom-client|reactstack|scheduler|yjs|lib0|mermaid|katex|prosemirror-[a-z]+)\.(?:m?js)$/i;

const TEXT_ASSET = /\.(?:m?js|css|json|html|wasm)$/i;

function pathOf(url: string): string {
  try {
    return new URL(url).pathname;
  } catch {
    return url;
  }
}

function categoryOf(entry: ResourceEntry): string {
  const path = pathOf(entry.name);
  const ext = path.slice(path.lastIndexOf('.')).toLowerCase();
  if (ext === '.wasm') return 'wasm';
  if (['.ttf', '.otf', '.woff', '.woff2', '.zst'].includes(ext)) return 'fonts';
  if (ext === '.css') return 'css';
  if (ext === '.mjs' || ext === '.js') return 'js';
  if (path.startsWith('/api/')) return 'api';
  return 'other';
}

function basenameOf(url: string): string {
  const path = pathOf(url);
  return path.slice(path.lastIndexOf('/') + 1);
}

export function profileResources(
  entries: readonly ResourceEntry[],
  options: ProfileOptions = {}
): NetworkProfile {
  const {
    identityMinBytes = 20_000,
    identityRatio = 0.9,
    sharedRuntime = DEFAULT_SHARED_RUNTIME,
    allowDuplicates,
    largestLimit = 8,
  } = options;

  const byCategory: Record<string, number> = {};
  const counts = new Map<string, number>();
  const shared = new Map<string, Set<string>>();
  const identityAssets: NetworkProfile['identityAssets'] = [];
  let transferBytes = 0;

  for (const entry of entries) {
    transferBytes += entry.transferSize;
    const category = categoryOf(entry);
    byCategory[category] = (byCategory[category] ?? 0) + entry.transferSize;

    counts.set(entry.name, (counts.get(entry.name) ?? 0) + 1);

    const base = basenameOf(entry.name);
    if (sharedRuntime.test(base)) {
      const urls = shared.get(base) ?? new Set<string>();
      urls.add(entry.name);
      shared.set(base, urls);
    }

    // `transferSize` carries the response headers too, so a ratio just under 1 is
    // still identity; a compressed asset sits far below it.
    if (
      TEXT_ASSET.test(pathOf(entry.name)) &&
      entry.decodedBodySize >= identityMinBytes &&
      entry.transferSize > 0 &&
      entry.transferSize / entry.decodedBodySize > identityRatio
    ) {
      identityAssets.push({
        url: entry.name,
        transferBytes: entry.transferSize,
        decodedBytes: entry.decodedBodySize,
      });
    }
  }

  const duplicateRequests = [...counts.entries()]
    .filter(([url, count]) => count > 1 && !(allowDuplicates?.test(pathOf(url)) ?? false))
    .map(([url, count]) => ({ url, count }))
    .sort((left, right) => right.count - left.count || left.url.localeCompare(right.url));

  const sharedModules = [...shared.entries()]
    .filter(([, urls]) => urls.size > 1)
    .map(([name, urls]) => ({ name, urls: [...urls].sort() }));

  const largest = [...entries]
    .filter((entry) => entry.transferSize > 0)
    .sort((left, right) => right.transferSize - left.transferSize)
    .slice(0, largestLimit)
    .map((entry) => ({ url: entry.name, transferBytes: entry.transferSize }));

  return {
    requests: entries.length,
    transferBytes,
    byCategory,
    largest,
    duplicateRequests,
    identityAssets,
    sharedModules,
  };
}

/**
 * Every finding as one line, or `[]` when the open is clean. Callers decide
 * whether that fails a test or is written into a report.
 */
export function deliveryViolations(profile: NetworkProfile): string[] {
  const violations: string[] = [];
  for (const duplicate of profile.duplicateRequests) {
    violations.push(`duplicate request: ${pathOf(duplicate.url)} ×${duplicate.count}`);
  }
  for (const module of profile.sharedModules) {
    violations.push(
      `shared runtime loaded twice: ${module.name} via ${module.urls.map(pathOf).join(' , ')}`
    );
  }
  for (const asset of profile.identityAssets) {
    violations.push(
      `served uncompressed: ${pathOf(asset.url)} ${kilobytes(asset.transferBytes)} of ${kilobytes(asset.decodedBytes)}`
    );
  }
  return violations;
}

/** One-line summary for a test report or a CI log. */
export function describeProfile(profile: NetworkProfile, limit = 8): string {
  const categories = Object.entries(profile.byCategory)
    .sort((left, right) => right[1] - left[1])
    .map(([category, bytes]) => `${category} ${kilobytes(bytes)}`)
    .join(', ');
  const largest = profile.largest
    .slice(0, limit)
    .map((entry) => `${basenameOf(entry.url)} ${kilobytes(entry.transferBytes)}`)
    .join(', ');
  return (
    `${profile.requests} requests, ${kilobytes(profile.transferBytes)} on the wire` +
    (categories ? ` (${categories})` : '') +
    (largest ? `; heaviest ${largest}` : '')
  );
}

/** Reads the profile of everything the page has fetched so far. */
export async function collectNetworkProfile(
  page: Page,
  options: ProfileOptions = {}
): Promise<NetworkProfile> {
  const entries = await page.evaluate(() =>
    performance.getEntriesByType('resource').map((entry) => {
      const timing = entry as PerformanceResourceTiming;
      return {
        name: timing.name,
        initiatorType: timing.initiatorType,
        transferSize: timing.transferSize ?? 0,
        encodedBodySize: timing.encodedBodySize ?? 0,
        decodedBodySize: timing.decodedBodySize ?? 0,
      };
    })
  );
  return profileResources(entries, options);
}

function kilobytes(bytes: number): string {
  return bytes >= 1024 * 1024
    ? `${(bytes / (1024 * 1024)).toFixed(2)} MB`
    : `${Math.round(bytes / 1024)} kB`;
}
