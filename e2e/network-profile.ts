import type { Page } from 'playwright/test';

export interface ResourceEntry {
  name: string;
  initiatorType: string;
  transferSize?: number;
  encodedBodySize?: number;
  decodedBodySize?: number;
}

export interface NetworkProfile {
  /** Number of resource entries observed for the open. */
  requests: number;
  /** Sum of `transferSize`, i.e. bytes that crossed the socket. */
  transferBytes: number;
  cachedRequests: number;
  /** Encoded body bytes served from cache. */
  cachedBytes: number;
  opaqueRequests: number;
  truncated: boolean;
  /** Wire bytes per category (`js`, `wasm`, `fonts`, `css`, `api`, `other`). */
  byCategory: Record<string, number>;
  /** Heaviest resources, descending, at most `largestLimit`. */
  largest: { url: string; transferBytes: number }[];
  /** Same URL transferred more than once in one open. */
  duplicateRequests: { url: string; count: number }[];
  /** Large text assets whose encoded and decoded sizes are nearly equal. */
  identityAssets: { url: string; transferBytes: number; encodedBytes: number; decodedBytes: number }[];
  /** One shared runtime file reached through two different URLs. */
  sharedModules: { name: string; urls: string[] }[];
}

export interface ProfileOptions {
  /** Decoded size at which an asset is large enough that compression matters. */
  identityMinBytes?: number;
  /** `encodedBodySize / decodedBodySize` above this means "served uncompressed". */
  identityRatio?: number;
  /** Filenames of runtimes that must exist once per page. */
  sharedRuntime?: RegExp;
  /** Path fragments whose duplicate requests are expected and uninteresting. */
  allowDuplicates?: RegExp;
  largestLimit?: number;
  truncated?: boolean;
}

/** Runtimes that break (or merely cost) when two copies are alive. */
const DEFAULT_SHARED_RUNTIME =
  /^(?:react|react-dom|react-dom-client|reactstack|scheduler|yjs|lib0|mermaid|katex|prosemirror-[a-z]+)\.(?:m?js)$/i;

const TEXT_ASSET = /\.(?:m?js|css|json|html|wasm)$/i;
const LOCAL_RESOURCE = /^(?:blob|data):/i;
const BUFFER_FULL_MARK = 'betteroffice-resource-timing-buffer-full';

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

function finiteSize(value: number | undefined): number {
  return value !== undefined && Number.isFinite(value) ? value : 0;
}

function matches(pattern: RegExp, value: string): boolean {
  pattern.lastIndex = 0;
  return pattern.test(value);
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
    truncated = false,
  } = options;

  const byCategory: Record<string, number> = {};
  const counts = new Map<string, number>();
  const shared = new Map<string, Set<string>>();
  const transfers: NetworkProfile['largest'] = [];
  const identityAssets: NetworkProfile['identityAssets'] = [];
  let transferBytes = 0;
  let cachedRequests = 0;
  let cachedBytes = 0;
  let opaqueRequests = 0;

  for (const entry of entries) {
    const transferSize = finiteSize(entry.transferSize);
    const encodedBodySize = finiteSize(entry.encodedBodySize);
    const decodedBodySize = finiteSize(entry.decodedBodySize);

    transferBytes += transferSize;
    const category = categoryOf(entry);
    byCategory[category] = (byCategory[category] ?? 0) + transferSize;

    if (transferSize > 0) {
      transfers.push({ url: entry.name, transferBytes: transferSize });
    }
    if (!LOCAL_RESOURCE.test(entry.name)) {
      if (transferSize > 0) {
        const url = entry.name.replace(/#.*/, '');
        counts.set(url, (counts.get(url) ?? 0) + 1);
      } else if (transferSize === 0 && encodedBodySize > 0) {
        cachedRequests++;
        cachedBytes += encodedBodySize;
      } else if (transferSize === 0 && encodedBodySize === 0 && decodedBodySize === 0) {
        opaqueRequests++;
      }
    }

    const base = basenameOf(entry.name);
    if (matches(sharedRuntime, base)) {
      const urls = shared.get(base) ?? new Set<string>();
      urls.add(entry.name);
      shared.set(base, urls);
    }

    if (
      TEXT_ASSET.test(pathOf(entry.name)) &&
      transferSize > 0 &&
      encodedBodySize > 0 &&
      decodedBodySize > 0 &&
      decodedBodySize >= identityMinBytes &&
      encodedBodySize / decodedBodySize > identityRatio
    ) {
      identityAssets.push({
        url: entry.name,
        transferBytes: transferSize,
        encodedBytes: encodedBodySize,
        decodedBytes: decodedBodySize,
      });
    }
  }

  const duplicateRequests = [...counts.entries()]
    .filter(
      ([url, count]) => count > 1 && !(allowDuplicates && matches(allowDuplicates, pathOf(url)))
    )
    .map(([url, count]) => ({ url, count }))
    .sort((left, right) => right.count - left.count || left.url.localeCompare(right.url));

  const sharedModules = [...shared.entries()]
    .filter(([, urls]) => urls.size > 1)
    .map(([name, urls]) => ({ name, urls: [...urls].sort() }));

  const largest = transfers
    .sort((left, right) => right.transferBytes - left.transferBytes)
    .slice(0, largestLimit);

  return {
    requests: entries.length,
    transferBytes,
    cachedRequests,
    cachedBytes,
    opaqueRequests,
    truncated,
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
  if (profile.truncated) violations.push('resource timing buffer filled; profile truncated');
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
      `served uncompressed: ${pathOf(asset.url)} ${kilobytes(asset.encodedBytes)} of ${kilobytes(asset.decodedBytes)}`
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
    `, ${profile.cachedRequests} cache hits (${kilobytes(profile.cachedBytes)}), ${profile.opaqueRequests} opaque` +
    (largest ? `; heaviest ${largest}` : '')
  );
}

export async function prepareNetworkProfile(page: Page): Promise<void> {
  await page.addInitScript((bufferFullMark) => {
    performance.setResourceTimingBufferSize(10_000);
    performance.addEventListener('resourcetimingbufferfull', () => performance.mark(bufferFullMark), {
      once: true,
    });
  }, BUFFER_FULL_MARK);
}

function readResourceEntries(): ResourceEntry[] {
  return performance.getEntriesByType('resource').map((entry) => {
    const timing = entry as PerformanceResourceTiming;
    return {
      name: timing.name,
      initiatorType: timing.initiatorType,
      transferSize: timing.transferSize,
      encodedBodySize: timing.encodedBodySize,
      decodedBodySize: timing.decodedBodySize,
    };
  });
}

export async function collectNetworkProfile(
  page: Page,
  options: ProfileOptions = {}
): Promise<NetworkProfile> {
  await page.evaluate(async () => {
    const startedAt = performance.now();
    const deadline = startedAt + 15_000;
    let settleAt = startedAt + 1_000;
    let count = performance.getEntriesByType('resource').length;
    while (true) {
      const remaining = Math.min(settleAt, deadline) - performance.now();
      if (remaining <= 0) break;
      await new Promise<void>((resolve) => setTimeout(resolve, Math.min(100, remaining)));
      const currentCount = performance.getEntriesByType('resource').length;
      if (currentCount !== count) {
        count = currentCount;
        settleAt = performance.now() + 1_000;
      }
    }
  });

  const [entries, truncated, workerEntries] = await Promise.all([
    page.evaluate(readResourceEntries),
    page.evaluate((mark) => performance.getEntriesByName(mark, 'mark').length > 0, BUFFER_FULL_MARK),
    Promise.all(
      page.workers().map(async (worker) => {
        try {
          return await worker.evaluate(readResourceEntries);
        } catch {
          return [];
        }
      })
    ),
  ]);
  return profileResources([...entries, ...workerEntries.flat()], { ...options, truncated });
}

function kilobytes(bytes: number): string {
  return bytes >= 1024 * 1024
    ? `${(bytes / (1024 * 1024)).toFixed(2)} MB`
    : `${Math.round(bytes / 1024)} kB`;
}
