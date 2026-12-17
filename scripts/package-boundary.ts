import { basename, dirname, isAbsolute, relative, resolve, sep } from 'node:path';

/** The slice of the Rolldown plugin context the boundary check needs. */
type ResolveContext = {
  resolve(source: string, importer?: string, options?: { skipSelf?: boolean }): Promise<{
    id: string;
    external?: boolean | 'absolute' | 'relative';
  } | null>;
};

/**
 * Rejects a build that reaches another workspace package by path.
 *
 * Dependencies stay external by name, so the only way into a sibling package is a relative path
 * that escapes the package directory. Checking every resolved id keeps that out of a published
 * bundle before it ships, and names both ends in the error.
 */
export function packageBoundary(packageDirectory: string) {
  const directory = resolve(packageDirectory);
  const packages = dirname(directory);
  const root = dirname(packages);
  const self = basename(directory);

  return {
    name: 'package-boundary',
    async resolveId(this: ResolveContext, source: string, importer: string | undefined) {
      // Declaration resolution walks type paths through tsconfig aliases, not bundled runtime code.
      if (importer !== undefined && /\.d\.[cm]?ts$/.test(importer)) return null;
      const result = await this.resolve(source, importer, { skipSelf: true });
      if (result === null || result.external || result.id.startsWith('\0')) return null;
      if (/\.d\.[cm]?ts$/.test(result.id)) return null;
      const target = relative(packages, result.id);
      const owner = target.split(sep)[0];
      if (!isAbsolute(target) && owner !== '..' && owner !== self && target.includes(sep)) {
        const from = importer === undefined ? '<entry>' : relative(root, importer) || '<entry>';
        throw new Error(
          'Package boundary violation: ' + from + ' imports ' + relative(root, result.id) + ' from another workspace package while bundling ' + self + '.'
        );
      }
      return null;
    },
  };
}
