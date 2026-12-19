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

type EsbuildResolveArgs = {
  path: string;
  importer: string;
  resolveDir: string;
  namespace: string;
  pluginData?: unknown;
};
type EsbuildResolveResult = {
  path?: string;
  namespace?: string;
  external?: boolean;
  pluginData?: unknown;
};
type EsbuildPluginBuild = {
  resolve(path: string, options: Omit<EsbuildResolveArgs, 'path'>): Promise<EsbuildResolveResult>;
  onResolve(options: { filter: RegExp }, callback: (args: EsbuildResolveArgs) => Promise<EsbuildResolveResult | undefined>): void;
};

/** esbuild twin for the tsup configs that have not moved to tsdown yet. */
export function packageBoundaryEsbuild(packageDirectory: string) {
  const directory = resolve(packageDirectory);
  const packages = dirname(directory);
  const root = dirname(packages);
  const self = basename(directory);
  const resolving = Symbol('package-boundary');

  return {
    name: 'package-boundary',
    setup(build: EsbuildPluginBuild) {
      build.onResolve({ filter: /.*/ }, async ({ path, ...args }) => {
        if (args.pluginData === resolving) return;
        const result = await build.resolve(path, { ...args, pluginData: resolving });
        if (result.pluginData === resolving) result.pluginData = args.pluginData;
        if (result.path && !result.external && result.namespace === 'file') {
          const target = relative(packages, result.path);
          const owner = target.split(sep)[0];
          if (!isAbsolute(target) && owner !== '..' && owner !== self && target.includes(sep)) {
            throw new Error(
              'Package boundary violation: ' + (relative(root, args.importer) || '<entry>') + ' imports ' + relative(root, result.path) + ' from another workspace package while bundling ' + self + '.'
            );
          }
        }
        return result;
      });
    },
  };
}
