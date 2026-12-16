import { expect, test } from 'bun:test';
import { readdirSync, readFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { build } from 'tsdown';
import { packageBoundary } from './package-boundary';

const packages = resolve(import.meta.dir, '../packages');
const reactPackages = readdirSync(packages, { withFileTypes: true })
  .filter((entry) => entry.isDirectory() && entry.name.endsWith('-react'))
  .map((entry) => entry.name);
type BoundaryPlugin = ReturnType<typeof packageBoundary>;
type ResolveContext = {
  resolve(source: string, importer?: string, options?: { skipSelf?: boolean }): Promise<{ id: string; external?: boolean } | null>;
};

/** A resolve context that mirrors Rolldown: external names stay external, the rest resolve on disk. */
function context(directory: string, external: string[]): ResolveContext {
  const isExternal = (path: string) => external.some((name) => path === name || path.startsWith(name + '/'));
  return {
    async resolve(source, importer) {
      if (isExternal(source)) return { id: source, external: true };
      try {
        return { id: Bun.resolveSync(source, importer ? dirname(importer) : directory), external: false };
      } catch {
        return null;
      }
    },
  };
}

function run(plugin: BoundaryPlugin, ctx: ResolveContext, source: string, importer?: string) {
  return plugin.resolveId.call(ctx as never, source, importer);
}

test('the shared font CDN modules resolve inside the PPTX package boundary', async () => {
  const directory = join(packages, 'pptx');
  const plugin = packageBoundary(directory);
  const ctx = context(directory, []);
  for (const name of ['fontCdn.ts', 'fontCdnRuntime.ts']) {
    const importer = resolve(directory, '../../shared/office-session', name);
    const source = readFileSync(importer, 'utf8');
    for (const [, path] of source.matchAll(/\bfrom\s+['"]([^'"]+)['"]/g)) {
      await run(plugin, ctx, path!, importer);
    }
  }
});

test('a relative import into a sibling workspace package is a boundary violation', async () => {
  const directory = join(packages, 'docx-react');
  const plugin = packageBoundary(directory);
  const ctx = context(directory, ['react']);
  const importer = join(directory, 'src/index.ts');
  await expect(run(plugin, ctx, '../../fonts/src/index.ts', importer)).rejects.toThrow(
    /Package boundary violation: packages\/docx-react\/src\/index\.ts imports packages\/fonts\/src\/index\.ts/,
  );
  await expect(run(plugin, ctx, './editor', importer)).resolves.toBeNull();
});

for (const name of reactPackages) {
  test(`${name} bundles without sibling package sources`, async () => {
    const directory = join(packages, name);
    const module = await import(pathToFileURL(join(directory, 'tsdown.config.ts')).href);
    const config = (module.library ?? module.default) as Record<string, unknown>;
    const outputs = await build({ ...config, cwd: directory, dts: false, write: false, report: false, logLevel: 'error' } as never);
    expect(outputs).toBeTruthy();
  });
}
