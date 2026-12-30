import { readFileSync, readdirSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { fetchRegistry } from './registry-fetch.mjs';

export const NATIVE_PACKAGES = [
  'bindings/docx-native',
  'bindings/pptx-native',
  'bindings/xlsx-native'
];

function bindingName(path) {
  return path.replace(/^bindings\//, '').replace(/-native$/, '');
}

export const NATIVE_FORMATS = NATIVE_PACKAGES.map(bindingName);

function manifest(path) {
  return JSON.parse(readFileSync(new URL(`../${path}/package.json`, import.meta.url), 'utf8'));
}

export function bindingVersion(path) {
  return manifest(path).version;
}

export function validateNativeVersions() {
  for (const path of NATIVE_PACKAGES) {
    const root = manifest(path);
    const version = root.version;
    if (root.private !== true) {
      throw new Error(`${path} must be private`);
    }
    if (bindingVersion(`packages/${bindingName(path)}`) !== version) {
      throw new Error(`${path} must match its core package version`);
    }
    for (const identity of readdirSync(new URL(`../${path}/npm`, import.meta.url))) {
      const platform = manifest(`${path}/npm/${identity}`);
      if (platform.private === true) {
        throw new Error(`${path}/npm/${identity} must be public`);
      }
      if (platform.version !== version) {
        throw new Error(`${path}/npm/${identity} must match ${version}`);
      }
    }
  }
}

export function platformPackageVersions() {
  return NATIVE_PACKAGES.flatMap((path) =>
    readdirSync(new URL(`../${path}/npm`, import.meta.url)).map((identity) => {
      const platform = manifest(`${path}/npm/${identity}`);
      return { name: platform.name, version: platform.version };
    })
  );
}

export async function pendingPublishNames({ fetchImpl = fetch } = {}) {
  const pending = [];
  const missing = [];
  for (const path of NATIVE_PACKAGES) {
    const root = manifest(path);
    const packages = [
      root,
      ...readdirSync(new URL(`../${path}/npm`, import.meta.url)).map((identity) =>
        manifest(`${path}/npm/${identity}`)
      )
    ];
    for (const { name } of packages) {
      const isRoot = name === root.name;
      const metadata = await fetchRegistry(`https://registry.npmjs.org/${encodeURIComponent(name)}`, {
        headers: { Accept: 'application/vnd.npm.install-v1+json' },
        readBody: isRoot,
        fetchImpl
      }).catch((error) => {
        throw new Error(`cannot read npm for ${name}: ${error.message}`, { cause: error });
      });
      if (metadata === null) {
        missing.push(name);
        continue;
      }
      if (isRoot && !(root.version in (metadata.versions ?? {}))) pending.push(bindingName(path));
    }
  }
  if (missing.length > 0) {
    throw new Error(
      `Missing npm packages: ${missing.join(', ')}. They must be published by hand first ` +
        '(RELEASING.md, "Native packages"), because Trusted Publishing cannot create a package.'
    );
  }
  return pending;
}

/** Whether npm has this checkout's version of one format: its root and every platform package. */
export async function versionIsOnline(format, { fetchImpl = fetch } = {}) {
  const path = NATIVE_PACKAGES[NATIVE_FORMATS.indexOf(format)];
  if (!path) throw new Error(`unknown native format ${format}`);
  const platforms = readdirSync(new URL(`../${path}/npm`, import.meta.url));
  for (const { name, version } of [manifest(path), ...platforms.map((identity) => manifest(`${path}/npm/${identity}`))]) {
    const metadata = await fetchRegistry(`https://registry.npmjs.org/${encodeURIComponent(name)}`, {
      headers: { Accept: 'application/vnd.npm.install-v1+json' },
      fetchImpl
    });
    if (!(version in (metadata?.versions ?? {}))) return false;
  }
  return true;
}

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  const [mode, ...rest] = process.argv.slice(2);
  if (rest.length !== (mode === '--online' ? 1 : 0) || !['--paths', '--pending', '--online'].includes(mode)) {
    console.error('native-bindings.mjs: expected --paths, --pending or --online <format>');
    process.exit(2);
  }
  if (mode === '--paths') console.log(NATIVE_PACKAGES.join('\n'));
  if (mode === '--pending') console.log(JSON.stringify(await pendingPublishNames()));
  if (mode === '--online') console.log(await versionIsOnline(rest[0]));
}
