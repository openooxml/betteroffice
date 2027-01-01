// Drives the wasm-pack builds vendored into packages/*/src/wasm/generated. The
// predev/prebuild hooks, the package build scripts and CI each invoke these back
// to back, and wasm-pack rewrites its output unconditionally, so every module is
// fingerprinted: its wasm-opt pass alone costs minutes under the workspace's
// `lto = true` release profile.
import { spawnSync } from 'node:child_process';
import { createHash, type Hash } from 'node:crypto';
import { copyFile, mkdir, readdir, readFile, rm, stat, writeFile } from 'node:fs/promises';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

export interface WasmModule {
  /** Directory under crates/. */
  crate: string;
  /** wasm-bindgen artifact base name. */
  name: string;
  /** Destination for the vendored output, relative to the repo root. */
  generated: string;
  /** Flags passed through to cargo. */
  cargoArgs?: string[];
  variant?: string;
}

// `source` is what wasm-pack left in target/, `vendored` what was copied into the
// package. Both are recorded so a target/ restored from a CI cache can be
// re-vendored — the expensive part is wasm-opt, not the copy.
interface Stamp {
  key: string;
  source: Record<string, string>;
  vendored: Record<string, string>;
}

const WASM_PACK_VERSION = '0.15.0';
/** Cloudflare Workers and Pages refuse a static file above 25 MiB. */
const MAX_WASM_BYTES = 26_214_400;
const root = resolve(dirname(fileURLToPath(import.meta.url)), '..');

/**
 * Stops a build whose module some hosts refuse. Canary and demo builds set
 * BETTEROFFICE_LARGE_WASM=warn and go on. CI splits the crates for a faster
 * build, which makes its modules larger than the published ones: not checked.
 */
export function checkHostLimit(file: string, size: number, env = process.env): void {
  if (Number(env.CARGO_PROFILE_RELEASE_CODEGEN_UNITS || 1) !== 1 || size <= MAX_WASM_BYTES) return;
  const message = `${file} has ${size} bytes, more than the ${MAX_WASM_BYTES} Cloudflare accepts for one file`;
  if (env.BETTEROFFICE_LARGE_WASM !== 'warn') throw new Error(message);
  console.warn(`::warning::${message}`);
}

/** `<tool> --version`; throws `missing` when the tool is not on PATH. */
function toolVersion(tool: string, missing: string): string {
  const version = spawnSync(tool, ['--version'], { encoding: 'utf8' });
  const versionErrorCode =
    version.error && 'code' in version.error && typeof version.error.code === 'string'
      ? version.error.code
      : undefined;
  if (versionErrorCode === 'ENOENT') throw new Error(missing);
  if (version.status !== 0) process.exit(version.status ?? 1);
  return version.stdout.trim();
}

export function requireWasmPack(): void {
  const version = toolVersion(
    'wasm-pack',
    `wasm-pack ${WASM_PACK_VERSION} is required; install it with cargo install wasm-pack --version ${WASM_PACK_VERSION} --locked`
  );
  if (version !== `wasm-pack ${WASM_PACK_VERSION}`) {
    throw new Error(`expected wasm-pack ${WASM_PACK_VERSION}, got ${version}`);
  }
}

/** wasm-pack downloads a 91MB binaryen release mid-build whenever wasm-opt is
 * missing, so requiring it up front is what keeps the build off the network. */
export function requireWasmOpt(): string {
  return toolVersion(
    'wasm-opt',
    'wasm-opt is required; install binaryen with `brew install binaryen`, `apt-get install binaryen`, or from https://github.com/WebAssembly/binaryen/releases'
  );
}

async function hashTree(hash: Hash, dir: string, prefix: string): Promise<void> {
  const entries = await readdir(dir, { withFileTypes: true });
  entries.sort((left, right) => (left.name < right.name ? -1 : 1));
  for (const entry of entries) {
    const path = join(dir, entry.name);
    if (entry.isDirectory()) {
      await hashTree(hash, path, `${prefix}${entry.name}/`);
      continue;
    }
    hash.update(`${prefix}${entry.name}\0`);
    hash.update(await readFile(path));
  }
}

// Everything cargo lets you redirect codegen with from outside the manifest.
// CARGO_ENCODED_RUSTFLAGS takes precedence over RUSTFLAGS, and any
// CARGO_PROFILE_* override rewrites the release profile the wasm is built under.
const CODEGEN_ENV = [
  'RUSTFLAGS',
  'CARGO_ENCODED_RUSTFLAGS',
  'CARGO_BUILD_RUSTFLAGS',
  'CARGO_TARGET_WASM32_UNKNOWN_UNKNOWN_RUSTFLAGS',
  'BETTEROFFICE_DOCX_TEST_NESTING_DEPTH',
];

/** Digest of every input the emitted wasm depends on: the crates, the workspace
 * manifest (release profiles), the toolchain, the optimizer, the cargo environment
 * and these scripts. Shared by every module, so it doubles as the CI cache key. */
export async function sourcesFingerprint(): Promise<string> {
  const hash = createHash('sha256');
  // `stable` moves, so the toolchain has to be part of the identity.
  const rustc = spawnSync('rustc', ['-vV'], { encoding: 'utf8' });
  if (rustc.status !== 0) throw new Error(`rustc -vV failed: ${rustc.error?.message ?? rustc.stderr}`);
  hash.update(rustc.stdout);
  hash.update(`${WASM_PACK_VERSION}\0`);
  hash.update(`${requireWasmOpt()}\0`);
  const overrides = Object.keys(process.env)
    .filter((name) => name.startsWith('CARGO_PROFILE_'))
    .sort();
  for (const name of [...CODEGEN_ENV, ...overrides]) {
    hash.update(`${name}=${process.env[name] ?? ''}\0`);
  }
  for (const file of ['Cargo.toml', 'Cargo.lock', '.cargo/config.toml']) {
    hash.update(`${file}\0`);
    hash.update(await readFile(resolve(root, file)).catch(() => Buffer.alloc(0)));
  }
  await hashTree(hash, resolve(root, 'crates'), 'crates/');
  const scripts = resolve(root, 'scripts');
  const names = (await readdir(scripts)).filter((name) => name.includes('wasm')).sort();
  for (const name of names) {
    hash.update(`scripts/${name}\0`);
    hash.update(await readFile(join(scripts, name)));
  }
  return hash.digest('hex');
}

async function digest(path: string): Promise<string | null> {
  const bytes = await readFile(path).catch(() => null);
  return bytes ? createHash('sha256').update(bytes).digest('hex') : null;
}

async function hashAll(dir: string, files: string[]): Promise<Record<string, string>> {
  const hashes: Record<string, string> = {};
  for (const file of files) hashes[file] = (await digest(resolve(dir, file))) as string;
  return hashes;
}

async function intact(dir: string, expected: Record<string, string> | undefined): Promise<boolean> {
  const entries = Object.entries(expected ?? {});
  if (entries.length === 0) return false;
  for (const [file, hash] of entries) {
    if ((await digest(resolve(dir, file))) !== hash) return false;
  }
  return true;
}

/** Whether `dest` still holds what `vendored` records; the module in place meets the limit like a new one. */
export async function vendoredCurrent(
  dest: string,
  name: string,
  vendored: Record<string, string> | undefined,
  env = process.env
): Promise<boolean> {
  if (!(await intact(dest, vendored))) return false;
  const file = `${name}_bg.wasm`;
  checkHostLimit(file, (await stat(resolve(dest, file))).size, env);
  return true;
}

const EXPORT_DECLARATION = /^\s*(?:readonly|export const) ([\w$]+): .*;$/;

/**
 * Sorts the raw wasm exports a wasm-bindgen declaration file lists (the
 * `InitOutput` members, or the consts of a `_bg.wasm.d.ts`) by name. wasm-bindgen
 * lists them in the compiler's symbol order, which shifts between toolchains.
 */
export function sortWasmExportDeclarations(text: string): string {
  const lines = text.split('\n');
  const open = lines.indexOf('export interface InitOutput {');
  const start = open >= 0 ? open + 1 : lines.findIndex((line) => EXPORT_DECLARATION.test(line));
  let end = Math.max(start, 0);
  while (end < lines.length && EXPORT_DECLARATION.test(lines[end])) end += 1;
  const rest = lines.slice(end);
  if (
    start < 0 ||
    end === start ||
    (open >= 0 ? rest[0] !== '}' : rest.some((line) => EXPORT_DECLARATION.test(line)))
  ) {
    throw new Error('unexpected wasm-bindgen declaration layout');
  }
  const name = (line: string): string => EXPORT_DECLARATION.exec(line)?.[1] ?? '';
  const sorted = lines
    .slice(start, end)
    .sort((a, b) => (name(a) < name(b) ? -1 : name(a) > name(b) ? 1 : 0));
  return [...lines.slice(0, start), ...sorted, ...rest].join('\n');
}

/** Builds every module whose inputs or vendored output changed. */
export async function buildWasmModules(modules: WasmModule[]): Promise<void> {
  requireWasmPack();
  const sources = await sourcesFingerprint();

  for (const { crate, name, generated, cargoArgs = [], variant } of modules) {
    const dest = resolve(root, generated);
    const buildName = variant ? `${crate}-${variant}` : crate;
    const output = resolve(root, 'target/wasm-pack', buildName);
    const stamp = resolve(root, 'target/wasm-pack', `${buildName}.json`);
    const files = [`${name}.js`, `${name}.d.ts`, `${name}_bg.wasm`, `${name}_bg.wasm.d.ts`];
    const key = createHash('sha256')
      .update(sources)
      .update(`\0${crate}\0${name}\0${cargoArgs.join(' ')}`)
      .digest('hex');

    const recorded: Stamp | null = await readFile(stamp, 'utf8')
      .then((text) => JSON.parse(text))
      .catch(() => null);
    const current = recorded?.key === key;
    if (current && (await vendoredCurrent(dest, name, recorded?.vendored))) {
      console.log(`[wasm] ${buildName}: up to date`);
      continue;
    }

    if (current && (await intact(output, recorded?.source))) {
      console.log(`[wasm] ${buildName}: vendoring the cached build`);
    } else {
      await rm(output, { recursive: true, force: true });
      // --locked must ride with the cargo pass-through: wasm-pack forwards its
      // own trailing args verbatim once a `--` section exists, and cargo rejects
      // a stray `--` marker.
      const build = spawnSync(
        'wasm-pack',
        [
          'build',
          resolve(root, 'crates', crate),
          '--release',
          '--target',
          'web',
          '--out-name',
          name,
          '--out-dir',
          output,
          ...(cargoArgs.length ? ['--', ...cargoArgs] : ['--locked']),
        ],
        { stdio: 'inherit' }
      );
      if (build.status !== 0) process.exit(build.status ?? 1);
    }

    const { size } = await stat(resolve(output, `${name}_bg.wasm`));
    checkHostLimit(`${name}_bg.wasm`, size);

    await mkdir(dest, { recursive: true });
    const glue = await readFile(resolve(output, `${name}.js`), 'utf8');
    const fallback = `module_or_path = new URL('${name}_bg.wasm', import.meta.url);`;
    if (!glue.includes(fallback)) throw new Error(`wasm-pack glue fallback changed (${name})`);
    await writeFile(
      resolve(dest, `${name}.js`),
      glue.replace(fallback, `throw new Error('${crate} requires an explicit module or URL');`)
    );
    await copyFile(resolve(output, `${name}_bg.wasm`), resolve(dest, `${name}_bg.wasm`));
    for (const file of [`${name}.d.ts`, `${name}_bg.wasm.d.ts`]) {
      const declarations = await readFile(resolve(output, file), 'utf8');
      await writeFile(resolve(dest, file), sortWasmExportDeclarations(declarations));
    }

    await mkdir(dirname(stamp), { recursive: true });
    await writeFile(
      stamp,
      JSON.stringify({
        key,
        source: await hashAll(output, files),
        vendored: await hashAll(dest, files),
      } satisfies Stamp)
    );
  }
}
