import { execFile, spawn } from 'node:child_process';
import { createHash } from 'node:crypto';
import { copyFile, mkdir, readFile, writeFile } from 'node:fs/promises';
import { resolve } from 'node:path';
import { promisify } from 'node:util';

const execute = promisify(execFile);
const [format, sourceArg, outputArg] = process.argv.slice(2);
if (!['xlsx', 'xlsx-print', 'pptx'].includes(format) || !sourceArg || !outputArg)
  throw new Error('usage: build-format.mjs xlsx|xlsx-print|pptx source-checkout output-directory');
const source = resolve(sourceArg);
const output = resolve(outputArg);
const build = resolve(output, 'build');
await mkdir(resolve(build, 'src'), { recursive: true });
await copyFile(new URL(`./native/${format}.rs`, import.meta.url), resolve(build, 'src/main.rs'));
await copyFile(resolve(source, 'Cargo.lock'), resolve(build, 'Cargo.lock'));
if (format === 'xlsx-print')
  await copyFile(
    resolve(source, 'crates/xlsx-raster/assets/Carlito-Regular.ttf'),
    resolve(build, 'src/Carlito-Regular.ttf'),
  );
const pngTarget = format === 'pptx' &&
  /pub fn render_png\(\s*&self,\s*target: PngTarget/.test(await readFile(resolve(source, 'crates/betteroffice-pptx/src/render.rs'), 'utf8'));
const binaryName = format === 'xlsx-print' ? 'xlsx-print-bench' : `${format}-native-bench`;
const printManifest = () => `[package]
name = "xlsx-print-bench"
version = "0.0.0"
edition = "2024"
publish = false

[workspace]

[dependencies]
betteroffice-fonts = { path = ${JSON.stringify(resolve(source, 'crates/betteroffice-fonts'))}, features = ["fonts-latin", "fonts-intl", "fonts-cjk"] }
betteroffice-xlsx = { path = ${JSON.stringify(resolve(source, 'crates/betteroffice-xlsx'))}, default-features = false, features = ["raster"] }
ooxml-opc = { package = "betteroffice-opc", path = ${JSON.stringify(resolve(source, 'crates/ooxml-opc'))} }
ooxml-text = { package = "betteroffice-ooxml-text", path = ${JSON.stringify(resolve(source, 'crates/ooxml-text'))} }
xlsx-parse = { package = "betteroffice-xlsx-parse", path = ${JSON.stringify(resolve(source, 'crates/xlsx-parse'))} }
xlsx-render = { package = "betteroffice-xlsx-render", path = ${JSON.stringify(resolve(source, 'crates/xlsx-render'))} }
xlsx-raster = { package = "betteroffice-xlsx-raster", path = ${JSON.stringify(resolve(source, 'crates/xlsx-raster'))}, features = ["fonts"] }
serde_json = "1"
sha2 = "0.10"

[patch.crates-io]
yrs = { git = "https://github.com/openooxml/y-crdt.git", rev = "5349f4e11ec46a5ad842f08415b315cb6d5c53af" }

[profile.release]
opt-level = 3
lto = "thin"
`;
await writeFile(resolve(build, 'Cargo.toml'), format === 'xlsx-print' ? printManifest() : `[package]
name = "${format}-native-bench"
version = "0.0.0"
edition = "2024"
publish = false

[workspace]

[features]
default = [${pngTarget ? '"png-target"' : ''}]
png-target = []

[dependencies]
betteroffice-${format} = { path = ${JSON.stringify(resolve(source, `crates/betteroffice-${format}`))}, default-features = false${format === 'pptx' ? ', features = ["raster"]' : ''} }
serde_json = "1"
sha2 = "0.10"

[profile.release]
opt-level = 3
lto = "thin"
`);
const target = resolve(process.env.CARGO_TARGET_DIR ?? resolve(output, 'target'));
await new Promise((accept, reject) => {
  const child = spawn('cargo', ['build', '--release', '--manifest-path', resolve(build, 'Cargo.toml')], {
    stdio: 'inherit', env: { ...process.env, CARGO_TARGET_DIR: target },
  });
  child.on('error', reject);
  child.on('exit', code => code === 0 ? accept() : reject(new Error(`${format} build failed: ${code}`)));
});
const binary = resolve(output, binaryName);
await copyFile(resolve(target, 'release', binaryName), binary);
const sha = data => createHash('sha256').update(data).digest('hex');
const metadata = {
  source_sha: (await execute('git', ['-C', source, 'rev-parse', 'HEAD'])).stdout.trim(),
  binary_sha256: sha(await readFile(binary)),
  harness_sha256: sha(await readFile(resolve(build, 'src/main.rs'))),
  rustc: (await execute('rustc', ['--version'])).stdout.trim(),
  profile: 'release opt-level=3 lto=thin',
};
await writeFile(resolve(output, 'build.json'), JSON.stringify(metadata, null, 2) + '\n');
console.log(JSON.stringify(metadata));
