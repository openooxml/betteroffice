import { spawnSync } from 'node:child_process';
import { copyFile, mkdir } from 'node:fs/promises';
import { fileURLToPath } from 'node:url';

const root = new URL('../', import.meta.url);
const target = new URL('bindings/target/', root);
const output = new URL('bindings/docx-native/target/', root);
const build = spawnSync('cargo', [
  'build', '--locked', '--release',
  '--manifest-path', 'bindings/Cargo.toml',
  '--target-dir', fileURLToPath(target),
  '-p', 'betteroffice-docx-native',
], {
  cwd: root,
  env: { ...process.env, BETTEROFFICE_DOCX_TEST_NESTING_DEPTH: '128' },
  stdio: 'inherit',
});
if (build.error) throw build.error;
if (build.status !== 0) process.exit(build.status ?? 1);

const library = process.platform === 'win32'
  ? 'betteroffice_docx_native.dll'
  : `libbetteroffice_docx_native.${process.platform === 'darwin' ? 'dylib' : 'so'}`;
await mkdir(output, { recursive: true });
await copyFile(
  new URL(`release/${library}`, target),
  new URL('betteroffice-docx-native-nesting-128.node', output),
);
