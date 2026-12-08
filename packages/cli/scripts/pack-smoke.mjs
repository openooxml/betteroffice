import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { workspaceEntries } from '../../../scripts/published-packages.mjs';
import { fixture } from '../../agents/test/fixture.ts';

const workspace = new Map(workspaceEntries().map(entry => [entry.manifest.name, entry]));
const packages = new Set();

function include(name) {
  if (packages.has(name)) return;
  const entry = workspace.get(name);
  if (!entry) throw new Error(`Missing workspace package ${name}.`);
  packages.add(name);
  for (const section of ['dependencies', 'optionalDependencies', 'peerDependencies']) {
    for (const [dependency, range] of Object.entries(entry.manifest[section] ?? {})) {
      if (range.startsWith('workspace:')) include(dependency);
    }
  }
}

include('@betteroffice/cli');
const directory = mkdtempSync(join(tmpdir(), 'betteroffice-cli-pack-'));
try {
  const tarballs = join(directory, 'tarballs');
  const project = join(directory, 'project');
  mkdirSync(tarballs);
  mkdirSync(project);
  const specs = Array.from(packages, name => {
    const { directory: cwd, manifest } = workspace.get(name);
    execFileSync(process.execPath, ['pm', 'pack', '--ignore-scripts', '--destination', tarballs], { cwd, stdio: 'inherit' });
    return join(tarballs, `${name.replace(/^@/, '').replace('/', '-')}-${manifest.version}.tgz`);
  });
  writeFileSync(join(project, 'package.json'), JSON.stringify({ name: 'cli-pack-smoke', private: true, version: '0.0.0' }));
  execFileSync(process.execPath, ['add', '--ignore-scripts', ...specs], { cwd: project, stdio: 'inherit' });
  const input = join(project, 'small.docx');
  writeFileSync(input, await fixture());
  const betteroffice = join(project, 'node_modules', '.bin', 'betteroffice');
  const stdout = execFileSync(betteroffice, ['outline', input, '--json', '--engine', 'wasm'], { cwd: project, encoding: 'utf8' });
  const result = JSON.parse(stdout);
  assert.equal(result.format, 'docx');
  assert.ok(result.items.some(item => item.text === 'Executive summary'));
  console.log('Packed betteroffice outline returned one JSON object.');
} finally {
  rmSync(directory, { recursive: true, force: true });
}
