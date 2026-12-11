import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdirSync, mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, relative, resolve } from 'node:path';
import { installTarballs, internalDependencies, tarball, tarballIntegrity } from '../../../scripts/canary-release.mjs';
import { workspaceEntries } from '../../../scripts/published-packages.mjs';
import { fixture } from '../../agents/test/fixture.ts';

const workspace = new Map(workspaceEntries().map(entry => [entry.manifest.name, entry]));
const packages = new Set();

function include(name) {
  if (packages.has(name)) return;
  const entry = workspace.get(name);
  if (!entry) throw new Error(`Missing workspace package ${name}.`);
  packages.add(name);
  for (const dependency of internalDependencies(entry.manifest, workspace)) include(dependency);
}

include('@betteroffice/cli');
const directory = mkdtempSync(join(tmpdir(), 'betteroffice-cli-pack-'));
try {
  const tarballs = join(directory, 'tarballs');
  const project = join(directory, 'project');
  mkdirSync(tarballs);
  mkdirSync(project);
  const entries = Array.from(packages, name => {
    const { directory: cwd, manifest } = workspace.get(name);
    execFileSync(process.execPath, ['pm', 'pack', '--ignore-scripts', '--destination', tarballs], { cwd, stdio: 'inherit' });
    const path = tarball(directory, manifest);
    return { name, version: manifest.version, path };
  });
  const local = Object.fromEntries(entries.map(({ name, path }) => [name, `file:${relative(project, path)}`]));
  installTarballs(project, [], { name: 'cli-pack-smoke', dependencies: local, overrides: local });
  const lock = JSON.parse(readFileSync(join(project, 'package-lock.json'), 'utf8'));
  for (const { name, version, path } of entries) {
    const location = `node_modules/${name}`;
    const copies = Object.keys(lock.packages).filter(key => key === location || key.endsWith(`/${location}`));
    assert.deepEqual(copies, [location], `Expected one local installation of ${name}.`);
    const installed = lock.packages[location];
    assert.equal(installed.version, version, name);
    assert.ok(installed.resolved?.startsWith('file:'), `Expected a local tarball for ${name}.`);
    assert.equal(resolve(project, installed.resolved.slice('file:'.length)), path, name);
    assert.equal(installed.integrity, tarballIntegrity(readFileSync(path)), name);
    assert.equal(JSON.parse(readFileSync(join(project, location, 'package.json'), 'utf8')).version, version, name);
  }
  const betteroffice = join(project, 'node_modules', '.bin', 'betteroffice');
  const stdout = execFileSync(betteroffice, ['outline', '-', '--json', '--engine', 'wasm'], { cwd: project, encoding: 'utf8', input: await fixture() });
  const result = JSON.parse(stdout);
  assert.equal(result.format, 'docx');
  assert.ok(result.items.some(item => item.text === 'Executive summary'));
  console.log('Packed betteroffice outline returned one JSON object.');
} finally {
  rmSync(directory, { recursive: true, force: true });
}
