import { expect, test } from 'bun:test';
import { existsSync, readFileSync, readdirSync } from 'node:fs';
import { relative } from 'node:path';
import { fileURLToPath } from 'node:url';
import { workspaceEntries } from './published-packages.mjs';

const root = fileURLToPath(new URL('..', import.meta.url));
const workspaces = workspaceEntries().map(({ directory }) => relative(root, directory));

test('the workspaces are the ones in the lockfile', () => {
  const lock = Bun.JSONC.parse(readFileSync(`${root}bun.lock`, 'utf8')) as { workspaces: Record<string, unknown> };
  expect(workspaces.sort()).toEqual(Object.keys(lock.workspaces).filter(Boolean).sort());
});

test('an app is a workspace or has a lockfile of its own', () => {
  const apps = readdirSync(`${root}apps`).map((name) => `apps/${name}`);
  const others = apps.filter((app) => existsSync(`${root}${app}/package.json`) && !workspaces.includes(app));
  expect(others).toContain('apps/sites');
  expect(others.filter((app) => !existsSync(`${root}${app}/bun.lock`))).toEqual([]);
});
