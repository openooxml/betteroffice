import { expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

const root = fileURLToPath(new URL('..', import.meta.url));
const config = Bun.JSONC.parse(readFileSync(`${root}renovate.jsonc`, 'utf8')) as any;
const rules: any[] = config.packageRules ?? [];

function rule(description: string) {
  const found = rules.find((r) => JSON.stringify(r.description ?? '').includes(description));
  expect(found).toBeDefined();
  return found;
}

test('the 14-day embargo is stated once and cannot silently fall back', () => {
  expect(config.minimumReleaseAge).toBe('14 days');
  expect(config.minimumReleaseAgeBehaviour).toBe('timestamp-required');
  expect(config.internalChecksFilter).toBe('strict');
});

test('Renovate still opens PRs although CI only runs on pull_request', () => {
  // Branches created by Renovate get no CI on this repo, so without
  // internalChecksAsSuccess the stability check never turns green and
  // prCreation=not-pending would mean no PR is ever opened.
  expect(config.internalChecksAsSuccess).toBe(true);
  expect(config.prCreation).toBe('not-pending');
});

test('security fixes skip the embargo and the concurrency cap', () => {
  expect(config.osvVulnerabilityAlerts).toBe(true);
  expect(config.vulnerabilityAlerts.enabled).toBe(true);
  expect(config.vulnerabilityAlerts.minimumReleaseAge).toBeNull();
  expect(config.vulnerabilityAlerts.prCreation).toBe('immediate');
  expect(config.vulnerabilityAlerts.prConcurrentLimit).toBe(0);
});

test('nothing merges itself', () => {
  expect(config.automerge).toBe(false);
  expect(config.dependencyDashboard).toBe(true);
});

test('the fumadocs set stays held for Next 16 / MDX compatibility', () => {
  const held = rules.find((r) => r.enabled === false);
  expect(held).toBeDefined();
  expect([...held.matchPackageNames].sort()).toEqual(
    ['@fumadocs/base-ui', 'fumadocs-core', 'fumadocs-mdx', 'fumadocs-ui'].sort(),
  );
});

test('generated manifests and build output are ignored', () => {
  for (const path of ['target/**', 'bindings/*/npm/**', '**/dist/**', '**/node_modules/**']) {
    expect(config.ignorePaths).toContain(path);
  }
});

test('the run finishes before the daily release cron', () => {
  expect(config.timezone).toBe('Europe/Copenhagen');
  expect(config.schedule).toEqual(['before 4am']);
});

test('cargo minor and patch updates are lockfile-only and grouped', () => {
  const cargo = rules.find((r) => r.matchManagers?.includes('cargo') && r.matchUpdateTypes?.includes('patch'));
  expect(cargo.rangeStrategy).toBe('update-lockfile');
  expect(cargo.groupName).toBe('cargo-minor-patch');
});
