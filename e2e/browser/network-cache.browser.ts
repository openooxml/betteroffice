import { expect, test, type Page } from 'playwright/test';
import { resolve } from 'node:path';

import {
  collectNetworkProfile,
  deliveryViolations,
  describeProfile,
  prepareNetworkProfile,
} from '../network-profile';

const root = resolve(import.meta.dirname, '../..');

const enforce = process.env.BETTEROFFICE_PERF_CONTRACT === '1';

async function profileDocumentOpen(page: Page) {
  await prepareNetworkProfile(page);
  await page.goto('/?format=docx');
  await page
    .locator('input[type=file]')
    .last()
    .setInputFiles(resolve(root, 'apps/demo/public/betteroffice-demo.docx'));
  await expect(page.locator('.editor-stage canvas').first()).toBeVisible({
    timeout: 60_000,
  });

  return collectNetworkProfile(page);
}

test('records the network profile of a cold and a warm document open', async ({
  context,
  page,
}, testInfo) => {
  test.setTimeout(360_000);

  const cold = await profileDocumentOpen(page);
  await page.close();
  const warm = await profileDocumentOpen(await context.newPage());
  const profiles = { cold, warm };

  const violations: string[] = [];
  for (const [phase, profile] of Object.entries(profiles)) {
    const summary = `${phase}: ${describeProfile(profile)}`;
    console.log('network profile: ' + summary);
    testInfo.annotations.push({ type: 'network', description: summary });
    violations.push(...deliveryViolations(profile).map((violation) => `${phase}: ${violation}`));
  }
  for (const violation of violations) console.log('network violation: ' + violation);

  await testInfo.attach('network-profile.json', {
    body: JSON.stringify(profiles, null, 2),
    contentType: 'application/json',
  });

  if (enforce) {
    expect(violations).toEqual([]);
    expect(
      warm.cachedRequests + warm.revalidatedRequests,
      'warm open should reuse a response from the HTTP cache'
    ).toBeGreaterThan(0);
  }
});
