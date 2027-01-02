import { expect, test } from 'bun:test';
import { fileURLToPath } from 'node:url';
import deck from '../wasm/deckMessages.json';
import edit from '../wasm/editMessages.json';
import renderer from '../wasm/rendererMessages.json';

const fingerprints = Object.entries({ ...deck, ...edit, ...renderer })
  .map(([name, schema]) => [name, (JSON.parse(schema) as { fingerprint: string }).fingerprint] as const);
const answers = ['deck', 'change', 'metadata', 'receipt', 'faces', 'hit', 'slide', 'timed', 'keyed'];

test.each([
  ['the page of the viewer', './client.ts', ['slide'], []],
  ['the page of the editor', './commandClient.ts', ['deck'], []],
  ['the worker', './workerStart.ts', [...answers, 'command'], ['command']],
])('%s loads the code of the messages it reads or writes, and a description only for words of refusal', async (_, entry, code, descriptions) => {
  const built = await Bun.build({ entrypoints: [fileURLToPath(new URL(entry, import.meta.url))], target: 'browser', minify: true, external: ['#session-worker'] });
  const script = await built.outputs[0]!.text();
  const bytes = (fingerprint: string) => Buffer.from(fingerprint, 'hex').join(',');
  expect(fingerprints.filter(([, fingerprint]) => script.includes(bytes(fingerprint))).map(([name]) => name).sort()).toEqual([...code].sort());
  expect(fingerprints.filter(([, fingerprint]) => script.includes(fingerprint)).map(([name]) => name)).toEqual(descriptions);
  // The library names itself in its refusals.
  expect(script).not.toContain(', not pooled');
});
