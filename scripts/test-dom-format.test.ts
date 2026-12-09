import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, beforeAll, expect, test } from 'bun:test';
import { formatDomNode } from './test-dom-format';

let ownsDom = false;
beforeAll(() => {
  if (!GlobalRegistrator.isRegistered) {
    GlobalRegistrator.register();
    ownsDom = true;
  }
});

afterAll(async () => {
  if (ownsDom && GlobalRegistrator.isRegistered) await GlobalRegistrator.unregister();
});

test('a failed Bun matcher describes a mounted canvas without inspecting its expando graph', () => {
  const makeFiber = (depth: number): object => depth === 0
    ? { value: 'synthetic fiber' }
    : Object.fromEntries(Array.from({ length: 6 }, (_, index) => [`child${index}`, makeFiber(depth - 1)]));
  const canvas = document.createElement('canvas');
  canvas.setAttribute('data-testid', 'pptx-shape-resize-preview');
  Object.assign(canvas, { __reactFiber$test: makeFiber(6) });
  document.body.appendChild(canvas);

  let message = '';
  try {
    expect(canvas).toBeNull();
  } catch (error) {
    if (!(error instanceof Error)) throw error;
    message = error.message;
  } finally {
    canvas.remove();
  }

  expect(message.length).toBeLessThan(1000);
  expect(message).toContain('<canvas');
  expect(message).toContain('pptx-shape-resize-preview');
});

test('a long attribute truncates the opening tag to 200 characters', () => {
  const canvas = document.createElement('canvas');
  canvas.setAttribute('data-long', 'x'.repeat(500));
  const description = formatDomNode(canvas);
  const prefix = '<canvas data-long="';
  expect(description).toBe(`${prefix}${'x'.repeat(199 - prefix.length)}…`);
  expect(description).toHaveLength(200);
});

test('text and comment previews limit the data to 80 characters', () => {
  const data = 'x'.repeat(500);
  const preview = `${'x'.repeat(79)}…`;
  expect(formatDomNode(document.createTextNode(data))).toBe(`#text "${preview}"`);
  expect(formatDomNode(document.createComment(data))).toBe(`#comment "${preview}"`);
});

test('element and fragment previews count immediate children', () => {
  const canvas = document.createElement('canvas');
  canvas.setAttribute('width', '10');
  canvas.append(document.createElement('span'), document.createTextNode('fallback'));
  canvas.firstElementChild!.textContent = 'nested';
  expect(formatDomNode(canvas)).toBe('<canvas width="10"> (2 child nodes)');

  const fragment = document.createDocumentFragment();
  expect(formatDomNode(fragment)).toBe('#document-fragment (0 child nodes)');
  fragment.append(canvas, document.createComment('sibling'));
  expect(formatDomNode(fragment)).toBe('#document-fragment (2 child nodes)');
  expect(formatDomNode(document)).toBe('#document');
});

test('a throwing getter falls back to the node name', () => {
  const canvas = document.createElement('canvas');
  const name = canvas.nodeName;
  Object.defineProperty(canvas, 'attributes', { get: () => { throw new Error('attributes'); } });
  expect(formatDomNode(canvas)).toBe(name);

  Object.defineProperty(canvas, 'nodeName', { get: () => { throw new Error('nodeName'); } });
  expect(formatDomNode(canvas)).toBe('#node');
});

test('nodes described by their name alone cut it to 200 characters', () => {
  const node = { nodeType: 10, nodeName: 'a'.repeat(1000) } as unknown as Node;
  expect(formatDomNode(node)).toBe(`${'a'.repeat(199)}…`);
});
