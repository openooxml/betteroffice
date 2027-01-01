import { expect, test } from 'bun:test';
import type { SectionProperties } from '../types/document';
import type { ResidentEngineSession } from './residentEngineSession';
import { ensurePartDocument, resolvePart } from './residentParts';

for (const kind of ['header', 'footer'] as const) {
  test(`resident ${kind} skips missing even parts and stops at the nearest live one`, () => {
    const key = kind === 'header' ? 'headerReferences' : 'footerReferences';
    const sections = ['earlier', 'middle', 'last'].map(id => ({
      id, content: [], properties: {
        [key]: [{ type: 'default', rId: 'other' }, { type: 'even', rId: id }],
      } as SectionProperties,
    }));
    const stories = new Set(['hf:other']);
    const engine = {
      partDocument: () => ({ package: { document: { sections, content: [] } } }),
      retainedLayoutJson: () => JSON.stringify({ layout: { pages: [{ number: 2 }] } }),
      partStory: (id: string) => `hf:${id}`,
      inheritedReferences: () => ({}),
      geometryReader: { hasStory: (story: string) => stories.has(story) },
    } as unknown as ResidentEngineSession;
    const resolve = (section = 'final') =>
      resolvePart(engine, { kind, variant: 'even', section, page: 0, expectVersion: '' });
    expect(resolve()).toBeNull();
    stories.add('hf:earlier');
    expect(resolve()?.story).toBe('hf:earlier');
    expect(resolve('middle')?.story).toBe('hf:earlier');
    stories.add('hf:middle');
    expect(resolve()?.story).toBe('hf:middle');
    stories.add('hf:last');
    expect(resolve()?.story).toBe('hf:last');
    sections[2]!.properties[key]!.unshift({ type: 'even', rId: 'missing' });
    expect(resolve()?.story).toBe('hf:last');
  });

  for (const left of [undefined, []]) {
    test(`resident ${kind} opens the one the file gives a section whose mark lists ${left ? 'nothing any more' : 'none'}`, () => {
      const key = kind === 'header' ? 'headerReferences' : 'footerReferences';
      const stories = new Set(['hf:inherited']);
      const engine = {
        partDocument: () => ({ package: { document: { sections: [{ id: 'second', content: [], properties: { [key]: left } }], content: [] } } }),
        retainedLayoutJson: () => JSON.stringify({ layout: { pages: [{ number: 2 }] } }),
        partStory: (id: string) => `hf:${id}`,
        inheritedReferences: () => ({ [key]: [{ type: 'first', rId: 'removed' }, { type: 'default', rId: 'inherited' }] }),
        geometryReader: { hasStory: (story: string) => stories.has(story) },
      } as unknown as ResidentEngineSession;
      const resolve = (variant: 'default' | 'first') =>
        resolvePart(engine, { kind, variant, section: 'second', page: 0, expectVersion: '' });
      expect(resolve('default')?.story).toBe('hf:inherited');
      expect(resolve('first')).toBeNull();
    });
  }

  test(`resident ${kind} of the last section does not ask about an earlier one a host named final`, () => {
    const sections = ['final', 'middle', '', 'final'].map(id => ({ id, content: [], properties: {} }));
    const asked: string[] = [];
    const engine = {
      partDocument: () => ({ package: { document: { sections, content: [] } } }),
      retainedLayoutJson: () => JSON.stringify({ layout: { pages: [{ number: 1 }] } }),
      partStory: (id: string) => `hf:${id}`,
      inheritedReferences: (section: string) => { asked.push(section); return {}; },
      storesAddedReferences: (section: string) => { asked.push(section); return false; },
      geometryReader: { hasStory: () => false }, clientId: 1, encodeStateVector: () => new Uint8Array([0]),
    } as unknown as ResidentEngineSession;
    const target = (section: string) => ({ kind, section, page: 0, expectVersion: '' });
    expect(resolvePart(engine, target('final'))).toBeNull();
    expect(ensurePartDocument(engine, target('final'))).not.toBeNull();
    expect(asked).toEqual([]);
    expect(ensurePartDocument(engine, target('middle'))).toBeNull();
    expect(resolvePart(engine, target(''))).toBeNull();
    expect(ensurePartDocument(engine, target(''))).toBeNull();
    expect(asked).toEqual(['middle', '', '']);
  });
}
