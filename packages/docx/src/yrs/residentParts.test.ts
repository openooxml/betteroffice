import { expect, test } from 'bun:test';
import type { SectionProperties } from '../types/document';
import type { ResidentEngineSession } from './residentEngineSession';
import { ensurePartDocument, partRefusal, removePartDocument, resolvePart } from './residentParts';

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
      geometryReader: { hasStory: () => false }, clientId: 1, encodeStateVector: () => new Uint8Array([0]),
    } as unknown as ResidentEngineSession;
    const target = (section: string) => ({ kind, section, page: 0, expectVersion: '' });
    expect(resolvePart(engine, target('final'))).toBeNull();
    expect(ensurePartDocument(engine, target('final'))).not.toBeNull();
    expect(asked).toEqual([]);
    expect(resolvePart(engine, target(''))).toBeNull();
    expect(asked).toEqual(['']);
  });
}

test('without a page the header of the named section goes when two sections share a page', () => {
  const body = { content: [], sections: ['one', 'two', 'three'].map(id => ({ id, content: [], properties: { headerReferences: [{ type: 'default', rId: `${id}-default` }] } })), finalSectionProperties: { headerReferences: [{ type: 'default', rId: 'three-default' }] } };
  const document = { package: { document: body, headers: new Map(['one', 'two', 'three'].map(id => [`${id}-default`, {}])), relationships: new Map() } };
  const engine = { partDocument: () => document, retainedLayoutJson: () => JSON.stringify({ layout: { pages: [{ number: 1, sectionIndex: 0 }] } }),
    partStory: (id: string) => `hf:${id}`, inheritedReferences: () => ({}), geometryReader: { hasStory: () => true } } as unknown as ResidentEngineSession;
  for (const [section, gone] of [['one', 'one'], ['two', 'two'], ['final', 'three']] as const) {
    const left = removePartDocument(engine, { kind: 'header', section, expectVersion: '' })!.package;
    expect([section, [...left.headers!.keys()]]).toEqual([section, ['one', 'two', 'three'].filter(id => id !== gone).map(id => `${id}-default`)]);
  }
});

test('even pages are refused only where the settings are known to keep them together', () => {
  const engineOf = (settings?: string, on = false) => ({ namesSection: () => true, partDocument: () => ({ package: { settings: { evenAndOddHeaders: on }, document: { content: [], finalSectionProperties: {} },
    relationships: new Map(settings ? [['rId1', { id: 'rId1', type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings', target: settings }]] : []) } }) }) as unknown as ResidentEngineSession;
  const refusal = (engine: ResidentEngineSession) => partRefusal(engine, { kind: 'header', section: 'final', variant: 'even', expectVersion: '' });
  expect([undefined, 'settings.xml', '/word/settings.xml', 'settings1.xml', 'config/settings.xml'].map(name => refusal(engineOf(name)))).toEqual(['inactive-variant', 'inactive-variant', 'inactive-variant', null, null]);
  expect(refusal(engineOf('settings.xml', true))).toBeNull();
});

test('without a page a part stays with the section it names, on the first page that shows it', () => {
  const layout = (...pages: object[]) => JSON.stringify({ layout: { pages: pages.map((page, index) => ({ number: index + 1, ...page })) } });
  const engineOf = (retained: string, settings = {}) => ({
    partDocument: () => ({ package: { settings, document: { content: [], sections: ['one', 'two', 'three'].map(id => ({ id, content: [], properties: {
      headerReferences: [{ type: 'default', rId: `${id}-default` }, { type: 'even', rId: `${id}-even` }, { type: 'first', rId: `${id}-first` }] } })) } } }),
    retainedLayoutJson: () => retained,
    partStory: (id: string) => `hf:${id}`,
    inheritedReferences: () => ({}),
    geometryReader: { hasStory: () => true },
  }) as unknown as ResidentEngineSession;
  const at = (engine: ResidentEngineSession, section: string, variant?: 'default' | 'first' | 'even') => {
    const part = resolvePart(engine, { kind: 'header', section, variant, expectVersion: '' });
    return part && [part.section, part.page, part.variant];
  };
  const pages = engineOf(layout({ sectionIndex: 0 }, { sectionIndex: 0 }, { sectionIndex: 2 }), { evenAndOddHeaders: true });
  expect(at(pages, 'one')).toEqual(['one', 0, 'default']);
  expect(at(pages, 'one', 'even')).toEqual(['one', 1, 'even']);
  expect(at(pages, 'two', 'first')).toEqual(['two', 0, 'first']);
  expect(at(pages, 'three')).toEqual(['three', 2, 'default']);
  expect(at(pages, 'final')).toEqual(['final', 2, 'default']);
  expect(at(pages, 'none')).toBeNull();
  expect(at(engineOf(layout({ sectionIndex: 0 })), 'final')).toEqual(['final', 0, 'default']);
});
