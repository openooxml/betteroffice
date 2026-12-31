import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, expect, test } from 'bun:test';
import type { Document, HeaderFooter, SectionProperties } from '@betteroffice/docx/types/document';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, renderHook } = await import('@testing-library/react');
const { DocxEditorPagedArea } = await import('./DocxEditorPagedArea');
const { useHeaderFooterEditing } = await import('./hooks/useHeaderFooterEditing');
afterEach(cleanup);
afterAll(async () => { if (ownsDom) await GlobalRegistrator.unregister(); });

test('opening a newly created header again keeps its content after a missing reference', () => {
  const properties: SectionProperties = {
    headerReferences: [{ type: 'default', rId: 'missing' }],
  };
  let document: Document = { package: { document: {
    content: [], sections: [{ properties, content: [] }], finalSectionProperties: properties,
  } } };
  const pushed: Document[] = [];
  const { result, rerender } = renderHook(() => useHeaderFooterEditing({
    document, partEditTarget: null, setPartEditTarget: () => {},
    pushDocument: next => { pushed.push(next); document = next; },
  }));
  act(() => result.current.handleHeaderFooterDoubleClick('header', 1));
  expect(pushed).toHaveLength(1);
  const created = document.package.headers!.get('rId_new_header_default')!;
  created.content = [{
    type: 'paragraph', content: [{ type: 'run', content: [{ type: 'text', text: 'Keep me' }] }],
  }];
  rerender();
  expect(result.current.headerContent).toBe(created);
  act(() => result.current.handleHeaderFooterDoubleClick('header', 1));
  expect(pushed).toHaveLength(1);
});

for (const kind of ['header', 'footer'] as const) {
  test(`the paged editor targets the live relationship for a first-page ${kind}`, () => {
    const key = kind === 'header' ? 'headerReferences' : 'footerReferences';
    const sections = ['earlier', 'missing', 'current'].map(rId => ({
      content: [], properties: { titlePg: true, [key]: [{ type: 'first', rId }] } as SectionProperties,
    }));
    const parts = new Map<string, HeaderFooter>();
    const document: Document = { package: {
      document: { sections, content: [] },
      [kind === 'header' ? 'headers' : 'footers']: parts,
    } };
    const props = {
      document, finalSectionProperties: sections[2]!.properties,
      partEditTarget: { kind, isFirstPage: true, pageIndex: 0 },
      yrsCore: { session: null }, comments: [], sidebarItems: [],
    } as unknown as Parameters<typeof DocxEditorPagedArea>[0];
    const { result, rerender } = renderHook(() => DocxEditorPagedArea(props));
    const target = () => result.current.props.children[0].props.partEdit;
    expect(target()).toEqual({ kind, rId: null });
    parts.set('earlier', { type: kind, hdrFtrType: 'first', content: [] });
    rerender();
    expect(target()).toEqual({ kind, rId: 'earlier' });
    parts.set('current', { type: kind, hdrFtrType: 'first', content: [] });
    rerender();
    expect(target()).toEqual({ kind, rId: 'current' });
  });
}

for (const kind of ['header', 'footer'] as const) {
  for (const inherited of [true, false]) {
    test(`Remove takes the visible ${inherited ? 'inherited' : 'own'} ${kind} past a missing reference`, () => {
      const key = kind === 'header' ? 'headerReferences' : 'footerReferences';
      const name = kind === 'header' ? 'headers' : 'footers';
      const section = (...ids: string[]) => ({ content: [], properties: {
        [key]: ids.map(rId => ({ type: 'default', rId })),
      } as SectionProperties });
      const sections = inherited
        ? [section('live'), section('missing')]
        : [section('other'), section('missing', 'live')];
      const part: HeaderFooter = { type: kind, hdrFtrType: 'default', content: [] };
      const document: Document = { package: {
        document: { sections, content: [], finalSectionProperties: sections[1]!.properties },
        [name]: new Map([['live', part], ['other', part]]),
      } };
      const pushed: Document[] = [];
      const { result } = renderHook(() => useHeaderFooterEditing({
        document, partEditTarget: { kind, isFirstPage: false, pageIndex: 1 },
        setPartEditTarget: () => {}, pushDocument: next => { pushed.push(next); },
      }));
      act(() => result.current.handleRemoveHeaderFooter());
      const pkg = pushed[0]!.package;
      expect([...pkg[name]!.keys()]).toEqual(['other']);
      expect(pkg.document.sections!.map(entry => entry.properties[key]!.map(ref => ref.rId)))
        .toEqual([inherited ? [] : ['other'], ['missing']]);
    });
  }
}
