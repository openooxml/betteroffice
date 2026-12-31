import { beforeAll, describe, expect, spyOn, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes, type PartsMap } from '../docx/rezip/parts';
import { preloadEditWasm } from '../wasm/edit';
import {
  createYrsPositionProjection,
  createYrsSession,
  yrsLocToProjectedDisplayPosition,
  type YrsLoc,
  type YrsSession,
} from './index';
import { createProposalRegistry, type DocxProposalInput, type DocxProposalResult, type DocxProposalSnapshot } from './proposals';
import {
  computeAnchorTargetGeometry,
  computeProposalGeometryMirror,
  hiddenRangesForPreview,
  proposalSetIdentity,
  resolveAnchorTarget,
  resolveNavigationTarget,
  resolveMirroredNavigationTarget,
  type AnchorGeometryTarget,
  type ProposalGeometryReader,
  type ProposalGeometryRevision,
} from './proposalGeometry';
import { createResidentEngineSession } from './residentEngineSession';

const WASM = resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm');
const BODY = { partUri: '/word/document.xml', kind: 'body' } as const;
const SUGGEST = { author: 'Reviewer', date: '2026-09-29T12:00:00Z' };

function fixture(): Uint8Array {
  const paragraph = (id: string, text: string) =>
    `<w:p w14:paraId="${id}"><w:r><w:t>${text}</w:t></w:r></w:p>`;
  const body = [
    paragraph('00000001', 'Keep gone text'),
    paragraph('00000002', 'Insert here'),
    paragraph('00000003', ''),
    paragraph('00000004', 'Join '),
    paragraph('00000005', 'Vanish'),
    '<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>',
    paragraph('0000C001', 'cell value'),
    '</w:tc></w:tr></w:tbl>',
    paragraph('00000006', 'Tail'),
    paragraph('00000007', 'Unchanged'),
  ].join('');
  const parts: PartsMap = new Map();
  parts.set(
    '[Content_Types].xml',
    toBytes('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
  );
  parts.set(
    '_rels/.rels',
    toBytes('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDoc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
  );
  parts.set(
    'word/document.xml',
    toBytes(`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>${body}<w:sectPr/></w:body></w:document>`)
  );
  return new Uint8Array(rezipPartsToArrayBuffer(parts));
}

function snapshotOf(result: DocxProposalResult) {
  if (!result.ok) throw new Error(result.failure.message);
  return result.snapshot;
}

function replace(id: string, paraId: string, search: string, replaceWith: string): DocxProposalInput {
  return {
    id,
    paragraph: { kind: 'persisted', story: BODY, paraId },
    suggest: SUGGEST,
    op: 'replaceText',
    search,
    replaceWith,
  };
}

const proposeRequest = (expectVersion: string) => ({
  expectVersion,
  proposals: [
    replace('delete', '00000001', 'gone ', ''),
    replace('insert', '00000002', 'Insert', 'Added'),
    replace('empty', '00000003', '', ''),
    replace('missing', '00000005', 'Vanish', 'Vanish'),
    replace('cell', '0000C001', 'value', 'content'),
    replace('tail', '00000006', 'Tail', 'End'),
    replace('same', '00000007', 'Unchanged', 'Unchanged'),
  ],
});

const statesRequest = (expectVersion: string, expectPreviewVersion: number) => ({
  expectVersion,
  expectPreviewVersion,
  changes: [
    { id: 'delete', state: 'accepted' as const },
    { id: 'insert', state: 'rejected' as const },
  ],
});

async function proposedDocument(): Promise<YrsSession> {
  const main = await createYrsSession({ clientId: 79101 });
  try {
    main.openDocx(fixture(), true);
    snapshotOf(main.proposeChanges(proposeRequest(main.version())));
    snapshotOf(main.setProposalStates(statesRequest(main.version(), main.getProposals().previewVersion)));
    main.mergeParagraphs('body', '00000004');
    return main;
  } catch (error) {
    main.destroy();
    throw error;
  }
}

function duplicated(reader: ProposalGeometryReader): ProposalGeometryReader {
  return {
    ...reader,
    paragraphs: (story) => {
      const paragraphs = reader.paragraphs(story);
      const paragraph = paragraphs.find(({ paraId }) => paraId === '00000007');
      return paragraph ? [...paragraphs, paragraph] : paragraphs;
    },
    paragraphIdCount: (story, paraId) =>
      reader.paragraphIdCount(story, paraId) + (paraId === '00000007' ? 1 : 0),
    paragraphSpans: (story) => {
      const spans = reader.paragraphSpans(story);
      const span = spans.find(({ paraId }) => paraId === '00000007');
      return span ? [...spans, span] : spans;
    },
  };
}

beforeAll(() => preloadEditWasm(new Uint8Array(readFileSync(WASM))), 30_000);

function headerFixture(): Uint8Array {
  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const deleted = (id: number, text: string) =>
    `<w:del w:id="${id}" w:author="Reviewer"><w:r><w:delText>${text}</w:delText></w:r></w:del>`;
  const parts: PartsMap = new Map();
  parts.set(
    '[Content_Types].xml',
    toBytes('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>')
  );
  parts.set(
    '_rels/.rels',
    toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDoc" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`)
  );
  parts.set(
    'word/_rels/document.xml.rels',
    toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdH" Type="${REL}/header" Target="header1.xml"/></Relationships>`)
  );
  parts.set(
    'word/header1.xml',
    toBytes(
      `<w:hdr ${W}><w:p w14:paraId="0000E001"><w:r><w:t>Head</w:t></w:r>${deleted(1, 'gone')}<w:r><w:t>tail</w:t></w:r></w:p>` +
        '<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p w14:paraId="0000E002"><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>' +
        '<w:p w14:paraId="0000E003"/></w:hdr>'
    )
  );
  parts.set(
    'word/document.xml',
    toBytes(
      `<w:document ${W} xmlns:r="${REL}"><w:body><w:p w14:paraId="00000001"><w:r><w:t>Body</w:t></w:r>${deleted(2, 'cut')}</w:p>` +
        '<w:sectPr><w:headerReference w:type="default" r:id="rIdH"/></w:sectPr></w:body></w:document>'
    )
  );
  return new Uint8Array(rezipPartsToArrayBuffer(parts));
}

describe('proposal geometry readers', () => {
  test('matches resident anchor targets to the main session and editor display projection', async () => {
    const main = await createYrsSession({ clientId: 79102 });
    const resident = await createResidentEngineSession();
    try {
      main.openDocx(fixture(), true);
      resident.openDocx(fixture());
      snapshotOf(main.proposeChanges(proposeRequest(main.version())));
      snapshotOf(main.setProposalStates(statesRequest(main.version(), main.getProposals().previewVersion)));
      const registry = createProposalRegistry(resident.proposalEngine);
      snapshotOf(registry.propose(proposeRequest(resident.proposalEngine.version())));
      snapshotOf(registry.setStates(statesRequest(resident.proposalEngine.version(), registry.snapshot().previewVersion)));
      const identities = main.paragraphIdentities();
      const paragraphs = ['00000001', '00000002', '0000C001', '00000007'].map((paraId) =>
        identities.paragraphs.find(({ ooxmlParaId }) => ooxmlParaId === paraId)!.persisted!
      );
      for (const paragraph of paragraphs) {
        expect(paragraph.kind).toBe('persisted');
        expect(main.resolveParagraphAnchor(paragraph)).toMatchObject({ status: 'found' });
        expect(resident.geometryReader.resolveParagraphAnchor(paragraph)).toMatchObject({ status: 'found' });
      }
      const paragraph = paragraphs[0]!;
      const revisionOf = (snapshot: DocxProposalSnapshot) =>
        snapshot.proposals.find(({ id }) => id === 'cell')!.revisionIds[0]!;
      expect(revisionOf(main.getProposals())).toBeString();
      const range = {
        story: 'body', view: 'accepted',
        start: { paraId: '00000001', offset: 0 },
        end: { paraId: '00000001', offset: 4 },
      } as const;
      const targets = (
        version: string,
        revisionId: string
      ): Exclude<AnchorGeometryTarget, { kind: 'proposal' }>[] => [
        ...paragraphs.map((paragraph) => ({ kind: 'paragraph' as const, paragraph })),
        { kind: 'search', paragraph, text: 'e', occurrence: 'first' },
        { kind: 'search', paragraph, text: 'e', occurrence: 'all' },
        { kind: 'search', paragraph, text: 'e', occurrence: 2 },
        { kind: 'range', version, range },
        { kind: 'revision', revisionId },
        { kind: 'search', paragraph, text: 'absent text' },
        { kind: 'range', version: 'stale', range },
        { kind: 'range', version, range: { ...range, story: 'fn:1' } },
        { kind: 'revision', revisionId: 'unknown' },
      ];
      const mainTargets = targets(main.version(), revisionOf(main.getProposals()));
      const residentTargets = targets(resident.geometryReader.version(), revisionOf(registry.snapshot()));
      const expected = computeAnchorTargetGeometry(main, mainTargets);
      expect(computeAnchorTargetGeometry(resident.geometryReader, residentTargets)).toEqual(expected);
      for (const target of expected.slice(0, 9)) {
        expect(target).toMatchObject({ ok: true });
        if (!target.ok) throw new Error(target.failure.message);
        expect(target.ranges.length).toBeGreaterThan(0);
        expect(target.ranges.every(({ from, to }) => from < to)).toBe(true);
        expect(target.paragraph).toBeNumber();
      }
      expect(expected[5]).toMatchObject({ ranges: [expect.any(Object), expect.any(Object), expect.any(Object)] });
      if (expected[4]!.ok && expected[5]!.ok && expected[6]!.ok) {
        expect(expected[4]!.ranges).toEqual([expected[5]!.ranges[0]!]);
        expect(expected[6]!.ranges).toEqual([expected[5]!.ranges[1]!]);
      }
      for (const [index, code] of [
        [9, 'missing-target'], [10, 'stale-version'], [11, 'unsupported'], [12, 'missing-target'],
      ] as const) {
        expect(expected[index]).toMatchObject({ ok: false, failure: { code } });
      }

      const projection = createYrsPositionProjection(main, 'body');
      const positionFor = (loc: YrsLoc) => projection?.positionForLoc(loc) ??
        (loc.story === 'body'
          ? yrsLocToProjectedDisplayPosition(main, () => projection, loc)
          : null);
      expect(expected).toEqual(mainTargets.map((target) => {
        const resolved = resolveAnchorTarget(main, target, main.version());
        if (!resolved.ok) return resolved;
        const ranges = resolved.ranges.map(({ start, end }) => {
          const from = positionFor(start);
          const to = positionFor(end);
          expect(from).not.toBeNull();
          expect(to).not.toBeNull();
          return { from: from!, to: to! };
        });
        ranges.sort((a, b) => a.from - b.from || a.to - b.to);
        return { ok: true, ranges, paragraph: positionFor(resolved.paragraph) };
      }));
    } finally {
      resident.destroy();
      main.destroy();
    }
  });

  test('can omit navigation targets without reading or building the sidebar projection', async () => {
    const main = await proposedDocument();
    const count = spyOn(main, 'paragraphIdCount');
    const stories = spyOn(main, 'storyIds');
    try {
      const snapshot = main.getProposals();
      const mirror = computeProposalGeometryMirror(main, snapshot, false);
      expect(mirror.navigationTargets).toBeUndefined();
      expect(count).not.toHaveBeenCalled();
      expect(stories).not.toHaveBeenCalled();
      const complete = computeProposalGeometryMirror(main, snapshot);
      expect({ ...complete, navigationTargets: undefined }).toEqual<typeof mirror>(mirror);
      expect(count).toHaveBeenCalled();
      expect(stories).toHaveBeenCalledTimes(1);
    } finally {
      count.mockRestore();
      stories.mockRestore();
      main.destroy();
    }
  });

  test('resident proposal geometry reads text revisions from segments and falls back for structural revisions', async () => {
    const main = await createYrsSession({ clientId: 79104 });
    const resident = await createResidentEngineSession();
    try {
      const { paraId } = main.createStory('body', 'same 😀same same');
      main.formatRange({
        story: 'body',
        start: { paraId, offset: 1 },
        end: { paraId, offset: 3 },
      }, { bold: true });
      const snapshot = snapshotOf(main.proposeChanges({
        expectVersion: main.version(),
        proposals: [{
          id: 'all',
          paragraph: { kind: 'session', sessionId: main.paragraphIdentities().sessionId, story: 'body', paraId },
          suggest: SUGGEST,
          op: 'replaceText', search: 'same', replaceWith: 'new', occurrence: 'all',
        }],
      }));
      resident.loadState(main.encodeState());
      const listed = spyOn(resident.geometryReader, 'listRevisions');
      try {
        const expected = computeProposalGeometryMirror(main, snapshot);
        const actual = computeProposalGeometryMirror(resident.geometryReader, snapshot);
        expect({ ...actual, version: expected.version }).toEqual(expected);
        expect(listed).not.toHaveBeenCalled();
        expect(actual.targets.all).toMatchObject({ ok: true, ranges: expect.any(Array) });
        const ids = snapshot.proposals.flatMap(({ revisionIds }) => revisionIds);
        const fields = ({ revisionId, kind, story, range }: ProposalGeometryRevision) =>
          ({ revisionId, kind, story, range });
        expect(resident.geometryReader.proposalRevisions!(ids).map(fields)).toEqual(
          main.listRevisions().filter(({ revisionId }) => ids.includes(revisionId)).map(fields)
        );
        const at = { paraId, offset: 0 };
        main.setParagraphAttrs(
          { story: 'body', start: at, end: at },
          { alignment: 'right' },
          { name: SUGGEST.author, date: SUGGEST.date }
        );
        const structural = main.listRevisions().find(({ kind }) => kind === 'pPrChange')!;
        expect(ids).toContain(structural.revisionId);
        resident.loadState(main.encodeState());
        const expectedStructural = computeProposalGeometryMirror(main, main.getProposals());
        const actualStructural = computeProposalGeometryMirror(resident.geometryReader, main.getProposals());
        expect({ ...actualStructural, version: expectedStructural.version }).toEqual(expectedStructural);
        expect(listed).toHaveBeenCalledTimes(1);
      } finally {
        listed.mockRestore();
      }
    } finally {
      resident.destroy();
      main.destroy();
    }
  });

  test('resident geometry reuses unchanged stories and refreshes edited or reloaded stories', async () => {
    const main = await createYrsSession({ clientId: 79103 });
    const resident = await createResidentEngineSession();
    try {
      main.openDocx(fixture(), true);
      resident.loadState(main.encodeState());
      const reader = resident.geometryReader;
      const body = reader.storySegments('body');
      const cell = reader.storySegments('body:t0:r0c0');
      const spans = reader.paragraphSpans('body');
      expect(spans).toEqual(main.paragraphSpans('body'));
      expect(reader.storySegments('body')).toBe(body);
      expect(reader.paragraphSpans('body')).toBe(spans);
      const vector = resident.encodeStateVector();
      snapshotOf(main.proposeChanges({
        expectVersion: main.version(),
        proposals: [replace('edit', '00000001', 'Keep', 'Revised')],
      }));
      resident.applyUpdate(main.encodeStateAsUpdate(vector));
      expect(reader.storySegments('body')).not.toBe(body);
      expect(reader.storySegments('body')).toEqual(main.storySegments('body'));
      expect(reader.paragraphSpans('body')).toEqual(main.paragraphSpans('body'));
      expect(reader.storySegments('body:t0:r0c0')).toBe(cell);
      const updated = reader.storySegments('body');
      resident.loadState(main.encodeState());
      expect(reader.storySegments('body')).not.toBe(updated);
      expect(reader.storySegments('body')).toEqual(main.storySegments('body'));
    } finally {
      resident.destroy();
      main.destroy();
    }
  });

  test('matches the main session on a resident replica, including hidden and missing targets', async () => {
    const main = await proposedDocument();
    const resident = await createResidentEngineSession();
    try {
      resident.loadState(main.encodeState());
      const snapshot = main.getProposals();
      const expected = computeProposalGeometryMirror(main, snapshot);
      const actual = computeProposalGeometryMirror(resident.geometryReader, snapshot);
      expect(actual.version).toBe(resident.geometryReader.version());
      expect({ ...actual, version: expected.version }).toEqual(expected);
      expect(actual.previewVersion).toBe(snapshot.previewVersion);
      expect(actual.proposals).toBe(proposalSetIdentity(snapshot));
      for (const { id, paragraph } of snapshot.proposals) {
        const navigation = resolveNavigationTarget(main, paragraph.story, paragraph.paraId);
        expect(actual.navigationTargets?.[id]).toEqual(navigation);
        expect(resolveMirroredNavigationTarget(
          { ...actual, version: snapshot.version }, snapshot, paragraph.story, paragraph.paraId
        )).toEqual(navigation);
      }
      expect(Object.keys(actual.targets)).toEqual(snapshot.proposals.map(({ id }) => id));
      expect(actual.hidden).toHaveLength(2);
      expect(actual.hidden.every(({ from, to }) => from < to)).toBe(true);
      expect(actual.targets.missing).toEqual({
        ok: false,
        failure: { code: 'missing-target', message: 'The paragraph no longer exists' },
      });
      for (const id of ['empty', 'same']) {
        expect(actual.targets[id]).toMatchObject({
          ok: true,
          ranges: [],
          paragraph: expect.any(Number),
        });
      }
      expect(actual.targets.cell).toMatchObject({
        ok: true,
        ranges: [expect.any(Object), expect.any(Object)],
        paragraph: expect.any(Number),
      });
      expect(resident.paragraphIdentities().sessionId).toBe(main.paragraphIdentities().sessionId);
      expect(resident.paragraphIdentities().paragraphs.map(({ session }) => session)).toEqual(
        main.paragraphIdentities().paragraphs.map(({ session }) => session)
      );
      expect(resident.geometryReader.listRevisions()).toEqual(main.listRevisions());

      for (const [story, paraId] of [
        ['body', '00000001'],
        ['body:t0:r0c0', '0000C001'],
        ['body', '00000005'],
        ['absent', '00000001'],
      ]) {
        expect(resolveNavigationTarget(resident.geometryReader, story, paraId)).toEqual(
          resolveNavigationTarget(main, story, paraId)
        );
      }
      expect(resolveNavigationTarget(main, 'body', '00000001')).toMatchObject({
        loc: { story: 'body', paraId: '00000001', offset: 0 },
        position: 1,
      });
      expect(resolveNavigationTarget(main, 'body', '00000005')).toBe('missing-target');

      const duplicatedMain = duplicated(main);
      const duplicatedResident = duplicated(resident.geometryReader);
      const duplicateExpected = computeProposalGeometryMirror(duplicatedMain, snapshot);
      const duplicateActual = computeProposalGeometryMirror(duplicatedResident, snapshot);
      expect({ ...duplicateActual, version: duplicateExpected.version }).toEqual(duplicateExpected);
      expect(duplicateActual.targets.same).toEqual({
        ok: false,
        failure: { code: 'ambiguous-target', message: 'The paragraph cannot be resolved uniquely' },
      });
      expect(duplicateActual.navigationTargets?.same).toBe('ambiguous-target');
      expect(resolveNavigationTarget(duplicatedMain, 'body', '00000007')).toBe('ambiguous-target');
      expect(resolveNavigationTarget(duplicatedResident, 'body', '00000007')).toBe('ambiguous-target');
    } finally {
      resident.destroy();
      main.destroy();
    }
  });

  test('uses mirrored navigation only for a matching document, preview and proposal set', async () => {
    const main = await proposedDocument();
    try {
      const snapshot = main.getProposals();
      const mirror = computeProposalGeometryMirror(main, snapshot);
      const paragraph = snapshot.proposals.find(({ id }) => id === 'cell')!.paragraph;
      const resolve = (geometry: typeof mirror | null, current = snapshot) =>
        resolveMirroredNavigationTarget(geometry, current, paragraph.story, paragraph.paraId);
      expect(resolve(mirror)).toEqual(resolveNavigationTarget(main, paragraph.story, paragraph.paraId));
      expect(resolve(null)).toBeNull();
      expect(resolve({ ...mirror, navigationTargets: undefined })).toBeNull();
      expect(resolve({ ...mirror, navigationTargets: {} })).toBeNull();
      expect(resolve({ ...mirror, version: 'older' })).toBeNull();
      expect(resolve({ ...mirror, previewVersion: snapshot.previewVersion + 1 })).toBeNull();
      expect(resolve({ ...mirror, proposals: 'other' })).toBeNull();
      expect(resolve(mirror, { ...snapshot, version: 'newer' })).toBeNull();
      expect(resolveMirroredNavigationTarget(mirror, snapshot, 'body', 'unknown')).toBeNull();
      expect(resolveMirroredNavigationTarget(mirror, snapshot, 'other', paragraph.paraId)).toBeNull();
    } finally {
      main.destroy();
    }
  });

  test('gives equal proposal snapshots the same identity', async () => {
    const main = await proposedDocument();
    try {
      const first = main.getProposals();
      const equal = main.getProposals();
      expect(equal).not.toBe(first);
      expect(equal).toEqual(first);
      expect(proposalSetIdentity(equal)).toBe(proposalSetIdentity(first));
    } finally {
      main.destroy();
    }
  });

  test('changes identity on withdrawal and re-proposal at another paragraph', async () => {
    const main = await createYrsSession({ clientId: 79102 });
    try {
      main.openDocx(fixture(), true);
      const snapshot = snapshotOf(
        main.proposeChanges({
          expectVersion: main.version(),
          proposals: [replace('same', '00000007', 'Unchanged', 'Unchanged')],
        })
      );
      expect(snapshot.proposals.find(({ id }) => id === 'same')).toMatchObject({
        changed: false,
        revisionIds: [],
      });
      const first = computeProposalGeometryMirror(main, snapshot);
      const withdrawn = snapshotOf(
        main.withdrawProposals({ expectVersion: main.version(), ids: ['same'] })
      );
      expect(withdrawn.version).toBe(first.version);
      expect(withdrawn.previewVersion).toBe(first.previewVersion + 1);
      expect(withdrawn.proposals.some(({ id }) => id === 'same')).toBe(false);
      expect(proposalSetIdentity(withdrawn)).not.toBe(first.proposals);

      const proposed = snapshotOf(
        main.proposeChanges({
          expectVersion: main.version(),
          proposals: [replace('same', '00000002', 'Insert here', 'Insert here')],
        })
      );
      const next = computeProposalGeometryMirror(main, proposed);
      expect(next.version).toBe(first.version);
      expect(next.previewVersion).toBe(withdrawn.previewVersion);
      expect(next.proposals).toBe(proposalSetIdentity(proposed));
      expect(next.proposals).not.toBe(first.proposals);
      expect(next.proposals).not.toBe(proposalSetIdentity(withdrawn));
      expect(first.targets.same).toEqual({ ok: true, ranges: [], paragraph: 71 });
      expect(next.targets.same).toEqual({ ok: true, ranges: [], paragraph: 17 });
    } finally {
      main.destroy();
    }
  });

  test('recomputes hidden ranges when only the preview decisions change', async () => {
    const main = await proposedDocument();
    try {
      const first = computeProposalGeometryMirror(main, main.getProposals());
      snapshotOf(
        main.setProposalStates({
          expectVersion: main.version(),
          expectPreviewVersion: main.getProposals().previewVersion,
          changes: [
            { id: 'delete', state: 'proposed' },
            { id: 'insert', state: 'proposed' },
          ],
        })
      );
      const next = computeProposalGeometryMirror(main, main.getProposals());
      expect(next.version).toBe(first.version);
      expect(next.previewVersion).toBe(first.previewVersion + 1);
      expect(next.targets).toEqual(first.targets);
      expect(next.hidden).toEqual([]);
    } finally {
      main.destroy();
    }
  });

  test('keeps an unmappable fallback paragraph null for proposals without revisions', async () => {
    const main = await proposedDocument();
    try {
      const reader: ProposalGeometryReader = { ...main, hasStory: () => false };
      const mirror = computeProposalGeometryMirror(reader, main.getProposals());
      expect(mirror.targets.same).toEqual({ ok: true, ranges: [], paragraph: null });
      expect(mirror.targets.empty).toEqual({ ok: true, ranges: [], paragraph: null });
      expect(mirror.hidden).toEqual([]);
    } finally {
      main.destroy();
    }
  });

  test('refuses unmappable target ranges and drops unmappable hidden intervals', async () => {
    const main = await proposedDocument();
    try {
      const reader: ProposalGeometryReader = {
        ...main,
        hasStory: (story) => story !== 'body:t0:r0c0' && main.hasStory(story),
        listRevisions: () =>
          main.listRevisions().map((revision) =>
            revision.kind === 'deletion'
              ? { ...revision, story: 'body:absent', range: { ...revision.range, story: 'body:absent' } }
              : revision
          ),
      };
      const mirror = computeProposalGeometryMirror(reader, main.getProposals());
      expect(mirror.targets.cell).toEqual({
        ok: false,
        failure: { code: 'unsupported', message: 'The target has no display position' },
      });
      expect(mirror.targets.delete).toEqual({
        ok: false,
        failure: { code: 'unsupported', message: 'The target has no display position' },
      });
      expect(mirror.hidden).toHaveLength(1);
    } finally {
      main.destroy();
    }
  });
});

describe('header and footer anchor targets', () => {
  test('map into their story with its hidden ranges, cells included, resident and main alike', async () => {
    const main = await createYrsSession({ clientId: 79103 });
    const resident = await createResidentEngineSession();
    try {
      main.openDocx(headerFixture(), true);
      resident.openDocx(headerFixture());
      const persisted = main.paragraphIdentities().paragraphs.find(
        ({ ooxmlParaId }) => ooxmlParaId === '0000E001'
      )!.persisted!;
      const preview = Object.fromEntries(
        main.listRevisions().map(({ revisionId }) => [revisionId, 'accepted' as const])
      );
      const range = (version: string, story: string, paraId: string, end: number) =>
        ({
          kind: 'range',
          version,
          range: { story, start: { paraId, offset: 0 }, end: { paraId, offset: end }, view: 'accepted' },
        }) as const;
      const targets = (reader: typeof main | typeof resident.geometryReader) => {
        const version = reader.version();
        const revision = reader.listRevisions().find(({ story }) => story === 'hf:rIdH')!;
        return [
          range(version, 'hf:rIdH', '0000E001', 8),
          range(version, 'hf:rIdH:t0:r0c0', '0000E002', 4),
          range(version, 'body', '00000001', 4),
          range(version, 'fn:1', '0000E001', 1),
          { kind: 'search', paragraph: persisted, text: 'tail' },
          { kind: 'revision', revisionId: revision.revisionId },
        ] as const;
      };
      const hidden = (reader: typeof main | typeof resident.geometryReader) => () =>
        hiddenRangesForPreview(reader, reader.version(), preview);
      const answers = computeAnchorTargetGeometry(main, targets(main), hidden(main));
      const [header, cell, body, note, search, revision] = answers;
      expect(header).toEqual({
        ok: true,
        root: 'hf:rIdH',
        ranges: [{ from: 1, to: 13 }],
        paragraph: 1,
        hidden: [{ from: 5, to: 9 }],
      });
      expect(cell).toMatchObject({ ok: true, root: 'hf:rIdH', hidden: [{ from: 5, to: 9 }] });
      if (!cell?.ok) throw new Error('unreachable');
      expect(cell.ranges[0]!.from).toBeGreaterThan(13);
      expect(body).toEqual({ ok: true, ranges: [{ from: 1, to: 5 }], paragraph: 1 });
      expect(note).toMatchObject({ ok: false, failure: { code: 'unsupported' } });
      expect(search).toMatchObject({ ok: true, root: 'hf:rIdH', ranges: [{ from: 9, to: 13 }] });
      expect(revision).toMatchObject({ ok: true, root: 'hf:rIdH', ranges: [{ from: 5, to: 9 }] });
      const residentAnswers = computeAnchorTargetGeometry(
        resident.geometryReader,
        targets(resident.geometryReader),
        hidden(resident.geometryReader)
      );
      expect(residentAnswers.map((answer) => answer.ok && answer.rIds)).toEqual([
        ['rIdH'], ['rIdH'], undefined, false, ['rIdH'], ['rIdH'],
      ]);
      expect(
        residentAnswers.map((answer) => {
          if (!answer.ok) return answer;
          const { rIds: _, ...rest } = answer;
          return rest;
        })
      ).toEqual(answers);
      expect(resolveAnchorTarget(main, { kind: 'paragraph', paragraph: persisted }, main.version())).toMatchObject({
        ok: true,
        paragraph: { story: 'hf:rIdH' },
      });
    } finally {
      resident.destroy();
      main.destroy();
    }
  });
});
