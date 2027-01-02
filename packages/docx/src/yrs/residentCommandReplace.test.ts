import { afterEach, expect, test } from 'bun:test';
import { unzipContainer } from '../wasm/opc';
import { closeCommandEngines, command, execute, openCommandEngine, snapshot, texts, TIMEOUT } from './residentCommandTestSupport';

afterEach(closeCommandEngines);

test('replace_matches_is_atomic_version_checked_and_one_history_step', async () => {
  const arm = await openCommandEngine(['cat cat', 'cat']);
  const found = arm.engine.proposalEngine.findText({ text: 'cat', within: { kind: 'story', story: 'body' }, view: 'accepted' });
  if (!found.ok) throw new Error(found.failure.message);
  const targets = found.matches.map(match => match.range);
  const version = arm.engine.proposalEngine.version();
  const before = snapshot(arm);
  expect(execute(arm, command(arm, 'replaceMatches', { targets, text: 'dog', expectVersion: 'stale' }))).toMatchObject({ status: 'refused', reason: 'stale-version' });
  expect(snapshot(arm)).toEqual(before);
  expect(execute(arm, command(arm, 'replaceMatches', { targets: [targets[0]!, targets[0]!], text: 'dog', expectVersion: version }))).toMatchObject({ status: 'refused', reason: 'overlapping-steps' });
  expect(snapshot(arm)).toEqual(before);
  expect(execute(arm, command(arm, 'replaceMatches', { targets, text: 'wolf', expectVersion: version }))).toMatchObject({ status: 'applied' });
  expect(texts(arm)).toEqual(['wolf wolf', 'wolf']);
  expect(execute(arm, command(arm, 'undo', {}))).toMatchObject({ status: 'applied' });
  expect(texts(arm)).toEqual(['cat cat', 'cat']);
  expect(execute(arm, command(arm, 'redo', {}))).toMatchObject({ status: 'applied' });
  expect(texts(arm)).toEqual(['wolf wolf', 'wolf']);
}, TIMEOUT);

test('replace_matches_validates_all_targets_and_honors_readonly', async () => {
  const arm = await openCommandEngine(['cat']);
  const paraId = arm.state.selection!.focus.paraId;
  const target = { story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 3 }, view: 'accepted' as const };
  const version = arm.engine.proposalEngine.version();
  const before = snapshot(arm);
  expect(execute(arm, command(arm, 'replaceMatches', { targets: [target, { ...target, story: 'missing' }], text: 'dog', expectVersion: version }))).toMatchObject({ status: 'refused' });
  expect(snapshot(arm)).toEqual(before);
  arm.state.readOnly = true;
  expect(execute(arm, command(arm, 'replaceMatches', { targets: [target], text: 'dog', expectVersion: version }))).toMatchObject({ status: 'refused', reason: 'read-only' });
}, TIMEOUT);

test('a_replacement_takes_more_places_than_a_batch_and_goes_through_tracked_changes', async () => {
  const arm = await openCommandEngine([], { bodyXml: `<w:p><w:r><w:t xml:space="preserve">${'cat '.repeat(300)}</w:t></w:r></w:p>` +
    '<w:p><w:r><w:t xml:space="preserve">new </w:t></w:r><w:ins w:id="3" w:author="Ada"><w:r><w:t>cat</w:t></w:r></w:ins></w:p>' });
  const find = () => {
    const found = arm.engine.proposalEngine.findText({ text: 'cat', within: { kind: 'story', story: 'body' }, view: 'accepted', limit: 10000 });
    if (!found.ok) throw new Error(found.failure.message);
    return found.matches.map(match => match.range);
  };
  for (const suggesting of [undefined, { name: 'Ben', date: '2026-02-01T00:00:00Z' }]) {
    const targets = find();
    expect(targets).toHaveLength(301);
    const replaced = execute(arm, command(arm, 'replaceMatches', { targets, text: 'dog', expectVersion: arm.engine.proposalEngine.version(), suggesting }));
    expect(replaced).toMatchObject({ status: 'applied', editState: { replaced: { places: 301 } } });
    expect(find()).toHaveLength(0);
    const saved = new Uint8Array(await arm.engine.save(arm.bytes.slice(), arm.hostJson ?? '', undefined, [], { full: false }));
    const xml = new TextDecoder().decode(unzipContainer(saved)['word/document.xml']);
    expect([xml.split('dog').length - 1, xml.split('<w:del ').length - 1 > 0]).toEqual([301, !!suggesting]);
    expect(execute(arm, command(arm, 'undo', {}))).toMatchObject({ status: 'applied' });
    expect(find()).toHaveLength(301);
  }
}, TIMEOUT);

test('a_place_in_deleted_text_stays_in_the_original_view', async () => {
  const arm = await openCommandEngine([], { bodyXml: '<w:p><w:r><w:t xml:space="preserve">a cat and </w:t></w:r><w:del w:id="3" w:author="Ada"><w:r><w:delText>cat</w:delText></w:r></w:del><w:r><w:t xml:space="preserve"> end</w:t></w:r></w:p>' });
  const found = arm.engine.proposalEngine.findText({ text: 'cat', within: { kind: 'story', story: 'body' }, view: 'original' });
  if (!found.ok) throw new Error(found.failure.message);
  const targets = found.matches.map(match => match.range);
  expect(targets).toHaveLength(2);
  const before = snapshot(arm);
  const replace = (places: typeof targets) => execute(arm, command(arm, 'replaceMatches', { targets: places, text: 'dog', expectVersion: arm.engine.proposalEngine.version() }));
  expect(replace(targets.slice(1))).toMatchObject({ status: 'noop', editState: { replaced: { places: 0 } } });
  expect(snapshot(arm)).toEqual(before);
  expect(replace(targets)).toMatchObject({ status: 'applied', editState: { replaced: { places: 1 } } });
  const shown = arm.engine.proposalEngine.readParagraphs({ view: 'original' });
  expect(shown.ok && shown.paragraphs[0]!.text).toBe('a dog and cat end');
}, TIMEOUT);

test('open_controls_in_and_beside_locked_ones_are_replaced', async () => {
  const p = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
  const sdt = (lock: string, inner: string) => `<w:sdt><w:sdtPr>${lock ? `<w:lock w:val="${lock}"/>` : ''}</w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`;
  const arm = await openCommandEngine([], { bodyXml: p('one cat') + sdt('contentLocked', p('locked cat') + sdt('', p('field cat') + sdt('sdtContentLocked', p('deep cat')))) + sdt('', p('open cat')) + p('end cat') });
  const targets = arm.engine.geometryReader.storyIds().flatMap((story) => {
    const found = arm.engine.proposalEngine.findText({ text: 'cat', within: { kind: 'story', story }, view: 'accepted' });
    return found.ok ? found.matches.map((match) => match.range) : [];
  });
  expect(targets).toHaveLength(6);
  const done = execute(arm, command(arm, 'replaceMatches', { targets, text: 'dog', expectVersion: arm.engine.proposalEngine.version() }));
  expect(done).toMatchObject({ status: 'applied', editState: { replaced: { places: 4 } } });
}, TIMEOUT);
