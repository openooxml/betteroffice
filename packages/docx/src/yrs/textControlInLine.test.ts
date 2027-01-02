import { expect, test } from 'bun:test';

import { control, docx, line, run, TEXT, xmlOf } from './__fixtures__/textControls';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';

const SEVERAL = '<w:text w:multiLine="1"/>';
const LOCKED = '<w:lock w:val="contentLocked"/><w:text/>';
const file = (kind: string) =>
  docx(line(run('Name: ') + control(kind, run('title')) + run(' behind')) + line(run('last')));
const write = (session: YrsSession, text: string) => {
  const [{ paraId }] = session.paragraphs('body');
  session.setContentControlValueAt({ story: 'body', paraId, offset: 'Name: '.length }, text);
};
const words = async (session: YrsSession) => {
  const xml = xmlOf(new Uint8Array((await saveYrsDocx(session, { updateModifiedDate: false })).bytes));
  const parts = xml.slice(0, xml.indexOf('last')).matchAll(/<w:t(?: [^>]*)?>([^<]*)<|(<w:br\/>)/g);
  return [...parts].map(([, text, br]) => (br ? '^' : text)).join('');
};

test('the text of a control in a line is written whole, and undone in one step', async () => {
  const session = await createYrsSession({ clientId: 5 });
  session.openDocx(file(SEVERAL), true);
  write(session, 'one\ntwo');
  expect(await words(session)).toBe('Name: one^two behind');
  session.undo();
  expect(await words(session)).toBe('Name: title behind');
  session.destroy();
});

test('a text with several lines and a locked control are refused', async () => {
  for (const [kind, text] of [[TEXT, 'one\ntwo'], [LOCKED, 'one']]) {
    const session = await createYrsSession({ clientId: 5 });
    session.openDocx(file(kind), true);
    expect(() => write(session, text)).toThrow();
    expect(await words(session)).toBe('Name: title behind');
    session.destroy();
  }
});

test('of two texts written at once one stands whole, the same for both people', async () => {
  for (const [first, second] of [['their own title', 'mine'], ['a', 'title and more'], ['title one', 'title two']]) {
    const bytes = file(TEXT);
    const people = await Promise.all([5, 6].map((clientId) => createYrsSession({ clientId })));
    people[0].openDocx(bytes.slice(), true);
    people[1].openDocx(bytes.slice(), false);
    people[1].loadState(people[0].encodeStateAsUpdate());
    write(people[0], first);
    write(people[1], second);
    const states = people.map((session) => session.encodeStateAsUpdate());
    people[0].applyUpdate(states[1]);
    people[1].applyUpdate(states[0]);
    const [one, other] = [await words(people[0]), await words(people[1])];
    expect(other).toBe(one);
    expect([first, second].map((text) => `Name: ${text} behind`)).toContain(one);
    for (const session of people) session.destroy();
  }
});
