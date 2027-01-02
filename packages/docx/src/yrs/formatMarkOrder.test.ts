import { expect, test } from 'bun:test';

import { createYrsSession, type YrsSession } from './index';

/** How much `session` has written, in units of its document. */
function written(session: YrsSession): number {
  const bytes = session.encodeStateVector();
  let at = 0;
  const read = () => {
    let value = 0;
    for (let scale = 1; ; scale *= 128) {
      const byte = bytes[at++]!;
      value += (byte & 127) * scale;
      if (byte < 128) return value;
    }
  };
  let units = 0;
  for (let clients = read(); clients > 0; clients--) { read(); units += read(); }
  return units;
}

const range = (paraId: string, start: number, end: number) => ({ story: 'body', start: { paraId, offset: start }, end: { paraId, offset: end } });
const ALL = { bold: true, italic: true, strike: true } as const;
const AUTHOR = { name: 'Ada', date: '2026-01-05T10:00:00Z' };
type Act = (session: YrsSession, paraId: string) => unknown;
const formatted: Act = (session, paraId) => session.formatRange(range(paraId, 0, 4), ALL);
const inserted: Act = (session, paraId) => {
  const { ok } = session.applyEdits({ expectVersion: session.version(), steps: [{ op: 'insertText', target: { kind: 'paragraph', story: 'body', paraId }, at: 'start', runs: [{ text: 'word', marks: ALL }] }] });
  expect(ok).toBe(true);
};
const COURSES: Record<string, Act[]> = {
  formatted_words_made_bold_with_more: [formatted, (session, paraId) => session.formatRange(range(paraId, 0, 6), { bold: true })],
  formatted_words_made_bold_and_yellow: [formatted, (session, paraId) => session.formatRange(range(paraId, 0, 4), { bold: true, highlight: 'yellow' })],
  words_of_a_program_made_bold_with_more: [inserted, (session, paraId) => session.formatRange(range(paraId, 0, 6), { bold: true })],
  words_suggested_in_formatted_ones_made_bold: [formatted, (session, paraId) => session.replaceRange(range(paraId, 1, 3), 'new', AUTHOR), (session, paraId) => session.formatRange(range(paraId, 0, 7), { bold: true })],
};

for (const [what, acts] of Object.entries(COURSES)) test(`${what}_write_the_same_every_time`, async () => {
  const seen = new Set<string>();
  for (let time = 0; time < 32; time++) {
    const session = await createYrsSession({ clientId: 7 });
    try {
      const { paraId } = session.createStory('body', 'abcdefgh');
      seen.add(acts.map(act => { const before = written(session); act(session, paraId); return written(session) - before; }).join(' '));
    } finally { session.destroy(); }
  }
  expect([...seen]).toHaveLength(1);
});
