import { afterEach, beforeEach, expect, test } from 'bun:test';
import { en } from '@betteroffice/docx-i18n';
import { toast } from 'sonner';
import { tellOutcome } from './commandNotice';

let before = 0;
beforeEach(() => { before = toast.getHistory().length; });
afterEach(() => { toast.dismiss(); });
const translate = (key: string) => key.split('.').reduce<unknown>((part, name) => (part as Record<string, unknown>)[name], en) as string;
const said = () => toast.getHistory().slice(before).map((entry) => ['title' in entry ? entry.title : undefined, entry.id]);
const refused = (kind: string, reason = 'locked-target') => tellOutcome(kind, { status: 'refused', reason }, translate as never);

test('a change refused in locked contents says so in one notice, however many keys are pressed', () => {
  for (const kind of ['insertText', 'insertText', 'deleteBackward', 'pasteFragment', 'toggleMark', 'insertTable']) refused(kind);
  expect(new Set(said().map((entry) => JSON.stringify(entry)))).toEqual(
    new Set([JSON.stringify(['This part of the document is locked.', 'docx-command'])]));
});

test('a refusal that is told elsewhere, one for another reason and an applied change say nothing here', () => {
  for (const kind of ['insertTableRow', 'deleteTable', 'moveEmbed', 'applyEdits']) refused(kind);
  refused('insertText', 'read-only');
  tellOutcome('insertText', { status: 'applied' }, translate as never);
  expect(said()).toEqual([]);
});

test('a format that left locked text out and a key that did nothing say so', () => {
  tellOutcome('insertText', { status: 'noop', reason: 'locked-target' }, translate as never);
  tellOutcome('toggleMark', { status: 'applied', reason: 'locked-target' }, translate as never);
  expect(new Set(said().map((entry) => JSON.stringify(entry)))).toEqual(new Set([JSON.stringify(['This part of the document is locked.', 'docx-command'])]));
});
