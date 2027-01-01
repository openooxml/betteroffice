import { discardCommandPresentation, SessionFailure } from '@betteroffice/docx/worker';
import type { DocxCommandAck, DocxCommandConnection, DocxCommandEnvelope, DocxCommandSelection } from '@betteroffice/docx/worker';

type ResidentEdit = DocxCommandConnection['client']['call']['edit'];
type Sent = Pick<DocxCommandEnvelope, 'kind' | 'payload'>;

/** Commands that change nothing a person misses. One that was answered says itself whether it changed something. */
const WITHOUT_CHANGE: ReadonlySet<string> = new Set(['select', 'navigate', 'selectPoint', 'extendSelection', 'selectTableCells',
  'openPart', 'setReadOnly', 'setRenderEnvironment', 'setFontEnvironment']);

/** Commands that find their place on the page as it is laid out. */
const POINTED: ReadonlySet<string> = new Set(['navigate', 'selectPoint', 'extendSelection']);

/** How a command ended. */
interface Answer {
  /** Its outcome, what was selected then and how much the worker had written: the same again when it is played as the first time. */
  spelled: string;
  selection: DocxCommandSelection | null;
  /** The undo steps there were then, as the first worker counted them. */
  steps: number;
  again: NonNullable<DocxCommandEnvelope['again']>;
}

/**
 * Keeps how each command since the last checkpoint ended, and plays them again on the worker that takes over from a lost one. A command
 * counts as played only when it ends as it did the first time. Otherwise the next worker leaves it out, and with it all that was sent
 * behind it, since that names what the document holds by a count that is another one there.
 */
export function createCommandReplay() {
  const sent = new Map<number, Sent & { told: boolean }>();
  const answers = new Map<number, Answer>();
  /** What was left out, and what was never sent as it went with it. */
  const gone: Sent[] = [];
  const unsent: Sent[] = [];
  /** The first command that is left out. */
  let cut = Infinity;
  /** The undo steps there were at the last checkpoint. */
  let startSteps = 0;
  /** The undo steps on the worker that plays the commands again: at its start, and behind each command. */
  let here = { start: 0, behind: new Map<number, number>() };

  function edits(resident: DocxCommandConnection, refusedSeqs?: readonly number[]): ResidentEdit {
    let { version, editState, end } = resident.initial;
    let selection: DocxCommandSelection | null | undefined = resident.initial.selection;
    here = { start: end?.steps ?? 0, behind: new Map() };
    const { start, behind } = here;
    /** How far the worker was behind the last command that is kept. What a refused one met is told with the next. */
    let kept = end;
    /** The undo steps the first worker had behind the last command, and those this one had whenever that one had as many. */
    let there = startSteps;
    const level = new Map([[startSteps, start]]);
    const heard = (ack: DocxCommandAck, seq: number): Answer => {
      version = ack.version;
      if ('selection' in ack) selection = ack.selection;
      if (ack.editState) editState = ack.editState;
      end = ack.end;
      const { tableContext, pageNumbers } = editState ?? {};
      const at = ({ story, paraId, offset }: DocxCommandSelection['anchor']) => [story, paraId, offset];
      return {
        spelled: JSON.stringify([statusOf(ack, seq), end?.written, selection && [at(selection.anchor), at(selection.focus)],
          tableContext?.hasMultiCellSelection ? tableContext : null, pageNumbers?.seq === seq ? pageNumbers.result : null]),
        selection: selection ?? null, steps: end?.steps ?? 0,
        again: { newStep: (end?.steps ?? 0) > (kept?.steps ?? 0), saved: (end?.saves ?? 0) > (kept?.saves ?? 0) },
      };
    };
    const { edit } = resident.client.call;
    /** Keeps a command that was accepted, and names it to the person when it is left out later if it changed something. */
    const keep = ({ seq, kind, payload }: DocxCommandEnvelope, ack: DocxCommandAck, answer: Answer) => {
      const status = statusOf(ack, seq);
      if (status === 'applied') sent.set(seq, { kind, payload, told: true });
      else if (status === 'noop' || status === 'refused') sent.delete(seq);
      if (status !== 'applied' && status !== 'noop') return false;
      answers.set(seq, answer);
      kept = end;
      return true;
    };
    if (refusedSeqs) cut = Math.min(cut, ...refusedSeqs.filter(seq => answers.has(seq)));
    return async command => {
      const { seq, kind, payload } = command;
      if (!command.replay) {
        sent.set(seq, { kind, payload, told: !WITHOUT_CHANGE.has(kind) });
        // What was left out makes the versions here lower than those the person saw.
        const ack = await edit(refusedSeqs ? { ...command, basis: { ...command.basis, version: Math.min(command.basis.version, version) } } : command);
        keep(command, ack, heard(ack, seq));
        return ack;
      }
      const basis = { ...command.basis, version: Math.min(command.basis.version, version) };
      if (seq >= cut) {
        const ack = await edit({ ...command, basis, payload: { leftOut: true } } as unknown as DocxCommandEnvelope);
        heard(ack, seq);
        return { ...ack, outcomes: [{ seq, status: 'refused', reason: 'left-out', committed: false }] };
      }
      const first = answers.get(seq);
      const ack = await edit({ ...command, basis,
        ...(first ? { again: { ...first.again, ...(first.selection && POINTED.has(kind) ? { landed: first.selection } : {}) } } : {}) });
      const before = kept?.steps ?? 0;
      const answer = heard(ack, seq);
      const { steps } = answer;
      if (!first) {
        // Refused as it would have been without all this: who sent it is told.
        if (!keep(command, ack, { ...answer, steps: there + steps - before })) {
          if (!('found' in payload && payload.found)) return ack;
          // The words Find showed are gone: what was typed on them is left out with them, and told.
          cut = seq;
          discardCommandPresentation(ack.frame);
          throw new SessionFailure('crash', `Command ${seq} (${kind}) no longer finds its words`);
        }
      } else {
        // Steps are taken back to where they were taken back to. One that began before the checkpoint is a shorter one here.
        const undone = kind === 'undo' || kind === 'redo' || first.steps < there;
        if (first.spelled !== answer.spelled || (undone && level.get(first.steps) !== steps)) {
          cut = seq;
          discardCommandPresentation(ack.frame);
          throw new SessionFailure('crash', `Command ${seq} (${kind}) ended with ${answer.spelled}, the first time with ${first.spelled}`);
        }
        kept = end;
      }
      const from = there;
      there = answers.get(seq)!.steps;
      // What one command split into several steps may be split elsewhere here.
      for (let step = from + 1; step < there; step += 1) level.delete(step);
      level.set(there, steps);
      behind.set(seq, steps);
      return ack;
    };
  }

  return {
    /** Sends commands to `resident`; `refusedSeqs` are those a worker lost before it did not take. */
    edits,
    /** Forgets what a checkpoint holds. */
    forget(throughSeq: number) {
      for (const [seq, { steps }] of answers) if (seq <= throughSeq) { startSteps = steps; answers.delete(seq); }
      for (const seq of sent.keys()) if (seq <= throughSeq) sent.delete(seq);
    },
    /** Notes a command that was dropped before it was sent. */
    dropped(command: Sent) { if (!WITHOUT_CHANGE.has(command.kind)) unsent.push(command); },
    /** Ends a recovery that left out `seqs`: whether what was typed for the page before it would now go to another place. */
    leftOut(seqs: readonly number[]): boolean {
      const left = seqs.some(seq => seq >= cut || sent.has(seq));
      cut = Infinity;
      startSteps = here.start;
      for (const [seq, steps] of here.behind) answers.set(seq, { ...answers.get(seq)!, steps });
      gone.push(...seqs.flatMap(seq => sent.get(seq)?.told ? sent.get(seq)! : []));
      for (const seq of seqs) { sent.delete(seq); answers.delete(seq); }
      return left;
    },
    /** What there is to tell of since the last time: the text that was typed, and whether more than text was among it. */
    told(): { typed: string; more: boolean } | undefined {
      const left = [...gone.splice(0), ...unsent.splice(0)];
      if (!left.length) return undefined;
      const typed = left.reduce(withTyped, '');
      return { typed: typed.trim() && typed, more: !typed.trim() || left.some(command => withTyped('', command) === '') };
    },
  };
}

const statusOf = (ack: DocxCommandAck, seq: number) => ack.outcomes.find(outcome => outcome.seq === seq)?.status;

/** `typed` with what a command types behind it. */
function withTyped(typed: string, { kind, payload }: Sent): string {
  if (kind === 'paragraphBreak' || kind === 'lineBreak') return `${typed}\n`;
  const { text, replaceBefore, fragment } = payload as { text?: unknown; replaceBefore?: string; fragment?: { paragraphs?: { text: string }[] } };
  if (kind === 'pasteFragment') return typed + (fragment?.paragraphs ?? []).map(paragraph => paragraph.text).join('\n');
  if ((kind !== 'insertText' && kind !== 'replaceSelection') || typeof text !== 'string') return typed;
  return (replaceBefore && typed.endsWith(replaceBefore) ? typed.slice(0, -replaceBefore.length) : typed) + text;
}
