import type { createPeerlessShellController, PeerlessWorkerQuery } from './shellController';
import type { PeerlessInputIntent } from './inputEvents';

export type WorkerShellController = ReturnType<typeof createPeerlessShellController>;
export type WorkerPropertyQuery = PeerlessWorkerQuery<'properties'>;

export async function readWorkerSection(controller: WorkerShellController, { atCaret = true }: { atCaret?: boolean } = {}): Promise<WorkerPropertyQuery> {
  const selection = atCaret ? controller.getSnapshot().view?.workerSelection : undefined;
  const inBody = (story: string) => story === 'body' || story.startsWith('body:');
  if (selection && inBody(selection.anchor.story) && inBody(selection.focus.story)) {
    const first = await controller.query({ kind: 'sectionProperties', paragraphs: [] });
    const keys = first.value.sections.map(({ section }) => section);
    if (keys.length === 1) {
      const result = await controller.query({ kind: 'properties', target: { kind: 'section', section: keys[0]! } });
      if (result.value?.kind === 'section') return result;
    } else if (keys.length > 1) {
      const closings = keys.filter(section => section !== 'final');
      const second = await controller.query({ kind: 'sectionProperties', paragraphs: [
        { story: selection.anchor.story, paraId: selection.anchor.paraId },
        { story: selection.focus.story, paraId: selection.focus.paraId },
        ...closings.map(section => ({ story: 'body', paraId: section })),
      ] });
      const fresh = second.value.sections.map(({ section }) => section);
      if (fresh.length === keys.length && fresh.every((section, index) => section === keys[index])) {
        const answer = second.value.paragraphs;
        const closing = new Set(fresh.filter(section => section !== 'final'));
        const sectionFor = (end: { story: string; paraId: string }) => {
          const at = answer.findIndex(paragraph => paragraph.story === end.story && paragraph.paraId === end.paraId);
          if (at < 0) return null;
          for (let index = at; index < answer.length; index += 1) {
            const paragraph = answer[index]!;
            if (paragraph.story === 'body' && closing.has(paragraph.paraId)) return paragraph.paraId;
          }
          return 'final';
        };
        const anchor = sectionFor(selection.anchor);
        if (anchor !== null && anchor === sectionFor(selection.focus)) {
          const result = await controller.query({ kind: 'properties', target: { kind: 'section', section: anchor } });
          if (result.value?.kind === 'section') return result;
        }
      }
    }
  }
  const sections = await controller.query({ kind: 'sectionProperties', paragraphs: [] });
  const pageIndex = controller.ref.getCurrentPage() - 1;
  const page = controller.getSnapshot().view?.geometry?.pages.find(page => page.page.pageIndex === pageIndex);
  const source = sections.value.sections;
  const index = page?.displayPage?.sectionIndex;
  const section = index !== undefined && index >= 0 && index < source.length - 1 ? source[index]!.section : 'final';
  return controller.query({ kind: 'properties', target: { kind: 'section', section } });
}

export async function applyWorkerProperty(controller: WorkerShellController, query: PeerlessWorkerQuery, intent: PeerlessInputIntent,
  onError?: (error: Error) => void): Promise<boolean> {
  try {
    const env = controller.environment();
    if (env.readOnly || (env.mode !== 'editing' && !(env.mode === 'suggesting' && intent.kind === 'setHyperlink'))) throw new Error('Document is not editable');
    const result = await controller.applyQuery(query, omitUndefined(intent));
    if (!result.ok) throw new Error(result.failure.message);
    controller.ref.focus();
    return true;
  } catch (error) { onError?.(error instanceof Error ? error : new Error(String(error))); return false; }
}

function omitUndefined<T>(value: T): T {
  if (Array.isArray(value)) return value.map(omitUndefined) as T;
  if (value && typeof value === 'object' && Object.getPrototypeOf(value) === Object.prototype) {
    return Object.fromEntries(Object.entries(value).filter(([, value]) => value !== undefined).map(([key, value]) => [key, omitUndefined(value)])) as T;
  }
  return value;
}
