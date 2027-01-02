import type { createPeerlessShellController, PeerlessWorkerQuery } from './shellController';
import type { PeerlessInputIntent } from './inputEvents';

export type WorkerShellController = ReturnType<typeof createPeerlessShellController>;
export type WorkerPropertyQuery = PeerlessWorkerQuery<'properties'>;

function sectionAt(paragraphs: readonly { story: string; paraId: string }[], closings: readonly string[],
  end: { story: string; paraId: string }): string {
  const at = paragraphs.findIndex(({ story, paraId }) => story === end.story && paraId === end.paraId);
  return paragraphs.slice(at).find(({ story, paraId }) => story === 'body' && closings.includes(paraId))?.paraId ?? 'final';
}

export async function readWorkerSection(controller: WorkerShellController, { atCaret = true }: { atCaret?: boolean } = {}): Promise<WorkerPropertyQuery> {
  const inBody = ({ story }: { story: string }) => story === 'body' || story.startsWith('body:');
  const identity = () => JSON.stringify(controller.getSnapshot().view?.identity);
  const opened = identity();
  for (let attempt = 0; atCaret && attempt < 3 && controller.getSnapshot().view?.workerSelection; attempt += 1) {
    try {
      const { version, value: { sections }, selection } = await controller.query({ kind: 'sectionProperties', paragraphs: [] });
      const closings = sections.map(({ section }) => section).filter(section => section !== 'final');
      if (!selection || !inBody(selection.anchor) || !inBody(selection.focus)) break;
      let target = 'final';
      if (closings.length > 0) {
        const ends = [selection.anchor, selection.focus].map(({ story, paraId }) => ({ story, paraId }));
        const ordered = await controller.query({ kind: 'sectionProperties',
          paragraphs: [...ends, ...closings.map(paraId => ({ story: 'body', paraId }))] });
        if (ordered.version !== version) continue;
        const { paragraphs } = ordered.value;
        const [section, other] = ends.map(end => sectionAt(paragraphs, closings, end));
        if (paragraphs.length !== ends.length + closings.length || section !== other) break;
        target = section!;
      }
      const result = await controller.query({ kind: 'properties', target: { kind: 'section', section: target } });
      if (result.value && result.version === version) return result;
    } catch (error) { if (identity() !== opened) throw error; }
  }
  const parts = await controller.query({ kind: 'partSnapshot' });
  const pageIndex = controller.ref.getCurrentPage() - 1;
  const page = controller.getSnapshot().view?.geometry?.pages.find(page => page.page.pageIndex === pageIndex);
  const source = parts.value.metadata.body.sections ?? [];
  const index = page?.displayPage?.sectionIndex;
  const section = index !== undefined && index >= 0 && index < source.length - 1 ? source[index]?.id ?? String(index) : 'final';
  return controller.query({ kind: 'properties', target: { kind: 'section', section } });
}

export async function applyWorkerProperty(controller: WorkerShellController, query: PeerlessWorkerQuery, intent: PeerlessInputIntent,
  onError?: (error: Error) => void, refocus = () => true): Promise<boolean> {
  try {
    const env = controller.environment();
    if (env.readOnly || (env.mode !== 'editing' && !(env.mode === 'suggesting' && intent.kind === 'setHyperlink'))) throw new Error('Document is not editable');
    const result = await controller.applyQuery(query, omitUndefined(intent));
    if (!result.ok) throw new Error(result.failure.message);
    if (refocus()) controller.ref.focus();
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
