import { useCallback, useMemo, useRef, useState, type Dispatch, type SetStateAction } from 'react';
import type { CommentCallbacks } from '../../../hooks/useCommentSidebarItems';
import { Tooltip } from '../../ui/Tooltip';
import { MaterialSymbol } from '../../ui/Icons';
import type { createPeerlessShellController, WorkerCommentAction, WorkerCommentDraft } from './shellController';
import { useTranslation } from '../../../i18n';
import type { DocxCommandResult } from '../../../commands/types';
import { useDocumentLayoutEffect } from '../../../../../../shared/documentEffect';

export function useWorkerComments(options: {
  controller: ReturnType<typeof createPeerlessShellController>;
  documentKey: string | undefined;
  readOnly: boolean;
  setOpen: Dispatch<SetStateAction<boolean>>;
  setExpanded: Dispatch<SetStateAction<string | null>>;
  selectionAnchor(): { y: number; right: number } | null;
  focus(): void;
  onError(error: Error): void;
  notify(result: DocxCommandResult, answer?: string): void;
  /** Called at a press that resolves, reopens or deletes a thread. */
  pressed?(): void;
}) {
  const { controller, documentKey, readOnly, setOpen, setExpanded, selectionAnchor, focus, onError, notify, pressed } = options;
  const [draft, setDraft] = useState<{ draft: WorkerCommentDraft; y: number } | null>(null);
  /** Presses under way, and the threads they deleted: a second press on either is part of the first. */
  const presses = useRef({ running: new Map<string, Promise<boolean>>(), deleted: new Set<number>() });
  useDocumentLayoutEffect(() => {
    setDraft(null);
    return () => { presses.current = { running: new Map(), deleted: new Set() }; };
  }, [documentKey]);
  const beginAddComment = useCallback(async () => {
    try {
      const next = await controller.beginComment();
      const anchor = selectionAnchor();
      if (!next || !anchor) return;
      setOpen(true);
      setDraft({ draft: next, y: anchor.y });
    } catch (error) { onError(error instanceof Error ? error : new Error(String(error))); }
  }, [controller, onError, selectionAnchor, setOpen]);
  const callbacks = useMemo<CommentCallbacks>(() => {
    const run = async (action: WorkerCommentAction) => {
      const answer = action.kind === 'reply' || action.kind === 'changeReply' ? action.text : undefined;
      const pressed = presses.current;
      const { deleted } = pressed;
      // The document may be another or the editor gone by the time the answer comes: what was pressed in the last one is not told over the next.
      const tell = (result: DocxCommandResult) => { if (presses.current === pressed) notify(result, answer); };
      try {
        const result = await controller.comment(action);
        if (action.kind === 'delete') {
          if (result.ok) deleted.add(action.id);
          else if (result.failure.message === 'unknown-comment' && deleted.has(action.id)) return true;
        }
        if (!result.ok) onError(new Error(result.failure.message));
        tell(result);
        return result.ok;
      } catch (error) {
        const { message } = error instanceof Error ? error : new Error(String(error));
        onError(error instanceof Error ? error : new Error(message));
        tell({ ok: false, failure: { code: 'command-failed', message } });
        return false;
      }
    };
    const once = (action: Extract<WorkerCommentAction, { kind: 'resolve' | 'reopen' | 'delete' }>) => {
      pressed?.();
      const { running } = presses.current;
      const key = `${action.kind} ${action.id}`;
      const press = running.get(key) ?? run(action).finally(() => running.delete(key));
      running.set(key, press);
    };
    return {
      onCommentReply: (id, text) => run({ kind: 'reply', id, text }),
      onTrackedChangeReply: (id, text) => run({ kind: 'changeReply', id, text }),
      onCommentResolve: (id) => { once({ kind: 'resolve', id }); setExpanded(item => item === `comment-${id}` ? null : item); },
      onCommentUnresolve: (id) => { once({ kind: 'reopen', id }); },
      onCommentDelete: (id) => { once({ kind: 'delete', id }); },
      onAddComment: async (text) => {
        if (!draft || !await run({ kind: 'add', draft: draft.draft, text })) return false;
        setDraft(current => current === draft ? null : current);
        return true;
      },
      onCancelAddComment: () => { setDraft(null); focus(); },
    };
  }, [controller, draft, focus, notify, onError, setExpanded, pressed]);
  return { callbacks, beginAddComment, adding: draft !== null, composerHidden: draft !== null && readOnly, addCommentY: draft?.y ?? null };
}

export function WorkerCommentButton({ top, left, onAdd }: { top: number; left: number; onAdd(): void }) {
  const { t } = useTranslation();
  return <Tooltip content={t('editor.addComment')} side="bottom" delayMs={300}>
    <button type="button" aria-label={t('editor.addComment')} onMouseDown={(event) => { event.preventDefault(); event.stopPropagation(); onAdd(); }}
      style={{ position: 'absolute', top, left, transform: 'translate(-50%, -50%)', zIndex: 50, width: 28, height: 28, borderRadius: 6,
        border: '1px solid var(--doc-focus-ring)', backgroundColor: 'var(--doc-surface)', color: 'var(--doc-primary)', cursor: 'pointer',
        display: 'flex', alignItems: 'center', justifyContent: 'center', boxShadow: '0 1px 3px var(--doc-shadow)' }}>
      <MaterialSymbol name="add_comment" size={16} />
    </button>
  </Tooltip>;
}
