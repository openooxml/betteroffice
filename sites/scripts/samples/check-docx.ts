import { createYrsSession, saveYrsDocx, type YrsSession } from '@betteroffice/docx/yrs';
import { partText } from './compare.ts';
import type { EngineRun } from './check-pptx.ts';
import type { DocxEdit } from './docx.ts';

const REVISION_TAGS = ['ins', 'del', 'moveFrom', 'moveTo', 'rPrChange'] as const;

interface RevisionCounts {
  [tag: string]: { count: number; withAuthor: number; authors: string[] };
}

function revisionCounts(file: Uint8Array): RevisionCounts {
  const xml = partText(file, 'word/document.xml');
  return Object.fromEntries(
    REVISION_TAGS.map((tag) => {
      const found = [...xml.matchAll(new RegExp(`<w:${tag}(\\s[^>]*)?/?>`, 'g'))];
      const authors = found.map(([text]) => text.match(/w:author="([^"]+)"/)?.[1]).filter((name) => name !== undefined);
      return [`w:${tag}`, { count: found.length, withAuthor: authors.length, authors: [...new Set(authors)].sort() }];
    }),
  );
}

async function open(bytes: Uint8Array): Promise<YrsSession> {
  const session = await createYrsSession();
  session.openDocx(bytes, true);
  return session;
}

const paragraphs = (session: YrsSession) =>
  session.storyIds().flatMap((story) => {
    const read = session.readParagraphs({ view: 'accepted', story });
    return read.ok ? read.paragraphs.map((item) => ({ ...item, story })) : [];
  });

function paragraphsKept(before: Uint8Array, after: Uint8Array): { total: number; identical: number } {
  const split = (file: Uint8Array): string[] =>
    partText(file, 'word/document.xml').match(/<w:p [\s\S]*?<\/w:p>/g) ?? [];
  const [old, next] = [split(before), new Set(split(after))];
  return { total: old.length, identical: old.filter((paragraph) => next.has(paragraph)).length };
}

const commentText = (body: unknown): string => {
  const texts: string[] = [];
  JSON.stringify(body, (key, value) => {
    if (key === 'text' && typeof value === 'string') texts.push(value);
    return value;
  });
  return texts.join('');
};

function apply(session: YrsSession, edit: DocxEdit): string | undefined {
  if (edit.kind === 'text') {
    const target = paragraphs(session).find((item) => item.text === edit.within);
    if (!target) return `No paragraph “${edit.within}”`;
    const result = session.applyEdits({
      expectVersion: session.version(),
      steps: [
        {
          op: 'replaceText',
          target: {
            kind: 'search',
            text: edit.find,
            within: { kind: 'paragraph', story: target.story, paraId: target.paraId },
            view: 'accepted',
          },
          text: edit.replace,
        },
      ],
    });
    return result.ok ? undefined : `Edit refused: ${result.failure.code}: ${result.failure.message}`;
  }
  if (edit.kind === 'review') {
    const revision = (kind: string, preview: string): string => {
      const found = session.listRevisions().find((item) => item.kind === kind && item.preview === preview);
      if (!found) throw new Error(`No ${kind} “${preview}”`);
      return found.revisionId;
    };
    session.acceptChange({ revisionId: revision('insertion', edit.accept) });
    session.rejectChange({ revisionId: revision('deletion', edit.reject) });
    return undefined;
  }
  const parent = session.listComments().find((comment) => commentText(comment.body) === edit.to);
  if (!parent) return `No comment “${edit.to}”`;
  const ranges = session.searchText(edit.anchor).map(({ story, paraId, start, end }) => ({
    story,
    start: { paraId, offset: start },
    end: { paraId, offset: end },
  }));
  const body = [{ type: 'paragraph', content: [{ type: 'run', content: [{ type: 'text', text: edit.text }] }] }];
  const { commentId } = session.addComment(ranges, edit.author, edit.date, body);
  session.updateComment(commentId, { parentId: parent.id });
  return undefined;
}

function found(session: YrsSession, saved: Uint8Array, edit: DocxEdit): boolean {
  if (edit.kind === 'text') {
    const texts = paragraphs(session).map((item) => item.text);
    const now = edit.within.replace(edit.find, edit.replace);
    return texts.includes(now) && !texts.includes(edit.within);
  }
  if (edit.kind === 'review') {
    const open = session.listRevisions().map((item) => item.preview);
    const text = paragraphs(session).map((item) => item.text).join('\n');
    const plain = partText(saved, 'word/document.xml').replace(/<w:(ins|del)\b[^>]*[^/]>.*?<\/w:\1>/g, '');
    return [edit.accept, edit.reject].every(
      (value) => !open.includes(value) && text.includes(value) && plain.includes(value),
    );
  }
  const comments = session.listComments();
  const reply = comments.find((comment) => commentText(comment.body) === edit.text);
  const parent = comments.find((comment) => comment.id === reply?.parentId);
  return reply?.author === edit.author && commentText(parent?.body) === edit.to;
}

export async function checkDocx(
  bytes: Uint8Array,
  edit: DocxEdit,
): Promise<EngineRun & { extra: Record<string, unknown> }> {
  const session = await open(bytes);
  const refused = apply(session, edit);
  const { bytes: output } = await saveYrsDocx(session);
  const saved = new Uint8Array(output);
  session.destroy();
  const again = await open(saved);
  const extra: Record<string, unknown> = {
    paragraphs: paragraphsKept(bytes, saved),
    revisions: { before: revisionCounts(bytes), after: revisionCounts(saved) },
  };
  if (edit.kind === 'reply') {
    extra.comments = again.listComments().map((comment) => ({
      author: comment.author,
      date: comment.date,
      text: commentText(comment.body),
      replyTo: comment.parentId,
    }));
  }
  const editFound = !refused && found(again, saved, edit);
  again.destroy();
  return { saved, reopened: true, editFound, extra, ...(refused ? { problem: refused } : {}) };
}
