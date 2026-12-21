import { isWrittenByCanonical } from '../docx/headerFooterAliasProjection';
import { RELATIONSHIP_TYPES } from '../docx/relsParser';
import type { BlockContent, Document, TrackedChangeInfo } from '../types/document';
import { resolvedRelationshipTarget } from './listDefinitionSave';
import type { DocxDroppedStructure, DocxSessionSave } from './saveYrsDocx';

export const pairedInsertions = new WeakSet<TrackedChangeInfo>();
export const mayHaveRowDeletions = new WeakSet<Document['package']>();

export function carryRowDeletions(from: Document, to: Document): Document {
  if (mayHaveRowDeletions.has(from.package)) mayHaveRowDeletions.add(to.package);
  return to;
}

function hasPair(blocks: BlockContent[]): boolean {
  return blocks.some(block => {
    if (block.type === 'blockSdt') return hasPair(block.content);
    return block.type === 'table' && block.rows.some(row =>
      (row.structuralChange?.type === 'tableRowInsertion' && pairedInsertions.has(row.structuralChange.info)) ||
      row.cells.some(cell => hasPair(cell.content))
    );
  });
}

export function reportRowDeletions(
  document: Document, dropped: DocxDroppedStructure[] = [], capture?: DocxSessionSave
): DocxDroppedStructure[] | undefined {
  try {
    const pkg = document.package;
    if (!mayHaveRowDeletions.has(pkg)) return dropped.length ? dropped : undefined;
    const body = capture?.identities.paragraphs.find(({ source, session }) =>
      source && (session?.story === 'body' || session?.story.startsWith('body:'))
    );
    const bodyPart = body?.source?.partUri.replace(/^\//, '') ?? 'word/document.xml';
    const report = (part: string) => {
      const entry = dropped.find(item => item.part === part);
      if (!entry) dropped.push({ part, dropped: ['w:del'], paragraphs: [] });
      else if (!entry.dropped.includes('w:del')) entry.dropped.push('w:del');
    };
    if (hasPair(pkg.document.content)) report(bodyPart);
    for (const kind of ['footnotes', 'endnotes'] as const) {
      if (pkg[kind]?.some(note => hasPair(note.content))) report(`word/${kind}.xml`);
    }
    for (const [entries, type] of [[pkg.headers, RELATIONSHIP_TYPES.header], [pkg.footers, RELATIONSHIP_TYPES.footer]] as const) {
      if (!entries) continue;
      for (const [id, story] of entries) {
        if (isWrittenByCanonical(story, entries) || !hasPair(story.content)) continue;
        const rel = pkg.relationships?.get(id);
        if (rel && (rel.targetMode === 'External' || rel.type !== type)) continue;
        let part = rel?.target || `hf:${id}`;
        try {
          if (rel?.target) part = resolvedRelationshipTarget(bodyPart, rel.target) || part;
        } catch {}
        report(part);
      }
    }
  } catch {}
  return dropped.length ? dropped : undefined;
}
