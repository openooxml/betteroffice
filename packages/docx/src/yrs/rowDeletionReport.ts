import { isWrittenByCanonical } from '../docx/headerFooterAliasProjection';
import { RELATIONSHIP_TYPES } from '../docx/relsParser';
import type { BlockContent, Document, TrackedChangeInfo } from '../types/document';
import { resolvedRelationshipTarget } from './listDefinitionSave';
import type { DocxDroppedStructure, DocxSessionSave } from './saveYrsDocx';

const pairedInsertions = new WeakSet<TrackedChangeInfo>();
let sawPair = false;

export function noteRowPair(insertion: TrackedChangeInfo): void {
  pairedInsertions.add(insertion);
  sawPair = true;
}

function hasPair(blocks: BlockContent[]): boolean {
  return blocks.some(block => {
    if (block.type === 'blockSdt') return hasPair(block.content);
    return block.type === 'table' && block.rows.some(row =>
      (row.structuralChange?.type === 'tableRowInsertion' && !row.deletionAfterInsertion && pairedInsertions.has(row.structuralChange.info)) ||
      row.cells.some(cell => hasPair(cell.content))
    );
  });
}

export function reportRowDeletions(
  document: Document, dropped: DocxDroppedStructure[] = [], capture?: DocxSessionSave
): DocxDroppedStructure[] | undefined {
  if (!sawPair) return dropped.length ? dropped : undefined;
  try {
    const pkg = document.package;
    const identities = capture?.identities.paragraphs;
    const body = identities?.find(({ source, session }) =>
      source && (session?.story === 'body' || session?.story.startsWith('body:'))
    );
    const uri = body?.source?.partUri ?? identities?.find(p => p.persisted?.story.kind === 'body')?.persisted?.story.partUri;
    const bodyPart = uri?.replace(/^\//, '') ?? 'word/document.xml';
    const report = (part: string) => {
      if (dropped.some(item => item.part === part && item.dropped.includes('w:del'))) return;
      const entry = dropped.find(item => item.part === part);
      if (!entry) dropped.push({ part, dropped: ['w:del'], paragraphs: [] });
      else entry.dropped.push('w:del');
    };
    if (hasPair(pkg.document.content)) report(bodyPart);
    for (const kind of ['footnotes', 'endnotes'] as const) {
      if (pkg[kind]?.some(note => hasPair(note.content))) report(`word/${kind}.xml`);
    }
    for (const [entries, type] of [[pkg.headers, RELATIONSHIP_TYPES.header], [pkg.footers, RELATIONSHIP_TYPES.footer]] as const) {
      if (!entries) continue;
      for (const [id, story] of entries) {
        const rel = pkg.relationships?.get(id);
        if (!rel?.target || rel.targetMode === 'External' || rel.type !== type) continue;
        if (isWrittenByCanonical(story, entries) || !hasPair(story.content)) continue;
        let part = rel.target;
        try {
          part = resolvedRelationshipTarget(bodyPart, rel.target) || part;
        } catch {}
        report(part);
      }
    }
  } catch {}
  return dropped.length ? dropped : undefined;
}
