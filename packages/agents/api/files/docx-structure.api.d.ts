// @betteroffice/agents declaration docx-structure.d.ts
// Regenerate: bun scripts/api-surface.ts --write agents
import type { YrsSession } from '@betteroffice/docx/yrs';
/** Model counts of one package part, from the stories rooted in it. */
export interface DocxPartCounts {
    paragraphs: number;
    tables: number;
    rows: number;
    cells: number;
    drawings: number;
    notes: number;
    controls: number;
    fields: Record<string, number>;
}
/** Model counts the structural comparison uses to tell edits apart from save losses. */
export interface DocxModelCounts {
    comments: number;
    parts: Record<string, DocxPartCounts>;
}
export interface StructureLoss {
    part: string;
    kind: 'part' | 'element' | 'field' | 'relationship' | 'reference' | 'contentType';
    name: string;
    source: number;
    saved: number;
    explained?: number;
}
export interface StructureReport {
    ok: boolean;
    /** One line for the reader; names unattributed drops even when `ok` is true. */
    summary: string;
    lost: StructureLoss[];
    unattributed: StructureLoss[];
    counts: {
        part: string;
        element: string;
        source: number;
        saved: number;
    }[];
    parts: {
        source: number;
        saved: number;
    };
    fields: {
        source: number;
        saved: number;
    };
    drawings: {
        source: number;
        saved: number;
    };
    relationships: {
        source: number;
        saved: number;
    };
    truncated?: true;
    ms: number;
}
/** Collapses whitespace between field instruction tokens; quoted arguments keep theirs. */
export declare function normalizeInstruction(instruction: string): string;
export declare function docxModelCounts(session: YrsSession): DocxModelCounts;
/**
 * Compares the saved package with its source, part by part. A loss counts only beyond what the
 * edits explain: the change the session model shows between open and save for the same kind.
 */
export declare function compareDocxStructure(source: Uint8Array, saved: Uint8Array, before: DocxModelCounts, after: DocxModelCounts): Promise<StructureReport>;
