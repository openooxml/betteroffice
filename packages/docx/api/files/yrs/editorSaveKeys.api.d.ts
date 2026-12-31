// @betteroffice/docx declaration yrs/editorSaveKeys.d.ts
// Regenerate: bun scripts/api-surface.ts --write docx
import type { Comment } from '../types/content';
import type { Document } from '../types/document';
/** @internal */
export declare function editorSaveKeys(document: Document, comments?: readonly Comment[]): {
    metadata: string;
    comments: string;
    commentIds: number[];
};
/** Whether `document` has the metadata of `opened` apart from footnotes added since. @internal */
export declare function addsOnlyFootnotes(document: Document, opened: string): boolean;
/** @internal */
export declare function noteSeparatorKeys(document: Document): {
    footnotes: string;
    endnotes: string;
};
