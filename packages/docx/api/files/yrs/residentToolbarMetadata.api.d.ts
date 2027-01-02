// @betteroffice/docx declaration yrs/residentToolbarMetadata.d.ts
// Regenerate: bun scripts/api-surface.ts --write docx
import type { Document } from '../types/document';
import { type ResolvedStyleOption } from '../utils/stylePreview';
import { type DocxTableStyleOption } from './tableStyleOptions';
export interface DocxToolbarMetadata {
    styles: ResolvedStyleOption[];
    fontFamilies: string[];
    /** The font of a paragraph that names no style. */
    defaultText?: {
        fontFamily: string;
        fontSizePt: number;
    };
    /** The styles the table menu offers; without it the menu has none. */
    tableStyles?: DocxTableStyleOption[];
}
export declare function readResidentToolbarMetadata(hostJson: string): DocxToolbarMetadata;
/** The metadata a source open reports, read from a parsed document: its font table and every font its values name. */
export declare function readParsedToolbarMetadata(document: Document): DocxToolbarMetadata;
