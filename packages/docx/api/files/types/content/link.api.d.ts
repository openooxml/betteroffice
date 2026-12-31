// @betteroffice/docx declaration types/content/link.d.ts
// Regenerate: bun scripts/api-surface.ts --write docx
/**
 * Hyperlinks (`w:hyperlink`), bookmark markers (`w:bookmarkStart`/`End`),
 * and field types (`w:fldSimple`, complex `w:fldChar` runs).
 */
import type { DirectionScope, Run } from './run';
import type { TextFormatting } from '../formatting';
import type { InlineSdt } from './sdt';
import type { MathEquation } from './math';
import type { BlockContent } from './section';
import type { TrackedRunChange } from './trackedChange';
/** Stable document position used by bookmark and field range contracts. */
export interface ContentPosition {
    /** Stable block/paragraph id. Undefined = unresolved. */
    blockId?: string | number;
    /** Inline offset within the block. Undefined = block boundary. */
    offset?: number;
    /** Table/grid ancestry for cross-cell ranges. Undefined = body flow. */
    path?: number[];
}
/** A resolved bookmark range; absent endpoints represent an unresolved marker. */
export interface BookmarkRange {
    id?: number;
    name?: string;
    start?: ContentPosition;
    end?: ContentPosition;
    colFirst?: number;
    colLast?: number;
}
/**
 * Hyperlink (`w:hyperlink`) — wraps runs in a clickable link. External
 * targets resolve through the relationships part (`rId` → `href`);
 * internal targets reference a `BookmarkStart` anchor by name.
 */
export interface Hyperlink {
    type: 'hyperlink';
    /** Relationship ID for external link */
    rId?: string;
    /** Resolved URL (from relationships) */
    href?: string;
    /** Internal bookmark anchor */
    anchor?: string;
    /** Tooltip text */
    tooltip?: string;
    /** Target frame */
    target?: string;
    /** Link history tracking */
    history?: boolean;
    /** Document location */
    docLocation?: string;
    /** Child runs */
    children: (Run | BookmarkStart | BookmarkEnd)[];
    /**
     * Recursive `EG_PContent` projection for fields, SDTs, math, and bookmarks.
     * Undefined means consumers use the legacy `children` run list.
     */
    structuredChildren?: HyperlinkContent[];
}
/** Recursive hyperlink child grammar. Nested hyperlinks remain invalid. */
export type HyperlinkContent = Run | BookmarkStart | BookmarkEnd | SimpleField | ComplexField | InlineSdt | MathEquation;
/**
 * Bookmark start marker (w:bookmarkStart)
 */
export interface BookmarkStart {
    type: 'bookmarkStart';
    /** Bookmark ID */
    id: number;
    /** Bookmark name */
    name: string;
    /** Column index for table bookmarks */
    colFirst?: number;
    colLast?: number;
    /** Exact source position. Undefined = legacy paragraph-boundary behavior. */
    position?: ContentPosition;
}
/**
 * Bookmark end marker (w:bookmarkEnd)
 */
export interface BookmarkEnd {
    type: 'bookmarkEnd';
    /** Bookmark ID */
    id: number;
    /** Exact source position. Undefined = legacy paragraph-boundary behavior. */
    position?: ContentPosition;
}
/**
 * Known field types
 */
export type FieldType = 'PAGE' | 'NUMPAGES' | 'NUMWORDS' | 'NUMCHARS' | 'DATE' | 'TIME' | 'CREATEDATE' | 'SAVEDATE' | 'PRINTDATE' | 'AUTHOR' | 'TITLE' | 'SUBJECT' | 'KEYWORDS' | 'COMMENTS' | 'FILENAME' | 'FILESIZE' | 'TEMPLATE' | 'DOCPROPERTY' | 'DOCVARIABLE' | 'REF' | 'PAGEREF' | 'NOTEREF' | 'HYPERLINK' | 'TOC' | 'TOA' | 'INDEX' | 'SEQ' | 'STYLEREF' | 'AUTONUM' | 'AUTONUMLGL' | 'AUTONUMOUT' | 'IF' | 'MERGEFIELD' | 'NEXT' | 'NEXTIF' | 'ASK' | 'SET' | 'QUOTE' | 'INCLUDETEXT' | 'INCLUDEPICTURE' | 'SYMBOL' | 'ADVANCE' | 'EDITTIME' | 'REVNUM' | 'SECTION' | 'SECTIONPAGES' | 'USERADDRESS' | 'USERNAME' | 'USERINITIALS' | 'FORMTEXT' | 'FORMCHECKBOX' | 'FORMDROPDOWN' | 'CITATION' | 'BIBLIOGRAPHY' | 'UNKNOWN';
/**
 * Recursive, inert field content. Undefined members are empty; no instruction
 * in this contract is executable merely because it was parsed.
 */
export interface StructuredFieldContent {
    /** Inline result/code children in source order. */
    inline?: FieldInlineContent[];
    /** Multi-paragraph/table result children in source order. */
    blocks?: BlockContent[];
    /**
     * How many blocks of the story holding the field's paragraph this content
     * spans after that paragraph: the code's come first, then the result's, so
     * the result's paragraphs are the `structuredResult.blockCount` blocks after
     * the field's paragraph and its `structuredCode.blockCount` code blocks. Raw
     * blocks count, each with the phase the field is in when it appears, so one
     * before an external separator is code. The count is relative to the
     * field's paragraph in the parsed story; check it against the story you read
     * before using it. Zero means the field spans paragraphs but its later
     * paragraphs are no longer tracked, so no block after the field's paragraph
     * belongs to it.
     */
    blockCount?: number;
}
/**
 * Field-capable inline grammar used by nested field code/results. A `TrackedRunChange` belongs in
 * the `structuredResult` of a complex field; the code of a field and a simple field are written
 * without it.
 */
export type FieldInlineContent = Run | Hyperlink | InlineSdt | MathEquation | SimpleField | ComplexField | TrackedRunChange;
/** Versioned structured field node; missing version means legacy v0 fields. */
export interface StructuredFieldTree {
    /** Contract version. Undefined reads as 0. */
    version?: number;
    /** Parsed code container. Undefined = use legacy code fields. */
    code?: StructuredFieldContent;
    /** Cached result container. Undefined = use legacy result fields. */
    result?: StructuredFieldContent;
    /** Nested child fields in document order. */
    children?: StructuredFieldTree[];
    /** Result/code presentation. Undefined = result. */
    displayMode?: 'result' | 'code';
}
/**
 * Simple field (w:fldSimple)
 */
export interface SimpleField {
    type: 'simpleField';
    /** Field instruction (e.g., "PAGE \\* MERGEFORMAT") */
    instruction: string;
    /** Parsed field type */
    fieldType: FieldType;
    /** Current display value */
    content: (Run | Hyperlink)[];
    /** Field is locked */
    fldLock?: boolean;
    /** Field is dirty */
    dirty?: boolean;
    /** Rich recursive result projection. Undefined = use `content`. */
    structuredResult?: StructuredFieldContent;
    /** Parsed/versioned field tree. Undefined = legacy flat field. */
    fieldTree?: StructuredFieldTree;
}
/**
 * Complex field (w:fldChar begin/separate/end with w:instrText)
 */
export interface ComplexField {
    type: 'complexField';
    /** Field instruction */
    instruction: string;
    /** Parsed field type */
    fieldType: FieldType;
    /** Field code runs */
    fieldCode: Run[];
    /** Display result runs */
    fieldResult: Run[];
    /**
     * Run formatting carried by the field's structural runs (the runs holding
     * the `w:fldChar` begin/separate/end). Word styles the field result with
     * this `w:rPr` when there is no separate result run (e.g. a `PAGE` field
     * collapsed into a single run). Used as a fallback for rendering and
     * serialization so the formatting survives the round-trip.
     */
    formatting?: TextFormatting;
    /** Field is locked */
    fldLock?: boolean;
    /** Field is dirty */
    dirty?: boolean;
    /** The begin `w:fldChar`'s `<w:ffData>` serialized verbatim, replayed unchanged on save. */
    rawFormDataXml?: string;
    /**
     * The run holding this field and the fields and text beside it, as read, when one run holds
     * one or more whole fields. Written in place of the field while the field is as parsed.
     */
    sourceRunXml?: string;
    /**
     * The digest of the field as stored. It equals the digest of the field as parsed from
     * `sourceRunXml` until a loader has filled in the field's theme fonts.
     */
    sourceRunDigest?: string;
    /** Rich recursive code projection. Undefined = use `fieldCode`. */
    structuredCode?: StructuredFieldContent;
    /** Rich recursive cached result. Undefined = use `fieldResult`. */
    structuredResult?: StructuredFieldContent;
    /** Parsed/versioned nested field tree. Undefined = legacy flat field. */
    fieldTree?: StructuredFieldTree;
    /**
     * The `w:dir` and `w:bdo` elements around every run read for the field, outermost first;
     * written around its field characters where no code or result run carries its own.
     */
    directionScopes?: DirectionScope[];
}
export type Field = SimpleField | ComplexField;
