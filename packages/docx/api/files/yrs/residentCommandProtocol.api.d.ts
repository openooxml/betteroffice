// @betteroffice/docx declaration yrs/residentCommandProtocol.d.ts
// Regenerate: bun scripts/api-surface.ts --write docx
import type { DocxShapeChange, ShapeDraft } from './shapeDraft';
import type { PipeCommandPayload } from '../../../../shared/collaboration-pipe/protocol';
import type { DocxEditRequest, DocxEditResult, DocxTextRange } from './edits';
import type { DisplayListRect } from '../layout/render/displayListQueries';
import type { DocxFontEnvironment, DocxFontEnvironmentSnapshot } from './residentFontEnvironment';
import type { ResidentCommentRecoveryState } from './residentCommentProjection';
import type { DocxReservationsPayload, DocxResolvedReservations } from './reservations';
import type { ApplyContext, ApplyResult, CommandAck, Checkpoint, CommandConnection, CommandEnvelope, CommandHost, CommandMethods, EditSession, EchoHooks, FrameEnvelope, RecoveryHooks, WorkerEditSessionOptions } from '../../../../shared/office-session/commands/types';
import type { TransferResult } from '../../../../shared/office-session/protocol';
import type { MethodHandlers, MethodPolicies } from '../../../../shared/office-session/types';
import type { ColorValue } from '../types/colors';
import type { Comment } from '../types/content';
import type { YrsAuthor, YrsContentControlValue, YrsHyperlinkAttrs, YrsInlineFormatDelta, YrsLoc, YrsParagraphAttrs, YrsResidentCaretSnapshot, YrsResidentFontRegistration, YrsRunMark, YrsSelectionContext, YrsSession, YrsStickyPosition, YrsStoryRange, YrsCellBorders, YrsTableRange } from './index';
import type { DocxClipboardFragment } from './clipboardFragment';
import type { LayoutMetaV1 } from './layoutMeta';
import type { DecodedFrameDelta } from '../layout/render/frameDelta';
import type { ResidentEngineSession } from './residentEngineSession';
import type { DocxCommandSelectionLayout } from './residentCommandSelection';
import type { DocxProposalRegistry, DocxProposalRegistryState, DocxProposalRequest, DocxProposalStateRequest, DocxProposalWithdrawRequest } from './proposals';
import type { DocxCommentPatch } from './residentReview';
import type { DocxCellNavigationPlan } from './residentCommandCells';
import type { DocxTableCommandTarget } from './residentCommandTables';
import type { DocxTableSortKey } from './tableSort';
import type { FormulaCellError } from './tableFormula';
import type { DocxPartTarget, ResidentPartTarget, ResidentPartGeometry } from './residentParts';
import type { SectionProperties, Watermark, FootnoteProperties, EndnoteProperties } from '../types/document';
import type { DocxSectionMargins } from './residentSections';
import type { ResidentFrameGeometry } from './residentObjectGeometry';
export type DocxCommandPosition = YrsLoc & {
    sticky?: Uint8Array;
};
export interface DocxCommandSelection {
    anchor: DocxCommandPosition;
    focus: DocxCommandPosition;
}
export interface DocxStoredMarks {
    story: string;
    paraId: string;
    clear: boolean;
    delta: YrsInlineFormatDelta;
}
/** Cell margins in twips. */
export interface DocxCellMargins {
    top: number;
    right: number;
    bottom: number;
    left: number;
}
/** Orders the rows of a table by up to three columns, the first being the most important. */
export interface DocxTableSortPatch {
    keys: DocxTableSortKey[];
    /** The first of the sorted rows stays where it is. Rows that repeat on every page always do. */
    header: boolean;
    rows: 'all' | 'selected';
    /** Language tag that numbers, dates and letters are read in; English when omitted. */
    language?: string;
}
/** A row height in twips, or `auto` for the height its content needs. */
export type DocxRowHeight = 'auto' | {
    atLeast: number;
} | {
    exact: number;
};
export interface DocxTablePatch {
    width?: number | null;
    widthType?: string | null;
    justification?: 'left' | 'center' | 'right' | null;
    /** Whole twips from the left margin (the right one in a right-to-left table); negative reaches into the margin. */
    indent?: number | null;
    /** Title and description for screen readers. */
    caption?: string | null;
    description?: string | null;
}
/** @internal Rows `first` to `last` of a table and what to set on them. */
export type DocxRowFormat = readonly [first: number, last: number, format: DocxTableRowPatch];
/** A row property left out keeps its value. */
export interface DocxTableRowPatch {
    height?: DocxRowHeight;
    cantSplit?: boolean;
}
/** The other columns keep the widths they are laid out at, which autofit can move away from the stored grid. */
export interface DocxTableColumnPatch {
    width: number | 'equal';
}
/** A cell property left out keeps its value. */
export interface DocxTableCellPatch {
    /** Turns the text to read upwards (`btLr`), downwards (`tbRl`) or horizontally (`null`). */
    textDirection?: 'btLr' | 'tbRl' | null;
    /** A side left out keeps its margin. */
    margins?: Partial<DocxCellMargins>;
    noWrap?: boolean;
    verticalAlign?: 'top' | 'center' | 'bottom';
}
/** How formulas are read and what they show for an error. */
export interface DocxTableFormulasPatch {
    /** Language tag that numbers and formulas are read and written in; English when omitted. */
    language?: string;
    /** What a cell shows for an error; Word's English text for any left out. */
    errors?: Partial<Record<FormulaCellError, string>>;
}
export interface DocxTableFormulaPatch extends DocxTableFormulasPatch {
    /** The formula, such as `=SUM(ABOVE)`. */
    formula: string;
    /** A numeric picture, such as `#,##0.00`. */
    format?: string;
}
export interface DocxCommandTableContext {
    story: string;
    tableIndex: number;
    rowIndex: number;
    columnIndex: number;
    rowCount: number;
    columnCount: number;
    hasMultiCellSelection: boolean;
    /** The selected cells, when more than one is selected. */
    cells?: YrsTableRange;
    canSplitCell: boolean;
    /** How many leading rows repeat on every page. */
    headerRows?: number;
    /** The first and last selected row, including all of every merged cell the selection touches. */
    selectedRows?: {
        first: number;
        last: number;
    };
    rowSpan?: number;
    columnSpan?: number;
    justification?: string;
    /** Distance in twips of the table from the left margin (the right one in a right-to-left table). */
    tableIndent?: number;
    /** Title and description of the table for screen readers. */
    tableCaption?: string;
    tableDescription?: string;
    /** Whether the table formats its first row as a header. */
    headerRow?: boolean;
    /** Height of the selected rows; left out when it differs among them. */
    rowHeight?: DocxRowHeight;
    /** Whether the selected rows stay on one page; left out when it differs among them. */
    rowCantSplit?: boolean;
    /** Stored width in twips of the selected columns; left out when it differs among them. */
    columnWidth?: number;
    cellBorderColor?: ColorValue;
    cellBackgroundColor?: string;
    /** Margins of the cell holding the caret; a side left out follows the table style. */
    cellMargins?: Partial<DocxCellMargins>;
    /** Whether the text of the cell holding the caret stays on one line. */
    cellNoWrap?: boolean;
    /** Set only when the cell holding the caret has its own vertical alignment. */
    cellVerticalAlign?: 'top' | 'center' | 'bottom';
    /** The cell's `w:textDirection`, when it has one. */
    cellTextDirection?: string;
    /** Which diagonals the cell holding the caret draws: `down` from its top left corner, `up` from its bottom left. */
    cellDiagonals?: {
        down: boolean;
        up: boolean;
    };
    /** The formula of the cell at the caret and its numeric picture. */
    cellFormula?: {
        formula: string;
        format: string | null;
    };
}
export type DocxEffectiveFormatting = Pick<YrsSelectionContext, 'bold' | 'italic' | 'underline' | 'strike' | 'superscript' | 'subscript' | 'fontFamily' | 'color' | 'highlight' | 'styleId' | 'alignment'> & {
    fontSizePt: number | null;
};
/** The comment an `addComment` command added, under the ID saves and the host use, with every comment after it. */
export interface DocxCommentResult {
    seq: number;
    id: number;
    comments: Comment[];
}
/** Every comment after an `updateComment`, `setCommentRanges` or `removeComment` command. */
export interface DocxCommentChangeResult {
    seq: number;
    comments: Comment[];
}
export interface DocxEditState {
    documentVersion?: string;
    batch?: {
        seq: number;
        result: DocxEditResult;
    };
    pageNumbers?: {
        seq: number;
        result: {
            ok: true;
            changed: number;
            skipped?: string[];
        } | {
            ok: false;
            reason: 'no-source' | 'no-layout' | 'unsettled' | 'read-only';
        };
    };
    comment?: DocxCommentResult;
    commentChange?: DocxCommentChangeResult;
    /** How many places a `replaceMatches` command replaced. */
    replaced?: {
        seq: number;
        places: number;
    };
    activePart?: ResidentPartTarget | null;
    readOnly: boolean;
    review?: {
        version: string;
        previewVersion: number;
    };
    toolbar: YrsSelectionContext | null;
    effectiveFormatting: DocxEffectiveFormatting | null;
    storedMarks: DocxStoredMarks | null;
    canUndo: boolean;
    canRedo: boolean;
    hyperlink: YrsHyperlinkAttrs | null;
    tableContext: DocxCommandTableContext | null;
    /** The tracked change whose range holds the selection head, host proposals aside. */
    currentRevisionId?: string;
}
/** Set by a host allowed to propose on a read-only document (`allowHostProposals`). */
export interface DocxHostProposalGrant {
    hostProposal?: boolean;
}
export interface DocxSelectionIntent {
    selection?: DocxCommandSelection;
    suggesting?: YrsAuthor;
}
/** @internal */
export type DocxNavigationIntent = {
    /** `story-boundary`: of the cell, the control or the part that holds the caret. */
    unit: 'character' | 'word' | 'line' | 'paragraph' | 'document-boundary' | 'story-boundary';
    direction: 'backward' | 'forward';
    extend: boolean;
} | {
    unit: 'line';
    direction: 'up' | 'down';
    extend: boolean;
    goalX: number;
} | {
    unit: 'page';
    direction: 'up' | 'down';
    extend: boolean;
    goalX: number;
    distance: number;
};
/** @internal Captured retained-frame identity; pageId is the decimal retained page ID. */
export interface DocxCommandPageIdentity {
    pageId: string;
    pageIndex: number;
}
/** @internal */
export interface DocxPointModifiers {
    shift: boolean;
    alt: boolean;
    ctrl: boolean;
    meta: boolean;
}
/** @internal Page-local layout coordinates, never document offsets. */
export interface DocxSelectionPointIntent {
    page: DocxCommandPageIdentity;
    x: number;
    y: number;
    layoutRevision: number;
    frameEpoch: number;
    clickCount: number;
    modifiers: DocxPointModifiers;
    story?: string;
    cellId?: string;
}
/** @internal */
export interface DocxEchoRect {
    x: number;
    y: number;
    width: number;
    height: number;
}
/** @internal Canvas affine transform from context-local to page-local coordinates. */
export type DocxEchoTransform = readonly [number, number, number, number, number, number];
/** @internal Display-only indices into the projected context text. */
export interface DocxEchoStyleRun {
    startUtf16: number;
    endUtf16: number;
    fontFamily: string;
    fontSizePx: number;
    color: string;
    bold: boolean;
    italic: boolean;
    underline: boolean;
    strike: boolean;
    transform: DocxEchoTransform;
    baseline: {
        x: number;
        y: number;
    };
}
/** @internal Bidirectional boundary mapping within the projected text. */
export interface DocxEchoGraphemeBoundary {
    utf16: number;
    grapheme: number;
    caret: DocxEchoRect;
}
/** @internal Text-free restoration dependency supplied with a staged page. */
export interface DocxEchoDamageDependency {
    page: DocxCommandPageIdentity;
    rect: DocxEchoRect;
    backgroundId: string;
    /** The echoed line's runs and decorations, which the background leaves out. */
    omittedPrimitiveIds: readonly string[];
}
/** @internal One face of an echoed line that mixes fonts. */
export interface DocxEchoGlyphFace {
    /** Key of the glyph set this face's characters shape with. */
    glyphSet: string;
    fontId: number;
    /** Face measurement takes line metrics from for these characters; see `DocxEchoGlyphLine.faces`. */
    metrics: number;
    /** Italic requested from an upright face: painted sheared without changing advances. */
    syntheticItalic?: boolean;
}
/**
 * @internal The echoed line as the engine places it: one cluster per character, shaped through
 * one glyph set, at pen positions `round3(x + sum of advances)`.
 */
export interface DocxEchoGlyphLine {
    /** Key of the glyph set the line shapes with (the first face's, when the line mixes fonts). */
    glyphSet: string;
    fontId: number;
    /**
     * The faces of a line whose characters take more than one font, or that resolve typed
     * characters through the engine's font routing. The line keeps its height only while it holds
     * exactly the line metrics faces it had; each character advances by its own face's glyph set.
     */
    faces?: readonly DocxEchoGlyphFace[];
    /** Index into `faces` of each code point of the context text. */
    charFaces?: readonly number[];
    /** Index into `faces` of `next`, where it takes one of the line's faces (and may shape with the last character). */
    nextFace?: number;
    /** Characters typing may add, by the index into `faces` of the face each one takes. */
    typed?: readonly string[];
    /** UTF-16 span of the context text in the run typing goes into; typing elsewhere declines. */
    typedRun?: readonly [start: number, end: number];
    /** Extra advance after every character, in px as measurement adds it (an f32). */
    letterSpacing?: number;
    /** The f32 font size in px the glyph sets shape at, which auto-spacing sizes its gaps with. */
    shapingSize?: number;
    /** East Asian auto-spacing the paragraph turns off: bit 1 against Latin letters, bit 2 against digits. */
    autoSpaceOff?: number;
    size: number;
    color: string;
    /** Bold requested from a regular face: `glyphSet` carries that face's widened outlines. */
    syntheticBold?: boolean;
    /** Italic requested from an upright face: painted sheared without changing advances. */
    syntheticItalic?: boolean;
    x: number;
    y: number;
    /** The paragraph character after the line, which kerns with its last one; empty at the end. */
    next: string;
    /** Rightmost pen end a lengthened line keeps without wrapping. */
    right: number;
    /** Width a centered line centers in from `x`; its glyphs start where the engine centers the text. */
    center?: number;
    canEmpty?: boolean;
    /** Free width at the end of the previous line, when this line continues a paragraph. */
    previousSlack?: number;
    /** Width of the next line's leading letters and digits, when a line follows. */
    nextWord?: number;
    /** Repainted region in device pixels, and the scale pages raster at. */
    device: DocxEchoRect;
    pixelRatio: number;
    /** The table cell clip the engine paints the line's text inside, in page px, as its clip group names it. */
    clip?: {
        x: number;
        y: number;
        w: number;
        h: number;
    };
}
/** @internal Shaping facts of one font at one size, indexed by `alphabet`; see `echo_glyph_set_json`. */
export interface DocxEchoGlyphSet {
    key: string;
    /**
     * The set this one grows: `alphabet` continues its alphabet, `kerning` and `unsafePairs` are
     * the pairs the new characters add, and `outlines` the glyphs it lacked. The receiver drops a
     * set whose base it does not hold.
     */
    extends?: string;
    /**
     * The set this whole one was built in place of, for the same font, size, kerning and language:
     * the receiver drops it once no installed context names it.
     */
    replaces?: string;
    fontId: number;
    /** The outlines are widened: a bold request painted from this regular face. */
    syntheticBold?: boolean;
    alphabet: string;
    horizontal: number;
    glyphIds: readonly number[];
    advances: readonly number[];
    kerning: readonly (readonly [number, number, number])[];
    unsafePairs: readonly (readonly [number, number])[];
    /** Outline JSON per glyph id, exactly as the worker's glyph cache reads it. */
    outlines: Readonly<Record<string, string>>;
}
/** @internal Bounded, display-only active context; never a command target. */
export interface DocxCommandEchoContext {
    page: DocxCommandPageIdentity;
    frameEpoch: number;
    layoutRevision: number;
    serializedBytes: number;
    text: string;
    styleRuns: readonly DocxEchoStyleRun[];
    boundaries: readonly DocxEchoGraphemeBoundary[];
    selection: {
        anchorGrapheme: number;
        focusGrapheme: number;
    };
    transform: DocxEchoTransform;
    damage: readonly DocxEchoDamageDependency[];
    shaping: 'simple-ltr' | 'unsupported';
    glyphs?: DocxEchoGlyphLine;
}
/** @internal Transferable authoritative pixels and optional text-free restoration pixels. */
export interface DocxStagedPageBitmap {
    page: DocxCommandPageIdentity;
    frameEpoch: number;
    bitmap: ImageBitmap;
    backgrounds?: readonly {
        id: string;
        rect: DocxEchoRect;
        bitmap: ImageBitmap;
    }[];
}
/** @internal */
export interface DocxCommandStagedPresentation {
    frameEpoch: number;
    pages: readonly DocxStagedPageBitmap[];
}
export interface DocxCommandPayloads {
    applyRemoteUpdate: {
        update: ArrayBuffer;
    };
    applyRemoteUpdateChunks: {
        updates: ArrayBuffer[];
    };
    /** Transport events and calls for a collaboration provider this worker runs; frames stay undecoded until here. */
    collabPipe: PipeCommandPayload;
    applyEdits: {
        request: DocxEditRequest;
        suggesting?: YrsAuthor;
    };
    refreshPageNumbers: Record<string, never>;
    setRenderEnvironment: {
        themeColors: Record<string, string>;
        showHiddenText: boolean;
        showTableGridlines?: boolean;
        /** Applied only while the document version is still `reservations.version`. */
        reservations?: DocxReservationsPayload;
    };
    setFontEnvironment: DocxFontEnvironment;
    setContentControlValue: {
        handle: string;
        value: YrsContentControlValue;
        expectVersion: string;
    };
    addRepeatingItem: {
        handle: string;
        expectVersion: string;
    };
    removeRepeatingItem: {
        handle: string;
        expectVersion: string;
    };
    openPart: DocxPartTarget;
    ensurePart: DocxPartTarget;
    removePart: DocxPartTarget;
    setHyperlink: DocxSelectionIntent & {
        selection: DocxCommandSelection;
        hyperlink: YrsHyperlinkAttrs | null;
        displayText?: string;
        expectVersion: string;
    };
    setObjectProperties: {
        handle: string;
        patch: Record<string, unknown>;
        expectVersion: string;
    };
    setSectionProperties: {
        section: string;
        patch: Partial<SectionProperties>;
        expectVersion: string;
    };
    setNoteProperties: {
        section: string;
        footnotePr: FootnoteProperties;
        endnotePr: EndnoteProperties;
        expectVersion: string;
    };
    setWatermark: {
        watermark: Watermark | null;
        expectVersion: string;
    };
    setSectionMargins: {
        section: string;
        margins: DocxSectionMargins;
        expectVersion: string;
    };
    setTabStops: DocxSelectionIntent & {
        tabs: YrsParagraphAttrs['tabs'];
        expectVersion: string;
    };
    removeTabStop: DocxSelectionIntent & {
        positionTwips: number;
        expectVersion: string;
    };
    formatSelection: DocxSelectionIntent & {
        delta: YrsInlineFormatDelta;
    };
    toggleStrike: DocxSelectionIntent;
    toggleList: DocxSelectionIntent & {
        kind: 'bullet' | 'numbered';
    };
    changeIndent: DocxSelectionIntent & {
        direction: 'increase' | 'decrease';
        preserveNumbering?: boolean;
    };
    insertImage: DocxSelectionIntent & {
        image: Readonly<Record<string, unknown>>;
    };
    insertShape: DocxSelectionIntent & {
        shape: ShapeDraft;
    };
    /** Changes the selected shape, or the one with a drawing ID. */
    setShape: {
        selection?: DocxCommandSelection;
        id?: string;
        change: DocxShapeChange;
    };
    insertEquation: DocxSelectionIntent & {
        omml: string;
    };
    /** Adds an empty footnote at the end of the selection and puts the caret in it. */
    insertFootnote: DocxSelectionIntent;
    /** Removes the footnote the caret is in, or whose reference it touches. */
    deleteFootnote: DocxSelectionIntent;
    insertTable: DocxSelectionIntent & {
        rows: number;
        columns: number;
    };
    insertTableRow: DocxSelectionIntent & {
        side: 'above' | 'below';
    };
    insertTableColumn: DocxSelectionIntent & {
        side: 'left' | 'right';
    };
    deleteTableRow: DocxSelectionIntent;
    deleteTableColumn: DocxSelectionIntent;
    deleteTable: DocxSelectionIntent;
    /** Fits the columns of the table to their content; refused as `layout-pending` until the current document is laid out. */
    autoFitTable: DocxSelectionIntent;
    mergeTableCells: DocxSelectionIntent;
    splitTableCell: DocxSelectionIntent & {
        rows: number;
        columns: number;
    };
    setTableCellShading: DocxSelectionIntent & {
        color: string | null;
    };
    setTableBorders: DocxSelectionIntent & {
        borders: YrsCellBorders;
    };
    /** Repeats the first `count` rows of the selected table on every page. */
    setTableHeaderRows: DocxSelectionIntent & {
        count: number;
    };
    /**
     * `patch` changes the table. `format` changes the table and the selected rows, columns and cells
     * as one undo step. `equalRows` and the column width `equal` even out the selected rows or columns,
     * or all of them when only one is selected. `equalRows` and `columns` need the layout of the
     * current document and are refused as `layout-pending` without it.
     */
    setTableProperties: DocxSelectionIntent & {
        expectVersion?: string;
    } & ({
        op: 'patch';
        patch: DocxTablePatch;
    } | {
        op: 'equalRows';
        patch?: undefined;
    } | {
        op: 'format';
        patch: {
            table?: DocxTablePatch;
            rows?: DocxTableRowPatch;
            columns?: DocxTableColumnPatch;
            cells?: DocxTableCellPatch;
        };
    } | {
        op: 'sort';
        patch: DocxTableSortPatch;
    }
    /** Changes the formula of the cell at the caret, or inserts one there. */
     | {
        op: 'formula';
        patch: DocxTableFormulaPatch;
    }
    /** Calculates every formula of the table again. One that cannot be read leaves every result as it is. */
     | {
        op: 'updateFormulas';
        patch: DocxTableFormulasPatch;
    });
    pasteFragment: DocxSelectionIntent & {
        fragment: DocxClipboardFragment;
        merge?: true;
    };
    replacePasteFragment: DocxSelectionIntent & {
        fragment: DocxClipboardFragment;
        plain?: true;
        merge?: true;
    };
    insertPageBreak: DocxSelectionIntent;
    insertSectionBreak: DocxSelectionIntent & {
        type: 'nextPage' | 'continuous' | 'oddPage' | 'evenPage';
    };
    resizeObject: {
        handle: string;
        expectVersion: string;
    } & ({
        widthEmu: number;
        heightEmu: number;
        hOffsetEmu?: number;
        vOffsetEmu?: number;
    } | {
        widthTwips: number;
    } | 
    /** Moves the right edge of grid column `columnEdge - 1` by `deltaTwips`; the next column, if any, gives up the same width. */
    {
        columnEdge: number;
        deltaTwips: number;
    } | 
    /** Drags the bottom border of the row holding the cell `handle` names, from `paintedRowTwips` or the row's stored height if taller. */
    {
        paintedRowTwips: number;
        rowDeltaTwips: number;
    });
    moveObject: {
        handle: string;
        hOffsetEmu: number;
        vOffsetEmu: number;
        expectVersion: string;
    };
    /** Moves the inline picture `handle` names to the text position under `drop`, as one undo step. */
    moveEmbed: {
        handle: string;
        expectVersion: string;
        drop: DocxSelectionPointIntent;
        suggesting?: YrsAuthor;
    };
    replaceMatches: {
        targets: DocxTextRange[];
        text: string;
        expectVersion: string;
        suggesting?: YrsAuthor;
    };
    undo: Record<string, never>;
    redo: Record<string, never>;
    addComment: {
        ranges: YrsStoryRange[];
        author: string;
        date: string;
        body: unknown;
        expectVersion: string;
        parentId?: string;
    };
    updateComment: {
        id: string;
        patch: DocxCommentPatch;
        expectVersion: string;
    };
    setCommentRanges: {
        id: string;
        ranges: YrsStoryRange[];
        expectVersion: string;
    };
    removeComment: {
        id: string;
        expectVersion: string;
    };
    acceptRevision: {
        revisionId: string;
        expectVersion: string;
    };
    rejectRevision: {
        revisionId: string;
        expectVersion: string;
    };
    propose: DocxProposalRequest & DocxHostProposalGrant;
    setProposalStates: DocxProposalStateRequest & DocxHostProposalGrant;
    withdrawProposals: DocxProposalWithdrawRequest & DocxHostProposalGrant;
    navigateCell: DocxSelectionIntent & {
        direction: 'forward' | 'backward';
        extend: boolean;
        createLastRow: boolean;
    };
    /** `cells` names the first and last cell by geometry handle; without it the caret's own cell is used. */
    selectTableCells: DocxSelectionIntent & {
        target: 'table' | 'row' | 'column';
        cells?: {
            anchor: string;
            head: string;
        };
    };
    /** `object` selects a picture by its issued geometry handle, refused when `expectVersion` is stale. */
    select: {
        selection: DocxCommandSelection;
        object?: undefined;
        /** @internal The words a search found at that version: selected where the anchor stands now; the caret stays when they are not whole there. */
        found?: {
            text: string;
            version: string;
        };
    } | {
        selection?: undefined;
        /** @internal */
        found?: undefined;
        object: {
            handle: string;
            expectVersion: string;
        };
    };
    navigate: DocxNavigationIntent;
    selectPoint: DocxSelectionPointIntent;
    extendSelection: DocxSelectionPointIntent;
    /**
     * With `replaceBefore`, the text right before a collapsed caret in its paragraph is expected to be exactly that, and
     * the insertion replaces it in one edit that keeps the caret's stored formatting; the command is refused when other
     * text is there. An input method's composition is typed this way, a step at a time.
     */
    insertText: DocxSelectionIntent & {
        text: string;
        replaceBefore?: string;
    };
    /** With `cut`: the deletion of words that the clipboard has taken, an undo step of its own. */
    replaceSelection: DocxSelectionIntent & {
        text: string;
        cut?: true;
    };
    deleteBackward: DocxSelectionIntent & {
        count?: number;
    };
    deleteForward: DocxSelectionIntent & {
        count?: number;
    };
    paragraphBreak: DocxSelectionIntent;
    lineBreak: DocxSelectionIntent;
    toggleMark: DocxSelectionIntent & {
        mark: YrsRunMark;
    };
    formatRange: DocxSelectionIntent & {
        selection: DocxCommandSelection;
        delta: YrsInlineFormatDelta;
    };
    clearFormatting: DocxSelectionIntent;
    setParagraphAttrs: DocxSelectionIntent & {
        attrs: YrsParagraphAttrs;
    };
    applyParagraphStyle: DocxSelectionIntent & {
        styleId: string;
    };
    setReadOnly: {
        readOnly: boolean;
    };
}
export type DocxCommandKind = keyof DocxCommandPayloads;
export type DocxCommandPayload = DocxCommandPayloads[DocxCommandKind];
/** What a command a lost worker accepted met there, for the worker that plays it again. */
interface DocxCommandAgain {
    again?: {
        /** Where a click or an arrow key put the caret: the page may be laid out otherwise now. */
        landed?: DocxCommandSelection;
        /** It began an undo step, for the time that had passed. */
        newStep?: boolean;
        /** The document was saved right before it. */
        saved?: boolean;
    };
}
export type DocxCommandEnvelope = CommandEnvelope<DocxCommandPayload> & DocxCommandAgain;
export type DocxCommandIntent = {
    [K in DocxCommandKind]: CommandEnvelope<DocxCommandPayloads[K]> & DocxCommandAgain & {
        kind: K;
    };
}[DocxCommandKind];
/**
 * @internal The reservation set a layout includes: the `version` and `key` of the payload it was
 * resolved from, or a null `key` for entries kept from an earlier set.
 */
export interface DocxFrameReservations {
    version: string;
    key: string | null;
}
export interface DocxCommandFramePayload {
    fontEnvironment?: DocxFontEnvironmentSnapshot;
    reservations?: DocxFrameReservations;
    parts?: ResidentPartGeometry[];
    geometry?: ResidentFrameGeometry;
    /** The frame only moved the selection: the previous frame's `geometry` still holds, apart from its selection. */
    geometryKept?: true;
    frame: ArrayBuffer;
    pageFrames?: ArrayBuffer[];
    caret: YrsResidentCaretSnapshot;
    layoutRevision: number;
    selectionRects?: DisplayListRect[];
    selectionFocus?: DisplayListRect;
    documentVersion?: string;
    layoutMeta?: LayoutMetaV1;
    layoutProvisional?: boolean;
    finalizedPages?: number;
    documentWidth?: number;
    echoContext?: DocxCommandEchoContext;
    /** Glyph sets the main thread has not been sent yet in this session. */
    echoGlyphSets?: DocxEchoGlyphSet[];
    stagedPresentation?: DocxCommandStagedPresentation;
}
export type DocxCommandFrame = FrameEnvelope<DocxCommandFramePayload>;
export type DocxCommandAck = CommandAck<DocxCommandSelection | null, DocxEditState, DocxCommandFramePayload> & {
    echoContext?: DocxCommandEchoContext;
    end?: DocxCommandEnd;
};
/** How far this worker is behind a command: how much it has written, its undo steps, and the saves so far that wrote into the document. */
interface DocxCommandEnd {
    written: number;
    steps: number;
    saves?: number;
}
export type DocxCommandApplyResult = ApplyResult<DocxCommandSelection | null, DocxEditState> & {
    cause?: 'remote';
};
export type DocxCommandReply = DocxCommandAck | TransferResult<DocxCommandAck>;
/** @internal */
export interface DocxCommandRecoveryState {
    selection: DocxCommandSelection | null;
    storedMarks: DocxStoredMarks | null;
    activePart?: ResidentPartTarget | null;
    stickyPositions: [string, YrsStickyPosition][];
    /** @internal */
    ranges?: [string, DocxKeptRange][];
    cellSelection: YrsTableRange | null;
    proposals: DocxProposalRegistryState;
    selections: [number, DocxCommandSelection | null][];
    comments?: ResidentCommentRecoveryState;
    layoutReservations?: {
        values: DocxResolvedReservations;
        set?: DocxFrameReservations;
    };
}
/** @internal */
export interface DocxCommandCheckpoint extends Checkpoint {
    recoveryState?: DocxCommandRecoveryState;
}
/** An SVG display copy of a picture, which only a document can rasterize. */
export interface DocxSvgMedia {
    source: string;
    url: string;
}
/** A picture the host decoded, keyed by the media source the display list names. */
export interface DocxHostImage {
    source: string;
    image: ImageBitmap;
}
export interface DocxCommandInitRequest {
    session: string;
    incarnation: number;
    epoch: number;
    version?: number;
    throughSeq?: number;
    refusedSeqs?: readonly number[];
    replayAppliedSeqs?: readonly number[];
    /** Commands the lost worker accepted without a change. */
    replayNoopSeqs?: readonly number[];
    /** The document version the lost worker gave out last. */
    lostVersion?: string;
    recoveryState?: DocxCommandRecoveryState;
    readOnly: boolean;
    selection?: DocxCommandSelection | null;
    fonts: YrsResidentFontRegistration[];
    fontRegistrationSlots?: boolean | {
        fontChains: Record<string, number[]>;
    };
    /** Slots registered from a sliced face's skeleton and core, whose outlines the worker loads before painting. */
    progressiveFonts?: readonly import('./residentProgressiveFonts').ProgressiveFontSpec[];
    layoutInput: string;
    layoutWithRegions: boolean;
    layoutRevision: number;
    extras: string;
    displayWindow?: [number, number];
    retainBuiltPages?: boolean;
    provisionalPages?: number;
    rasterScale?: number;
    /** Pictures the worker cannot decode itself, decoded by the host; transferred. */
    hostImages?: DocxHostImage[];
}
export type DocxCommandInitReply = DocxCommandAck & Required<Pick<DocxCommandAck, 'selection' | 'editState' | 'frame'>>;
export type DocxCommandMethods = CommandMethods<DocxCommandPayload, DocxCommandSelection | null, DocxEditState, DocxCommandFramePayload>;
export interface DocxCommandApplyContext extends ApplyContext {
    predecessorSelection?: DocxCommandSelection | null;
}
export interface PreparedDocxCommand {
    command: DocxCommandIntent;
    selection: DocxCommandSelection | null;
    range: YrsStoryRange | null;
    cellNavigation?: DocxCellNavigationPlan;
    cells?: YrsTableRange | null;
    /**
     * The cell texts an inline formatting command covers in place of `range`.
     * @internal
     */
    cellRanges?: YrsStoryRange[];
    /** The command leaves out text that a content control locks. */
    keepsLocked?: true;
    /** @internal A delete whose chosen text is already gone: it only leaves a caret. */
    emptied?: true;
    table?: DocxTableCommandTarget;
    paragraphChanges?: Array<{
        range: YrsStoryRange;
        attrs: YrsParagraphAttrs;
    }>;
    sectionBreakProperties?: SectionProperties;
    /** The typed text an `insertText` step with `replaceBefore` types over, or undoes when it empties it. */
    typedOver?: DocxTypedText;
}
export type DocxCommandPreflightResult = {
    status: 'ready';
    prepared: PreparedDocxCommand;
} | Extract<DocxCommandApplyResult, {
    status: 'refused';
}>;
export interface DocxCommandHooks {
    /** Answers `noop` for a command that did nothing and lets what was sent behind it go on. */
    preflight(command: DocxCommandEnvelope, context: DocxCommandApplyContext): DocxCommandPreflightResult | Extract<DocxCommandApplyResult, {
        status: 'noop';
    }> | Promise<DocxCommandPreflightResult | Extract<DocxCommandApplyResult, {
        status: 'noop';
    }>>;
    apply(command: PreparedDocxCommand, context: DocxCommandApplyContext): DocxCommandApplyResult | Promise<DocxCommandApplyResult>;
    selection(): DocxCommandSelection | null;
    editState(): DocxEditState;
    frame(input: {
        coversThroughSeq: number;
        version: number;
        full: boolean;
    }): DocxCommandFrame | TransferResult<DocxCommandFrame> | Promise<DocxCommandFrame | TransferResult<DocxCommandFrame>>;
    snapshot(): Uint8Array | Promise<Uint8Array>;
    recoveryState?(): Omit<DocxCommandRecoveryState, 'selections'>;
    end?(): DocxCommandEnd;
}
/** @internal Worker-owned layout access for ordered selection resolution. */
export interface DocxCommandHooksEnvironment {
    supportsFontEnvironment?: boolean;
    proposals?: DocxProposalRegistry;
    /** The session merges remote updates; its collaboration wrap applies them. */
    collaboration?: boolean;
    readSelectionLayout(): DocxCommandSelectionLayout;
    getLayoutReservations?(): DocxResolvedReservations | null;
    /**
     * Omits `reservations` to keep the current ones; `set` names the payload they were resolved
     * from, null when they were kept from an earlier set.
     */
    setRenderEnvironment?(environment: {
        themeColors: Record<string, string>;
        showHiddenText: boolean;
        showTableGridlines?: boolean;
        reservations?: DocxResolvedReservations;
    }, set?: DocxFrameReservations | null): void;
}
export type DocxCommandHooksFactory = (engine: ResidentEngineSession, init: DocxCommandInitRequest, environment?: DocxCommandHooksEnvironment) => Pick<DocxCommandHooks, 'preflight' | 'apply' | 'selection' | 'editState' | 'recoveryState' | 'end'> & {
    /** @internal Every update of other peers comes between this and `afterRemoteMerge`, which is told its answer: whether the selection covers something. */
    beforeRemoteMerge?(): boolean;
    /** Runs after a remote merge, which the collaboration wrap applies at `context.currentVersion`; null for an update that is no command. */
    afterRemoteMerge?(context: DocxCommandApplyContext | null, held?: boolean): {
        cause: 'remote';
    } | void;
};
export interface DocxCommandRegistry {
    handlers: Partial<MethodHandlers<DocxCommandMethods, unknown>>;
    policies: Partial<MethodPolicies<DocxCommandMethods>>;
}
export interface DocxCommandHostOptions {
    init: DocxCommandInitRequest;
    hooks: DocxCommandHooks;
    registry: DocxCommandRegistry;
    retainedOutcomes?: number;
    selectionAck?: {
        echoContext(): DocxCommandEchoContext | undefined;
        deferFrame(ack: DocxCommandAck): void;
    };
}
export interface DocxCommandHost extends CommandHost<DocxCommandPayload, DocxCommandSelection | null, DocxEditState, DocxCommandFramePayload> {
    handler(context: unknown, envelope: DocxCommandEnvelope): Promise<DocxCommandReply>;
    withFrameWork<T>(run: () => Promise<T>): Promise<T>;
    initial(): Promise<DocxCommandInitReply | TransferResult<DocxCommandInitReply>>;
    requestFullFrame(): Promise<DocxCommandReply>;
}
export interface BuildCommandFrameInput extends Omit<DocxCommandFramePayload, 'frame' | 'pageFrames'> {
    frame: Uint8Array;
    metadata: Pick<DecodedFrameDelta, 'full' | 'frameEpoch' | 'baseFrameEpoch'>;
    pageFrames?: readonly Uint8Array[];
    coversThroughSeq: number;
}
export interface DocxCommandViewportRequest {
    start: number;
    end: number;
    frameEpoch: number;
    rasterScale?: number;
}
export interface DocxCommandClient {
    readonly commandGeneration: number;
    readonly commandFailure: Error | undefined;
    commandInitialGeneration(initial: DocxCommandInitReply): number | undefined;
    commandInit(request: DocxCommandInitRequest): Promise<DocxCommandInitReply>;
    edit(command: DocxCommandEnvelope): Promise<DocxCommandAck>;
    checkpoint(): Promise<ReturnType<DocxCommandMethods['checkpoint']>>;
    requestFullFrame(): Promise<DocxCommandAck>;
    requestViewport?(request: DocxCommandViewportRequest): Promise<void>;
    onFrame?(listener: (frame: DocxCommandFrame) => void): () => void;
    onFailure(listener: ((error: Error) => void) | null): void;
    destroy(): void;
}
export interface DocxCommandConnection extends CommandConnection<DocxCommandPayload, DocxCommandSelection | null, DocxEditState, DocxCommandFramePayload> {
    initial: DocxCommandInitReply;
    requestFullFrame(): Promise<DocxCommandAck>;
    requestViewport?(request: DocxCommandViewportRequest): Promise<void>;
}
export type DocxWorkerEditSession<X = never> = EditSession<DocxCommandPayload, DocxCommandSelection | null, DocxEditState, X> & {
    subscribeAck?(listener: (ack: DocxCommandAck) => void): () => void;
};
export type DocxWorkerEditSessionOptions<O, X> = Omit<WorkerEditSessionOptions<O, DocxCommandPayload, DocxCommandSelection | null, DocxEditState, DocxCommandFramePayload, X>, 'connection' | 'echo' | 'requestFullFrame' | 'recovery'> & {
    connection: DocxCommandConnection;
    echo: EchoHooks<X, DocxCommandFramePayload>;
    recovery: Omit<RecoveryHooks<O, DocxCommandPayload, DocxCommandSelection | null, DocxEditState, DocxCommandFramePayload>, 'reopen'> & {
        reopen(input: Parameters<RecoveryHooks<O, DocxCommandPayload, DocxCommandSelection | null, DocxEditState, DocxCommandFramePayload>['reopen']>[0]): Promise<DocxCommandConnection>;
    };
};
export interface DocxWorkerCommandState {
    activePart?: ResidentPartTarget | null;
    readOnly: boolean;
    selection: DocxCommandSelection | null;
    storedMarks: DocxStoredMarks | null;
    stickyPositions: Map<string, YrsStickyPosition>;
    /** @internal By the positions of both ends; a position read by itself has nothing here. */
    ranges?: Map<string, DocxKeptRange>;
    /** @internal The last command that was looked at. */
    seq?: number;
    proposals?: DocxProposalRegistry;
    /** Host versions in `(from, to]`, all produced by applied remote merges and none by a local command. */
    remoteMerges?: {
        from: number;
        to: number;
    };
    /** What the last local typing command wrote, until the next local command that edits or selects. */
    typed?: DocxTypedText;
    /**
     * The range the latest paste replaced and the document version right after it; any later edit makes it stale. Where the range
     * holds a control locked against deletion that was struck already, `only` a suggestion of that author can replace the paste.
     */
    lastPaste?: {
        range: YrsStoryRange;
        version: string;
        storedMarks: DocxStoredMarks | null;
        only?: string;
    } | null;
    /** The version a lost worker gave out last, and the one this worker had when it had played all that one accepted. */
    lost?: {
        version: string;
        here?: string;
    };
}
/**
 * What a selection is kept with beside its two positions. A range: `since`, and the `choice` it comes from, which it shares
 * with what an update of other peers made of it: the `focus` that was made with, where the caret stands once a colleague took
 * out its text, and `own` while one's own edit has taken that out. The caret a colleague left: `emptied`, until the next act
 * of one's own; a command that names the selection of one before `seq` means a caret that stood there earlier.
 * @internal
 */
export type DocxKeptRange = {
    since: readonly [number, number];
    choice: {
        focus: Uint8Array;
        own?: boolean;
    };
    emptied?: undefined;
} | {
    since?: undefined;
    choice?: undefined;
    emptied: true;
    seq: number;
};
/** Sticky positions of the first and last characters one typing command wrote, and of the caret it left. */
export interface DocxTypedText {
    story: string;
    first: Uint8Array;
    last: Uint8Array;
    /** UTF-16 length of the last character. */
    lastLength: number;
    caret: Uint8Array;
    /** The input time of every step since the text replaced a selection as its own undo step; emptying it undoes that step. */
    undoes?: number;
}
export type DocxWorkerCommandEngine = ResidentEngineSession & Pick<YrsSession, 'paragraphs' | 'selectionContext' | 'storySegments' | 'cellSelection' | 'tablePayload' | 'insertText' | 'insertLineBreak' | 'insertEquation' | 'insertShape' | 'setShape' | 'shapeProperties' | 'replaceRange' | 'deleteRange' | 'splitParagraph' | 'toggleMark' | 'formatRange' | 'clearFormatting' | 'setParagraphAttrs' | 'applyParagraphStyle' | 'insertColumn' | 'deleteRow' | 'deleteColumn' | 'deleteTable' | 'mergeCells' | 'splitCell' | 'setCellShading' | 'beginUndoCapture' | 'canUndo' | 'canRedo'>;
/**
 * @internal `emptied`: a colleague took out everything the selection was made over, so it is a caret now. `cut`: its two
 * positions stand for more than is left of it.
 */
export type ResolvedDocxCommandSelection = {
    ok: true;
    selection: DocxCommandSelection;
    range: YrsStoryRange;
    emptied?: true;
    cut?: true;
    kept?: DocxKeptRange;
} | {
    ok: false;
    reason: string;
};
export {};
