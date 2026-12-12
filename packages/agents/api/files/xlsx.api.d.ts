// @betteroffice/agents declaration xlsx.d.ts
// Regenerate: bun scripts/api-surface.ts --write agents
import { type XlsxChartEdit, type XlsxChartTextRead } from './xlsx-charts';
import { translateFormulasOn, type WorkbookHandle, type XlsxCellRead, type XlsxEditStep, type XlsxMarkdownOptions } from '@betteroffice/xlsx';
import type { WorkbookEditPeer } from '@betteroffice/xlsx/worker';
import { type EngineChoice, type GrepOptions, type TextEdit, type EditReceipt, type GrepResult, type MarkdownExport, type ReadResult } from './types';
import type { OfficeDocument } from './open-document';
import { outlineXlsx, resolveWriteSheets, type XlsxProtectionOptions, type XlsxConditionalFormatEdit, type XlsxDefinedNameEdit, type XlsxFormatEdit, type XlsxGridEdit, type XlsxSheetEdit } from './xlsx-operations';
import { PrototypeDocument, type AgentProposal, type PrototypeOptions } from './prototype';
export interface XlsxOptions extends PrototypeOptions {
    editPeer?: WorkbookEditPeer;
}
export interface CellEdit {
    cell: string;
    input: string;
}
export interface CellChange {
    ref: string;
    sheet: string;
    a1: string;
    before: XlsxCellRead;
    input: string;
}
export type XlsxOutline = ReturnType<typeof outlineXlsx>;
type VisibleCell = {
    ref: string;
    cell: string;
    sheet: string;
    a1: string;
    version: string;
    value: XlsxCellRead['value'];
    formula: string | null;
    displayText: string;
    numberFormat: string;
    computed: XlsxCellRead['value'];
    truncated: boolean;
};
export type CellsPage = {
    version: string;
    sheet: string;
    range: string;
    cells: VisibleCell[];
    total: number;
    nextOffset: number | null;
};
type FormulaMoves = Parameters<typeof translateFormulasOn>[1];
export declare function address(row: number, col: number): string;
export declare function corners(range: string): {
    start: {
        row: number;
        col: number;
    };
    end: {
        row: number;
        col: number;
    };
};
export declare class XlsxAgentWorkbook extends PrototypeDocument<CellChange, XlsxEditStep> {
    readonly handle: WorkbookHandle;
    readonly translateFormulas: (items: FormulaMoves) => ReturnType<typeof translateFormulasOn>;
    readonly name: string;
    private readonly ownsHandle;
    private readonly editPeer?;
    readonly format: "xlsx";
    private readonly cells;
    private readonly refs;
    private nextCell;
    private sheetCatalog;
    private nextSheet;
    private constructor();
    static attach(handle: WorkbookHandle, options?: XlsxOptions): XlsxAgentWorkbook;
    catalog(): {
        index: number;
        nativeId: string;
        sheetId: string;
        name: string;
    }[];
    resolveSheet(sheet: string): {
        index: number;
        nativeId: string;
        sheetId: string;
        name: string;
    };
    private defaultSheet;
    adoptSheets(sheets: Array<{
        sheetId: string;
        name: string;
    }>): Map<string, string>;
    checkVersion(version: string): void;
    checkProtectedSheets(value: XlsxProtectionOptions['protectedSheets']): void;
    invalidateCells(): void;
    export(id?: string): Promise<Uint8Array<ArrayBufferLike>>;
    exportMarkdown(options?: XlsxMarkdownOptions): Promise<MarkdownExport<'xlsx'>>;
    outline(options?: {
        offset?: number;
        limit?: number;
        sheet?: string;
        nameOffset?: number;
        tableOffset?: number;
    }): XlsxOutline;
    writeRanges(options: {
        version: string;
        sheet?: string;
        edits: Parameters<typeof resolveWriteSheets>[0];
    } & XlsxProtectionOptions): EditReceipt<'xlsx'>;
    editGrid(options: {
        version: string;
        edits: XlsxGridEdit[];
    }): {
        baseVersion: string;
        version: string;
        applied: boolean;
        items: {
            changed: boolean;
            sheet: string;
            axis: "rows" | "columns";
            action: "insert" | "delete";
            at: number;
            count: number;
            index: number;
        }[];
        calculation: {
            changedCells: number;
            limitedCells: number;
        };
    };
    editSheets(options: {
        version: string;
        edits: XlsxSheetEdit[];
    }): {
        baseVersion: string;
        version: string;
        applied: boolean;
        items: {
            sheet?: string | null | undefined;
            deletedInBatch?: boolean | undefined;
            changed: boolean;
        }[];
        sheets: {
            sheetId: string;
            name: string;
            index: number;
        }[];
        sheetCount: number;
    };
    listDefinedNames(options?: {
        sheet?: string;
        offset?: number;
        limit?: number;
    }): {
        items: {
            sheet: string | null;
            name: string;
            refersTo: string;
            scope: number | null;
            hidden: boolean;
        }[];
        version: string;
        total: number;
        nextOffset: number | null;
        overLimit?: true;
    };
    editDefinedNames(options: {
        version: string;
        edits: XlsxDefinedNameEdit[];
    }): {
        baseVersion: string;
        version: string;
        applied: boolean;
        items: ({
            action: "set_defined_name";
            name: string;
            refersTo: string;
            sheet?: string;
            hidden?: boolean;
            index: number;
        } | {
            action: "delete_defined_name";
            name: string;
            sheet?: string;
            index: number;
        })[];
        calculation: {
            changedCells: number;
            limitedCells: number;
        };
    };
    listCharts(options: {
        sheet: string;
        offset?: number;
        limit?: number;
        seriesOffset?: number;
    }): {
        version: string;
        items: {
            series: {
                name: string | null;
                nameRef: string | null;
                categoryRef: string | null;
                valueRef: string | null;
                truncated: boolean;
                index: number;
            }[];
            nextSeriesOffset: number | null;
            truncated: boolean;
            title: string | null;
            type: string;
            sheet: string;
            seriesCount: number;
            id: string;
            index: number;
            part: string;
            anchorRange: string | null;
            editable: boolean;
            error: string | null;
            autoTitle: boolean;
            richTitle: boolean;
        }[];
        total: number;
        nextOffset: number | null;
    };
    readChartText(options: XlsxChartTextRead): {
        text: string;
        start: number;
        end: number;
        length: number;
        nextStart: number | null;
        present: boolean;
        series?: number | undefined;
        version: string;
        sheet: string;
        id: string;
        field: import("./xlsx-charts").XlsxChartTextField;
    };
    editCharts(options: {
        version: string;
        edits: XlsxChartEdit[];
    }): {
        baseVersion: string;
        version: string;
        applied: boolean;
        items: {
            id?: string | undefined;
            index: number;
            action: "set_chart_title" | "set_series";
            sheet: string;
            chart: number;
        }[];
    };
    listConditionalFormats(options: {
        sheet: string;
        offset?: number;
        limit?: number;
    }): {
        version: string;
        items: {
            formulas: string[];
            formulaCount: number;
            truncated: boolean;
            operator?: string;
            sheet: string;
            range: string;
            type: string;
            id: string;
            priority: number;
            dxfId?: number;
            format: import("@betteroffice/xlsx").DifferentialFormatInput;
            editable: boolean;
        }[];
        total: number;
        nextOffset: number | null;
    };
    readConditionalFormatFormula(options: {
        sheet: string;
        id: string;
        formula?: number;
        start?: number;
        length?: number;
    }): {
        text: string;
        start: number;
        end: number;
        length: number;
        nextStart: number | null;
        version: string;
        sheet: string;
        id: string;
        formula: number;
    };
    setAutoFilter(options: {
        version: string;
        sheet: string;
        range: string | null;
    }): {
        baseVersion: string;
        version: string;
        applied: boolean;
        sheet: string;
        autoFilter: string | null;
    };
    editConditionalFormats(options: {
        version: string;
        edits: XlsxConditionalFormatEdit[];
    }): {
        baseVersion: string;
        version: string;
        applied: boolean;
        items: ({
            index: number;
            action: "delete_conditional_format";
            sheet: string;
            id: string;
            deleted: boolean;
        } | {
            id: string;
            range: string;
            type: string;
            operator?: string;
            formulas: string[];
            priority: number;
            dxfId?: number;
            format: import("@betteroffice/xlsx").DifferentialFormatInput;
            editable: boolean;
            index: number;
            action: "add_conditional_format";
            sheet: string;
            deleted?: undefined;
        })[];
    };
    formatRanges(options: {
        version: string;
        edits: XlsxFormatEdit[];
    } & XlsxProtectionOptions): {
        baseVersion: string;
        version: string;
        applied: boolean;
        items: {
            cells: {
                a1: string;
                value: {
                    kind: "empty";
                } | {
                    kind: "number";
                    value: number;
                } | {
                    kind: "bool";
                    value: boolean;
                } | {
                    kind: "error";
                    value: import("@betteroffice/xlsx").XlsxErrorValue;
                } | {
                    value: string;
                    kind: "text";
                };
                formula: string | null;
                displayText: string;
                numberFormat: string;
                truncated: boolean;
            }[];
            version: string;
            sheet: string;
            range: string;
            total: number;
            nextOffset: number | null;
            columnWidth?: number | undefined;
            index: number;
            changed: boolean;
            formatting: import("@betteroffice/xlsx").SelectionFormatting;
        }[];
        protectedCells?: string[] | undefined;
    };
    findReplace(options: {
        query: string;
        sheet?: string;
        range?: string;
        caseSensitive?: boolean;
        offset?: number;
        limit?: number;
        replacement?: string;
        version?: string;
    } & XlsxProtectionOptions): {
        version: string;
        matches: {
            sheet: string;
            a1: string;
            text: string;
            truncated: boolean;
        }[];
        total: number;
        nextOffset: number | null;
        truncated: boolean;
    } | {
        baseVersion: string;
        version: string;
        applied: boolean;
        items: never[];
        replacedCells: number;
        protectedCells?: never[] | undefined;
        matches?: undefined;
        total?: undefined;
        nextOffset?: undefined;
        truncated?: undefined;
    } | {
        replacedCells: number;
        version: string;
        baseVersion: string;
        applied: boolean;
        items: {
            cells: {
                a1: string;
                value: {
                    kind: "empty";
                } | {
                    kind: "number";
                    value: number;
                } | {
                    kind: "bool";
                    value: boolean;
                } | {
                    kind: "error";
                    value: import("@betteroffice/xlsx").XlsxErrorValue;
                } | {
                    value: string;
                    kind: "text";
                };
                formula: string | null;
                displayText: string;
                numberFormat: string;
                truncated: boolean;
            }[];
            version: string;
            sheet: string;
            range: string;
            total: number;
            nextOffset: number | null;
            index: number;
            changed: boolean;
            changedCells: number;
        }[];
        calculation: {
            changedCells: number;
            results: {
                a1: string;
                value: {
                    kind: "empty";
                } | {
                    kind: "number";
                    value: number;
                } | {
                    kind: "bool";
                    value: boolean;
                } | {
                    kind: "error";
                    value: import("@betteroffice/xlsx").XlsxErrorValue;
                } | {
                    value: string;
                    kind: "text";
                };
                formula: string | null;
                displayText: string;
                numberFormat: string;
                truncated: boolean;
                sheet: string;
            }[];
            cycleCells: number;
            limitedCells: number;
            truncated: boolean;
        };
        protectedCells?: string[] | undefined;
        matches?: undefined;
        total?: undefined;
        nextOffset?: undefined;
        truncated?: undefined;
    };
    sortRange(options: {
        version: string;
        sheet: string;
        range: string;
        keys: Array<{
            column: string;
            order: 'asc' | 'desc';
        }>;
        header?: boolean;
    } & XlsxProtectionOptions): {
        baseVersion: string;
        version: string;
        applied: boolean;
        sheet: string;
        range: string;
        rows: {
            from: number;
            to: number;
        }[];
        rowCount: number;
        truncated: boolean;
        formulaPolicy: string;
        results: CellsPage;
        protectedCells?: string[] | undefined;
    };
    previewRange(options: {
        sheet: string;
        range: string;
        scale?: number;
    }): Promise<{
        png: Uint8Array<ArrayBufferLike>;
        version: string;
        sheet: string;
        range: string;
        width: number;
        height: number;
        warnings: string[];
    }>;
    static open(bytes: Uint8Array, options?: PrototypeOptions & {
        engine?: EngineChoice;
    }): Promise<XlsxAgentWorkbook>;
    overview(): {
        name: string;
        format: "xlsx";
        version: string;
        sheets: number;
        capabilities: {
            grep: string;
            proposals: string;
            render: boolean;
            export: boolean;
            batchEdits: boolean;
            formatting: boolean;
            structure: boolean;
            sort: boolean;
            attachment: string;
        };
        workflow: string;
    };
    list(options?: {
        offset?: number;
        limit?: number;
        story?: string;
        headingsOnly?: boolean;
    }): {
        version: string;
        items: {
            sheetId: string;
            headerFooter?: import("@betteroffice/xlsx").XlsxSheetHeaderFooter | null;
            frozen?: {
                rows: number;
                columns: number;
            };
            autoFilter?: string | null;
            visibility?: import("@betteroffice/xlsx").XlsxSheetVisibility;
            kind?: "worksheet" | "chartsheet" | "dialogsheet" | "macrosheet" | "other";
            name: string;
            editable: boolean;
        }[];
        nextOffset: number | null;
        total: number;
    };
    readCells(this: OfficeDocument, options: {
        sheet?: string;
        range: string;
        offset?: number;
        limit?: number;
    }): CellsPage;
    grep(options: GrepOptions): GrepResult<'xlsx'>;
    read(ref: string, options?: {
        start?: number;
        length?: number;
        field?: 'displayText' | 'formula' | 'value';
    }): ReadResult<'xlsx'>;
    propose(_input: {
        author: string;
        note?: string;
        edits: TextEdit[];
    }): never;
    proposeCells(input: {
        author: string;
        note?: string;
        edits: CellEdit[];
    }): AgentProposal<CellChange>;
    protected createProposal(value: AgentProposal<CellChange>, _steps: XlsxEditStep[]): string | undefined;
    protected proposalStatus(id: string): "accepted" | "rejected" | "pending" | undefined;
    protected acceptProposal(id: string, steps: XlsxEditStep[]): {
        applied: boolean;
        version: string;
        changedSheets: number;
        calculation: {
            changedCells: number;
            cycleCells: number;
            limitedCells: number;
            truncated: boolean;
        };
    };
    protected rejectProposal(id: string): void;
    protected searchKey(hit: unknown): string | undefined;
    protected currentVersion(): string;
    protected validate(steps: XlsxEditStep[], version: string): void;
    protected apply(steps: XlsxEditStep[], version: string): {
        applied: boolean;
        version: string;
        changedSheets: number;
        calculation: {
            changedCells: number;
            cycleCells: number;
            limitedCells: number;
            truncated: boolean;
        };
    };
    protected save(steps?: XlsxEditStep[]): Promise<Uint8Array<ArrayBufferLike>>;
    protected reopen(bytes: Uint8Array): Promise<void>;
    private reopenEngine;
    protected dispose(): void;
    private resolveNative;
    private ref;
    private cellAt;
    private readTargets;
    private hold;
    private visible;
}
export declare function openXlsx(bytes: Uint8Array, options?: PrototypeOptions & {
    engine?: EngineChoice;
}): Promise<XlsxAgentWorkbook>;
/** Attach a live handle; pass its edit peer to synchronize a worker editor. */
export declare function attachXlsx(handle: WorkbookHandle, options?: XlsxOptions): XlsxAgentWorkbook;
export {};
