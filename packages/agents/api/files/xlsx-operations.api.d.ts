// @betteroffice/agents declaration xlsx-operations.d.ts
// Regenerate: bun scripts/api-surface.ts --write agents
import type { RangeStylePatch } from '@betteroffice/xlsx';
import { type XlsxAgentWorkbook } from './xlsx';
export interface XlsxProtectionOptions {
    protectedSheets?: 'refuse' | 'allow';
}
export type XlsxScalar = string | number | boolean | null;
type XlsxWriteContent = {
    range: string;
} & ({
    values: XlsxScalar[][];
} | {
    formulas: string[][];
});
export type XlsxWriteEdit = XlsxWriteContent & {
    sheet: string;
};
export interface XlsxGridEdit {
    sheet: string;
    axis: 'rows' | 'columns';
    action: 'insert' | 'delete';
    at: number;
    count: number;
}
export type XlsxSheetEdit = {
    action: 'add';
    name: string;
    index?: number;
} | {
    action: 'rename';
    sheet: string;
    name: string;
} | {
    action: 'delete';
    sheet: string;
} | {
    action: 'move';
    sheet: string;
    index: number;
};
export type XlsxDefinedNameEdit = {
    action: 'set_defined_name';
    name: string;
    refersTo: string;
    sheet?: string;
    hidden?: boolean;
} | {
    action: 'delete_defined_name';
    name: string;
    sheet?: string;
};
export interface XlsxFormatEdit {
    sheet: string;
    range: string;
    numberFormat?: string;
    bold?: boolean;
    italic?: boolean;
    fill?: string;
    borders?: NonNullable<RangeStylePatch['border']>;
    alignment?: {
        horizontal?: 'left' | 'center' | 'right';
        vertical?: 'top' | 'middle' | 'bottom';
        wrap?: 'overflow' | 'wrap' | 'clip';
    };
    columnWidth?: number;
}
export interface XlsxConditionalFormatFormat {
    fontColor?: string;
    bold?: boolean;
    italic?: boolean;
    fill?: string;
}
export interface XlsxConditionalFormatRule {
    type: 'cellIs' | 'expression';
    operator?: string;
    formulas: string[];
}
export type XlsxConditionalFormatEdit = {
    action: 'add_conditional_format';
    sheet: string;
    range: string;
    rule: XlsxConditionalFormatRule;
    format: XlsxConditionalFormatFormat;
} | {
    action: 'delete_conditional_format';
    sheet: string;
    id: string;
};
export declare function setAutoFilter(book: XlsxAgentWorkbook, options: {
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
export declare function listConditionalFormats(book: XlsxAgentWorkbook, options: {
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
export declare function readConditionalFormatFormula(book: XlsxAgentWorkbook, options: {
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
export declare function editConditionalFormats(book: XlsxAgentWorkbook, options: {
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
export declare function batch(edits: unknown[]): void;
export declare function resolveWriteSheets(edits: Array<XlsxWriteContent & {
    sheet?: string;
}>, sheet?: string): XlsxWriteEdit[];
export declare function failure(error: unknown, index?: number): never;
export declare function writeXlsx(book: XlsxAgentWorkbook, options: {
    version: string;
    edits: Parameters<typeof resolveWriteSheets>[0];
} & XlsxProtectionOptions, sheet?: string): {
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
};
export declare function outlineXlsx(book: XlsxAgentWorkbook, options: {
    offset?: number;
    limit?: number;
    sheet?: string;
    nameOffset?: number;
    tableOffset?: number;
}): {
    version: string;
    items: {
        sheetId: string;
        autoFilter: string | null;
        name: string;
        index: number;
        kind: "other" | "worksheet" | "chartsheet" | "dialogsheet" | "macrosheet";
        editable: boolean;
        visibility: import("@betteroffice/xlsx").XlsxSheetVisibility;
        usedRange: string | null;
        dimensions: {
            rows: number;
            columns: number;
            width: number;
            height: number;
        };
        tables: {
            id: string;
            name: string;
            range: string | null;
            headerRows: number;
            totalsRows: number;
            columns: string[];
            columnCount: number;
        }[];
        tableCount: number;
        metadataTruncated: boolean;
        nextTableOffset: number | null;
    }[];
    total: number;
    nextOffset: number | null;
    definedNames: {
        id: string;
        name: string;
        formula: string;
        truncated: boolean;
        hidden: boolean;
        sheet: string | null | undefined;
    }[];
    definedNameCount: number;
    nextNameOffset: number | null;
    metadataTruncated: boolean;
};
export declare function editXlsxGrid(book: XlsxAgentWorkbook, options: {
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
export declare function editXlsxSheets(book: XlsxAgentWorkbook, options: {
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
export declare function listXlsxDefinedNames(book: XlsxAgentWorkbook, options: {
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
export declare function editXlsxDefinedNames(book: XlsxAgentWorkbook, options: {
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
export declare function applyXlsxFormatting(book: XlsxAgentWorkbook, options: {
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
export declare function findXlsx(book: XlsxAgentWorkbook, options: {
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
export declare function sortXlsx(book: XlsxAgentWorkbook, options: {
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
    results: import("./xlsx").CellsPage;
    protectedCells?: string[] | undefined;
};
export declare function previewXlsx(book: XlsxAgentWorkbook, options: {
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
export {};
