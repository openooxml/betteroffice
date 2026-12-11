// @betteroffice/agents declaration xlsx-charts.d.ts
// Regenerate: bun scripts/api-surface.ts --write agents
import type { ChartEdit } from '@betteroffice/xlsx';
import type { XlsxAgentWorkbook } from './xlsx';
export type XlsxChartEdit = ({
    id: string;
    sheet?: string;
    chart?: never;
} | {
    sheet: string;
    chart: number;
    id?: never;
}) & ChartEdit;
export type XlsxChartTextField = 'title' | 'type' | 'name' | 'nameRef' | 'categoryRef' | 'valueRef';
export interface XlsxChartTextRead {
    id?: string;
    sheet?: string;
    chart?: number;
    field?: XlsxChartTextField;
    series?: number;
    start?: number;
    length?: number;
}
export declare function listCharts(book: XlsxAgentWorkbook, options: {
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
export declare function readChartText(book: XlsxAgentWorkbook, options: XlsxChartTextRead): {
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
    field: XlsxChartTextField;
};
export declare function editCharts(book: XlsxAgentWorkbook, options: {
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
