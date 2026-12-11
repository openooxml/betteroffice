// @betteroffice/agents declaration tool-filter.d.ts
// Regenerate: bun scripts/api-surface.ts --write agents
import type { OfficeFormat } from './types';
export type { OfficeFormat } from './types';
export declare const OFFICE_FORMATS: readonly OfficeFormat[];
export declare const TOOL_FORMATS: Readonly<Record<string, readonly OfficeFormat[]>>;
export declare const ALL_TOOL_NAMES: readonly string[];
export declare function normalizeFormats(formats: readonly string[] | undefined): OfficeFormat[] | undefined;
export declare function normalizeTools(tools: readonly string[] | undefined): string[] | undefined;
export declare function parseFormats(raw: string | undefined): OfficeFormat[] | undefined;
export declare function parseTools(raw: string | undefined): string[] | undefined;
export declare function resolveFormats(flag: string | undefined, env: string | undefined): OfficeFormat[] | undefined;
export declare function resolveTools(flag: string | undefined, env: string | undefined): string[] | undefined;
export declare function isToolEnabled(name: string, formats?: readonly OfficeFormat[], tools?: readonly string[]): boolean;
export declare function filterToolNames(names: readonly string[], formats?: readonly OfficeFormat[], tools?: readonly string[]): string[];
export declare function buildInstructions(formats?: readonly OfficeFormat[], createEnabled?: boolean): string;
