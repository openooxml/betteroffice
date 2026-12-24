// @betteroffice/agents declaration mcp.d.ts
// Regenerate: bun scripts/api-surface.ts --write agents
import { Server } from '@modelcontextprotocol/sdk/server/index.js';
import { type DocumentRenderer } from './types';
import { type OfficeFormat } from './tool-filter';
export type { OfficeFormat } from './tool-filter';
export declare function createOfficeMcpServer(options: {
    root: string;
    renderer?: DocumentRenderer;
    readOnly?: boolean;
    formats?: readonly OfficeFormat[];
    tools?: readonly string[];
    maxEdits?: number;
}): Promise<Server<{
    method: string;
    params?: {
        [x: string]: unknown;
        _meta?: {
            [x: string]: unknown;
            progressToken?: string | number | undefined;
            "io.modelcontextprotocol/related-task"?: {
                taskId: string;
            } | undefined;
        } | undefined;
    } | undefined;
}, {
    method: string;
    params?: {
        [x: string]: unknown;
        _meta?: {
            [x: string]: unknown;
            progressToken?: string | number | undefined;
            "io.modelcontextprotocol/related-task"?: {
                taskId: string;
            } | undefined;
        } | undefined;
    } | undefined;
}, {
    [x: string]: unknown;
    _meta?: {
        [x: string]: unknown;
        progressToken?: string | number | undefined;
        "io.modelcontextprotocol/related-task"?: {
            taskId: string;
        } | undefined;
    } | undefined;
}>>;
