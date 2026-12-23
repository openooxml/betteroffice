// @betteroffice/agents declaration prototype.d.ts
// Regenerate: bun scripts/api-surface.ts --write agents
import { type AcceptResult, type GrepOptions, type ProposalList, type RejectResult, type RenderedPage, type VerifyReport } from './types';
export interface PrototypeOptions {
    name?: string;
    wasm?: Uint8Array;
}
export interface AgentProposal<Change> {
    id: string;
    author: string;
    note: string;
    status: 'pending' | 'accepted' | 'rejected';
    version: string;
    changes: Change[];
    stale: boolean;
}
export declare function integer(value: number, min: number, max: number, name: string): number;
export declare function unwrap<T extends {
    ok: boolean;
}>(value: T): Extract<T, {
    ok: true;
}>;
export declare function textWindow(text: string, options?: {
    start?: number;
    length?: number;
}): {
    text: string;
    start: number;
    end: number;
    length: number;
    nextStart: number | null;
};
export declare function plainText(value: string): void;
export declare function initialize(format: 'xlsx' | 'pptx', init: (input?: Uint8Array) => Promise<void>, wasm?: Uint8Array, native?: boolean): Promise<void>;
export declare abstract class PrototypeDocument<Change, Step> {
    protected readonly maxEdits: number;
    protected constructor(maxEdits?: number);
    private readonly proposals;
    private readonly cursors;
    private nextId;
    protected readonly prefix: `${string}-${string}-${string}-${string}-${string}`;
    protected closed: boolean;
    abstract readonly format: 'xlsx' | 'pptx';
    abstract readonly name: string;
    protected abstract currentVersion(): string;
    protected abstract validate(steps: Step[], version: string): void;
    protected abstract apply(steps: Step[], version: string): unknown;
    protected abstract save(steps?: Step[]): Uint8Array | Promise<Uint8Array>;
    protected abstract reopen(bytes: Uint8Array): void | Promise<void>;
    protected abstract dispose(): void;
    protected createProposal(_value: AgentProposal<Change>, _steps: Step[]): string | undefined;
    protected proposalStatus(_engineId: string): AgentProposal<Change>['status'] | undefined;
    protected proposalStale(_engineId: string, _steps: Step[], version: string): boolean;
    protected acceptProposal(_engineId: string, _steps: Step[], _version: string): unknown;
    protected rejectProposal(_engineId: string): void;
    protected alive(): void;
    protected stage(input: {
        author: string;
        note?: string;
    }, changes: Change[], steps: Step[], version: string): AgentProposal<Change>;
    review(id: string): {
        stale: boolean;
        id: string;
        author: string;
        note: string;
        status: "pending" | "accepted" | "rejected";
        version: string;
        changes: Change[];
    };
    listProposals(): ProposalList<'xlsx' | 'pptx'>;
    accept(id: string, options?: {
        tracked?: boolean;
        date?: string;
    }): Promise<AcceptResult<'xlsx' | 'pptx'>>;
    reject(id: string): RejectResult<'xlsx' | 'pptx'>;
    discard(id: string): void;
    export(id?: string): Promise<Uint8Array<ArrayBufferLike>>;
    verify(id?: string, _options?: {
        structure?: boolean;
    }): Promise<VerifyReport<'xlsx' | 'pptx'>>;
    render(_page?: number, _proposal?: string): Promise<RenderedPage>;
    close(): void;
    protected searchKey(_hit: unknown): string | undefined;
    protected searchPage<T>(options: GrepOptions, hits: T[], clipped?: boolean): {
        warning?: string | undefined;
        matches: T[];
        nextCursor: string | null;
        version: string;
        truncated: boolean;
    };
    protected preserveSearchVersion(version: string): void;
    protected checkQuery(options: GrepOptions): void;
    private synchronizeProposals;
    private isStale;
    private held;
    private pending;
}
