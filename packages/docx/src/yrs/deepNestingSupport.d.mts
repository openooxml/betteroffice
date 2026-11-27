type Yrs = Pick<typeof import('./index'), 'createYrsSession' | 'saveYrsDocx'>;

export const shapes: readonly string[];
export const depths: readonly number[];
export function editAndReopen(yrs: Yrs, shape: string, depth: number): Promise<void>;
export function refuseAndRecover(yrs: Yrs, shape: string): Promise<void>;
