type Yrs = Pick<typeof import('./index'), 'createYrsSession' | 'saveYrsDocx'>;

export const shapes: readonly string[];
export const depths128: readonly number[];
export function editAndReopen(yrs: Yrs, shape: string, depth: number): Promise<void>;
export function refuseAndRecover(yrs: Yrs, shape: string, bound: number): Promise<void>;
export function openWithLargeUnreferencedHeader(yrs: Yrs): Promise<void>;
export function checkPreflight(
  preflight: (bytes: Uint8Array) => unknown,
  shape: string,
  bound: number,
): Promise<void>;
