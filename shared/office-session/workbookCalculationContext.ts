export const SET_WORKBOOK_CALCULATION_CONTEXT = 'setCalculationContext';

export function isWorkbookCalculationContextCommand(kind: string): boolean {
  return kind === SET_WORKBOOK_CALCULATION_CONTEXT;
}

export function isValidWorkbookCalculationContext(context: unknown): boolean {
  if (typeof context !== 'object' || context === null || Array.isArray(context) ||
    Object.keys(context).some((key) => key !== 'nowSerial' && key !== 'randSeed')) return false;
  const { nowSerial, randSeed } = context as { nowSerial?: unknown; randSeed?: unknown };
  return typeof nowSerial === 'number' && Number.isFinite(nowSerial) &&
    typeof randSeed === 'number' && Number.isInteger(randSeed) && randSeed >= 0 && randSeed <= 0xffff_ffff;
}

export function copyWorkbookCalculationContext<T>(context: T): T {
  if (context === null) return context;
  if (typeof context !== 'object' || Array.isArray(context)) return undefined as T;
  const keys = Object.keys(context);
  const extra = keys.find((key) => key !== 'nowSerial' && key !== 'randSeed');
  if (extra !== undefined) return { [extra]: undefined } as T;
  return Object.fromEntries(keys.map((key) => {
    const value = Reflect.get(context, key);
    return [key, typeof value === 'number' ? value : undefined];
  })) as T;
}
