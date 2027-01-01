import type { ParagraphFormatting, TabStop } from '../types/document';
import { mergeTextFormatting } from './textFormattingMerge';

/** `own` over `inherited`: an own stop, `clear` included, replaces only the inherited ones at its position. */
export function cascadeTabStops(inherited: TabStop[] | undefined, own: TabStop[]): TabStop[] {
  if (!inherited?.length) return [...own];
  const positions = new Set(own.map(({ position }) => position));
  return [...inherited.filter(({ position }) => !positions.has(position)), ...own]
    .sort((a, b) => a.position - b.position);
}

export function mergeParagraphFormatting(
  target: ParagraphFormatting | undefined,
  source: ParagraphFormatting | undefined
): ParagraphFormatting | undefined {
  if (!source) return target;
  if (!target) return source ? { ...source } : undefined;

  const result = { ...target };

  for (const key of Object.keys(source) as (keyof ParagraphFormatting)[]) {
    const value = source[key];
    if (value !== undefined) {
      if (key === 'runProperties') {
        result.runProperties = mergeTextFormatting(result.runProperties, source.runProperties);
      } else if (key === 'borders' || key === 'numPr' || key === 'frame') {
        const baseValue = result[key] as Record<string, unknown> | undefined;
        const sourceValue = value as Record<string, unknown> | undefined;
        (result as Record<string, unknown>)[key] = {
          ...(baseValue || {}),
          ...(sourceValue || {}),
        };
      } else if (key === 'tabs' && Array.isArray(value)) {
        result.tabs = cascadeTabStops(result.tabs, value as TabStop[]);
      } else {
        (result as Record<string, unknown>)[key] = value;
      }
    }
  }

  return result;
}
