export interface NumberMarks {
  decimal: '.' | ',';
  /** A space stands for any mark other than a dot or a comma. */
  group: '.' | ',' | ' ';
}

const MARKS = new Map<string, NumberMarks>();

/** How `language` writes numbers with Latin digits; English for an unknown one. */
export function numberMarks(language: string): NumberMarks {
  let marks = MARKS.get(language);
  if (!marks) {
    const parts = new Intl.NumberFormat([language, 'en'], { numberingSystem: 'latn' }).formatToParts(1234567.8);
    const mark = (type: 'decimal' | 'group') => parts.find((part) => part.type === type)?.value;
    const group = mark('group');
    marks = { decimal: mark('decimal') === ',' ? ',' : '.', group: group === '.' || group === ',' ? group : ' ' };
    MARKS.set(language, marks);
  }
  return marks;
}
