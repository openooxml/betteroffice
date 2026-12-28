const forbiddenInput = /[\u0000-\u0008\u000C\u000E-\u001F\uFFFE\uFFFF]/u;
const allForbiddenInput = new RegExp(forbiddenInput, 'gu');

/** Leave vertical tabs for the entry's line-break policy. */
export function docxInputText(value: string): string {
  return forbiddenInput.test(value) ? value.replace(allForbiddenInput, '') : value;
}
