const forbidden = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uD800-\uDFFF\uFFFE\uFFFF]/u;
const allForbidden = new RegExp(forbidden, 'gu');

export function xmlText(value: string): string {
  return forbidden.test(value) ? value.replace(allForbidden, '') : value;
}
