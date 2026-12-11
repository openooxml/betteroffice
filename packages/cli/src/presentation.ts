export interface Presentation {
  json: unknown;
  human: string;
  warning?: string;
}

export function table(rows: readonly (readonly string[])[]) {
  const lines = rows.map(row => row.map(oneLine));
  const widths: number[] = [];
  for (const row of lines) {
    row.forEach((value, index) => { widths[index] = Math.max(widths[index] ?? 0, [...value].length); });
  }
  return lines.map(row => row.map((value, index) => (
    index === row.length - 1 ? value : value + ' '.repeat(widths[index] - [...value].length)
  )).join('  ')).join('\n');
}

export function csv(rows: string[][]) {
  return rows.map(row => row.map(value => /[",\r\n]/.test(value) ? `"${value.replaceAll('"', '""')}"` : value).join(',')).join('\r\n');
}

export function oneLine(value: string) {
  return value.replace(/[\x00-\x1f\x7f]/g, ' ');
}

export function markdownToText(markdown: string) {
  return markdown
    .replace(/^\s*<!--[^\n]*?-->[ \t]*$/gm, '')
    .replace(/^\s{0,3}(?:`{3,}|~{3,}).*$/gm, '')
    .replace(/^\s*\|?\s*:?-{3,}:?\s*(?:\|\s*:?-{3,}:?\s*)+\|?\s*$/gm, '')
    .replace(/^ {0,3}(?:#{1,6}\s+|>\s?|[-+*]\s+)/gm, '')
    .replace(/^\|(.+)\|[ \t]*$/gm, (_, row: string) => row.split(/(?<!\\)\|/).map(cell => cell.trim()).join('\t'))
    .replace(/!?\[([^\]]*)\]\([^\n)]*\)/g, '$1')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/(?<!\\)(\*\*\*|___|\*\*|__|~~|`+|\*|_)(?=\S)([^\n]*?\S)\1/g, '$2')
    .replace(/\\([\\`*_{}\[\]()#+.!|<>~-])/g, '$1')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}
