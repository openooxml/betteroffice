export function commentBodyText(body: unknown): string {
  if (typeof body === 'string') return body;
  const text = plainTextFromValue(body);
  return text.endsWith('\n') ? text.slice(0, -1) : text;
}

export function plainTextFromValue(value: unknown): string {
  if (value == null) return '';
  if (Array.isArray(value)) return value.map(plainTextFromValue).join('');
  if (typeof value !== 'object') return '';
  const node = value as Record<string, unknown>;
  switch (node.type) {
    case 'text':
      return typeof node.text === 'string' ? node.text : '';
    case 'tab':
      return '\t';
    case 'break':
      return '\n';
    case 'softHyphen':
      return '\u00ad';
    case 'noBreakHyphen':
      return '\u2011';
    case 'symbol':
      return typeof node.char === 'string' ? node.char : '';
    case 'paragraph':
      return `${plainTextFromValue(node.content)}\n`;
    case 'run':
    case 'inlineSdt':
    case 'blockSdt':
      return plainTextFromValue(node.content);
    case 'hyperlink':
      return plainTextFromValue(node.structuredChildren ?? node.children);
    case 'simpleField': {
      const rich = node.structuredResult as Record<string, unknown> | undefined;
      return plainTextFromValue(rich?.inline ?? rich?.blocks ?? node.content);
    }
    case 'complexField': {
      const rich = node.structuredResult as Record<string, unknown> | undefined;
      return plainTextFromValue(rich?.inline ?? rich?.blocks ?? node.fieldResult);
    }
    case 'table':
      return plainTextFromValue(node.rows);
    case 'tableRow':
      return `${(node.cells as unknown[] | undefined)?.map(plainTextFromValue).join('\t') ?? ''}\n`;
    case 'tableCell':
      return plainTextFromValue(node.content).trimEnd();
    default:
      return '';
  }
}
