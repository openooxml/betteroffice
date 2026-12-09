const OPENING_TAG_LIMIT = 200;
const CHARACTER_DATA_LIMIT = 80;

function truncate(value: string, limit: number): string {
  return value.length > limit ? `${value.slice(0, limit - 1)}…` : value;
}

function openingTag(element: Element): string {
  const { prefix, localName, attributes } = element;
  let tag = '<';
  if (prefix) tag += `${prefix.slice(0, OPENING_TAG_LIMIT)}:`;
  tag += localName.slice(0, OPENING_TAG_LIMIT);

  const count = attributes.length;
  for (let index = 0; index < count && tag.length < OPENING_TAG_LIMIT; index++) {
    const attribute = attributes.item(index);
    if (!attribute) break;
    const name = attribute.name.slice(0, OPENING_TAG_LIMIT);
    const value = attribute.value.slice(0, OPENING_TAG_LIMIT)
      .replace(/&/g, '&amp;').replace(/"/g, '&quot;');
    tag += ` ${name}="${value}"`;
  }
  return truncate(`${tag}>`, OPENING_TAG_LIMIT);
}

export function formatDomNode(node: Node): string {
  try {
    switch (node.nodeType) {
      case 1: {
        const tag = openingTag(node as Element);
        const count = node.childNodes.length;
        return count > 0 ? `${tag} (${count} child nodes)` : tag;
      }
      case 3:
        return `#text ${JSON.stringify(truncate((node as Text).data, CHARACTER_DATA_LIMIT))}`;
      case 8:
        return `#comment ${JSON.stringify(truncate((node as Comment).data, CHARACTER_DATA_LIMIT))}`;
      case 9:
        return '#document';
      case 11:
        return `#document-fragment (${node.childNodes.length} child nodes)`;
    }
  } catch {}

  try {
    const name = node.nodeName;
    return typeof name === 'string' ? truncate(name, OPENING_TAG_LIMIT) : '#node';
  } catch {
    return '#node';
  }
}
