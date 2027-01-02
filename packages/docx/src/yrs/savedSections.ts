/** The children of a `w:sectPr` in the order of the schema. */
const ORDER = ['headerReference', 'footerReference', 'footnotePr', 'endnotePr', 'type', 'pgSz', 'pgMar', 'paperSrc', 'pgBorders', 'lnNumType', 'pgNumType', 'cols', 'formProt', 'vAlign', 'noEndnote', 'titlePg', 'textDirection', 'bidi', 'rtlGutter', 'docGrid', 'printerSettings'];
const TAG = /<(\/?)([\w.-]+(?::[\w.-]+)?)((?:[^>"']|"[^"]*"|'[^']*')*?)(\/?)>/g;
const SECTION = /<(\/?)w:(sectPr|sectPrChange)(?=[\s>/])(?:[^>"']|"[^"]*"|'[^']*')*?(\/?)>/g;
const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

interface Place { from: number; to: number }

/** Where the sections of the main document `xml` stand, the closing one last: the end of the body where it has none. */
function placesOf(xml: string): Place[] | undefined {
  const end = xml.lastIndexOf('</w:body>'), places: Place[] = [];
  if (end < 0) return undefined;
  let from = 0, changes = 0;
  for (const { 0: tag, 1: close, 2: name, 3: empty, index } of xml.matchAll(SECTION)) {
    if (name === 'sectPrChange') changes += close ? -1 : empty ? 0 : 1;
    else if (changes) continue;
    else if (close || empty) places.push({ from: empty ? index : from, to: index + tag.length });
    else from = index;
  }
  if (!places.length || /<\/w:p>/.test(xml.slice(places.at(-1)!.to, end))) places.push({ from: end, to: end });
  return places;
}

/** The start tag of a section and its children, each as it is written; a header or footer reference is known by its type too. */
function childrenOf(section: string): { start: string; children: Map<string, string> } {
  const children = new Map<string, string>();
  let depth = 0, start = '', at = 0, key = '';
  for (const { 0: tag, 1: close, 2: name, 3: attributes, 4: empty, index } of section.matchAll(TAG)) {
    if (close) {
      depth -= 1;
      if (depth === 1) children.set(key, section.slice(at, index + tag.length));
      continue;
    }
    if (depth === 0) start = tag;
    else if (depth === 1) {
      at = index;
      key = name!.endsWith('Reference') ? `${name} ${/\bw:type\s*=\s*["'](\w+)/.exec(attributes!)?.[1]}` : name!;
      children.set(key, tag);
    }
    if (!empty) depth += 1;
    else if (depth === 0) break;
  }
  return { start, children };
}

const rank = (key: string) => {
  const at = key.startsWith('w:') ? ORDER.indexOf(key.slice(2).split(' ')[0]!) : -1;
  return at >= 0 ? at : ORDER.length + Number(key === 'w:sectPrChange');
};

/** A setting of a file with the attributes that differ between `opened` and `now`, or `now` where it is more than attributes. */
function settingAsNow(setting: string, opened: string | undefined, now: string): string {
  const [own, before, after] = [setting, opened ?? '', now].map(xml => {
    const [, name, attributes] = /^<([\w:.-]+)((?:\s+[\w:.-]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(?:\/>|><\/\1>)$/.exec(xml) ?? [];
    return name && { name, attributes: new Map(Array.from(attributes!.matchAll(/([\w:.-]+)\s*=\s*("[^"]*"|'[^']*')/g), ([, key, value]) => [key!, value!])) };
  });
  if (!own || !before || !after || own.name.endsWith('Reference')) return now;
  for (const key of before.attributes.keys()) if (!after.attributes.has(key)) own.attributes.delete(key);
  for (const [key, value] of after.attributes) if (value !== before.attributes.get(key)) own.attributes.set(key, value);
  return `<${own.name}${[...own.attributes].map(([key, value]) => ` ${key}=${value}`).join('')}/>`;
}

/** `section` of a file with what differs between `opened` and `now`; the rest stays as the file has it. Undefined where it needs a name the file does not know. */
function sectionAsNow(section: string, opened: string, now: string, root: string): string | undefined {
  const { start, children } = childrenOf(section), before = childrenOf(opened).children, after = childrenOf(now).children;
  for (const key of before.keys()) if (!after.has(key)) children.delete(key);
  for (const [key, child] of after) if (child !== before.get(key)) children.set(key, settingAsNow(children.get(key) ?? '', before.get(key), child));
  const inner = [...children].sort(([a], [b]) => rank(a) - rank(b)).map(([, child]) => child).join('');
  if (!inner && !start) return section;
  const open = (start || '<w:sectPr>').replace(/\s*\/?>$/, '');
  const unknown = [...new Set(Array.from(inner.matchAll(/[<\s]([\w.-]+):[\w.-]+/g), ([, prefix]) => prefix!))]
    .filter(prefix => prefix !== 'w' && prefix !== 'xmlns' && ![root, open, inner].some(tag => new RegExp(`\\sxmlns:${prefix}\\s*=`).test(tag)));
  if (!/^r?$/.test(unknown.join(' '))) return undefined;
  const names = unknown.length ? ` xmlns:r="${RELATIONSHIPS}"` : '';
  return `${open}${names}>${inner}</w:sectPr>`;
}

/**
 * The main document `xml`, whose lines are those of the opened file, with its sections as they are now: `sections` holds each one
 * as the model writes it, `opened` and `now`, in order and the closing one last. Undefined where the file has others, or where a section needs a name the file does not know.
 */
export function withSectionsAsNow(xml: string, sections: readonly { opened: string; now: string }[]): string | undefined {
  const places = placesOf(xml);
  if (places?.length !== sections.length) return undefined;
  const root = /<w:document\b(?:[^>"']|"[^"]*"|'[^']*')*>/.exec(xml)?.[0] ?? '';
  let result = '', at = 0;
  for (const [index, { from, to }] of places.entries()) {
    const { opened, now } = sections[index]!, section = opened === now ? xml.slice(from, to) : sectionAsNow(xml.slice(from, to), opened, now, root);
    if (section === undefined) return undefined;
    result += xml.slice(at, from) + section;
    at = to;
  }
  return result + xml.slice(at);
}
