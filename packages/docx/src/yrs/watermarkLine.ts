const ROOT = /<w:hdr\b(?:[^>"']|"[^"]*"|'[^']*')*>/;
const MARK = /PowerPlusWaterMarkObject|WordPictureWatermark/;

/**
 * The header `opened` with the line that holds the text watermark in `written`, the same header written anew: it is the first one
 * there. Undefined where it cannot be told, or where `opened` has a watermark of its own.
 */
export function withWatermarkLine(opened: string, written: string): string | undefined {
  const root = ROOT.exec(opened), names = ROOT.exec(written);
  if (!root || !names || root[0].endsWith('/>') || MARK.test(opened)) return undefined;
  const line = /^\s*<w:p>(?:(?!<\/?w:p[ >])[\s\S])*<\/w:p>/.exec(written.slice(names.index + names[0].length))?.[0];
  if (!line || !MARK.test(line) || /<w:(?:t|instrText|fldChar|drawing)\b/.test(line)) return undefined;
  const prefixes = new Set(Array.from(line.matchAll(/[<\s]([\w.-]+):[\w.-]+/g), ([, prefix]) => prefix!));
  const unbound = [...prefixes].flatMap(prefix => {
    const name = new RegExp(`\\sxmlns:${prefix}="[^"]*"`).exec(names[0])?.[0] ?? '';
    return root[0].includes(name) ? [] : [name];
  });
  // A header in another form of the format has other names for the same things.
  if (unbound.some(name => name.startsWith(' xmlns:w='))) return undefined;
  const at = root.index + root[0].length;
  return opened.slice(0, at) + line.trimStart().replace('<w:p>', `<w:p${unbound.join('')}>`) + opened.slice(at);
}
