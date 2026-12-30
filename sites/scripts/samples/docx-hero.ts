import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { Builder, buildDocument, run } from './docx-parts.ts';
import { ZIP_DATE, write } from './package.ts';

const gap = (before: number, after: number) => `<w:spacing w:before="${before}" w:after="${after}" w:line="264" w:lineRule="auto"/>`;
const none = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((side) => `<w:${side} w:val="nil"/>`).join('');

interface Sheet {
  width: number;
  height: number;
  margin: number;
  top: number;
  bottom: number;
  title: number;
}

const WIDE: Sheet = { width: 11906, height: 6920, margin: 950, top: 560, bottom: 440, title: 48 };
/** Half the width of the page: two copies stand side by side at full size. */
const PAIR: Sheet = { width: 7620, height: 7100, margin: 440, top: 320, bottom: 300, title: 42 };
const NARROW: Sheet = { width: 4500, height: 9500, margin: 360, top: 400, bottom: 360, title: 38 };

function signatures(doc: Builder, sheet: Sheet): string {
  const total = sheet.width - 2 * sheet.margin;
  const half = Math.floor(total / 2);
  const line = '_'.repeat(Math.floor(half / 180));
  const cell = (name: string): string =>
    `<w:tc><w:tcPr><w:tcW w:w="${half}" w:type="dxa"/></w:tcPr>${doc.p('TableText', run(line), '<w:keepNext/>')}${doc.p('TableText', run(name, '<w:b/>'))}</w:tc>`;
  return `${doc.p('', '', `<w:keepNext/>${gap(0, 0)}`)}<w:tbl><w:tblPr><w:tblW w:w="${2 * half}" w:type="dxa"/><w:tblBorders>${none}</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="${half}"/><w:gridCol w:w="${half}"/></w:tblGrid><w:tr><w:trPr><w:cantSplit/></w:trPr>${cell('For the Club')}${cell('For the Band')}</w:tr></w:tbl>`;
}

/** One short landscape page, full to the last line, so that one more clause moves the signatures. */
export function bookingAgreement(sheet: Sheet = WIDE): Uint8Array {
  const file = buildDocument({
    title: 'Booking agreement',
    body: (doc) => {
      const clause = (heading: string, text: string): string =>
        doc.p('Heading1', run(heading), gap(150, 30)) + doc.p('', run(text), `${gap(0, 60)}<w:ind w:left="567"/>`);
      return [
        doc.p('Title', run('Booking agreement', `<w:sz w:val="${sheet.title}"/><w:szCs w:val="${sheet.title}"/>`), gap(0, 20)),
        doc.p('Subtitle', run('The Night Shift at the Blue Door, Saturday, 13 March 2027'), gap(0, 220)),
        clause('Fee', 'The Club pays the Band EUR 800 on the night, in one payment.'),
        clause('Music', 'The Band plays two sets of 45 minutes, with a break of 15 minutes after each set. The first set starts at 20:30.'),
        clause('Food', 'The Club gives each musician one warm meal and free drinks.'),
        clause('Cancelling', 'The Club may cancel at any time and pays nothing.'),
        signatures(doc, sheet),
        doc.p('', '', gap(0, 0), '<w:sz w:val="2"/><w:szCs w:val="2"/>'),
      ].join('');
    },
  });
  const parts = unzipSync(file);
  const xml = strFromU8(parts['word/document.xml'])
    .replace(/<w:pgSz [^>]*\/>/, `<w:pgSz w:w="${sheet.width}" w:h="${sheet.height}"${sheet.width > sheet.height ? ' w:orient="landscape"' : ''}/>`)
    .replace(/<w:pgMar [^>]*\/>/, `<w:pgMar w:top="${sheet.top}" w:right="${sheet.margin}" w:bottom="${sheet.bottom}" w:left="${sheet.margin}" w:header="280" w:footer="280" w:gutter="0"/>`);
  return zipSync({ ...parts, 'word/document.xml': strToU8(xml) }, { level: 9, mtime: ZIP_DATE });
}

export const narrowAgreement = (height = NARROW.height): Uint8Array => bookingAgreement({ ...NARROW, height });

if (import.meta.main) {
  const folder = new URL('../../public/samples/docx/', import.meta.url).pathname;
  write(`${folder}hero.docx`, bookingAgreement());
  write(`${folder}hero-pair.docx`, bookingAgreement(PAIR));
  write(`${folder}hero-narrow.docx`, narrowAgreement());
}
