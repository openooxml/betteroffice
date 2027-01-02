import { expect } from 'bun:test';
import { readFileSync } from 'node:fs';
import { rezipPartsToArrayBuffer, toBytes } from '../../docx/rezip/parts';
import { buildResidentRegionLayoutRequest, documentRenderEnv } from '../../editor/computeLayout';
import { applyFrameDeltaOwned, decodeFrameDelta } from '../../layout/render/frameDelta';
import { createDocxWorkerEditSession } from '../createDocxWorkerEditSession';
import { createDocxCommandConnection } from '../residentCommandConnection';
import { DocxSourceWorkerClient } from '../residentSourceWorkerClient';
import type { DocxLayoutMap, DocxPagedStructuredContent } from '../pagedExport';
import type { DocxExportResult } from '../structuredExport';
import type { residentWorkerFactory } from './residentWorker';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PACKAGE = 'http://schemas.openxmlformats.org/package/2006';
const TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const TYPES = ['default', 'first', 'even'] as const;
const PICTURE = '[picture]', PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
export type Band = 'header' | 'footer';

/** The words of the headers a section names itself and the watermark in them (`[picture]` is one), `apart` when its first page has one of its own, the page it starts on, and settings the editor does not read. */
export interface OwnSection { default?: string; first?: string; even?: string; apart?: boolean; watermark?: string; starts?: 'evenPage'; unread?: string }

/** A section for each of `own`, on paper of its own height: the line a on its first page and the line b, which closes it, on its second. With `ends` the last b closes one too. */
export function sectionPages(own: readonly OwnSection[], { band = 'header' as Band, even = false, ends = false } = {}): Uint8Array {
  const root = band === 'header' ? 'hdr' : 'ftr', words = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`;
  const parts = own.flatMap((section, at) => TYPES.flatMap(type => section[type] === undefined ? [] : [{ at, type, text: section[type], id: `rId${type}${at}`, mark: section.watermark }])), pictures = parts.filter(({ mark }) => mark === PICTURE);
  const section = (at: number) => `<w:sectPr>${parts.filter(part => part.at === at).map(({ type, id }) => `<w:${band}Reference w:type="${type}" r:id="${id}"/>`).join('')}${own[at]!.starts ? `<w:type w:val="${own[at]!.starts}"/>` : ''}<w:pgSz w:w="12240" w:h="${15840 - at * 300}"/>${own[at]!.unread ?? ''}${own[at]!.apart ? '<w:titlePg/>' : ''}</w:sectPr>`;
  const body = own.map((_, at) => `<w:p>${words(`a${at}`)}</w:p><w:p>${ends || at < own.length - 1 ? `<w:pPr>${section(at)}</w:pPr>` : ''}<w:r><w:br w:type="page"/></w:r>${words(`b${at}`)}</w:p>`).join('');
  return new Uint8Array(rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes(`<Types xmlns="${PACKAGE}/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="${TYPE}.document.main+xml"/><Override PartName="/word/settings.xml" ContentType="${TYPE}.settings+xml"/>${parts.map(({ id }) => `<Override PartName="/word/${id}.xml" ContentType="${TYPE}.${band}+xml"/>`).join('')}</Types>`)],
    ['_rels/.rels', toBytes(`<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="r1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/_rels/document.xml.rels', toBytes(`<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rIdSettings" Type="${R}/settings" Target="settings.xml"/>${parts.map(({ id }) => `<Relationship Id="${id}" Type="${R}/${band}" Target="${id}.xml"/>`).join('')}</Relationships>`)],
    ['word/settings.xml', toBytes(`<w:settings xmlns:w="${W}">${even ? '<w:evenAndOddHeaders/>' : ''}</w:settings>`)],
    ['word/document.xml', toBytes(`<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${body}${section(own.length - 1)}</w:body></w:document>`)],
    ...parts.map(({ id, text, mark }) => [`word/${id}.xml`, toBytes(`<w:${root} xmlns:w="${W}" xmlns:r="${R}" xmlns:v="urn:schemas-microsoft-com:vml"><w:p>${words(text)}${mark ? `<w:r><w:pict><v:shape id="${mark === PICTURE ? 'WordPictureWatermark1' : 'PowerPlusWaterMarkObject1'}" type="#_x0000_t${mark === PICTURE ? 75 : 136}" style="position:absolute;width:400pt;height:160pt">${mark === PICTURE ? '<v:imagedata r:id="rIdPicture"/>' : `<v:textpath string="${mark}"/>`}</v:shape></w:pict></w:r>` : ''}</w:p></w:${root}>`)] as [string, Uint8Array]),
    ...pictures.map(({ id }) => [`word/_rels/${id}.xml.rels`, toBytes(`<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rIdPicture" Type="${R}/image" Target="media/mark.png"/></Relationships>`)] as [string, Uint8Array]),
    ...(pictures.length ? [['word/media/mark.png', new Uint8Array(Buffer.from(PNG, 'base64'))] as [string, Uint8Array]] : []),
  ])));
}

/** Opens `bytes` for one person, or for one more who takes part in `state`, with the pages laid out as the editor lays them out. */
export async function openPages(start: Awaited<ReturnType<typeof residentWorkerFactory>>, bytes: Uint8Array, state?: Uint8Array, clientId = 9501) {
  const worker = start(clientId), client = new DocxSourceWorkerClient(worker);
  const { document } = await client.openSource({ bytes: bytes.slice(), ...(state ? { collaboration: { clientId, initialUpdate: state } } : { fieldsInChanges: true }) });
  const engine = worker.sessions[0]!, at = { story: 'body', paraId: engine.paragraphs('body')[0]!.paraId, offset: 0 };
  const layoutInput = JSON.stringify({ ...buildResidentRegionLayoutRequest(document, 24, documentRenderEnv(document)),
    measurement: { defaults: { fontSize: 11, fontFamily: 'Liberation Sans' }, fontChains: { 'liberation sans|0|0': [0] } } });
  const initial = await client.commandInit({ session: `person-${clientId}`, incarnation: 1, epoch: 1, readOnly: false, selection: { anchor: at, focus: at },
    fonts: [new Uint8Array(readFileSync('crates/ooxml-text/tests/fonts/LiberationSans-Regular.ttf'))],
    layoutInput, layoutWithRegions: true, layoutRevision: 1, extras: '{}' });
  const session = createDocxWorkerEditSession({ source: bytes, connection: await createDocxCommandConnection(client, initial),
    echo: { paint() {}, drop() {}, present() {} }, maxRecoveryAttempts: 0, recovery: { reopen: () => Promise.reject(new Error('Unexpected reopen')) } });
  const submit = (kind: string, payload: object = {}) => session.submit(kind as 'undo', payload as never).ack;
  const act = async (kind: string, payload?: object, status = 'applied') => expect(await submit(kind, payload)).toMatchObject({ status });
  const version = () => engine.proposalEngine.version();
  const shown = async () => applyFrameDeltaOwned(null, decodeFrameDelta((await client.requestFullFrame()).frame!.payload.frame)).displayList.pages;
  /** The name of the section `page` belongs to. */
  const sectionOf = async (page: number) => {
    const sections = engine.propertyDocument().package.document.sections ?? [], index = (await shown())[page]!.sectionIndex ?? 0;
    return index < sections.length - 1 ? sections[index]!.id! : 'final';
  };
  return { client, engine, session, submit, act, version, sectionOf,
    /** Each page as the height of its paper, its header and footer, and its text. */
    pages: async () => (await shown()).map(page => {
      const words = (region?: unknown) => ((region as { primitives?: { kind: string; text?: string }[] } | undefined)?.primitives ?? []).map(({ kind, text }) => kind === 'image' ? PICTURE : text ?? '').join('').trim();
      return [Math.round(page.height * 15), words(page.header) || '-', words(page), ...(page.footer ? [words(page.footer)] : [])].join(' | ');
    }),
    /** The number each page shows. */
    numbers: async () => (await shown()).map(page => page.sectionPageNumber ?? page.pageIndex + 1),
    /** How far from the left the header of each page begins. */
    lefts: async () => (await shown()).map(({ header }) => Math.round((header!.primitives[0] as { x: number }).x * 15)),
    /** The sections the pages name. */
    names: async () => [...new Set((await shown()).map(({ sectionId }) => sectionId))],
    /** Double-clicks the header or footer of `page` and types at its start. */
    type: async (page: number, text: string, band: Band = 'header') => {
      expect(['applied', 'noop']).toContain((await submit('ensurePart', { kind: band, page, expectVersion: version() })).status);
      await act('insertText', { text });
    },
    /** The pages as an app reads them: asked with the request the document was opened with. */
    exported: async () => JSON.parse((await client.documentRead({ kind: 'exportStructuredWithPages', options: { revisionView: 'markup' }, currentRequest: layoutInput, workerFonts: true })).value) as DocxExportResult<DocxPagedStructuredContent<DocxLayoutMap>>,
    file: async () => new Uint8Array((await client.save({ comments: [] })).bytes) };
}
