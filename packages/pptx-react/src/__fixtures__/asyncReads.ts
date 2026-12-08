import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { layoutFixture } from '../../../agents/test/pptx-fixture';

export const emfPart = 'ppt/media/picture.emf';
export const pngPart = 'ppt/media/picture.png';
export const truncatedEmfPart = 'ppt/media/truncated.emf';
export const unrenderedEmfPart = 'ppt/media/unrendered.emf';

export async function asyncReadsFixture(): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(await layoutFixture());
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const pictures = [emfPart, pngPart].map((path, index) => {
    const id = `picture${index}`;
    const name = path.split('/').pop()!;
    return {
      relationship: `<Relationship Id="${id}" Type="${rel}/image" Target="../media/${name}"/>`,
      shape: `<p:pic><p:nvPicPr><p:cNvPr id="${index + 3}" name="${name}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${id}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="${index * 914400}" y="2400000"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`,
    };
  });
  const slide = 'ppt/slides/slide1.xml';
  const relationships = 'ppt/slides/_rels/slide1.xml.rels';
  const blankLayout = 'ppt/slideLayouts/slideLayout1.xml';
  const titleLayout = 'ppt/slideLayouts/slideLayout2.xml';
  const types = '[Content_Types].xml';
  const font = '<a:latin typeface="Liberation Sans"/>';
  zip.file(slide, (await zip.file(slide)!.async('string'))
    .replace('</a:rPr>', `${font}</a:rPr>`)
    .replace('<a:r><a:t>Keep this paragraph.', `<a:r><a:rPr>${font}</a:rPr><a:t>Keep this paragraph.`)
    .replace('</p:spTree>', `${pictures.map(({ shape }) => shape).join('')}</p:spTree>`));
  zip.file(relationships, (await zip.file(relationships)!.async('string')).replace('</Relationships>',
    `${pictures.map(({ relationship }) => relationship).join('')}</Relationships>`));
  zip.file(blankLayout, (await zip.file(blankLayout)!.async('string')).replace(' type="blank"', '').replace(' name="Blank"', ''));
  zip.file(titleLayout, (await zip.file(titleLayout)!.async('string')).replace('</p:spTree>',
    '<p:sp><p:nvSpPr><p:cNvPr id="9" name="Unspecified"/><p:cNvSpPr/><p:nvPr><p:ph/></p:nvPr></p:nvSpPr><p:spPr/></p:sp></p:spTree>'));
  zip.file(types, (await zip.file(types)!.async('string')).replace('</Types>',
    '<Default Extension="emf" ContentType="image/x-emf"/><Default Extension="png" ContentType="image/png"/></Types>'));
  const emf = await readFile(new URL('../../../../crates/pptx-render/tests/fixtures/metafile-text.emf', import.meta.url));
  zip.file(emfPart, emf);
  zip.file(unrenderedEmfPart, emf);
  zip.file(truncatedEmfPart, emf.subarray(0, 44));
  zip.file(pngPart, Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', 'base64'));
  return zip.generateAsync({ type: 'uint8array' });
}
