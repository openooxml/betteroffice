import JSZip from 'jszip';

/** @internal */
export async function pngPicturesFixture(
  pictures: readonly { name: string; bytes: string | Uint8Array; contentType?: string; slide?: number }[],
): Promise<Uint8Array> {
  const zip = new JSZip();
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const ns = `xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${rel}"`;
  const overrides = pictures.flatMap(({ name, contentType }) => contentType
    ? [`<Override PartName="/ppt/media/${name}" ContentType="${contentType}"/>`] : []);
  const slides = Array.from({ length: Math.max(1, ...pictures.map(({ slide }) => slide ?? 1)) }, (_, index) => index + 1);
  for (const number of slides) overrides.push(`<Override PartName="/ppt/slides/slide${number}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`);
  zip.file('[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="svg" ContentType="image/svg+xml"/><Default Extension="emf" ContentType="image/x-emf"/><Default Extension="wmf" ContentType="image/x-wmf"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>${overrides.join('')}</Types>`);
  const relationships = (links: string) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${links}</Relationships>`;
  zip.file('_rels/.rels', relationships(`<Relationship Id="deck" Type="${rel}/officeDocument" Target="ppt/presentation.xml"/>`));
  const slideIds = slides.map((number) => `<p:sldId id="${255 + number}" r:id="slide${number}"/>`).join('');
  zip.file('ppt/presentation.xml', `<p:presentation ${ns}><p:sldIdLst>${slideIds}</p:sldIdLst><p:sldSz cx="9144000" cy="5143500"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`);
  zip.file('ppt/_rels/presentation.xml.rels', relationships(slides.map((number) =>
    `<Relationship Id="slide${number}" Type="${rel}/slide" Target="slides/slide${number}.xml"/>`).join('')));
  for (const number of slides) {
    const media = pictures.filter(({ slide }) => (slide ?? 1) === number);
    const shapes = media.map(({ name, bytes }, index) => {
      zip.file(`ppt/media/${name}`, bytes);
      const x = 457200 + index % 4 * 1828800;
      const y = 457200 + Math.floor(index / 4) * 1828800;
      return `<p:pic><p:nvPicPr><p:cNvPr id="${index + 2}" name="${name}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="pic${index}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="1371600" cy="1371600"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
    });
    zip.file(`ppt/slides/_rels/slide${number}.xml.rels`, relationships(media.map(({ name }, index) =>
      `<Relationship Id="pic${index}" Type="${rel}/image" Target="../media/${name}"/>`).join('')));
    zip.file(`ppt/slides/slide${number}.xml`, `<p:sld ${ns}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${shapes.join('')}</p:spTree></p:cSld></p:sld>`);
  }
  return zip.generateAsync({ type: 'uint8array' });
}
