import type JSZip from 'jszip';

export async function addSourceLayouts(zip: JSZip): Promise<void> {
  const p = 'http://schemas.openxmlformats.org/presentationml/2006/main';
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const rels = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const heading = '<p:sp><p:nvSpPr><p:cNvPr id="8" name="Heading"/><p:cNvSpPr/><p:nvPr><p:ph type="title" idx="4"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>';
  const unspecified = '<p:sp><p:nvSpPr><p:cNvPr id="9" name="Unspecified"/><p:cNvSpPr/><p:nvPr><p:ph/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>';
  zip.file('ppt/slideLayouts/slideLayout1.xml', `<p:sldLayout xmlns:p="${p}"><p:cSld><p:spTree/></p:cSld></p:sldLayout>`);
  zip.file('ppt/slideLayouts/slideLayout2.xml', `<p:sldLayout xmlns:p="${p}" type="titleOnly"><p:cSld name="Title Only"><p:spTree>${heading}${unspecified}</p:spTree></p:cSld></p:sldLayout>`);
  for (const index of [1, 2]) {
    zip.file(`ppt/slideLayouts/_rels/slideLayout${index}.xml.rels`, `<Relationships xmlns="${rels}"><Relationship Id="master" Type="${rel}/slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>`);
  }
  zip.file('ppt/slides/_rels/slide1.xml.rels', `<Relationships xmlns="${rels}"><Relationship Id="layout" Type="${rel}/slideLayout" Target="../slideLayouts/slideLayout1.xml"/></Relationships>`);
  zip.file('ppt/slideMasters/slideMaster1.xml', `<p:sldMaster xmlns:p="${p}" xmlns:r="${rel}"><p:cSld><p:spTree/></p:cSld><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="one"/><p:sldLayoutId id="2147483650" r:id="two"/></p:sldLayoutIdLst></p:sldMaster>`);
  zip.file('ppt/slideMasters/_rels/slideMaster1.xml.rels', `<Relationships xmlns="${rels}"><Relationship Id="one" Type="${rel}/slideLayout" Target="../slideLayouts/slideLayout1.xml"/><Relationship Id="two" Type="${rel}/slideLayout" Target="../slideLayouts/slideLayout2.xml"/></Relationships>`);
  const presentation = 'ppt/presentation.xml';
  zip.file(presentation, (await zip.file(presentation)!.async('string')).replace('<p:sldIdLst>',
    '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="master"/></p:sldMasterIdLst><p:sldIdLst>'));
  const relationships = 'ppt/_rels/presentation.xml.rels';
  zip.file(relationships, (await zip.file(relationships)!.async('string')).replace('</Relationships>',
    `<Relationship Id="master" Type="${rel}/slideMaster" Target="slideMasters/slideMaster1.xml"/></Relationships>`));
  const types = '[Content_Types].xml';
  const parts = [
    ['slideLayouts/slideLayout1', 'slideLayout'],
    ['slideLayouts/slideLayout2', 'slideLayout'],
    ['slideMasters/slideMaster1', 'slideMaster'],
  ];
  const overrides = parts.map(([path, type]) => `<Override PartName="/ppt/${path}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.${type}+xml"/>`);
  zip.file(types, (await zip.file(types)!.async('string')).replace('</Types>', `${overrides.join('')}</Types>`));
}
