import type { FontDefinition } from '@betteroffice/fonts';
import { initWasm, openWorkbook } from '@betteroffice/xlsx';
import { XlsxEditor, type XlsxAsyncEditorApi } from '@betteroffice/xlsx-react';
import { createRoot } from 'react-dom/client';

const target = { sheet: 0, range: 'A1' };
const options = { scale: 2 };

async function fixture(path: string) {
  const response = await fetch(path);
  if (!response.ok) throw new Error(`Could not load ${path} (HTTP ${response.status})`);
  return new Uint8Array(await response.arrayBuffer());
}

async function renderEditor(file: Uint8Array, font?: FontDefinition) {
  const host = document.createElement('div');
  host.className = 'editor';
  document.body.append(host);
  const root = createRoot(host);
  const api = await new Promise<XlsxAsyncEditorApi>((resolve, reject) => {
    root.render(<XlsxEditor file={file} {...(font ? { fonts: [font] } : {})} showToolbar={false}
      onReady={(ready) => { resolve(ready); }} onError={reject} />);
  });
  return api.renderPng(target, options);
}

async function renderAppFacePngs(family: string) {
  const file = await fixture('/__xlsx_app_face_workbook');
  const control = await renderEditor(file);
  const bytes = await fixture('/__xlsx_app_face_data.ttf');
  const data = await renderEditor(file, { family, data: bytes });
  const src = await renderEditor(file, { family, src: new URL('/__xlsx_app_face_src.ttf', location.href) });
  await initWasm(undefined, { png: false });
  const handle = openWorkbook(file);
  try {
    const reference = await handle.renderPng(target, { ...options, fonts: [{ family, bytes }] });
    return { control, data, src, reference };
  } finally { handle.dispose(); }
}

Object.assign(window, { renderAppFacePngs });
