import { readFile } from 'node:fs/promises';
import { resolve } from 'node:path';
import { createHash } from 'node:crypto';
import { initWasm, openPresentation } from '../index';
const root = resolve(import.meta.dir, '../../../..');
await initWasm(await readFile(resolve(import.meta.dir, 'generated/pptx_wasm_bg.wasm')));
const files = (await Bun.$`git -C ${root} ls-files '*.pptx'`.text()).split('\n').filter(f => f && !f.startsWith('fuzz/'));
for (const f of files) {
  let out: string;
  try { const h = openPresentation(new Uint8Array(await readFile(resolve(root, f))), { clientId: 7 }); out = createHash('sha256').update(h.save()).digest('hex'); h.dispose(); }
  catch (e) { out = 'ERR ' + String((e as Error).message).slice(0, 60); }
  console.log(`${process.argv[2]} ${f} ${out}`);
}
