import { cpSync, mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';

export const FONT_PACK_CRATES = [
  { name: 'betteroffice-fonts-latin', pack: 'latin' },
  { name: 'betteroffice-fonts-intl', pack: 'intl' },
  { name: 'betteroffice-fonts-cjk-sc', pack: 'cjk', family: 'NotoSansSC' },
  { name: 'betteroffice-fonts-cjk-tc', pack: 'cjk', family: 'NotoSansTC' },
  { name: 'betteroffice-fonts-cjk-jp', pack: 'cjk', family: 'NotoSansJP' },
  { name: 'betteroffice-fonts-cjk-kr', pack: 'cjk', family: 'NotoSansKR' },
  { name: 'betteroffice-fonts-cjk-serif-sc', pack: 'cjk', family: 'NotoSerifSC' },
  { name: 'betteroffice-fonts-cjk', pack: 'cjk', group: true }
];

const repository = fileURLToPath(new URL('..', import.meta.url));

function readManifest(root, crate) {
  const path = join(root, 'packages', `fonts-${crate.pack}`, 'assets', 'manifest.json');
  const manifest = JSON.parse(readFileSync(path, 'utf8'));
  if (crate.family) manifest.faces = manifest.faces.filter((face) => face.family === crate.family);
  if (manifest.faces.length === 0) throw new Error(`No font faces for ${crate.name}`);
  return manifest;
}

function sortedKeys(_, value) {
  if (!value || typeof value !== 'object' || Array.isArray(value)) return value;
  return Object.fromEntries(Object.keys(value).sort().map((key) => [key, value[key]]));
}

function writeFamilyManifests() {
  for (const crate of FONT_PACK_CRATES.filter((crate) => crate.family)) {
    const path = join(repository, 'crates', crate.name, 'src', 'manifest.json');
    writeFileSync(path, JSON.stringify(readManifest(repository, crate), sortedKeys));
  }
}

export function prepareFontPacks(root = repository) {
  for (const crate of FONT_PACK_CRATES) {
    const source = join(root, 'packages', `fonts-${crate.pack}`);
    const target = join(root, 'crates', crate.name);
    const assets = join(target, 'assets');
    const manifest = readManifest(root, crate);
    rmSync(assets, { recursive: true, force: true });
    mkdirSync(assets, { recursive: true });
    writeFileSync(join(assets, 'manifest.json'), `${JSON.stringify(manifest, null, 2)}\n`);
    if (!crate.group) {
      for (const face of manifest.faces) {
        cpSync(join(source, 'assets', face.file), join(assets, face.file));
      }
    }
    cpSync(join(source, 'LICENSE'), join(target, 'LICENSE'));
    cpSync(join(source, 'LICENSES'), join(target, 'LICENSES'), { recursive: true });
  }
}

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  if (process.argv.includes('--manifests')) writeFamilyManifests();
  else prepareFontPacks();
}
