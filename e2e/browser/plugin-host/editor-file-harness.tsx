import { useState } from 'react';
import { createRoot } from 'react-dom/client';
import { DocxEditor } from '@betteroffice/docx-react';
import { XlsxEditor } from '@betteroffice/xlsx-react';
import { PptxEditor } from '@betteroffice/pptx-react';
import '@betteroffice/docx-react/styles.css';

const editor = new URLSearchParams(location.search).get('editor');
const probe = {
  ready: 0,
  errors: [] as { message: string; name: string; args: number; recoverable?: boolean }[],
  saves: [] as number[][],
  nextRead: null as 'wait' | 'reject' | null,
  releases: [] as (() => void)[],
  failSave: false,
};
Object.assign(window, { __editorFile: probe });

function picked(file: File) {
  const mode = probe.nextRead;
  probe.nextRead = null;
  if (!mode) return file;
  return Object.assign(new File([file], file.name, { type: file.type }), {
    async arrayBuffer() {
      if (mode === 'reject') throw new DOMException('Cannot read file', 'NotReadableError');
      const bytes = await file.arrayBuffer();
      await new Promise<void>((release) => probe.releases.push(release));
      return bytes;
    },
  });
}

function Harness() {
  const [file, setFile] = useState<File | null>(null);
  const props = {
    file,
    fileName: file?.name,
    fontSource: 'backstop' as const,
    loadingIndicator: 'Reading file…',
    downloadOnSave: false,
    onReady() { probe.ready++; },
    onSave(bytes: ArrayBuffer | Uint8Array) {
      probe.saves.push(Array.from(bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes)));
    },
    onError(...args: [Error, { recoverable: boolean }?]) {
      const [error, info] = args;
      probe.errors.push({ message: error.message, name: error.name, args: args.length, recoverable: info?.recoverable });
    },
    onSaveRequest() {
      if (!probe.failSave) return true;
      probe.failSave = false;
      throw new Error('Save request failed');
    },
  };
  return <>
    <input type="file" aria-label="Choose file" onChange={({ currentTarget }) => {
      const selected = currentTarget.files?.[0];
      if (selected) setFile(picked(selected));
      currentTarget.value = '';
    }} />
    <main>
      {editor === 'docx' && <DocxEditor {...props} />}
      {editor === 'xlsx' && <XlsxEditor {...props} />}
      {editor === 'pptx' && <PptxEditor {...props} />}
    </main>
  </>;
}

createRoot(document.getElementById('root')!).render(<Harness />);
