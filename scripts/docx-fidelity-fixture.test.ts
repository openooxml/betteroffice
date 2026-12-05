import { describe, expect, test } from 'bun:test';
import { execFileSync } from 'node:child_process';
import * as fs from 'node:fs';
import * as os from 'node:os';
import * as path from 'node:path';

const ROOT = path.resolve(import.meta.dir, '..');
const BUILDER = 'scripts/create-docx-fidelity-fixture.ts';
const FIXTURE = path.join(ROOT, 'crates/betteroffice-docx/tests/fixtures/fidelity.docx');

describe('the DOCX fidelity fixture', () => {
  test('equals the output of its builder', () => {
    const directory = fs.mkdtempSync(path.join(os.tmpdir(), 'fidelity-fixture-'));
    const built = path.join(directory, 'fidelity.docx');
    try {
      execFileSync('bun', [path.join(ROOT, BUILDER), built], { cwd: ROOT, stdio: 'pipe' });
      expect(fs.readFileSync(built).equals(fs.readFileSync(FIXTURE))).toBe(true);
    } finally {
      fs.rmSync(directory, { recursive: true, force: true });
    }
  });
});
