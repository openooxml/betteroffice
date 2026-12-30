/** Writes the results the save-test page shows before a visitor repeats them. */
import { readFileSync, writeFileSync } from "node:fs";
import { testSaving, type SaveTest } from "../../lib/docx-save-tests";
import { SAMPLES } from "../../content/samples";

const root = new URL("../../", import.meta.url);
const results: Record<string, SaveTest> = {};
for (const { file } of SAMPLES.docx) results[file] = await testSaving(new Uint8Array(readFileSync(new URL(`public/samples/docx/${file}`, root))));
writeFileSync(new URL("content/generated/docx-save-tests.json", root), `${JSON.stringify(results, null, 1)}\n`);
for (const [file, { elements, editor, model }] of Object.entries(results)) console.log(file, elements, "editor", JSON.stringify(editor), "model", JSON.stringify(model));
