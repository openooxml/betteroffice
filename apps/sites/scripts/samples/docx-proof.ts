/** Writes the result the Word home page shows before a visitor runs the check. */
import { readFileSync, writeFileSync } from "node:fs";
import { prove, reviewSample } from "../../lib/docx-proof";
import { listChanges } from "../../lib/docx-review";

const root = new URL("../../", import.meta.url);
const proof = await prove(new Uint8Array(readFileSync(new URL("public/samples/docx/hero.docx", root))), reviewSample);
writeFileSync(new URL("content/generated/docx-proof.json", root), `${JSON.stringify(proof, null, 1)}\n`);
console.log(proof.edit, proof.lines.filter((line) => line.after === undefined).length, "of", proof.lines.length);

const changes = await listChanges(new Uint8Array(readFileSync(new URL("public/samples/docx/tracked-changes.docx", root))));
writeFileSync(new URL("content/generated/docx-changes.json", root), `${JSON.stringify(changes, null, 1)}\n`);
console.log(changes.length, "changes");
