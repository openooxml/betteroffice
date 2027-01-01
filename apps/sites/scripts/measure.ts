import { mkdirSync, readFileSync, rmSync, statSync, writeFileSync } from "node:fs";

const root = new URL("../", import.meta.url).pathname;
const run = (...command: string[]): number =>
  Bun.spawnSync(command, { cwd: root, stdout: "inherit", stderr: "inherit" }).exitCode ?? 1;

const megabytes = (file: string): string =>
  (statSync(`${root}node_modules/@betteroffice/${file}`).size / 1e6).toFixed(1);

const read = (file: string) => JSON.parse(readFileSync(`${root}${file}`, "utf8"));
const wanted: { engine: string; fonts: string } = read("engine.json");
for (const name of Object.keys(read("package.json").dependencies).filter((dependency) => dependency.startsWith("@betteroffice/"))) {
  const expected = name.startsWith("@betteroffice/fonts") ? wanted.fonts : wanted.engine;
  const { version } = read(`node_modules/${name}/package.json`);
  if (version === expected) continue;
  console.error(`${name} is ${version}, engine.json says ${expected}. Run "bun run engine" first.`);
  process.exit(1);
}

mkdirSync(`${root}content/generated`, { recursive: true });
writeFileSync(
  `${root}content/generated/weights.json`,
  `${JSON.stringify(
    {
      docx: megabytes("docx/dist/generated/edit/docx_edit_bg.wasm"),
      xlsx: megabytes("xlsx/dist/generated/xlsx_wasm_bg.wasm"),
      xlsxLean: megabytes("xlsx/dist/generated/xlsx_wasm_lean_bg.wasm"),
      pptx: megabytes("pptx/dist/generated/pptx_wasm_bg.wasm"),
      pptxLean: megabytes("pptx/dist/generated/pptx_wasm_lean_bg.wasm"),
    },
    null,
    1,
  )}\n`,
);

const failed = ["samples.ts", "samples/docx-proof.ts", "samples/docx-save-tests.ts", "samples/xlsx-order.ts", "samples/limits.ts", "samples/finale.ts"].filter(
  (script) => run("bun", `scripts/${script}`) !== 0,
);

const checked = `${root}content/generated/checked.json`;
if (failed.length) {
  rmSync(checked, { force: true });
} else {
  writeFileSync(checked, `${JSON.stringify({ day: new Date().toISOString().slice(0, 10) })}\n`);
}

console.log("\nFigures that changed (nothing below this line: none did):");
run("git", "--no-pager", "diff", "--stat", "--", "content/generated", "public/samples", "finale");
if (failed.length) {
  console.error(`Failed: ${failed.join(", ")}. The sites cannot be built until a full measurement succeeds.`);
  process.exit(1);
}
