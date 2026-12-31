import { readFileSync, writeFileSync } from "node:fs";

const root = new URL("../", import.meta.url).pathname;
const wanted = JSON.parse(readFileSync(`${root}engine.json`, "utf8")) as { engine: string; fonts: string };
const manifest = JSON.parse(readFileSync(`${root}package.json`, "utf8"));

for (const name of Object.keys(manifest.dependencies)) {
  if (!name.startsWith("@betteroffice/")) continue;
  manifest.dependencies[name] = name.startsWith("@betteroffice/fonts") ? wanted.fonts : wanted.engine;
}
writeFileSync(`${root}package.json`, `${JSON.stringify(manifest, null, 2)}\n`);

const install = Bun.spawnSync(["bun", "install", "--ignore-scripts"], { cwd: root, stdout: "inherit", stderr: "inherit" });
process.exit(install.exitCode ?? 1);
