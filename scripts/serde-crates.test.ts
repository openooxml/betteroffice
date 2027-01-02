import { expect, test } from "bun:test";
import { join } from "node:path";

const root = join(import.meta.dir, "..");

/** The crates that still depend on serde outside their tests. The list only gets shorter. */
const STILL = `
apps/native-viewer
bindings/docx-native
bindings/pptx-native
bindings/python-docx
bindings/python-pptx
bindings/python-xlsx
bindings/xlsx-native
crates/betteroffice-agents
crates/betteroffice-docx
crates/betteroffice-fonts
crates/betteroffice-fonts-cjk-jp
crates/betteroffice-fonts-cjk-kr
crates/betteroffice-fonts-cjk-sc
crates/betteroffice-fonts-cjk-serif-sc
crates/betteroffice-fonts-cjk-tc
crates/betteroffice-xlsx
crates/docx-edit
crates/docx-layout
crates/docx-parse
crates/docx-raster
crates/ooxml-drawingml
crates/ooxml-fidelity
crates/ooxml-redact-cli
crates/ooxml-text
crates/pptx-edit
crates/pptx-engine
crates/pptx-parse
crates/pptx-render
crates/vsdx-bench
crates/vsdx-edit
crates/vsdx-parse
crates/vsdx-render
crates/vsdx-resolve
crates/vsdx-validate
crates/vsdx-wasm
crates/xlsx-engine
crates/xlsx-model
crates/xlsx-ops
crates/xlsx-parse
crates/xlsx-render
crates/xlsx-wasm
fuzz
`.trim().split("\n");

type Spec = string | { package?: string; features?: string[]; workspace?: boolean };
type Dependencies = Record<string, Spec>;
type Manifest = {
  dependencies?: Dependencies; "build-dependencies"?: Dependencies; target?: Record<string, Manifest>;
  features?: Record<string, string[]>; workspace?: { dependencies?: Dependencies };
};

const isSerde = (name: string) => /(^|[-_/])serde($|[-_/])/.test(name);

/** What a manifest takes from serde for the crate itself: the crates, and the features of others that bring it in. */
function serdeOf(manifest: Manifest, shared: Dependencies = {}): string[] {
  const own = [manifest.dependencies, manifest["build-dependencies"]].flatMap((list) => Object.entries(list ?? {}));
  const names = own.flatMap(([key, spec]) => {
    const entry = typeof spec === "string" ? {} : spec;
    const inherited = entry.workspace ? shared[key] : undefined;
    const base = typeof inherited === "object" ? inherited : {};
    const name = entry.package ?? base.package ?? key;
    return [name, ...[...(base.features ?? []), ...(entry.features ?? [])].map((feature) => `${name}/${feature}`)].filter(isSerde);
  });
  const switched = Object.values(manifest.features ?? {}).flat().filter((feature) => feature.includes("/") && isSerde(feature));
  return [...names, ...switched, ...Object.values(manifest.target ?? {}).flatMap((target) => serdeOf(target, shared))];
}

test("serde is counted for the crate itself and not for its tests", () => {
  const read = (text: string) => serdeOf(Bun.TOML.parse(text) as Manifest);
  expect(read('[dependencies]\nserde.workspace = true\nnapi = { version = "3", features = ["napi8", "serde-json"] }')).toEqual(["serde", "napi/serde-json"]);
  expect(read("[target.'cfg(unix)'.dependencies]\njson = { package = \"serde_json\", version = \"1\" }")).toEqual(["serde_json"]);
  expect(read('[dependencies]\nyrs = "1"\n[dev-dependencies]\nserde_json = "1"')).toEqual([]);
  expect(read('[dependencies]\nserver = "1"\nshapes = { version = "1", features = ["userdefined"] }')).toEqual([]);
  expect(read('[dependencies]\nindexmap = "2"\n[features]\ndefault = ["indexmap/serde"]')).toEqual(["indexmap/serde"]);
  const shared: Dependencies = { json: { package: "serde_json" }, indexmap: { features: ["serde"] } };
  expect(serdeOf({ dependencies: { json: { workspace: true }, indexmap: { workspace: true } } }, shared)).toEqual(["serde_json", "indexmap/serde"]);
});

test("no crate takes up serde, and one that is rid of it leaves the list", async () => {
  const files = Bun.spawnSync(["git", "ls-files", "--", "*Cargo.toml"], { cwd: root }).stdout.toString().trim().split("\n");
  const folder = (file: string) => file.replace(/\/?Cargo\.toml$/, "");
  const manifests = await Promise.all(files.map(async (file) =>
    [folder(file), Bun.TOML.parse(await Bun.file(join(root, file)).text()) as Manifest] as const));
  const workspaces = manifests.filter(([, manifest]) => manifest.workspace).sort(([a], [b]) => b.length - a.length);
  const found = manifests.filter(([path, manifest]) => {
    const workspace = workspaces.find(([parent]) => !parent || path === parent || path.startsWith(`${parent}/`));
    return serdeOf(manifest, workspace?.[1].workspace?.dependencies).length;
  }).map(([path]) => path);
  expect(files.length).toBeGreaterThan(STILL.length);
  expect(found.sort()).toEqual(STILL);
});
