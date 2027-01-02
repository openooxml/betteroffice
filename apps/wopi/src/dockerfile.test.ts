import { describe, expect, test } from "bun:test";
import { readdirSync, readFileSync, statSync } from "node:fs";
import { dirname, join, normalize } from "node:path";

const repoRoot = join(import.meta.dir, "..", "..", "..");
const dockerfilePath = join(import.meta.dir, "..", "Dockerfile");

function readDockerfile(): string {
  return readFileSync(dockerfilePath, "utf8");
}

function stages(source: string): string[][] {
  const result: string[][] = [];
  let current: string[] | null = null;
  for (const line of source.split("\n")) {
    if (/^FROM\s/i.test(line)) {
      current = [line];
      result.push(current);
    } else if (current) {
      current.push(line);
    }
  }
  return result;
}

interface CopyEntry {
  source: string;
  dest: string;
}

function copies(stageLines: string[]): CopyEntry[] {
  const entries: CopyEntry[] = [];
  for (const raw of stageLines) {
    const line = raw.trim();
    if (!/^COPY\s/i.test(line)) continue;
    const tokens = line.replace(/^COPY\s+/i, "").split(/\s+/).filter((token) => token.length > 0);
    const positional = tokens.filter((token) => !token.startsWith("--"));
    const dest = positional[positional.length - 1]!;
    for (const source of positional.slice(0, -1)) entries.push({ source, dest });
  }
  return entries;
}

const RUNTIME_ALLOWED = new Set([
  "/app/apps/wopi/src",
  "/app/apps/wopi/web/dist",
  "/app/packages/docx/src",
  "/app/packages/docx/tsconfig.json",
  "/app/packages/fonts/assets",
  "/app/packages/fonts/dist/remote.js",
  "/app/packages/fonts-cjk/assets",
  "/app/packages/fonts-intl/assets",
  "/app/packages/fonts-latin/assets",
  "/app/packages/pptx/src",
  "/app/packages/pptx/tsconfig.json",
  "/app/packages/xlsx/src",
  "/app/packages/xlsx/tsconfig.json",
  "/app/shared/cameraTag.ts",
  "/app/shared/clipboard-picture/imageHeader.ts",
  "/app/shared/collaboration-errors.ts",
  "/app/shared/collaboration-limits.ts",
  "/app/shared/collaboration-pipe",
  "/app/shared/fontCdnDiagnostics.ts",
  "/app/shared/glyphCache.ts",
  "/app/shared/media.ts",
  "/app/shared/messageRefusal.ts",
  "/app/shared/office-session",
  "/app/shared/pptxBundledFontPolicy.ts",
  "/app/shared/pptxDefaultFonts.ts",
  "/app/shared/pptxLineLetters.ts",
  "/app/shared/readInput.ts",
  "/app/shared/safeHref.ts",
  "/manifests",
]);

function isFile(repoRelative: string): boolean {
  try {
    return statSync(join(repoRoot, repoRelative)).isFile();
  } catch {
    return false;
  }
}

function runtimeCoverage(runtime: string[]): string[] {
  const prefixes: string[] = [];
  for (const entry of copies(runtime)) {
    if (entry.source === "/manifests") continue;
    if (!entry.source.startsWith("/app/")) continue;
    prefixes.push(entry.source.slice("/app/".length));
  }
  return prefixes;
}

const SPECIFIER = /(?:import|export)\s+(type\s+)?[^"']*?from\s*["']([^"']+)["']|import\s*["']([^"']+)["']|import\s*\(\s*["']([^"']+)["']\)/g;

function resolveRelative(fromFile: string, specifier: string): string {
  const base = normalize(join(dirname(fromFile), specifier));
  const candidates = [
    base,
    `${base}.ts`,
    `${base}.tsx`,
    `${base}.js`,
    `${base}.mjs`,
    join(base, "index.ts"),
    join(base, "index.tsx"),
    join(base, "index.js"),
  ];
  for (const candidate of candidates) {
    if (isFile(candidate)) return candidate.split("\\").join("/");
  }
  return base.split("\\").join("/");
}

function resolveImport(fromFile: string, specifier: string): { tsconfig: string; target: string } | undefined {
  const owner = /^(packages\/[^/]+)\//.exec(fromFile)?.[1];
  if (!owner) return undefined;
  const tsconfig = `${owner}/tsconfig.json`;
  if (!isFile(tsconfig)) return undefined;
  const { compilerOptions } = JSON.parse(readFileSync(join(repoRoot, tsconfig), "utf8")) as {
    compilerOptions?: { paths?: Record<string, string[]> };
  };
  const mapped = compilerOptions?.paths?.[specifier]?.[0];
  if (!mapped) return undefined;
  return { tsconfig, target: resolveRelative(tsconfig, mapped) };
}

function workspaceEntry(specifier: string): string | undefined {
  const name = specifier.split("/").slice(0, 2).join("/");
  const subpath = `.${specifier.slice(name.length)}`;
  const manifests = name === "@betteroffice/shared"
    ? ["shared/package.json"]
    : readdirSync(join(repoRoot, "packages")).map((dir) => `packages/${dir}/package.json`);
  for (const manifest of manifests) {
    if (!isFile(manifest)) continue;
    const pkg = JSON.parse(readFileSync(join(repoRoot, manifest), "utf8")) as {
      name?: string;
      exports?: Record<string, string | { import?: string; default?: string }>;
    };
    if (pkg.name !== name) continue;
    const entry = pkg.exports?.[subpath];
    const file = typeof entry === "string" ? entry : entry?.import ?? entry?.default;
    return file ? normalize(join(dirname(manifest), file)).split("\\").join("/") : undefined;
  }
  return undefined;
}

function walkGraph(): { files: Set<string>; bare: Set<string>; workspace: Set<string> } {
  const files = new Set<string>();
  const bare = new Set<string>();
  const workspace = new Set<string>();
  const stack = ["apps/wopi/src/server.ts"];
  while (stack.length > 0) {
    const file = stack.pop()!;
    if (files.has(file)) continue;
    files.add(file);
    if (!isFile(file) || file.endsWith(".json")) continue;
    const text = readFileSync(join(repoRoot, file), "utf8");
    for (const match of text.matchAll(SPECIFIER)) {
      const isType = Boolean(match[1]);
      const specifier = match[2] ?? match[3] ?? match[4];
      if (!specifier || isType) continue;
      if (specifier.startsWith("node:") || specifier === "bun:test") continue;
      if (specifier.startsWith("./") || specifier.startsWith("../")) {
        stack.push(resolveRelative(file, specifier));
      } else if (specifier.startsWith("#") && resolveImport(file, specifier)) {
        const { tsconfig, target } = resolveImport(file, specifier)!;
        files.add(tsconfig);
        stack.push(target);
      } else {
        const name = specifier.startsWith("@")
          ? specifier.split("/").slice(0, 2).join("/")
          : specifier.split("/")[0]!;
        bare.add(name);
        if (specifier.startsWith("@betteroffice/shared/")) {
          const target = workspaceEntry(specifier);
          if (target) stack.push(target);
        }
      }
    }
    const code = text.replace(/\/\*[\s\S]*?\*\//g, "").replace(/^\s*\/\/.*$/gm, "");
    for (const match of code.matchAll(SPECIFIER)) {
      const specifier = match[2] ?? match[3];
      if (specifier?.startsWith("@betteroffice/") && !match[1]) workspace.add(specifier);
    }
  }
  return { files, bare, workspace };
}

describe("apps/wopi/Dockerfile", () => {
  test("is multi-stage and pins every base image by digest", () => {
    const source = readDockerfile();
    const fromLines = source.split("\n").filter((line) => /^FROM\s/i.test(line));
    expect(fromLines.length).toBeGreaterThanOrEqual(2);
    for (const line of fromLines) {
      expect(line).toMatch(/@sha256:[0-9a-f]{64}(\s|$)/);
    }
  });

  test("build stage is platform pinned and runtime installs production deps per target", () => {
    const all = stages(readDockerfile());
    expect(all[0]![0]).toContain("--platform=$BUILDPLATFORM");
    const runtimeText = all[all.length - 1]!.join("\n");
    expect(runtimeText).not.toContain("$BUILDPLATFORM");
    expect(runtimeText).not.toContain("x86_64");
    expect(runtimeText).toContain("bun install");
    expect(runtimeText).toContain("--production");
    expect(runtimeText).toContain("--frozen-lockfile");
  });

  test("runtime copies only allowed paths and the import graph stays inside them", () => {
    const all = stages(readDockerfile());
    const runtime = all[all.length - 1]!;
    const runtimeText = runtime.join("\n");
    expect(runtimeText).not.toMatch(/^COPY\s+(?!--from)/im);
    const entries = copies(runtime);
    expect(entries.length).toBeGreaterThan(0);
    for (const entry of entries) {
      expect(RUNTIME_ALLOWED.has(entry.source)).toBe(true);
    }
    const prefixes = runtimeCoverage(runtime);
    const { files, bare } = walkGraph();
    expect(files.size).toBeGreaterThan(50);
    expect(files.has("shared/office-session/types.ts")).toBe(true);
    expect(files.has("shared/media.ts")).toBe(true);
    const manifests = copies(runtime).some((entry) => entry.source === "/manifests");
    for (const file of files) {
      const covered = prefixes.some((prefix) => file === prefix || file.startsWith(`${prefix}/`))
        || (manifests && /^(apps|packages|bindings|crates)\/.+\/package\.json$/.test(file));
      expect(covered).toBe(true);
    }
    const pkg = JSON.parse(readFileSync(join(repoRoot, "apps/wopi/package.json"), "utf8")) as {
      dependencies: Record<string, string>;
    };
    for (const name of bare) {
      expect(Object.hasOwn(pkg.dependencies, name)).toBe(true);
    }
    expect(bare.has("jszip")).toBe(true);
  });

  test("runtime copies every workspace package entry the import graph loads statically", () => {
    const all = stages(readDockerfile());
    const prefixes = runtimeCoverage(all[all.length - 1]!);
    const { workspace } = walkGraph();
    expect([...workspace]).toContain("@betteroffice/fonts/remote");
    for (const specifier of workspace) {
      const target = workspaceEntry(specifier);
      const copied = target !== undefined
        && prefixes.some((prefix) => target === prefix || target.startsWith(`${prefix}/`));
      expect({ specifier, target, copied }).toEqual({ specifier, target, copied: true });
    }
  });

  test("runtime copies the assets of every font package", () => {
    const all = stages(readDockerfile());
    const entries = copies(all[all.length - 1]!);
    const packages = readdirSync(join(repoRoot, "packages")).filter((dir) => dir.startsWith("fonts"));
    expect(packages.length).toBeGreaterThan(1);
    for (const dir of packages) {
      expect(entries).toContainEqual({ source: `/app/packages/${dir}/assets`, dest: `./packages/${dir}/assets` });
    }
  });

  test("test files are pruned before the runtime copy", () => {
    const source = readDockerfile();
    expect(source).toContain("*.test.");
    expect(source).toMatch(/find[\s\S]*-delete/);
  });

  test("build stage uses the pinned toolchains and builds wasm plus web", () => {
    const source = readDockerfile();
    expect(source).toContain("1.4.3");
    expect(source).toContain("wasm-pack");
    expect(source).toContain("0.15.0");
    expect(source).toContain("version_132");
    expect(source).toContain("195ddc94f9bc89f45abdabb0b9eea86023d727ba90eac8b35b80f2544fc30572");
    expect(source).toContain("c09f971ecaed9a2efc80fdcea7a00ef6b53c7fadc8c57d1f61b53a6aa66b668a");
    expect(source.match(/sha256sum -c/g)?.length).toBeGreaterThanOrEqual(2);
    expect(source).toMatch(/wasm-pack[\s\S]*--retry/);
    expect(source).toContain("rm -rf /tmp/wasm-pack");
    expect(source).toContain("bun install --frozen-lockfile");
    expect(source).toContain("build:xlsx-wasm");
    expect(source).toContain("build:docx-wasm");
    expect(source).toContain("build:pptx-wasm");
    expect(source).toContain("build:packages");
    expect(source).toContain("build:web");
    expect(source.indexOf("build:pptx-wasm")).toBeLessThan(source.indexOf("build:packages"));
    expect(source.indexOf("build:packages")).toBeLessThan(source.indexOf("build:web"));
    const build = stages(source)[0]!;
    const copyPin = build.indexOf("COPY rust-toolchain.toml ./");
    const installRust = build.indexOf("RUN rustup toolchain install");
    expect(build).toContain("WORKDIR /app");
    expect(copyPin).toBeGreaterThan(build.indexOf("WORKDIR /app"));
    expect(installRust).toBeGreaterThan(copyPin);
    expect(build.indexOf("COPY . .")).toBeGreaterThan(installRust);
    const pin = Bun.TOML.parse(readFileSync(join(repoRoot, "rust-toolchain.toml"), "utf8")) as {
      toolchain: { targets: string[] };
    };
    expect(pin.toolchain.targets).toContain("wasm32-unknown-unknown");
    expect(source).not.toContain("--default-toolchain stable");
  });

  test("build tools select pinned downloads for each build architecture", () => {
    const build = stages(readDockerfile())[0]!.join("\n");
    expect(build).toMatch(/^ARG BUILDARCH$/m);
    for (const tool of [
      {
        name: "wasm-pack",
        variable: "wasm_pack",
        url: "https://github.com/rustwasm/wasm-pack/releases/download/v0.15.0/wasm-pack-v0.15.0-${wasm_pack_arch}-unknown-linux-musl.tar.gz",
        amd64: "c09f971ecaed9a2efc80fdcea7a00ef6b53c7fadc8c57d1f61b53a6aa66b668a",
        arm64: "e17ef0806381c3a0acb9c9ddad643a49facaa5a2ecf657a421d4d8f3357a24b7",
      },
      {
        name: "binaryen",
        variable: "binaryen",
        url: "https://github.com/WebAssembly/binaryen/releases/download/version_132/binaryen-version_132-${binaryen_arch}-linux.tar.gz",
        amd64: "195ddc94f9bc89f45abdabb0b9eea86023d727ba90eac8b35b80f2544fc30572",
        arm64: "c58562417836c5d0493d89bdefc434933bdc097db641b483df86bcfa557a107f",
      },
    ]) {
      const instruction = build.split(/^RUN /m).find((run) => run.includes(`-o /tmp/${tool.name}.tar.gz`))!;
      expect(instruction).toMatch(/^case "\$BUILDARCH" in \\/);
      expect(instruction).toContain(`amd64) ${tool.variable}_arch=x86_64; ${tool.variable}_sha256=${tool.amd64} ;;`);
      expect(instruction).toContain(`arm64) ${tool.variable}_arch=aarch64; ${tool.variable}_sha256=${tool.arm64} ;;`);
      expect(instruction).toContain('*) echo "Unsupported build architecture: $BUILDARCH" >&2; exit 1 ;;');
      expect(instruction).toContain(`"${tool.url}"`);
      expect(instruction).toContain(`echo "\${${tool.variable}_sha256}  /tmp/${tool.name}.tar.gz" | sha256sum -c -`);
    }
  });

  test("runtime code and assets are root owned and read only, and no step stores them a second time", () => {
    const all = stages(readDockerfile());
    const joined = (lines: string[]) => lines.join("\n").replace(/[ \t]*\\\n[ \t]*/g, " ");
    const runtime = all[all.length - 1]!;
    for (const line of runtime.filter((line) => /^COPY\s/i.test(line))) {
      expect(line).toContain("--chown=root:root");
    }
    const text = joined(runtime);
    expect(text).not.toContain("--chown=bun");

    const build = joined(all[0]!);
    const readOnly = /^RUN chmod -R a-w (.+)$/m.exec(build)![1]!.split(" ")
      .map((path) => new Bun.Glob(path.startsWith("/") ? path : `/app/${path}`));
    for (const { source } of copies(runtime)) {
      const parents = source.split("/").map((_, index, parts) => parts.slice(0, index + 1).join("/"));
      const covered = parents.some((path) => readOnly.some((glob) => glob.match(path)));
      expect({ source, covered }).toEqual({ source, covered: true });
    }
    expect(build.indexOf("RUN chmod -R a-w")).toBeGreaterThan(build.lastIndexOf("-delete"));

    expect(text.split("\n").filter((line) => line.startsWith("RUN "))).toEqual([
      "RUN bun install --production --frozen-lockfile --filter @betteroffice/wopi && find /app ! -type l -perm /222 -exec chmod a-w {} +",
      "RUN find /app -type d -perm /222 -exec chmod a-w {} + && mkdir -p /data && chown bun:bun /data",
    ]);
    expect(text).toMatch(/^USER bun$/m);
    const directories = text.indexOf("RUN find /app -type d");
    expect(text.lastIndexOf("\nCOPY ")).toBeLessThan(directories);
    expect(directories).toBeLessThan(text.indexOf("\nUSER bun\n"));
  });

  test("the image leaves out the uncompressed font sources", () => {
    expect(stages(readDockerfile())[0]).toContain('RUN find /app/packages/fonts/assets -name "*.ttf" -delete');
  });

  test("runtime stage is non-root with port, volume, proof key default and healthcheck", () => {
    const source = readDockerfile();
    const all = stages(source);
    const runtime = all[all.length - 1]!.join("\n");
    expect(runtime).toMatch(/^EXPOSE 3000$/m);
    expect(runtime).toMatch(/^VOLUME \[?["']?\/data/m);
    expect(runtime).toContain("WOPI_PROOF_KEY_FILE=/data/proof-key.pem");
    expect(runtime).toMatch(/^HEALTHCHECK[\s\S]*\/healthz/m);
    expect(runtime).toMatch(/^USER (?!root\b|0\b)\S+$/m);
    expect(runtime).toContain("apps/wopi/src/server.ts");
    expect(runtime.toLowerCase()).not.toContain("access_token=");
  });

  test("dockerignore excludes generated wasm, secrets and fixture trees", () => {
    const lines = readFileSync(join(repoRoot, ".dockerignore"), "utf8")
      .split("\n")
      .map((line) => line.trim());
    for (const entry of [
      "packages/*/src/wasm/generated/**",
      "**/.env",
      "**/.env.*",
      "**/.dev.vars",
      "**/.next",
      "**/.open-next",
      "**/.wrangler",
      "**/.cargo-target",
      "fuzz",
      "data",
      "apps/wopi/data",
      "crates/*/tests/fixtures/**",
    ]) {
      expect(lines).toContain(entry);
    }
  });

  test("no em or en dashes", () => {
    const source = readDockerfile();
    expect(source.includes("\u2014")).toBe(false);
    expect(source.includes("\u2013")).toBe(false);
  });
});
