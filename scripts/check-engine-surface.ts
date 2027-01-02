#!/usr/bin/env bun
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { docxQueryWasmOnly, docxWasmOnly, pptxWasmOnly } from "../bindings/native-extras";

export interface ParamInfo {
  type: string;
  optional: boolean;
  name?: string;
}

export interface ParseOptions {
  /** Keep each parameter's declared name. */
  paramNames?: boolean;
}

export interface MemberInfo {
  kind: "static" | "getter" | "method" | "constructor";
  name: string;
  params: ParamInfo[];
  returnType: string;
}

export interface Surface {
  classes: Map<string, Map<string, MemberInfo>>;
  functions: Map<string, MemberInfo>;
  consts: Set<string>;
}

interface FormatConfig {
  wasm: string;
  native: string;
  pending: string[];
}

export const FORMATS: Record<string, FormatConfig> = {
  xlsx: {
    wasm: "packages/xlsx/src/wasm/generated/xlsx_wasm.d.ts",
    native: "bindings/xlsx-native/index.d.ts",
    pending: [],
  },
  docx: {
    wasm: "packages/docx/src/wasm/generated/edit/docx_edit.d.ts",
    native: "bindings/docx-native/index.d.ts",
    pending: Object.keys(docxWasmOnly).map((path) =>
      path.includes(".") ? path.replace(".prototype.", ".") : `function ${path}`,
    ),
  },
  "docx-parse": {
    wasm: "packages/docx/src/wasm/generated/parse/docx_parse.d.ts",
    native: "bindings/docx-native/index.d.ts",
    pending: [],
  },
  "docx-query": {
    wasm: "packages/docx/src/wasm/generated/query/docx_query.d.ts",
    native: "bindings/docx-native/index.d.ts",
    pending: Object.keys(docxQueryWasmOnly).map((name) => `function ${name}`),
  },
  "docx-opc": {
    wasm: "packages/docx/src/wasm/generated/opc/ooxml_opc.d.ts",
    native: "bindings/docx-native/index.d.ts",
    pending: [],
  },
  "pptx-preflight": {
    wasm: "packages/pptx/src/wasm/generated/preflight/pptx_preflight.d.ts",
    native: "bindings/pptx-native/index.d.ts",
    pending: [],
  },
  "xlsx-preflight": {
    wasm: "packages/xlsx/src/wasm/generated/preflight/xlsx_preflight.d.ts",
    native: "bindings/xlsx-native/index.d.ts",
    pending: [],
  },
  "docx-preflight": {
    wasm: "packages/docx/src/wasm/generated/preflight/docx_preflight.d.ts",
    native: "bindings/docx-native/index.d.ts",
    pending: [],
  },
  pptx: {
    wasm: "packages/pptx/src/wasm/generated/pptx_wasm.d.ts",
    native: "bindings/pptx-native/index.d.ts",
    pending: Object.keys(pptxWasmOnly).map((path) => path.replace(".prototype.", ".")),
  },
  "pptx-metafile": {
    wasm: "packages/pptx/src/wasm/generated/metafile_svg_wasm.d.ts",
    native: "bindings/pptx-native/index.d.ts",
    pending: ["MetafileConverter"],
  },
};

const IGNORED_FUNCTIONS = new Set([
  "free",
  "initSync",
  "default",
  "__wbg_init",
]);

function splitTopLevel(input: string, separator: string): string[] {
  const parts: string[] = [];
  let depth = 0;
  let angle = 0;
  let current = "";
  for (const ch of input) {
    if (ch === "(" || ch === "[" || ch === "{") depth += 1;
    if (ch === ")" || ch === "]" || ch === "}") depth -= 1;
    if (ch === "<") angle += 1;
    if (ch === ">" && angle > 0) angle -= 1;
    if (ch === separator && depth === 0 && angle === 0) {
      parts.push(current);
      current = "";
    } else {
      current += ch;
    }
  }
  if (current.trim() !== "" || parts.length > 0) parts.push(current);
  return parts;
}

export function normalizeType(raw: string): string {
  let type = raw.trim().replace(/\s+/g, " ");
  type = type.replace(/\bBuffer\b/g, "Uint8Array");
  if (type.includes("|")) {
    const parts = splitTopLevel(type, "|")
      .map((part) => part.trim())
      .filter((part) => part !== "null" && part !== "");
    const deduped: string[] = [];
    for (const part of parts) {
      if (!deduped.includes(part)) deduped.push(part);
    }
    return deduped.join(" | ");
  }
  return type;
}

function normalizeParamType(raw: string, optional: boolean): string {
  let type = normalizeType(raw);
  if (optional && type.includes("|")) {
    const parts = splitTopLevel(type, "|")
      .map((part) => part.trim())
      .filter((part) => part !== "undefined" && part !== "null");
    type = parts.join(" | ");
  }
  return type;
}

export function parseParams(raw: string, options: ParseOptions = {}): ParamInfo[] {
  const trimmed = raw.trim();
  if (trimmed === "") return [];
  return splitTopLevel(trimmed, ",").map((part) => {
    const item = part.trim();
    const colon = item.indexOf(":");
    if (colon === -1) return { type: normalizeType(item), optional: false };
    const namePart = item.slice(0, colon).trim();
    const optional = namePart.endsWith("?");
    const typeRaw = item.slice(colon + 1).trim();
    const param: ParamInfo = { type: normalizeParamType(typeRaw, optional), optional };
    if (options.paramNames) param.name = namePart.replace(/^\.\.\./, "").replace(/\?$/, "");
    return param;
  });
}

function findClassBodies(text: string): Map<string, string> {
  const bodies = new Map<string, string>();
  const classRe = /(?:export\s+)?(?:declare\s+)?class\s+(\w+)\s*\{/g;
  let match: RegExpExecArray | null;
  while ((match = classRe.exec(text)) !== null) {
    const name = match[1];
    let depth = 1;
    let index = classRe.lastIndex;
    const start = index;
    while (index < text.length && depth > 0) {
      if (text[index] === "{") depth += 1;
      if (text[index] === "}") depth -= 1;
      index += 1;
    }
    bodies.set(name, text.slice(start, index - 1));
    classRe.lastIndex = index;
  }
  return bodies;
}

function parseMember(declaration: string, options: ParseOptions): MemberInfo | null {
  let item = declaration.trim().replace(/\s+/g, " ");
  if (item === "") return null;
  if (item.startsWith("[Symbol.dispose]")) return null;
  if (/^(private|protected)\s+constructor\b/.test(item)) return null;
  const constructor = /^(?:public\s+)?constructor\s*\((.*)\)$/.exec(item);
  if (constructor) {
    return {
      kind: "constructor",
      name: "constructor",
      params: parseParams(constructor[1], options),
      returnType: "void",
    };
  }
  let kind: MemberInfo["kind"] = "method";
  if (item.startsWith("static ")) {
    kind = "static";
    item = item.slice("static ".length).trim();
  }
  if (item.startsWith("get ")) {
    const getter = /^get\s+(\w+)\s*\(\s*\)\s*:\s*(.+)$/.exec(item);
    if (!getter) return null;
    return { kind: "getter", name: getter[1], params: [], returnType: normalizeType(getter[2]) };
  }
  if (item.startsWith("readonly ")) {
    const readonlyMatch = /^readonly\s+(\w+)\s*:\s*(.+)$/.exec(item);
    if (!readonlyMatch) return null;
    return {
      kind: "getter",
      name: readonlyMatch[1],
      params: [],
      returnType: normalizeType(readonlyMatch[2]),
    };
  }
  const method = /^(\w+)\s*\((.*)\)\s*(?::\s*(.+))?$/.exec(item);
  if (!method) return null;
  return {
    kind,
    name: method[1],
    params: parseParams(method[2], options),
    returnType: normalizeType(method[3] ?? "void"),
  };
}

export function parseSurface(text: string, options: ParseOptions = {}): Surface {
  const withoutComments = text.replace(/\/\*[\s\S]*?\*\//g, " ").replace(/\/\/.*$/gm, " ");
  const classes = new Map<string, Map<string, MemberInfo>>();
  for (const [className, body] of findClassBodies(withoutComments)) {
    const members = new Map<string, MemberInfo>();
    for (const rawDecl of splitTopLevel(body, ";").flatMap((part) => splitTopLevel(part, "\n"))) {
      const member = parseMember(rawDecl, options);
      if (member) members.set(member.name, member);
    }
    classes.set(className, members);
  }
  let topLevel = withoutComments;
  for (const [, body] of findClassBodies(withoutComments)) {
    topLevel = topLevel.replace(body, " ");
  }
  topLevel = topLevel.replace(/(?:export\s+)?(?:declare\s+)?class\s+\w+\s*\{\s*\}/g, " ");
  const functions = new Map<string, MemberInfo>();
  const fnRe = /export\s+(?:declare\s+)?function\s+(\w+)\s*\(([^)]*)\)\s*:\s*([^;\n]+)[;\n]/g;
  let fnMatch: RegExpExecArray | null;
  while ((fnMatch = fnRe.exec(topLevel)) !== null) {
    const name = fnMatch[1];
    if (IGNORED_FUNCTIONS.has(name) || name.startsWith("__wbg")) continue;
    functions.set(name, {
      kind: "method",
      name,
      params: parseParams(fnMatch[2], options),
      returnType: normalizeType(fnMatch[3]),
    });
  }
  const defaultRe = /export\s+default\s+function\s+(\w+)/;
  if (defaultRe.test(topLevel)) {
    // default init is ignored by contract
  }
  const consts = new Set([...topLevel.matchAll(/export\s+(?:declare\s+)?const\s+(\w+)/g)].map((match) => match[1]!));
  return { classes, functions, consts };
}

function describe(member: MemberInfo): string {
  const prefix = member.kind === "static" ? "static " : member.kind === "getter" ? "get " : "";
  const params = member.params
    .map((param) => param.optional ? `${param.type} (optional)` : param.type)
    .join(", ");
  return `${prefix}${member.name}(${params}): ${member.returnType}`;
}

export function compareSurfaces(
  wasm: Surface,
  native: Surface,
  classNames: string[],
  pending: readonly string[] = [],
): string[] {
  const skipped = new Set(pending);
  const problems: string[] = [];
  for (const item of skipped) {
    const [owner, member] = item.startsWith("function ")
      ? [undefined, item.slice("function ".length)]
      : item.split(".", 2);
    const inWasm = owner === undefined
      ? wasm.functions.has(member)
      : member === undefined ? wasm.classes.has(owner) : wasm.classes.get(owner)?.has(member);
    const inNative = owner === undefined
      ? native.functions.has(member)
      : member === undefined
        ? native.classes.has(owner)
        : native.classes.get(owner)?.has(member);
    if (!inWasm && !(owner === undefined && IGNORED_FUNCTIONS.has(member))) {
      problems.push(`${item}: pending but not in the wasm surface`);
    } else if (inNative) {
      problems.push(`${item}: pending but available natively; remove it from pending`);
    }
  }
  for (const className of classNames) {
    if (skipped.has(className)) continue;
    const wasmClass = wasm.classes.get(className);
    const nativeClass = native.classes.get(className);
    if (!wasmClass) {
      problems.push(`wasm class ${className} not found`);
      continue;
    }
    if (!nativeClass) {
      problems.push(`native class ${className} is missing`);
      continue;
    }
    if (
      !skipped.has(`${className}.constructor`)
      && !wasmClass.has("constructor") && nativeClass.has("constructor")
    ) {
      problems.push(`${className}.constructor: public constructor is only available natively`);
    }
    for (const [name, expected] of wasmClass) {
      if (skipped.has(`${className}.${name}`)) continue;
      const actual = nativeClass.get(name);
      if (!actual) {
        problems.push(`${className}.${name}: missing natively (wasm: ${describe(expected)})`);
        continue;
      }
      if (actual.kind !== expected.kind) {
        problems.push(
          `${className}.${name}: kind mismatch wasm ${expected.kind}, native ${actual.kind} (${describe(expected)} vs ${describe(actual)})`,
        );
        continue;
      }
      if (actual.params.length !== expected.params.length) {
        problems.push(
          `${className}.${name}: arity mismatch wasm ${expected.params.length}, native ${actual.params.length} (${describe(expected)} vs ${describe(actual)})`,
        );
        continue;
      }
      if (expected.params.some((param, index) => param.optional !== actual.params[index].optional)) {
        problems.push(
          `${className}.${name}: parameter optionality mismatch (${describe(expected)} vs ${describe(actual)})`,
        );
        continue;
      }
      const paramsMismatch = expected.params.some(
        (param, index) => param.type !== actual.params[index].type,
      );
      if (paramsMismatch) {
        problems.push(
          `${className}.${name}: parameter types mismatch (${describe(expected)} vs ${describe(actual)})`,
        );
        continue;
      }
      if (actual.returnType !== expected.returnType) {
        problems.push(
          `${className}.${name}: return type mismatch (${describe(expected)} vs ${describe(actual)})`,
        );
      }
    }
  }
  for (const [name, expected] of wasm.functions) {
    if (IGNORED_FUNCTIONS.has(name) || skipped.has(`function ${name}`)) continue;
    const actual = native.functions.get(name);
    if (!actual) {
      problems.push(`function ${name}: missing natively (wasm: ${describe(expected)})`);
      continue;
    }
    if (actual.params.length !== expected.params.length) {
      problems.push(
        `function ${name}: arity mismatch wasm ${expected.params.length}, native ${actual.params.length} (${describe(expected)} vs ${describe(actual)})`,
      );
      continue;
    }
    if (expected.params.some((param, index) => param.optional !== actual.params[index].optional)) {
      problems.push(
        `function ${name}: parameter optionality mismatch (${describe(expected)} vs ${describe(actual)})`,
      );
      continue;
    }
    const paramsMismatch = expected.params.some(
      (param, index) => param.type !== actual.params[index].type,
    );
    if (paramsMismatch) {
      problems.push(
        `function ${name}: parameter types mismatch (${describe(expected)} vs ${describe(actual)})`,
      );
      continue;
    }
    if (actual.returnType !== expected.returnType) {
      problems.push(
        `function ${name}: return type mismatch (${describe(expected)} vs ${describe(actual)})`,
      );
    }
  }
  return problems;
}

function main(): void {
  const format = process.argv[2];
  if (!format || !FORMATS[format]) {
    console.error(`usage: bun scripts/check-engine-surface.ts <${Object.keys(FORMATS).join("|")}>`);
    process.exit(2);
  }
  const config = FORMATS[format];
  const root = join(import.meta.dir, "..");
  const wasmText = readFileSync(join(root, config.wasm), "utf8");
  const nativeText = readFileSync(join(root, config.native), "utf8");
  const wasmSurface = parseSurface(wasmText);
  const problems = compareSurfaces(
    wasmSurface, parseSurface(nativeText), [...wasmSurface.classes.keys()], config.pending,
  );
  if (config.pending.length > 0) {
    console.log(`engine surface pending for ${format} (${config.pending.length}):`);
    for (const item of config.pending) console.log(`  - ${item}`);
  }
  if (problems.length > 0) {
    console.error(`engine surface mismatch for ${format}:`);
    for (const problem of problems) console.error(`  - ${problem}`);
    process.exit(1);
  }
  console.log(`engine surface ok for ${format}`);
}

if (import.meta.main) main();
