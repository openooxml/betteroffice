import { describe, expect, test } from 'bun:test';
import { readdirSync, readFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import ts from 'typescript';

const root = resolve(import.meta.dir, '..');
const npm = join(root, 'packages/agents/src');
const crate = join(root, 'crates/betteroffice-agents/src');

const noEdit = 'a direct edit, which the crate has no method for yet';
const noRead = 'a read that the crate has no method for yet';
const inVerify = 'in the report of `verify` in the crate';
const ofTools = 'used by the tools of the package';
const ofEditor = 'for the editor of an attached document';
const ofPrototype = { close: 'a value of Rust is dropped', exportMarkdown: noRead, list: noRead, overview: noRead };
const ofEngine = (...names: string[]) => Object.fromEntries(names.map(name => [name, 'the document of the engine']));
const notInNpm = (...names: string[]) => Object.fromEntries(names.map(name => [name, 'not in the npm package yet']));
const each = (reason: string, ...names: string[]) => Object.fromEntries(names.map(name => [name, reason]));
const inEveryFormat = [
  'comments', 'dryRun', 'check', 'checkpoint', 'restore', 'discardCheckpoint', 'changesSince',
  'readFrom', 'anchorAt', 'hitTest', 'renderAround', 'renderLabeled', 'renderChange',
];

/**
 * Where each format has its methods and steps in `@betteroffice/agents`, and the names that one side
 * has alone, each with its reason. Everything else has one name in both.
 */
const formats: Record<string, Format> = {
  Docx: {
    classes: [['document.ts', 'DocxAgentDocument']],
    steps: 'docx-schema.ts',
    onlyNpm: {
      ...ofPrototype,
      readRuns: noRead,
      ...each(
        noEdit,
        'edit', 'addComment', 'deleteComment', 'replaceCommentText', 'replyComment', 'resolveComment',
        'deleteParagraph', 'insertParagraphs', 'setParagraphStyle', 'setRuns', 'setLanguage', 'formatText',
        'insertSectionBreak', 'setSection', 'insertTable', 'insertTableRow', 'deleteTableRow', 'mergeCells',
      ),
      ...each(ofEditor, 'proposeAsync', 'rejectAsync', 'discardAsync'),
      ...each(inVerify, 'exportKeptUnchanged', 'exportStructureDropped'),
    },
    onlyCrate: {
      ...ofEngine('document', 'documentMut', 'intoDocument'),
      ...notInNpm(...inEveryFormat, 'locate'),
      outline: 'headings, tables and pictures; the npm package has `overview` and `list`',
    },
  },
  Xlsx: {
    classes: [['xlsx.ts', 'XlsxAgentWorkbook'], ['prototype.ts', 'PrototypeDocument']],
    onlyNpm: {
      ...ofPrototype,
      ...each(
        noRead,
        'readCells', 'listCharts', 'readChartText', 'listConditionalFormats', 'readConditionalFormatFormula',
        'listDefinedNames', 'previewRange', 'render',
      ),
      ...each(
        noEdit,
        'writeRanges', 'formatRanges', 'sortRange', 'findReplace', 'setAutoFilter', 'editGrid', 'editSheets',
        'editDefinedNames', 'editConditionalFormats', 'editCharts',
      ),
      ...each(
        ofTools,
        'adoptSheets', 'catalog', 'checkProtectedSheets', 'checkVersion', 'invalidateCells', 'resolveSheet',
        'translateFormulas',
      ),
      propose: 'refuses in workbooks, which have `proposeCells`',
    },
    onlyCrate: {
      ...ofEngine('workbook', 'workbookMut', 'intoWorkbook'),
      ...notInNpm(...inEveryFormat, 'acceptAttributed', 'compare', 'replyComment', 'resolveComment'),
    },
  },
  Pptx: {
    classes: [['pptx.ts', 'PptxAgentPresentation'], ['prototype.ts', 'PrototypeDocument']],
    steps: 'pptx-schema.ts',
    onlyNpm: {
      ...ofPrototype,
      ...each(noRead, 'readSlide', 'render', 'preview'),
      ...each(
        noEdit,
        'edit', 'addComment', 'findReplace', 'replaceText', 'setParagraphs', 'setNotes', 'addSlide', 'deleteSlide',
        'duplicateSlide', 'moveSlide', 'setSlideLayout', 'addShape', 'addTextBox', 'addImage', 'insertTableRow',
        'deleteTableRow', 'insertTableColumn', 'deleteTableColumn',
      ),
    },
    onlyCrate: {
      ...ofEngine('presentation', 'presentationMut', 'intoPresentation'),
      ...notInNpm(...inEveryFormat, 'acceptAttributed', 'compare', 'locate'),
    },
  },
};

interface Format {
  classes: [file: string, name: string][];
  steps?: string;
  onlyNpm: Record<string, string>;
  onlyCrate: Record<string, string>;
}

const camel = (name: string) => name.replace(/_([a-z])/g, (_, letter: string) => letter.toUpperCase());

const parsed = (file: string) =>
  ts.createSourceFile(file, readFileSync(join(npm, file), 'utf8'), ts.ScriptTarget.Latest, true);

/** The name of what a caller can call: a method, or a property that holds a function. */
function called(member: ts.ClassElement | ts.ParameterDeclaration): string | undefined {
  const hidden = ts.ModifierFlags.Private | ts.ModifierFlags.Protected | ts.ModifierFlags.Static;
  if (ts.getCombinedModifierFlags(member) & hidden) return;
  if (ts.getJSDocTags(member).some(tag => tag.tagName.text === 'internal')) return;
  if (!member.name || !ts.isIdentifier(member.name)) return;
  if (ts.isMethodDeclaration(member)) return member.name.text;
  if (!ts.isPropertyDeclaration(member) && !ts.isParameter(member)) return;
  const { initializer, type } = member;
  const held = initializer && (ts.isArrowFunction(initializer) || ts.isFunctionExpression(initializer));
  return held || (type && ts.isFunctionTypeNode(type)) ? member.name.text : undefined;
}

/** The public methods of a class, and the steps its `edit` takes. */
function npmNames({ classes, steps }: Format): Set<string> {
  const names = new Set<string>();
  const add = (name?: string) => name && names.add(name);
  for (const [file, name] of classes) {
    const found = parsed(file).statements.find(
      (node): node is ts.ClassDeclaration => ts.isClassDeclaration(node) && node.name?.text === name,
    );
    if (!found) throw new Error(`${file} has no class ${name}`);
    for (const member of found.members) {
      if (!ts.isConstructorDeclaration(member)) add(called(member));
      else member.parameters.filter(one => ts.isParameterPropertyDeclaration(one, member)).forEach(one => add(called(one)));
    }
  }
  const visit = (node: ts.Node) => {
    if (ts.isPropertyAssignment(node) && node.name.getText() === 'op' && ts.isCallExpression(node.initializer)) {
      const [step] = node.initializer.arguments;
      if (!step || !ts.isStringLiteralLike(step)) throw new Error(`no name in ${node.getText()}`);
      add(camel(step.text));
    }
    ts.forEachChild(node, visit);
  };
  if (steps) visit(parsed(steps));
  return names;
}

function crateNames(format: string): Set<string> {
  const names = new Set<string>();
  const files = readdirSync(crate, { recursive: true, encoding: 'utf8' }).filter(file => file.endsWith('.rs'));
  for (const file of files) {
    const source = readFileSync(join(crate, file), 'utf8');
    const own = new RegExp(`^impl (?:\\w+::)*${format}Agent\\w+ \\{\\n([\\s\\S]*?)^\\}`, 'gm');
    for (const [, body] of source.matchAll(own)) {
      for (const [, name] of body!.matchAll(/^ {4}pub fn (\w+)/gm)) names.add(camel(name!));
    }
  }
  return names;
}

describe('the Rust crate and the npm package for agents', () => {
  for (const [format, where] of Object.entries(formats)) {
    const [inNpm, inCrate] = [npmNames(where), crateNames(format)];
    const alone = (one: Set<string>, other: Set<string>) => [...one].filter(name => !other.has(name)).sort();

    test(`${format}: both are read`, () => {
      expect(inNpm.has('grep') && inCrate.has('grep')).toBe(true);
      expect(inCrate.size).toBeGreaterThan(20);
    });

    test(`${format}: a name that one side has alone is listed with its reason, and no other`, () => {
      expect(alone(inNpm, inCrate)).toEqual(Object.keys(where.onlyNpm).sort());
      expect(alone(inCrate, inNpm)).toEqual(Object.keys(where.onlyCrate).sort());
    });
  }
});
