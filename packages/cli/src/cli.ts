#!/usr/bin/env node
import { realpathSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import manifest from '../package.json';
import { binaryOutput, fileFormat, formats, help, helpJson, parseCommand, parseOptions, validateDocumentOptions } from './args';
import { captureDiagnostics, paint, writeLine, writeStderr, writeStdout } from './diagnostics';
import { CliError, failure, usage } from './errors';
import { nameOf, prepareOutput, readBatch, readInput, writeOutput } from './io';
import { oneLine, table, type Presentation } from './presentation';
import { readDocument } from './read';
import { writeDocument } from './write';

const loadAgents = () => import('@betteroffice/agents');
type LoadAgents = typeof loadAgents;

export async function run(args: string[], load: LoadAgents = loadAgents): Promise<number> {
  let json = false;
  let noColor = false;
  const stderr = process.stderr;
  const print = (line: string) => writeLine(writeStdout, line);
  const report = (line: string) => writeLine(writeStderr, line);
  const present = (result: Presentation) => print(json ? JSON.stringify(result.json) : result.human);
  try {
    const { parsed, error, mode } = parseOptions(args);
    json = mode.json;
    noColor = mode.noColor;
    const { quiet } = mode;
    if (!parsed) usage(error);
    const command = parseCommand(parsed);
    if (command.action === 'help') {
      const name = 'command' in command ? command.command : undefined;
      present({ human: help(name), json: helpJson(name) });
      return 0;
    }
    if (command.action === 'version') {
      present({ human: manifest.version, json: { version: manifest.version } });
      return 0;
    }
    const { result, diagnostics } = await captureDiagnostics(async () => {
      if (command.action === 'engines') {
        const agents = await load();
        const items = [];
        for (const format of formats) items.push(await agents.engineInfo(format, command.engine));
        return { kind: 'read', json: { items }, human: table([['format', 'engine', 'version'], ...items.map(item => [item.format, item.engine, item.version])]) } as const;
      }

      const [file] = command.operands;
      const options = command.values;
      const specified = command.format ?? fileFormat(file);
      if (specified) validateDocumentOptions(command, specified);
      const input = await readInput(file, { inPlace: options['in-place'] });
      if (!specified && file !== '-') throw new CliError('UNSUPPORTED_FORMAT', 'Use a .docx, .xlsx, or .pptx file or specify --format.');
      const agents = await load();
      const format = specified ?? agents.detectFormat(input.bytes);
      if (!format) throw new CliError('UNSUPPORTED_FORMAT', 'Expected a DOCX, XLSX, or PPTX package.');
      if (!specified) validateDocumentOptions(command, format);
      const output = binaryOutput(command.command)
        ? await prepareOutput(options['in-place'] ? file : options.output!, input.source,
          { format, inputPath: file, force: options.force, inPlace: options['in-place'], render: command.command === 'render' })
        : undefined;
      const batch = command.command === 'edit' ? await readBatch(options.edits!) : undefined;
      const name = nameOf(file);
      const engine = command.engine;
      const document = command.command === 'render' && format === 'docx'
        ? await agents.openDocx(input.bytes, { name, engine, renderer: (await import('@betteroffice/agents/render')).renderDocxPage })
        : await agents.openDocument(input.bytes, { name, engine, format });
      try {
        if (!output) return { kind: 'read', ...await readDocument(document, command, options) } as const;
        const { bytes, warnings, summary } = await writeDocument(document, command, options, batch);
        return { kind: 'write', output, bytes, warnings, summary } as const;
      } finally {
        document.close();
      }
    }, quiet);

    if (result.kind === 'write') {
      if (result.output.path === '-') {
        await new Promise<void>((resolve, reject) => writeStdout(result.bytes, error => error ? reject(error) : resolve()));
      } else {
        await writeOutput(result.output, result.bytes);
      }
      if (!quiet) {
        report(diagnostics);
        for (const warning of result.warnings) report(warning);
        if (result.summary) report(paint(oneLine(result.summary), 32, stderr, noColor));
      }
    } else {
      if (!quiet) report(diagnostics);
      if (!quiet && !json && 'warning' in result && result.warning) report(result.warning);
      present(result);
    }
    return 0;
  } catch (error) {
    const { code, message, details, exitCode } = failure(error);
    if (code === 'OUTPUT_SYMLINK') report(oneLine(message));
    else if (json) report(JSON.stringify({ code, message, details }));
    else report(`${oneLine(message).replace(/ +/g, ' ').trim()} (${paint(code, 31, stderr, noColor)})`);
    return exitCode;
  }
}

function invoked() {
  if (import.meta.main) return true;
  if (!process.argv[1]) return false;
  try {
    return realpathSync(process.argv[1]) === realpathSync(fileURLToPath(import.meta.url));
  } catch {
    return false;
  }
}

if (invoked()) process.exitCode = await run(process.argv.slice(2));
