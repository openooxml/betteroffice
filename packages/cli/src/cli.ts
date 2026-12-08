#!/usr/bin/env node
import { realpathSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import manifest from '../package.json';
import { binaryOutput, formats, help, parseCommand } from './args';
import { captureDiagnostics, paint, writeLine } from './diagnostics';
import { failure } from './errors';
import { nameOf, prepareOutput, readBatch, readInput, writeOutput } from './io';
import { oneLine, table, type Presentation } from './presentation';
import { readDocument } from './read';
import { writeDocument } from './write';

const loadAgents = () => import('@betteroffice/agents');
type LoadAgents = typeof loadAgents;

export async function run(args: string[], load: LoadAgents = loadAgents): Promise<number> {
  const modeArgs = args.slice(0, args.includes('--') ? args.indexOf('--') : args.length);
  const json = modeArgs.includes('--json');
  const quiet = modeArgs.includes('--quiet');
  const noColor = modeArgs.includes('--no-color');
  const stdout = process.stdout;
  const stderr = process.stderr;
  const print = (line: string) => writeLine(value => stdout.write(value), line);
  const report = (line: string) => writeLine(value => stderr.write(value), line);
  const present = (result: Presentation) => print(json ? JSON.stringify(result.json) : result.human);
  try {
    const { result, diagnostics } = await captureDiagnostics(async () => {
      const command = parseCommand(args);
      if (command.action === 'help') return { kind: 'plain', human: help('command' in command ? command.command : undefined) } as const;
      if (command.action === 'version') return { kind: 'plain', human: manifest.version } as const;
      const agents = await load();
      if (command.action === 'engines') {
        const items = [];
        for (const format of formats) items.push(await agents.engineInfo(format, command.engine));
        return { kind: 'read', json: { items }, human: table([['format', 'engine', 'version'], ...items.map(item => [item.format, item.engine, item.version])]) } as const;
      }

      const [file] = command.operands;
      const input = await readInput(file);
      const detected = agents.detectFormat(input.bytes) ?? undefined;
      const format = command.format ?? detected;
      const options = command.values;
      const output = format && binaryOutput(command.command)
        ? await prepareOutput(options['in-place'] ? file : options.output!, input.source,
          { format, force: options.force, inPlace: options['in-place'], render: command.command === 'render' })
        : undefined;
      const batch = command.command === 'edit' ? await readBatch(options.edits!) : undefined;
      const name = nameOf(file);
      const engine = command.engine;
      const document = command.command === 'render' && format === 'docx' && detected === format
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
        await new Promise<void>((resolve, reject) => stdout.write(result.bytes, error => error ? reject(error) : resolve()));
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
      if (result.kind === 'plain') print(result.human);
      else present(result);
    }
    return 0;
  } catch (error) {
    const { code, message, details, exitCode } = failure(error);
    if (json) report(JSON.stringify({ code, message, details }));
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
