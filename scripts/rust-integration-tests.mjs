import { spawnSync } from 'node:child_process';
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

export function testExecutables(messages) {
  return messages.filter((message) =>
    message.reason === 'compiler-artifact' && message.executable && message.profile?.test === true
  );
}

export function integrationArgs(today) {
  const names = (kind) => {
    const targets = today.filter(({ target }) => target.kind.includes(kind));
    return [...new Set(targets.map(({ target }) => target.name))].sort();
  };
  const tests = names('test');
  if (!tests.length) throw new Error('cargo test found no integration tests');
  return [
    ...tests.flatMap((name) => ['--test', name]),
    ...names('example').flatMap((name) => ['--example', name]),
  ];
}

function identity({ package_id, target, executable }) {
  return JSON.stringify([package_id, target.kind, target.name, executable]);
}

export function checkCoverage(today, unit, integration) {
  const expected = new Set(today.map(identity));
  const units = new Set(unit.map(identity));
  const integrations = new Set(integration.map(identity));
  const errors = [];
  if (!expected.size) errors.push('cargo test built no test executables');
  if (!integrations.size) errors.push('The integration job built no test executables');
  for (const key of expected) {
    if (!units.has(key) && !integrations.has(key)) errors.push(`In neither job: ${key}`);
    if (units.has(key) && integrations.has(key)) errors.push(`In both jobs: ${key}`);
  }
  for (const key of units) if (!expected.has(key)) errors.push(`Extra unit executable: ${key}`);
  for (const key of integrations) if (!expected.has(key)) errors.push(`Extra integration executable: ${key}`);
  if (errors.length) throw new Error(errors.join('\n'));
}

export function skippedTests(metadata, today) {
  const built = new Set(today
    .filter(({ target }) => target.kind.includes('test'))
    .map(({ package_id, target }) => JSON.stringify([package_id, target.name])));
  const skipped = [];
  for (const pkg of metadata.packages) {
    for (const target of pkg.targets) {
      if (!target.test || !target.kind.includes('test') || built.has(JSON.stringify([pkg.id, target.name]))) continue;
      skipped.push({ pkg: pkg.name, name: target.name, required: target['required-features'] ?? [] });
    }
  }
  return skipped;
}

function testCommand(command) {
  const [cargo, subcommand, ...words] = command.trim().split(/\s+/);
  if (cargo !== 'cargo' || subcommand !== 'test') return null;
  const values = { '-p': [], '--test': [], '--features': [] };
  let all = false;
  for (let index = 0; index < words.length; index++) {
    const word = words[index];
    if (word === '--all-features') all = true;
    else if (Object.hasOwn(values, word) && /^\w[\w/,-]*$/.test(words[index + 1] ?? '')) values[word].push(words[++index]);
    else if (word !== '--locked') return null;
  }
  const features = values['--features'].flatMap((value) => value.split(','));
  return { packages: values['-p'], tests: values['--test'], features, all };
}

function featureCommands(workflow) {
  const commands = [];
  let optional = false;
  let runIndent = null;
  for (const line of workflow.split(/\r?\n/)) {
    const job = line.match(/^  ([\w-]+):/);
    if (job) optional = /^rust-features(?:-|$)/.test(job[1]);
    if (!optional || !line.trim()) continue;
    const run = line.match(/^(\s+(?:- )?)run:\s*(.*)$/);
    if (runIndent !== null && line.search(/\S/) <= runIndent) runIndent = null;
    if (run && /^[|>]/.test(run[2])) runIndent = run[1].length;
    const command = run ? run[2].replace(/^(['"])(.*)\1$/, '$2') : runIndent !== null ? line.trim() : '';
    const parsed = testCommand(command);
    if (parsed) commands.push(parsed);
  }
  return commands;
}

export function checkOptionalFeatures(skipped, workflow) {
  const commands = featureCommands(workflow);
  const errors = [];
  for (const { pkg, name, required } of skipped) {
    if (!required.length) {
      errors.push(`cargo test skipped ${pkg} --test ${name} without required-features`);
    } else if (!commands.some((command) =>
      command.packages.includes(pkg) && command.tests.includes(name) &&
      (command.all || required.every((feature) => command.features.includes(feature)))
    )) {
      errors.push(`Missing optional feature coverage: cargo test -p ${pkg} --test ${name} --features ${required.join(',')}`);
    }
  }
  if (errors.length) throw new Error(errors.join('\n'));
}

function cargo(args, capture = true) {
  const result = spawnSync('cargo', args, {
    encoding: 'utf8',
    stdio: capture ? ['inherit', 'pipe', 'inherit'] : 'inherit',
    maxBuffer: 256 * 1024 * 1024,
  });
  if (result.error) throw result.error;
  if (result.status !== 0) process.exitCode = result.status ?? 1;
  return result;
}

function discover(args) {
  const { stdout, status, signal } = cargo(['test', ...args, '--no-run', '--message-format=json']);
  const messages = stdout.split('\n').filter((line) => line.startsWith('{')).map(JSON.parse);
  for (const { reason, message } of messages) {
    if (reason === 'compiler-message' && message.level.startsWith('error')) {
      console.error(message.rendered ?? message.message);
    }
  }
  if (status !== 0) throw new Error(`cargo test --no-run failed (${signal ?? status})`);
  return testExecutables(messages);
}

function main() {
  const today = discover([]);
  const args = integrationArgs(today);
  const unit = discover(['--lib', '--bins']);
  const integration = discover(args);
  checkCoverage(today, unit, integration);

  const metadata = cargo(['metadata', '--no-deps', '--format-version', '1']);
  if (metadata.status !== 0) throw new Error(`cargo metadata failed (${metadata.signal ?? metadata.status})`);
  const skipped = skippedTests(JSON.parse(metadata.stdout), today);
  for (const { pkg, name, required } of skipped) {
    console.log(`Skipped by cargo test: ${pkg} --test ${name} (required-features: ${required.join(', ') || 'none'})`);
  }
  checkOptionalFeatures(skipped, readFileSync(new URL('../.github/workflows/ci.yml', import.meta.url), 'utf8'));

  const separator = process.argv.indexOf('--', 2);
  cargo(['test', ...args, ...(separator < 0 ? [] : process.argv.slice(separator))], false);
}

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  try {
    main();
  } catch (error) {
    console.error(error.message);
    process.exitCode ??= 1;
  }
}
