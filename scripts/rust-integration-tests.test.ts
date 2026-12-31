import { describe, expect, test } from 'bun:test';
import {
  checkCoverage,
  checkOptionalFeatures,
  integrationArgs,
  skippedTests,
  testExecutables,
} from './rust-integration-tests.mjs';

const artifact = (pkg: string, kind: string, name: string) => ({
  reason: 'compiler-artifact',
  package_id: pkg,
  target: { kind: [kind], name },
  profile: { test: true },
  executable: `target/debug/deps/${name}`,
});

describe('Rust test executables', () => {
  const lib = artifact('one', 'lib', 'one');
  const bin = artifact('one', 'bin', 'cli');
  const suite = artifact('one', 'test', 'roundtrip');
  const today = [lib, bin, suite];

  test('only test artifacts with executables count', () => {
    expect(testExecutables([
      ...today,
      { ...suite, reason: 'compiler-message' },
      { ...suite, executable: null },
      { ...bin, profile: { test: false } },
      { reason: 'build-finished' },
    ])).toEqual(today);
  });

  test('unit and integration jobs cover the default executables exactly once', () => {
    expect(integrationArgs(today)).toEqual(['--test', 'roundtrip']);
    expect(() => checkCoverage(today, [lib, bin], [suite])).not.toThrow();
  });

  test('examples built as test harnesses also run in the integration job', () => {
    const example = artifact('one', 'example', 'demo');
    expect(integrationArgs([...today, example])).toEqual(['--test', 'roundtrip', '--example', 'demo']);
    expect(() => checkCoverage([...today, example], [lib, bin], [suite, example])).not.toThrow();
  });

  test('a target in neither job fails', () => {
    expect(() => checkCoverage(today, [lib], [suite])).toThrow(/neither job: .*cli/);
  });

  test('a target in both jobs fails', () => {
    expect(() => checkCoverage(today, [lib, bin, suite], [suite])).toThrow(/both jobs: .*roundtrip/);
  });

  test('an extra executable in either job fails even if the target name matches', () => {
    const extra = { ...suite, executable: 'target/debug/deps/roundtrip-other' };
    expect(() => checkCoverage(today, [lib, bin], [suite, extra])).toThrow(/Extra integration.*roundtrip-other/);
    const otherKind = artifact('one', 'bin', 'one');
    expect(() => checkCoverage(today, [lib, bin, otherKind], [suite])).toThrow(/Extra unit.*bin/);
  });

  test('empty discovery or an empty integration job fails', () => {
    expect(() => checkCoverage([], [], [])).toThrow('cargo test built no test executables');
    expect(() => checkCoverage([lib], [lib], [])).toThrow('integration job built no test executables');
    expect(() => integrationArgs([lib, bin])).toThrow('no integration tests');
  });

  test('one selector covers identically named targets in distinct packages', () => {
    const second = artifact('two', 'test', 'roundtrip');
    const both = [...today, second];
    expect(integrationArgs(both)).toEqual(['--test', 'roundtrip']);
    expect(() => checkCoverage(both, [lib, bin], [suite, second])).not.toThrow();
    expect(() => checkCoverage(both, [lib, bin], [suite])).toThrow(/neither job: .*two.*roundtrip/);
  });
});

describe('feature-gated integration tests', () => {
  const target = { kind: ['test'], name: 'scale', test: true, 'required-features': ['metrics', 'trace'] };
  const metadata = { packages: [
    { id: 'one', name: 'first', targets: [target] },
    { id: 'two', name: 'second', targets: [target, { ...target, name: 'disabled', test: false }, { ...target, kind: ['bin'] }] },
  ] };
  const skipped = skippedTests(metadata, [artifact('one', 'test', 'scale'), artifact('two', 'bin', 'scale')]);
  const workflow = (command: string) => `jobs:
  rust-features:
    steps:
      - run: |
          ${command}
`;
  const command = 'cargo test -p second --test scale --features metrics,trace';

  test('metadata matches the package and test target, ignoring disabled tests and other kinds', () => {
    expect(skipped).toEqual([{ pkg: 'second', name: 'scale', required: ['metrics', 'trace'] }]);
  });

  test('one optional features command covers every required feature', () => {
    expect(() => checkOptionalFeatures(skipped, workflow(command))).not.toThrow();
    expect(() => checkOptionalFeatures(skipped, workflow('cargo test --features trace -p second --features metrics --test scale'))).not.toThrow();
    const inline = 'jobs:\n  rust-features-xlsx-wasm:\n    steps:\n      - run: cargo test -p second --all-features --test scale';
    expect(() => checkOptionalFeatures(skipped, inline)).not.toThrow();
  });

  test.each([
    'cargo test --test scale --features metrics,trace',
    'cargo test -p second --features metrics,trace',
    'cargo test -p second --test scale',
    'cargo test -p second --test scale --features metrics',
    'cargo test -p second --test scale --features metrics,trace-extra',
    'cargo test -p second --test scale -- --all-features',
    'cargo test -p second --test scale # --all-features',
    'cargo test -p second --test scale\n          cargo test --all-features',
    'cargo test -p second --test scaled --all-features',
    'cargo test -p second-extra --test scale --all-features',
    'cargo check -p second --test scale --all-features',
    `# ${command}`,
    `${command} --no-run`,
    `${command} one_name`,
    `${command} -- --list`,
    `${command} -- --ignored`,
    `${command} || true`,
    `${command}; true`,
    `echo ${command}`,
    'cargo test -p second --features metrics,trace --test --no-run --test scale',
  ])('rejects incomplete coverage in %s', (line) => {
    expect(() => checkOptionalFeatures(skipped, workflow(line))).toThrow('-p second --test scale --features metrics,trace');
  });

  test('commands outside the optional features jobs do not count', () => {
    expect(() => checkOptionalFeatures(skipped, workflow(command).replace('rust-features:', 'rust:'))).toThrow('second');
  });

  test('a missing test without required features always fails', () => {
    const missing = skippedTests({ packages: [
      { id: 'two', name: 'second', targets: [{ kind: ['test'], name: 'scale', test: true }] },
    ] }, []);
    expect(() => checkOptionalFeatures(missing, workflow(command))).toThrow('without required-features');
  });
});
