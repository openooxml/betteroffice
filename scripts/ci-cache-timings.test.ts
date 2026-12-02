import { describe, expect, test } from 'bun:test';
import {
  compareTable,
  durationTable,
  formatSeconds,
  joinPhases,
  markdownTable,
  mbxDelta,
  median,
  percentChange,
  percentile,
  phaseTable,
  runTiming,
  stepKey,
  type Phase,
} from './ci-cache-timings';

const cargo: Phase[] = [
  { phase: 'cold', tool: 'cargo', seconds: 300, ok: true },
  { phase: 'clean-rebuild', tool: 'cargo', seconds: 290, ok: true },
  { phase: 'leaf-edit', tool: 'cargo', seconds: 40, ok: true },
];
const mbx: Phase[] = [
  { phase: 'cold', tool: 'mbx', seconds: 330, ok: true, mbx: { hits: 0, misses: 400, unconsulted: 2, bypasses: 1, avoidedSeconds: 0 } },
  { phase: 'clean-rebuild', tool: 'mbx', seconds: 29, ok: true, mbx: { hits: 400, misses: 0, unconsulted: 2, bypasses: 1, avoidedSeconds: 1500 } },
  { phase: 'base-edit', tool: 'mbx', seconds: 61, ok: false },
];

describe('statistics', () => {
  test('median averages the middle pair and ignores input order', () => {
    expect(median([3, 1, 2])).toBe(2);
    expect(median([4, 1, 3, 2])).toBe(2.5);
    expect(median([])).toBeNaN();
  });

  test('p90 is the nearest-rank value', () => {
    const values = [10, 1, 9, 2, 8, 3, 7, 4, 6, 5];
    expect(percentile(values, 90)).toBe(9);
    expect(percentile(values, 100)).toBe(10);
    expect(percentile([42], 90)).toBe(42);
    expect(percentile([], 90)).toBeNaN();
  });

  test('change is relative to the baseline and undefined against zero', () => {
    expect(percentChange(200, 50)).toBe('-75.0%');
    expect(percentChange(100, 110)).toBe('+10.0%');
    expect(percentChange(0, 5)).toBe('-');
    expect(percentChange(NaN, 5)).toBe('-');
  });

  test('seconds format as minutes past one minute', () => {
    expect(formatSeconds(59.4)).toBe('59s');
    expect(formatSeconds(61)).toBe('1m 01s');
    expect(formatSeconds(3725)).toBe('62m 05s');
    expect(formatSeconds(NaN)).toBe('-');
  });
});

describe('tables', () => {
  test('markdown cells escape pipes', () => {
    expect(markdownTable(['a', 'b'], [['x|y', 'z']])).toBe('| a | b |\n| --- | --- |\n| x\\|y | z |');
  });

  test('phases join by name, keeping phases only one tool ran', () => {
    expect(joinPhases(cargo, mbx).map(({ phase, cargo, mbx }) => [phase, cargo?.seconds, mbx?.seconds])).toEqual([
      ['cold', 300, 330],
      ['clean-rebuild', 290, 29],
      ['leaf-edit', 40, undefined],
      ['base-edit', undefined, 61],
    ]);
  });

  test('the comparison shows change and mbx counts, and no change for a failed or missing side', () => {
    expect(compareTable(cargo, mbx).split('\n').slice(2)).toEqual([
      '| cold | 5m 00s | 5m 30s | +10.0% | 0 | 400 | 0s |',
      '| clean-rebuild | 4m 50s | 29s | -90.0% | 400 | 0 | 25m 00s |',
      '| leaf-edit | 40s | - | - | - | - | - |',
      '| base-edit | - | failed after 1m 01s | - | - | - | - |',
    ]);
  });

  test('a single tool table lists every phase', () => {
    expect(phaseTable(cargo).split('\n')).toHaveLength(5);
  });

  test('duration tables report both sides per key', () => {
    const before = new Map([['Rust tests', [100, 200, 300]]]);
    const after = new Map([['Rust tests', [50, 100]], ['New job', [10]]]);
    expect(durationTable('Job', before, after).split('\n').slice(2)).toEqual([
      '| New job | 0 | - | - | 1 | 10s | 10s | - | - |',
      '| Rust tests | 3 | 3m 20s | 5m 00s | 2 | 1m 15s | 1m 40s | -62.5% | -66.7% |',
    ]);
  });
});

describe('mbx stats', () => {
  test('counts are the difference between two stats reports', () => {
    const report = (hits: number, misses: number, ns: number) => ({
      savings: { estimated_compiler_ns_avoided: ns, compilations: { hits, misses, unconsulted: 3, bypasses: 1 } },
    });
    expect(mbxDelta(report(10, 5, 1e9), report(110, 7, 31e9))).toEqual({
      hits: 100, misses: 2, unconsulted: 0, bypasses: 0, avoidedSeconds: 30,
    });
    expect(mbxDelta({ savings: {} }, report(4, 1, 0))).toEqual({ hits: 4, misses: 1, unconsulted: 3, bypasses: 1, avoidedSeconds: 0 });
    expect(mbxDelta(undefined, { savings: {} })).toBeUndefined();
  });
});

describe('workflow runs', () => {
  test('cache steps share a key across both cache actions', () => {
    expect(stepKey('Rust tests', 'Run Swatinem/rust-cache@v2')).toBe('Rust tests / Restore Rust cache');
    expect(stepKey('Rust tests', 'Post Run jdx/mr-boxington-action@b3ef673bd77c5426927fe8836c6185cdae04c2dd')).toBe('Rust tests / Save Rust cache');
    expect(stepKey('Rust tests', 'Clippy')).toBe('Rust tests / Clippy');
  });

  test('a run keeps successful jobs and their Rust steps', () => {
    const at = (minute: number) => `2026-12-01T10:${String(minute).padStart(2, '0')}:00Z`;
    const step = (name: string, from: number, to: number, conclusion = 'success') => ({ name, conclusion, started_at: at(from), completed_at: at(to) });
    const timing = runTiming(
      { id: 1, head_sha: 'abc', created_at: at(0), run_started_at: at(0), updated_at: at(40) },
      [
        {
          name: 'Rust tests', conclusion: 'success', started_at: at(1), completed_at: at(31),
          steps: [step('Run Swatinem/rust-cache@v2', 2, 3), step('Clippy', 3, 5), step('Test', 5, 30), step('Free disk space', 1, 2), step('Detect Rust workspace', 30, 30, 'skipped')],
        },
        { name: 'Package gate', conclusion: 'skipped', started_at: at(1), completed_at: at(1), steps: [] },
      ]
    );
    expect(timing.wall).toBe(2400);
    expect(timing.jobs).toEqual({ 'Rust tests': 1800 });
    expect(timing.steps).toEqual({ 'Rust tests / Restore Rust cache': 60, 'Rust tests / Clippy': 120, 'Rust tests / Test': 1500 });
  });
});
