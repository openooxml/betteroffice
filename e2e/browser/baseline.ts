import { readFileSync } from 'node:fs';
import { relative, resolve } from 'node:path';

export interface BaselineTest {
  id: string;
  format: 'docx' | 'xlsx' | 'pptx' | 'vsdx';
  file: string;
  title: string;
  covers: string[];
}

export interface BaselineManifest {
  description: string;
  tests: BaselineTest[];
}

interface ReportResult {
  status: string;
}

interface ReportTest {
  results: ReportResult[];
}

interface ReportSpec {
  title: string;
  tests?: ReportTest[];
}

interface ReportSuite {
  file?: string;
  specs?: ReportSpec[];
  suites?: ReportSuite[];
}

export interface Report {
  config: { rootDir: string };
  suites?: ReportSuite[];
}

const root = resolve(import.meta.dirname, '../..');

export function loadBaseline(): BaselineManifest {
  return JSON.parse(readFileSync(resolve(import.meta.dirname, 'baseline.json'), 'utf8'));
}

export function baselineFiles(manifest = loadBaseline()): string[] {
  return [...new Set(manifest.tests.map((test) => test.file))].sort();
}

export function baselinePatterns(manifest = loadBaseline()): RegExp[] {
  const escape = (text: string) => text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  return baselineFiles(manifest).map(
    (file) => new RegExp(`${escape(resolve(root, file))}$`),
  );
}

export function baselineGrep(manifest = loadBaseline()): RegExp {
  const escape = (text: string) => text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  return new RegExp(manifest.tests.map((test) => escape(test.title)).join('|'));
}

function normalizedFile(report: Report, file: string): string {
  return relative(root, resolve(report.config.rootDir, file));
}

/** Ids in the manifest that have no passing test in the Playwright JSON report. */
export function missingBaselineIds(
  report: Report,
  manifest = loadBaseline(),
): string[] {
  const passed = new Set<string>();
  const visit = (suite: ReportSuite) => {
    for (const spec of suite.specs ?? []) {
      const results = (spec.tests ?? []).flatMap((test) => test.results);
      const ok =
        results.length > 0 &&
        (spec.tests ?? []).every(
          (test) => test.results.at(-1)?.status === 'passed',
        );
      if (ok && suite.file)
        passed.add(normalizedFile(report, suite.file) + '::' + spec.title);
    }
    suite.suites?.forEach(visit);
  };
  report.suites?.forEach(visit);
  return manifest.tests
    .filter((test) => !passed.has(test.file + '::' + test.title))
    .map((test) => test.id);
}

if (import.meta.main) {
  const output =
    process.env.BETTEROFFICE_BROWSER_OUTPUT ?? resolve(root, '.source/e2e/browser');
  const reportPath = process.argv[2] ?? resolve(output, 'report.json');
  let report: Report;
  try {
    report = JSON.parse(readFileSync(reportPath, 'utf8')) as Report;
  } catch (error) {
    console.error(`cannot read the Playwright report at ${reportPath}: ${error}`);
    process.exit(2);
  }
  const manifest = loadBaseline();
  const missing = missingBaselineIds(report, manifest);
  if (missing.length) {
    console.error(
      `baseline manifest ids with no passing test (${missing.length}/${manifest.tests.length}): ${missing.join(', ')}`,
    );
    process.exit(1);
  }
  console.log(`baseline manifest: all ${manifest.tests.length} ids passed`);
}
