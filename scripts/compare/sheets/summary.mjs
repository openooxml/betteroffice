// results.json -> summary.md. Timeouts rank as +inf and print as ">Ns".
import { readFileSync, writeFileSync } from 'node:fs';

const rank = (sample) => (sample && !sample.timedOut && sample.ms != null ? sample.ms : Infinity);
function pct(values, p) {
  if (!values.length) return null;
  const sorted = [...values].sort((a, b) => a - b);
  return sorted[Math.min(sorted.length - 1, Math.max(0, Math.ceil((p / 100) * sorted.length) - 1))];
}
const show = (v, ceil) => (v == null ? '-' : v === Infinity ? `>${ceil / 1000}s` : String(Math.round(v)));
const median = (values) => { const v = values.filter((x) => x != null && Number.isFinite(x)); return v.length ? pct(v, 50) : null; };
const fixed = (v, d = 1) => (v == null ? '-' : Number(v).toFixed(d));

function roundMedian(values) {
  const sorted = values.filter((v) => v != null).sort((a, b) => a - b);
  if (!sorted.length) return null;
  const left = Math.floor((sorted.length - 1) / 2);
  const right = Math.floor(sorted.length / 2);
  return (sorted[left] + sorted[right]) / 2;
}

function roundMetrics(meta) {
  const c = meta.ceilings;
  const timing = (sample) => sample ? rank(sample) : null;
  const typing = (session, p, field) => pct((session.edits ?? []).flatMap((edit) => edit[field]).map(rank), p);
  const metrics = [
    ['Open first paint (ms)', (s) => timing(s.firstPaint), c.openMs],
    ['Open accepts input (ms)', (s) => timing(s.acceptsInput), c.openMs],
    ['Open ready (ms)', (s) => s.open?.timedOut ? Infinity : s.open?.readyMs, c.openMs],
    ['Typing key p50 (ms)', (s) => typing(s, 50, 'keys'), c.keyMs],
    ['Typing key p95 (ms)', (s) => typing(s, 95, 'keys'), c.keyMs],
    ['Typing commit p50 (ms)', (s) => typing(s, 50, 'commit'), c.keyMs],
    ['Typing commit p95 (ms)', (s) => typing(s, 95, 'commit'), c.keyMs],
    ['Scroll FPS', (s) => s.scroll?.fps],
    ['Scroll frame gap p95 (ms)', (s) => s.scroll?.frameGapP95],
    ['Scroll rAF gap p95 (ms)', (s) => s.scroll?.rafP95],
    ['Scroll settle (ms)', (s) => {
      const settle = s.scroll?.settle;
      return settle?.atEnd && !settle.timedOut ? settle.ms : timing(settle);
    }, c.scrollMs],
    ['Scroll reached end (0/1)', (s) => s.scroll && Number(s.scroll.settle?.atEnd ?? false)],
    ['Scroll-to-present p50 (ms)', (s) => timing(s.scroll?.toPresent?.p50), c.scrollMs],
    ['Scroll-to-present p95 (ms)', (s) => timing(s.scroll?.toPresent?.p95), c.scrollMs],
    ['Scroll-to-present missed wheels', (s) => s.scroll?.toPresent?.missed],
  ];
  if (meta.trace) {
    metrics.push(
      ['Scroll main-thread busy ms/frame p95', (s) => s.trace?.scroll?.busyPerFrameP95],
      ...['scroll', 'typing'].flatMap((phase) => {
        const label = phase[0].toUpperCase() + phase.slice(1);
        return [
          [`${label} main-thread busy (ms)`, (s) => s.trace?.[phase]?.busyMs],
          [`${label} HandlePostMessage (ms)`, (s) => s.trace?.[phase]?.handlePostMessageMs],
          [`${label} RunMicrotasks (ms)`, (s) => s.trace?.[phase]?.runMicrotasksMs],
        ];
      }),
    );
  }
  return metrics;
}

function pairedResults(meta, groups) {
  const lines = ['', '## Paired rounds', '',
    'Scroll settle requires a baseline and evidence of the final wheel, with 500 ms of quiet within the 3 s window. Coalesced wheels can share a frame that shows their combined movement. Wheels sent after the sheet reaches its end have no presentation latency.',
    '', 'Each comparison shows the two medians, their ratio and the count of rounds with a measurement from both arms. Ratios require finite medians. A/A spread uses rounds with finite values for both arms.'];
  const metrics = roundMetrics(meta);
  const rounds = Array.from({ length: meta.reps }, (_, i) => i + 1);
  const injected = meta.injectMs > 0 ? meta.injectArms ?? [] : [];
  const table = (columns) => [`| ${columns.join(' | ')} |`, `|${'---|'.repeat(columns.length)}`];
  for (const [wb, group] of groups) {
    const arms = (meta.arms ?? [...group.keys()]).filter((arm) => group.has(arm));
    const pairs = arms.flatMap((first, i) => arms.slice(i + 1).map((second) => [first, second]));
    const byRound = new Map(arms.map((arm) => [arm, new Map(group.get(arm).map((s) => [s.rep, s]))]));
    const valuesFor = (arm, get) => rounds.map((rep) => {
      const sample = byRound.get(arm).get(rep);
      return sample ? get(sample) : null;
    });
    const common = (first, second, available = (v) => v != null) => first.flatMap((a, i) =>
      available(a) && available(second[i]) ? [[a, second[i]]] : []);
    const medians = (paired) => [roundMedian(paired.map(([a]) => a)), roundMedian(paired.map(([, b]) => b))];
    const aa = group.has('main') && group.has('main2') && meta.boShas?.main && meta.boShas.main === meta.boShas.main2
      && injected.includes('main') === injected.includes('main2');
    lines.push('', `### ${wb}`, '', ...table(['Arm', 'Metric', ...rounds.map((rep) => `Round ${rep}`)]));
    const comparisons = [];
    for (const [label, get, ceiling] of metrics) {
      const samples = new Map(arms.map((arm) => [arm, valuesFor(arm, get)]));
      const display = (v) => v === Infinity ? `>${ceiling / 1000}s` : fixed(v, 2);
      for (const arm of arms) {
        lines.push(`| ${arm} | ${label} | ${samples.get(arm).map(display).join(' | ')} |`);
      }
      const ratios = pairs.map(([first, second]) => {
        const paired = common(samples.get(first), samples.get(second));
        const [a, b] = medians(paired);
        const ratio = Number.isFinite(a) && Number.isFinite(b) && a !== 0 ? `${(b / a).toFixed(3)}×` : '-';
        return `${display(a)} → ${display(b)} (${ratio}, ${paired.length}/${rounds.length})`;
      });
      if (aa) {
        const spread = common(samples.get('main'), samples.get('main2'), Number.isFinite)
          .map(([a, b]) => a === b ? 0 : Math.abs(b - a) / Math.abs(a));
        const max = spread.length ? Math.max(...spread) : null;
        ratios.push(max == null ? '-' : `${max === Infinity ? '∞' : `${(max * 100).toFixed(1)}%`} (${spread.length}/${rounds.length})`);
      }
      if (pairs.length) comparisons.push(`| ${label} | ${ratios.join(' | ')} |`);
    }
    if (pairs.length) {
      lines.push('', ...table(['Metric', ...pairs.map(([a, b]) => `${b} / ${a}`), ...(aa ? ['A/A max spread'] : [])]), ...comparisons);
    }
    if (injected.length) {
      for (const arm of arms.filter((name) => injected.includes(name))) {
        const sha = meta.boShas?.[arm];
        const control = arms.find((name) => !injected.includes(name) && sha && meta.boShas?.[name] === sha);
        if (!control) {
          lines.push('', `Injection ${arm} (${meta.injectMs} ms): no same-build control.`);
          continue;
        }
        const fps = (s) => s.scroll?.fps;
        const busy = (s) => s.trace?.scroll?.busyPerFrameP95;
        const fpsRounds = common(valuesFor(control, fps), valuesFor(arm, fps), Number.isFinite);
        const busyRounds = common(valuesFor(control, busy), valuesFor(arm, busy), Number.isFinite);
        const [controlFps, injectedFps] = medians(fpsRounds);
        const [controlBusy, injectedBusy] = medians(busyRounds);
        const threshold = 0.7 * meta.injectMs;
        const verdict = !busyRounds.length ? 'missing measurements'
          : injectedBusy - controlBusy >= threshold - 1e-9 ? 'pass' : `busy-time increase below ${fixed(threshold)} ms/frame`;
        lines.push('', `Injection ${arm} vs ${control} (${meta.injectMs} ms) — ${verdict}. FPS ${fixed(controlFps)} → ${fixed(injectedFps)} (${fpsRounds.length}/${rounds.length}), busy ms/frame p95 ${fixed(controlBusy)} → ${fixed(injectedBusy)} (${busyRounds.length}/${rounds.length}).`);
      }
    }
  }
  return lines;
}

export function summarize({ meta, sessions }) {
  const c = meta.ceilings;
  const lines = ['# Spreadsheet editor benchmark', '',
    `BO ${meta.boSha ?? '?'} | Univer ${meta.univer ?? '?'} | Chromium ${sessions.find((s) => s.chromium)?.chromium ?? '?'} | region ${meta.region ?? '?'} | nproc ${meta.nproc} | load ${meta.loadStart} -> ${meta.loadEnd ?? '?'} | ${meta.smoke ? 'SMOKE' : `n=${meta.reps} measured + ${meta.burners} burner per arm x workbook`}`,
  ];
  const commits = Object.entries(meta.boShas ?? {}).map(([arm, sha]) => `${arm} \`${sha}\``);
  if (commits.length) lines.push('', commits.join(' | '));
  if (meta.trace) lines.push('', 'Trace busy time sums merged renderer main-thread RunTask spans. Scroll busy ms/frame includes the intervals between presentations and both window boundaries.');
  if (meta.arms?.includes('univer-sheets')) {
    lines.push('', 'Univer opens an IWorkbookData snapshot of the generated cells. Its open time excludes XLSX parsing.');
  }
  lines.push('', 'The standard generated workbooks also measure jump and recalc. Recalc is triggered by an API write to A1 and read from the last cell in J.', '');
  const groups = new Map();
  for (const s of sessions.filter((x) => x.measured)) {
    if (!groups.has(s.wb)) groups.set(s.wb, new Map());
    const group = groups.get(s.wb);
    if (!group.has(s.arm)) group.set(s.arm, []);
    group.get(s.arm).push(s);
  }
  const byArm = [...groups].flatMap(([wb, arms]) => [...arms].map(([arm, list]) => [wb, arm, list]));
  const header = (cols) => [`| wb | arm | ${cols.join(' | ')} |`, `|${'---|'.repeat(cols.length + 2)}`];
  const row = (wb, arm, cells) => `| ${wb.replaceAll('|', '\\|')} | ${arm} | ${cells.join(' | ')} |`;
  const dist = (samples, ceil) => {
    const v = samples.map(rank);
    const to = v.filter((x) => x === Infinity).length;
    return [show(pct(v, 50), ceil), show(pct(v, 95), ceil), show(pct(v, 99), ceil), show(pct(v, 100), ceil), `${to}/${v.length}`];
  };

  lines.push('## Open (ms from open start)', '', ...header(['first paint p50', 'p95', 'p99', 'max', 'TO', 'accepts input p50', 'p95', 'p99', 'max', 'TO', 'skipped/crashed']));
  for (const [wb, arm, list] of byArm) {
    lines.push(row(wb, arm, [...dist(list.map((s) => s.firstPaint), c.openMs), ...dist(list.map((s) => s.acceptsInput), c.openMs),
      `${list.filter((s) => s.skipped || s.crashed).length}`]));
  }
  lines.push('', '## Scroll (5 s wheel) and jump (Ctrl+Down to the last row)', '',
    ...header(['fps med', 'fps min', 'frame gap p95', 'rAF p50', 'rAF p95', 'rAF >50ms (sum)', 'longtasks n/sum/max', 'blank frames (sum)', 'jump p50', 'jump max', 'jump TO']));
  for (const [wb, arm, list] of byArm) {
    const sc = list.map((s) => s.scroll).filter(Boolean);
    const fps = sc.map((x) => x.fps);
    const lt = sc.map((x) => x.longtasks);
    const jumps = list.filter((s) => s.chainCheck !== false).map((s) => s.jump ?? { timedOut: true });
    const jv = jumps.map(rank);
    lines.push(row(wb, arm, [fixed(median(fps)), fixed(fps.length ? Math.min(...fps) : null), fixed(median(sc.map((x) => x.frameGapP95)), 0),
      fixed(median(sc.map((x) => x.rafP50))), fixed(median(sc.map((x) => x.rafP95))), String(sc.reduce((a, x) => a + x.rafOver50, 0)),
      `${lt.reduce((a, x) => a + x.count, 0)}/${lt.reduce((a, x) => a + x.sumMs, 0)}/${lt.length ? Math.max(...lt.map((x) => x.maxMs)) : 0}`,
      `${sc.reduce((a, x) => a + x.blankFrames, 0)}/${sc.reduce((a, x) => a + x.frames, 0)}`,
      show(pct(jv, 50), c.jumpMs), show(pct(jv, 100), c.jumpMs), jv.length ? `${jv.filter((x) => x === Infinity).length}/${jv.length}` : '-']));
  }
  lines.push('', `## Edit (5 digits + Enter, ${meta.edits} edits per rep) and recalc (A1 -> last J of a running-total chain)`, '',
    ...header(['key p50', 'key p95', 'key p99', 'key max', 'key TO', 'commit p50', 'commit p95', 'commit max', 'commit TO', 'recalc paint p50', 'paint max', 'paint TO', 'recalc value p50', 'value max', 'value TO', 'recalc correct']));
  for (const [wb, arm, list] of byArm) {
    const keys = list.flatMap((s) => (s.edits ?? []).flatMap((e) => e.keys));
    const commits = list.flatMap((s) => (s.edits ?? []).map((e) => e.commit));
    const k = dist(keys, c.keyMs), m = dist(commits, c.keyMs);
    const rc = list.filter((s) => s.chainCheck !== false).map((s) => s.recalc ?? { timedOut: true });
    const rv = rc.map(rank);
    const vv = rc.map((x) => rank(x.value ?? { timedOut: true }));
    lines.push(row(wb, arm, [...k, m[0], m[1], m[3], m[4], show(pct(rv, 50), c.recalcMs), show(pct(rv, 100), c.recalcMs),
      rc.length ? `${rv.filter((x) => x === Infinity).length}/${rv.length}` : '-', ...[50, 100].map((p) => show(pct(vv, p), c.recalcMs)),
      rc.length ? `${vv.filter((x) => x === Infinity).length}/${vv.length}` : '-', rc.length ? `${rc.filter((x) => x.correct).length}/${rc.length}` : '-']));
  }
  lines.push('', '## Memory (medians; PSS = all renderer processes of the measured browser; heap after forced GC)', '',
    ...header(['PSS settled MB', 'PSS after MB', 'tree PSS after MB', 'page heap settled', 'page heap after', 'worker heap settled', 'worker heap after']));
  for (const [wb, arm, list] of byArm) {
    const m = (f) => fixed(median(list.map(f)));
    lines.push(row(wb, arm, [m((s) => s.memSettled?.rendererPssMb), m((s) => s.memAfter?.rendererPssMb), m((s) => s.memAfter?.treePssMb),
      m((s) => s.memSettled?.heap?.pageMb), m((s) => s.memAfter?.heap?.pageMb), m((s) => s.memSettled?.heap?.workersMb), m((s) => s.memAfter?.heap?.workersMb)]));
  }
  lines.push(...pairedResults(meta, groups));
  const notes = [];
  for (const s of sessions) {
    const bad = (s.edits ?? []).filter((e) => !e.colOk || !e.committed).length;
    if (s.crashed || s.skipped || bad || (s.errors ?? []).length || (s.pageErrors ?? []).length || (s.recalc && !s.recalc.correct))
      notes.push(`- ${s.wb} rep${s.rep} ${s.arm}: ${[s.crashed && `crashed ${s.crashed}`, s.skipped && `skipped ${s.skipped}`, bad && `${bad} edits not committed or off A-H`,
        s.recalc && !s.recalc.correct && `recalc read ${JSON.stringify(s.recalc.read)} expected ${s.recalc.expected} (${s.recalc.setResult})`,
        (s.errors ?? []).length && `errors ${JSON.stringify(s.errors.slice(0, 2))}`, (s.pageErrors ?? []).length && `page ${JSON.stringify(s.pageErrors.slice(0, 2))}`].filter(Boolean).join('; ')}`);
  }
  if (notes.length) lines.push('', '## Anomalies', '', ...notes.slice(0, 60));
  return `${lines.join('\n')}\n`;
}

if (process.argv[1]?.endsWith('summary.mjs') && process.argv[2]) {
  const data = JSON.parse(readFileSync(process.argv[2], 'utf8'));
  writeFileSync(process.argv[3] ?? process.argv[2].replace(/results\.json$/, 'summary.md'), summarize(data));
}
