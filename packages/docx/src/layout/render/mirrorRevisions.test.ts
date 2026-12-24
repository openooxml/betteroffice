import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, beforeAll, expect, test } from 'bun:test';

import { buildDisplayListJson, preloadLayoutWasm } from '../../wasm/layout';
import type { DisplayList } from './displayList';
import { buildMirrorPage } from './mirrorDom';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
afterAll(async () => {
  if (ownsDom) await GlobalRegistrator.unregister();
});

beforeAll(async () => {
  await preloadLayoutWasm();
}, 30_000);

interface LeaderGlyphs {
  glyph: string;
  count: number;
  advance: number;
}

/**
 * A line holding only a tab Ada inserted, before a dot-leader stop: the builder draws the leader
 * as a dotted rule, or as `leaderGlyphs` when a browser measured them.
 */
function insertedTab(leaderGlyphs?: LeaderGlyphs): DisplayList {
  const input = {
    measured: [
      {
        block: {
          kind: 'paragraph',
          id: 1,
          pmStart: 1,
          pmEnd: 3,
          runs: [
            {
              kind: 'tab',
              width: 40,
              pmStart: 1,
              pmEnd: 2,
              isInsertion: true,
              changeAuthor: 'Ada',
              changeDate: '2026',
              changeRevisionId: 5,
              revisionPaint: { insertionColor: '#5D5A58' },
              ...(leaderGlyphs ? { leaderGlyphs } : {}),
            },
          ],
          attrs: { tabs: [{ val: 'left', pos: 3000, leader: 'dot' }] },
        },
        measure: {
          kind: 'paragraph',
          totalHeight: 24,
          lines: [
            {
              headRun: 0,
              headChar: 0,
              tailRun: 0,
              tailChar: 1,
              width: 40,
              ascent: 12,
              descent: 4,
              lineHeight: 24,
            },
          ],
        },
      },
    ],
    options: { trackedChangeAppearance: 'word' },
    layout: {
      pages: [
        {
          size: { w: 400, h: 200 },
          margins: {},
          fragments: [
            {
              kind: 'paragraph',
              blockId: 1,
              x: 50,
              y: 50,
              width: 300,
              height: 24,
              fromLine: 0,
              toLine: 1,
              pmStart: 1,
              pmEnd: 3,
            },
          ],
        },
      ],
    },
  };
  return JSON.parse(buildDisplayListJson(JSON.stringify(input))) as DisplayList;
}

test("an inserted tab's leader is announced as part of the insertion", () => {
  const leaders = [
    { leaderGlyphs: undefined, element: 'layout-decoration' },
    { leaderGlyphs: { glyph: '.', count: 3, advance: 5 }, element: 'layout-run-text' },
  ];
  for (const { leaderGlyphs, element } of leaders) {
    const mirror = buildMirrorPage(insertedTab(leaderGlyphs).pages[0]!);
    const marked = Array.from(mirror.querySelectorAll<HTMLElement>('[role="insertion"]'), (el) => [
      el.classList.contains(element),
      el.classList.contains('docx-insertion'),
      el.dataset.docStart,
      el.getAttribute('aria-description'),
    ]);
    expect(marked).toEqual([[true, true, '1', 'Ada, 2026']]);
  }
});
