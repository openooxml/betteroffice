import { describe, expect, test } from 'bun:test';
import { paragraphDelta } from './paragraphScroll';

describe('paragraphDelta', () => {
  test('aligns the start below the toolbar inset and ignores invalid offsets', () => {
    expect(paragraphDelta(120, 20, 300, { offset: 48 })).toBe(72);
    expect(paragraphDelta(120, 20, 300, { block: 'start', offset: 48 })).toBe(72);
    expect(paragraphDelta(120, 20, 300, { block: 'start' })).toBe(120);
    expect(paragraphDelta(120, 20, 300, { offset: -10 })).toBe(120);
    expect(paragraphDelta(120, 20, 300, { offset: Number.NaN })).toBe(120);
    expect(paragraphDelta(120, 20, 300, { offset: Number.POSITIVE_INFINITY })).toBe(120);
  });

  test('centers the anchor in the space below the toolbar inset', () => {
    expect(paragraphDelta(178, 20, 300, { block: 'center', offset: 48 })).toBe(14);
    expect(paragraphDelta(178, 20, 300, { block: 'center' })).toBe(38);
  });

  test('nearest scrolls only when an anchor that fits extends past the available band', () => {
    expect(paragraphDelta(100, 20, 300, { block: 'nearest', offset: 48 })).toBe(0);
    expect(paragraphDelta(48, 20, 300, { block: 'nearest', offset: 48 })).toBe(0);
    expect(paragraphDelta(280, 20, 300, { block: 'nearest', offset: 48 })).toBe(0);
    expect(paragraphDelta(30, 20, 300, { block: 'nearest', offset: 48 })).toBe(-18);
    expect(paragraphDelta(-40, 20, 300, { block: 'nearest', offset: 48 })).toBe(-88);
    expect(paragraphDelta(290, 20, 300, { block: 'nearest', offset: 48 })).toBe(10);
    expect(paragraphDelta(400, 20, 300, { block: 'nearest', offset: 48 })).toBe(120);
  });

  test('nearest chooses the closer edge without hiding the start for anchors taller than the available space', () => {
    const options = { block: 'nearest', offset: 48 } as const;
    expect(paragraphDelta(60, 150, 120, options)).toBe(12);
    expect(paragraphDelta(200, 150, 120, options)).toBe(152);
    expect(paragraphDelta(48, 150, 120, options)).toBe(0);
    expect(paragraphDelta(20, 150, 120, options)).toBe(0);
    expect(paragraphDelta(-30, 150, 120, options)).toBe(0);
    expect(paragraphDelta(-100, 150, 120, options)).toBe(-70);
    expect(paragraphDelta(-200, 150, 120, options)).toBe(-170);

    for (const top of [-200, -100, -30, 20, 48, 60, 200]) {
      const delta = paragraphDelta(top, 150, 120, options);
      expect(paragraphDelta(top - delta, 150, 120, options)).toBe(0);
    }
  });

  test('nearest handles exact-fit anchors and viewports smaller than the inset', () => {
    expect(paragraphDelta(60, 72, 120, { block: 'nearest', offset: 48 })).toBe(12);
    expect(paragraphDelta(48, 72, 120, { block: 'nearest', offset: 48 })).toBe(0);
    expect(paragraphDelta(30, 72, 120, { block: 'nearest', offset: 48 })).toBe(-18);

    expect(paragraphDelta(60, 20, 40, { block: 'nearest', offset: 48 })).toBe(12);
    expect(paragraphDelta(30, 20, 40, { block: 'nearest', offset: 48 })).toBe(0);
    expect(paragraphDelta(0, 20, 40, { block: 'nearest', offset: 48 })).toBe(-20);
  });
});
