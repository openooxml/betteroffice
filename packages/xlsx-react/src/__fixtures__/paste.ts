import { expect, mock } from 'bun:test';
import { act } from 'react';
import { isMacPlatform } from '../commands/descriptors';

export function pasteCells(fireEvent: typeof import('@testing-library/react').fireEvent, grid: HTMLElement, text: string, html?: string) {
  act(() => grid.focus());
  expect(fireEvent.keyDown(grid, { key: 'v', ...(isMacPlatform() ? { metaKey: true } : { ctrlKey: true }) })).toBe(true);
  const getData = mock((type: string) => type === 'text/plain' ? text : type === 'text/html' ? html ?? '' : '');
  const types = html === undefined ? ['text/plain'] : ['text/plain', 'text/html'];
  expect(fireEvent.paste(grid.ownerDocument.body, { clipboardData: { types, getData } })).toBe(false);
  expect(getData).toHaveBeenCalledWith('text/plain');
}
