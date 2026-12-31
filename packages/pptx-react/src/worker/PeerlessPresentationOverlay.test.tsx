import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, expect, it, mock, spyOn } from 'bun:test';
import type { SlideDisplayList } from '@betteroffice/pptx';
import { PeerlessPresentationOverlay } from './PeerlessPresentationOverlay';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, fireEvent, render, waitFor } = await import(
  '@testing-library/react'
);
afterEach(cleanup);
afterAll(async () => {
  if (ownsDom && GlobalRegistrator.isRegistered) await GlobalRegistrator.unregister();
});

const frame = (assetId: string): SlideDisplayList => ({
  contractVersion: 1,
  width: 320,
  height: 180,
  primitives: [
    {
      kind: 'image',
      name: 'Test image',
      assetId,
      objectId: 1,
      x: 0,
      y: 0,
      w: 320,
      h: 180,
    },
  ],
});

it('only presents the latest slide when an earlier image resolves late', async () => {
  const images = [{}, {}] as CanvasImageSource[];
  let finishFirst: (image: CanvasImageSource) => void = () => {};
  const pending = new Promise<CanvasImageSource>((resolve) => {
    finishFirst = resolve;
  });
  const draws = new Map<HTMLCanvasElement, unknown[][]>();
  const context = spyOn(HTMLCanvasElement.prototype, 'getContext').mockImplementation(
    function (this: HTMLCanvasElement) {
      const calls: unknown[][] = [];
      draws.set(this, calls);
      return new Proxy(
        {},
        {
          get: (_target, key) =>
            key === 'drawImage' ? (...args: unknown[]) => calls.push(args) : () => {},
        }
      ) as CanvasRenderingContext2D;
    } as unknown as typeof HTMLCanvasElement.prototype.getContext
  );
  const released = [mock(() => {}), mock(() => {})];
  const frameSource = async (index: number) => ({
    frame: frame(String(index)), resolveImage: (id: string) => id === '0' ? pending : images[1],
    release: released[index],
  });
  const errors: unknown[] = [];
  try {
    const view = render(
      <PeerlessPresentationOverlay
        frameSource={frameSource}
        slideCount={2}
        startIndex={0}
        label="Presentation"
        counterLabel={(current, total) => `${current} / ${total}`}
        exitLabel="Exit"
        previousLabel="Previous"
        nextLabel="Next"
        onExit={() => {}}
        onError={(error) => errors.push(error)}
      />
    );
    const displayed = view.container.querySelector('canvas')!;
    await waitFor(() => expect(draws.size).toBeGreaterThan(0));
    fireEvent.click(view.getByRole('button', { name: 'Next' }));
    await waitFor(() => expect(draws.get(displayed)?.length).toBe(1));
    const painted = draws.get(displayed)![0][0] as HTMLCanvasElement;
    expect(draws.get(painted)?.[0][0]).toBe(images[1]);
    await act(async () => {
      finishFirst(images[0]);
      await pending;
    });
    expect(draws.get(displayed)?.length).toBe(1);
    expect(view.getByText('2 / 2')).toBeTruthy();
    expect(errors).toEqual([]);
    expect(released[0]).toHaveBeenCalledTimes(1);
    expect(released[1]).toHaveBeenCalledTimes(1);
  } finally {
    context.mockRestore();
  }
});

it('clamps navigation after slides are deleted and restores keyboard focus on exit', async () => {
  const focusTarget = document.createElement('button');
  document.body.append(focusTarget);
  focusTarget.focus();
  const layouts: number[] = [];
  const frameSource = async (index: number) => {
    layouts.push(index);
    return { frame: { ...frame(''), primitives: [] }, resolveImage: () => null, release: () => {} };
  };
  let exits = 0;
  const props = {
    frameSource,
    slideCount: 3,
    startIndex: 2,
    label: 'Presentation',
    counterLabel: (current: number, total: number) => `${current} / ${total}`,
    exitLabel: 'Exit',
    previousLabel: 'Previous',
    nextLabel: 'Next',
    onExit: () => {
      exits++;
    },
    onError: () => {},
  };
  const view = render(<PeerlessPresentationOverlay {...props} />);
  expect(layouts).toContain(2);
  expect(view.getByText('3 / 3')).toBeTruthy();
  view.rerender(<PeerlessPresentationOverlay {...props} slideCount={1} />);
  expect(view.getByText('1 / 1')).toBeTruthy();
  expect((view.getByRole('button', { name: 'Next' }) as HTMLButtonElement).disabled).toBe(
    true
  );
  const dialog = view.getByRole('dialog');
  fireEvent.keyDown(dialog, { key: 'Escape' });
  expect(exits).toBe(1);
  view.unmount();
  expect(document.activeElement).toBe(focusTarget);
  focusTarget.remove();
});

it('passes over hidden slides both ways, and shows the one it starts on', () => {
  const props = {
    frameSource: async () => ({ frame: { ...frame(''), primitives: [] }, resolveImage: () => null, release: () => {} }),
    slideCount: 6,
    hidden: [true, false, true, true, false, true],
    label: 'Presentation',
    counterLabel: (current: number, total: number) => `${current} / ${total}`,
    exitLabel: 'Exit',
    previousLabel: 'Previous',
    nextLabel: 'Next',
    onExit: () => {},
    onError: () => {},
  };
  const view = render(<PeerlessPresentationOverlay {...props} startIndex={2} />);
  const dialog = view.getByRole('dialog');
  const disabled = (name: string) => (view.getByRole('button', { name }) as HTMLButtonElement).disabled;
  const shown = () => view.container.querySelector('[aria-live]')!.textContent;
  expect(shown()).toBe('3 / 6');
  for (const [key, expected] of [
    ['ArrowRight', '5 / 6'], ['ArrowRight', '5 / 6'], ['ArrowLeft', '2 / 6'], ['PageUp', '2 / 6'],
    [' ', '5 / 6'], ['Home', '2 / 6'], ['End', '5 / 6'],
  ] as const) {
    fireEvent.keyDown(dialog, { key });
    expect(shown()).toBe(expected);
  }
  expect([disabled('Previous'), disabled('Next')]).toEqual([false, true]);
  fireEvent.click(view.getByRole('button', { name: 'Previous' }));
  expect(shown()).toBe('2 / 6');
  expect([disabled('Previous'), disabled('Next')]).toEqual([true, false]);
  fireEvent.click(dialog);
  expect(shown()).toBe('5 / 6');
  view.rerender(<PeerlessPresentationOverlay {...props} startIndex={2} hidden={[]} />);
  fireEvent.keyDown(dialog, { key: 'ArrowRight' });
  expect(shown()).toBe('6 / 6');
  view.unmount();
});
