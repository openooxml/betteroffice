import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, expect, mock, test } from 'bun:test';
import { PageRulers } from './PageRulers';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, fireEvent, render } = await import('@testing-library/react');
afterEach(cleanup);
afterAll(async () => {
  await new Promise((resolve) => setTimeout(resolve, 10));
  if (ownsDom) GlobalRegistrator.unregister();
});

const PAGE = 1000;
const rect = (top: number, width: number, height: number) =>
  ({ x: 0, y: top, left: 0, top, right: width, bottom: top + height, width, height, toJSON() {} }) as DOMRect;

/** Rulers over `count` pages of 1000 px, in a content box whose real width is not a whole number. */
function mount(count: number, editable: (page: number) => boolean = () => true) {
  let scrolled = 0;
  const measured = mock(() => {});
  const onTopMarginChange = mock((_twips: number, _page: number) => {});
  const onDragEnd = mock(() => {});
  const view = render(
    <div data-testid="content">
      <PageRulers left={0} zoom={1} unit="inch" editable={editable} sectionProps={() => undefined}
        onTopMarginChange={onTopMarginChange} onBottomMarginChange={() => {}} onDragEnd={onDragEnd} />
      <div data-testid="pages" />
    </div>
  );
  const content = view.getByTestId('content');
  Object.defineProperties(content, { offsetWidth: { value: 800 }, offsetHeight: { value: count * PAGE } });
  content.getBoundingClientRect = () => rect(-scrolled, 800.49, count * PAGE + 0.3);
  view.getByTestId('pages').append(...Array.from({ length: count }, (_, index) => {
    const page = document.createElement('div');
    page.className = 'canvas-page';
    page.dataset.pageIndex = String(index);
    page.getBoundingClientRect = () => { measured(); return rect(index * PAGE - scrolled, 700, PAGE - 10); };
    return page;
  }));
  return {
    view, measured, onTopMarginChange, onDragEnd,
    page: (index: number) => view.container.querySelector(`[data-page-index="${index}"]`)!,
    tops: () => [...view.container.querySelectorAll<HTMLElement>('.docx-vertical-ruler')].map((ruler) => parseFloat(ruler.style.top)),
    stops: () => [...view.container.querySelectorAll('[tabindex="0"]')].map((marker) => marker.getAttribute('aria-label')),
    scrollTo: async (top: number) => {
      scrolled = top;
      measured.mockClear();
      document.dispatchEvent(new Event('scroll'));
      await act(async () => { await new Promise((resolve) => setTimeout(resolve, 40)); });
    },
  };
}

test('rulers stay on their pages far down a content box of fractional width', async () => {
  const { scrollTo, tops } = mount(500);
  await scrollTo(400 * PAGE);
  expect(tops()).toEqual([399 * PAGE, 400 * PAGE]);
});

test('a scroll measures only the pages around the view', async () => {
  const { scrollTo, measured } = mount(500);
  await scrollTo(250 * PAGE);
  expect(measured.mock.calls.length).toBeLessThan(50);
});

test('a drag goes on and ends once after its page is unmounted', async () => {
  const { view, page, scrollTo, tops, onTopMarginChange, onDragEnd } = mount(50);
  await scrollTo(0);
  fireEvent.mouseDown(view.getByRole('slider', { name: 'Top margin: Page 1' }));
  page(0).remove();
  await scrollTo(20 * PAGE);
  expect(tops()).toContain(0);
  fireEvent.mouseMove(document, { clientY: 48 });
  expect(onTopMarginChange.mock.calls.at(-1)?.[1]).toBe(0);
  fireEvent.mouseUp(document);
  expect(onDragEnd).toHaveBeenCalledTimes(1);
  await scrollTo(20 * PAGE);
  expect(tops()).toEqual([19 * PAGE, 20 * PAGE]);
});

test('Tab reaches the markers of the first ruler in view only', async () => {
  const { scrollTo, tops, stops } = mount(50);
  await scrollTo(10 * PAGE);
  expect(tops()).toEqual([9 * PAGE, 10 * PAGE]);
  expect(stops()).toEqual(['Top margin: Page 11', 'Bottom margin: Page 11']);
  await scrollTo(10.5 * PAGE);
  expect(tops()).toEqual([10 * PAGE, 11 * PAGE]);
  expect(stops()).toEqual(['Top margin: Page 11', 'Bottom margin: Page 11']);
});

test('the ruler with the focus stays, with its tab stops, until it loses the focus', async () => {
  const { view, scrollTo, tops, stops } = mount(50);
  const focus = (name: string) => act(() => view.getByRole('slider', { name }).focus());
  const focused = () => document.activeElement?.getAttribute('aria-label');
  await scrollTo(10 * PAGE);
  focus('Top margin: Page 11');
  await scrollTo(9.5 * PAGE);
  expect(tops()).toEqual([9 * PAGE, 10 * PAGE]);
  expect(stops()).toEqual(['Top margin: Page 11', 'Bottom margin: Page 11']);
  await scrollTo(20 * PAGE);
  expect(tops()).toEqual([10 * PAGE, 19 * PAGE, 20 * PAGE]);
  expect(focused()).toBe('Top margin: Page 11');
  focus('Bottom margin: Page 11');
  await scrollTo(5 * PAGE);
  expect(tops()).toEqual([4 * PAGE, 5 * PAGE, 10 * PAGE]);
  expect(focused()).toBe('Bottom margin: Page 11');
  expect(stops()).toEqual(['Top margin: Page 11', 'Bottom margin: Page 11']);
  act(() => (document.activeElement as HTMLElement).blur());
  expect(tops()).toEqual([4 * PAGE, 5 * PAGE]);
  expect(stops()).toEqual(['Top margin: Page 6', 'Bottom margin: Page 6']);
});

test('a ruler whose margins cannot be moved never holds the tab stops', async () => {
  const { view, scrollTo, stops } = mount(50, (page) => page === 11);
  await scrollTo(10.5 * PAGE);
  act(() => view.getByRole('slider', { name: 'Bottom margin: Page 11' }).focus());
  expect(stops()).toEqual(['Top margin: Page 12', 'Bottom margin: Page 12']);
});

test('the ruler of a page that is gone gives the tab stops back', async () => {
  let last = 49;
  const { view, page, scrollTo, tops, stops } = mount(50, (index) => index <= last);
  await scrollTo(48.5 * PAGE);
  act(() => view.getByRole('slider', { name: 'Top margin: Page 50' }).focus());
  last = 48;
  page(49).remove();
  await scrollTo(47.5 * PAGE);
  await scrollTo(48.4 * PAGE);
  expect(tops()).toEqual([48 * PAGE]);
  expect(stops()).toEqual(['Top margin: Page 49', 'Bottom margin: Page 49']);
});
