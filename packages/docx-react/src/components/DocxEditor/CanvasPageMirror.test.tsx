import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, expect, test } from 'bun:test';
import type { DisplayPage } from '@betteroffice/docx/layout/render';
import { CanvasPageMirror } from './CanvasPageMirror';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { cleanup, render } = await import('@testing-library/react');

afterEach(cleanup);
afterAll(async () => { if (ownsDom) await GlobalRegistrator.unregister(); });

const page = (pageIndex: number) => ({
  pageIndex, width: 100, height: 100, primitives: [],
  header: { kind: 'header', rId: 'header', y: 0, height: 10, primitives: [] },
  footer: { kind: 'footer', rId: 'footer', y: 90, height: 10, primitives: [] },
}) as DisplayPage;

test('the header and footer regions of every page have a name of their own', () => {
  const view = render(<><CanvasPageMirror page={page(0)} /><CanvasPageMirror page={page(1)} /></>);
  expect(view.getAllByRole('region').map((region) => region.getAttribute('aria-label'))).toEqual([
    'Page header, Page 1', 'Page footer, Page 1', 'Page header, Page 2', 'Page footer, Page 2',
  ]);
});
