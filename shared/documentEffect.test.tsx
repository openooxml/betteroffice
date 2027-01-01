import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, describe, expect, test } from 'bun:test';
import { Fragment, StrictMode, Suspense, use, useEffect, useLayoutEffect } from 'react';
import { useDocumentEffect, useDocumentLayoutEffect } from './documentEffect';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
const { act, cleanup, render } = await import('@testing-library/react');
afterEach(cleanup);
afterAll(async () => { if (ownsDom) await GlobalRegistrator.unregister(); });

for (const [name, useLife] of [['layout', useDocumentLayoutEffect], ['passive', useDocumentEffect]] as const) {
  for (const [mode, Mode] of [['plain', Fragment], ['StrictMode', StrictMode]] as const) {
    describe(`${name} document effect, ${mode}`, () => {
      let log: string[] = [];
      let shown = 0;

      function Editor({ file }: { file: string }) {
        useLayoutEffect(() => { shown++; return () => { shown--; }; }, []);
        useLife(() => { log.push(`open ${file}`); return () => { log.push(`close ${file}`); }; }, [file]);
        useLife(() => { log.push(`paint ${file}`); return () => { log.push(`stop ${file}`); }; }, [file]);
        return <p>{file}</p>;
      }
      function Panel({ loading }: { loading: Promise<void> }) { use(loading); return <p>Panel</p>; }

      async function start() {
        log = [];
        shown = 0;
        const page = (file: string, loading?: Promise<void>) =>
          <Mode><Suspense fallback="Loading"><Editor file={file} />{loading && <Panel loading={loading} />}</Suspense></Mode>;
        const view = render(page('a'));
        await act(async () => {});
        expect(log).toEqual(['open a', 'paint a']);
        const panel = Promise.withResolvers<void>();
        const show = (file: string, loading?: Promise<void>) => act(async () => { view.rerender(page(file, loading)); });
        return { ...view, show, hide: () => show('a', panel.promise), loading: panel.promise,
          loaded: () => act(async () => { panel.resolve(); }) };
      }

      test('goes on when a Suspense boundary hides and shows the editor', async () => {
        const { hide, loaded } = await start();
        await hide();
        expect(shown).toBe(0);
        await loaded();
        expect(shown).toBe(1);
        expect(log).toEqual(['open a', 'paint a']);
      });

      test('ends every effect of the old file before the next one starts', async () => {
        const { show } = await start();
        await show('b');
        expect(log.slice(2)).toEqual(['close a', 'stop a', 'open b', 'paint b']);
      });

      test('opens a file that came while the editor was hidden', async () => {
        const { hide, show, loading, loaded } = await start();
        await hide();
        await show('b', loading);
        await loaded();
        expect(shown).toBe(1);
        expect(log.slice(2).sort()).toEqual(['close a', 'open b', 'paint b', 'stop a']);
        expect(log.indexOf('close a')).toBeLessThan(log.indexOf('open b'));
        expect(log.indexOf('stop a')).toBeLessThan(log.indexOf('paint b'));
      });

      test('ends before what takes its place starts', async () => {
        const { rerender } = await start();
        function Next() {
          const useStart = useLife === useDocumentLayoutEffect ? useLayoutEffect : useEffect;
          useStart(() => { log.push('next'); }, []);
          return null;
        }
        rerender(<Mode><Suspense fallback="Loading"><Next /></Suspense></Mode>);
        await act(async () => {});
        expect(log.slice(2, 5)).toEqual(['close a', 'stop a', 'next']);
      });

      for (const hidden of [false, true]) {
        test(`ends once when the editor goes ${hidden ? 'while it is hidden' : 'while it is shown'}`, async () => {
          const { hide, unmount } = await start();
          if (hidden) await hide();
          unmount();
          if (hidden) await Promise.resolve();
          expect(log.slice(2)).toEqual(['close a', 'stop a']);
          await act(async () => {});
          expect(log).toHaveLength(4);
        });
      }
    });
  }
}
