import { createElement } from "react";
import { createRoot } from "react-dom/client";
import { definePptxPlugin, PptxEditor, type PptxAsyncEditorProps } from "@betteroffice/pptx-react";

export function mount(
  element: HTMLElement,
  file: Uint8Array,
  previous: HTMLButtonElement,
  next: HTMLButtonElement,
  status: HTMLElement,
) {
  const root = createRoot(element);
  let page = 1;
  let count = 0;
  let busy = false;

  function show(message = "") {
    previous.disabled = !count || page <= 1;
    next.disabled = page >= count;
    const text = message || (count ? "Slide " + page + " of " + count : "Opening slides");
    if (status.textContent !== text) status.textContent = text;
  }

  const follow = definePptxPlugin({
    id: "page-number",
    createState: () => null,
    onEvent(_, event) {
      if (event.type === "layout-change" && event.layout) {
        page = event.layout.slide;
        show();
      }
    },
  });

  show();
  const props: PptxAsyncEditorProps = {
    file,
    readOnly: true,
    showToolbar: false,
    plugins: [follow],
    fontSource: { bundled: { packs: ["latin"] } },
    style: { height: "100%" },
    onError: error => show(error.message),
    onReady(api) {
      const session = new AbortController();
      const { signal } = session;
      async function move(to: number) {
        if (busy) return;
        busy = true;
        let message = "";
        try {
          if (await api.goToSlide(to)) page = to;
          else message = "Could not open that slide.";
        } catch {
          message = "Slide navigation failed.";
        } finally {
          busy = false;
          if (!signal.aborted) show(message);
        }
      }
      previous.addEventListener("click", () => void move(page - 1), { signal });
      next.addEventListener("click", () => void move(page + 1), { signal });
      api.readContent().then(read => {
        if (signal.aborted) return;
        if (!read.ok) return show(read.failure.message);
        count = read.slides.length;
        show();
      }).catch(() => {
        if (!signal.aborted) show("Could not read the slide count.");
      });
      return () => {
        session.abort();
        previous.disabled = next.disabled = true;
      };
    },
  };
  root.render(createElement(PptxEditor, props));
  return () => root.unmount();
}
