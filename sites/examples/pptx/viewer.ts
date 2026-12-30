import { createElement } from "react";
import { createRoot } from "react-dom/client";
import { definePptxPlugin, PptxEditor, type PptxAsyncEditorProps } from "@betteroffice/pptx-react";

export function show(
  element: HTMLElement,
  file: Uint8Array,
  previous: HTMLButtonElement,
  next: HTMLButtonElement,
) {
  const root = createRoot(element);
  let slide = 1;
  const follow = definePptxPlugin({
    id: "current-slide",
    createState: () => null,
    onEvent(_, event) {
      if (event.type === "layout-change" && event.layout) slide = event.layout.slide;
    },
  });
  const props: PptxAsyncEditorProps = {
    file,
    readOnly: true,
    showToolbar: false,
    plugins: [follow],
    onReady(api) {
      const session = new AbortController();
      const { signal } = session;
      const go = async (to: number) => {
        try {
          if (await api.goToSlide(to)) slide = to;
        } catch {
          if (!signal.aborted) alert("Could not open that slide. Try again.");
        }
      };
      previous.addEventListener("click", () => void go(slide - 1), { signal });
      next.addEventListener("click", () => void go(slide + 1), { signal });
      return () => session.abort();
    },
  };
  root.render(createElement(PptxEditor, props));
  return () => root.unmount();
}
