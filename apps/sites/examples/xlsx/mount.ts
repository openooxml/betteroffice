import { createElement } from "react";
import { createRoot } from "react-dom/client";
import { XlsxEditor, type XlsxAsyncEditorProps } from "@betteroffice/xlsx-react";

export function mount(
  element: HTMLElement,
  file: Uint8Array,
  onSave?: (bytes: Uint8Array) => void,
) {
  const root = createRoot(element);
  const props: XlsxAsyncEditorProps = {
    file,
    fileName: "budget.xlsx",
    showSheetHeaders: true,
    fontSource: { bundled: { packs: ["latin"] } },
    style: { height: "100%" },
    onSave,
  };
  root.render(createElement(XlsxEditor, props));
  return () => root.unmount();
}
