import type { SiteKey } from "@/lib/sites";
import DocxFinale from "./docx";
import PptxFinale from "./pptx";
import XlsxFinale from "./xlsx";

export { DocxFinale, PptxFinale, XlsxFinale };
export const FINALES = { docx: DocxFinale, xlsx: XlsxFinale, pptx: PptxFinale } satisfies Record<SiteKey, React.ComponentType>;
export default FINALES;
