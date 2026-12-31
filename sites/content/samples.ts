import type { SiteKey } from "@/lib/sites";
import type { Sample } from "@/components/EditorHost";

export const SAMPLES: Record<SiteKey, Sample[]> = {
  pptx: [
    { file: "text-and-shapes.pptx", label: "Text and shapes" },
    { file: "table.pptx", label: "Table" },
    { file: "chart.pptx", label: "Chart" },
    { file: "layouts-and-theme.pptx", label: "Layouts and theme" },
    { file: "speaker-notes.pptx", label: "Speaker notes" },
    { file: "pictures.pptx", label: "Pictures" },
    { file: "transitions-and-animation.pptx", label: "Transitions and animation" },
  ],
  xlsx: [
    { file: "budget.xlsx", label: "Budget" },
    { file: "lookup-and-dates.xlsx", label: "Lookup and dates" },
    { file: "formatting.xlsx", label: "Formatting" },
  ],
  docx: [
    { file: "tracked-changes.docx", label: "Agreement with tracked changes" },
    { file: "comments.docx", label: "Comments" },
    { file: "headers-and-numbering.docx", label: "Headers and numbering" },
    { file: "table.docx", label: "Table" },
    { file: "contract-clean.docx", label: "Agreement without changes" },
  ],
};
