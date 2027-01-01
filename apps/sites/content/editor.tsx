import { Code } from "@/components/Parts";
import type { SiteKey } from "@/lib/sites";

interface Part {
  id: string;
  heading: string;
  body: React.ReactNode;
}

const privacy: Part = {
  id: "privacy",
  heading: "What happens to your file",
  body: (
    <p>
      The page reads it from your disk into the memory of this browser tab. The editor, the fonts and the sample files
      come from this site; your file is not sent anywhere. Close the tab and it is gone, so save a copy first.
    </p>
  ),
};

const build = (name: string, code: string): Part => ({
  id: "build",
  heading: "Put this editor into your own app",
  body: (
    <>
      <p>
        This page is the npm package <code>{name}</code> with a file button around it. The component needs a box with a height and the
        bytes of a file. In Next.js, load it in the browser only.
      </p>
      <Code label={`npm install ${name}`}>{code}</Code>
      <p>
        Saving to your server, shared editing and agent proposals are on the <a href="/#install">home page</a>.
      </p>
    </>
  ),
});

export const EDITOR: Record<SiteKey, Part[]> = {
  pptx: [
    {
      id: "how",
      heading: "How to edit a PowerPoint file here",
      body: (
        <ol>
          <li>Choose &ldquo;Open your .pptx file&rdquo;, or drop a file onto the editor.</li>
          <li>Double-click a text to change it. Drag a shape to move it. Pick a slide from the small pictures.</li>
          <li>Undo with Ctrl+Z, on a Mac with ⌘Z.</li>
          <li>Choose &ldquo;Save a copy&rdquo;. You get a normal .pptx file, the format PowerPoint uses.</li>
        </ol>
      ),
    },
    privacy,
    build("@betteroffice/pptx-react", `import { PptxEditor } from "@betteroffice/pptx-react";

export function Deck({ file }: { file: Uint8Array }) {
  return (
    <div style={{ height: 600 }}>
      <PptxEditor file={file} />
    </div>
  );
}`),
    {
      id: "more",
      heading: "Fonts and formats",
      body: (
        <p>
          When a common Office font is missing, the editor uses an open one with similar character widths. An older .ppt file opens here
          once you have saved it as .pptx in PowerPoint. <a href="/compatibility">What works in a PPTX file</a> shows
          seven sample decks, edited and saved.
        </p>
      ),
    },
  ],
  xlsx: [
    {
      id: "how",
      heading: "How to edit an Excel file here",
      body: (
        <ol>
          <li>Choose &ldquo;Open your .xlsx file&rdquo;, or drop a file onto the editor.</li>
          <li>Click a cell and type. A formula starts with an equals sign, as in Excel.</li>
          <li>Press Enter to recalculate.</li>
          <li>Choose &ldquo;Save a copy&rdquo;. You get a normal .xlsx file, the format Excel uses.</li>
        </ol>
      ),
    },
    privacy,
    build("@betteroffice/xlsx-react", `import { XlsxEditor } from "@betteroffice/xlsx-react";

export function Workbook({ file }: { file: Uint8Array }) {
  return (
    <div style={{ height: 600 }}>
      <XlsxEditor file={file} showSheetHeaders />
    </div>
  );
}`),
    {
      id: "more",
      heading: "Formulas and formats",
      body: (
        <p>
          <a href="/formulas">Which Excel formulas work</a> shows which functions the editor calculates and which
          keep the result that Excel stored. An older .xls file opens here once you have saved it as .xlsx in Excel.
        </p>
      ),
    },
  ],
  docx: [
    {
      id: "how",
      heading: "How to edit a Word file here",
      body: (
        <ol>
          <li>Choose &ldquo;Open your .docx file&rdquo;, or drop a file onto the editor.</li>
          <li>Click into the text and type.</li>
          <li>
To record your edits as tracked changes, switch from Editing to Suggesting in the toolbar. On a small
            screen it is behind the three dots.
          </li>
          <li>Choose &ldquo;Save a copy&rdquo;. You get a normal .docx file, the format Word uses.</li>
        </ol>
      ),
    },
    privacy,
    build("@betteroffice/docx-react", `import { DocxEditor } from "@betteroffice/docx-react";
import "@betteroffice/docx-react/styles.css";

export function Document({ file }: { file: File }) {
  return (
    <div style={{ height: 720 }}>
      <DocxEditor documentBuffer={file} />
    </div>
  );
}`),
    {
      id: "more",
      heading: "Fonts and formats",
      body: (
        <p>
          When a common Office font is missing, the editor uses an open one with similar character widths. The text and the changes in
          the file stay the same. An older .doc file opens here once you have saved it as .docx in Word.
        </p>
      ),
    },
  ],
};
