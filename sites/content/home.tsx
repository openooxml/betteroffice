import release from "../engine.json";
import { DOCS, REPO, type SiteKey } from "@/lib/sites";

const VERSION = release.engine.split(".").slice(0, 2).join(".");

export interface HomeContent {
  /** Plain sentences for llms.txt. */
  facts: string[];
  install: { intro: React.ReactNode; code: string; file: string; after: React.ReactNode };
  limits: { heading: string; items: React.ReactNode[] };
  questions: { q: string; a: React.ReactNode }[];
}

const files = {
  q: "Is my file uploaded when I try it here?",
  a: (
    <p>
      No. The page reads the file from your disk and the editor works on it in your browser. Nothing is sent to a
      server, and nothing is kept when you close the page.
    </p>
  ),
};

const licence = {
  q: "What does it cost, and may I use it in a closed product?",
  a: (
    <p>
      Nothing. The code is under the Apache-2.0 licence, which allows commercial and closed-source use; the open fonts
      that come with it are under the SIL Open Font License. There is no paid edition with extra functions. Everything is on{" "}
      <a href={REPO}>GitHub</a>.
    </p>
  ),
};

const fonts = {
  q: "Where do the fonts come from?",
  a: (
    <p>
      When a font is missing, the editor uses an open one with similar character widths. Line breaks can still differ.
      You can <a href={`${DOCS}/docs/fonts`}>serve the fonts yourself</a> or use the default font host.
    </p>
  ),
};

export const HOME: Record<SiteKey, HomeContent> = {
  pptx: {
    facts: [
      "Opens, edits and saves .pptx files in the browser. No server has to convert the file.",
      "Live collaboration, agent proposals and comments from code are in the free package. There is no paid edition.",
      "A React component for React 18 and 19. `@betteroffice/pptx` is the same engine without a framework.",
      "For collaboration you provide the connection and the sign-in. Adding or deleting table rows and columns is refused while several people edit.",
      "Proposals of an agent stay in the page until a person accepts or rejects them. They are not written into the file.",
      "Does not have: comment controls in the editor, changing chart data, playing animations, PDF export, a Vue component, the old .ppt format.",
    ],
    install: {
      intro: (
        <p>
          The editor works with React 18 or 19. On a plain JavaScript page you can{" "}
          <a href="/javascript">change slide titles without React or add a read-only viewer</a>.
        </p>
      ),
      code: `
import { PptxEditor } from "@betteroffice/pptx-react";

export function Presentation({ bytes }: { bytes: Uint8Array }) {
  return (
    <div style={{ height: 720 }}>
      <PptxEditor
        file={bytes}
        onSave={(saved) => fetch("/decks/42", { method: "PUT", body: saved.slice() })}
      />
    </div>
  );
}`,
      file: "Presentation.tsx",
      after: (
        <p>
          The editor fills its container, so give that a height. <code>onSave</code> receives the finished .pptx file;
          without it, saving downloads the file. In Next.js, load the component in the browser only. All options, the
          editing API and shared editing are in the{" "}
          <a href={`${DOCS}/docs/javascript`}>BetterOffice documentation</a>.
        </p>
      ),
    },
    limits: {
      heading: "What to know before you choose it",
      items: [
        <>It opens .pptx files. The old .ppt format from before 2007 has to be converted first.</>,
        <>Slide spacing and line breaks can differ from PowerPoint.</>,
        <>The project is young, version {VERSION}, and its interfaces can still change between minor versions.</>,
      ],
    },
    questions: [
      files,
      licence,
      {
        q: "Can I use it without React?",
        a: (
          <p>
            Yes. <code>@betteroffice/pptx</code> is the same engine without an interface: it opens a deck, changes it,
            draws slides onto a canvas and saves. There are also packages for Rust and Python; the{" "}
            <a href={`${DOCS}/docs/packages`}>package guide</a> lists them.
          </p>
        ),
      },
      {
        q: "Can an AI agent edit the deck?",
        a: (
          <p>
            Yes. An agent can propose changes, and a person sees them before and after and accepts or rejects them. The
            tools are in <code>@betteroffice/agents</code>, described under <a href={`${DOCS}/docs/agents`}>agents</a>.
          </p>
        ),
      },
      fonts,
    ],
  },
  xlsx: {
    facts: [
      "Opens, calculates, edits and saves .xlsx files in the browser. No server has to calculate or convert the file.",
      "Live collaboration, agent proposals and version-checked edits from code are in the free package. There is no paid edition.",
      "A React component for React 18 and 19. `@betteroffice/xlsx` is the same engine without a framework, also for Node.js.",
      "For collaboration you provide the connection and the sign-in. Adding, deleting or moving rows, columns and sheets is refused while several people edit.",
      "Proposals of an agent stay in the page until a person accepts or rejects them. They are not written into the file.",
      "Does not have: comments, tracked changes, PDF export, a Vue component, the old .xls format.",
    ],
    install: {
      intro: (
        <p>
          The editor works with React 18 or 19. See how to{" "}
          <a href="/javascript">calculate a workbook in plain JavaScript or add the grid to an existing page</a>.
        </p>
      ),
      code: `
import { XlsxEditor } from "@betteroffice/xlsx-react";

export function Workbook({ bytes }: { bytes: Uint8Array }) {
  return (
    <div style={{ height: 600 }}>
      <XlsxEditor
        file={bytes}
        fileName="budget.xlsx"
        showSheetHeaders
        onSave={(saved) => fetch("/workbooks/42", { method: "PUT", body: saved.slice() })}
      />
    </div>
  );
}`,
      file: "Workbook.tsx",
      after: (
        <p>
          The editor fills its container, so give that a height. <code>showSheetHeaders</code> turns on the column
          letters and row numbers. <code>onSave</code> receives the finished .xlsx file; without it, saving downloads
          the file. In Next.js, load the component in the browser only. All options, the
          editing API and shared editing are in the{" "}
          <a href={`${DOCS}/docs/javascript`}>BetterOffice documentation</a>.
        </p>
      ),
    },
    limits: {
      heading: "What to know before you choose it",
      items: [
        <>It opens .xlsx files. The old .xls format from before 2007 has to be converted first.</>,
        <>It has no tracked changes and no comment tools.</>,
        <>The project is young, version {VERSION}, and its interfaces can still change between minor versions.</>,
      ],
    },
    questions: [
      files,
      licence,
      {
        q: "Can I use it without React, or on a server?",
        a: (
          <p>
            Yes. <code>@betteroffice/xlsx</code> is the same engine without an interface, for the browser and for
            Node.js. There are also packages for Rust and Python; the <a href={`${DOCS}/docs/packages`}>package guide</a>{" "}
            lists them.
          </p>
        ),
      },
      {
        q: "Is it a library for reading files or an editor?",
        a: (
          <p>
            An editor: a grid people click and type in. If you only want to read values from a file in code, the engine
            package alone is smaller and enough. You can also{" "}
            <a href="/examples/formatting">change one number and check which formats survive the save</a>.
          </p>
        ),
      },
      fonts,
    ],
  },
  docx: {
    facts: [
      "Opens, edits and saves .docx files in the browser. No server has to convert the file.",
      "Tracked changes, comments, live collaboration and agent proposals are in the free package. There is no paid edition.",
      "A React component for React 18 and 19. `@betteroffice/docx` is the same engine without a framework.",
      "For collaboration you provide the connection and the sign-in. Two small relay servers are in the repository.",
      "People suggest changes, accept or reject them and write comments. A suggestion carries a name and a date.",
      "Does not have: PDF export in the browser, hyphenation, a Vue component, the old .doc format.",
    ],
    install: {
      intro: (
        <p>
          The editor is a React component, for React 18 or 19. No React in your app? The same engine comes without it, as{" "}
          <code>@betteroffice/docx</code>: see the <a href={`${DOCS}/docs/packages`}>package guide</a>.
        </p>
      ),
      code: `
import { DocxEditor } from "@betteroffice/docx-react";
import "@betteroffice/docx-react/styles.css";

export function Contract({ file }: { file: File }) {
  return (
    <div style={{ height: 720 }}>
      <DocxEditor
        documentBuffer={file}
        mode="suggesting"
        author="Dana Reyes"
        showFileOpen={false}
        downloadOnSave={false}
        onSave={(saved) => fetch("/contracts/42", { method: "PUT", body: saved })}
      />
    </div>
  );
}`,
      file: "Contract.tsx",
      after: (
        <p>
          <code>mode=&quot;suggesting&quot;</code> turns typing and deleting into suggestions under the name in{" "}
          <code>author</code>. <code>onSave</code> receives the finished .docx file. In Next.js, load the component in
          the browser only. All options, the editing API and shared editing are in the{" "}
          <a href={`${DOCS}/docs/javascript`}>BetterOffice documentation</a>.
        </p>
      ),
    },
    limits: {
      heading: "What to know before you choose it",
      items: [
        <>It opens .docx files. The old .doc format from before 2007 has to be converted first.</>,
        <>
          It has no PDF export in the browser, no hyphenation and no Vue component. If you need one of them,{" "}
          <a href="/compare" className="textlink">
            compare it with docx-editor.dev
          </a>
          .
        </>,
        <>The project is young, version {VERSION}, and its interfaces can still change between minor versions.</>,
      ],
    },
    questions: [
      files,
      licence,
      {
        q: "Is this the editor from docx-editor.dev?",
        a: (
          <p>
            No. That is a separate project by EigenPal Inc. Our DOCX engine is written in Rust; the design of the API and
            portions of the TypeScript packages derive from EigenPal&rsquo;s Apache-2.0 editor, version 1.9.0, and the{" "}
            <a href={`${REPO}/blob/main/THIRD-PARTY-NOTICES.md`}>notices</a> say so.
          </p>
        ),
      },
      fonts,
    ],
  },
};
