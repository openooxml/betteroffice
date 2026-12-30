export type SiteKey = "pptx" | "xlsx" | "docx";

export interface SitePage {
  /** Path below the host; the home page is the empty string. */
  path: string;
  title: string;
  description: string;
  heading: string;
  /** Day an article went online, as YYYY-MM-DD. Only articles have one. */
  published?: string;
}

export interface Site {
  key: SiteKey;
  host: string;
  /** Name of the file type in running text. */
  app: string;
  noun: string;
  /** The other two formats, as the sentence that leads to betteroffice.dev names them. */
  others: string;
  pages: SitePage[];
}

export const BETTEROFFICE = "https://betteroffice.dev";
export const DOCS = "https://docs.betteroffice.dev";
export const CORPUS = "https://corpus.betteroffice.dev";
export const DEMO = "https://demo.betteroffice.dev";
export const REPO = "https://github.com/openooxml/betteroffice";
export const BENCHMARKS = "https://benchmarks.betteroffice.dev";
export const NOTICES = `${REPO}/blob/main/THIRD-PARTY-NOTICES.md`;

export const SITES: Site[] = [
  {
    key: "pptx",
    host: "pptx-editor.ai",
    app: "PowerPoint",
    noun: "presentation",
    others: "Word and Excel",
    pages: [
      {
        path: "",
        title: "Open-Source PPTX Editor for React – BetterOffice",
        description:
          "Open, edit and save PowerPoint files inside your own web app. Try the editor on this page, then add it with one npm package. Apache-2.0.",
        heading: "An open-source PPTX editor for React",
      },
      {
        path: "editor",
        title: "Open and Edit a PPTX File – BetterOffice",
        description:
          "Open a .pptx file, change it and save it again, in your browser. The file is not uploaded, and no account is needed.",
        heading: "Open and edit a PPTX file",
      },
      {
        path: "compatibility",
        title: "What Works in PPTX Files, With Sample Decks – BetterOffice",
        description:
          "Seven sample decks: tables, charts, layouts, notes, pictures and animations. Each was edited and saved, and every part of the file compared.",
        heading: "What works in a PPTX file",
      },
      {
        path: "compare",
        title: "PPTX Editor: What Is Free, What Costs Extra – BetterOffice",
        description:
          "Collaboration, editing from code, comments and PDF export: which open-source PowerPoint editor for the web has them free, and what we do not have.",
        heading: "What is free, and what costs extra",
      },
      {
        path: "javascript",
        title: "JavaScript PPTX Editor for Apps Without React – BetterOffice",
        description:
          "List slide titles, change text and save a PPTX file in JavaScript without React. Try a read-only viewer with your own Previous and Next buttons.",
        heading: "PowerPoint files in JavaScript, with or without React",
      },
      {
        path: "examples/react",
        title: "Edit PowerPoint Slides in a React App – BetterOffice",
        description:
          "A complete React example: load a PPTX file, edit its slides in the browser and get the saved file back. With code, a sample deck and the known limits.",
        heading: "Edit PowerPoint slides in a React app",
        published: "2026-12-30",
      },
    ],
  },
  {
    key: "xlsx",
    host: "xlsx-editor.ai",
    app: "Excel",
    noun: "workbook",
    others: "Word and PowerPoint",
    pages: [
      {
        path: "",
        title: "Open-Source XLSX Editor for React – BetterOffice",
        description:
          "Open, calculate, edit and save Excel files inside your own web app. Try the editor on this page, then add it with one npm package. Apache-2.0.",
        heading: "An open-source XLSX editor for React",
      },
      {
        path: "editor",
        title: "Open and Edit an XLSX File – BetterOffice",
        description:
          "Open an .xlsx file, change cells and formulas and save it again, in your browser. The file is not uploaded, and no account is needed.",
        heading: "Open and edit an XLSX file",
      },
      {
        path: "formulas",
        title: "Which Excel Formulas Work: Full List and Checks – BetterOffice",
        description:
          "Every Excel function the editor calculates, by category, and worked examples compared with the results in Microsoft's own documentation.",
        heading: "Which Excel formulas work",
      },
      {
        path: "javascript",
        title: "JavaScript XLSX Editor for Apps Without React – BetterOffice",
        description:
          "Read cells, change a number, recalculate and save an Excel file in JavaScript without React. Try the code or mount a grid on an existing page.",
        heading: "Excel files in JavaScript, with or without React",
      },
      {
        path: "examples/formatting",
        title: "Edit XLSX in the Browser and Keep the Formatting – BetterOffice",
        description:
          "Change one number in an Excel report, then compare cells, formats, borders and chart data before and after saving. Check your own XLSX file locally.",
        heading: "Change a number, keep the formatting",
        published: "2026-12-30",
      },
      {
        path: "examples/openpyxl-formula-none",
        title: "openpyxl Formula Returns None: Three Fixes – BetterOffice",
        description:
          "openpyxl writes formulas but does not calculate them, so a new workbook has no stored result. Three ways to get the value in Python, with code.",
        heading: "openpyxl returns None for a formula: three ways to get the value",
        published: "2026-12-30",
      },
    ],
  },
  {
    key: "docx",
    host: "docx-editor.ai",
    app: "Word",
    noun: "document",
    others: "Excel and PowerPoint",
    pages: [
      {
        path: "",
        title: "Open-Source DOCX Editor for React – BetterOffice",
        description:
          "Open, edit and save Word files inside your own web app, with tracked changes and comments. Try it on this page. One npm package, Apache-2.0.",
        heading: "An open-source DOCX editor for React",
      },
      {
        path: "editor",
        title: "Open and Edit a DOCX File – BetterOffice",
        description:
          "Open a .docx file, edit it with tracked changes and save it again, in your browser. The file is not uploaded, and no account is needed.",
        heading: "Open and edit a DOCX file",
      },
      {
        path: "tracked-changes",
        title: "Tracked Changes and Comments in a Web App – BetterOffice",
        description:
          "How a DOCX file stores insertions, deletions and comments, how to show, accept and reject them in React, and what is left in the file after saving.",
        heading: "Tracked changes and comments in a web app",
      },
      {
        path: "compatibility",
        title: "Does the File Survive? DOCX Save Tests – BetterOffice",
        description:
          "One word added, the DOCX saved in two ways, and every element counted before and after. Five documents, or your own, tested in your browser.",
        heading: "Does the file survive?",
      },
      {
        path: "compare",
        title: "DOCX Editor: What Is Free, What Costs Extra – BetterOffice",
        description:
          "Tracked changes, comments, collaboration and PDF export: which open-source Word editor for the web has them free, and which features we do not have.",
        heading: "What is free, and what costs extra",
      },
      {
        path: "examples/accept-tracked-changes",
        title: "Accept All Tracked Changes in DOCX by Command – BetterOffice",
        description:
          "Accept or reject the tracked changes in a Word file from the terminal, for one file or a whole folder. Commands, a sample file and the limits.",
        heading: "Accept or reject all tracked changes from the command line",
        published: "2026-12-30",
      },
      {
        path: "examples/nextjs",
        title: "Add a DOCX Editor to Next.js – BetterOffice",
        description:
          "Put a Word editor into a Next.js app with three files: the editor without server render, the page, and a route that loads and stores the DOCX.",
        heading: "Add a DOCX editor to Next.js",
        published: "2026-12-30",
      },
    ],
  },
];

export function findSite(key: string): Site | undefined {
  return SITES.find((site) => site.key === key);
}

export function findPage(site: Site, path: string): SitePage | undefined {
  return site.pages.find((page) => page.path === path);
}

export function pageUrl(site: Site, path: string): string {
  return `https://${site.host}/${path}`;
}

export function sitemap(site: Site): string {
  const urls = site.pages.map((page) => `  <url><loc>${pageUrl(site, page.path)}</loc></url>`).join("\n");
  return `<?xml version="1.0" encoding="UTF-8"?>\n<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">\n${urls}\n</urlset>\n`;
}
