import weights from "@/content/generated/weights.json";
import release from "../engine.json";
import { readFile } from "node:fs/promises";
import { join } from "node:path";
import { Code, Section } from "@/components/Parts";
import { Headless } from "@/examples/Headless";
import { JavascriptStage } from "@/examples/JavascriptStage";
import { BETTEROFFICE, DOCS, type Site } from "@/lib/sites";
import { Article } from "./articles/Article";

async function Source({ format, name }: { format: "xlsx" | "pptx"; name: "headless" | "mount" | "viewer" }) {
  const file = `${name}.ts`;
  const source = await readFile(join(process.cwd(), "examples", format, file), "utf8");
  return <Code label={file}>{source}</Code>;
}

export function XlsxJavascript({ site }: { site: Site }) {
  return (
    <Article
      site={site}
      path="javascript"
      lead={
        <>
          <p>
            The spreadsheet editor is a React component, and a small mount function puts it on any page.
            To read cells, calculate formulas and write an Excel file without a grid, use <code>@betteroffice/xlsx</code> with no framework.
          </p>
          <p>
            Try a budget from a dance school. The school paid its teachers €45,800 instead of €47,900.
            How much more can it put aside at the end of the year?
          </p>
        </>
      }
      answer={<Headless format="xlsx" />}
      handover={<>For the same choice of a component or a JavaScript library for Word and PowerPoint, visit <a href={BETTEROFFICE}>BetterOffice</a>.</>}
    >
      <Section id="calculate" heading="Let the sheet do the maths">
        <div className="grid grid-cols-1 gap-item">
          <div className="prose">
            <p>
              Open the original and the downloaded copy side by side. The teachers’ bill is in D9.
              The school’s surplus is in D18. Cell D21 takes a share of the surplus for the reserve
              when the surplus is positive. The school sets that share in C20.
            </p>
            <p>
              A form on your site could ask for just the bill. Leave the rule for the reserve in the workbook.
              If the school changes the share next year, the form still works. You only need to keep the sheet
              name and cell addresses in step with the template.
            </p>
          </div>
          <Code label="Terminal">npm install @betteroffice/xlsx</Code>
          <Source format="xlsx" name="headless" />
          <div className="prose">
            <p>
              This file runs when you press the button. Pass <code>reviseBudget</code> a <code>Uint8Array</code>.
              For a file from a file picker, make one with <code>new Uint8Array(await file.arrayBuffer())</code>.
              The return value includes the finished workbook in <code>bytes</code>.
            </p>
            <p>
              The first read asks for the list of sheets. The next one uses the ID of Budget to read three cells at once.
              For a number you can multiply, take <code>cell.value.value</code> after checking its kind.
              For a number you want to print with the sheet’s thousands separators, take <code>displayText</code>.
              D21 is a good reason to keep both. The new reserve is €4,557.50, and the sheet rounds it to €4,558 for display.
            </p>
            <p>
              Changing D9 updates its dependents. Calling <code>recalculate()</code> just before saving also handles
              other formulas that arrived without a stored result. That matters if the next program to open the file
              can only read the <a href="/examples/openpyxl-formula-none">values stored alongside the formulas</a>.
            </p>
          </div>
        </div>
      </Section>
      <Section id="mount" heading="Put the grid in one element">
        <div className="grid grid-cols-1 gap-item">
          <p className="prose">
            To let someone inspect the rule or change the share, open the grid. Try 30% in C20 and look at D21.
            This starts with a fresh copy of the budget. Save it to see the bytes your page receives.
          </p>
          <JavascriptStage format="xlsx" />
          <Code label="Terminal">npm install @betteroffice/xlsx-react react react-dom</Code>
          <Source format="xlsx" name="mount" />
          <Code label="Your JavaScript, with a div whose id is grid">{`
import { mount } from "./mount";

const grid = document.getElementById("grid");
grid.style.height = "600px";
const response = await fetch("/budget.xlsx");
if (!response.ok) throw new Error("Budget unavailable.");
const remove = mount(grid, new Uint8Array(await response.arrayBuffer()));`}</Code>
          <div className="prose">
            <p>
              Compile the TypeScript file with your app. The page itself uses plain JavaScript.
              The adapter loads React and React DOM, version 18 or 19, and gives React control of just that element.
              Call <code>remove()</code> before reusing the element. Save first if you want to keep edits.
            </p>
            <p>
              With two arguments, Save downloads the workbook. Pass a third argument to handle the bytes yourself.
              That is how the example above makes a download link. Your callback could instead send the copy to your server.
            </p>
          </div>
        </div>
      </Section>
      <Section id="loading" heading="What the browser loads">
        <div className="prose">
          <p>
            The first button calls <code>initWasm()</code> to load WebAssembly. The full XLSX engine file in version
            {release.engine} is {weights.xlsx} MB before compression. The grid also loads JavaScript, a worker and fonts.
            This page waits for a click and serves those files locally.
          </p>
          <p>
            Check the <a href="/formulas">formula list</a> before relying on the totals in another workbook.
            For locked cells, refused changes and checking an old value before writing, see the{" "}
            <a href={`${DOCS}/docs/javascript#edit-xlsx-in-version-checked-batches`}>JavaScript guide to cell edits</a>.
          </p>
        </div>
      </Section>
    </Article>
  );
}

export function PptxJavascript({ site }: { site: Site }) {
  return (
    <Article
      site={site}
      path="javascript"
      lead={
        <>
          <p>
            You can list slide titles, change text and save a PowerPoint deck with <code>@betteroffice/pptx</code> in plain JavaScript, without React.
            The finished editor uses React, and you can mount it as a viewer inside an existing page.
          </p>
          <p>
            A workshop gives new staff three slides to read. Change “Your first week” to “Your first five days”
            and take the revised deck with you.
          </p>
        </>
      }
      answer={<Headless format="pptx" />}
      handover={<>See <a href={BETTEROFFICE}>BetterOffice</a> for the libraries that read and edit Word and Excel files alongside PowerPoint.</>}
    >
      <Section id="titles" heading="Which words are the title?">
        <div className="grid grid-cols-1 gap-item">
          <div className="prose">
            <p>
              The cover has a welcome line and a subtitle. Slide two has a heading, a list of jobs
              and a reminder to bring closed shoes. Taking the first line of text would depend on
              the order in which the author put those objects on the slide.
            </p>
            <p>
              A PowerPoint layout can give a box a job. On the cover, that job is <code>ctrTitle</code>,
              a centred title. On the other two slides it is <code>title</code>. The code looks for both.
              A slide with just a photo or a heading drawn in an ordinary text box gets an empty entry.
              It still counts as a slide.
            </p>
          </div>
          <Code label="Terminal">npm install @betteroffice/pptx</Code>
          <Source format="pptx" name="headless" />
          <div className="prose">
            <p>
              Pass <code>retitle</code> the bytes of the deck as a <code>Uint8Array</code>. It reads the shape list
              and takes the text range of each title. The range identifies one piece of text on one slide.
              Even if the same phrase appears in a bullet, that bullet stays put.
            </p>
            <p>
              The change has two checks. The version must still match the one we read, and the box must still say
              “Your first week”. Try this function on the revised file and the second check will stop it.
              Read the <a href={`${DOCS}/docs/javascript#edit-pptx-in-version-checked-batches`}>edit guide</a> for
              other ways to choose a range. A replacement must stay inside one paragraph.
            </p>
          </div>
        </div>
      </Section>
      <Section id="mount" heading="Turn the slides from your page">
        <div className="grid grid-cols-1 gap-item">
          <p className="prose">
            Here is the original welcome deck. Press Next twice to find the start time for work.
            Then go back one slide to see what happens on Friday. The buttons and page number belong to this page.
            You can leave them in place when you change the deck.
          </p>
          <JavascriptStage format="pptx" />
          <Code label="Terminal">npm install @betteroffice/pptx-react react react-dom</Code>
          <Source format="pptx" name="viewer" />
          <Code label="In your HTML">{`
<button type="button" id="prev">Previous</button>
<button type="button" id="next">Next</button>
<div id="slides" style="height: 480px"></div>`}</Code>
          <Code label="In your JavaScript">{`
import { show } from "./viewer";

const byId = id => document.getElementById(id);
const response = await fetch("/layouts-and-theme.pptx");
if (!response.ok) throw new Error("Deck unavailable.");
const file = new Uint8Array(await response.arrayBuffer());
const remove = show(byId("slides"), file, byId("prev"), byId("next"));`}</Code>
          <p className="prose">
            <code>goToSlide</code> counts from one and answers <code>false</code> if there is no such slide. The TypeScript file uses React and
            React DOM 18 or 19 inside the slide container; the rest of the page needs none. Call <code>remove()</code> when you close the
            viewer or before you show another deck.
          </p>
          <details className="min-w-0">
            <summary className="mb-3 cursor-pointer text-sm font-medium">Show the version above, with page number and disabled buttons</summary>
            <div className="grid grid-cols-1 gap-item">
              <Source format="pptx" name="mount" />
              <p className="prose">
                A small <a href={`${DOCS}/docs/javascript#host-pptx-editor-plugins`}>editor plugin</a> follows the slide on screen, so the
                number is right even when someone clicks a small picture on the left.
              </p>
            </div>
          </details>
        </div>
      </Section>
      <Section id="limits" heading="Reading a deck and showing it">
        <div className="prose">
          <p>
            The title list needs no canvas or fonts. It does load WebAssembly through <code>initWasm()</code>.
            The full PPTX engine file in {release.engine} is {weights.pptx} MB before compression. The viewer also loads a worker and
            the faces it needs from the <a href={`${DOCS}/docs/fonts`}>bundled fonts</a>.
          </p>
          <p>
            Read-only mode lets people move through slides and select text. It blocks changes in the viewer.
            Anyone who can fetch the file can still keep a copy. To let people change the slides here too,
            see the <a href="/examples/react">editable example with Save</a>.
          </p>
        </div>
      </Section>
    </Article>
  );
}
