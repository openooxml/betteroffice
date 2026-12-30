import { readFile } from "node:fs/promises";
import { join } from "node:path";
import { Code, Section } from "@/components/Parts";
import { FormattingTool } from "@/examples/xlsx/FormattingTool";
import { BETTEROFFICE, DOCS, type Site } from "@/lib/sites";
import { Article } from "./Article";

export async function Formatting({ site }: { site: Site }) {
  const source = (name: string) => readFile(join(process.cwd(), "examples/xlsx", name), "utf8");
  const [edit, compare] = await Promise.all([source("formatting.ts"), source("compare.ts")]);
  return (
    <Article
      site={site}
      path="examples/formatting"
      lead={
        <p>
          The couriers counted 1,425 trips in April. Put in a new count and save a copy of their Excel report.
          The browser opens both files to check the cells, column widths, merged heading, number formats, borders
          and chart. You can try your own workbook here too. Your file stays on this device.
        </p>
      }
      answer={<FormattingTool />}
      handover={<>For tools to edit Word and PowerPoint files in the browser too, see <a href={BETTEROFFICE}>BetterOffice</a>.</>}
    >
      <Section id="changes" heading="Why does May change too?">
        <div className="prose">
          <p>
            Try 1,500 trips. April now beats March. The percentage in F8 goes from a fall of 3.7% to a rise
            of 1.4%. May still has 1,690 trips, but it has a bigger month to beat. Its growth in F9 drops
            from 18.6% to 12.7%. The total in B11 goes up by 75.
          </p>
          <p>
            That accounts for four changed cells, including B8 itself. Look at the style references on the next
            line of the table. A cell can keep its style even when the number changes. In F8 the same format
            shows a negative number in red and puts a plus sign in front of a positive one.
          </p>
          <p>
            The chart keeps its own copy of the monthly counts. If that copy stayed the same, April’s bar
            could show the old figure. The check counts the stored numbers separately so you can see whether
            the rest of the chart changed as well.
          </p>
        </div>
      </Section>
      <Section id="code" heading="Write one number into the original sheet">
        <div className="grid grid-cols-1 gap-item">
          <p className="prose">
            These are the files behind the form. Pass the original bytes, tab name, address and number to{" "}
            <code>changeNumber</code>. For the report, use <code>changeNumber(bytes, "Couriers", "B8", 1500)</code>.
            The function reads the cell first so you cannot accidentally replace a formula with its current result.
          </p>
          <Code label="Terminal">npm install @betteroffice/xlsx fflate</Code>
          <Code label="formatting.ts">{edit}</Code>
          <p className="prose">
            The editor writes the number, recalculates the workbook and returns new bytes. Keep the original until
            you have checked the copy. A program that needs only the new totals can{" "}
            <a href="/javascript">read them directly in JavaScript</a>.
          </p>
          <details className="min-w-0">
            <summary className="mb-3 cursor-pointer text-sm font-medium">See the XML comparison code</summary>
            <Code label="compare.ts">{compare}</Code>
          </details>
        </div>
      </Section>
      <Section id="counts" heading="What the table counts">
        <div className="prose">
          <p>
            An .xlsx file is a ZIP archive. The check opens the worksheet, style and chart XML inside each copy.
            It pairs cells by worksheet file and address. In the report, <code>sheet1!B8</code> means B8 on the Couriers tab.
            “Same” means the two records match after the browser reads the XML.
          </p>
          <p>
            The title spans A1 to F1. That is one merged range. A width record can cover several columns, and
            many cells can share one border. The table counts those definitions once. It checks which style each
            cell uses separately. If a sheet has conditional formatting, it also compares the blocks of rules
            and the styles they can apply.
          </p>
          <p>
            The courier report has no conditional rule. To try one, download the{" "}
            <a href="/samples/xlsx/budget.xlsx" download>school budget</a>, choose “Check your own .xlsx”
            and put 45800 in D9. The rule highlights negative differences in column E and their labels in F.
          </p>
        </div>
      </Section>
      <Section id="limits" heading="Where this check stops">
        <div className="prose">
          <p>
            Saving can change other parts of the file. In this report the saved workbook asks Excel to calculate
            again on open. Some XML files also lose a final line break. The table checks the records listed above.
            It cannot tell you whether two screens or printouts look alike.
          </p>
          <p>
            For your own file, pick a number you typed in. The engine refuses writes to locked cells on a protected
            sheet, cells inside an array formula and cells after the first in a merged range. See the{" "}
            <a href={`${DOCS}/docs/javascript#edit-xlsx-in-version-checked-batches`}>rules for cell edits</a>.
          </p>
          <p>
            This browser example needs explicit cell addresses and reads up to 16 MB of worksheet, style and chart
            XML per file. A workbook can be small on disk and much larger once unpacked.
          </p>
        </div>
      </Section>
    </Article>
  );
}
