import { Code, Section } from "@/components/Parts";
import values from "@/content/generated/xlsx-order.json";
import { ValueTool } from "@/examples/xlsx/ValueTool";
import { DOCS, type Site } from "@/lib/sites";
import { Article } from "./Article";

export function OpenpyxlFormulaNone({ site }: { site: Site }) {
  return (
    <Article
      site={site}
      path="examples/openpyxl-formula-none"
      lead={
        <>
          <p>
            openpyxl writes formulas, but it does not calculate them. A workbook it has just made holds <code>=SUM(D2:D3)</code> and no
            result, so <code>data_only=True</code> gives you <code>None</code>. Something has to calculate the file once and store the
            results.
          </p>
          <p>You can do that here, in your browser, or with one of the three ways below.</p>
        </>
      }
      answer={<ValueTool sample={values} />}
    >
      <Section id="see" heading="See it happen">
        <div className="grid grid-cols-1 gap-item">
          <Code label="order.py">{`
from openpyxl import Workbook, load_workbook

book = Workbook()
sheet = book.active
sheet.append(["Item", "Price", "Count", "Total"])
sheet.append(["Chair", 89.5, 4, "=B2*C2"])
sheet.append(["Desk", 240, 2, "=B3*C3"])
sheet.append(["Sum", None, None, "=SUM(D2:D3)"])
book.save("order.xlsx")

print(load_workbook("order.xlsx", data_only=True).active["D4"].value)`}</Code>
          <p className="prose">
            It prints <code>None</code>. An .xlsx file has two places for a formula cell: one for the formula, one for its last result.
            Excel fills both when it saves. openpyxl fills the first and leaves the second empty. Its{" "}
            <a href="https://openpyxl.readthedocs.io/en/stable/usage.html">own documentation</a> says that it never evaluates a formula.
          </p>
        </div>
      </Section>
      <Section id="excel" heading="1. Open it in Excel and save">
        <p className="prose">
          Excel calculates the workbook when it opens it, and stores the results when you save. For one file on your own computer, this is
          the quickest way and the most exact.
        </p>
      </Section>
      <Section id="libreoffice" heading="2. LibreOffice without a window">
        <div className="grid grid-cols-1 gap-item">
          <Code label="Terminal">soffice --headless --convert-to xlsx --outdir converted order.xlsx</Code>
          <p className="prose">
            Good when LibreOffice is on the server already. It writes the whole file anew, so compare the layout if that matters. The
            output folder must be a different one, or it replaces your file.
          </p>
        </div>
      </Section>
      <Section id="python" heading="3. Calculate in Python">
        <div className="grid grid-cols-1 gap-item">
          <Code label="Terminal">pip install betteroffice-xlsx</Code>
          <Code label="calculate.py">{`
from betteroffice_xlsx import Workbook

book = Workbook.open_path("order.xlsx")
book.recalculate()
print(book["Sheet"]["D4"])
book.save_path("order-calculated.xlsx")`}</Code>
          <p className="prose">
            It needs neither Excel nor LibreOffice. This is our own package, the same engine that runs in the table above. openpyxl then
            reads the value from <code>order-calculated.xlsx</code>.
          </p>
          <Code label="A whole folder">{`
from pathlib import Path
from betteroffice_xlsx import Workbook

output = Path("orders/calculated")
output.mkdir(exist_ok=True)
for path in Path("orders").glob("*.xlsx"):
    target = output / path.name
    if target.exists():
        continue
    book = Workbook.open_path(str(path))
    book.recalculate()
    data = book.save()
    with target.open("xb") as file:
        file.write(data)`}</Code>
          <p className="prose">This reads only the top level of <code>orders</code> and skips files already in <code>orders/calculated</code>.</p>
        </div>
      </Section>
      <Section id="lost" heading="Do not save with data_only">
        <p className="prose">
          <code>load_workbook(&hellip;, data_only=True)</code> reads the results in place of the formulas. If you save that workbook, the
          formulas are gone. And a normal <code>load_workbook</code> followed by <code>save</code> keeps the formulas and drops the results
          again, so calculate last.
        </p>
      </Section>
      <Section id="limits" heading="What can still go wrong">
        <div className="prose">
          <p>
            A function the engine does not know. Look it up in the list of <a href="/formulas">Excel formulas that work</a>. Links to other
            workbooks and to live data are not refreshed.
          </p>
          <p>
            A value that is there but old. If a program changed a number and nobody calculated afterwards, the file still holds the last
            result. There is no <code>None</code> to warn you. Every option is in the{" "}
            <a href={`${DOCS}/docs/python`}>Python documentation</a>.
          </p>
        </div>
      </Section>
    </Article>
  );
}
