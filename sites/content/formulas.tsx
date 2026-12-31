import { FunctionFinder } from "@/components/FunctionFinder";
import { Bullets, Code, Handover, Section } from "@/components/Parts";
import { BENCHMARKS, BETTEROFFICE, CORPUS, DOCS, type Site } from "@/lib/sites";
import release from "../engine.json";
import { CHECKED } from "@/lib/checked";
import data from "./generated/formulas.json";

interface Example {
  function: string;
  task: string;
  formula: string;
  cells: Record<string, string | number | boolean>;
  ours: string | number | boolean;
  documented: string | number | boolean;
  source: string;
  equal: boolean;
}

const examples = data.examples as Example[];
const notCalculated = data.notCalculated as { name: string; result: string }[];
const total = data.categories.reduce((sum, { functions }) => sum + functions.length, 0);
const equal = examples.filter((example) => example.equal).length;
const different = examples.filter((example) => !example.equal);
const MISSING = [
  { label: "Typed new, the cell shows #NAME?", names: notCalculated.filter(({ result }) => result === "#NAME?").map(({ name }) => name) },
  { label: "Typed new, the cell stays empty", names: notCalculated.filter(({ result }) => result !== "#NAME?").map(({ name }) => name) },
].filter(({ names }) => names.length > 0);

const show = (value: string | number | boolean) => (typeof value === "boolean" ? String(value).toUpperCase() : String(value));

function CellGrid({ cells }: { cells: Example["cells"] }) {
  const at = Object.entries(cells).map(([address, value]) => {
    const [, column, row] = /^([A-Z]+)([0-9]+)$/.exec(address)!;
    return { column, row: Number(row), value };
  });
  if (at.length === 0) return <span className="text-sm text-dim">None</span>;
  const columns = [...new Set(at.map(({ column }) => column))].sort();
  const rows = [...new Set(at.map(({ row }) => row))].sort((a, b) => a - b);

  return (
    <details>
      <summary className="cursor-pointer text-sm text-ink">
        {at.length} {at.length === 1 ? "cell" : "cells"}
      </summary>
      <div className="overflow-x-auto">
        <table className="mt-2 border-collapse font-mono text-[0.6875rem] leading-tight">
          <thead>
            <tr>
              <td />
              {columns.map((column) => (
                <th key={column} scope="col">
                  {column}
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {rows.map((row) => (
              <tr key={row}>
                <th scope="row">{row}</th>
                {columns.map((column) => {
                  const cell = at.find((entry) => entry.column === column && entry.row === row);
                  return (
                    <td key={column} className="whitespace-nowrap">
                      {cell ? show(cell.value) : ""}
                    </td>
                  );
                })}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </details>
  );
}

export function Formulas({ site }: { site: Site }) {
  return (
    <>
      <section aria-labelledby="title">
        <div className="wrap pt-open pb-row">
          <h1 id="title" className="max-w-[16ch] text-[clamp(2.25rem,5.4vw,4.25rem)] leading-[0.96] font-[580] tracking-[-0.048em]">
            Which Excel formulas work
          </h1>
          <div className="mt-part">
            <FunctionFinder known={data.categories.flatMap(({ functions }) => functions)} missing={notCalculated.map(({ name }) => name)} />
          </div>
          <ul className="mt-4 grid list-none grid-cols-1 border-y border-line sm:grid-cols-3">
            {[
              { figure: total, text: "functions are calculated, in the browser, without Excel", href: "#functions" },
              { figure: notCalculated.length, text: "functions of Microsoft\u2019s list are not calculated yet", href: "#missing" },
              { figure: `${equal} of ${examples.length}`, text: "examples from Microsoft\u2019s documentation give the same result", href: "#examples" },
            ].map(({ figure, text, href }) => (
              <li key={href} className="border-line-soft py-5 max-sm:border-b max-sm:last:border-b-0 sm:border-l sm:px-5 sm:first:border-l-0 sm:first:pl-0">
                <a href={href} className="group block no-underline">
                  <span className="block text-3xl font-[560] tracking-[-0.04em] text-acc tabular-nums">{figure}</span>
                  <span className="mt-1 block text-sm text-ink group-hover:text-fg">{text}</span>
                </a>
              </li>
            ))}
          </ul>
          <div className="prose mt-head">
            {different.map(({ function: name, ours, documented }) => (
              <p key={name}>
                {different.length === 1 ? "The one that differs is" : "Different:"} <code>{name}</code>: Microsoft shows {show(documented)}, the
                editor shows <code>{show(ours)}</code>.
                {name === "NETWORKDAYS.INTL" && (
                  <> Its formula contains holidays as text, and those are <a href="#limits">not read yet</a>.</>
                )}
              </p>
            ))}
            <p>
              Checked with version {release.engine} on <time dateTime={CHECKED.iso}>{CHECKED.text}</time>.
            </p>
          </div>
        </div>
      </section>

      <Section id="functions" heading="Every function, by category">
        <div className="grid grid-cols-1 gap-8">
          {data.categories.map(({ name, functions }) => (
            <section key={name}>
              <h3 className="text-[1.0625rem] font-[560] tracking-[-0.015em]">
                {name} <span className="font-normal text-dim">{functions.length}</span>
              </h3>
              <ul className="mt-2 flex list-none flex-wrap gap-x-4 gap-y-1 font-mono text-[0.8125rem] text-ink">
                {functions.map((entry) => (
                  <li key={entry}>{entry}</li>
                ))}
              </ul>
            </section>
          ))}
        </div>
      </Section>

      {notCalculated.length > 0 && (
        <Section id="missing" heading="Not calculated yet">
          <div className="grid grid-cols-1 gap-4">
            <p className="prose">
              These {notCalculated.length} functions from Microsoft&rsquo;s list are not calculated. A workbook that uses
              them still opens: the result Excel stored stays in the cell and in the saved file, but it is no longer
              updated. Many of them need something outside the workbook: a data cube, a web service or live share prices.
            </p>
            <dl className="grid grid-cols-1 gap-4 text-sm">
              {MISSING.map(({ label, names }) => (
                <div key={label}>
                  <dt>{label}</dt>
                  <dd className="mt-1 font-mono text-[0.8125rem] leading-relaxed text-ink">{names.join(", ")}</dd>
                </div>
              ))}
            </dl>
          </div>
        </Section>
      )}

      {examples.length > 0 && (
        <section aria-labelledby="examples">
          <div className="wrap rule py-row">
            <h2 id="examples" className="text-[clamp(1.625rem,3vw,2.375rem)] leading-[1.05] font-[560] tracking-[-0.035em]">
              {examples.length} examples, compared with Microsoft&rsquo;s documentation
            </h2>
            <p className="prose mt-4">
              Type the cells and the formula into the <a href="/editor">editor</a>, or into Excel, to repeat them. The lists
            from FILTER, SORT and UNIQUE were calculated from formulas already stored in a file; see{" "}
            <a href="#limits">the limits</a> for typing them.
            </p>
            <div className="mt-head overflow-x-auto" tabIndex={0} role="region" aria-label="Table of formula examples">
              <table className="datatable min-w-[60rem] table-fixed">
                <thead>
                  <tr>
                    <th scope="col" className="w-[19%]">What you want</th>
                    <th scope="col" className="w-[27%]">Formula</th>
                    <th scope="col" className="w-[20%]">Cells it uses</th>
                    <th scope="col" className="w-[14%]">Our result</th>
                    <th scope="col" className="w-[14%]">Microsoft&rsquo;s</th>
                    <th scope="col" className="w-[6%]">Equal</th>
                  </tr>
                </thead>
                <tbody>
                  {examples.map((example) => (
                    <tr key={example.formula}>
                      <th scope="row">
                        {example.task}
                      </th>
                      <td>
                        <code className="text-xs break-all whitespace-normal text-ink">{example.formula}</code>
                      </td>
                      <td>
                        <CellGrid cells={example.cells} />
                      </td>
                      <td className="font-mono text-xs break-words">{show(example.ours)}</td>
                      <td className="font-mono text-xs break-words">
                        <a href={example.source} className="textlink">
                          {show(example.documented)}
                        </a>
                      </td>
                      <td>{example.equal ? "Yes" : "No"}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </section>
      )}

      <Section id="code" heading="Recalculate from code">
        <div className="grid grid-cols-1 gap-item">
          <div className="prose">
            <p>
              The same engine runs without the editor, in the browser or in Node.js. Change an input, let it recalculate,
              read the result, save. This is the{" "}
              <a href="/samples/xlsx/budget.xlsx" download>
                sample budget
              </a>
              . In Node.js, pass the bytes of the
              package&rsquo;s wasm file to <code>initWasm</code>; see{" "}
              <a href={`${DOCS}/docs/javascript#use-the-javascript-core`}>the JavaScript core</a>.
            </p>
          </div>
          <Code label="recalculate.ts">{`
import { initWasm, openWorkbook } from "@betteroffice/xlsx";

await initWasm();
const workbook = openWorkbook(bytes);

// first sheet, row 9, column D: rows and columns count from 0
workbook.editCell(0, 8, 3, "45800");

const read = workbook.readCells({
  ranges: [{ sheetId: "sheet:0", range: { kind: "a1", a1: "D18" } }],
});
if (read.ok) console.log(read.ranges[0].cells[0][0].displayText); // 18,230

const saved = workbook.save();
workbook.dispose();`}</Code>
        </div>
      </Section>

      <Section id="limits" heading="What to know">
        <Bullets>
          {[
            <>
              On a larger set of workbooks 99.96 percent of the recalculated results match Excel&rsquo;s (
              <a href={`${BENCHMARKS}/#xlsx`}>figures and method</a>; most of these workbooks are not public, but{" "}
              <a href={CORPUS}>208 sample workbooks</a> are). For figures
              people rely on, check your own files.
            </>,
            <>
              Formulas that return a list, such as FILTER, SORT and UNIQUE, are calculated when they are already in the
              file. Typed into a cell in version {release.engine}, they show only the first value.
            </>,
            <>
              Lists written inside a formula, such as <code>{"{1,2;3,4}"}</code>, are not safe everywhere in version {release.engine}.
              Alone in a cell, <code>=MMULT(…)</code>, <code>=SERIESSUM(…)</code> and <code>=INDEX(…)</code> are right. Inside a larger
              formula they can go wrong: <code>=ROUND(MMULT(…),0)</code> and <code>=ROUND(SERIESSUM(…),2)</code> then show a wrong number,{" "}
              <code>=INDEX(…)*2</code> an error. <code>VLOOKUP</code> with such a list shows an error, <code>TEXTJOIN</code> only its first value. With cell ranges they are right.
            </>,
            <>
              Holidays written as text inside a formula, such as <code>{'{"2006/1/2"}'}</code> in <code>NETWORKDAYS.INTL</code>, give an
              error. Put the dates in cells.
            </>,
            <>
              A function that is on the list can still differ from Excel in rare cases, such as unusual arguments.
            </>,
            <>
              Macros do not run. A formula that calls one cannot be calculated.
            </>,
          ]}
        </Bullets>
      </Section>

      <Section id="next" heading="Going further">
        <div className="grid gap-4">
          <p className="prose">
            How to read ranges, write cells and work out formulas from code is in{" "}
            <a href={`${DOCS}/docs/javascript#edit-xlsx-in-version-checked-batches`}>
              Edit XLSX in version-checked batches
            </a>
            , in the BetterOffice documentation.
          </p>
          <Handover site={site}>
            This site is about Excel files. The same project makes editors for Word and PowerPoint:{" "}
            <a href={`${BETTEROFFICE}/`}>see all three at betteroffice.dev</a>.
          </Handover>
        </div>
      </Section>
    </>
  );
}
