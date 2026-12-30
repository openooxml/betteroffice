import { readFile } from "node:fs/promises";
import { join } from "node:path";
import { strFromU8, unzipSync } from "fflate";
import { BENCHMARKS, CORPUS } from "@/lib/sites";
import FormulaBar from "./FormulaBar";

async function savedProfits() {
  const bytes = await readFile(join(process.cwd(), "public/samples/xlsx/hero.xlsx"));
  const part = "xl/worksheets/sheet1.xml";
  const xml = strFromU8(unzipSync(bytes, { filter: ({ name }) => name === part })[part]);
  const cells = new Map(Array.from(xml.matchAll(/<c r="B(\d+)"[^>]*><f>([^<]+)<\/f><v>([^<]+)<\/v>/g),
    ([, row, formula, value]) => [Number(row), { formula, value: Number(value) }] as const));
  function profit(row: number) {
    const cell = cells.get(row);
    if (!cell || !Number.isFinite(cell.value)) throw new Error(`Missing café profit in Year!B${row}`);
    return cell;
  }
  return { year: profit(27), months: Array.from({ length: 12 }, (_, i) => profit(i + 15).value) };
}

const usd = new Intl.NumberFormat("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const names = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

function Ledger({ months }: { months: number[] }) {
  return (
    <div>
      <p className="mb-2 flex justify-between gap-2 text-sm font-medium"><span>Daybreak Coffee</span> Monthly profit in USD</p>
      <table className="w-full border-collapse bg-surface text-sm tabular-nums sm:hidden">
        <caption className="sr-only">Year sheet, monthly profit in dollars</caption>
        <thead className="text-left text-dim">
          <tr className="border-y border-line [&>*]:p-2 [&>*]:font-medium">
            <th scope="col">Row</th><th scope="col">A · Month</th><th scope="col" className="text-right">B · Profit</th>
          </tr>
        </thead>
        <tbody>
          {months.map((value, i) => (
            <tr key={names[i]} className="border-b border-line [&>*]:px-2 [&>*]:py-1.5">
              <th scope="row" className="bg-bg text-left font-mono font-normal text-dim">{15 + i}</th>
              <td>{new Date(2027, i, 1).toLocaleString("en-US", { month: "long" })}</td>
              <td className="bg-acc-soft text-right font-mono font-medium">{usd.format(value)}</td>
            </tr>
          ))}
        </tbody>
      </table>
      <div className="hidden grid-cols-2 border-t border-l border-line sm:grid">
        {[0, 6].map((start) => (
          <table key={start} className="w-full border-collapse bg-surface font-mono text-[clamp(0.6875rem,1.15vw,0.875rem)] tabular-nums">
            <caption className="sr-only">Year sheet, monthly profit in dollars, rows {15 + start} to {20 + start}</caption>
            <thead className="bg-bg text-dim">
              <tr className="h-8 border-b border-line [&>*]:border-r [&>*]:border-line [&>*]:font-normal">
                <td /><th scope="col">A</th><th scope="col" className="bg-acc-soft text-acc">B</th>
              </tr>
            </thead>
            <tbody>
              {months.slice(start, start + 6).map((value, i) => (
                <tr key={i} className="h-9 border-b border-line [&>*]:border-r [&>*]:border-line">
                  <th scope="row" className="bg-bg px-1 font-normal text-dim">{15 + start + i}</th>
                  <td className="px-1 text-center">{names[start + i]}</td>
                  <td className="bg-acc-soft px-1 text-right font-medium sm:px-2">{usd.format(value)}</td>
                </tr>
              ))}
            </tbody>
          </table>
        ))}
      </div>
    </div>
  );
}

export default async function XlsxProof() {
  const { year, months } = await savedProfits();
  return (
    <section aria-labelledby="proof">
      <div className="wrap rule py-section">
        <h2 id="proof" className="max-w-[17ch] text-[clamp(2.25rem,6vw,4.5rem)] leading-[0.95] font-[590] tracking-[-0.05em]">
          Bring your hardest formula
        </h2>
        <p className="prose mt-head">
          Try any formula in a fresh copy of the café workbook. Use A15:A26 for months and B15:B26 for profit.
          Your edits above stay separate.
        </p>
        <div className="my-part grid grid-cols-1 items-start gap-head lg:grid-cols-[minmax(0,1.35fr)_minmax(0,1fr)] lg:gap-12">
          <FormulaBar formula={`=${year.formula}`} saved={String(year.value)} />
          <Ledger months={months} />
        </div>
        <p className="border-t border-line pt-4 text-sm leading-6 text-ink">
          Of 896,033 recalculated results, <strong className="text-fg">99.96% matched Excel’s</strong> with BetterOffice and 96.71% with LibreOffice.{" "}
          <a className="textlink" href={`${BENCHMARKS}/#xlsx`}>Method</a> ·{" "}
          <a className="textlink" href={CORPUS}>208 public sample workbooks</a> ·{" "}
          <a className="textlink" href="/formulas">All functions and what’s missing</a>
        </p>
      </div>
    </section>
  );
}
