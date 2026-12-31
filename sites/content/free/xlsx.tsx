import type { Piece } from "@/components/FreePackage";
import { Runnable } from "@/components/live/Runnable";
import { DOCS, REPO } from "@/lib/sites";
import initial from "../../public/samples/xlsx/hero.json";
import { CollaborationPreview, startStyle } from "./CollaborationPreview";

function CoffeeSheet({ name, row, color }: { name: string; row: number; color: string }) {
  const rows = [
    ["Cups per day", initial.cups],
    ["Price per cup", `$${initial.price.toFixed(2)}`],
    ["Baristas", initial.staff],
    ["Year profit", `$${initial.profit.toLocaleString("en-US")}`],
  ];
  return (
    <div className="bg-white px-4 py-3 text-sm text-[#143e2c] sm:px-8 sm:py-6 sm:text-base">
      <p className="flex items-center justify-between bg-[#143e2c] px-3 py-1 font-semibold text-white">
        Daybreak Coffee <span className="text-xs font-normal">Year</span>
      </p>
      {rows.map(([label, value], i) => (
        <div key={label} className="grid grid-cols-[1fr_40%] border-b border-[#ddebe2] bg-[#f3f9f4]">
          <span className="px-3 py-1">{label}</span>
          <span className="relative bg-[#d9f3e3] px-3 py-1 text-right font-medium tabular-nums"
            style={row === i ? { outline: `2px solid ${color}`, outlineOffset: -2 } : undefined}>
            {row === i && <span className="absolute top-1/2 right-full -translate-y-1/2 px-1.5 text-xs leading-5 text-white" style={{ backgroundColor: color }}>{name}</span>}
            {value}
          </span>
        </div>
      ))}
    </div>
  );
}

export const lead = (
  <>
    Live collaboration and agent edits are often sold as an extra. Here they are free, all in{" "}
    <code>@betteroffice/xlsx-react</code> under Apache-2.0. Run them on the café workbook above.
  </>
);

export const pieces: Piece[] = [
  {
    id: "agent-proposals",
    title: "Agent proposals",
    text: (
      <>
        <p>
          A payroll agent proposes a raise. See how yearly profit would change, then accept or reject the raise in your editor.
        </p>
        <p>
          The editor has no tracked changes for XLSX. Pending proposals stay on the page. Only accepted edits go into the file.
        </p>
      </>
    ),
    docs: { href: `${DOCS}/docs/agents#spreadsheets-and-presentations`, label: "Connect an agent to a spreadsheet" },
    live: (
      <div className="grid min-w-0 grid-cols-1 gap-item">
        <Runnable id="xlsx/agent-proposal" title="Offer each barista $1 more per hour" />
        <a className="textlink justify-self-start" href="#workbook">Review the raise in the workbook</a>
      </div>
    ),
  },
  {
    id: "typed-edits",
    title: "Version checks",
    text: (
      <p>
        The editor refuses the agent’s old cup count after you change it.
        Retry with the latest version and the editor tells you which cell it changed.
      </p>
    ),
    docs: { href: `${DOCS}/docs/javascript#edit-xlsx-in-version-checked-batches`, label: "Check versions and read receipts" },
    live: <Runnable id="xlsx/edit-receipt" title="Try one more cup, then restore the count" />,
  },
  {
    id: "calculation",
    title: "Formula results",
    text: (
      <p>
        Which month earns the least? Use <code>readCells</code> to compare monthly profits and show the formula
        behind the lowest one.
      </p>
    ),
    docs: { href: "/formulas", label: "See supported formulas and examples" },
    live: <Runnable id="xlsx/monthly-profit" title="Find the month with the lowest profit" />,
  },
  {
    id: "collaboration",
    title: "Live collaboration",
    action: <a className={startStyle} href="#workbook">Try both sides in the café workbook</a>,
    text: (
      <>
        <p>
          Give everyone the same file and starting update. Bring your own connection and sign-in. Two sample relays
          are in <a href={`${REPO}/tree/main/apps/relay`}>apps/relay</a> and{" "}
          <a href={`${REPO}/tree/main/examples/node-relay`}>examples/node-relay</a>.
        </p>
        <p>
          While sharing, you can’t insert or delete rows or columns, or move, rename or delete sheets.
        </p>
      </>
    ),
    docs: { href: `${DOCS}/docs/collaboration`, label: "Connect a workbook to a relay" },
    wide: true,
    live: (
      <CollaborationPreview>
        <CoffeeSheet name="You" row={0} color="#077a45" />
        <CoffeeSheet name="Mira" row={2} color="#6240ad" />
      </CollaborationPreview>
    ),
  },
];
