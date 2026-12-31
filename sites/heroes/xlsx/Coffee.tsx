"use client";

import { useEffect, useRef, useState, type ComponentType } from "react";
import { useAutoStart } from "@/components/live/useAutoStart";
import { useWanted } from "@/components/live/editors";
import { Room, type Opening, type Input, type View } from "./room";
import { Grab, grabHelp } from "@/components/live/Grab";
import styles from "./hero.module.css";

const dollars = new Intl.NumberFormat("en-US", { style: "currency", currency: "USD", maximumFractionDigits: 0 });
const cents = new Intl.NumberFormat("en-US", { style: "currency", currency: "USD" });
const money = (value: number) => (Number.isInteger(value) ? dollars : cents).format(Math.abs(value));

function outcome(profit: number | null) {
  if (profit === null) return "has no result yet";
  if (profit === 0) return "breaks even";
  return `${profit < 0 ? "loses" : "makes"} ${money(profit)} a year`;
}

function comparison(delta: number) {
  if (!delta) return "Annual profit is unchanged since the last edit.";
  return `Annual profit ${delta > 0 ? "increased" : "decreased"} by ${money(delta)} since the last edit.`;
}

function Result({ profit, delta }: { profit: number | null; delta?: number }) {
  if (profit === null) return <span className={styles.missing}>Check Year!B5.</span>;
  const [whole, fraction] = money(profit).split(".");
  const size = whole.length > 8 ? "long" : whole.length === 8 ? "medium" : "short";
  return (
    <span className={styles.result}>
      <strong className={styles.amount} data-size={size}>
        {whole}{fraction && <span>.{fraction}</span>}
      </strong>{" "}
      <span className={styles.year}>
        a year.
        {delta !== undefined && (
          <>
            <span className={styles.delta} data-loss={delta < 0} aria-hidden="true">
              <b>{delta > 0 ? "+" : delta < 0 ? "−" : ""}{money(delta)}</b>
              since last edit
            </span>
            <span className="sr-only"> {comparison(delta)}</span>
          </>
        )}
      </span>
    </span>
  );
}

const controls = {
  cups: { label: "Average cups per day", min: 45, max: 600, step: 5, fine: 1, pixels: 5 },
  price: { label: "Price per cup in dollars", min: 1, max: 12, step: 0.1, fine: 0.01, pixels: 6, format: (value: number) => "$" + value.toFixed(2) },
  staff: { label: "Baristas per shift", min: 1, max: 8, step: 1, fine: 1, pixels: 25 },
};

function Sentence({ numbers, delta, start, change }: {
  numbers: View["numbers"];
  delta?: number;
  start: () => void;
  change: (field: Input, value: number) => void;
}) {
  const grab = (field: Input) => <Grab field={field} control={controls[field]} value={numbers[field]} start={start} change={change} />;
  return (
    <div className={styles.paper}>
      <svg aria-hidden="true" width="100%" height="100%">
        <defs>
          <pattern id="ledger" width="24" height="24" patternUnits="userSpaceOnUse">
            <path d="M24 0H0V24" fill="none" stroke="currentColor" />
          </pattern>
        </defs>
        <rect width="100%" height="100%" fill="url(#ledger)" />
      </svg>
      <p className={styles.hint}>Drag a green number to change it.</p>
      <span className="sr-only" id="grab-help">{grabHelp}</span>
      <p className={styles.sentence}>
        <span className={styles.inputs}>
          At {grab("cups")} cups a day for {grab("price")} each,{" "}
          <span>
            your café with {grab("staff")}{" "}
            <span className={styles.together}>
              {numbers.staff === 1 ? "barista" : "baristas"}{" "}
              {numbers.profit === null ? "has no result." : numbers.profit < 0 ? "loses" : "makes"}
            </span>
          </span>{" "}
        </span>
        <Result profit={numbers.profit} delta={delta} />
      </p>
    </div>
  );
}

type Loaded = {
  Editors: ComponentType<{ room: Room; file: Uint8Array; width: number; miraAction?: string }>;
  file: Uint8Array;
  width: number;
};

function useWorkbook(started: boolean, room: Room, frame: React.RefObject<HTMLDivElement | null>) {
  const [loaded, setLoaded] = useState<Loaded>();
  useEffect(() => {
    if (!started) return;
    const abort = new AbortController();
    const load = async () => {
      const { configureFontCdn } = await import("@betteroffice/fonts");
      if (abort.signal.aborted) return;
      configureFontCdn({ baseUrl: false, remote: "off" });
      const [{ default: Editors }, response] = await Promise.all([
        import("./Editors"),
        fetch("/samples/xlsx/hero.xlsx", { signal: abort.signal }),
      ]);
      if (!response.ok) throw new Error("Could not load Daybreak Coffee.");
      const file = new Uint8Array(await response.arrayBuffer());
      if (abort.signal.aborted || !frame.current) return;
      const width = frame.current.clientWidth;
      setLoaded({ Editors, file, width: matchMedia("(min-width: 1024px)").matches ? (width - 14) / 2 : width });
    };
    void load().catch(() => { if (!abort.signal.aborted) room.fail(); });
    return () => abort.abort();
  }, [started, room, frame]);
  return loaded;
}

function Poster({ ready }: { ready: boolean }) {
  return (
    <div className={styles.poster} aria-hidden={ready}>
      <picture>
        <source media="(max-width: 639px)" srcSet="/img/xlsx/hero-narrow.webp" width="350" height="608" />
        <img src="/img/xlsx/hero-wide.webp" width="1118" height="532" fetchPriority="high"
          alt="Daybreak Coffee in two spreadsheet editors, with sales inputs and a monthly profit chart." />
      </picture>
      <picture aria-hidden="true">
        <img src="/img/xlsx/hero-wide.webp" width="1118" height="532" alt="" loading="lazy" />
      </picture>
    </div>
  );
}

function Ledger({ initial, reset, restart }: { initial: Opening; reset: () => void; restart: boolean }) {
  const [view, setView] = useState<View>({ numbers: initial, ready: false, busy: false, failed: false, turn: restart, message: "" });
  const [room] = useState(() => new Room((patch) => setView((prev) => ({ ...prev, ...patch }))));
  const frame = useRef<HTMLDivElement>(null);
  const auto = useAutoStart(frame);
  const wanted = useWanted();
  const [active, activate] = useState(restart);
  useEffect(() => {
    if (auto && !matchMedia("(prefers-reduced-motion: reduce)").matches) activate(true);
  }, [auto]);
  const started = active || wanted;
  const loaded = useWorkbook(started, room, frame);
  const { ready, failed, numbers, busy, turn, delta, miraAction } = view;

  useEffect(() => {
    const scroll = () => {
      if (document.hidden || (frame.current && frame.current.getBoundingClientRect().top < 0)) room.stop();
    };
    if (restart || wanted) room.stop();
    scroll();
    const stop = () => room.stop();
    window.addEventListener("scroll", scroll, { passive: true });
    document.addEventListener("visibilitychange", scroll);
    document.addEventListener("keydown", stop, true);
    document.addEventListener("beforeinput", stop, true);
    return () => {
      window.removeEventListener("scroll", scroll);
      document.removeEventListener("visibilitychange", scroll);
      document.removeEventListener("keydown", stop, true);
      document.removeEventListener("beforeinput", stop, true);
    };
  }, [room, restart, wanted]);

  const message = view.message || (ready ? "Two editors connected in this tab." : started ? "Opening both editors…" : "Preview of the shared workbook.");
  const [announcement, announce] = useState("");
  useEffect(() => {
    if (busy) return;
    const timer = window.setTimeout(() => {
      const notice = miraAction ? `Mira, a script, ${miraAction}. ${message}.` : message;
      const gain = delta === undefined ? "" : ` ${comparison(delta)}`;
      announce(ready && !Object.values(numbers).includes(null)
        ? `${notice} Your café ${outcome(numbers.profit)}.${gain}`
        : message);
    }, 260);
    return () => window.clearTimeout(timer);
  }, [busy, ready, message, numbers, delta, miraAction]);

  return (
    <>
      <Sentence
        numbers={numbers}
        delta={delta}
        start={() => { room.stop(); activate(true); }}
        change={(field, value) => {
          setView((prev) => ({ ...prev, numbers: { ...prev.numbers, [field]: value } }));
          room.change(field, value);
        }}
      />
      <div className={styles.bar}>
        <p>
          {(!started || failed) && (
            <button type="button" className={styles.edit} aria-hidden="true" tabIndex={-1} onClick={() => failed ? reset() : activate(true)}>
              {failed ? "Try again" : "Edit this workbook"}
            </button>
          )}
          {message}
        </p>
        <div>
          {started && !turn && <button type="button" onClick={room.stop}>Skip<span className="sr-only"> Mira’s edits</span></button>}
          <button type="button" onClick={reset}>Back to the start</button>
          <button type="button" onClick={room.download} disabled={!ready || busy}>Download this workbook</button>
        </div>
      </div>
      <span role="status" aria-atomic="true" className="sr-only">{announcement}</span>
      <span className="sr-only" aria-live="polite">
        {ready && view.miraSheet && `Mira is on the ${view.miraSheet} sheet.`}
      </span>
      <div id="workbook" ref={frame} data-testid="live" data-ready={ready} className={styles.frame}>
        <Poster ready={ready} />
        <div className={styles.live} inert={!ready}>
          {loaded && <loaded.Editors room={room} file={loaded.file} width={loaded.width} miraAction={miraAction} />}
        </div>
        {(!started || failed) && (
          <button className={styles.start} type="button" data-testid="start-demo"
            onClick={() => failed ? reset() : activate(true)}>
            <span>{failed ? "Try again" : "Edit this workbook"}</span>
          </button>
        )}
      </div>
    </>
  );
}

export default function Coffee({ initial }: { initial: Opening }) {
  const [generation, setGeneration] = useState(0);
  return <Ledger key={generation} initial={initial} reset={() => setGeneration(generation + 1)} restart={generation > 0} />;
}
