"use client";

import { lazy, useCallback, useState } from "react";
import { Headline } from "@/components/Headline";
import { Grab } from "@/components/live/Grab";
import { LiveFrame } from "@/components/live/LiveFrame";
import { requestEditor, useWanted } from "@/components/live/editors";
import { btnGhost, btnPrimary } from "@/lib/buttons";
import type { Site } from "@/lib/sites";
import { Agreement, type View } from "./Agreement";
import { fee, initial, sets, type Field } from "./negotiation";

const Contract = lazy(() => import("./Contract"));
const controls = {
  fee: { label: "Fee in euros", min: 300, max: 3000, step: 50, pixels: 6, format: fee },
  sets: { label: "Number of sets", min: 2, max: 4, step: 1, pixels: 24, words: sets },
  minutes: { label: "Minutes per set", min: 30, max: 60, step: 5, pixels: 16 },
};
const help = "Drag or use the arrow keys. Double-click, tap or press Enter to type.";

function Booking({ restart }: { restart: () => void }) {
  const [view, setView] = useState<View>({ values: initial, ready: false, busy: false });
  const [room] = useState(() => new Agreement(patch => setView(prev => ({ ...prev, ...patch }))));
  const [failed, setFailed] = useState(false);
  const fail = useCallback(() => setFailed(true), []);
  const wanted = useWanted();
  const { values, ready, busy, answer, error, message } = view;
  const start = () => { if (!ready && !wanted) void requestEditor("docx"); };
  const grab = (field: Field) => (
    <Grab field={field} control={controls[field]} help={help} value={values[field]} start={start} change={room.change} />
  );

  return (
    <div id="agreement" className="mt-head scroll-mt-item">
      <div className="grid items-center gap-item border-y border-line py-4 md:grid-cols-[1.3fr_1fr]">
        <div>
          <p className="mb-1.5 font-mono text-xs font-[600] text-acc">Drag a blue value to change it.</p>
          <span className="sr-only" id="grab-help">{help}</span>
          <p className="text-[clamp(1.375rem,2.55vw,1.875rem)] leading-[1.6] tracking-[-0.044em] [&_:focus-visible]:outline-2 [&_:focus-visible]:outline-offset-2">
            The Club pays the Band <span className="whitespace-nowrap">EUR&nbsp;{grab("fee")}</span> for{" "}
            <span className="whitespace-nowrap">{grab("sets")} sets</span> of{" "}
            <span className="whitespace-nowrap">{grab("minutes")} minutes.</span>
          </p>
        </div>
        <div className="flex h-36 flex-col justify-center gap-3 border border-line bg-surface px-4 lg:h-32" aria-live="polite" aria-atomic="true">
          <p className="text-[1.125rem] leading-tight font-[530] tracking-[-0.02em]">
            {failed ? "Could not open the agreement." : answer ? <><span className="font-[620]">Eva says </span>“{answer.says}”</>
              : !ready && busy ? "Opening the agreement…" : message ?? "Change a blue value. Eva answers."}
          </p>
          {failed ? <button className={`${btnGhost} self-start`} onClick={restart}>Try again</button> : answer && (
            <div className="flex gap-2">
              <button type="button" className={btnPrimary} disabled={busy} onClick={() => void room.decide(true)}>Accept</button>
              <button type="button" className={btnGhost} disabled={busy} onClick={() => void room.decide(false)}>Reject</button>
            </div>
          )}
        </div>
      </div>
      <div className="flex min-h-13 flex-wrap items-center justify-between gap-x-4 text-[0.8125rem] text-dim max-sm:pt-4">
        <p>Real tracked changes in a real .docx. Eva is a script. No model was called.</p>
        <div className="flex h-11 min-w-0 flex-row-reverse items-center gap-6 text-fg sm:flex-row">
          <div>
            {!answer && !failed && (
              <button type="button" disabled={!ready || busy} className="textlink h-11 disabled:opacity-50" onClick={room.download}>
                Download this .docx
              </button>
            )}
          </div>
          <button type="button" className="textlink h-11" onClick={restart}>Start again</button>
        </div>
      </div>
      <LiveFrame
        format="docx"
        poster={{ wide: "/img/docx/hero-wide.webp", narrow: "/img/docx/hero-narrow.webp", dark: { wide: "/img/docx/hero-wide-dark.webp", narrow: "/img/docx/hero-narrow-dark.webp" }, width: 1118, height: 600 }}
        posterClass="h-full w-full object-cover object-left-top"
        alt="A booking agreement between a club and a band, open in the Word editor"
        weight="About 12 MB, compressed"
        ready={ready && !failed}
        failed={failed}
        className="h-[30rem] bg-surface md:h-[37.5rem]"
      >
        {!failed && <Contract room={room} onError={fail} />}
      </LiveFrame>
      <p className="mt-1 min-h-10 text-sm" role="alert">{error}</p>
      <span className="sr-only" role="status" aria-atomic="true" aria-busy={busy}>
        {ready && `EUR ${fee(values.fee)} for ${sets[values.sets - 2]} sets of ${values.minutes} minutes.`}
      </span>
    </div>
  );
}

export default function Hero({ site }: { site: Site }) {
  const [round, setRound] = useState(0);
  return (
    <div className="wrap pt-open pb-section">
      <Headline site={site} />
      <div className="mt-item grid gap-item lg:grid-cols-[minmax(0,1fr)_auto] lg:items-end">
        <p className="max-w-[62ch] text-[1.0625rem] leading-relaxed text-ink">
          Tracked changes, comments, live collaboration and agent edits are all in the free package, under Apache-2.0.
          Change the deal below and see what Eva says.
        </p>
        <p className="flex gap-2 max-sm:[&>a]:flex-1 max-sm:[&>a]:justify-center max-sm:[&>a]:px-2 max-sm:[&>a]:text-xs sm:gap-3">
          <a href="/editor" className={btnPrimary}>Open your own file</a>
          <a href="#install" className={btnGhost}>Add it to your app</a>
        </p>
      </div>
      <Booking key={round} restart={() => { setRound(round + 1); void requestEditor("docx"); }} />
    </div>
  );
}
