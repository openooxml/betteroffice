"use client";

import { useEffect, useRef, useState } from "react";
import { Section } from "@/components/Parts";
import agreement from "@/content/generated/docx-proof.json";
import { btnPrimary } from "@/lib/buttons";
import { download } from "./download";

async function loadSignatureFont() {
  const fonts = await import("@betteroffice/fonts");
  fonts.configureFontCdn({ baseUrl: false, remote: "off" });
  const italic = fonts.resolveBundledFamilyFace("Gelasio", false, true);
  if (!italic) throw new Error();
  await fonts.registerBundledFontFace(italic, "Band signature", undefined, { decoder: fonts.decodeFontFaceOutsideEngine });
}

export default function Finale() {
  const [name, setName] = useState("");
  const [busy, setBusy] = useState(false);
  const [status, setStatus] = useState("");
  const active = useRef<AbortController | null>(null);
  useEffect(() => () => active.current?.abort(), []);
  const size = Math.max(1, Math.min(2.5, 25 / Math.max(1, name.length)));

  async function save() {
    const signer = name.trim();
    if (!signer || busy) return;
    const request = new AbortController();
    active.current = request;
    setBusy(true);
    setStatus("Adding your name to the band’s copy…");
    try {
      const [{ sign }, response] = await Promise.all([
        import("./sign"), fetch("/samples/docx/hero.docx", { signal: request.signal }),
      ]);
      if (!response.ok) throw new Error();
      const bytes = await sign(new Uint8Array(await response.arrayBuffer()), signer);
      if (request.signal.aborted) return;
      download(bytes, "booking-agreement.docx");
      setStatus("Your name is on the band’s line. The download has started.");
    } catch {
      if (!request.signal.aborted) setStatus("Could not save the agreement. Try downloading it again.");
    } finally {
      if (!request.signal.aborted) setBusy(false);
    }
  }

  return (
    <Section wide id="finale" heading="Sign it">
      <form className="grid min-w-0 gap-item" onSubmit={(event) => { event.preventDefault(); void save(); }}>
        <div className="border border-line bg-white px-5 py-6 text-[#1f2a37] sm:px-9 sm:py-8">
          <p className="font-serif text-2xl text-[#2f5d62]">{agreement.lines[0].text}</p>
          <p className="mt-1 text-sm text-[#5b6673]">{agreement.lines[1].text}</p>
          <div className="mt-6 grid items-end gap-6 sm:grid-cols-2">
            <p aria-hidden="true" className="hidden border-t border-[#5b6673] pt-2 text-sm font-semibold sm:block">For the Club</p>
            <div className="min-w-0">
              <input id="band-name" required maxLength={32} value={name} disabled={busy}
                onFocus={() => void loadSignatureFont().catch(() => setStatus("Using the browser’s italic font. Focus the line to retry."))}
                onChange={(event) => { setName(event.target.value); setStatus(""); }}
                autoComplete="name" placeholder="Your name" aria-describedby="signature-note"
                style={{ fontFamily: '"Band signature", Georgia, serif', fontSize: `${size}rem` }}
                className="block h-16 w-full min-w-0 rounded-none border-b border-[#5b6673] bg-white text-[#1f45d6] italic placeholder:text-[#5b6673] focus-visible:outline-[#1f45d6]" />
              <label htmlFor="band-name" className="block pt-2 text-sm font-semibold">For the Band</label>
            </div>
          </div>
        </div>
        <p id="signature-note" className="text-sm text-ink">This puts a name on the line in a fresh copy of the first version. It is not an electronic signature.</p>
        <button type="submit" className={`${btnPrimary} max-w-full cursor-pointer justify-self-start px-3 motion-reduce:transition-none disabled:cursor-default`}
          disabled={busy || !name.trim()}>{busy ? "Saving…" : "Download the signed agreement"}</button>
        <p role="status" className="text-sm text-ink empty:hidden">{status}</p>
      </form>
    </Section>
  );
}
