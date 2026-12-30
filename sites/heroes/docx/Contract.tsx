"use client";

import { memo, useEffect, useMemo, useRef, useState } from "react";
import {
  DocxEditor, EditorToolbar, ToolbarCommandButton, ToolbarCommandSelect, ToolbarGroup,
  type DocxEditorRef as Editor, type EditorMode,
} from "@betteroffice/docx-react";
import "@betteroffice/docx-react/styles.css";
import { CollaborationProvider, type CollaborationReplica } from "@betteroffice/docx/collaboration";
import { createYrsSession, type YrsSession } from "@betteroffice/docx/yrs";
import { configureFontCdn } from "@betteroffice/fonts";
import type { FontSource } from "@betteroffice/fonts/options";
import { agreementSources, publishEditor } from "@/components/live/editors";
import { wire } from "@/components/live/wire";
import type { Agreement } from "./Agreement";
import { YOU } from "./negotiation";
import { useFocusGuard } from "./useFocusGuard";

configureFontCdn({ baseUrl: false, remote: "off" });
const FONTS = { bundled: { packs: ["latin", "intl"] } } satisfies FontSource;
const people = [{ name: YOU, color: "#1f45d6" }, { name: "Eva", color: "#b8470b" }];

const toolbar = (
  <EditorToolbar>
    <EditorToolbar.Toolbar>
      <ToolbarGroup label="History">
        <ToolbarCommandButton id="undo" />
        <ToolbarCommandButton id="redo" />
      </ToolbarGroup>
      <ToolbarCommandSelect id="paragraphStyle" />
      <ToolbarGroup label="Text">
        <ToolbarCommandButton id="bold" />
        <ToolbarCommandButton id="italic" />
        <ToolbarCommandButton id="underline" />
      </ToolbarGroup>
      <ToolbarCommandSelect id="editingMode" />
    </EditorToolbar.Toolbar>
  </EditorToolbar>
);

type Props = { room: Agreement; onError: () => void };
type Seat = { replica: CollaborationReplica; provider: CollaborationProvider };

export default memo(function Contract({ room, onError }: Props) {
  const box = useRef<HTMLDivElement>(null);
  const mine = useRef<HTMLElement>(null);
  const [source, setSource] = useState<{ file: Uint8Array; pageWidth: number }>();
  const file = source?.file;
  const [wide, setWide] = useState(false);
  const [mode, setMode] = useState<EditorMode>("suggesting");
  const [you, setYou] = useState<Editor>();
  const [eva, setEva] = useState<Editor>();
  const [phone, setPhone] = useState<YrsSession>();
  const [seats, setSeats] = useState<(Seat | undefined)[]>([]);
  const joins = useMemo(() => {
    const ends = wire();
    return people.map((user, index) => {
      let provider: CollaborationProvider | undefined;
      return (replica: CollaborationReplica | null) => {
        provider?.destroy();
        provider = replica ? new CollaborationProvider(replica, ends[index], { user }) : undefined;
        provider?.onError(onError);
        provider?.connect();
        const seat = replica && provider ? { replica, provider } : undefined;
        setSeats(prev => index === 0 ? [seat, prev[1]] : [prev[0], seat]);
      };
    });
  }, [onError]);

  useEffect(() => {
    const media = matchMedia("(min-width: 48rem)");
    const resize = () => setWide(media.matches);
    resize();
    media.addEventListener("change", resize);
    const abort = new AbortController();
    const narrow = !matchMedia("(min-width: 64rem)").matches;
    fetch(narrow ? "/samples/docx/hero-narrow.docx" : "/samples/docx/hero-pair.docx", { signal: abort.signal })
      .then(response => {
        if (!response.ok) throw new Error();
        return response.arrayBuffer();
      })
      .then(bytes => {
        if (!abort.signal.aborted) setSource({ file: new Uint8Array(bytes), pageWidth: narrow ? 300 : 508 });
      })
      .catch(() => { if (!abort.signal.aborted) onError(); });
    return () => {
      media.removeEventListener("change", resize);
      abort.abort();
    };
  }, [onError]);

  const replica = seats[0]?.replica;
  // A new peer needs the current state when the viewport crosses the phone breakpoint.
  const seed = useMemo(() => you && replica ? replica.encodeStateAsUpdate() : undefined, [you, replica, wide]);
  useEffect(() => {
    if (wide || !seed || !file) return;
    let active = true;
    let session: YrsSession | undefined;
    setEva(undefined);
    void createYrsSession({ clientId: 12 }).then(peer => {
      if (!active) return peer.destroy();
      session = peer;
      peer.openDocx(file, false);
      peer.loadState(seed);
      joins[1](peer);
      setPhone(peer);
    }).catch(() => { if (active) onError(); });
    return () => {
      active = false;
      joins[1](null);
      session?.destroy();
      setPhone(undefined);
    };
  }, [wide, seed, file, joins, onError]);

  const other = seats[1]?.provider;
  useEffect(() => {
    const peer = wide ? eva : phone;
    if (!you || !peer || !other || !file) return;
    agreementSources.set(you, file);
    publishEditor("docx", you);
    return room.connect(you, peer, ({ ids }) => {
      if (wide && eva) {
        void eva.scrollToChange(ids[0]).catch(onError);
      } else if (phone) {
        const insertion = phone.listRevisions().find(item => ids.includes(item.revisionId) && item.kind === "insertion");
        if (!insertion) return;
        phone.setSelection({ story: insertion.story, ...insertion.range.end });
        other.setCursor(phone.encodeSelection());
      }
    });
  }, [room, wide, you, eva, phone, other, file, onError]);

  useEffect(() => () => publishEditor("docx", null), []);

  useFocusGuard(mine, you, eva);

  const pageWidth = source?.pageWidth ?? 508;
  const zoom = (width: number) => Math.min(1, Math.max(0.25, (width - 44) / pageWidth));
  useEffect(() => {
    if (!you || !box.current) return;
    const observer = new ResizeObserver(([entry]) => {
      const ratio = zoom(wide ? (entry.contentRect.width - 14) / 2 : entry.contentRect.width);
      you.setZoom(ratio);
      if (wide) eva?.setZoom(ratio);
    });
    observer.observe(box.current);
    return () => observer.disconnect();
  }, [you, eva, wide, pageWidth]);

  const width = box.current?.clientWidth ?? 360;
  return (
    <div ref={box} className="grid h-full grid-cols-1 gap-3.5 md:grid-cols-2">
      {file && people.map((user, index) => {
        const yours = index === 0;
        if (!yours && (!wide || !seed)) return null;
        return (
          <section key={user.name} ref={yours ? mine : undefined} aria-label={yours ? "Your editor" : "Eva’s editor"}
            className="grid min-h-0 min-w-0 grid-rows-[30px_minmax(0,1fr)] overflow-hidden bg-surface">
            <div style={{ backgroundColor: user.color }} className="flex items-center justify-between px-3 font-mono text-xs text-white">
              <strong className="font-[560]">{yours ? "You, for the Band" : "Eva, for the Club"}</strong>
              {yours && (
                <button type="button" disabled={!you} onClick={() => you?.focus()}
                  className="sr-only cursor-pointer bg-white px-2 text-[#1f45d6] focus-visible:not-sr-only focus-visible:outline-2 focus-visible:outline-white">
                  Type in the agreement
                </button>
              )}
              <span>{yours ? "Booking agreement.docx" : "a script"}</span>
            </div>
            <div className={yours ? "min-w-0 overflow-hidden" : "grid min-h-0 min-w-0 grid-rows-[2.75rem_minmax(0,1fr)] overflow-hidden [&_button]:hidden!"} inert={!yours}>
              {!yours && <p className="flex items-center border-b border-line-soft px-4 text-[0.8125rem] text-ink">The same file, as Eva sees it</p>}
              <DocxEditor
                experimentalWorkerOpen={false}
                documentBuffer={file}
                documentName="Booking agreement.docx"
                fontSource={FONTS}
                author={user.name}
                mode={yours ? mode : "suggesting"}
                onModeChange={yours ? setMode : undefined}
                initialZoom={zoom(wide ? (width - 14) / 2 : width)}
                toolbar={yours ? toolbar : null}
                showToolbar={yours}
                showFileOpen={false}
                downloadOnSave={false}
                showOutlineButton={false}
                showRuler={false}
                disableFindReplaceShortcuts
                commentsSidebarOpen={false}
                trackedChanges={{
                  appearance: "word",
                  getAuthorAppearance: ({ name }) => {
                    const person = people.find(item => item.name === name);
                    return person ? { color: person.color } : undefined;
                  },
                }}
                collaboration={{
                  clientId: 11 + index, user, initialUpdate: yours ? undefined : seed,
                  onReplica: joins[index], presence: seats[index]?.provider,
                }}
                colorMode="system"
                style={{ height: "100%" }}
                onReady={yours ? setYou : setEva}
                onError={(_, info) => { if (!info?.recoverable) onError(); }}
              />
            </div>
          </section>
        );
      })}
    </div>
  );
});
