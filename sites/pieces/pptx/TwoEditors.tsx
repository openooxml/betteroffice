"use client";

import { useEffect, useState } from "react";
import { PptxEditor, type PptxAsyncEditorApi, type PptxAsyncEditorProps } from "@betteroffice/pptx-react";
import { CollaborationProvider, type AsyncCollaborationReplica } from "@betteroffice/pptx/collaboration";
import { wire } from "@/components/live/wire";
import styles from "@/heroes/pptx/hero.module.css";

const fonts: PptxAsyncEditorProps["fontSource"] = { bundled: { packs: ["latin", "intl"] } };
const people = [
  { clientId: 11, user: { name: "Ida", color: "#1f45d6" } },
  { clientId: 12, user: { name: "Sol", color: "#b8470b" } },
];

type Props = { file: Uint8Array; seed: Uint8Array; onError: (message: string) => void };

export default function TwoEditors({ file, seed, onError }: Props) {
  const [first, setFirst] = useState<AsyncCollaborationReplica | null>(null);
  const [second, setSecond] = useState<AsyncCollaborationReplica | null>(null);
  const [providers, setProviders] = useState<CollaborationProvider[]>([]);
  const [left, setLeft] = useState<PptxAsyncEditorApi | null>(null);
  const [right, setRight] = useState<PptxAsyncEditorApi | null>(null);
  const [synced, setSynced] = useState(false);
  const [busy, setBusy] = useState(false);
  const [notice, setNotice] = useState("");
  const ready = !!left && !!right && synced;

  useEffect(() => {
    if (!first || !second) return;
    const ends = wire();
    const pair = [first, second].map((replica, i) =>
      new CollaborationProvider(replica, ends[i], { user: people[i].user })
    );
    const check = () => setSynced(pair.every((provider) => provider.synced));
    const release = pair.flatMap((provider) => [
      provider.onStatus(check),
      provider.onError((error) => onError(error.message)),
    ]);
    setProviders(pair);
    pair.forEach((provider) => provider.connect());
    check();
    return () => {
      release.forEach((off) => off());
      pair.forEach((provider) => provider.destroy());
      setProviders([]);
      setSynced(false);
    };
  }, [first, second, onError]);

  async function recolor(editor: PptxAsyncEditorApi, name: string) {
    setBusy(true);
    setNotice("");
    onError("");
    try {
      const deck = await editor.handleAsync();
      const expectVersion = await editor.version();
      const { slides } = await deck.snapshot();
      const slide = slides.find((item) => item.shapes.some((shape) => shape.name === "Step Deliver"));
      const step = slide?.shapes.find((shape) => shape.name === "Step Deliver");
      if (!slide || !step) return onError("Could not find the Deliver box.");
      if (!(await editor.goToSlide(slides.indexOf(slide) + 1))) return onError("Could not open the delivery slide.");
      const target = { slideId: slide.id, shapeId: step.id };
      const orange = step.resolvedFillColor?.toUpperCase() !== "#FFD19F";
      const color = orange ? "#FFD19F" : "#AEEBD2";
      const start = performance.now();
      const result = await editor.applyEdits({ expectVersion, steps: [{ op: "setShapeFill", target, color }] });
      if (!result.ok) onError(result.failure.message);
      else if (!result.applied) onError("The Deliver box kept its color.");
      else setNotice(`${name} changed the Deliver box to ${orange ? "orange" : "green"} in ${(performance.now() - start).toFixed(1)} ms.`);
    } catch {
      onError("Could not change the Deliver box. Finish your edit and try again.");
    } finally {
      setBusy(false);
    }
  }

  return (
    <div data-testid="two-people" data-ready={ready}>
      <div className="grid grid-cols-1 gap-4 md:grid-cols-2">
        {people.map(({ user, clientId }, index) => {
          const api = index ? right : left;
          const setApi = index ? setRight : setLeft;
          return (
            <section key={clientId} aria-label={`${user.name}’s editor`} className="mx-auto w-full max-w-[35rem] border border-line">
              <div className="flex items-center justify-between bg-surface px-3 text-sm">
                <strong>{user.name}</strong>
                <button type="button" className="textlink h-11 cursor-pointer disabled:cursor-progress disabled:text-ink disabled:no-underline"
                  aria-label={`Highlight Deliver as ${user.name}`} disabled={!ready || busy}
                  onClick={() => api && void recolor(api, user.name)}>Highlight Deliver</button>
              </div>
              <div className={styles.frame} data-deck="wide">
                <div className={styles.size} style={{ aspectRatio: "16 / 9" }} aria-hidden="true" />
                <div className={styles.editor} inert={!ready}>
                  {(index === 0 || left) && (
                    <PptxEditor
                      file={file}
                      fileName="text-and-shapes.pptx"
                      fontSource={fonts}
                      showToolbar={false}
                      collaboration={{
                        clientId, initialUpdate: seed, onReplica: index ? setSecond : setFirst,
                        presence: providers[index],
                      }}
                      onReady={(editor) => {
                        setApi(editor);
                        return () => setApi(null);
                      }}
                      onError={(error) => onError(error.message)}
                    />
                  )}
                </div>
              </div>
            </section>
          );
        })}
      </div>
      <p role="status" className="mt-3 font-mono text-xs text-dim">
        {ready ? notice || "Both editors are connected in this tab. Try moving a box." : "Connecting the two editors…"}
      </p>
    </div>
  );
}
