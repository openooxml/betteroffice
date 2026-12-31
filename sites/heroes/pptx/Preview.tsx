import { useEffect, useRef } from "react";
import type { SlideDisplayList } from "@betteroffice/pptx";

type Props = {
  frame: SlideDisplayList;
  build: boolean;
  onPaint: () => void;
  onError: () => void;
};

export default function Preview({ frame, build, onPaint, onError }: Props) {
  const canvas = useRef<HTMLCanvasElement>(null);
  const finished = useRef(false);

  useEffect(() => {
    const context = canvas.current?.getContext("2d");
    if (!context) return onError();
    if (finished.current) return;
    let active = true;
    let timer: number | undefined;
    const motion = matchMedia("(prefers-reduced-motion: reduce)");

    async function draw() {
      const { paintSlide } = await import("@betteroffice/pptx");
      if (!active) return;
      const layers = frame.primitives;
      const first = layers.findIndex((layer) => layer.kind === "shape" && layer.name === "Top streak");
      const stops = layers.flatMap((layer, index) =>
        first >= 0 && index >= first && layer.kind === "shape" ? [index] : [],
      );
      const start = performance.now();
      const paint = async (step: number) => {
        if (!active) return;
        const done = !build || motion.matches || step >= stops.length || performance.now() - start >= 2300;
        await paintSlide(context!, done ? frame : { ...frame, primitives: layers.slice(0, stops[step]) });
        if (!active) return;
        if (done) {
          finished.current = true;
          onPaint();
        } else {
          timer = window.setTimeout(() => void paint(step + 1).catch(failed), 200);
        }
      };
      await paint(0);
    }

    const failed = () => { if (active) onError(); };
    void draw().catch(failed);
    return () => {
      active = false;
      window.clearTimeout(timer);
    };
  }, [frame, build, onPaint, onError]);

  const arrow = frame.primitives.find((item) => item.kind === "shape" && item.name === "Arrow");
  return (
    <>
      <canvas
        ref={canvas}
        role="img"
        aria-label="Proposed slide. Slide me. A black arrow with two eyes looks right on an orange background."
        width={frame.width}
        height={frame.height}
        className="absolute inset-0 h-full w-full"
      />
      {!build && arrow && (
        <span
          aria-hidden="true"
          className="absolute border-2 border-dashed border-white"
          style={{
            left: `${100 * arrow.x / frame.width}%`,
            top: `${100 * arrow.y / frame.height}%`,
            width: `${100 * arrow.w / frame.width}%`,
            height: `${100 * arrow.h / frame.height}%`,
          }}
        />
      )}
    </>
  );
}
