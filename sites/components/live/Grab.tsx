"use client";

import { useRef, useState } from "react";
import styles from "./grab.module.css";

export const grabHelp = "Drag or use arrow keys to adjust. Hold Shift for smaller steps. Double-click, tap or press Enter to type.";

export type Control = {
  label: string;
  min: number;
  max: number;
  step: number;
  fine?: number;
  pixels: number;
  format?: (value: number) => string;
  words?: readonly string[];
};

type Props<Input extends string> = {
  field: Input;
  control: Control;
  help?: string;
  value: number | null;
  start: () => void;
  change: (field: Input, value: number) => void;
};

export function Grab<Input extends string>({ field, control, value, start, change, help = grabHelp }: Props<Input>) {
  const { label, min, max, step, fine = step, pixels, format = String, words } = control;
  const drag = useRef<{ x: number; value: number; moved: boolean } | null>(null);
  const [typing, setTyping] = useState(false);
  const slider = useRef<HTMLSpanElement>(null);
  const amount = value ?? min;
  const shown = value === null ? "?" : words?.[value - min] ?? format(value);

  function write(next: number) {
    const bounded = Math.min(max, Math.max(min, next));
    const fixed = Math.round(bounded / fine) * fine;
    const rounded = Number(fixed.toFixed(2));
    if (rounded !== value) change(field, rounded);
  }

  return (
    <span className={styles.grab} data-field={field}>
      <span
        ref={slider}
        role="slider"
        tabIndex={typing ? -1 : 0}
        aria-hidden={typing}
        aria-label={label}
        aria-describedby="grab-help"
        title={help}
        aria-valuenow={amount}
        aria-valuemin={Math.min(min, amount)}
        aria-valuemax={Math.max(max, amount)}
        aria-valuetext={value === null ? "Enter a number" : shown}
        onKeyDown={(event) => {
          const unit = event.shiftKey ? fine : step;
          const keys: Record<string, number> = {
            ArrowLeft: amount - unit, ArrowDown: amount - unit, ArrowUp: amount + unit, ArrowRight: amount + unit,
            PageUp: amount + 5 * step, PageDown: amount - 5 * step, Home: min, End: max,
          };
          if (event.key === "Enter" || event.key === " ") {
            event.preventDefault();
            start();
            setTyping(true);
          } else if (Object.hasOwn(keys, event.key)) {
            event.preventDefault();
            start();
            write(keys[event.key]);
          }
        }}
        onPointerDown={(event) => {
          if (!event.isPrimary || event.button !== 0) return;
          start();
          event.currentTarget.focus({ preventScroll: true });
          event.currentTarget.setPointerCapture(event.pointerId);
          drag.current = { x: event.clientX, value: amount, moved: false };
        }}
        onPointerMove={(event) => {
          const from = drag.current;
          if (!from || !event.currentTarget.hasPointerCapture(event.pointerId)) return;
          const distance = event.clientX - from.x;
          if (Math.abs(distance) < 4 && !from.moved) return;
          from.moved = true;
          write(from.value + Math.round(distance / pixels) * (event.shiftKey ? fine : step));
        }}
        onPointerUp={(event) => {
          if (drag.current && !drag.current.moved && event.pointerType !== "mouse") setTyping(true);
          drag.current = null;
        }}
        onLostPointerCapture={() => { drag.current = null; }}
        onDoubleClick={() => setTyping(true)}
      >
        {shown}
      </span>
      {typing && (
        <input
          type={words ? "text" : "number"}
          inputMode={words ? "text" : fine < 1 ? "decimal" : "numeric"}
          aria-label={label}
          min={words ? undefined : min}
          max={words ? undefined : max}
          step={words ? undefined : fine}
          autoFocus
          defaultValue={words ? shown : value ?? ""}
          onFocus={(event) => event.target.select()}
          onBlur={(event) => {
            const raw = event.target.value.trim().toLowerCase();
            const index = words?.indexOf(raw) ?? -1;
            const next = index >= 0 ? min + index : Number(raw);
            if (raw && Number.isFinite(next)) write(next);
            setTyping(false);
          }}
          onKeyDown={(event) => {
            if (event.key === "Escape") event.currentTarget.value = "";
            if (event.key === "Enter" || event.key === "Escape") {
              event.preventDefault();
              slider.current?.focus();
            }
          }}
        />
      )}
    </span>
  );
}
