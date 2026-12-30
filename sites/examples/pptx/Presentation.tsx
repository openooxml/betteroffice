"use client";

import { useRef, useState, type ChangeEvent } from "react";
import { PptxEditor } from "@betteroffice/pptx-react";

export interface Deck {
  name: string;
  bytes: Uint8Array;
}

interface Props {
  start: Deck;
  allowOpen?: boolean;
  onSave: (deck: Deck) => void;
}

export default function Presentation({ start, allowOpen = true, onSave }: Props) {
  const [deck, setDeck] = useState(start);
  const [error, setError] = useState("");
  const sequence = useRef(0);

  async function openFile(event: ChangeEvent<HTMLInputElement>) {
    const file = event.target.files?.[0];
    if (!file) return;
    event.target.value = "";
    const id = ++sequence.current;
    setError("");
    try {
      const bytes = new Uint8Array(await file.arrayBuffer());
      if (id === sequence.current) setDeck({ name: file.name, bytes });
    } catch {
      if (id === sequence.current) setError("Could not read the file. Choose it again.");
    }
  }

  return (
    <>
      {allowOpen && (
        <label>
          Open a .pptx file <input type="file" accept=".pptx" onChange={openFile} />
        </label>
      )}
      {error && <p role="alert">{error}</p>}
      <div style={{ height: 640 }}>
        <PptxEditor
          file={deck.bytes}
          fileName={deck.name}
          onSave={(bytes) => onSave({ name: deck.name, bytes })}
        />
      </div>
    </>
  );
}
