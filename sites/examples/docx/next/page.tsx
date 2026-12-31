"use client";

import { useRef, useState } from "react";
import Editor from "./Editor";

const url = "/api/contract";

export default function Page() {
  const [status, setStatus] = useState("");
  const queue = useRef(Promise.resolve());

  function save(file: ArrayBuffer) {
    setStatus("Saving");
    const job = queue.current.then(async () => {
      const response = await fetch(url, { method: "PUT", body: file }).catch(() => null);
      if (queue.current !== job) return;
      setStatus(response?.ok ? "Saved" : "Could not save. Choose File > Save to try again.");
    });
    queue.current = job;
  }

  return (
    <>
      <p role="status">{status}</p>
      <Editor url={url} onSave={save} />
    </>
  );
}
