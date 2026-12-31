"use client";

import dynamic from "next/dynamic";
import { useEffect, useState } from "react";
import "@betteroffice/docx-react/styles.css";

const DocxEditor = dynamic(
  () => import("@betteroffice/docx-react").then((editor) => editor.DocxEditor),
  { ssr: false, loading: () => <p>Loading the editor</p> },
);

interface Props {
  url: string;
  onSave: (file: ArrayBuffer) => void;
}

export default function Editor({ url, onSave }: Props) {
  const [file, setFile] = useState<ArrayBuffer>();
  const [failed, setFailed] = useState(false);
  const [attempt, setAttempt] = useState(0);

  useEffect(() => {
    let current = true;
    setFailed(false);
    setFile(undefined);
    fetch(url)
      .then((response) => {
        if (!response.ok) throw new Error();
        return response.arrayBuffer();
      })
      .then((bytes) => current && setFile(bytes))
      .catch(() => current && setFailed(true));
    return () => {
      current = false;
    };
  }, [url, attempt]);

  if (failed) return (
    <p role="alert">
      Could not load the contract. <button onClick={() => setAttempt(attempt + 1)}>Try again</button>
    </p>
  );
  if (!file) return <p>Loading the contract</p>;

  return (
    <div style={{ height: "80vh" }}>
      <DocxEditor documentBuffer={file} documentName="contract.docx" showFileOpen={false} onSave={onSave} />
    </div>
  );
}
