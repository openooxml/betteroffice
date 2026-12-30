"use client";

import { useEffect, useState } from "react";

export function Download({ name, bytes }: { name: string; bytes: Uint8Array }) {
  const [url, setUrl] = useState("");
  useEffect(() => {
    const link = URL.createObjectURL(new Blob([bytes.slice()]));
    setUrl(link);
    return () => URL.revokeObjectURL(link);
  }, [bytes]);

  return url && <a className="textlink text-sm font-medium [overflow-wrap:anywhere]" href={url} download={name}>
    Download {name}
  </a>;
}
