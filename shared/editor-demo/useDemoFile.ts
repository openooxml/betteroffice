import { useCallback, useRef, useState } from "react";

export interface DemoFile {
  /** Keys the editor, so each opened file gets its own session. */
  id: number;
  name: string;
  bytes: Uint8Array;
}

export function useDemoFile() {
  const [file, setFile] = useState<DemoFile | null>(null);
  const [error, setError] = useState<string | null>(null);
  const sequence = useRef(0);

  const open = useCallback(async (name: string, read: () => Promise<ArrayBuffer>) => {
    const id = (sequence.current += 1);
    setError(null);
    try {
      const bytes = new Uint8Array(await read());
      if (id === sequence.current) setFile({ id, name, bytes });
    } catch (cause) {
      if (id !== sequence.current) return;
      setError(`Could not read ${name}: ${cause instanceof Error ? cause.message : String(cause)}`);
    }
  }, []);

  const openUrl = useCallback(
    (url: string, name: string) =>
      open(name, async () => {
        const response = await fetch(url);
        if (!response.ok) throw new Error(`${response.status} ${response.statusText}`);
        return response.arrayBuffer();
      }),
    [open],
  );
  const openFile = useCallback((picked: File) => open(picked.name, () => picked.arrayBuffer()), [open]);

  return { file, error, setError, openUrl, openFile };
}
