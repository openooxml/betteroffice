import { useCallback, useEffect, useRef, useState } from "react";

import { finishClose } from "./documentActions";
import type { OpenFailure } from "./config";
import type { PostMessageBridge } from "./postMessage";
import { pageStrings } from "./translations";

/** The page shown instead of the editor when the file does not open. */
export function FailurePage({ config, bridge, message, detail, actions, release }: {
  config: Omit<OpenFailure, "reason">;
  bridge: PostMessageBridge;
  message: string;
  detail?: string;
  /** Where the host's own Close button looks for what to do. */
  actions?: { close?: () => Promise<void> };
  /** Leaves the session, when the server has opened one. */
  release?: () => Promise<void>;
}) {
  const [closed, setClosed] = useState(false);
  const released = useRef<Promise<void> | null>(null);
  const text = pageStrings(config.locale);
  const close = useCallback(async (): Promise<void> => {
    if (release) await (released.current ??= release().catch(() => {}));
    finishClose(config, bridge, window, () => setClosed(true));
  }, [bridge, config, release]);
  useEffect(() => {
    if (actions) actions.close = close;
  }, [actions, close]);
  if (closed) return <div className="wopi-shell" role="status">{text.closed}</div>;
  return (
    <div className="wopi-shell">
      <header className="wopi-bar">
        <span className="wopi-name">{config.fileName}</span>
        <button type="button" className="wopi-close" onClick={() => void close()}>
          {text.close}
        </button>
      </header>
      <div className="wopi-error" role="alert">
        <p>{message}</p>
        {detail ? <p className="wopi-error-detail">{detail}</p> : null}
      </div>
    </div>
  );
}
