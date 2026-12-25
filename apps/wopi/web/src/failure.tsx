import { useState } from "react";

import { finishClose } from "./documentActions";
import type { OpenFailure } from "./config";
import type { PostMessageBridge } from "./postMessage";
import { pageStrings } from "./translations";

/** The page shown instead of the editor when the file does not open. */
export function FailurePage({ config, bridge, message, detail }: {
  config: Omit<OpenFailure, "reason">;
  bridge: PostMessageBridge;
  message: string;
  detail?: string;
}) {
  const [closed, setClosed] = useState(false);
  const text = pageStrings(config.locale);
  if (closed) return <div className="wopi-shell" role="status">{text.closed}</div>;
  return (
    <div className="wopi-shell">
      <header className="wopi-bar">
        <span className="wopi-name">{config.fileName}</span>
        <button type="button" className="wopi-close" onClick={() => finishClose(config, bridge, window, () => setClosed(true))}>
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
