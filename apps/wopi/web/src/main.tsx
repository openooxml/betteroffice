import { createRoot } from "react-dom/client";
import { configureDefaultFonts } from "@betteroffice/docx/layout";
import { SessionApi } from "./api";
import { displayUserName, readOpenFailure, readWopiConfig, type OpenFailure } from "./config";
import { FailurePage } from "./failure";
import { PostMessageBridge } from "./postMessage";
import WopiApp, { loadBaseline, wopiDebug, type Loaded } from "./page";
import { loadTranslations, openFailureText, pageStrings } from "./translations";
import "./styles.css";

function rootElement(): HTMLElement {
  const existing = document.getElementById("root");
  if (existing) return existing;
  const element = document.createElement("div");
  element.id = "root";
  return document.body.appendChild(element);
}

function showOpenFailure(failure: OpenFailure): void {
  wopiDebug({ step: "openFailed", openError: failure.reason });
  const bridge = new PostMessageBridge(window, failure.postMessageOrigin, {
    onSave: () => Promise.reject(new Error("editorNotReady")),
    onClose: () => bridge.uiClose(),
    onBlurFocus: () => {},
    onGrabFocus: () => window.focus(),
    onGetViews: () => [],
  });
  bridge.start();
  bridge.frameReady();
  bridge.bootFailed();
  createRoot(rootElement()).render(
    <FailurePage config={failure} bridge={bridge} message={openFailureText(pageStrings(failure.locale), failure.reason)} />,
  );
}

async function boot(): Promise<void> {
  wopiDebug({ step: "boot" });
  const failure = readOpenFailure(document);
  if (failure) return showOpenFailure(failure);
  const config = readWopiConfig(document);
  wopiDebug({ step: "config", format: config.format, postMessageOrigin: config.postMessageOrigin, canWrite: config.canWrite });
  const api = new SessionApi(config.sessionHandle);
  const actions: Loaded["actions"] = { views: [{ ViewId: 0, UserName: displayUserName(config.userFriendlyName) }] };
  const bridge = new PostMessageBridge(window, config.postMessageOrigin, {
    onSave: (options) => {
      if (!actions.save) return Promise.reject(new Error("editorNotReady"));
      return actions.save(options);
    },
    onClose: () => {
      void actions.close?.().catch(() => {});
    },
    onBlurFocus: () => {
      if (document.activeElement instanceof HTMLElement) document.activeElement.blur();
    },
    onGrabFocus: () => {
      window.focus();
      actions.grabFocus?.();
    },
    onGetViews: () => actions.views,
  });
  wopiDebug({ bridgeEnabled: bridge.enabled, bridgeOrigin: config.postMessageOrigin });
  bridge.start();
  bridge.frameReady();
  wopiDebug({ frameReadySent: true });

  let root: ReturnType<typeof createRoot> | null = null;
  try {
    configureDefaultFonts({ load: () => import("@betteroffice/fonts"), baseUrl: "/fonts/" });
    root = createRoot(rootElement());
    const [baseline, i18n] = await Promise.all([loadBaseline(api), loadTranslations(config)]);
    actions.views = [{ ViewId: baseline.clientId, UserName: displayUserName(config.userFriendlyName) }];
    const loaded: Loaded = { config, api, bridge, ...baseline, i18n, actions };
    root.render(<WopiApp loaded={loaded} />);
    wopiDebug({ step: "rendered" });
  } catch (error) {
    const message = error instanceof Error ? error.message : "Could not open the document.";
    wopiDebug({ step: "bootError", bootError: message });
    bridge.bootFailed();
    if (root) root.render(<FailurePage config={config} bridge={bridge} message={pageStrings(config.locale).openFailed} detail={message}
      actions={actions} release={() => api.close(AbortSignal.timeout(10_000))} />);
    else document.body.textContent = message;
  }
}

void boot();
