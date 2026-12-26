import { normalizeHttpOrigin } from "./postMessage";

/** Page configuration embedded by the server in #wopi-config. */
export interface WopiPageConfig {
  sessionHandle: string;
  fileName: string;
  format: "docx" | "xlsx" | "pptx";
  canWrite: boolean;
  viewOnlyReason: string | null;
  /** The session holds edits that the changed file cannot take. */
  unsavedEdits: boolean;
  postMessageOrigin: string;
  closeUrl: string;
  closePostMessage?: boolean;
  locale: string | null;
  userFriendlyName: string;
  tokenExpiresAt: number | null;
}

const FORMATS = new Set(["docx", "xlsx", "pptx"]);

function asString(value: unknown, fallback = ""): string {
  return typeof value === "string" ? value : fallback;
}

function asNullableString(value: unknown): string | null {
  return typeof value === "string" && value !== "" ? value : null;
}

function asHttpUrl(value: unknown): string {
  const raw = asString(value);
  if (raw === "") return "";
  try {
    const url = new URL(raw);
    return url.protocol === "http:" || url.protocol === "https:" ? url.href : "";
  } catch {
    return "";
  }
}

/** Parses and validates the embedded page configuration. */
export function parseWopiConfig(raw: unknown): WopiPageConfig {
  if (typeof raw !== "object" || raw === null) throw new Error("Missing WOPI page configuration.");
  const record = raw as Record<string, unknown>;
  const sessionHandle = asString(record.sessionHandle);
  if (sessionHandle === "") throw new Error("Missing WOPI session handle.");
  const format = asString(record.format);
  if (!FORMATS.has(format)) throw new Error(`Unsupported WOPI format: ${format || "unknown"}.`);
  return {
    sessionHandle,
    fileName: asString(record.fileName, "document"),
    format: format as WopiPageConfig["format"],
    canWrite: record.canWrite === true,
    viewOnlyReason: asNullableString(record.viewOnlyReason),
    unsavedEdits: record.unsavedEdits === true,
    postMessageOrigin: normalizeHttpOrigin(asString(record.postMessageOrigin)),
    closeUrl: asHttpUrl(record.closeUrl),
    closePostMessage: record.closePostMessage === undefined ? undefined : record.closePostMessage === true,
    locale: asNullableString(record.locale),
    userFriendlyName: asString(record.userFriendlyName).trim(),
    tokenExpiresAt: typeof record.tokenExpiresAt === "number" && Number.isFinite(record.tokenExpiresAt) ? record.tokenExpiresAt : null,
  };
}

/** Reads the configuration from a #wopi-config script element. */
export function readWopiConfig(doc: { querySelector(selector: string): { textContent: string | null } | null }): WopiPageConfig {
  const element = doc.querySelector("#wopi-config");
  if (!element || !element.textContent) throw new Error("Missing WOPI page configuration.");
  return parseWopiConfig(JSON.parse(element.textContent));
}

/** What the server says instead of the configuration when the file does not open. */
export type OpenFailure = Pick<WopiPageConfig, "fileName" | "locale" | "postMessageOrigin" | "closeUrl" | "closePostMessage"> & { reason: string };

/** Reads a #wopi-config element that reports a file the server did not open. */
export function readOpenFailure(doc: Parameters<typeof readWopiConfig>[0]): OpenFailure | null {
  let record: Record<string, unknown> | null = null;
  try {
    record = JSON.parse(doc.querySelector("#wopi-config")?.textContent ?? "null");
  } catch {}
  const reason = asString(record?.openError);
  if (!record || reason === "") return null;
  return {
    reason,
    fileName: asString(record.fileName),
    locale: asNullableString(record.locale),
    postMessageOrigin: normalizeHttpOrigin(asString(record.postMessageOrigin)),
    closeUrl: asHttpUrl(record.closeUrl),
    closePostMessage: record.closePostMessage === undefined ? undefined : record.closePostMessage === true,
  };
}

/** The name shown for the user, with a Guest fallback. */
export function displayUserName(userFriendlyName: string): string {
  return userFriendlyName.trim() || "Guest";
}

/** A random collaboration client id for one browser. */
export function randomClientId(): number {
  return (crypto.getRandomValues(new Uint32Array(1))[0]! & 0x7fffffff) || 1;
}
