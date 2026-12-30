import { randomInt, randomUUID } from "node:crypto";
import { DEFAULT_RECONNECT_GRACE_MS } from "../config";
import type { CheckFileInfo, HostClient } from "../host/client";
import { WopiHostError } from "../host/errors";
import { redactText } from "../host/redact";
import { blankDocument } from "../blank";
import type { CopyState } from "../baseline";
import { OpenError, openServerReplica, type Format, type JoinPayload, type ServerReplica } from "../replica/replica";
import { electLeader } from "./leader";
import { UserSession } from "./userSession";
import { FileJournal, type JournalData } from "./journal";
import { applyXlsxStructure } from "../replica/engines";
import type { StructureOp } from "./structure";
import { noopLogger, systemScheduler, type SessionLogger, type SessionScheduler } from "./scheduler";

export const LOCK_REFRESH_MS = 10 * 60 * 1000;
export const LOCK_LEASE_MS = 30 * 60 * 1000;
export const AUTOSAVE_DEBOUNCE_MS = 30 * 1000;
export const AUTOSAVE_MAX_MS = 5 * 60 * 1000;
const MAX_UPLOADS_PER_SAVE = 3;
/** Users whose access one save or lock refresh may try, without those answered with 401; the next try starts with those not refused lately. */
const MAX_USERS_PER_TRY = 5;
/** With no editor connected, a failed upload goes on to the next access until the try has lasted this long; the others' last turn goes on to the end. */
const MAX_FAILING_TRY_MS = 10 * 1000;
export const HEARTBEAT_TIMEOUT_MS = 60 * 1000;
export const HOLD_FLUSH_MS = 30 * 60 * 1000;
const HOLD_LAST_TRY_MS = 60 * 1000;
export const TOKEN_EXPIRY_WARNING_MS = 5 * 60 * 1000;
export const STRUCTURE_READY_MS = 4000;
const TOKEN_EXPIRY_SAVE_MS = 15 * 1000;
const ACCESS_CHECK_MS = 5 * 60 * 1000;
const ACCESS_CHECK_JITTER_MS = 30 * 1000;
const ACCESS_RECHECK_MS = 30 * 1000;
const ACCESS_REFUSED_MS = 2 * 60 * 1000;
/** Refusals without another answer in between that put a user out, also when they were away meanwhile. */
const ACCESS_REFUSALS = 5;
const ACCESS_RECONNECT_GAP_MS = 10 * 1000;
const ACCESS_RECONNECT_SPREAD_MS = 60 * 1000;
export const OUR_LOCK_PREFIX = "bo1:";
export const MAX_TIMER_MS = 2147483647;

export type FileSessionState = "opening" | "open" | "closing" | "closed";
export type ViewOnlyReason = "lockedElsewhere" | "externalChange" | "lockLost" | "journalBroken";

/** Failure raised by the session layer. */
export class SessionError extends Error {
  readonly kind: string;
  /** What the host said about the file, when it could not be opened. */
  info?: CheckFileInfo;
  constructor(kind: string, message: string) {
    super(message);
    this.name = "SessionError";
    this.kind = kind;
  }
}

/** Events emitted by a file session. Payloads never carry tokens or content. */
export interface FileSessionEvents {
  leaderChanged: { leaderId: string | null; previousLeaderId: string | null };
  saved: { itemVersion: string | null; by: string | null };
  saveFailed: { kind: string };
  conflict: { name: string; url?: string; copyName: string; copyUrl?: string };
  viewOnly: { reason: ViewOnlyReason };
  rejoinRequired: { reason: "sourceChanged" | "structure" };
  structurePending: { by: string; ops: StructureOp[]; attempt: number };
  structureEnded: Record<string, never>;
  writable: Record<string, never>;
  journalBroken: { kind: "writeFailed" };
  replicaUpdate: { update: Uint8Array };
  closed: Record<string, never>;
  lostFlush: Record<string, never>;
  tokenExpiring: { userId: string; hostUserId: string; expiresAt: number | null };
  userInvalidated: { userId: string; reason?: "unauthorized" };
}

export type FileSessionEventName = keyof FileSessionEvents;
type Listener<T> = (payload: T) => void;

/** Join request for one user. */
export interface JoinInput {
  wopiSrc: string;
  accessToken: string;
  accessTokenTtl: number;
  mode: "edit" | "view";
}

/** File summary returned on join. */
export interface JoinFileInfo {
  name: string;
  size: number;
  canWrite: boolean;
  readOnly: boolean;
}

/** Result of joining a file session. */
export interface JoinResult {
  user: UserSession;
  file: JoinFileInfo;
  joinPayload: JoinPayload;
  viewOnlyReason?: ViewOnlyReason;
  session: FileSession;
  sessionKey: string;
}

/** Result of an explicit or automatic save attempt. */
export interface SaveResult {
  saved: boolean;
  itemVersion: string | null;
  by: string | null;
  conflictName?: string;
  conflictUrl?: string;
}

/** Dependencies for one file session. */
export interface FileSessionDeps {
  hostClient: HostClient;
  hostId: string;
  wopiSrc: string;
  fileKey: string;
  instanceId: string;
  logger?: SessionLogger;
  now?: () => number;
  scheduler?: SessionScheduler;
  journal?: FileJournal | null;
  maxEditorsPerFile?: number;
  reconnectGraceMs?: number;
  autosave?: boolean;
  openReplica?: typeof openServerReplica;
  onClosed?: (session: FileSession) => void;
  isLiveLock?: (lock: string) => boolean;
}

interface SaveOptions {
  tokenUser?: UserSession | null;
  isAutosave: boolean;
  isExitSave: boolean;
  by?: string | null;
}

function formatFromName(name: string): Format {
  const ext = name.slice(name.lastIndexOf(".") + 1).toLowerCase();
  if (ext === "docx" || ext === "xlsx" || ext === "pptx") return ext;
  throw new SessionError("unsupportedFormat", `unsupported file extension: ${ext}`);
}

function mayWrite(info: CheckFileInfo): boolean {
  return info.UserCanWrite === true && info.ReadOnly !== true;
}

/** Whether the host turned down this user's token, not the document. */
function refusesUser(err: unknown): err is WopiHostError {
  return err instanceof WopiHostError && (err.status === 401 || err.status === 403 || err.status === 404);
}

function conflictTargetName(name: string, now: number): string {
  const date = new Date(now);
  const pad = (value: number) => String(value).padStart(2, "0");
  const stamp = `${date.getUTCFullYear()}-${pad(date.getUTCMonth() + 1)}-${pad(date.getUTCDate())} ${pad(date.getUTCHours())}.${pad(date.getUTCMinutes())}`;
  const dot = name.lastIndexOf(".");
  if (dot > 0) return `${name.slice(0, dot)} (conflict ${stamp}).${name.slice(dot + 1)}`;
  return `${name} (conflict ${stamp})`;
}

/** One file session: users, lock, replica, leader and saves for one file. */
export class FileSession {
  readonly hostId: string;
  readonly wopiSrc: string;
  readonly fileKey: string;
  readonly lockId: string;
  #deps: FileSessionDeps;
  #host: HostClient;
  #logger: SessionLogger;
  #now: () => number;
  #scheduler: SessionScheduler;
  #state: FileSessionState = "opening";
  #users = new Map<string, UserSession>();
  #history: UserSession[] = [];
  /** Users who left before their edits were saved. */
  #unsavedLeavers = new Set<UserSession>();
  /** Saved last after having left, and may still have to unlock. */
  #lastSaver: UserSession | null = null;
  #refusals = 0;
  #replica: ServerReplica | null = null;
  #leader: UserSession | null = null;
  #listeners = new Map<string, Set<Listener<never>>>();
  #opChain: Promise<unknown> = Promise.resolve();
  #fileName = "";
  #fileSize = 0;
  #lastModifiedTime: string | null = null;
  #itemVersion: string | null = null;
  /** Bytes sent with PutFile whose resulting version is not known. */
  #unconfirmedBytes: Uint8Array | null = null;
  #lockHeld = false;
  #lockNeedsRecovery = false;
  #lastLockRefreshAt = 0;
  #lockDeadline: number | null = null;
  #refreshFailures = 0;
  #leaseTimer: ReturnType<typeof setTimeout> | null = null;
  #viewOnlyReason: ViewOnlyReason | null = null;
  #savedVersion = 0;
  #firstDirtyAt: number | null = null;
  #lastUpdateAt = 0;
  #everHadEditor = false;
  #holdPending = false;
  #holdUntil = 0;
  /** When the users other than the first have their next turn while edits wait with no editor connected. */
  #othersAt = 0;
  #othersGap = 0;
  #firstFailedAt: number | null = null;
  #refreshTimer: ReturnType<typeof setTimeout> | null = null;
  #autosaveTimer: ReturnType<typeof setTimeout> | null = null;
  #holdTimer: ReturnType<typeof setTimeout> | null = null;
  #sweepTimer: ReturnType<typeof setInterval> | null = null;
  #reconnectTimers = new Map<string, Array<ReturnType<typeof setTimeout>>>();
  #userTimers = new Map<string, Array<ReturnType<typeof setTimeout>>>();
  #accessTimers = new Map<string, ReturnType<typeof setTimeout>>();
  #format: Format | null = null;
  #sourceBytes: Uint8Array | null = null;
  #baselineGeneration = 0;
  #journalActive = false;
  #journalBroken = false;
  #pendingJoins = 0;
  #offLocalUpdate: (() => void) | null = null;
  #openedClientId: number | null = null;
  #openedInitialState: Uint8Array | null = null;
  #replayStats: { accepted: number; rejected: number } | null = null;
  #applyingUpdate = false;
  #checkingSource = false;
  #structureWait: { missing: Set<string>; done: () => void } | null = null;
  /** Numbers the structural edits, so that a late answer to one does not count for the next. */
  #structureAttempt = 0;

  constructor(deps: FileSessionDeps) {
    this.#deps = deps;
    this.hostId = deps.hostId;
    this.wopiSrc = deps.wopiSrc;
    this.fileKey = deps.fileKey;
    this.lockId = `${OUR_LOCK_PREFIX}${deps.instanceId}:${randomUUID()}`;
    this.#host = deps.hostClient;
    this.#logger = deps.logger ?? noopLogger;
    this.#now = deps.now ?? (() => Date.now());
    this.#scheduler = deps.scheduler ?? systemScheduler;
    this.#sweepTimer = this.#scheduler.setInterval(() => {
      this.#enqueueTask(() => this.#sweepInternal());
    }, 5000);
  }

  get state(): FileSessionState {
    return this.#state;
  }

  get users(): UserSession[] {
    return [...this.#users.values()];
  }

  get leader(): UserSession | null {
    return this.#leader;
  }

  get replica(): ServerReplica | null {
    return this.#replica;
  }

  get format(): Format | null {
    return this.#format;
  }

  get fileName(): string {
    return this.#fileName;
  }

  get sourceBytes(): Uint8Array | null {
    return this.#sourceBytes;
  }

  get baselineGeneration(): number {
    return this.#baselineGeneration;
  }

  get lockHeld(): boolean {
    this.#checkLockLease();
    return this.#lockHeld;
  }

  get journalBroken(): boolean {
    return this.#journalBroken;
  }

  /** Most users that may be connected to this file at once. */
  get maxEditorsPerFile(): number {
    return this.#deps.maxEditorsPerFile ?? 50;
  }

  get viewOnly(): boolean {
    return this.#viewOnlyReason !== null;
  }

  /** Whether edits remain that the file, changed by another application, cannot take. */
  get holdsUnsavableEdits(): boolean {
    return this.#viewOnlyReason === "externalChange" && this.dirty;
  }

  get viewOnlyReason(): ViewOnlyReason | null {
    return this.#viewOnlyReason;
  }

  get dirty(): boolean {
    return this.#replica !== null && this.#replica.version > this.#savedVersion;
  }

  get itemVersion(): string | null {
    return this.#itemVersion;
  }

  get awaitingFlushToken(): boolean {
    return this.#holdPending;
  }

  /** Accepted and rejected counts from the last journal replay. */
  get replayStats(): { accepted: number; rejected: number } | null {
    return this.#replayStats;
  }

  /** Subscribes to a session event and returns an unsubscribe function. */
  on<E extends FileSessionEventName>(event: E, listener: Listener<FileSessionEvents[E]>): () => void {
    let set = this.#listeners.get(event);
    if (!set) {
      set = new Set();
      this.#listeners.set(event, set);
    }
    set.add(listener as Listener<never>);
    return () => {
      set.delete(listener as Listener<never>);
    };
  }

  /** Removes a session event listener. */
  off<E extends FileSessionEventName>(event: E, listener: Listener<FileSessionEvents[E]>): void {
    this.#listeners.get(event)?.delete(listener as Listener<never>);
  }

  #emit<E extends FileSessionEventName>(event: E, payload: FileSessionEvents[E]): void {
    const set = this.#listeners.get(event);
    if (!set) return;
    for (const listener of [...set]) {
      try {
        (listener as Listener<FileSessionEvents[E]>)(payload);
      } catch {}
    }
  }

  #scrub(text: string): string {
    let out = redactText(text);
    for (const user of this.#history) {
      if (user.accessToken) out = out.split(user.accessToken).join("***");
    }
    return out;
  }

  #log(level: "info" | "warn" | "error", message: string, meta?: Record<string, unknown>): void {
    const safe = this.#scrub(message);
    if (level === "info") this.#logger.info(safe, meta);
    else if (level === "warn") this.#logger.warn(safe, meta);
    else this.#logger.error(safe, meta);
  }

  /** Returns a user by session handle id. */
  getUser(id: string): UserSession | null {
    return this.#users.get(id) ?? null;
  }

  /** Whether a join call is queued or running. */
  get hasPendingJoin(): boolean {
    return this.#pendingJoins > 0;
  }

  #enqueue<T>(task: () => Promise<T> | T): Promise<T> {
    const run = this.#opChain.then(task);
    this.#opChain = run.then(
      () => undefined,
      () => undefined,
    );
    return run;
  }

  #enqueueTask(task: () => Promise<unknown> | unknown): void {
    void this.#enqueue(task).catch(() => {
      this.#log("warn", "session task failed");
    });
  }

  /** Joins a user to this file session. */
  join(input: JoinInput): Promise<JoinResult> {
    this.#pendingJoins += 1;
    return this.#enqueue(() => this.#joinInternal(input).catch((err: unknown) => {
      if (err instanceof WopiHostError && err.kind === "unauthorized") {
        const user = this.#history.find((candidate) => candidate.accessToken === input.accessToken);
        if (user) this.#markTokenDead(user);
      }
      throw err;
    })).finally(() => {
      this.#pendingJoins -= 1;
    });
  }

  async #joinInternal(input: JoinInput): Promise<JoinResult> {
    if (this.#state === "closed" || this.#state === "closing") {
      throw new SessionError("closed", "file session is closed");
    }
    const info = await this.#host.checkFileInfo({ wopiSrc: this.wopiSrc, accessToken: input.accessToken });
    try {
      return await this.#joinWith(input, info);
    } catch (err) {
      if (err instanceof OpenError || err instanceof SessionError || err instanceof WopiHostError) err.info = info;
      throw err;
    }
  }

  async #joinWith(input: JoinInput, info: CheckFileInfo): Promise<JoinResult> {
    const max = this.maxEditorsPerFile;
    const connectedCount = [...this.#users.values()].filter((user) => user.connected).length;
    if (connectedCount >= max) {
      throw new SessionError("tooManyEditors", "max editors per file reached");
    }
    const wantsWrite = input.mode === "edit" && mayWrite(info);
    const first = this.#replica === null;
    if (first) {
      try {
        this.#state = "opening";
        this.#format = formatFromName(info.BaseFileName);
        this.#fileName = info.BaseFileName;
        this.#fileSize = info.Size;
        this.#lastModifiedTime = info.LastModifiedTime ?? null;
        this.#itemVersion = info.Version ?? null;
        const fetched = await this.#host.readFile({ wopiSrc: this.wopiSrc, accessToken: input.accessToken });
        const isBlank = fetched.byteLength === 0;
        if (isBlank && info.Size > 0) {
          throw new WopiHostError("invalidResponse", "GetFile returned no bytes for a non-empty file");
        }
        const bytes = isBlank ? await blankDocument(this.#format) : fetched;
        if (isBlank) {
          this.#savedVersion = -1;
          this.#firstDirtyAt = this.#now();
        }
        this.#sourceBytes = bytes;
        const open = this.#deps.openReplica ?? openServerReplica;
        this.#attachReplica(await open(this.#format, bytes, { clientId: randomInt(1, 2000000000) }));
        this.#baselineGeneration += 1;
        this.#openedClientId = this.#replica!.clientId;
        try {
          this.#openedInitialState = this.#replica!.encodeStateAsUpdate();
        } catch {
          this.#openedInitialState = null;
        }
        this.#state = "open";
      } catch (err) {
        this.#failOpening();
        throw err;
      }
    } else {
      this.#fileName = info.BaseFileName || this.#fileName;
      this.#fileSize = info.Size;
      if (wantsWrite && this.#viewOnlyReason === "externalChange" && !this.dirty && !this.#journalBroken) {
        await this.#openChangedFile(input.accessToken, info);
      }
    }
    this.#checkLockLease();
    const lockHeldBefore = this.#lockHeld;
    if (!this.#lockHeld && (this.#viewOnlyReason === null || this.#lockNeedsRecovery) && wantsWrite) {
      try {
        await this.#attemptLock(input.accessToken);
      } catch (err) {
        if (first) this.#failOpening();
        throw err;
      }
    }
    const lockJustAcquired = !lockHeldBefore && this.#lockHeld;
    try {
      if (lockJustAcquired) {
        await this.#refreshSourceUnderLock(input.accessToken);
        this.#lockNeedsRecovery = false;
        if (this.#viewOnlyReason === "lockLost") {
          this.#viewOnlyReason = null;
          this.#emit("writable", {});
        }
      }
      if (this.#lockHeld && !this.#journalActive) {
        await this.#activateJournal(this.#itemVersion, input.accessToken);
      }
    } catch (err) {
      if (lockJustAcquired) {
        try {
          await this.#host.unlock({ wopiSrc: this.wopiSrc, accessToken: input.accessToken, lock: this.lockId });
        } catch {
          this.#log("warn", "unlock after failed open failed");
        }
        this.#loseLock();
        this.#scheduleRefresh();
      }
      if (first) this.#failOpening();
      throw err;
    }
    let canWrite = wantsWrite && this.#viewOnlyReason === null;
    const now = this.#now();
    const user = new UserSession({
      hostId: this.hostId,
      wopiSrc: this.wopiSrc,
      accessToken: input.accessToken,
      accessTokenTtl: input.accessTokenTtl,
      userId: info.UserId,
      friendlyName: info.UserFriendlyName ?? "",
      canWrite: wantsWrite && this.#canUseSaveCredentials(),
      joinedAt: now,
      postMessageOrigin: info.PostMessageOrigin ?? "",
      closeUrl: info.CloseUrl ?? "",
      closePostMessage: info.ClosePostMessage,
    });
    this.#users.set(user.id, user);
    this.#history.push(user);
    if (user.canWrite) this.#everHadEditor = true;
    this.#scheduleUserTimers(user);
    this.#scheduleAccessCheck(user);
    const resumed = this.#holdPending && this.#isConnectedEditor(user);
    if (resumed) this.#endHold();
    await this.#refreshLeader(lockJustAcquired);
    canWrite = user.canWrite && this.#viewOnlyReason === null;
    if (this.#isConnectedEditor(user) && this.dirty && !this.#holdPending && this.#autosaveTimer === null) this.#scheduleAutosave();
    if (resumed) {
      if (this.dirty) {
        await this.#saveInternal({ tokenUser: user, isAutosave: false, isExitSave: false, by: user.id });
      }
      if (this.dirty) this.#scheduleAutosave();
    }
    const result: JoinResult = {
      user,
      file: { name: this.#fileName, size: this.#fileSize, canWrite, readOnly: !canWrite },
      joinPayload: this.#replica!.joinPayload(),
      session: this,
      sessionKey: this.fileKey,
    };
    if (this.#viewOnlyReason) result.viewOnlyReason = this.#viewOnlyReason;
    return result;
  }

  #attachReplica(replica: ServerReplica): void {
    this.#replica = replica;
    this.#offLocalUpdate = replica.onLocalUpdate((update) => {
      if (this.#applyingUpdate) return;
      try {
        if (this.#journalActive) this.#deps.journal?.appendUpdate(update);
      } catch {
        this.#markJournalBroken();
      }
      this.#emit("replicaUpdate", { update });
    });
  }

  #destroyReplica(): void {
    if (this.#offLocalUpdate) {
      try {
        this.#offLocalUpdate();
      } catch {}
      this.#offLocalUpdate = null;
    }
    if (this.#replica) {
      try {
        this.#replica.destroy();
      } catch {}
      this.#replica = null;
    }
  }

  #failOpening(): void {
    this.#state = "opening";
    this.#clearTimer("refresh");
    this.#clearTimer("autosave");
    this.#clearTimer("hold");
    this.#clearLeaseTimer();
    this.#destroyReplica();
    this.#lockHeld = false;
    this.#lockNeedsRecovery = false;
    this.#viewOnlyReason = null;
    this.#leader = null;
    this.#sourceBytes = null;
    this.#journalActive = false;
    this.#deps.journal?.close();
  }

  #setViewOnly(reason: ViewOnlyReason): void {
    if (this.#viewOnlyReason === reason || this.#viewOnlyReason === "externalChange") return;
    this.#viewOnlyReason = reason;
    this.#emit("viewOnly", { reason });
  }

  #markJournalBroken(): void {
    if (this.#journalBroken) return;
    this.#journalBroken = true;
    this.#log("error", "journal broken: write failed");
    this.#emit("journalBroken", { kind: "writeFailed" });
    this.#setViewOnly("journalBroken");
    this.#enqueueTask(() => this.#runAutosave());
  }

  async #openSource(bytes: Uint8Array, info: CheckFileInfo): Promise<void> {
    const open = this.#deps.openReplica ?? openServerReplica;
    const replica = await open(this.#format!, bytes, { clientId: randomInt(1, 2000000000) });
    this.#destroyReplica();
    this.#attachReplica(replica);
    this.#sourceBytes = bytes;
    this.#baselineGeneration += 1;
    this.#openedClientId = replica.clientId;
    this.#openedInitialState = replica.encodeStateAsUpdate();
    this.#savedVersion = 0;
    this.#firstDirtyAt = null;
    this.#itemVersion = info.Version ?? null;
    this.#lastModifiedTime = info.LastModifiedTime ?? null;
    this.#fileName = info.BaseFileName;
    this.#fileSize = info.Size;
  }

  /** Moves the session to the version another application wrote, once no edit is left to keep. */
  async #openChangedFile(accessToken: string, info: CheckFileInfo): Promise<void> {
    await this.#openSource(await this.#host.readFile({ wopiSrc: this.wopiSrc, accessToken }), info);
    if (this.#journalActive) this.#deps.journal?.delete();
    this.#journalActive = false;
    this.#unconfirmedBytes = null;
    this.#unsavedLeavers.clear();
    this.#viewOnlyReason = this.#lockNeedsRecovery ? "lockLost" : null;
    if (this.#users.size > 0) this.#emit("rejoinRequired", { reason: "sourceChanged" });
  }

  async #refreshSourceUnderLock(accessToken: string): Promise<void> {
    this.#checkingSource = true;
    try {
      const info = await this.#host.checkFileInfo({ wopiSrc: this.wopiSrc, accessToken });
      this.#requireLock();
      const identified = (info.Version && this.#itemVersion) || (info.LastModifiedTime && this.#lastModifiedTime);
      if (identified && (info.Version ?? null) === this.#itemVersion && (info.LastModifiedTime ?? null) === this.#lastModifiedTime) return;
      if (this.dirty || this.#journalActive) {
        this.#setViewOnly("externalChange");
        return;
      }
      const bytes = await this.#host.readFile({ wopiSrc: this.wopiSrc, accessToken });
      this.#requireLock();
      await this.#openSource(bytes, info);
      this.#requireLock();
      if (this.#users.size > 0) this.#emit("rejoinRequired", { reason: "sourceChanged" });
    } finally {
      this.#checkingSource = false;
    }
  }

  async #rebuildJournal(existing: JournalData): Promise<ServerReplica> {
    const open = this.#deps.openReplica ?? openServerReplica;
    const replica = await open(this.#format!, existing.source!, { clientId: existing.clientId ?? randomInt(1, 2000000000) });
    let accepted = 0;
    let rejected = 0;
    try {
      for (const update of [...(existing.initialState ? [existing.initialState] : []), ...existing.updates]) {
        const result = replica.applyUpdate(update);
        if (result.accepted) accepted += 1;
        else rejected += 1;
      }
      this.#replayStats = { accepted, rejected };
      if (rejected > 0) throw new SessionError("journalRecovery", "journal replay update rejected");
      return replica;
    } catch (err) {
      replica.destroy();
      throw err;
    }
  }

  #copyDetails(name: string, url: string): FileSessionEvents["conflict"] {
    const details: FileSessionEvents["conflict"] = { name, copyName: name };
    try {
      const parsed = new URL(url);
      if (url.includes("?") || parsed.hash || parsed.username || parsed.password || !["https:", "http:"].includes(parsed.protocol)) return details;
      const decoded = decodeURIComponent(url);
      if (this.#history.some((user) => user.accessToken && decoded.includes(user.accessToken))) return details;
      details.url = url;
      details.copyUrl = url;
    } catch {}
    return details;
  }

  async #activateJournal(currentVersion: string | null, accessToken: string): Promise<void> {
    const journal = this.#deps.journal;
    if (!journal || !this.#replica || !this.#format) return;
    let existing = journal.read();
    if (existing !== null && (existing.source === null || existing.fileKey !== this.fileKey)) {
      this.#markJournalBroken();
      throw new SessionError("journalRecovery", "journal source is unavailable");
    }
    if (existing !== null) {
      const known = currentVersion !== null && (existing.itemVersion === currentVersion || existing.writtenVersions.includes(currentVersion));
      if (!known) {
        this.#log("warn", "journal host version changed, recovering a conflict copy");
        const recovered = await this.#rebuildJournal(existing);
        try {
          const bytes = (await recovered.save()).bytes;
          const result = await this.#host.putRelativeFile({
            wopiSrc: this.wopiSrc, accessToken, body: bytes,
            suggestedTarget: conflictTargetName(this.#fileName, this.#now()),
            lock: this.lockId,
          });
          journal.delete();
          this.#setViewOnly("externalChange");
          this.#emit("conflict", this.#copyDetails(result.name, result.url));
          this.#log("warn", "journal recovered as a conflict copy", { name: result.name });
          return;
        } catch (err) {
          if (!(err instanceof WopiHostError) || (err.kind !== "notFound" && err.kind !== "notImplemented")) throw err;
          this.#log("error", "host takes no conflict copy, unsaved edits kept on this server", { path: journal.setAside(this.#now()) });
          existing = null;
        } finally {
          recovered.destroy();
        }
      }
    }
    if (existing !== null) {
      const recovered = await this.#rebuildJournal(existing);
      this.#destroyReplica();
      this.#attachReplica(recovered);
      this.#sourceBytes = existing.source;
      this.#baselineGeneration += 1;
      this.#savedVersion = 0;
      if (existing.updates.length > 0) {
        this.#firstDirtyAt = this.#now();
        this.#lastUpdateAt = this.#now();
        this.#log("info", "journal replayed", { updates: existing.updates.length });
      }
      journal.begin(existing.source!, existing.itemVersion, existing.clientId, existing.initialState);
      this.#journalActive = true;
      if (this.#users.size > 0) this.#emit("rejoinRequired", { reason: "sourceChanged" });
      return;
    }
    try {
      if (this.#sourceBytes) journal.begin(this.#sourceBytes, currentVersion, this.#openedClientId, this.#openedInitialState);
      this.#journalActive = true;
    } catch (err) {
      this.#markJournalBroken();
      throw err;
    }
  }

  async #attemptLock(accessToken: string): Promise<void> {
    const requestedAt = this.#now();
    try {
      await this.#host.lock({ wopiSrc: this.wopiSrc, accessToken, lock: this.lockId });
      this.#renewLock(requestedAt);
      this.#scheduleRefresh();
      return;
    } catch (err) {
      if (!(err instanceof WopiHostError) || (err.kind !== "lockMismatch" && err.kind !== "conflict")) throw err;
      if (this.#lockNeedsRecovery) {
        this.#scheduleRefresh();
        return;
      }
      let current = err.currentLock ?? null;
      if (current === null) {
        try {
          current = (await this.#host.getLock({ wopiSrc: this.wopiSrc, accessToken })).lock;
        } catch (lockErr) {
          if (lockErr instanceof WopiHostError && lockErr.kind === "unauthorized") throw lockErr;
        }
      }
      if (current && this.#isStaleOwnLock(current)) {
        try {
          const relockRequestedAt = this.#now();
          await this.#host.unlockAndRelock({ wopiSrc: this.wopiSrc, accessToken, lock: this.lockId, oldLock: current });
          this.#renewLock(relockRequestedAt);
          this.#scheduleRefresh();
          return;
        } catch (relockErr) {
          if (!(relockErr instanceof WopiHostError) || (relockErr.kind !== "lockMismatch" && relockErr.kind !== "conflict")) throw relockErr;
        }
      }
      this.#log("warn", "file is locked elsewhere, opening view only");
      this.#setViewOnly("lockedElsewhere");
    }
  }

  #clearTimer(which: "refresh" | "autosave" | "hold"): void {
    if (which === "refresh" && this.#refreshTimer !== null) {
      this.#scheduler.clearTimeout(this.#refreshTimer);
      this.#refreshTimer = null;
    }
    if (which === "autosave" && this.#autosaveTimer !== null) {
      this.#scheduler.clearTimeout(this.#autosaveTimer);
      this.#autosaveTimer = null;
    }
    if (which === "hold" && this.#holdTimer !== null) {
      this.#scheduler.clearTimeout(this.#holdTimer);
      this.#holdTimer = null;
    }
  }

  #clearReconnectTimer(id: string): void {
    for (const timer of this.#reconnectTimers.get(id) ?? []) this.#scheduler.clearTimeout(timer);
    this.#reconnectTimers.delete(id);
  }

  #clearUserTimers(id: string): void {
    const handles = this.#userTimers.get(id);
    if (handles) for (const handle of handles) this.#scheduler.clearTimeout(handle);
    this.#userTimers.delete(id);
    this.#clearAccessTimer(id);
  }

  #clearAccessTimer(id: string): void {
    const timer = this.#accessTimers.get(id);
    if (timer !== undefined) this.#scheduler.clearTimeout(timer);
    this.#accessTimers.delete(id);
  }

  #clearAllTimers(): void {
    this.#clearTimer("refresh");
    this.#clearTimer("autosave");
    this.#clearTimer("hold");
    this.#clearLeaseTimer();
    if (this.#sweepTimer !== null) {
      this.#scheduler.clearInterval(this.#sweepTimer);
      this.#sweepTimer = null;
    }
    for (const id of [...this.#reconnectTimers.keys()]) this.#clearReconnectTimer(id);
    for (const id of [...this.#userTimers.keys(), ...this.#accessTimers.keys()]) this.#clearUserTimers(id);
  }

  #setTimerAt(target: number, fn: () => void, handles: Array<ReturnType<typeof setTimeout>>): void {
    const delay = Math.max(0, target - this.#now());
    const step = Math.min(delay, MAX_TIMER_MS);
    const handle = this.#scheduler.setTimeout(() => {
      if (this.#now() < target) {
        this.#setTimerAt(target, fn, handles);
        return;
      }
      fn();
    }, step);
    handles.push(handle);
  }

  #scheduleUserTimers(user: UserSession): void {
    const expiresAt = user.expiresAt;
    if (expiresAt === null) return;
    const handles: Array<ReturnType<typeof setTimeout>> = [];
    this.#userTimers.set(user.id, handles);
    const saveBeforeExpiry = () => {
      this.#enqueueTask(() => {
        if (this.#deps.autosave === false || this.#state !== "open" || !this.dirty || this.viewOnly || !user.connected || !user.isEditor || !this.#canUseSaveCredentials()) return;
        if (this.#connectedEditors().some((editor) => editor.expiresAt === null || editor.expiresAt > expiresAt)) return;
        return this.#saveInternal({ tokenUser: user, isAutosave: true, isExitSave: false, by: user.id });
      });
    };
    this.#setTimerAt(expiresAt - TOKEN_EXPIRY_WARNING_MS, () => {
      if (this.#users.has(user.id)) {
        this.#emit("tokenExpiring", { userId: user.id, hostUserId: user.userId, expiresAt: user.expiresAt });
        saveBeforeExpiry();
      }
    }, handles);
    this.#setTimerAt(expiresAt - 2 * 60 * 1000 + 1, () => {
      this.#enqueueTask(async () => {
        if (this.#users.has(user.id)) await this.#refreshLeader();
      });
    }, handles);
    const saveAt = expiresAt - TOKEN_EXPIRY_SAVE_MS;
    if (saveAt > this.#now()) this.#setTimerAt(saveAt, saveBeforeExpiry, handles);
    this.#setTimerAt(expiresAt, () => {
      if (!this.#users.has(user.id) || this.#state !== "open") return;
      this.#clearReconnectTimer(user.id);
      this.#emit("userInvalidated", { userId: user.id });
      this.#enqueueTask(async () => {
        if (!this.#users.has(user.id) || this.#state !== "open") return;
        user.canWrite = false;
        await this.#refreshLeader();
        await this.#maybeCloseAfterDeparture([user]);
      });
    }, handles);
  }

  /** Plans the next check; an earlier one stays. */
  #scheduleAccessCheck(user: UserSession, delay = ACCESS_CHECK_MS - randomInt(ACCESS_CHECK_JITTER_MS)): void {
    const at = this.#now() + delay;
    if (this.#accessTimers.has(user.id) && user.accessCheckAt <= at) return;
    this.#clearAccessTimer(user.id);
    user.accessCheckAt = at;
    this.#accessTimers.set(user.id, this.#scheduler.setTimeout(() => {
      this.#accessTimers.delete(user.id);
      void this.#checkAccess(user);
    }, delay));
  }

  /** Brings the next check forward after a reconnect, spread over a minute. */
  #checkAccessSoon(user: UserSession): void {
    const at = Math.max(this.#now(), user.accessCheckedAt + ACCESS_RECONNECT_GAP_MS) + randomInt(ACCESS_RECONNECT_SPREAD_MS);
    this.#scheduleAccessCheck(user, at - this.#now());
  }

  #isPresent(user: UserSession): boolean {
    return this.#state === "open" && this.#users.has(user.id) && user.connected && user.isTokenValidAt(this.#now());
  }

  /** Asks the host with the user's own token whether they may still open and edit the file. A user whose save was refused and another's accepted stays only as a viewer, or while the host does not answer. */
  async #checkAccess(user: UserSession, saveRefused = false): Promise<void> {
    if (!this.#isPresent(user)) return;
    const check = ++user.accessChecks;
    user.accessCheckedAt = this.#now();
    let next: number | undefined;
    let writable: boolean | null = null;
    let refused = false;
    try {
      writable = mayWrite(await this.#host.checkFileInfo({ wopiSrc: this.wopiSrc, accessToken: user.accessToken }));
    } catch (err) {
      refused = refusesUser(err);
    }
    if (check !== user.accessChecks) return;
    if (refused) {
      user.accessRefusedSince ??= this.#now();
      user.accessRefusals += 1;
      next = ACCESS_RECHECK_MS;
    } else {
      user.accessRefusedSince = null;
      user.accessRefusals = 0;
    }
    const applyUnlessNewer = (apply: () => void | Promise<void>) =>
      this.#enqueueTask(() => check === user.accessChecks && this.#isPresent(user) ? apply() : undefined);
    if (saveRefused && (refused || writable)) {
      applyUnlessNewer(() => this.#markTokenDead(user));
    } else if (user.accessRefusedSince !== null && user.accessRefusals >= ACCESS_REFUSALS && this.#now() - user.accessRefusedSince >= ACCESS_REFUSED_MS) {
      applyUnlessNewer(() => this.#leaveInternal(user.id));
    } else {
      if (writable !== null) applyUnlessNewer(() => this.#setHostAccess(user, writable));
      if (this.#isPresent(user)) this.#scheduleAccessCheck(user, next);
    }
  }

  async #setHostAccess(user: UserSession, writable: boolean): Promise<void> {
    if (!user.isEditor || user.canWrite === writable) return;
    user.canWrite = writable;
    user.writePaused = !writable;
    user.refusal = writable ? 0 : ++this.#refusals;
    this.#emit("writable", {});
    const resumed = writable && this.#holdPending;
    if (resumed) this.#endHold();
    await this.#refreshLeader();
    if (resumed && this.dirty) this.#scheduleAutosave();
    if (!writable) await this.#maybeCloseAfterDeparture(this.#lastSaver ? [this.#lastSaver] : []);
  }

  /** The host accepted another writer: a refused user who may still read becomes a viewer; without an answer nothing changes; otherwise they are out. */
  #endRefused(refused: UserSession[]): void {
    for (const user of refused) if (!this.#isPausedReader(user)) void this.#checkAccess(user, true);
  }

  #syncLeader(): UserSession | null {
    const previous = this.#leader;
    const next = electLeader([...this.#users.values()], this.#now());
    this.#leader = next;
    if (previous?.id !== next?.id) {
      this.#emit("leaderChanged", { leaderId: next?.id ?? null, previousLeaderId: previous?.id ?? null });
    }
    return next;
  }

  async #refreshLeader(suppressRefresh = false): Promise<UserSession | null> {
    const previous = this.#leader;
    const next = this.#syncLeader();
    if (previous?.id !== next?.id) {
      if (this.dirty) this.#scheduleAutosave();
      if (next && (this.#lockHeld || this.#lockNeedsRecovery) && !suppressRefresh) {
        await this.#refreshLockNow();
        this.#scheduleRefresh();
      }
    }
    return next;
  }

  #clearLeaseTimer(): void {
    if (this.#leaseTimer !== null) this.#scheduler.clearTimeout(this.#leaseTimer);
    this.#leaseTimer = null;
    this.#lockDeadline = null;
  }

  #renewLock(requestedAt: number): void {
    this.#clearLeaseTimer();
    const deadline = requestedAt + LOCK_LEASE_MS;
    this.#lockHeld = true;
    this.#lastLockRefreshAt = requestedAt;
    this.#lockDeadline = deadline;
    this.#refreshFailures = 0;
    this.#checkLockLease();
    if (!this.#lockHeld) return;
    this.#leaseTimer = this.#scheduler.setTimeout(() => {
      this.#leaseTimer = null;
      this.#checkLockLease();
      this.#scheduleRefresh();
    }, Math.max(0, deadline - this.#now()));
  }

  #checkLockLease(): void {
    if (this.#lockHeld && this.#lockDeadline !== null && this.#now() >= this.#lockDeadline) this.#loseLock();
  }

  #requireLock(): void {
    this.#checkLockLease();
    if (!this.#lockHeld) throw new SessionError("lockLost", "file session lock is lost");
  }

  #isStaleOwnLock(lock: string): boolean {
    if (lock === this.lockId) return true;
    if (!lock.startsWith(OUR_LOCK_PREFIX)) return false;
    const owner = lock.slice(OUR_LOCK_PREFIX.length, lock.lastIndexOf(":"));
    return owner === this.#deps.instanceId && !(this.#deps.isLiveLock?.(lock) ?? false);
  }

  #loseLock(): void {
    if (this.#lockHeld) this.#refreshFailures = 0;
    this.#lockHeld = false;
    this.#lockNeedsRecovery = true;
    this.#clearLeaseTimer();
    if (this.#viewOnlyReason === null || this.#viewOnlyReason === "lockLost" || this.#viewOnlyReason === "lockedElsewhere") {
      this.#setViewOnly("lockLost");
    }
  }

  #scheduleRefresh(): void {
    this.#clearTimer("refresh");
    if (this.#holdPending) return;
    if ((!this.#lockHeld && !this.#lockNeedsRecovery) || this.#state !== "open") return;
    const backoff = Math.min(1000 * 2 ** Math.min(Math.max(this.#refreshFailures - 1, 0), 6), 60000);
    let delay = this.#refreshFailures > 0 || !this.#lockHeld ? backoff : LOCK_REFRESH_MS;
    if (this.#lockDeadline !== null) delay = Math.min(delay, Math.max(0, this.#lockDeadline - this.#now()));
    this.#refreshTimer = this.#scheduler.setTimeout(() => {
      this.#refreshTimer = null;
      this.#enqueueTask(async () => {
        if (this.#state !== "open") return;
        await this.#refreshLockNow();
        this.#scheduleRefresh();
      });
    }, delay);
  }

  async #refreshLockNow(): Promise<void> {
    this.#checkLockLease();
    if (!this.#lockHeld && !this.#lockNeedsRecovery) return;
    const tried = new Set<string>();
    const refused: UserSession[] = [];
    let tokenUser: UserSession | null = this.#leader && this.#leader.isTokenValidAt(this.#now()) ? this.#leader : this.#pickToken([]);
    while (tokenUser) {
      const refreshing = this.#lockHeld && !this.#lockNeedsRecovery;
      const deadline = this.#lockDeadline;
      const requestedAt = this.#now();
      try {
        if (refreshing) {
          await this.#host.refreshLock({ wopiSrc: this.wopiSrc, accessToken: tokenUser.accessToken, lock: this.lockId });
          if (!this.#lockHeld || (deadline !== null && this.#now() >= deadline)) {
            this.#loseLock();
            this.#refreshFailures += 1;
            return;
          }
        } else {
          await this.#host.lock({ wopiSrc: this.wopiSrc, accessToken: tokenUser.accessToken, lock: this.lockId });
        }
        this.#renewLock(requestedAt);
        if (!refreshing) {
          await this.#refreshSourceUnderLock(tokenUser.accessToken);
          this.#lockNeedsRecovery = false;
          if (this.#viewOnlyReason === "lockLost") {
            this.#viewOnlyReason = null;
            this.#emit("writable", {});
          }
          if (this.dirty) this.#scheduleAutosave();
        }
        return;
      } catch (err) {
        const kind = err instanceof WopiHostError ? err.kind : "unknown";
        this.#log("warn", `refresh lock failed (${kind})`);
        if (kind === "lockMismatch" || kind === "conflict") this.#loseLock();
        if (!refusesUser(err)) {
          this.#refreshFailures += 1;
          this.#checkLockLease();
          return;
        }
        this.#refuse(tokenUser, err, tried, refused);
        tokenUser = tried.size < MAX_USERS_PER_TRY ? this.#nextToken(tried, refused) : null;
      }
    }
    this.#refreshFailures += 1;
  }

  #canUseSaveCredentials(): boolean {
    return this.#viewOnlyReason !== "lockedElsewhere" || this.#lockNeedsRecovery;
  }

  /** With no editor connected, a try starts with the preferred users or the one who joined first (`inOrder`), then goes on with those whose access has not failed lately. While one is connected, those who left count only with `leavers`. */
  #pickToken(preferred: UserSession[], excluded?: Set<string>, inOrder = !excluded, leavers = false): UserSession | null {
    if (!this.#canUseSaveCredentials()) return null;
    const now = this.#now();
    const seen = new Set<string>();
    const candidates: UserSession[] = [];
    const connected = [...this.#users.values()].filter((user) => user.connected);
    const editing = this.#connectedEditors().length > 0;
    const joined = this.#history.filter((user) => connected.includes(user) || ((leavers || !editing) && this.#unsavedLeavers.has(user)));
    for (const user of [...preferred, ...(editing ? connected : []), ...joined]) {
      if (seen.has(user.id)) continue;
      seen.add(user.id);
      candidates.push(user);
    }
    const usable = candidates.filter((user) => user.isEditor && user.accessToken && user.isTokenValidAt(now) && !excluded?.has(user.accessToken));
    if (inOrder && !editing) return usable[0] ?? null;
    return usable.reduce<UserSession | null>((best, user) => (best && best.refusal <= user.refusal ? best : user), null);
  }

  /** Gives this access, with every handle that uses it, the last turn in the next try. */
  #putLast(user: UserSession): void {
    this.#refusals += 1;
    for (const candidate of this.#history) if (candidate.accessToken === user.accessToken) candidate.refusal = this.#refusals;
  }

  /** The next access in the same try. While an editor is connected, that of one who left is the last resort after a 401, and never used after another refusal. */
  #nextToken(tried: Set<string>, refused: UserSession[]): UserSession | null {
    return this.#pickToken([], tried) ?? (refused.length === 0 ? this.#pickToken([], tried, false, true) : null);
  }

  /** Skips every handle with this user's token. A 401 ends them, unless they are there and may only read for now; the others are out only if the host takes the save from another writer. */
  #refuse(user: UserSession, err: WopiHostError, tried: Set<string>, refused: UserSession[]): void {
    this.#putLast(user);
    if (err.kind === "unauthorized" && !this.#isPausedReader(user)) return this.#markTokenDead(user);
    tried.add(user.accessToken);
    refused.push(user);
  }

  /** The next writer who may still write to the file, so that a refused save is not uploaded once per writer. One who may only read for now is not asked about: the host decides on the upload. */
  async #nextWriter(tried: Set<string>, refused: UserSession[], until = Infinity): Promise<UserSession | null> {
    while (tried.size < MAX_USERS_PER_TRY && this.#now() < until) {
      const user = this.#nextToken(tried, refused);
      if (!user || user.writePaused) return user;
      try {
        if (mayWrite(await this.#host.checkFileInfo({ wopiSrc: this.wopiSrc, accessToken: user.accessToken }))) return this.#now() < until ? user : null;
        tried.add(user.accessToken);
        this.#putLast(user);
      } catch (err) {
        if (!refusesUser(err)) return this.#now() < until ? user : null;
        this.#refuse(user, err, tried, refused);
      }
    }
    return null;
  }

  #markLeft(user: UserSession): void {
    user.connected = false;
    if (this.dirty && user.isEditor) this.#unsavedLeavers.add(user);
  }

  /** One who may only read for now: a refused upload with their access does not end their session. */
  #isPausedReader(user: UserSession): boolean {
    return user.connected && user.writePaused;
  }

  #isConnectedEditor(user: UserSession): boolean {
    return user.connected && user.canWrite && this.#canUseSaveCredentials() && user.isTokenValidAt(this.#now());
  }

  #connectedEditors(): UserSession[] {
    return [...this.#users.values()].filter((user) => this.#isConnectedEditor(user));
  }

  /** Whether an editor is there. One who may only read for now counts while edits are not saved, and afterwards when no other access could finish the work. */
  #hasEditor(departing: UserSession[]): boolean {
    if (this.#connectedEditors().length > 0) return true;
    const now = this.#now();
    return [...this.#users.values()].some((user) => user.connected && user.writePaused && user.isTokenValidAt(now))
      && (this.dirty || ![...departing, ...this.#unsavedLeavers].some((user) => user.canWrite && user.isTokenValidAt(now)));
  }

  #markTokenDead(user: UserSession): void {
    const now = this.#now();
    const affected = this.#history.filter((candidate) => candidate.accessToken === user.accessToken);
    for (const candidate of affected) {
      if (candidate.expiresAt === null || candidate.expiresAt > now) candidate.expiresAt = now;
      candidate.canWrite = false;
      candidate.writePaused = false;
      this.#clearUserTimers(candidate.id);
      this.#clearReconnectTimer(candidate.id);
    }
    this.#syncLeader();
    for (const candidate of affected) this.#emit("userInvalidated", { userId: candidate.id, reason: "unauthorized" });
    this.#enqueueTask(async () => {
      for (const candidate of affected) await this.#disconnectInternal(candidate.id, candidate.connectionGeneration);
      await this.#maybeCloseAfterDeparture(affected);
    });
  }

  /** Whether one user's token is still valid on the session clock. */
  isUserTokenValid(userId: string): boolean {
    const user = this.#users.get(userId);
    return user ? user.isTokenValidAt(this.#now()) : false;
  }

  /** Applies one update from a connected writer. Follow-ups are replica authored updates, in order. */
  applyUpdate(userId: string, update: Uint8Array): { accepted: true; followUps: Uint8Array[] } | { accepted: false; reason: string; followUps?: Uint8Array[] } {
    const user = this.#users.get(userId);
    if (!user) throw new SessionError("unknownUser", "unknown user");
    if (this.#state !== "open" || !this.#replica) return { accepted: false, reason: "session is not open" };
    if (!user.connected) return { accepted: false, reason: "user is not connected" };
    this.#checkLockLease();
    if (this.#checkingSource || !this.#lockHeld || !user.canWrite || this.#viewOnlyReason !== null) return { accepted: false, reason: "user is read only" };
    if (!user.isTokenValidAt(this.#now())) return { accepted: false, reason: "token expired" };
    const before = this.#replica.version;
    this.#applyingUpdate = true;
    let result: ReturnType<ServerReplica["applyUpdate"]>;
    try {
      result = this.#replica.applyUpdate(update);
    } finally {
      this.#applyingUpdate = false;
    }
    const followUps = result.followUps ?? [];
    if (!result.accepted && followUps.length === 0) return result;
    if (result.accepted) user.lastSeen = this.#now();
    if (this.#replica.version !== before || followUps.length > 0) {
      if (this.#firstDirtyAt === null) this.#firstDirtyAt = this.#now();
      this.#lastUpdateAt = this.#now();
      try {
        if (this.#journalActive) {
          if (result.accepted) this.#deps.journal?.appendUpdate(update);
          for (const followUp of followUps) this.#deps.journal?.appendUpdate(followUp);
        }
      } catch {
        this.#markJournalBroken();
      }
      this.#scheduleAutosave();
    }
    return result.accepted ? { accepted: true, followUps } : result;
  }

  #scheduleAutosave(): void {
    this.#clearTimer("autosave");
    if (this.#deps.autosave === false || !this.dirty || this.#state !== "open") return;
    const first = this.#firstDirtyAt ?? this.#lastUpdateAt;
    const target = Math.min(this.#lastUpdateAt + AUTOSAVE_DEBOUNCE_MS, first + AUTOSAVE_MAX_MS);
    const delay = Math.max(0, target - this.#now());
    this.#autosaveTimer = this.#scheduler.setTimeout(() => {
      this.#enqueueTask(() => this.#runAutosave());
    }, delay);
  }

  /** While edits wait with no editor connected, the first access is tried every 30 seconds, however long the others took. */
  #scheduleAutosaveRetry(): void {
    this.#clearTimer("autosave");
    if (this.#deps.autosave === false || !this.dirty || this.#state !== "open") return;
    let delay = AUTOSAVE_DEBOUNCE_MS;
    if (this.#holdPending) {
      const now = this.#now();
      if (this.#firstFailedAt !== null) delay = Math.max(0, Math.min(this.#firstFailedAt + AUTOSAVE_DEBOUNCE_MS, this.#othersAt) - now);
      this.#firstFailedAt = null;
      if (now + delay >= this.#holdUntil) return;
    }
    this.#autosaveTimer = this.#scheduler.setTimeout(() => {
      this.#enqueueTask(() => this.#runAutosave());
    }, delay);
  }

  async #runAutosave(): Promise<void> {
    if (this.#state !== "open" || !this.dirty) return;
    if (this.#holdPending && this.#lockNeedsRecovery) {
      await this.#refreshLockNow();
      if (this.#lockNeedsRecovery && this.#viewOnlyReason !== "externalChange") {
        this.#scheduleAutosaveRetry();
        return;
      }
    }
    const versionBefore = this.#replica?.version ?? 0;
    const tokenUser = this.#leader ?? (await this.#refreshLeader()) ?? this.#pickToken([]);
    if (!tokenUser) {
      this.#scheduleAutosaveRetry();
      return;
    }
    const result = await this.#saveInternal({ tokenUser, isAutosave: true, isExitSave: false, by: tokenUser.id });
    if (this.dirty && this.#state === "open") {
      if (result.saved && (this.#replica?.version ?? 0) !== versionBefore) this.#scheduleAutosave();
      else if (result.saved) this.#scheduleAutosaveRetry();
      else this.#scheduleAutosaveRetry();
    }
  }

  /** Starts a new socket connection. */
  connect(userId: string): number {
    const user = this.#users.get(userId);
    if (!user) throw new SessionError("unknownUser", "unknown user");
    const generation = ++user.connectionGeneration;
    this.heartbeat(userId, generation);
    if (generation > 1) this.#checkAccessSoon(user);
    return generation;
  }

  /** Marks the current connection as alive. */
  heartbeat(userId: string, generation = this.#users.get(userId)?.connectionGeneration): void {
    const user = this.#users.get(userId);
    if (!user) throw new SessionError("unknownUser", "unknown user");
    if (user.connectionGeneration !== generation) return;
    this.#clearReconnectTimer(userId);
    user.lastSeen = this.#now();
    if (user.connected) return;
    user.connected = true;
    this.#unsavedLeavers.delete(user);
    this.#checkAccessSoon(user);
    this.#enqueueTask(async () => {
      if (this.#state !== "open" || !this.#users.has(user.id) || !user.connected) return;
      if (this.#holdPending && this.#hasEditor([])) {
        this.#endHold();
      }
      await this.#refreshLeader();
      if (this.dirty) this.#scheduleAutosave();
    });
  }

  disconnect(userId: string, generation = this.#users.get(userId)?.connectionGeneration): Promise<void> {
    const user = this.#users.get(userId);
    if (!user || user.connectionGeneration !== generation || !user.connected || this.#reconnectTimers.has(userId)) return Promise.resolve();
    const grace = this.#deps.reconnectGraceMs ?? DEFAULT_RECONNECT_GRACE_MS;
    if (!user.isTokenValidAt(this.#now()) || grace === 0) {
      return this.#enqueue(() => this.#disconnectInternal(userId, generation));
    }
    const handles: Array<ReturnType<typeof setTimeout>> = [];
    this.#reconnectTimers.set(userId, handles);
    this.#setTimerAt(this.#now() + grace, () => {
      this.#enqueueTask(async () => {
        if (this.#reconnectTimers.get(userId) !== handles) return;
        this.#clearReconnectTimer(userId);
        await this.#disconnectInternal(userId, generation);
      });
    }, handles);
    return Promise.resolve();
  }

  async #disconnectInternal(userId: string, generation: number | undefined): Promise<void> {
    const user = this.#users.get(userId);
    if (!user || user.connectionGeneration !== generation) return;
    if (!user.connected) return;
    this.#markLeft(user);
    await this.#refreshLeader();
    await this.#maybeCloseAfterDeparture([user]);
  }

  /**
   * Removes a user and runs the departure policy. An editor who downloaded all the edits that a
   * changed file cannot take releases the session, so that the file can be opened again.
   */
  leave(userId: string, options: { downloaded?: CopyState | null } = {}): Promise<void> {
    return this.#enqueue(() => this.#leaveInternal(userId, options.downloaded));
  }

  async #leaveInternal(userId: string, downloaded?: CopyState | null): Promise<void> {
    const user = this.#users.get(userId);
    if (!user) throw new SessionError("unknownUser", "unknown user");
    if (downloaded && user.canWrite && this.#viewOnlyReason === "externalChange" && this.#replica?.isContainedIn(downloaded)) {
      this.#savedVersion = Math.max(this.#savedVersion, this.#replica.version);
      this.#firstDirtyAt = null;
      this.#unsavedLeavers.clear();
    }
    const leaderBefore = this.#leader;
    this.#users.delete(userId);
    this.#clearReconnectTimer(userId);
    this.#clearUserTimers(userId);
    this.#markLeft(user);
    this.#emit("userInvalidated", { userId });
    await this.#refreshLeader();
    const departing = leaderBefore && leaderBefore.id !== userId ? [leaderBefore, user] : [user];
    await this.#maybeCloseAfterDeparture(departing);
  }

  async #sweepInternal(): Promise<void> {
    if (this.#state !== "open") return;
    const now = this.#now();
    const stale = [...this.#users.values()].filter((user) => user.connected && !this.#reconnectTimers.has(user.id) && now - user.lastSeen >= HEARTBEAT_TIMEOUT_MS);
    for (const user of stale) {
      this.#markLeft(user);
      this.#log("info", "user disconnected after heartbeat timeout", { userId: user.id });
    }
    if (stale.length > 0) {
      await this.#refreshLeader();
      await this.#maybeCloseAfterDeparture(stale);
    }
  }

  /** Saves now, crediting the requesting user when their token can write. */
  requestSave(userId: string): Promise<SaveResult> {
    return this.#enqueue(() => this.#requestSaveInternal(userId));
  }

  async #requestSaveInternal(userId: string): Promise<SaveResult> {
    const user = this.#users.get(userId);
    if (!user) throw new SessionError("unknownUser", "unknown user");
    if (this.#state !== "open") throw new SessionError("closed", "file session is not open");
    if (!this.dirty) return { saved: false, itemVersion: this.#itemVersion, by: null };
    const tokenUser = user.canWrite && user.isTokenValidAt(this.#now()) ? user : this.#leader ?? this.#pickToken([]);
    return this.#saveInternal({ tokenUser, isAutosave: false, isExitSave: false, by: tokenUser?.id ?? null });
  }

  /**
   * Applies row, column and sheet edits outside the shared replica, then has every user rejoin on
   * the edited workbook. Refused while another editor cannot send its pending input in time.
   */
  applyStructure(userId: string, baselineGeneration: number, ops: StructureOp[]): Promise<void> {
    return this.#enqueue(async () => {
      const user = this.#users.get(userId);
      if (!user) throw new SessionError("unknownUser", "unknown user");
      if (this.#state !== "open" || !this.#replica) throw new SessionError("closed", "file session is not open");
      if (this.#format !== "xlsx") throw new SessionError("unsupportedFormat", "not a workbook");
      if (!user.canWrite || this.viewOnly) throw new SessionError("notAllowed", "read only");
      if (baselineGeneration !== this.#baselineGeneration) throw new SessionError("stale", "the workbook was reopened");
      this.#structureAttempt += 1;
      this.#emit("structurePending", { by: userId, ops, attempt: this.#structureAttempt });
      let applied = false;
      try {
        await this.#waitForEditors(userId);
        this.#checkingSource = true;
        if (this.dirty) await this.#saveInternal({ tokenUser: user, isAutosave: false, isExitSave: false, by: user.id });
        else if (await this.#changedOnHost(user)) {
          await this.#openChangedFile(user.accessToken, await this.#host.checkFileInfo({ wopiSrc: this.wopiSrc, accessToken: user.accessToken }));
          await this.#activateJournal(this.#itemVersion, user.accessToken);
          throw new SessionError("stale", "the file changed on the host");
        }
        if (this.dirty || this.viewOnly) throw new SessionError("saveFailed", "could not save before the edit");
        let edited: Uint8Array;
        try {
          edited = applyXlsxStructure((await this.#replica.save()).bytes, ops);
        } catch (err) {
          throw new SessionError("editRefused", err instanceof Error ? err.message : "edit refused");
        }
        const open = this.#deps.openReplica ?? openServerReplica;
        const replica = await open(this.#format, edited, { clientId: randomInt(1, 2000000000) });
        this.#destroyReplica();
        this.#attachReplica(replica);
        this.#sourceBytes = edited;
        this.#baselineGeneration += 1;
        this.#openedClientId = replica.clientId;
        this.#openedInitialState = replica.encodeStateAsUpdate();
        this.#savedVersion = -1;
        this.#firstDirtyAt = this.#now();
        this.#lastUpdateAt = this.#now();
        applied = true;
        if (this.#journalActive) {
          this.#journalActive = false;
          this.#deps.journal?.delete();
          await this.#activateJournal(this.#itemVersion, user.accessToken);
        }
      } finally {
        this.#checkingSource = false;
        this.#emit(applied ? "rejoinRequired" : "structureEnded", applied ? { reason: "structure" } : {});
      }
      await this.#saveInternal({ tokenUser: user, isAutosave: false, isExitSave: false, by: user.id });
      if (this.dirty) this.#scheduleAutosave();
    });
  }

  /** A user has sent all input before structural edit `attempt` and takes no more. */
  structureReady(userId: string, attempt: number): void {
    if (attempt !== this.#structureAttempt) return;
    const wait = this.#structureWait;
    if (wait?.missing.delete(userId) && wait.missing.size === 0) wait.done();
  }

  /** Waits for the editors with an open socket. A page still loading has nothing to send yet. */
  async #waitForEditors(requester: string): Promise<void> {
    const missing = new Set(this.#connectedEditors()
      .filter((user) => user.id !== requester && user.connectionGeneration > 0 && !this.#reconnectTimers.has(user.id))
      .map((user) => user.id));
    if (missing.size === 0) return;
    let timer: ReturnType<typeof setTimeout> | undefined;
    await new Promise<void>((resolve) => {
      this.#structureWait = { missing, done: resolve };
      timer = this.#scheduler.setTimeout(resolve, STRUCTURE_READY_MS);
    });
    this.#scheduler.clearTimeout(timer!);
    this.#structureWait = null;
    if (missing.size > 0) throw new SessionError("othersBusy", "another editor has pending input");
  }

  async #hostHolds(user: UserSession, bytes: Uint8Array): Promise<boolean> {
    const stored = await this.#host.readFile({ wopiSrc: this.wopiSrc, accessToken: user.accessToken });
    const view = (data: Uint8Array) => Buffer.from(data.buffer, data.byteOffset, data.byteLength);
    return view(stored).equals(view(bytes));
  }

  async #readBackMatches(user: UserSession, bytes: Uint8Array): Promise<boolean> {
    try {
      return await this.#hostHolds(user, bytes);
    } catch {
      return false;
    }
  }

  /** Whether the host holds a version this session did not write. A host may accept PutFile with our lock even then. */
  async #changedOnHost(user: UserSession): Promise<boolean> {
    let info: CheckFileInfo;
    try {
      info = await this.#host.checkFileInfo({ wopiSrc: this.wopiSrc, accessToken: user.accessToken });
    } catch {
      // PutFile then reports the failure, or saves on a host that only fails to describe the file.
      return false;
    }
    const version = info.Version;
    if (!version || this.#itemVersion === null || version === this.#itemVersion) return false;
    if (!this.#unconfirmedBytes || !(await this.#hostHolds(user, this.#unconfirmedBytes))) return true;
    this.#recordWritten(version);
    this.#itemVersion = version;
    this.#lastModifiedTime = info.LastModifiedTime ?? this.#lastModifiedTime;
    this.#unconfirmedBytes = null;
    return false;
  }

  #recordWritten(itemVersion: string | null): void {
    const journal = this.#deps.journal;
    if (!journal || !this.#journalActive) return;
    try {
      journal.recordWrittenVersion(itemVersion);
      journal.flush();
    } catch {
      this.#markJournalBroken();
    }
  }

  async #saveInternal(options: SaveOptions): Promise<SaveResult> {
    if (!this.#replica || this.#state === "closed" || this.#state === "closing") {
      return { saved: false, itemVersion: this.#itemVersion, by: options.by ?? null };
    }
    if (!this.dirty) return { saved: false, itemVersion: this.#itemVersion, by: options.by ?? null };
    this.#checkLockLease();
    if ((!this.#lockHeld || this.#lockNeedsRecovery) && this.#viewOnlyReason !== "externalChange") return { saved: false, itemVersion: this.#itemVersion, by: options.by ?? null };
    const versionAtStart = this.#replica.version;
    const leavers = [...this.#unsavedLeavers];
    let bytes: Uint8Array;
    try {
      bytes = (await this.#replica.save()).bytes;
    } catch {
      this.#emit("saveFailed", { kind: "invalidResponse" });
      this.#log("error", "save failed (invalidResponse)");
      return { saved: false, itemVersion: this.#itemVersion, by: options.by ?? null };
    }
    const headers: Record<string, string> = {
      "X-COOL-WOPI-IsModifiedByUser": "true",
      "X-COOL-WOPI-IsAutosave": options.isAutosave ? "true" : "false",
      "X-COOL-WOPI-IsExitSave": options.isExitSave ? "true" : "false",
    };
    const tried = new Set<string>();
    const refused: UserSession[] = [];
    const started = this.#now();
    const waiting = this.#holdPending && this.#connectedEditors().length === 0;
    const othersTurn = !waiting || started >= this.#othersAt;
    let failingUntil = started + MAX_FAILING_TRY_MS;
    if (waiting && othersTurn) {
      const next = Math.min(started + this.#othersGap, this.#holdUntil - HOLD_LAST_TRY_MS);
      this.#othersGap *= 2;
      this.#othersAt = next > started ? next : Infinity;
      if (this.#othersAt === Infinity) failingUntil = Infinity;
    }
    this.#firstFailedAt = null;
    let firstTurn = true;
    let uploads = 0;
    let tokenUser: UserSession | null = options.tokenUser ?? this.#leader ?? this.#pickToken([]);
    if (tokenUser && !tokenUser.isTokenValidAt(this.#now())) tokenUser = this.#pickToken([]);
    while (tokenUser) {
      const current = tokenUser;
      if (this.#viewOnlyReason === "externalChange") {
        return this.#saveConflictCopy(bytes, versionAtStart, current, tried, refused);
      }
      try {
        if (await this.#changedOnHost(current)) return this.#saveCurrentConflict(current, tried, refused);
        this.#checkLockLease();
        if (!this.#lockHeld) return { saved: false, itemVersion: this.#itemVersion, by: current.id };
        this.#unconfirmedBytes = bytes;
        if (this.#lastModifiedTime) headers["X-COOL-WOPI-Timestamp"] = this.#lastModifiedTime;
        const result = await this.#host.putFile({
          wopiSrc: this.wopiSrc,
          accessToken: current.accessToken,
          body: bytes,
          lock: this.#lockHeld ? this.lockId : undefined,
          extraHeaders: headers,
        });
        this.#recordWritten(result.itemVersion);
        let info: CheckFileInfo | null = null;
        let unauthorized = false;
        try {
          info = await this.#host.checkFileInfo({ wopiSrc: this.wopiSrc, accessToken: current.accessToken });
        } catch (err) {
          unauthorized = err instanceof WopiHostError && err.kind === "unauthorized";
        }
        const sameSize = result.itemVersion === null && info?.Size === bytes.byteLength;
        const ours = sameSize && (await this.#readBackMatches(current, bytes));
        const written = result.itemVersion ?? (ours ? info?.Version : undefined) ?? null;
        if ((sameSize && !ours) || (info?.Version && info.Version !== written)) {
          return this.#saveCurrentConflict(current, tried, refused);
        }
        if (result.itemVersion === null && written !== null) this.#recordWritten(written);
        if (written !== null) this.#unconfirmedBytes = null;
        this.#itemVersion = written ?? this.#itemVersion;
        if (info?.LastModifiedTime && info.Version === written) this.#lastModifiedTime = info.LastModifiedTime;
        this.#savedVersion = Math.max(this.#savedVersion, versionAtStart);
        this.#lastSaver = current.connected ? null : current;
        if (!this.dirty) this.#firstDirtyAt = null;
        for (const user of this.dirty ? leavers : this.#unsavedLeavers) this.#unsavedLeavers.delete(user);
        if (unauthorized) this.#markTokenDead(current);
        const by = options.by && options.by === current.id ? options.by : current.id;
        this.#emit("saved", { itemVersion: this.#itemVersion, by });
        this.#endRefused(refused);
        if (this.#holdPending && !this.dirty) await this.#maybeCloseAfterDeparture([current]);
        return { saved: true, itemVersion: this.#itemVersion, by };
      } catch (err) {
        const kind = err instanceof WopiHostError ? err.kind : "unknown";
        this.#firstFailedAt ??= this.#now();
        if (refusesUser(err)) {
          this.#refuse(current, err, tried, refused);
          if (tried.has(current.accessToken)) uploads += 1;
          const nobodyEdits = this.#connectedEditors().length === 0;
          firstTurn &&= kind === "unauthorized" && nobodyEdits;
          if (firstTurn) tokenUser = this.#pickToken([], tried, true);
          else tokenUser = othersTurn && uploads < MAX_UPLOADS_PER_SAVE ? await this.#nextWriter(tried, refused, nobodyEdits ? failingUntil : Infinity) : null;
          if (tokenUser) continue;
          this.#emit("saveFailed", { kind: refused.length > 0 ? "refused" : kind });
          this.#log("error", `save failed (${kind})`);
          return { saved: false, itemVersion: this.#itemVersion, by: current.id };
        }
        if (kind === "conflict" || kind === "lockMismatch") {
          if (kind === "lockMismatch") {
            this.#loseLock();
            this.#scheduleRefresh();
          }
          return this.#saveCurrentConflict(current, tried, refused);
        }
        const nobodyEdits = this.#connectedEditors().length === 0;
        if (nobodyEdits || current.writePaused) this.#putLast(current);
        if (nobodyEdits) {
          tried.add(current.accessToken);
          firstTurn = false;
          tokenUser = othersTurn && this.#now() < failingUntil ? this.#pickToken([], tried) : null;
          if (tokenUser) continue;
        }
        this.#emit("saveFailed", { kind });
        this.#log("error", this.#scrub(`save failed (${kind})`));
        return { saved: false, itemVersion: this.#itemVersion, by: current.id };
      }
    }
    this.#emit("saveFailed", { kind: "unauthorized" });
    this.#log("warn", "save failed (unauthorized)");
    return { saved: false, itemVersion: this.#itemVersion, by: null };
  }

  async #saveCurrentConflict(tokenUser: UserSession, tried: Set<string>, refused: UserSession[]): Promise<SaveResult> {
    this.#setViewOnly("externalChange");
    const version = this.#replica!.version;
    try {
      const bytes = (await this.#replica!.save()).bytes;
      return this.#saveConflictCopy(bytes, version, tokenUser, tried, refused);
    } catch {
      this.#emit("saveFailed", { kind: "invalidResponse" });
      return { saved: false, itemVersion: this.#itemVersion, by: tokenUser.id };
    }
  }

  recoverCopy(userId: string, bytes: Uint8Array): Promise<{ copyName: string }> {
    return this.#enqueue(async () => {
      const user = this.#users.get(userId);
      if (!user || !user.isTokenValidAt(this.#now())) throw new SessionError("unknownUser", "unknown user");
      if (this.#state !== "open") throw new SessionError("closed", "file session is not open");
      if (!user.isEditor) throw new SessionError("notAllowed", "read only");
      const result = await this.#saveConflictCopy(bytes, null, user, new Set());
      if (!result.saved || !result.conflictName) throw new SessionError("saveFailed", "recovery copy failed");
      return { copyName: result.conflictName };
    });
  }

  async #saveConflictCopy(bytes: Uint8Array, versionAtStart: number | null, tokenUser: UserSession, tried: Set<string>, refused: UserSession[] = []): Promise<SaveResult> {
    const target = conflictTargetName(this.#fileName, this.#now());
    let current: UserSession | null = tokenUser;
    while (current) {
      const candidate = current;
      try {
        const result = await this.#host.putRelativeFile({
          wopiSrc: this.wopiSrc,
          accessToken: candidate.accessToken,
          body: bytes,
          suggestedTarget: target,
          lock: this.#lockHeld ? this.lockId : undefined,
        });
        if (versionAtStart !== null) {
          this.#savedVersion = Math.max(this.#savedVersion, versionAtStart);
          this.#lastSaver = candidate.connected ? null : candidate;
          if (!this.dirty) {
            this.#firstDirtyAt = null;
            this.#unsavedLeavers.clear();
          }
        }
        try {
          this.#deps.journal?.flush();
        } catch {
          this.#markJournalBroken();
        }
        const details = this.#copyDetails(result.name, result.url);
        this.#emit("conflict", details);
        this.#log("warn", "save conflict, wrote a conflict copy", { name: result.name });
        const saved: SaveResult = { saved: true, itemVersion: this.#itemVersion, by: candidate.id, conflictName: result.name };
        if (details.url) saved.conflictUrl = details.url;
        if (this.#holdPending && !this.dirty) await this.#maybeCloseAfterDeparture([candidate]);
        return saved;
      } catch (err) {
        const kind = err instanceof WopiHostError ? err.kind : "unknown";
        if (kind === "unauthorized") {
          tried.add(candidate.accessToken);
          if (!this.#isPausedReader(candidate)) this.#markTokenDead(candidate);
          current = versionAtStart === null ? null : this.#nextToken(tried, refused);
          if (current) continue;
        }
        this.#emit("saveFailed", { kind });
        this.#log("error", `save failed (${kind})`);
        return { saved: false, itemVersion: this.#itemVersion, by: candidate.id };
      }
    }
    return { saved: false, itemVersion: this.#itemVersion, by: tokenUser.id };
  }

  async #maybeCloseAfterDeparture(departing: UserSession[]): Promise<void> {
    if (this.#state !== "open") return;
    if (this.#hasEditor(departing)) {
      if (this.#holdPending) {
        this.#endHold();
        this.#scheduleAutosaveRetry();
      }
      return;
    }
    if (!this.#everHadEditor) {
      const connected = [...this.#users.values()].filter((user) => user.connected);
      if (connected.length === 0) await this.#closeFinal(true);
      return;
    }
    for (;;) {
      if (this.#state !== "open") return;
      if (this.#hasEditor(departing)) return;
      if (this.dirty) {
        if (this.#holdPending && !departing.some((user) => user.isEditor)) return;
        const tokenUser = this.#pickToken(departing);
        if (!tokenUser) {
          this.#enterHold();
          return;
        }
        const result = await this.#saveInternal({ tokenUser, isAutosave: false, isExitSave: true, by: tokenUser.id });
        if (result.saved) departing = [...this.#history.filter((user) => user.id === result.by), ...departing];
        if (this.#hasEditor(departing)) return;
        if (this.dirty) {
          if (result.saved) continue;
          this.#enterHold();
          return;
        }
        continue;
      }
      this.#holdPending = false;
      this.#clearTimer("hold");
      if (this.#lockHeld) {
        const unlocked = await this.#unlockWith(this.#lastSaver ? [...departing, this.#lastSaver] : departing);
        if (this.#hasEditor(departing)) {
          const editor = this.#connectedEditors()[0];
          if (unlocked && editor) {
            try {
              await this.#attemptLock(editor.accessToken);
              if (this.#lockHeld) {
                await this.#refreshSourceUnderLock(editor.accessToken);
                this.#lockNeedsRecovery = false;
              } else if (this.dirty) {
                this.#loseLock();
                this.#scheduleRefresh();
              }
            } catch {
              this.#loseLock();
              this.#scheduleRefresh();
              this.#log("warn", "relock after reconnect failed");
            }
          } else {
            this.#loseLock();
            this.#scheduleRefresh();
          }
          return;
        }
        if (this.dirty) continue;
      }
      if (this.#hasEditor(departing)) return;
      if (this.dirty) continue;
      await this.#closeFinal(true);
      return;
    }
  }

  async #unlockWith(preferred: UserSession[]): Promise<boolean> {
    const tried = new Set<string>();
    let tokenUser = this.#pickToken(preferred);
    while (tokenUser) {
      const current = tokenUser;
      try {
        await this.#host.unlock({ wopiSrc: this.wopiSrc, accessToken: current.accessToken, lock: this.lockId });
        this.#lockHeld = false;
        this.#lockNeedsRecovery = false;
        this.#clearLeaseTimer();
        this.#clearTimer("refresh");
        return true;
      } catch (err) {
        const kind = err instanceof WopiHostError ? err.kind : "unknown";
        this.#log("warn", `unlock failed (${kind})`);
        if (!refusesUser(err)) return false;
        this.#refuse(current, err, tried, []);
        tokenUser = this.#pickToken(preferred, tried);
      }
    }
    return false;
  }

  /** Keeps unsaved edits while no editor is connected. The save is tried again with the access of those who left; the lock lasts as long as the wait. */
  #enterHold(): void {
    if (!this.#holdPending) {
      this.#holdPending = true;
      this.#othersAt = this.#now() + AUTOSAVE_DEBOUNCE_MS;
      this.#othersGap = 2 * AUTOSAVE_DEBOUNCE_MS;
      this.#holdUntil = (this.#lastLockRefreshAt || this.#now()) + HOLD_FLUSH_MS;
    }
    const delay = Math.max(0, this.#holdUntil - this.#now());
    this.#scheduleRefresh();
    if (this.#autosaveTimer === null) this.#scheduleAutosaveRetry();
    this.#clearTimer("hold");
    this.#holdTimer = this.#scheduler.setTimeout(() => {
      this.#enqueueTask(async () => {
        if (!this.#holdPending || this.#state !== "open") return;
        if (this.#hasEditor([])) return;
        if (!this.dirty) {
          await this.#maybeCloseAfterDeparture([]);
          return;
        }
        this.#holdPending = false;
        this.#log("error", "lost flush after hold window");
        this.#emit("lostFlush", {});
        await this.#closeFinal(false);
      });
    }, delay);
    this.#log("warn", "no valid token for final flush, holding the session");
  }

  /** An editor is connected again. The access of those who left is kept until their edits are saved. */
  #endHold(): void {
    this.#holdPending = false;
    this.#clearTimer("hold");
    this.#scheduleRefresh();
  }

  async #closeFinal(deleteJournal: boolean): Promise<void> {
    if (this.#state === "closed") return;
    this.#state = "closing";
    this.#clearTimer("refresh");
    this.#clearTimer("autosave");
    this.#clearTimer("hold");
    this.#clearLeaseTimer();
    if (this.#sweepTimer !== null) {
      this.#scheduler.clearInterval(this.#sweepTimer);
      this.#sweepTimer = null;
    }
    for (const id of [...this.#reconnectTimers.keys()]) this.#clearReconnectTimer(id);
    for (const id of [...this.#userTimers.keys(), ...this.#accessTimers.keys()]) this.#clearUserTimers(id);
    if (deleteJournal && !this.dirty && this.#journalActive && !this.#journalBroken) {
      try {
        this.#deps.journal?.delete();
      } catch {}
    } else {
      this.#deps.journal?.close();
    }
    this.#destroyReplica();
    for (const user of this.#history) user.accessToken = "";
    this.#users.clear();
    this.#unsavedLeavers.clear();
    this.#history = [];
    this.#leader = null;
    this.#sourceBytes = null;
    this.#lockHeld = false;
    this.#lockNeedsRecovery = false;
    this.#state = "closed";
    this.#emit("closed", {});
    this.#deps.onClosed?.(this);
  }

  /** Drops timers and the replica without any host call. Used to simulate a crash. */
  abandon(): void {
    if (this.#state === "closed") return;
    this.#clearAllTimers();
    this.#deps.journal?.close();
    this.#destroyReplica();
    for (const user of this.#history) user.accessToken = "";
    this.#users.clear();
    this.#unsavedLeavers.clear();
    this.#sourceBytes = null;
    this.#state = "closed";
    this.#deps.onClosed?.(this);
  }

  /** Closes the session without flushing. Prefer leave for normal shutdown. */
  close(): Promise<void> {
    return this.#enqueue(() => this.#closeFinal(false));
  }
}
