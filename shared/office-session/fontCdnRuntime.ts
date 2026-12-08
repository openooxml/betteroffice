import { workerFontAssets } from './optionalFontPacks';
import type { FontCdnConfiguration as SessionFontCdnConfiguration } from './fontCdn';
import { parseRemoteFontCssUrl } from './remoteFontUrl';

export interface FontCdnConfiguration extends SessionFontCdnConfiguration {
  implicit?: true;
}

type FontGlobals = {
  window?: { document?: unknown };
  process?: { versions?: { node?: string } };
  Deno?: unknown;
  Bun?: unknown;
};

type Failure = { error: Error; until: number };
type RemoteFontProvider = 'bunny' | 'google' | 'off' | { cssUrl: string | URL };

export interface ImplicitFontCdnBase {
  transfer: Promise<void>;
  unavailable?: Failure;
  invalid: Map<string, Failure>;
  warnedUntil: number;
}

export const JSDELIVR = 'https://cdn.jsdelivr.net/npm/';
export const STALL_MS = 10_000;
const CONFIGURATION = Symbol.for('betteroffice.fonts.cdn');
const CONFIGURED_HERE = Symbol.for('betteroffice.fonts.cdn.configured-here');
const REMOTE_PROVIDER = Symbol.for('betteroffice.fonts.remote-provider');
const COOLDOWN = Symbol.for('betteroffice.fonts.cdn.cooldown');
const TEST_GLOBALS = Symbol.for('betteroffice.fonts.cdn.test-globals');

const scope = globalThis as FontGlobals & {
  [CONFIGURATION]?: FontCdnConfiguration;
  [CONFIGURED_HERE]?: true;
  [REMOTE_PROVIDER]?: RemoteFontProvider;
  [COOLDOWN]?: Map<string, ImplicitFontCdnBase>;
  [TEST_GLOBALS]?: FontGlobals;
};

export function implicitFontCdnBases(): Map<string, ImplicitFontCdnBase> {
  return scope[COOLDOWN] ??= new Map();
}

function isServer(globals: FontGlobals): boolean {
  return globals.process?.versions?.node !== undefined || globals.Deno !== undefined || globals.Bun !== undefined;
}

export function isBrowserFontPage(globals: FontGlobals): boolean {
  return globals.window?.document != null && !isServer(globals);
}

function configuredFontCdn(configuration: FontCdnConfiguration | undefined): FontCdnConfiguration | undefined {
  if (configuration && !(configuration.implicit && isServer(scope[TEST_GLOBALS] ?? scope))) return { ...configuration };
}

export function getFontCdnConfiguration(): FontCdnConfiguration | undefined {
  const configured = scope[CONFIGURATION];
  if (configured) return configuredFontCdn(configured);
  if (isBrowserFontPage(scope[TEST_GLOBALS] ?? scope)) return { baseUrl: JSDELIVR, timeoutMs: STALL_MS, implicit: true };
}

export function setFontCdnConfiguration(configuration: FontCdnConfiguration | undefined, configuredHere?: true): void {
  if (configuration === undefined) delete scope[CONFIGURATION];
  else scope[CONFIGURATION] = { ...configuration };
  if (configuredHere) scope[CONFIGURED_HERE] = configuredHere;
  else delete scope[CONFIGURED_HERE];
}

export function getPageRemoteFontProvider(): RemoteFontProvider | undefined {
  const provider = scope[REMOTE_PROVIDER];
  return typeof provider === 'object' ? { ...provider } : provider;
}

export function setPageRemoteFontProvider(provider: RemoteFontProvider | undefined): void {
  if (provider === undefined) {
    delete scope[REMOTE_PROVIDER];
  } else if (provider === 'off' || provider === 'bunny' || provider === 'google') {
    scope[REMOTE_PROVIDER] = provider;
  } else if (provider !== null && typeof provider === 'object') {
    const { cssUrl } = provider;
    const href = typeof cssUrl === 'string' ? cssUrl : URL.prototype.toString.call(cssUrl);
    const url = parseRemoteFontCssUrl(href, typeof location === 'undefined' ? undefined : location.href);
    scope[REMOTE_PROVIDER] = { cssUrl: url.href };
  } else {
    throw new TypeError('Unknown remote font provider');
  }
}

export function workerFontCdnConfiguration(reply: { cdn?: FontCdnConfiguration } | undefined): FontCdnConfiguration | undefined {
  return configuredFontCdn(scope[CONFIGURED_HERE] || reply === undefined ? scope[CONFIGURATION] : reply.cdn);
}

export function fontCdnCacheKey(configuration: FontCdnConfiguration | null = getFontCdnConfiguration() ?? null): string {
  return configuration ? JSON.stringify([configuration.baseUrl, configuration.timeoutMs, configuration.implicit]) : '';
}

export async function pngFontCdnCacheKey(): Promise<string> {
  const globals = scope[TEST_GLOBALS] ?? scope;
  if (scope[CONFIGURED_HERE] || isServer(globals) || isBrowserFontPage(globals)) return fontCdnCacheKey();
  const reply = await workerFontAssets('base').catch(() => undefined);
  return fontCdnCacheKey(workerFontCdnConfiguration(reply) ?? null);
}
