/**
 * @betteroffice/docx-i18n/da
 *
 * Danish (`da`) — direct locale subpath for per-locale code-splitting.
 *
 * ```ts
 * // Static — bundler ships only this locale's strings
 * import da from '@betteroffice/docx-i18n/da';
 *
 * // Dynamic — splits into its own chunk, loaded on demand
 * const da = (await import('@betteroffice/docx-i18n/da')).default;
 * ```
 *
 * For multi-locale apps, prefer the per-locale subpaths over importing
 * `locales` from the package root — `locales` pulls every locale into
 * the bundle.
 *
 * @packageDocumentation
 * @public
 */
import data from '../da.json';
import type { PartialLocaleStrings } from './index';

/**
 * Danish (`da`) locale strings. Community-maintained; null leaves fall back to English.
 *
 * Identical content to the named `da` export from the package root;
 * this subpath just lets bundlers code-split it.
 *
 * @public
 */
export const da: PartialLocaleStrings = data;

export default da;
