import type { BundledFontFace } from '@betteroffice/fonts';
import type { FontPolicy } from '../../../../shared/pptxDefaultFonts';

export function fontPolicyAllowsFace(policy: FontPolicy, face: BundledFontFace): boolean {
  if (face.family === 'BetterOffice Base Latin') return false;
  const { script } = face;
  const pack = !script || script === 'arabic' || script === 'hebrew' ? 'latin' : script.startsWith('cjk-') ? 'cjk' : 'intl';
  return policy.packs.includes(pack);
}
