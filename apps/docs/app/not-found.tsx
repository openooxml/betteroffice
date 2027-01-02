import Link from 'next/link';
import { SITE } from '@betteroffice/shared/sites';
import { btnGhost, btnPrimary } from '@betteroffice/shared/site/classes';

export default function NotFound() {
  return (
    <main id="nd-page" tabIndex={-1} className="wrap flex flex-1 flex-col justify-center gap-6 py-24">
      <h1 className="text-[clamp(2.25rem,5.6vw,4.75rem)] font-[560] leading-[0.94] tracking-[-0.045em]">
        404
      </h1>
      <p className="text-ink">We couldn’t find that page.</p>
      <div className="flex flex-wrap gap-3">
        <Link href="/docs" className={btnPrimary}>Documentation</Link>
        <a href={SITE} className={btnGhost}>BetterOffice</a>
      </div>
    </main>
  );
}
