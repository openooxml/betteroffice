import { Headline } from "@/components/Headline";
import { btnGhost, btnPrimary } from "@/lib/buttons";
import type { Site } from "@/lib/sites";
import Studio from "./Studio";
import styles from "./hero.module.css";

export default function Hero({ site }: { site: Site }) {
  return (
    <div className={`wrap ${styles.hero}`}>
      <Headline site={site} />
      <div className="mt-item grid items-end gap-item pb-part lg:grid-cols-[minmax(0,1fr)_auto]">
        <p className="max-w-[62ch] text-[1.0625rem] leading-relaxed text-ink">
          Agent proposals and live collaboration are in the free package under Apache-2.0.
          See what the agent changes on the first slide, then edit the deck.
        </p>
        <div className="flex flex-wrap gap-2 sm:gap-3">
          <a href="/editor" className={`${btnPrimary} ${styles.link}`}>Open your own file</a>
          <a href="#install" className={`${btnGhost} ${styles.link}`}>Add it to your app</a>
        </div>
      </div>
      <Studio />
    </div>
  );
}
