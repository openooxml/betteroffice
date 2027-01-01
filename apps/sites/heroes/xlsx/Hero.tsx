import { Headline } from "@/components/Headline";
import { btnGhost, btnPrimary } from "@/lib/buttons";
import type { Site } from "@/lib/sites";
import initial from "../../public/samples/xlsx/hero.json";
import Coffee from "./Coffee";
import styles from "./hero.module.css";

export default function Hero({ site }: { site: Site }) {
  return (
    <div className={`wrap ${styles.hero}`}>
      <div className={styles.intro}>
        <Headline site={site} />
        <div>
          <p>Try editing a shared workbook. Live collaboration and agent proposals are free under Apache-2.0.</p>
          <div className={styles.links}>
            <a className={btnPrimary} href="/editor">Open your own file</a>
            <a className={btnGhost} href="#install">Add it to your app</a>
          </div>
        </div>
      </div>
      <Coffee initial={initial} />
    </div>
  );
}
