import { btnPrimary } from "@/lib/buttons";
import { BETTEROFFICE, type Site, type SiteKey } from "@/lib/sites";
import styles from "./family.module.css";

function Contract() {
  return (
    <div className={`${styles.paper} ${styles.contract}`}>
      <b>Booking agreement</b>
      <i />
      <p>
        The Club pays the Band EUR <del>800</del> <ins>1,000</ins> on the night.
      </p>
      <p>
        One warm meal and <del>free</del> <ins>two</ins> drinks.
      </p>
      <p className={styles.sign}>
        <span>For the Club</span>
        <span>For the Band</span>
      </p>
    </div>
  );
}

const PROFIT = [17, 35, 30, 33, 45, 50, 60, 54, 40, 37, 24, 26];

function Cafe() {
  return (
    <div className={`${styles.paper} ${styles.cafe}`}>
      <b>Daybreak Coffee</b>
      <dl>
        <dt>Cups per day</dt>
        <dd className={styles.cell}>180</dd>
        <dt>Year profit</dt>
        <dd>$45,114</dd>
      </dl>
      <div className={styles.bars}>
        {PROFIT.map((height, month) => (
          <span key={month} style={{ height: `${height / 0.6}%`, transitionDelay: `${month * 18}ms` }} />
        ))}
      </div>
    </div>
  );
}

function Poster() {
  return (
    <div className={`${styles.paper} ${styles.poster}`}>
      <b>
        Slide
        <br />
        me.
      </b>
      <svg viewBox="0 0 120 80">
        <path d="M0 24h66V2l52 38-52 38V56H0z" />
      </svg>
    </div>
  );
}

const TILES: { key: SiteKey; name: string; does: string; Tile: () => React.ReactNode }[] = [
  { key: "docx", name: "Word", does: "Contracts with tracked changes", Tile: Contract },
  { key: "xlsx", name: "Excel", does: "Workbooks that calculate", Tile: Cafe },
  { key: "pptx", name: "PowerPoint", does: "Slides you can move around", Tile: Poster },
];

/** The way to betteroffice.dev on the home page: one band, one button. */
export function Family({ site }: { site: Site }) {
  return (
    <section aria-labelledby="more" className="band border-y border-line-soft bg-surface">
      <div className="wrap py-section">
        <div className="grid items-end gap-x-12 gap-y-head lg:grid-cols-[minmax(0,1fr)_auto]">
          <div>
            <h2 id="more" className="max-w-[20ch] text-[clamp(2rem,4.2vw,3.25rem)] leading-[1] font-[590] tracking-[-0.048em]">
              This editor is one part of BetterOffice
            </h2>
            <p className="mt-head max-w-[52ch] text-[1.0625rem] leading-relaxed text-ink">
              The open-source office suite for the web: Word, Excel and PowerPoint, under one licence and with the same way of working.
            </p>
          </div>
          <a href={`${BETTEROFFICE}/`} className={`${btnPrimary} !h-14 !px-8 justify-self-start !text-base max-sm:w-full max-sm:justify-center`}>
            See all of BetterOffice
          </a>
        </div>
        <a href={`${BETTEROFFICE}/`} tabIndex={-1} aria-hidden="true" className={styles.tiles}>
          {TILES.map(({ key, name, does, Tile }) => (
            <div key={key} className={styles.tile} data-format={key}>
              <Tile />
              <p>
                <strong>{name}</strong>
                <span>{key === site.key ? "You are here" : does}</span>
              </p>
            </div>
          ))}
        </a>
      </div>
    </section>
  );
}
