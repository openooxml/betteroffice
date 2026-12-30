import { Logo } from "../../shared/site/Logo";
import { footHead, footLink, navLink } from "../../shared/site/classes";
import { BENCHMARKS, BETTEROFFICE, DOCS, NOTICES, REPO, type Site } from "@/lib/sites";

const LABELS: Record<string, string> = {
  editor: "editor",
  compatibility: "what works",
  formulas: "formulas",
  "tracked-changes": "tracked changes",
  compare: "free or paid",
};

function PartOf({ className = "" }: { className?: string }) {
  return (
    <a
      href={`${BETTEROFFICE}/`}
      className={`${className} inline-flex h-11 items-center gap-2.5 border border-line bg-surface px-4 text-sm font-[540] tracking-[-0.01em] whitespace-nowrap text-fg no-underline transition-colors hover:border-fg`}
    >
      <Logo height={16} className="shrink-0" /> Part of BetterOffice
    </a>
  );
}

export function Header({ site }: { site: Site }) {
  return (
    <header className="border-b border-line-soft bg-bg">
      <div className="wrap flex min-h-[4.5rem] flex-wrap items-center gap-x-7 gap-y-3 py-3.5">
        <a href="/" className="text-[0.9375rem] font-semibold tracking-[-0.015em] no-underline">
          {site.host}
        </a>
        <PartOf className="ml-auto lg:order-last lg:ml-0" />
        <nav aria-label="Site" className="flex flex-wrap items-center gap-x-4 max-lg:w-full sm:gap-x-7 lg:ml-auto">
          {site.pages
            .filter((page) => LABELS[page.path])
            .map((page) => (
              <a key={page.path} href={`/${page.path}`} className={`${navLink} inline-block py-1`}>
                {LABELS[page.path]}
              </a>
            ))}
          <a href={`${DOCS}/docs/javascript`} className={`${navLink} inline-block py-1`}>
            docs
          </a>
          <a href={REPO} className={`${navLink} inline-block py-1`}>
            github
          </a>
        </nav>
      </div>
    </header>
  );
}

export function Footer({ site }: { site: Site }) {
  return (
    <footer className="overflow-x-clip">
      <div className="wrap rule grid gap-part pt-row pb-open md:grid-cols-[1.4fr_1fr_1fr]">
        <div className="max-w-sm text-sm leading-relaxed text-ink">
          <PartOf />
          <p className="mt-item">
            {site.host} is made by{" "}
            <a href={`${BETTEROFFICE}/`} className="textlink">
              BetterOffice
            </a>
            , open-source editors for Word, Excel and PowerPoint files.
          </p>
          <p className="mt-3">
            Not connected with EigenPal{site.key !== "xlsx" && ` or ${site.key}-editor.dev`}, and not a Microsoft product.
            {site.key === "docx" && " Parts of our DOCX packages derive from an Apache-2.0 project by EigenPal Inc."}{" "}
            <a href={NOTICES} className="textlink">
              Third-party notices
            </a>
            .
          </p>
        </div>
        <div>
          <h2 className={footHead}>This site</h2>
          <ul className="flex list-none flex-col gap-2">
            {site.pages
              .filter((page) => page.path)
              .map((page) => (
                <li key={page.path}>
                  <a href={`/${page.path}`} className={`${footLink} inline-block py-1`}>
                    {page.heading}
                  </a>
                </li>
              ))}
            <li>
              <a href={`https://www.npmjs.com/package/@betteroffice/${site.key}-react`} className={`${footLink} inline-block py-1`}>
                @betteroffice/{site.key}-react on npm
              </a>
            </li>
          </ul>
        </div>
        <div>
          <h2 className={footHead}>BetterOffice</h2>
          <ul className="flex list-none flex-col gap-2">
            <li>
              <a href={`${BETTEROFFICE}/`} className={`${footLink} inline-block py-1`}>
                Word, Excel and PowerPoint editors
              </a>
            </li>
            <li>
              <a href={DOCS} className={`${footLink} inline-block py-1`}>
                Documentation
              </a>
            </li>
            <li>
              <a href={BENCHMARKS} className={`${footLink} inline-block py-1`}>
                Benchmarks
              </a>
            </li>
            <li>
              <a href={`${BETTEROFFICE}/blog`} className={`${footLink} inline-block py-1`}>
                Blog
              </a>
            </li>
          </ul>
        </div>
      </div>
    </footer>
  );
}
