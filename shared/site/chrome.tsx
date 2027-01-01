import { BENCHMARKS, BENCHMARKS_SITE, BLOG_PATH, DEMO, DOCS, EVALS_SITE, FORMAT_SITES, NPM, OPENOOXML, REPO, SITE } from "../sites";
import { currentNavLink, footHead, footLink, navLink } from "./classes";
import { Logo } from "./Logo";

type SiteProps = {
  docs?: boolean;
  blogLive: boolean;
  Link?: "a" | React.ComponentType<{ href: string; className: string; children: React.ReactNode }>;
};

export function SiteHeader({ docs, blogLive, Link = "a" }: SiteProps) {
  const origin = docs ? SITE : "";
  return (
    <header className="sticky top-0 z-20 border-b border-line-soft bg-head backdrop-blur-xl">
      <div className="wrap flex h-16 items-center justify-between gap-6 max-[36rem]:h-auto max-[36rem]:flex-wrap max-[36rem]:gap-y-2 max-[36rem]:py-3.5">
        <Link
          href={`${origin}/`}
          className="flex items-center gap-2.5 text-[0.9375rem] font-semibold tracking-[-0.015em] no-underline"
        >
          <Logo height={18} />
          BetterOffice
        </Link>
        <nav
          aria-label="Site"
          className="flex flex-wrap items-center gap-x-7 gap-y-2 max-[44rem]:gap-x-5 max-[36rem]:gap-x-4"
        >
          <a href={DEMO} className={navLink}>
            demos
          </a>
          <a href={DOCS} aria-current={docs ? "true" : undefined} className={docs ? currentNavLink : navLink}>
            docs
          </a>
          <a href={BENCHMARKS_SITE} className={navLink}>
            benchmarks
          </a>
          <a href={EVALS_SITE} className={navLink}>
            evals
          </a>
          {blogLive && (
            <Link href={`${origin}${BLOG_PATH}`} className={navLink}>
              blog
            </Link>
          )}
          <a
            href={REPO}
            target="_blank"
            rel="noopener"
            className={navLink}
          >
            github
          </a>
        </nav>
      </div>
    </header>
  );
}

export function SiteFooter({ docs, blogLive, Link = "a" }: SiteProps) {
  const origin = docs ? SITE : "";
  return (
    <footer>
      <div className="wrap rule flex flex-wrap items-end justify-between gap-10 py-14 max-[48rem]:py-10">
        <div className="flex gap-16 max-[48rem]:flex-wrap max-[48rem]:gap-10">
          <div>
            <h3 className={footHead}>Product</h3>
            <ul className="flex list-none flex-col gap-2">
              <li>
                <a href={DOCS} className={footLink}>
                  Docs
                </a>
              </li>
              {blogLive && (
                <li>
                  <Link href={`${origin}${BLOG_PATH}`} className={footLink}>
                    Blog
                  </Link>
                </li>
              )}
              <li>
                <a
                  href={NPM}
                  target="_blank"
                  rel="noopener"
                  className={footLink}
                >
                  npm
                </a>
              </li>
            </ul>
          </div>
          {!docs && (
            <div>
              <h3 className={footHead}>Editors</h3>
              <ul className="flex list-none flex-col gap-2">
                <li>
                  <a href={FORMAT_SITES.docx} className={footLink}>
                    Word editor
                  </a>
                </li>
                <li>
                  <a href={FORMAT_SITES.xlsx} className={footLink}>
                    Excel editor
                  </a>
                </li>
                <li>
                  <a href={FORMAT_SITES.pptx} className={footLink}>
                    PowerPoint editor
                  </a>
                </li>
              </ul>
            </div>
          )}
          <div>
            <h3 className={footHead}>Source</h3>
            <ul className="flex list-none flex-col gap-2">
              <li>
                <a
                  href={REPO}
                  target="_blank"
                  rel="noopener"
                  className={footLink}
                >
                  GitHub
                </a>
              </li>
              <li>
                <a href={BENCHMARKS} className={footLink}>
                  Fidelity results
                </a>
              </li>
              <li>
                <a href="/llms.txt" className={footLink}>
                  llms.txt
                </a>
              </li>
            </ul>
          </div>
          <div>
            <h3 className={footHead}>Project</h3>
            <ul className="flex list-none flex-col gap-2">
              <li>
                <a
                  href={OPENOOXML}
                  target="_blank"
                  rel="noopener"
                  className={footLink}
                >
                  OpenOOXML
                </a>
              </li>
            </ul>
          </div>
        </div>
        <p className="font-mono text-[0.6875rem] text-dim">
          Apache License 2.0 — by the OpenOOXML project
        </p>
      </div>
    </footer>
  );
}
