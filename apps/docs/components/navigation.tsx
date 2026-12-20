'use client';

import { useEffect, useRef } from 'react';
import Link from 'next/link';
import { usePathname } from 'next/navigation';
import { SidebarItem, SidebarTrigger, useSidebar } from 'fumadocs-ui/components/sidebar/base';
import { useSearchContext } from 'fumadocs-ui/contexts/search';
import { FullSearchTrigger, SearchTrigger } from 'fumadocs-ui/layouts/shared/slots/search-trigger';
import { useFooterItems } from 'fumadocs-ui/utils/use-footer-items';

function usePages() {
  const pages = useFooterItems();
  const pathname = usePathname().replace(/\/$/, '');
  const index = pages.findIndex((page) => page.url.replace(/\/$/, '') === pathname);
  return { pages, index };
}

export function MobileHeader() {
  const { pages, index } = usePages();
  const { open } = useSidebar();
  return (
    <div id="nd-subnav">
      <SidebarTrigger aria-label="Open menu" aria-expanded={open} aria-haspopup="dialog">
        Menu
      </SidebarTrigger>
      <span className="truncate">{pages[index]?.name ?? 'Documentation'}</span>
      <SearchTrigger />
    </div>
  );
}

function PageList() {
  const { pages, index } = usePages();
  const { setOpen } = useSidebar();
  return (
    <nav aria-label="Documentation" className="docs-links">
      {pages.map((page, i) => (
        <SidebarItem
          key={page.url}
          href={page.url}
          active={i === index}
          aria-current={i === index ? 'page' : undefined}
          onClick={() => setOpen(false)}
        >
          {page.name}
        </SidebarItem>
      ))}
    </nav>
  );
}

export function Sidebar() {
  const { mode, open, setOpen } = useSidebar();
  const { open: searching } = useSearchContext();
  const dialog = useRef<HTMLDialogElement>(null);

  // The packaged drawer is non-modal. showModal traps focus and restores it on close.
  useEffect(() => {
    const drawer = dialog.current;
    if (!open) return;
    if (!drawer || searching) {
      setOpen(false);
      return;
    }
    drawer.showModal();
    drawer.querySelector('[aria-current="page"]')?.scrollIntoView({ block: 'nearest', behavior: 'instant' });
    return () => drawer.close();
  }, [open, mode, searching, setOpen]);

  if (mode === 'drawer') {
    return (
      <dialog
        ref={dialog}
        id="nd-sidebar-mobile"
        aria-label="Documentation"
        onCancel={() => setOpen(false)}
        onClick={(event) => {
          if (event.target === event.currentTarget) setOpen(false);
        }}
      >
        <div className="flex h-full flex-col p-5">
          <div className="mb-4 flex items-center justify-between">
            <div className="eyebrow">Documentation</div>
            <SidebarTrigger aria-label="Close menu" className="h-[44px] border px-4 font-mono text-xs">
              Close
            </SidebarTrigger>
          </div>
          <div className="-m-1 overflow-y-auto p-1">{open && <PageList />}</div>
        </div>
      </dialog>
    );
  }

  return (
    <aside id="nd-sidebar">
      <FullSearchTrigger />
      <div className="eyebrow">Documentation</div>
      <PageList />
    </aside>
  );
}

export function PageContent(props: React.ComponentProps<'article'>) {
  return <main {...props} id="nd-page" tabIndex={-1} className="flex flex-col [grid-area:main]" />;
}

export function Pagination() {
  const { pages, index } = usePages();
  if (index < 0 || pages.length < 2) return null;
  return (
    <nav aria-label="Pagination" className="docs-pagination">
      {[pages[index - 1], pages[index + 1]].map((page, i) => page && (
        <Link key={page.url} href={page.url} rel={i ? 'next' : 'prev'}>
          <span className="eyebrow">{i ? 'Next' : 'Previous'}</span>
          {page.name}
        </Link>
      ))}
    </nav>
  );
}
