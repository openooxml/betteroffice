import { source } from '@/lib/source';
import { DocsLayout } from 'fumadocs-ui/layouts/docs';
import { SidebarProvider, SidebarTrigger, useSidebar } from 'fumadocs-ui/components/sidebar/base';
import { MobileHeader, Sidebar } from '@/components/navigation';

export default function Layout({ children }: LayoutProps<'/docs'>) {
  return (
    <DocsLayout
      tree={source.getPageTree()}
      tabs={false}
      themeSwitch={{ enabled: false }}
      sidebar={{ collapsible: false }}
      slots={{
        header: MobileHeader,
        sidebar: { provider: SidebarProvider, root: Sidebar, trigger: SidebarTrigger, useSidebar },
      }}
      containerProps={{
        className: 'wrap',
        style: {
          gridTemplate: `"sidebar header toc" auto
                         "sidebar toc-popover toc" auto
                         "sidebar main toc" 1fr
                         / var(--fd-sidebar-width) minmax(0, 1fr) var(--fd-toc-width)`,
        },
      }}
    >
      {children}
    </DocsLayout>
  );
}
