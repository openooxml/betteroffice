import { RootProvider } from 'fumadocs-ui/provider/next';
import './global.css';
import type { Metadata, Viewport } from 'next';
import '@fontsource-variable/geist';
import '@fontsource-variable/geist-mono';
import { SiteHeader, SiteFooter } from '@betteroffice/shared/site/chrome';
import { btnPrimary } from '@betteroffice/shared/site/classes';
import { appName, siteUrl } from '@/lib/shared';

export const metadata: Metadata = {
  metadataBase: new URL(siteUrl),
  title: {
    default: `${appName} documentation`,
    template: `%s | ${appName}`,
  },
  description:
    'Install and use BetterOffice editors and APIs for React, JavaScript, Rust, and Python.',
  openGraph: {
    type: 'website',
    siteName: `${appName} documentation`,
    url: siteUrl,
  },
  twitter: {
    card: 'summary_large_image',
  },
  robots: {
    index: true,
    follow: true,
  },
};

export const viewport: Viewport = {
  themeColor: [
    { media: '(prefers-color-scheme: light)', color: '#ffffff' },
    { media: '(prefers-color-scheme: dark)', color: '#090909' },
  ],
  colorScheme: 'light dark',
};

const blogLive = process.env.BETTEROFFICE_BLOG_LIVE === 'true';

export default function Layout({ children }: LayoutProps<'/'>) {
  return (
    <html lang="en" data-scroll-behavior="smooth">
      <body className="flex min-h-dvh flex-col">
        <a href="#nd-page" className={`${btnPrimary} fixed left-4 top-4 z-50 -translate-y-24 focus:translate-y-0`}>
          Skip to content
        </a>
        <SiteHeader docs blogLive={blogLive} />
        <RootProvider theme={{ enabled: false }}>{children}</RootProvider>
        <SiteFooter docs blogLive={blogLive} />
      </body>
    </html>
  );
}
