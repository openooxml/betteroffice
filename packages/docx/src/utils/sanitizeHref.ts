import { sanitizeHref as sharedSanitizeHref } from '@betteroffice/shared/safeHref';

export function sanitizeHref(href: string | null | undefined): string | undefined { return sharedSanitizeHref(href); }
