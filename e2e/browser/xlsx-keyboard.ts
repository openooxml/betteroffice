import type { Page } from 'playwright/test';

/** What has the keyboard while no cell is open: the empty field inside the sheet, or the sheet where there is none. */
export const sheetKeyboard = (page: Page) =>
  page.locator('[data-testid="xlsx-scroll"]:focus, [data-testid="xlsx-keyboard-field"]:focus');
