import type { Page } from '@playwright/test';

/** Makes the browser one that does not let a page read the system clipboard; call it before `goto`. */
export const withoutSystemClipboard = (page: Page): Promise<unknown> =>
	page.addInitScript(() =>
		Object.defineProperty(navigator, 'clipboard', { configurable: true, value: undefined }),
	);
