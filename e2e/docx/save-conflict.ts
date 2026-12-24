/**
 * The dialog of a save that met somebody else's changes, the same in every editor. Shared by the
 * `save-conflict.spec.ts` of each product. It imports only types, and stands here since this package declares Playwright, so any product can load it.
 */
import type { Locator, Page } from '@playwright/test';

export interface SaveConflictDialog {
	/** The native dialog in the element's shadow root. */
	readonly dialog: Locator;
	readonly overlaps: Locator;
	action(name: 'choose' | 'copy' | 'latest'): Locator;
	readonly keepEditing: Locator;
	readonly apply: Locator;
	/** Takes one side for every change and saves. */
	chooseAll(side: 'mine' | 'theirs'): Promise<void>;
}

export function saveConflict(page: Page): SaveConflictDialog {
	const dialog = page.locator('office-ui-save-conflict dialog');
	return {
		dialog,
		overlaps: dialog.locator('[data-overlap]'),
		action: (name) => dialog.locator(`[data-action="${name}"]`),
		keepEditing: dialog.locator('.cancel'),
		apply: dialog.locator('[data-apply]'),
		async chooseAll(side) {
			await dialog.locator('[data-action="choose"]').click();
			await dialog.locator(`[data-rest="${side}"]`).click();
			await dialog.locator('[data-apply]').click();
		},
	};
}

/** The message that a save also has the changes of others. */
export const combinedNotice = (page: Page): Locator => page.locator('[data-save-notice]');
