import type { EditorCore } from './editor-core';
import { findLocalizedControl } from './localization';

/** Whether Review > Hide Ink hides the drawings of the Draw tab. */
export const inkHidden = (core: EditorCore): boolean =>
	core.shell.canvas?.hasAttribute('data-hide-ink') ?? false;

/** Hides or shows ink on screen. Nothing in the document changes, so printing keeps the ink. */
export function setInkHidden(core: EditorCore, hidden: boolean): void {
	core.shell.canvas?.toggleAttribute('data-hide-ink', hidden);
	syncInkButton(core);
}

export function syncInkButton(core: EditorCore): void {
	const { toolbar } = core.shell;
	if (toolbar)
		findLocalizedControl(toolbar, 'Hide Ink')?.setAttribute(
			'aria-pressed',
			String(inkHidden(core)),
		);
}
