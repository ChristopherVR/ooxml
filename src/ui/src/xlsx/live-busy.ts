// Whether the user is in the middle of something that a change under their hands would break.
import { hasDetachedVbaEdits } from 'ooxml-core/xlsx';
import { currentContextMenu } from './context-menu/menu';
import type { EditorCore } from './editor-core';
import { isSaving } from './editor-files';
import { macrosIdle } from './macro-turns';

/** Everything that is open over the workbook and refers to it. A cell's tip does not count. */
const OVERLAYS = [
	'office-ui-dialog[open]',
	'office-ui-message-dialog',
	'office-ui-save-conflict',
	'office-ui-vba-msgbox',
	'office-ui-vba-inputbox',
	'.ribbon-popover',
	'.xg-popup:not(.xg-tip)',
].join();

export function watchUse(core: EditorCore) {
	const { host } = core;
	const events = new AbortController();
	const options = { signal: events.signal, capture: true, passive: true };
	const page = host.ownerDocument;
	let isPressed = false;
	let isComposing = false;
	const released = () => (isPressed = false);
	const composed = () => (isComposing = false);
	host.addEventListener('pointerdown', () => (isPressed = true), options);
	page.addEventListener('pointerup', released, options);
	page.addEventListener('pointercancel', released, options);
	// The release can happen where the page does not hear of it.
	page.addEventListener('pointermove', ({ buttons }) => buttons || released(), options);
	host.addEventListener('compositionstart', () => (isComposing = true), options);
	page.addEventListener('compositionend', composed, options);
	host.addEventListener('focusout', composed, options);

	/** Text typed next to the grid that is not in the workbook yet, such as a comment. */
	const hasDraft = () => {
		const field = host.shadowRoot?.activeElement;
		if (!field) return false;
		if (field.closest('.xpl-root')) return field.matches('input, textarea, [contenteditable]');
		return (
			field.matches('textarea, [contenteditable]') &&
			!field.closest('.xg-root') &&
			!!((field as Partial<HTMLTextAreaElement>).value ?? field.textContent)
		);
	};
	return {
		isBusy: (): boolean =>
			isPressed ||
			isComposing ||
			core.loading ||
			isSaving(core) ||
			!!macrosIdle(core) ||
			!!core.ctx.grid()?.isEditing() ||
			// Only the VBA editor has these edits, so no other version can be shown with them.
			core.vba.hasProjectChanges ||
			(!!core.workbook && hasDetachedVbaEdits(core.workbook)) ||
			!!currentContextMenu(core.ctx) ||
			!!host.shadowRoot?.querySelector(OVERLAYS) ||
			hasDraft(),
		stop: () => events.abort(),
	};
}
