import { defineMessageBar, type OfficeUiMessageBar } from './message-bar';

/** Time for a screen reader to notice the empty live region before its text arrives. */
const ANNOUNCE_MS = 50;

/**
 * Shows `message` in the message bar of `slot`, an element under the ribbon. The bar stays until the
 * user closes it or `clearNoticeBar` runs, and there is one: an open bar takes the new message. Text
 * arrives translated.
 */
export function showNoticeBar(slot: HTMLElement, message: string, closeLabel: string): void {
	const state = { kind: 'info' as const, title: '', message, closeLabel };
	const open = slot.querySelector<OfficeUiMessageBar>('office-ui-message-bar');
	if (open) {
		open.state = state;
		return;
	}
	defineMessageBar();
	const bar = slot.ownerDocument.createElement('office-ui-message-bar') as OfficeUiMessageBar;
	bar.state = { ...state, message: '' };
	bar.addEventListener('office-message-bar-request', () => bar.remove());
	slot.replaceChildren(bar);
	setTimeout(() => {
		if (!bar.state.message) bar.state = state;
	}, ANNOUNCE_MS);
}

/** Takes the bar away with the document it was about. */
export const clearNoticeBar = (slot: HTMLElement): void => slot.replaceChildren();
