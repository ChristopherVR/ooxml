/** What live changes tell the user beside the title bar: a bar under the ribbon, and a word to
 * screen readers when the slides changed by themselves. */
import type { LiveStatus } from '../../files/live-document';
import type { LiveText } from '../../files/live-text';
import { showNoticeBar } from '../../notices/notice-bar';

/** Someone who writes all the time must not keep a screen reader talking. */
const ANNOUNCE_MS = 5_000;
const HIDDEN =
	'position:absolute;width:1px;height:1px;margin:-1px;overflow:hidden;clip-path:inset(50%);white-space:nowrap';

export interface LiveNotice {
	update(status: LiveStatus): void;
	/** A version by others is on screen now. */
	shown(): void;
	remove(): void;
}

export function createLiveNotice(options: {
	/** The element to show the bar after. */
	after: () => Element | null;
	root: () => HTMLElement | null;
	text: LiveText;
	closeLabel: () => string;
}): LiveNotice {
	const { text } = options;
	let bar: HTMLElement | undefined;
	let region: HTMLElement | undefined;
	let message: string | undefined;
	let announced = 0;
	let timer: ReturnType<typeof setTimeout> | undefined;

	const element = (): HTMLElement => {
		const made = document.createElement('div');
		made.lang = text.lang;
		return made;
	};
	const live = (): HTMLElement | undefined => {
		if (region?.isConnected) return region;
		const root = options.root();
		if (!root) return undefined;
		region = element();
		region.setAttribute('data-live-changes', '');
		region.setAttribute('aria-live', 'polite');
		region.style.cssText = HIDDEN;
		root.append(region);
		return region;
	};
	const announce = (): void => {
		timer = undefined;
		announced = Date.now();
		const target = live();
		if (!target) return;
		// The same words again are only read when they arrive anew.
		target.textContent = '';
		timer = setTimeout(() => {
			timer = undefined;
			target.textContent = text.t('updated');
		}, 50);
	};
	const removeBar = (): void => {
		bar?.remove();
		bar = undefined;
	};
	live();
	return {
		update(status) {
			const next = text.notice(status);
			// A save or a look for changes in between is no news, and a bar the user closed stays closed.
			if (next === undefined && (status.state === 'saving' || status.state === 'receiving')) return;
			if (next === message) return;
			message = next;
			if (next === undefined) return removeBar();
			const anchor = options.after();
			if (!bar?.isConnected) {
				if (!anchor) return;
				bar = element();
				bar.setAttribute('data-live-notice', '');
				anchor.after(bar);
			}
			showNoticeBar(bar, next, options.closeLabel());
		},
		shown() {
			if (timer !== undefined) return;
			const wait = announced + ANNOUNCE_MS - Date.now();
			if (wait <= 0) announce();
			else timer = setTimeout(announce, wait);
		},
		remove() {
			clearTimeout(timer);
			removeBar();
			region?.remove();
		},
	};
}
