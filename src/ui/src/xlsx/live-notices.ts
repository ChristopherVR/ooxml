// What live changes tell apart from the title bar: a notice under the ribbon while a state needs
// words, and to screen readers that the workbook was updated.
import type { LiveStatus } from '../files/live-document';
import type { LiveText } from '../files/live-text';
import { clearNoticeBar, showNoticeBar } from '../notices/notice-bar';

/** The least time between two announcements. */
const ANNOUNCE_MS = 6_000;
/** A reader notices an emptied region before it is filled with the same words again. */
const REFILL_MS = 60;

export function createLiveNotices(
	root: ShadowRoot,
	anchor: Element | undefined,
	close: () => string,
) {
	const doc = root.ownerDocument;
	const slot = doc.createElement('div');
	slot.dataset.liveNotice = '';
	anchor?.after(slot);
	const spoken = doc.createElement('div');
	spoken.dataset.liveUpdates = '';
	spoken.setAttribute('role', 'status');
	spoken.style.cssText =
		'position:absolute;width:1px;height:1px;overflow:hidden;clip-path:inset(50%);white-space:nowrap';
	root.append(spoken);
	let shown: string | undefined;
	let timer: ReturnType<typeof setTimeout> | undefined;
	let last = 0;
	return {
		update(status: LiveStatus, text: LiveText): void {
			// While it tries again, the notice about the last try stays.
			if (status.state === 'saving' || status.state === 'receiving') return;
			const notice = text.notice(status);
			// Once closed by the user it stays closed until there is another one.
			if (notice === shown) return;
			shown = notice;
			slot.lang = text.lang;
			if (notice) showNoticeBar(slot, notice, close());
			else clearNoticeBar(slot);
		},
		/** Politely, and once for several versions in a row. */
		announce({ lang, t: liveWord }: LiveText): void {
			spoken.textContent = '';
			spoken.lang = lang;
			timer ??= setTimeout(
				() => {
					timer = undefined;
					last = Date.now();
					spoken.textContent = liveWord('updated');
				},
				Math.max(REFILL_MS, last + ANNOUNCE_MS - Date.now()),
			);
		},
		remove(): void {
			clearTimeout(timer);
			slot.remove();
			spoken.remove();
		},
	};
}
