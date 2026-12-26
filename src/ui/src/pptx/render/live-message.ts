/** A message for screen readers that is not on screen, in a live region of the editor. */
export interface LiveMessage {
	say(text: string): void;
	remove(): void;
}

const HIDDEN =
	'position:absolute;width:1px;height:1px;margin:-1px;overflow:hidden;clip-path:inset(50%);white-space:nowrap';
/** Text put into a new region at once, or the same words again, would not be read. */
const SETTLE_MS = 50;

/** `name` marks the region (`data-pptx-live-message`), which is made with the first message. */
export function createLiveMessage(
	root: () => HTMLElement | null | undefined,
	name: string,
): LiveMessage {
	let region: HTMLElement | undefined;
	let timer: ReturnType<typeof setTimeout> | undefined;
	return {
		say(text) {
			const parent = root();
			if (!parent) return;
			if (!region || !parent.contains(region)) {
				region?.remove();
				region = parent.ownerDocument.createElement('div');
				region.dataset['pptxLiveMessage'] = name;
				region.setAttribute('role', 'status');
				region.style.cssText = HIDDEN;
				parent.append(region);
			}
			const target = region;
			target.textContent = '';
			clearTimeout(timer);
			timer = setTimeout(() => (target.textContent = text), SETTLE_MS);
		},
		remove() {
			clearTimeout(timer);
			region?.remove();
			region = undefined;
		},
	};
}
