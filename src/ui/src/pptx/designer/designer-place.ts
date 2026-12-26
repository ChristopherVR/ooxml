/**
 * The Design Ideas pane among the other panes of the editor: it takes the place of the task pane
 * and the Format pane while it is open, and makes room for one that opens after it.
 *
 * @module designer/designer-place
 */
import { BODY_SLOT_ATTRIBUTE } from '../render/editor-chrome/chrome-state';
import { attachThemeEditorDock } from '../web-components/theme-editor-dock';

const WIDE = '(min-width: 768px)';

/** Calls `onOpened` when another task pane opens in the editor body that holds `pane`. */
export function watchOtherPanes(pane: Element, onOpened: () => void): () => void {
	const body = pane.parentElement;
	if (!body || typeof MutationObserver === 'undefined') return () => {};
	/** What each open pane says it is; one slot may hold several. */
	const others = (): Map<Element, string> =>
		new Map(
			[...body.children].flatMap((slot): [Element, string][] => {
				const tokens = slot.getAttribute(BODY_SLOT_ATTRIBUTE) ?? '';
				return slot !== pane && /\bpane\b/u.test(tokens) ? [[slot, tokens]] : [];
			}),
		);
	let known = others();
	const observer = new MutationObserver(() => {
		const now = others();
		const isNew = [...now].some(([slot, tokens]) => tokens.length > (known.get(slot)?.length ?? 0));
		known = now;
		if (isNew) onOpened();
	});
	observer.observe(body, {
		childList: true,
		subtree: true,
		attributes: true,
		attributeFilter: [BODY_SLOT_ATTRIBUTE],
	});
	return () => observer.disconnect();
}

/** On a narrow screen the pane is a sheet above the bottom bar; else the chrome sheet docks it. */
export function attachNarrowSheet(pane: HTMLElement): () => void {
	const wide = matchMedia(WIDE);
	let undock: (() => void) | undefined;
	const sync = (): void => {
		undock?.();
		undock = wide.matches ? undefined : attachThemeEditorDock(pane, { phoneSheet: true });
		if (!wide.matches) return;
		for (const name of ['left', 'top', 'width', 'height', 'z-index'])
			pane.style.removeProperty(name);
	};
	sync();
	wide.addEventListener('change', sync);
	return () => {
		wide.removeEventListener('change', sync);
		undock?.();
	};
}
