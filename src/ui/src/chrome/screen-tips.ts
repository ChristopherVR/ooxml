import {
	accessibilityPreferences,
	type AccessibilityPreferences,
} from './accessibility-preferences';

/** The brackets at the end of a line of a tip: a shortcut, or another remark. */
const BRACKETS = / ?\(([^()\n]+)\)(?=\n|$)/g;
const isShortcut = (text: string): boolean => /\S\+\S/.test(text) || /^F\d{1,2}$/.test(text);

/** `Bold (Ctrl+B)` without its shortcut. */
const withoutShortcut = (tip: string): string =>
	tip.replace(BRACKETS, (brackets, text: string) => (isShortcut(text) ? '' : brackets));

type TipSettings = Pick<AccessibilityPreferences, 'screenTipStyle' | 'screenTipShortcuts'>;

/** A command's tip (its name, its shortcut, then a line about it) as the settings ask for it. */
export function styleScreenTip(tip: string, settings: TipSettings): string {
	if (settings.screenTipStyle === 'off') return '';
	const styled = settings.screenTipStyle === 'plain' ? tip.split('\n', 1)[0]! : tip;
	return settings.screenTipShortcuts ? styled : withoutShortcut(styled);
}

/** An unavailable command says why in its tip; that explanation is never taken away. */
const isUnavailable = (element: Element): boolean =>
	element.matches('[disabled], [aria-disabled="true"], [aria-description]');

/** Whether the tip is all that names the element (an icon button). */
const isNamedByTip = (element: Element): boolean =>
	!element.hasAttribute('aria-label') &&
	!element.hasAttribute('aria-labelledby') &&
	!element.textContent?.trim();

/**
 * Makes the tips of everything in `root` follow File > Options > Accessibility. The browser draws a
 * tip from `title` when the pointer rests, so a tip is restyled while the pointer is over it and
 * put back after: the controls keep writing their full text and need not know.
 */
export function followScreenTips(root: HTMLElement): () => void {
	const held = new Map<Element, { full: string; shown: string; isLabelled: boolean }>();
	const release = (isOver: (element: Element) => boolean = () => false) => {
		for (const [element, tip] of held) {
			if (isOver(element)) continue;
			held.delete(element);
			// Rewritten by its control meanwhile: that is the newer text.
			if (element.getAttribute('title') === tip.shown) element.setAttribute('title', tip.full);
			if (tip.isLabelled) element.removeAttribute('aria-label');
		}
	};
	let last: EventTarget | undefined;
	const over = (event: Event) => {
		const path = event.composedPath();
		if (event.type === 'pointermove' && path[0] === last) return;
		last = path[0];
		release((element) => path.includes(element));
		const settings = accessibilityPreferences();
		for (const element of path) {
			if (element === root.parentNode) return;
			if (!(element instanceof Element) || held.has(element) || isUnavailable(element)) continue;
			const full = element.getAttribute('title');
			if (!full) continue;
			const shown = styleScreenTip(full, settings);
			if (shown === full) continue;
			const isLabelled = !shown && isNamedByTip(element);
			if (isLabelled) element.setAttribute('aria-label', full.split('\n', 1)[0]!);
			element.setAttribute('title', shown);
			held.set(element, { full, shown, isLabelled });
		}
	};
	const leave = () => {
		last = undefined;
		release();
	};
	root.addEventListener('pointerover', over);
	// `pointerover` between two controls of one shadow root never leaves that root.
	root.addEventListener('pointermove', over, { passive: true });
	root.addEventListener('pointerleave', leave);
	return () => {
		root.removeEventListener('pointerover', over);
		root.removeEventListener('pointermove', over);
		root.removeEventListener('pointerleave', leave);
		release();
	};
}
