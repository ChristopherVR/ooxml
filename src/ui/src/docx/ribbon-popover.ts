import { localeOf, translate } from './localization';
import { swatchColor } from 'ooxml-core/docx/ui';
import { composedWithin } from '../composed';
import { centreInList, hideFromTopLayer, placePopover, showInTopLayer } from '../ribbon/top-layer';

let close: (() => void) | undefined;
let popoverIds = 0;
let open: HTMLElement | undefined;

/** Closes whichever ribbon popover is open, or only one inside `scope`. */
export function closeRibbonPopover(scope?: Node): void {
	if (!scope || composedWithin(open, scope)) close?.();
}

/** The focused element of `root` (a shadow root or the document). */
function activeIn(root: Node): Element | null {
	return root instanceof ShadowRoot ? root.activeElement : document.activeElement;
}

/** Gives focus back to the control that opened a popover. */
function focusAnchor(anchor: HTMLElement, expanded: HTMLElement): void {
	if (expanded instanceof HTMLSelectElement) expanded.focus({ preventScroll: true });
	else if (anchor instanceof HTMLButtonElement) anchor.focus({ preventScroll: true });
	else anchor.querySelector('input')?.focus({ preventScroll: true });
}

/**
 * Shows `pop` under `anchor` and wires dismissal: Escape, a pointer press elsewhere, or `close()`.
 * Fixed positioning keeps it clear of the ribbon's overflow clipping. Returns false (and closes) when
 * the same anchor was already open, so the caret works as a toggle. Escape gives focus back to the
 * anchor unless `escaped` places it itself and returns true. `closed` runs
 * once, however it closes.
 */
export function mountPopover(
	anchor: HTMLElement,
	pop: HTMLElement,
	expanded: HTMLElement,
	align: 'start' | 'end' = 'start',
	escaped?: () => boolean,
	closed?: () => void,
): boolean {
	const wasOpen = expanded.getAttribute('aria-expanded') === 'true';
	close?.();
	if (wasOpen) return false;
	const box = anchor.getBoundingClientRect();
	pop.style.left = `${Math.max(4, box.left)}px`;
	pop.style.top = `${box.bottom + 2}px`;
	const root = anchor.getRootNode();
	(root instanceof ShadowRoot ? root : document.body).append(pop);
	showInTopLayer(pop);
	placePopover(pop, box, align);
	const wasExpanded = expanded.getAttribute('aria-expanded');
	expanded.setAttribute('aria-expanded', 'true');
	pop.id ||= `ribbon-popover-${++popoverIds}`;
	expanded.setAttribute('aria-controls', pop.id);
	open = pop;
	const outside = (event: Event) => {
		if (!event.composedPath().includes(pop) && !event.composedPath().includes(anchor)) close?.();
	};
	// Escape closes this popover only: a folded group's panel or the document keeps it.
	const escape = (event: KeyboardEvent) => {
		if (event.key !== 'Escape') return;
		event.preventDefault();
		event.stopPropagation();
		close?.();
		if (!escaped?.()) focusAnchor(anchor, expanded);
	};
	// Its anchor moves when the window resizes (a group may fold), so it closes rather than float.
	const resized = () => {
		const restore = composedWithin(activeIn(root) ?? undefined, pop);
		close?.();
		if (restore && anchor.isConnected) focusAnchor(anchor, expanded);
	};
	document.addEventListener('pointerdown', outside, true);
	document.addEventListener('keydown', escape, true);
	window.addEventListener('resize', resized);
	close = () => {
		document.removeEventListener('pointerdown', outside, true);
		document.removeEventListener('keydown', escape, true);
		window.removeEventListener('resize', resized);
		hideFromTopLayer(pop);
		pop.remove();
		if (wasExpanded === null) expanded.removeAttribute('aria-expanded');
		else expanded.setAttribute('aria-expanded', wasExpanded);
		expanded.removeAttribute('aria-controls');
		close = open = undefined;
		closed?.();
	};
	return true;
}

/** Opens a swatch grid under the caret button `anchor`. */
export function openSwatchPopover(
	anchor: HTMLElement,
	choices: Array<[string, string]>,
	choose: (value: string) => void,
): void {
	const locale = localeOf(anchor);
	const pop = document.createElement('div');
	pop.className = 'ribbon-popover';
	pop.setAttribute('role', 'menu');
	for (const [value, name] of choices) {
		const item = document.createElement('button');
		item.type = 'button';
		item.setAttribute('role', 'menuitem');
		const label = translate(locale, name as never);
		item.setAttribute('aria-label', label);
		item.title = label;
		item.className = value === 'none' ? 'swatch swatch-none' : 'swatch';
		item.style.setProperty('--swatch', swatchColor(value));
		item.addEventListener('mousedown', (event) => event.preventDefault());
		item.addEventListener('click', () => {
			close?.();
			choose(value);
		});
		pop.append(item);
	}
	const box = anchor.getBoundingClientRect();
	mountPopover(anchor, pop, anchor);
	pop.style.left = `${Math.max(4, box.left - 60)}px`;
}

/**
 * Opens a scrolling list of `items` under a combo box, with `current` (an entry, or its index when
 * entries can repeat) marked and scrolled into view. Up/Down move through the entries, Enter
 * chooses, Escape closes. `preview` sets each entry in its own font face. `choose` gets the entry
 * and its index. `escaped` is `mountPopover`'s.
 */
export function openListPopover(
	anchor: HTMLElement,
	items: readonly string[],
	current: string | number,
	preview: boolean,
	choose: (value: string, index: number) => void,
	escaped?: () => boolean,
): void {
	const pop = document.createElement('div');
	pop.className = 'ribbon-popover ribbon-list';
	pop.setAttribute('role', 'listbox');
	const buttons = items.map((value, index) => {
		const item = document.createElement('button');
		item.type = 'button';
		item.setAttribute('role', 'option');
		item.textContent = value;
		item.setAttribute(
			'aria-selected',
			String(typeof current === 'number' ? index === current : value === current),
		);
		if (preview) item.style.fontFamily = `"${value}", sans-serif`;
		item.addEventListener('mousedown', (event) => event.preventDefault());
		item.addEventListener('click', () => {
			close?.();
			choose(value, index);
		});
		item.addEventListener('keydown', (event) => {
			const at = buttons.indexOf(item);
			const next =
				event.key === 'ArrowDown' ? at + 1 : event.key === 'ArrowUp' ? at - 1 : Number.NaN;
			if (Number.isNaN(next)) return;
			event.preventDefault();
			buttons[(next + buttons.length) % buttons.length]?.focus();
		});
		pop.append(item);
		return item;
	});
	// A plain list (font sizes) is as wide as its box, as Word's is; a font preview list stays wide.
	if (!preview) pop.style.minWidth = `${anchor.getBoundingClientRect().width}px`;
	if (!mountPopover(anchor, pop, anchor.querySelector('input') ?? anchor, 'start', escaped)) return;
	const selected = buttons.find((item) => item.getAttribute('aria-selected') === 'true');
	const target = selected ?? buttons[0];
	if (target) {
		centreInList(pop, target);
		target.focus({ preventScroll: true });
	}
}
