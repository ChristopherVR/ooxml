/**
 * Helpers for the products' ribbon popovers, which place themselves with viewport coordinates
 * (`position: fixed` and the anchor's client rectangle).
 */

/**
 * Lifts `pop` into the top layer where the browser supports popovers, so its fixed coordinates
 * are the viewport's even when a host ancestor has a transform, filter or layout containment that
 * would otherwise become its containing block and offset it. Call after `pop` is connected and
 * before measuring it. Browsers without popovers keep the plain fixed element.
 */
export function showInTopLayer(pop: HTMLElement): void {
	if (typeof pop.showPopover !== 'function') return;
	pop.popover = 'manual';
	pop.showPopover();
}

/** Takes `pop` out of the top layer (if it is there) before it is removed. */
export function hideFromTopLayer(pop: HTMLElement): void {
	if (pop.matches?.(':popover-open')) pop.hidePopover();
}

/** Scrolls `item` to the middle of `list` without moving any scrollable ancestor of the list. */
export function centreInList(list: HTMLElement, item: HTMLElement): void {
	list.scrollTop = Math.max(0, item.offsetTop - (list.clientHeight - item.offsetHeight) / 2);
}

/** Space kept between a placed popover and the window edges, and between it and its anchor. */
const EDGE = 8;
const GAP = 2;

/**
 * Places `pop` (connected, `position: fixed`) under the anchor rectangle `box`, or above it when
 * the window has more room there, and caps its height to the room on that side so a tall list or
 * gallery scrolls instead of running off the window. Horizontally it starts at the anchor's left
 * edge (`end`: ends at its right edge) and is kept on screen.
 */
export function placePopover(
	pop: HTMLElement,
	box: DOMRect,
	align: 'start' | 'end' = 'start',
): void {
	const view = pop.ownerDocument.defaultView;
	const width = view?.innerWidth ?? 1024;
	const height = view?.innerHeight ?? 768;
	// Measure at the stylesheet's own cap, so a popover placed before can grow again.
	pop.style.maxHeight = '';
	const preferred = pop.offsetHeight;
	const below = Math.max(0, height - box.bottom - GAP - EDGE);
	const above = Math.max(0, box.top - GAP - EDGE);
	const flip = preferred > below && above > below;
	const room = flip ? above : below;
	if (preferred > room) {
		pop.style.maxHeight = `${room}px`;
		// `max-height` leaves out padding and borders unless the box is sized as `border-box`.
		const excess = pop.offsetHeight - room;
		if (excess > 0) pop.style.maxHeight = `${Math.max(0, room - excess)}px`;
		if (view?.getComputedStyle(pop).overflowY === 'visible') pop.style.overflowY = 'auto';
	}
	const placed = Math.min(pop.offsetHeight, room);
	pop.style.top = `${flip ? Math.max(EDGE, box.top - GAP - placed) : box.bottom + GAP}px`;
	const start = align === 'end' ? box.right - pop.offsetWidth : box.left;
	pop.style.left = `${Math.max(4, Math.min(start, width - pop.offsetWidth - EDGE))}px`;
}
