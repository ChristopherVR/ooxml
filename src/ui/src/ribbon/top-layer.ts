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
