/**
 * Keyboard focus in a slide rail. PowerPoint keeps focus on the selected
 * thumbnail as the user pages through slides; a virtual window removes the
 * row that held focus once it scrolls out, which dropped focus to the page
 * and stopped keyboard paging in the rail.
 */

/**
 * Only a bare Enter inserts a new slide after the focused thumbnail. Chords
 * such as Command+Return must bubble to the presentation shortcuts unchanged.
 */
export function isSlideRailInsertKey(
	event: Pick<
		KeyboardEvent,
		'key' | 'ctrlKey' | 'altKey' | 'metaKey' | 'shiftKey' | 'defaultPrevented'
	>,
): boolean {
	return (
		event.key === 'Enter' &&
		!event.defaultPrevented &&
		!event.ctrlKey &&
		!event.altKey &&
		!event.metaKey &&
		!event.shiftKey
	);
}

const RAIL = '[data-pptx-chrome="slide-list"]';
/** The rail of each document that keyboard focus last entered. */
const lastRail = new WeakMap<Document, Element>();

/**
 * Notes which rail focus enters. A render that removes the focused row (an
 * undone New Slide, a rebuilt rail) drops focus to the page without focus
 * landing anywhere else, so the rail keeps it until focus or a press goes
 * elsewhere.
 */
function noteRail(event: Event): void {
	const doc = event.currentTarget as Document;
	const target = event.composedPath()[0] as Element | undefined;
	const rail = target?.closest?.(RAIL);
	if (rail) {
		lastRail.set(doc, rail);
	} else {
		lastRail.delete(doc);
	}
}

/**
 * Listens on the document. Adding the same listener again does nothing, so this asks each time
 * instead of remembering the document: a page that removed its listeners is tracked again.
 */
function track(doc: Document): void {
	doc.addEventListener('focusin', noteRail, true);
	doc.addEventListener('pointerdown', noteRail, true);
}

/**
 * True when keyboard focus is inside the rail list, or was until a render
 * removed the row that held it.
 */
export function railHasFocus(list: Element | null | undefined): boolean {
	if (!list) {
		return false;
	}
	const doc = list.ownerDocument;
	track(doc);
	const active = doc.activeElement;
	if (active && list.contains(active)) {
		return true;
	}
	return (!active || active === doc.body) && lastRail.get(doc) === list;
}

/**
 * Whether the rail has to scroll to the current slide: true once for each new `key` (the current
 * slide's index and what decides where its row is). A change of the deck alone, such as an edit or
 * the rest of a long deck arriving, leaves a rail the user has scrolled where it is.
 */
export function createRailFollow(): (...key: readonly unknown[]) => boolean {
	let followed: readonly unknown[] | undefined;
	return (...key) => {
		const isDue =
			followed?.length !== key.length || key.some((part, index) => part !== followed?.[index]);
		followed = key;
		return isDue;
	};
}

/** Move focus to the current slide's row, without scrolling the rail. */
export function focusCurrentRow(list: Element | null | undefined): void {
	const row = list?.querySelector<HTMLElement>(
		'[data-pptx-chrome="slide-row"][aria-current="true"]',
	);
	if (row && row.ownerDocument.activeElement !== row) {
		row.focus({ preventScroll: true });
	}
}
