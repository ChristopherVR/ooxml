/**
 * Review > Hide Ink: a view setting of one editor, kept as an attribute on its root. The chrome
 * sheet hides the ink of the editing canvas (`editor-chrome/ink-visibility-css.ts`); the deck, the
 * thumbnails, a slide show, an export and a print keep it.
 *
 * @module render/ink-visibility
 */
const EDITOR = '[data-pptx-editor-chrome]';
const DRAW_TAB = '[data-ribbon-group^="draw."]';

export const HIDE_INK_ATTRIBUTE = 'data-pptx-hide-ink';
/** Marks an ink element for a binding whose elements have no ink class of their own. */
export const INK_ATTRIBUTE = 'data-pptx-ink';
/** Sent on the editor root after the setting changed. */
export const INK_VISIBILITY_EVENT = 'pptx-ink-visibility';

export const editorRootOf = (element: Element): Element | null => element.closest(EDITOR);

export const inkHidden = (element: Element): boolean =>
	editorRootOf(element)?.hasAttribute(HIDE_INK_ATTRIBUTE) ?? false;

/** Using the Draw tab shows the ink again: a new stroke would otherwise vanish as it ends. */
function showForDrawing(event: Event): void {
	const root = event.currentTarget as Element;
	// Parts of the Draw tab live in shadow trees, which `event.target` does not name.
	if (event.composedPath().some((node) => node instanceof Element && node.matches(DRAW_TAB)))
		setInkHidden(root, false);
}

export function setInkHidden(element: Element, hidden: boolean): void {
	const root = editorRootOf(element);
	if (!root || root.hasAttribute(HIDE_INK_ATTRIBUTE) === hidden) return;
	root.toggleAttribute(HIDE_INK_ATTRIBUTE, hidden);
	if (hidden) root.addEventListener('click', showForDrawing, true);
	else root.removeEventListener('click', showForDrawing, true);
	root.dispatchEvent(new Event(INK_VISIBILITY_EVENT));
}
