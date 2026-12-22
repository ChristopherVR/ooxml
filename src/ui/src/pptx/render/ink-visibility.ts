/**
 * Review > Hide Ink: a view setting of one editor, kept as an attribute on its root. The chrome
 * sheet hides the ink of the editing canvas (`editor-chrome/ink-visibility-css.ts`); the deck, the
 * thumbnails and a slide show keep it. An export or a raster print may capture that very canvas, so
 * each capture runs inside {@link withInkShown}.
 *
 * @module render/ink-visibility
 */
const EDITOR = '[data-pptx-editor-chrome]';
const DRAW_TAB = '[data-ribbon-group^="draw."]';

export const HIDE_INK_ATTRIBUTE = 'data-pptx-hide-ink';
/** On the editor root while its canvas is captured, with the number of captures in progress. */
export const INK_CAPTURE_ATTRIBUTE = 'data-pptx-ink-capture';
/** Marks an ink element for a binding whose elements have no ink class of their own. */
export const INK_ATTRIBUTE = 'data-pptx-ink';
/** Sent on the editor root after the setting changed. */
export const INK_VISIBILITY_EVENT = 'pptx-ink-visibility';

export const editorRootOf = (element: Element): Element | null => element.closest(EDITOR);

export const inkHidden = (element: Element): boolean =>
	editorRootOf(element)?.hasAttribute(HIDE_INK_ATTRIBUTE) ?? false;

const isThenable = (value: unknown): value is PromiseLike<unknown> =>
	typeof (value as { then?: unknown } | null | undefined)?.then === 'function';

/**
 * Run a capture of `element` with the ink of its editor drawn, whatever Hide Ink says. The setting
 * itself stays as it is, and the count on the root lets captures overlap: the last one to end, also
 * by an error, hides the ink again.
 */
export function withInkShown<T>(element: Element, run: () => T): T {
	const root = editorRootOf(element);
	if (!root) return run();
	const count = (step: 1 | -1): void => {
		const captures = Number(root.getAttribute(INK_CAPTURE_ATTRIBUTE)) + step;
		if (captures > 0) root.setAttribute(INK_CAPTURE_ATTRIBUTE, String(captures));
		else root.removeAttribute(INK_CAPTURE_ATTRIBUTE);
	};
	let pending = false;
	count(1);
	try {
		const result = run();
		// Not `instanceof Promise`: zone.js (Angular) replaces the global one, and an async function
		// still returns a native one.
		if (!isThenable(result)) return result;
		pending = true;
		return Promise.resolve(result).finally(() => count(-1)) as T;
	} finally {
		if (!pending) count(-1);
	}
}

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
