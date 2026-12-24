import { deepActiveElement } from '../composed';

/** What opens over the drawing and holds a choice that is about the drawing as it is. */
const OPEN = 'office-ui-dialog[open], office-ui-context-menu[data-open]';
const IN_MENU = '[role="menu"], [role="listbox"], [role="dialog"]';
const TEXT = 'input, textarea, [contenteditable=""], [contenteditable="true"]';
/** Typing here asks for something; it changes nothing in the drawing. */
const SEARCH = 'office-ui-find-bar, office-ui-title-bar, office-ui-command-search';

/** A field that was left alone this long after typing holds nothing up. */
const TYPING_MS = 30_000;

/** The elements from `node` outwards, through shadow roots. */
function* outwards(node: Element | null): Generator<Element> {
	for (let at: Node | null | undefined = node; at;) {
		if (at instanceof Element) yield at;
		at = at.parentNode ?? (at as Partial<ShadowRoot>).host;
	}
}

/** The File view covers the drawing, but nothing in it holds a place of the drawing. */
const isFileView = (element: Element): boolean =>
	(element.getRootNode() as Partial<ShadowRoot>).host?.localName === 'office-ui-backstage';

/** A dialog in `scope` or in the shadow of one of its elements. */
function hasDialog(scope: ParentNode, elements: Iterable<Element>): boolean {
	if (scope.querySelector(OPEN)) return true;
	for (const element of elements) if (element.shadowRoot?.querySelector(OPEN)) return true;
	return false;
}

/**
 * Notices what the user is in the middle of anywhere in the viewer: a held pointer (a move, resize
 * or drawing gesture), something dragged from a pane, text typed into a field and not entered yet,
 * composed text, an open dialog or menu.
 */
export function watchActivity(root: ShadowRoot): { isActive(): boolean; stop(): void } {
	const doc = root.ownerDocument;
	const view = doc.defaultView;
	const events = new (view?.AbortController ?? AbortController)();
	const pointers = new Set<number>();
	let isDragging = false;
	let isComposing = false;
	let typed: { field: Element; at: number } | undefined;
	const on = (target: EventTarget, names: readonly string[], run: (event: Event) => void): void => {
		for (const name of names)
			target.addEventListener(name, run, { signal: events.signal, capture: true, passive: true });
	};
	const pointer = (event: Event) => (event as PointerEvent).pointerId;
	on(root, ['pointerdown'], (event) => void pointers.add(pointer(event)));
	// It can be let go outside of the viewer, or of the window.
	on(view ?? doc, ['pointerup', 'pointercancel'], (event) => void pointers.delete(pointer(event)));
	// Neither is certain to end with its own event.
	on(view ?? doc, ['pointermove'], (event) => {
		isDragging = false;
		if (!(event as PointerEvent).buttons) pointers.delete(pointer(event));
	});
	on(root, ['dragstart'], () => (isDragging = true));
	on(view ?? doc, ['dragend', 'drop'], () => (isDragging = false));
	on(root, ['compositionstart'], () => (isComposing = true));
	on(root, ['compositionend'], () => (isComposing = false));
	on(root, ['input'], (event) => {
		const field = event.composedPath()[0];
		if (!(field instanceof Element) || !field.matches(TEXT)) return;
		if ([...outwards(field)].some((element) => element.matches(SEARCH))) return;
		typed = { field, at: Date.now() };
	});
	on(root, ['change', 'focusout'], () => {
		typed = undefined;
		isComposing = false;
	});
	on(root, ['keydown'], (event) => {
		if (['Enter', 'Escape'].includes((event as KeyboardEvent).key)) typed = undefined;
	});
	return {
		isActive() {
			if (pointers.size || isDragging || isComposing) return true;
			if (typed?.field.isConnected && Date.now() - typed.at < TYPING_MS) return true;
			for (const element of outwards(deepActiveElement(root)))
				if (element.matches(IN_MENU) && !isFileView(element)) return true;
			return hasDialog(root, root.querySelectorAll('*')) || hasDialog(doc, doc.body.children);
		},
		stop: () => events.abort(),
	};
}
