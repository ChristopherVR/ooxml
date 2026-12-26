/**
 * Whether the user is in the middle of something that a change of the deck, or a save, would
 * disturb, as far as the page can tell: every binding shows these things the same way.
 */
import { INLINE_EDITOR_SELECTOR } from '../render/context-menu-target';

const isShown = (element: Element): boolean =>
	typeof element.checkVisibility !== 'function' || element.checkVisibility();

/** The first visible match below `root`, also inside components. */
function finds(root: ParentNode, selector: string): boolean {
	if ([...root.querySelectorAll(selector)].some(isShown)) return true;
	for (const element of root.querySelectorAll('*'))
		// A dialog or menu component that is closed shows nothing, whatever it keeps ready.
		if (
			element.shadowRoot &&
			(element as { open?: unknown }).open !== false &&
			finds(element.shadowRoot, selector)
		)
			return true;
	return false;
}

/** Whether a dialog is open that has to be answered first. */
export const hasOpenDialog = ({ body }: Document): boolean =>
	finds(body, '[aria-modal="true"], dialog[open]');

/** The focused element, also inside components. */
function focused(document: Document): Element | null {
	let element = document.activeElement;
	while (element?.shadowRoot?.activeElement) element = element.shadowRoot.activeElement;
	return element;
}

export interface EditorActivity {
	isBusy(): boolean;
	/** Stops listening. */
	stop(): void;
}

/** Follows what happens in the viewer below `root()`, which may be rendered again. */
export function followEditor(root: () => HTMLElement | null): EditorActivity {
	const page = globalThis.document;
	/** Pointers that went down in the viewer: a drag, a resize or a drawing. */
	const held = new Set<number>();
	let isComposing = false;
	const isInside = (event: Event) => event.composedPath().includes(root() as EventTarget);
	const listeners: Record<string, (event: Event) => void> = {
		pointerdown: (event) => {
			// Another first press means the end of the last one was missed, over a frame, say.
			if ((event as PointerEvent).isPrimary) held.clear();
			if (isInside(event)) held.add((event as PointerEvent).pointerId);
		},
		pointerup: (event) => held.delete((event as PointerEvent).pointerId),
		pointercancel: (event) => held.delete((event as PointerEvent).pointerId),
		// Released where the page was not told of it, outside the window.
		pointermove: (event) => {
			const { buttons, pointerId } = event as PointerEvent;
			if (!buttons) held.delete(pointerId);
		},
		compositionstart: (event) => {
			isComposing = isInside(event);
		},
		compositionend: () => {
			isComposing = false;
		},
	};
	for (const [type, listener] of Object.entries(listeners))
		page.addEventListener(type, listener, true);
	return {
		isBusy() {
			const element = root();
			if (!element || isComposing || held.size > 0) return true;
			return (
				!!element.querySelector(INLINE_EDITOR_SELECTOR) ||
				!!focused(page)?.closest('[role="menu"]') ||
				finds(element, '[role="menu"]') ||
				// Dialogs open next to the viewer, too, and so does Presenter View with its notes.
				finds(page.body, '[aria-modal="true"], dialog[open], [data-pptx-held-text]')
			);
		},
		stop() {
			for (const [type, listener] of Object.entries(listeners))
				page.removeEventListener(type, listener, true);
		},
	};
}
