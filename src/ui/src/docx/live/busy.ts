// Whether the user is in the middle of something that a change by others, or a save, would disturb.
import type { EditorCore } from '../editor-core';

/** Typing in a field of the ribbon or a pane counts as going on for this long after a key. */
const TYPING_MS = 5_000;

/** Elements that are there only while they ask something. */
const DIALOGS =
	'office-ui-message-dialog, office-ui-save-conflict, office-ui-vba-msgbox, office-ui-vba-inputbox, .ribbon-popover';

const isField = (element: Element): boolean =>
	element.matches('input, textarea, select, math-field') ||
	(element.matches('[contenteditable="true"]') && !element.matches('.ProseMirror'));

/** The focused element and the shadow hosts it is in, from the inside out. */
function focused(root: ShadowRoot): Element[] {
	const path: Element[] = [];
	for (let at = root.activeElement; at; at = at.shadowRoot?.activeElement ?? null) path.unshift(at);
	return path;
}

/** Follows the pointer and the keyboard while live changes are on. */
export class Attention {
	#isDown = false;
	#isDragging = false;
	#lastKey = 0;
	readonly #listeners = new AbortController();

	constructor(private readonly core: EditorCore) {
		const { element } = core;
		const { signal } = this.#listeners;
		const window = element.ownerDocument.defaultView!;
		const options = { signal, capture: true, passive: true };
		const released = () => (this.#isDown = false);
		const dropped = () => (this.#isDown = this.#isDragging = false);
		element.addEventListener('pointerdown', () => (this.#isDown = true), options);
		window.addEventListener('pointerup', released, options);
		window.addEventListener('pointercancel', released, options);
		window.addEventListener('blur', released, options);
		// Released where the page was not told of it, outside the window.
		window.addEventListener('pointermove', ({ buttons }) => !buttons && released(), options);
		element.addEventListener('dragstart', () => (this.#isDragging = true), options);
		window.addEventListener('dragend', dropped, options);
		window.addEventListener('drop', dropped, options);
		element.addEventListener('keydown', () => (this.#lastKey = Date.now()), options);
	}

	stop(): void {
		this.#listeners.abort();
	}

	/** A new version cannot be shown now, not even one the user asked for. */
	get isBlocking(): boolean {
		const { core } = this;
		const { view, parts, mailings, vba } = core;
		if (!view || view.isDestroyed) return true;
		const story = parts.activeView();
		if (view.composing || story?.composing) return true;
		// A text box is edited apart from the text around it, which would close with a change there.
		if (story && !parts.activeStoryKey()) return true;
		if (mailings?.state.preview || core.pendingWordDesign || vba.busy) return true;
		// Macros that were edited are only in the editor: File > Save asks what to do with them.
		if (vba.hasProjectChanges || core.loaded?.encryptedSource) return true;
		return core.collab.active || core.room.busy || !!core.room.wanted;
	}

	/** Nothing may be shown now. */
	get isInterrupting(): boolean {
		const { shell } = this.core;
		if (this.isBlocking || this.#isDown || this.#isDragging) return true;
		if (shell.chrome?.backstage.isOpen || shell.contextMenu?.isOpen) return true;
		return this.#isAsked();
	}

	#isAsked(): boolean {
		const root = this.core.element.shadowRoot;
		if (!root) return false;
		for (const open of root.querySelectorAll('[open]'))
			if (/dialog|menu/.test(open.localName)) return true;
		if (root.querySelector(DIALOGS)) return true;
		const path = focused(root);
		// An equation is stored when its editor is left.
		if (
			path.some(({ localName, className }) => /equation/.test(`${localName} ${String(className)}`))
		)
			return true;
		return Date.now() - this.#lastKey < TYPING_MS && !!path[0] && isField(path[0]);
	}

	/** Nothing may be shown or saved now. */
	get isBusy(): boolean {
		return this.core.loading || !!this.core.shell.chrome?.saving || this.isInterrupting;
	}
}
