/**
 * The equation dialog of a viewer, as far as it serves the speaker notes: what a notes field asks it
 * for (`notes-equation-edit`), and where its answer goes.
 *
 * @module render/notes/notes-equation-dialog
 */
type Omml = Record<string, unknown>;

/** The equation that the dialog is to show, and where its answer goes. */
export interface NotesEquationRequest {
	/** The equation to change; absent for a new one. */
	omml?: Omml;
	/** False when the slide whose notes asked is no longer the one that is up. */
	apply(omml: Omml): boolean;
	/** The dialog is gone without an answer: go back to where the reader was. */
	closed(): void;
}

export const REQUEST_EVENT = 'pptx-notes-equation';

/**
 * `submit` comes first when the dialog is answered; without a request of the notes the answer is for
 * the slide.
 */
export class NotesEquationDialog {
	#request: NotesEquationRequest | undefined;
	#asked: Element | undefined;

	/**
	 * Listen on the viewer's root; `open` shows the dialog, or returns false when the viewer has none.
	 * Returns the end of that.
	 */
	attach(root: EventTarget, open: (omml: Omml | undefined) => boolean | void): () => void {
		const onRequest = (event: Event): void => {
			event.stopPropagation();
			this.#end();
			this.#request = (event as CustomEvent<NotesEquationRequest>).detail;
			// The Notes Page covers the viewer, and its stylesheet lets the dialog above it.
			this.#asked = event.target instanceof Element ? event.target : undefined;
			this.#asked?.setAttribute('data-under-dialog', '');
			if (open(this.#request.omml) === false) this.#end();
		};
		root.addEventListener(REQUEST_EVENT, onRequest);
		return () => root.removeEventListener(REQUEST_EVENT, onRequest);
	}

	/** Whether the answer was for the notes. */
	submit(omml: Omml): boolean {
		const request = this.#end();
		if (request && !request.apply(omml)) request.closed();
		return request !== undefined;
	}

	/** The dialog was closed, or opened for the slide. */
	clear(): void {
		this.#end()?.closed();
	}

	#end(): NotesEquationRequest | undefined {
		const request = this.#request;
		this.#request = undefined;
		this.#asked?.removeAttribute('data-under-dialog');
		this.#asked = undefined;
		return request;
	}
}
