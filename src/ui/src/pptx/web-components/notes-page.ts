import { nothing } from 'lit';
import { OfficeElement, controlStyles } from '../../base';
import { emit, defineOnce } from '../../registry';
import type { PptxElement } from 'ooxml-core/pptx';
import { loadForCommand, loadOnDemand, onDemand } from '../on-demand-loader';
import { listenForOutlineViewDismiss } from '../render';
import type { NotesPageChange, NotesPageViewState } from '../render';
import type { NotesPageBody } from './notes-page-body';
import css from './notes-page.css?raw';

export type NotesPageChangeEvent = CustomEvent<NotesPageChange>;
/** One slide's own shapes of its notes page, after an object was moved, sized, added or removed. */
export type NotesPageObjectsEvent = CustomEvent<{
	slideIndex: number;
	notesShapes: PptxElement[];
}>;
export type NotesPageSelectEvent = CustomEvent<{ slideIndex: number }>;

/**
 * `<pptx-ui-notes-page>`: View > Notes Page, one slide's notes page at a time. The host passes
 * {@link NotesPageViewState} as `state` and owns the deck: `notes-page-change` carries edited
 * notes, `notes-page-objects` the objects of one page after an edit to them, `notes-page-select` asks for another slide and `notes-page-close` returns to Normal view.
 * Pending notes are always reported before the view moves on or closes.
 *
 * The element is small; what it shows (`notes-page-body.ts`) loads when it first opens. Giving up
 * on a failed load returns to Normal view.
 */
export class PptxUiNotesPage extends OfficeElement {
	static override styles = controlStyles(css);
	static override properties = { state: { attribute: false } };

	declare state: NotesPageViewState | undefined;
	#body: NotesPageBody | undefined;
	#loading: AbortController | undefined;
	#unlisten: (() => void) | undefined;

	constructor() {
		super();
		this.addEventListener('keydown', this.#keyDown);
	}

	override connectedCallback(): void {
		const code = onDemand();
		if (code) this.#body ??= new code.NotesPageBody(this);
		super.connectedCallback();
		this.ownerDocument.addEventListener('keydown', this.#strayKeyDown, true);
		this.#unlisten = listenForOutlineViewDismiss(
			this.ownerDocument,
			() => {
				// Escape gives up a drag or leaves a text box before it leaves the view.
				if (!this.#body?.cancel()) this.#close();
			},
			() => this.#isUnderDialog(),
		);
		if (this.#body) this.#show();
		else void this.#load();
	}

	override disconnectedCallback(): void {
		this.#loading?.abort();
		this.#body?.disconnected();
		this.ownerDocument.removeEventListener('keydown', this.#strayKeyDown, true);
		this.#unlisten?.();
		super.disconnectedCallback();
	}

	/** Report notes still waiting for a pause in typing; a host that stops listening calls it first. */
	commitNotes(): void {
		this.#body?.commitAll();
	}

	override render() {
		return this.#body?.render() ?? nothing;
	}

	override updated(): void {
		this.#body?.updated();
	}

	#show(): void {
		this.ensureRendered();
		this.#body?.connected();
	}

	async #load(): Promise<void> {
		const { signal } = (this.#loading = new AbortController());
		const key = 'pptx.view.notesPage';
		const title = this.state?.translate?.(key);
		const code = await loadForCommand(loadOnDemand, {
			host: this,
			title: title && title !== key ? title : 'Notes Page',
			translate: (name) => this.state?.translate?.(name),
			signal,
		});
		if (signal.aborted) return;
		if (!code) {
			this.#close();
			return;
		}
		this.#body ??= new code.NotesPageBody(this);
		this.requestUpdate();
		this.#show();
	}

	#close = (): void => {
		if (this.#body) this.#body.close();
		else emit(this, 'notes-page-close', undefined);
	};

	/** The viewer's equation dialog is open for the notes: the keys are for that. */
	#isUnderDialog(): boolean {
		return this.hasAttribute('data-under-dialog');
	}

	#keyDown = (event: KeyboardEvent): void => {
		// The page is modal over the editor: only Save goes on, with the notes typed so far.
		if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 's') {
			this.commitNotes();
			return;
		}
		// Undo inside a text field is the browser's; anywhere else it is the editor's.
		const typing = (event.composedPath()[0] as HTMLElement | undefined)?.closest?.(
			'textarea, [contenteditable="true"]',
		);
		if ((event.ctrlKey || event.metaKey) && /^[zy]$/iu.test(event.key) && !typing) {
			this.commitNotes();
			return;
		}
		event.stopPropagation();
		if (event.key === 'PageUp' || event.key === 'PageDown') {
			event.preventDefault();
			this.#body?.go(event.key === 'PageUp' ? -1 : 1);
		}
	};

	/** With no focus anywhere (a header button was disabled, the page was clicked) keys are ours too. */
	#strayKeyDown = (event: KeyboardEvent): void => {
		if (this.#isUnderDialog()) return;
		const { body, documentElement } = this.ownerDocument;
		if (event.target === body || event.target === documentElement) this.#keyDown(event);
	};
}

export function definePptxNotesPage(registry: CustomElementRegistry): void {
	defineOnce(registry, 'pptx-ui-notes-page', () => PptxUiNotesPage);
}

declare global {
	interface HTMLElementTagNameMap {
		'pptx-ui-notes-page': PptxUiNotesPage;
	}
}
