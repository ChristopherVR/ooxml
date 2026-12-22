import { nothing } from 'lit';
import { OfficeElement, controlStyles } from '../../base';
import { emit, defineOnce } from '../../registry';
import { loadForCommand, loadOnDemand, onDemand } from '../on-demand-loader';
import { listenForOutlineViewDismiss } from '../render';
import type { NotesPageChange, NotesPageViewState } from '../render';
import type { NotesPageBody } from './notes-page-body';

export type NotesPageChangeEvent = CustomEvent<NotesPageChange>;
export type NotesPageSelectEvent = CustomEvent<{ slideIndex: number }>;

/** The surface alone; the rest of the styles come with the body. */
const css = `:host {
	position: fixed;
	inset: 0;
	z-index: 1300;
	display: flex;
	flex-direction: column;
	background: var(--office-surface);
	color: var(--office-foreground);
}`;

/**
 * `<pptx-ui-notes-page>`: View > Notes Page, one slide's notes page at a time. The host passes
 * {@link NotesPageViewState} as `state` and owns the deck: `notes-page-change` carries edited
 * notes, `notes-page-select` asks for another slide and `notes-page-close` returns to Normal view.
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
		this.#unlisten = listenForOutlineViewDismiss(this.ownerDocument, this.#close);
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
		this.#body?.commit();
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

	#keyDown = (event: KeyboardEvent): void => {
		// The page is modal over the editor: only Save goes on, with the notes typed so far.
		if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 's') {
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
