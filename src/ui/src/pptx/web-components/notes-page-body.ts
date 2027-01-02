/**
 * What `<pptx-ui-notes-page>` shows: its header, the page with the slide picture, and the notes
 * editor. Loaded when View > Notes Page first opens (`on-demand.ts`); the slide pictures follow in
 * a module of their own, because they need the slide renderer.
 */
import { html, nothing } from 'lit';
import type { LitElement } from 'lit';
import { withTokens } from '../../base';
import { emit } from '../../registry';
import type { NotesPageArtwork } from '../dom/notes-page-artwork';
import { loadForCommand } from '../on-demand-loader';
import { DEBOUNCE_MS, NotesFieldSession, notesSlideIndex } from '../render';
import type { NotesEdit, NotesPageLayout, NotesPageViewState } from '../render';
import { notesEquationHintKey } from '../render/notes';
import { isFaintOnNotesPage, notesPageLayout } from '../render/notes/notes-page';
import { attachControlStyles } from './control-styles';
import { NotesPageObjects } from './notes-page-objects';
import css from './notes-page-body.css?raw';

/** The element around the body. */
export type NotesPageHost = LitElement & { state: NotesPageViewState | undefined };

const FALLBACK: Record<string, string> = {
	'pptx.view.notesPage': 'Notes Page',
	'pptx.common.previous': 'Previous',
	'pptx.common.next': 'Next',
	'pptx.statusBar.normalView': 'Normal view',
	'pptx.notes.speakerNotes': 'Speaker notes',
	'pptx.notes.clickToAddNotes': 'Click to add notes',
	'pptx.notes.equationEditHint':
		'Double-click an equation, or press F2 beside it, to edit it. Alt+= adds an equation.',
	'pptx.insert.addTextBox': 'Add text box',
	'pptx.ribbon.textBox': 'Text Box',
	'pptx.master.notesMasterSlideImage': 'Slide Image',
	'pptx.notes.fixedTextBox':
		'This text box has more than plain text (such as a link, field, bullet or equation), so its text cannot be changed here.',
	'pptx.statusBar.zoomIn': 'Zoom in',
	'pptx.statusBar.zoomOut': 'Zoom out',
	'pptx.statusBar.zoomToFit': 'Zoom to fit',
};
const VIEWPORT_PADDING = 32;
const MIN_SCALE = 0.1;
const MAX_SCALE = 4;
const ZOOM_STEP = 1.25;

export class NotesPageBody {
	#artwork: NotesPageArtwork | undefined;
	#artworkLoad: Promise<typeof import('../dom/notes-page-artwork') | undefined> | undefined;
	#abort = new AbortController();
	#layout: NotesPageLayout | undefined;
	#observer: ResizeObserver | undefined;
	#timer: ReturnType<typeof setTimeout> | undefined;
	/** The notes in the editor, and the slide they belong to. */
	#notes = this.#newSession();
	#painted: unknown[] = [];
	#objects: NotesPageObjects | undefined;
	#scale = 1;
	/** How much larger than fitted to the window the reader wants the page. */
	#zoom = 1;

	constructor(private readonly host: NotesPageHost) {
		attachControlStyles(host.renderRoot as ShadowRoot, withTokens(css));
	}

	/** The host is in the page and has drawn {@link render}. */
	connected(): void {
		if (this.#abort.signal.aborted) this.#abort = new AbortController();
		const Observer = this.host.ownerDocument.defaultView?.ResizeObserver;
		if (Observer) {
			this.#observer = new Observer(() => this.#fit());
			this.#observer.observe(this.host);
		}
		this.#objects ??= new NotesPageObjects({
			layer: this.#part('.objects'),
			text: (key) => this.#text(key),
			scale: () => this.#scale,
			notify: (message) => {
				const status = this.#part('.status');
				if (status.textContent !== message) status.textContent = message;
			},
			change: (slide, notesShapes) => {
				// Two steps on the undo list: the notes typed so far come first.
				this.commit();
				const { state } = this.host;
				const slideIndex = state?.slides.findIndex(({ id }) => id === slide.id) ?? -1;
				if (state?.canEdit && slideIndex >= 0)
					emit(this.host, 'notes-page-objects', { slideIndex, notesShapes });
			},
			focusNotes: () => this.#part('.notes').focus({ preventScroll: true }),
		});
		this.#sync();
		this.#part('.notes').focus({ preventScroll: true });
	}

	disconnected(): void {
		this.commitAll();
		this.#abort.abort();
		this.#observer?.disconnect();
		this.#artwork?.dispose();
		this.#artwork = undefined;
		this.#painted = [];
		this.#notes = this.#newSession();
	}

	render() {
		const { state } = this.host;
		const index = state?.slideIndex ?? 0;
		const count = state?.slides.length ?? 0;
		const equationHint =
			state &&
			notesEquationHintKey(
				state.slides[index]?.notesSegments,
				true,
				state.canEdit,
				state.hasEquationDialog,
			);
		const icon = (path: string) =>
			html`<svg viewBox="0 0 16 16" aria-hidden="true"><path d=${path}></path></svg>`;
		const zoomButton = (action: string, key: string, path: string, zoom: () => void) =>
			html`<button
				type="button"
				data-action=${action}
				aria-label=${this.#text(key)}
				title=${this.#text(key)}
				@click=${zoom}
			>
				${icon(path)}
			</button>`;
		return html`
			<header>
				<h2>${this.#text('pptx.view.notesPage')}</h2>
				<span class="status" role="status"></span>
				${zoomButton('zoom-out', 'pptx.statusBar.zoomOut', 'M3 8h10', () =>
					this.#zoomTo(this.#zoom / ZOOM_STEP),
				)}
				<span class="zoom" aria-live="polite"></span>
				${zoomButton('zoom-in', 'pptx.statusBar.zoomIn', 'M3 8h10M8 3v10', () =>
					this.#zoomTo(this.#zoom * ZOOM_STEP),
				)}
				${zoomButton('zoom-fit', 'pptx.statusBar.zoomToFit', 'M2 6V2h4M10 2h4v4M14 10v4h-4M6 14H2v-4', () => this.#zoomTo(1))}
				${
					state?.canEdit
						? html`<button
								type="button"
								data-action="add-text-box"
								@click=${() => this.#objects?.addTextBox()}
							>
								${this.#text('pptx.insert.addTextBox')}
							</button>`
						: nothing
				}
				<button
					type="button"
					data-action="previous"
					aria-label=${this.#text('pptx.common.previous')}
					title=${this.#text('pptx.common.previous')}
					?disabled=${index <= 0}
					@click=${() => this.go(-1)}
				>
					${icon('M10 3 5 8l5 5')}
				</button>
				<span class="count" aria-live="polite">${count ? `${index + 1} / ${count}` : ''}</span>
				<button
					type="button"
					data-action="next"
					aria-label=${this.#text('pptx.common.next')}
					title=${this.#text('pptx.common.next')}
					?disabled=${index >= count - 1}
					@click=${() => this.go(1)}
				>
					${icon('m6 3 5 5-5 5')}
				</button>
				<button
					type="button"
					data-action="close"
					aria-label=${this.#text('pptx.statusBar.normalView')}
					title=${this.#text('pptx.statusBar.normalView')}
					@click=${this.close}
				>
					${icon('m3 3 10 10M13 3 3 13')}
				</button>
			</header>
			<div class="viewport" @wheel=${this.#wheel}>
				<div class="sheet">
					<div class="scaled">
						<div class="page" aria-hidden="true" inert></div>
						<div class="slide" aria-hidden="true" inert></div>
						<div class="body">
							<div
								class="notes"
								role="textbox"
								aria-multiline="true"
								tabindex="0"
								aria-label=${this.#text('pptx.notes.speakerNotes')}
								title=${equationHint ? this.#text(equationHint) : nothing}
								aria-readonly=${String(!state?.canEdit)}
								contenteditable=${String(Boolean(state?.canEdit))}
								data-placeholder=${state?.canEdit ? this.#text('pptx.notes.clickToAddNotes') : nothing}
								@input=${this.#edited}
								@focusout=${this.commit}
							></div>
						</div>
						<div class="objects"></div>
					</div>
				</div>
			</div>
		`;
	}

	/** The host drew: bring the page and the editor up to date. */
	updated(): void {
		if (this.host.isConnected) this.#sync();
	}

	#newSession(): NotesFieldSession {
		return new NotesFieldSession((asked) => (asked ? this.commit() : this.#edited()));
	}

	#text(key: string): string {
		const value = this.host.state?.translate?.(key);
		return value && value !== key ? value : (FALLBACK[key] ?? key);
	}

	#part(selector: string): HTMLElement {
		return this.host.renderRoot.querySelector<HTMLElement>(selector)!;
	}

	#sync(): void {
		const { state } = this.host;
		if (!state) return;
		this.#layout = notesPageLayout(state);
		const layout = this.#layout;
		if (!layout) return;
		const place = (part: HTMLElement, frame: NotesPageLayout['bodyFrame']) => {
			part.hidden = !frame;
			if (frame) {
				part.style.left = `${frame.x}px`;
				part.style.top = `${frame.y}px`;
				part.style.width = `${frame.width}px`;
				part.style.height = `${frame.height}px`;
			}
		};
		place(this.#part('.slide'), layout.slideFrame);
		place(this.#part('.body'), layout.bodyFrame);
		this.#seed(state, layout);
		this.#fit();
		this.#objects?.update(state.canEdit ? state.slides[state.slideIndex] : undefined, layout);
		void this.#paint(state, layout);
	}

	/** Put the slide's notes in the editor, unless they are what the reader is typing. */
	#seed(state: NotesPageViewState, layout: NotesPageLayout): void {
		const slide = state.slides[state.slideIndex]!;
		// Another slide came up under the reader (one was added or moved): keep what was typed.
		const left = this.#notes.leave(slide, state.deckLoad);
		if (left) this.#report(left);
		if (!this.#notes.sync(slide)) return;
		const editor = this.#part('.notes');
		this.#notes.fill(editor, state.notesMaster?.notesStyle);
		for (const run of editor.querySelectorAll<HTMLElement>('span[style]')) {
			run.toggleAttribute(
				'data-faint',
				isFaintOnNotesPage(run.style.color, layout.page.backgroundColor),
			);
		}
		this.#markEmpty();
	}

	#markEmpty(): void {
		const editor = this.#part('.notes');
		editor.toggleAttribute('data-empty', !editor.textContent?.trim() && !editor.children[1]);
	}

	#fit(): void {
		const layout = this.#layout;
		if (!layout) return;
		const view = this.#part('.viewport');
		// Its own size, not the part inside the scroll bars: they come and go with the zoom.
		const fitted = Math.max(
			MIN_SCALE,
			Math.min(
				(view.offsetWidth - VIEWPORT_PADDING) / layout.size.width,
				(view.offsetHeight - VIEWPORT_PADDING) / layout.size.height,
				2,
			),
		);
		const scale = Math.min(MAX_SCALE, Math.max(MIN_SCALE, fitted * this.#zoom));
		// A press past the limit is not one to press back.
		this.#zoom = scale / fitted;
		const sheet = this.#part('.sheet');
		sheet.style.width = `${layout.size.width * scale}px`;
		sheet.style.height = `${layout.size.height * scale}px`;
		this.#scale = scale;
		const scaled = this.#part('.scaled');
		scaled.style.transform = `scale(${scale})`;
		// The grips stay as large on a small page.
		scaled.style.setProperty('--scale', String(scale));
		const percent = `${Math.round(scale * 100)}%`;
		const label = this.#part('.zoom');
		if (label.textContent !== percent) label.textContent = percent;
	}

	/** Zoom and keep the point at `x`, `y` where it is: the pointer, or the middle of the view. */
	#zoomTo(zoom: number, x?: number, y?: number): void {
		const view = this.#part('.viewport');
		const sheet = this.#part('.sheet');
		const box = view.getBoundingClientRect();
		const atX = x ?? box.left + box.width / 2;
		const atY = y ?? box.top + box.height / 2;
		const before = sheet.getBoundingClientRect();
		const old = this.#scale;
		this.#zoom = zoom;
		this.#fit();
		const grown = this.#scale / old;
		const after = sheet.getBoundingClientRect();
		view.scrollLeft += after.left + (atX - before.left) * grown - atX;
		view.scrollTop += after.top + (atY - before.top) * grown - atY;
	}

	#wheel = {
		handleEvent: (event: WheelEvent): void => {
			if (!event.ctrlKey && !event.metaKey) return;
			// Neither the browser's zoom nor that of the slide behind.
			event.preventDefault();
			event.stopPropagation();
			const amount = Math.max(-1, Math.min(1, -event.deltaY / 100));
			this.#zoomTo(this.#zoom * ZOOM_STEP ** amount, event.clientX, event.clientY);
		},
		passive: false,
	};

	async #paint(state: NotesPageViewState, layout: NotesPageLayout): Promise<void> {
		// Typing changes the slide's notes only; everything the pictures show stays as it is.
		const { elements } = state.slides[state.slideIndex]!;
		const inputs = [
			state.slideIndex,
			elements,
			state.slides[state.slideIndex]!.notesShapes,
			state.templateElementsBySlideId,
			state.notesMaster,
			state.mediaDataUrls,
			state.theme,
			state.canvasSize.width,
			state.canvasSize.height,
		];
		if (inputs.every((input, index) => input === this.#painted[index]) && this.#painted.length) {
			return;
		}
		this.#painted = inputs;
		if (!this.#artwork) {
			this.#artworkLoad ??= loadForCommand(() => import('../dom/notes-page-artwork'), {
				host: this.host,
				title: this.#text('pptx.view.notesPage'),
				translate: state.translate,
				signal: this.#abort.signal,
			}).finally(() => (this.#artworkLoad = undefined));
			const code = await this.#artworkLoad;
			// Without its pictures the page still edits notes; the next slide asks again.
			if (!code || !this.host.isConnected || this.#painted !== inputs) return;
			this.#artwork ??= code.createNotesPageArtwork(this.#part('.page'), this.#part('.slide'));
		}
		this.#artwork.paint(state, layout);
	}

	#edited = (): void => {
		this.#markEmpty();
		this.#notes.read(this.#part('.notes'));
		clearTimeout(this.#timer);
		this.#timer = setTimeout(this.commit, DEBOUNCE_MS);
	};

	/** Give up a drag or leave a text box; false when there is nothing of that. */
	cancel(): boolean {
		return this.#objects?.cancel() ?? false;
	}

	/** Report everything typed so far: a text box, then the notes. */
	commitAll(): void {
		this.#objects?.commit();
		this.commit();
	}

	commit = (): void => {
		clearTimeout(this.#timer);
		const { state } = this.host;
		if (!state?.canEdit) return;
		this.#notes.read(this.#part('.notes'));
		this.#report(this.#notes.take());
	};

	#report(edit: NotesEdit | undefined): void {
		clearTimeout(this.#timer);
		const { state } = this.host;
		if (!edit || !state?.canEdit) return;
		const slideIndex = notesSlideIndex(state.slides, edit.slideId, state.slideIndex);
		if (slideIndex < 0) return;
		emit(this.host, 'notes-page-change', {
			slideIndex,
			notes: edit.text,
			segments: edit.segments,
		});
	}

	go(step: number): void {
		const { state } = this.host;
		const slideIndex = (state?.slideIndex ?? 0) + step;
		if (!state?.slides[slideIndex]) return;
		this.commitAll();
		emit(this.host, 'notes-page-select', { slideIndex });
	}

	close = (): void => {
		this.commitAll();
		emit(this.host, 'notes-page-close', undefined);
	};
}
