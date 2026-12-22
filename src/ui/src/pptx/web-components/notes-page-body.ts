/**
 * What `<pptx-ui-notes-page>` shows: its header, the page with the slide picture, and the notes
 * editor. Loaded when View > Notes Page first opens (`on-demand.ts`); the slide pictures follow in
 * a module of their own, because they need the slide renderer.
 */
import { html } from 'lit';
import type { LitElement } from 'lit';
import type { TextSegment } from 'ooxml-core/pptx';
import { withTokens } from '../../base';
import { emit } from '../../registry';
import type { NotesPageArtwork } from '../dom/notes-page-artwork';
import { loadForCommand } from '../on-demand-loader';
import { DEBOUNCE_MS, readEditorSegments, resolveNotesSegments, seedNotesEditor } from '../render';
import type { NotesPageLayout, NotesPageViewState } from '../render';
import { isFaintOnNotesPage, notesPageLayout } from '../render/notes/notes-page';
import { attachControlStyles } from './control-styles';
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
};
const VIEWPORT_PADDING = 32;

export class NotesPageBody {
	#artwork: NotesPageArtwork | undefined;
	#artworkLoad: Promise<typeof import('../dom/notes-page-artwork') | undefined> | undefined;
	#abort = new AbortController();
	#layout: NotesPageLayout | undefined;
	#observer: ResizeObserver | undefined;
	#timer: ReturnType<typeof setTimeout> | undefined;
	/** The slide whose notes are in the editor, and those notes as they were seeded or reported. */
	#seeded: { index: number; id: string; notes: string } | undefined;
	#painted: unknown[] = [];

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
		this.#sync();
		this.#part('.notes').focus({ preventScroll: true });
	}

	disconnected(): void {
		this.commit();
		this.#abort.abort();
		this.#observer?.disconnect();
		this.#artwork?.dispose();
		this.#artwork = undefined;
		this.#painted = [];
		this.#seeded = undefined;
	}

	render() {
		const { state } = this.host;
		const index = state?.slideIndex ?? 0;
		const count = state?.slides.length ?? 0;
		const icon = (path: string) =>
			html`<svg viewBox="0 0 16 16" aria-hidden="true"><path d=${path}></path></svg>`;
		return html`
			<header>
				<h2>${this.#text('pptx.view.notesPage')}</h2>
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
			<div class="viewport">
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
								aria-readonly=${String(!state?.canEdit)}
								contenteditable=${String(Boolean(state?.canEdit))}
								data-placeholder=${this.#text('pptx.notes.clickToAddNotes')}
								@input=${this.#edited}
								@focusout=${this.commit}
							></div>
						</div>
					</div>
				</div>
			</div>
		`;
	}

	/** The host drew: bring the page and the editor up to date. */
	updated(): void {
		if (this.host.isConnected) this.#sync();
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
		void this.#paint(state, layout);
	}

	/** Put the slide's notes in the editor, unless they are what the reader is typing. */
	#seed(state: NotesPageViewState, layout: NotesPageLayout): void {
		const slide = state.slides[state.slideIndex]!;
		const segments = resolveNotesSegments(slide);
		const notes = JSON.stringify(segments);
		const same = this.#seeded?.id === slide.id;
		if (same && (this.#timer !== undefined || this.#seeded?.notes === notes)) {
			this.#seeded = { index: state.slideIndex, id: slide.id, notes: this.#seeded!.notes };
			return;
		}
		// Another slide came up under the reader (one was added or moved): keep what was typed.
		this.commit();
		this.#seeded = { index: state.slideIndex, id: slide.id, notes };
		const editor = this.#part('.notes');
		seedNotesEditor(editor, segments, state.notesMaster?.notesStyle);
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
		const scale = Math.max(
			0.1,
			Math.min(
				(view.clientWidth - VIEWPORT_PADDING) / layout.size.width,
				(view.clientHeight - VIEWPORT_PADDING) / layout.size.height,
				2,
			),
		);
		const sheet = this.#part('.sheet');
		sheet.style.width = `${layout.size.width * scale}px`;
		sheet.style.height = `${layout.size.height * scale}px`;
		this.#part('.scaled').style.transform = `scale(${scale})`;
	}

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
		clearTimeout(this.#timer);
		this.#timer = setTimeout(this.commit, DEBOUNCE_MS);
	};

	commit = (): void => {
		if (this.#timer === undefined) return;
		clearTimeout(this.#timer);
		this.#timer = undefined;
		const seeded = this.#seeded;
		const slideIndex = this.host.state?.slides.findIndex(({ id }) => id === seeded?.id) ?? -1;
		if (!seeded || slideIndex < 0 || !this.host.state?.canEdit) return;
		const { segments, text } = readEditorSegments(this.#part('.notes'));
		// Hosts keep the old runs when they get none, so cleared notes are one empty run.
		const runs: TextSegment[] = segments.length ? segments : [{ text: '', style: {} }];
		this.#seeded = { ...seeded, notes: JSON.stringify(runs) };
		emit(this.host, 'notes-page-change', {
			slideIndex,
			notes: text,
			segments: runs,
		});
	};

	go(step: number): void {
		const { state } = this.host;
		const slideIndex = (state?.slideIndex ?? 0) + step;
		if (!state?.slides[slideIndex]) return;
		this.commit();
		emit(this.host, 'notes-page-select', { slideIndex });
	}

	close = (): void => {
		this.commit();
		emit(this.host, 'notes-page-close', undefined);
	};
}
