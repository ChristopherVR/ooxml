import { defineElement } from '../../registry';
import { loadForCommand, loadOnDemand, onDemand } from '../on-demand-loader';
import type {
	PdfExportChoice,
	PdfExportCustomShow,
	PdfExportSources,
} from '../render/pdf-export-range';
import type { PdfSlideSelection } from '../export/pdf-vector-select';
import type { PdfExportDialogView } from './pdf-export-dialog-view';

/** Translates a dictionary key with `{{name}}` params; an untranslated key comes back unchanged. */
export type PdfExportDialogTranslate = (
	key: string,
	params?: Record<string, string | number>,
) => string;

/** What Export hands the host: pass `selection` to the vector PDF export. */
export interface PdfExportDialogDetail {
	choice: PdfExportChoice;
	selection: PdfSlideSelection;
}
export type PdfExportDialogConfirmEvent = CustomEvent<PdfExportDialogDetail>;

export interface PptxUiPdfExportDialogElement extends HTMLElement {
	open: boolean;
	sources: PdfExportSources;
	/** The deck's slides (only `hidden` is read), for the range check. */
	slides: readonly { hidden?: boolean }[];
	customShows: readonly PdfExportCustomShow[];
	/** 0-based index of the current slide. */
	currentSlide: number;
	/** "Include hidden slides" when the dialog opens (Options > Advanced > Save as PDF). */
	includeHiddenSlides: boolean;
	translateLabel: PdfExportDialogTranslate | undefined;
}

/**
 * `pptx-ui-pdf-export-dialog`: the options step of File > Export > PDF, like PowerPoint's Save as
 * PDF options: Range (All, Current slide, Slides from-to) and "Include hidden slides", in the
 * shared `office-ui-dialog` with Cancel and Export. Controlled: the host sets `open` (with
 * `slides`, `currentSlide`, `includeHiddenSlides` and `translateLabel`); Export emits
 * `pdf-export-confirm` with {@link PdfExportDialogDetail} once the range is valid, and every
 * close (Export, Cancel, Escape, the backdrop) emits `dialog-close` so the host clears its open
 * state. The host runs the export. Range logic: `render/pdf-export-range.ts`.
 *
 * The element is small and always registered; its contents (`pdf-export-dialog-view.ts`) load the
 * first time it opens. Giving up on a failed load closes it like Cancel.
 */
export function definePptxPdfExportDialog(registry: CustomElementRegistry): void {
	if (registry.get('pptx-ui-pdf-export-dialog')) {
		return;
	}

	class PdfExportDialog extends HTMLElement implements PptxUiPdfExportDialogElement {
		static observedAttributes = ['open'];
		#view: PdfExportDialogView | undefined;
		#loading: AbortController | undefined;
		#translate: PdfExportDialogTranslate | undefined;
		#slides: readonly { hidden?: boolean }[] = [];
		#customShows: readonly PdfExportCustomShow[] = [];
		#sources: PdfExportSources = { selected: [] };
		#current = 0;
		#includeHidden = false;

		get open(): boolean {
			return this.hasAttribute('open');
		}
		set open(value: boolean) {
			this.toggleAttribute('open', Boolean(value));
		}
		get sources(): PdfExportSources {
			return this.#sources;
		}
		set sources(value: PdfExportSources) {
			this.#sources = value;
		}
		get slides(): readonly { hidden?: boolean }[] {
			return this.#slides;
		}
		set slides(value: readonly { hidden?: boolean }[]) {
			this.#slides = value ?? [];
			this.#view?.reseed();
		}
		get customShows(): readonly PdfExportCustomShow[] {
			return this.#customShows;
		}
		set customShows(value: readonly PdfExportCustomShow[]) {
			this.#customShows = value;
			this.#view?.reseed();
		}
		get currentSlide(): number {
			return this.#current;
		}
		set currentSlide(value: number) {
			this.#current = Number.isFinite(value) ? Math.max(0, Math.floor(value)) : 0;
			this.#view?.reseed();
		}
		get includeHiddenSlides(): boolean {
			return this.#includeHidden;
		}
		set includeHiddenSlides(value: boolean) {
			this.#includeHidden = Boolean(value);
			this.#view?.reseed();
		}
		get translateLabel(): PdfExportDialogTranslate | undefined {
			return this.#translate;
		}
		set translateLabel(value: PdfExportDialogTranslate | undefined) {
			if (value === this.#translate) {
				return;
			}
			this.#translate = value;
			this.#view?.label();
		}

		connectedCallback(): void {
			this.#show();
		}

		disconnectedCallback(): void {
			this.#loading?.abort();
			this.#loading = undefined;
		}

		attributeChangedCallback(): void {
			if (this.isConnected) {
				this.#show();
			}
		}

		#show(): void {
			if (!this.open) {
				this.#loading?.abort();
				this.#loading = undefined;
				this.#view?.show();
				return;
			}
			const code = onDemand();
			if (code) this.#view ??= code.createPdfExportDialogView(this, () => this.#closed());
			if (this.#view) this.#view.show();
			else if (!this.#loading) void this.#load();
		}

		async #load(): Promise<void> {
			const loading = (this.#loading = new AbortController());
			const code = await loadForCommand(loadOnDemand, {
				host: this,
				title: this.#title(),
				translate: this.#translate,
				signal: loading.signal,
			});
			if (this.#loading !== loading) return;
			this.#loading = undefined;
			if (code) this.#show();
			else this.#closed();
		}

		#title(): string {
			const key = 'pptx.pdfExport.dialog.title';
			const value = this.#translate?.(key);
			return value && value !== key ? value : 'PDF Options';
		}

		#closed(): void {
			this.removeAttribute('open');
			this.dispatchEvent(new CustomEvent('dialog-close', { bubbles: true, composed: true }));
		}
	}

	defineElement(registry, 'pptx-ui-pdf-export-dialog', PdfExportDialog);
}
