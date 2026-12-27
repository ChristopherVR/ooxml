import type { ViewerState } from './controller';
import type { LegacyVsdEdit } from 'ooxml-core/visio/load';
import { confirmDialog, promptDialog } from '../dialog/message-dialogs';
import { documentMimeType } from 'ooxml-core/embedding';
import type {
	CloudFileProvider,
	CloudOpenedFile,
	DocumentSaveProgress,
	DocumentStorage,
	DocumentStoredVersion,
	StorageMerger,
	VisioFileCommand,
} from 'ooxml-core/embedding';
import { CloudPlaces } from './viewer-cloud-places';
import { ConnectedServices } from './viewer-connected-services';
import { isVisioTemplateId, type VisioTemplateId, type VsdxSource } from 'ooxml-core/visio/ui';
import { backstageItems, type BackstagePage } from './backstage';
import { questionBeforeChoosing } from '../files/replace-question';
import { saveProgressLabel, saveProgressStepChanged } from '../controls-chrome';
import { saveResolvingConflicts } from '../files/save-conflicts';
import { drawingSaveMeta, openFromStorage, savedDrawingExtension } from './viewer-file-commands';
import { fillTemplateThumbnails } from './template-thumbnails';
import { localizeWording } from './ribbon-localize';
import type { OfficeUiSignatureStatus } from '../notices/signature-status';
import { normalizeVisioLocale, translateRibbonText, type VisioLocale } from './ribbon-locale';
import { wireNewDrawing } from './viewer-new-drawing';
import { createHostBackstagePages, type HostBackstagePages } from '../embedding/host-backstage';
import type { VisioRegionContext } from 'ooxml-core/visio/ui';
import { EMPTY_VISIO_CUSTOMIZATION, type ResolvedVisioCustomization } from './viewer-customization';
import {
	readPdfChoice,
	showPdfRangeError,
	showPdfReport,
	syncPdfPanel,
	type PdfRangeChoice,
	type PdfReportSummary,
} from './viewer-pdf-options';
import type { HostFontsOption } from '../fonts/host-fonts';
import { registerFrameFonts } from '../fonts/frame-fonts';
import { hasPlainPictures } from './picture-filter';
import type { RenderResult } from './render-svg';

/** How long a print frame stays when the browser never reports afterprint. */
const PRINT_FRAME_TIMEOUT_MS = 60_000;
/** How long the printout waits for its pictures. */
const PRINT_PICTURES_TIMEOUT_MS = 5000;

/** What the backstage needs from the element; every action delegates to existing APIs. */
export interface BackstageHost {
	root: ShadowRoot;
	fileName(): string;
	/** The display language (`locale`, else the Options language, else the page's): see the translator. */
	locale(): string;
	/** `isStored`: it comes from the host's storage, not from this device. */
	load(source: VsdxSource, isStored?: boolean): Promise<void>;
	/** File > New: a drawing without a file, outside the room the old one was shared in. */
	startNew(template?: VisioTemplateId): Promise<void>;
	/** File > New started the drawing and host storage has not stored it yet. */
	startedNew?(): boolean;
	exportVsdx():
		| { bytes: Uint8Array; dirty: boolean; keepOriginal?: boolean }
		| Promise<{ bytes: Uint8Array; dirty: boolean; keepOriginal?: boolean }>;
	/** Until no macro of the drawing runs; undefined when none does. */
	macrosIdle?(): Promise<void> | undefined;
	exportLegacyCopy?(edits: readonly LegacyVsdEdit[]): Promise<Uint8Array>;
	/** Once its pictures are worked out; those that stay plain are marked in it. */
	exportSvg(): Promise<{ svg: string; pageIndex: number }>;
	/** The current page with what prints, not what shows; undefined without a drawing. */
	printPage(): RenderResult | undefined;
	/**
	 * A vector PDF of the chosen foreground pages with its per-page report, or a PNG of the
	 * current page (viewer-export).
	 */
	exportPicture(
		format: 'pdf' | 'png',
		pdf?: PdfRangeChoice,
	): Promise<{
		blob: Blob;
		pageIndex: number;
		report?: PdfReportSummary;
		/** A PNG with pictures that lack their blur, sharpening or noise reduction. */
		plain?: boolean;
	}>;
	closeDocument(): void;
	showOptions(): void;
	announce(message: string | undefined): void;
	noteCount(): number;
	/** File > Print > Page Setup. */
	pageSetup?(): void;
	/** Announces the cancelable `file-command` event; false when the host handles the command. */
	fileCommand?(command: VisioFileCommand): boolean;
	/** Host-owned storage for Save and Open (the element's `storage`), when set. */
	storage?(): DocumentStorage | undefined;
	/** Loads a drawing chosen in a cloud place; resolves once it is open (or rejects). */
	openCloudFile?(file: CloudOpenedFile): Promise<void>;
	/** What the drawing is now; compared after an awaited save to see whether it changed. */
	revision?(): unknown;
	/** Whether the drawing has unsaved changes; it keeps them until a save has succeeded. */
	dirty?(): boolean;
	/**
	 * Stores the text still being typed into a shape, which `dirty` does not count; undefined when
	 * there is none. False when it was refused (and the user told).
	 */
	commitText?(): Promise<boolean> | undefined;
	sourceGeneration?(): number;
	/** The drawing (as it was at `revision`) was saved to host storage under `fileName`. */
	savedToStorage?(fileName: string, revision: unknown, storage: DocumentStorage): void;
	/** Shows the stored version of the open file, which has edits of others, in its place. */
	showStored(version: DocumentStoredVersion): Promise<void>;
	/** Opens the open file again from the storage it came from. */
	reopen(version: DocumentStoredVersion): Promise<void>;
	/** Combines the drawing with a newer stored version; the usual merger without one. */
	merger?(): StorageMerger | undefined;
	/** The element under which to tell what a save did. */
	noticeAfter?(): Element;
	/** The progress of a host save as status text (undefined when it ends); `announce` for a live region. */
	saveProgress?(label: string | undefined, announce: boolean): void;
	/** A save or export failed. Return false if the embedding already reports the error. */
	fileFailed?(error: Error): boolean;
	/** The drawing as it is was downloaded, so it is saved. */
	downloaded?(): void;
	/** The host customisation: removed pages and commands, and host pages. */
	customization?(): ResolvedVisioCustomization;
	/** The context of a host File tab page. */
	regionContext?(region: string): VisioRegionContext;
	/** The host's `fonts`, registered in the print frame before it prints. */
	fonts?(): HostFontsOption;
}

/**
 * Visio's File backstage: opened from the File tab, closed with Back or Escape (focus returns to
 * File). New, Open, Save, Save As, Export, Print and Close delegate to shared source APIs.
 */
type Backstage = HTMLElement & {
	items: unknown;
	open: boolean;
	show(page?: string): void;
	close(): void;
};
type Ribbon = HTMLElement & { focusFile(): void };
/** The English wording of the backstage's own `back-label`, translated with the rest of the page. */
const BACK_LABEL = 'Back to the drawing';

const DISCARD = {
	'start a new drawing': 'Discard unsaved changes and start a new drawing?',
	'open another drawing': 'Discard unsaved changes and open another drawing?',
	'close this drawing': 'Discard unsaved changes and close this drawing?',
} as const;

const PLAIN_PICTURES =
	'The file is ready, but the blur, sharpening or noise reduction of a picture is not in it.';

export class ViewerBackstage {
	readonly #root: Backstage;
	readonly #ribbon: Ribbon;
	readonly #input: HTMLInputElement;
	#state: ViewerState | undefined;
	#items = '';
	#urls = new Set<string>();
	/** The latest save that has not ended, and the opened file it is for. */
	#pendingSave: { source: number | undefined } | undefined;
	/** The opened file (`sourceGeneration`) that was saved with edits: no longer the original. */
	#savedEdits: number | undefined;
	#asking = false;
	#previewed: RenderResult | undefined;
	/** The page to print, while its pictures are worked out. */
	#printing: RenderResult | undefined;
	/** Asks again about what changed while the file picker was open. */
	#pickedMayOpen: (() => Promise<boolean>) | undefined;
	#newDrawing: ReturnType<typeof wireNewDrawing> | undefined;
	#places: CloudPlaces | undefined;
	#services: ConnectedServices | undefined;
	#providers: readonly CloudFileProvider[] = [];
	readonly #hostPages: HostBackstagePages<VisioRegionContext>;
	constructor(private readonly host: BackstageHost) {
		this.#root = host.root.querySelector<Backstage>('office-ui-backstage')!;
		this.#hostPages = createHostBackstagePages<VisioRegionContext>(this.#root, {
			context: (region) => host.regionContext!(region),
			pageClass: 'backstage-page',
			label: '[visio-viewer]',
		});
		this.#ribbon = host.root.querySelector<Ribbon>('office-ui-ribbon')!;
		this.#input = this.#root.querySelector('.backstage-file-input')!;
	}
	get open(): boolean {
		return this.#root.open;
	}
	#custom(): ResolvedVisioCustomization {
		return this.host.customization?.() ?? EMPTY_VISIO_CUSTOMIZATION;
	}
	#locale(): VisioLocale {
		return normalizeVisioLocale(this.host.locale());
	}
	/** `text` (English) in the display language. */
	#t(text: string): string {
		return translateRibbonText(this.#locale(), text);
	}
	/** Announces `text` (English) in the display language. */
	#say(text: string): void {
		this.host.announce(this.#t(text));
	}
	/** Translates the built-in pages in place, the way the ribbon is translated. */
	#translate(): void {
		// The built-in pages are the root's own sections; host pages are divs and stay untouched.
		const sections = [...this.#root.children].filter(
			(child): child is HTMLElement => child instanceof HTMLElement && child.matches('section'),
		);
		localizeWording(
			sections.flatMap((section) => [section, ...section.querySelectorAll<HTMLElement>('*')]),
			this.#locale(),
		);
		this.#root.setAttribute('back-label', this.#t(BACK_LABEL));
	}
	/** The cloud places File > Open offers next to This device (the element's `fileProviders`). */
	setFileProviders(providers: readonly CloudFileProvider[]): void {
		this.#providers = providers;
		this.#places?.setProviders(providers);
		this.#services?.setProviders(providers);
		// Account lists these providers, as in Word and Excel: it shows only when there are some.
		if (this.#state) this.render(this.#state);
	}
	/** Shows the pages in the current display language again (after the locale changes). */
	localize(): void {
		this.#places?.setLocale(this.#locale());
		this.#services?.setLocale(this.#locale());
		if (this.#state) this.render(this.#state);
		else this.#translate();
	}
	/** Re-applies the host customisation: hidden pages, host pages and their contexts. */
	refreshCustomization(): void {
		// Hiding File while its backstage is open closes it; focus returns to the ribbon.
		if (this.#custom().fileHidden && this.open) this.hide();
		this.#hostPages.setPages(this.#custom().extraPages);
		this.#hostPages.refresh();
		if (this.#state) this.render(this.#state);
	}
	show(page: BackstagePage = 'info'): void {
		// A host that hid the File tab (`ribbon.hiddenTabs`) removed the backstage with it.
		if (this.#custom().fileHidden) return;
		if (page === 'account' && !this.#providers.length) page = 'info';
		this.#ribbon.setAttribute('file-expanded', 'true');
		this.#root.show(page);
		if (page === 'print') this.#preview();
		if (page === 'new') void fillTemplateThumbnails(this.#root);
	}
	hide(): void {
		this.#root.close();
	}
	wire(): () => void {
		const Abort = this.host.root.ownerDocument.defaultView?.AbortController ?? AbortController;
		const events = new Abort();
		const options = { signal: events.signal };
		this.#newDrawing = wireNewDrawing(
			this.host.root,
			async (template) => {
				// Ctrl+N as well as the button: a host that removed New (`open: false`) gets neither.
				if (this.#custom().commands.has('new-blank')) return;
				if (!this.#announce('new')) return;
				const typed = this.host.commitText?.();
				if (typed && !(await typed)) return;
				if (this.host.dirty?.() && !(await this.#discard('start a new drawing'))) return;
				await this.host.startNew(template);
			},
			() => !!(this.#state?.loading || this.#state?.edit.busy),
			this.host.announce,
		);
		this.#services = new ConnectedServices(this.#root);
		this.#services.setLocale(this.#locale());
		this.#services.setProviders(this.#providers);
		const openSection = this.#root.querySelector<HTMLElement>('[data-backstage-page="open"]');
		if (openSection) {
			this.#places = new CloudPlaces(
				openSection,
				(file) => void this.#openCloud(file),
				events.signal,
			);
			this.#places.setLocale(this.#locale());
			this.#places.setProviders(this.#providers);
		}
		this.#ribbon.addEventListener(
			'office-ribbon-file',
			() => (this.open ? this.hide() : this.show()),
			options,
		);
		this.#root.addEventListener(
			'office-backstage-select',
			(event) => {
				const id = (event as CustomEvent<{ id: string }>).detail.id;
				if (this.#hostPages.show(id)) return;
				if (id === 'save') this.#download();
				else if (id === 'close') void this.#close();
				else if (id === 'options') {
					// Visio opens its Options dialog over the drawing, not a backstage page.
					this.hide();
					this.host.showOptions();
				} else if (id === 'print') this.#preview();
				else if (id === 'new') void fillTemplateThumbnails(this.#root);
			},
			options,
		);
		// Back, Escape or a command closed the backstage: return focus to File.
		this.#root.addEventListener(
			'office-backstage-close',
			() => {
				this.#ribbon.setAttribute('file-expanded', 'false');
				this.#ribbon.focusFile();
				this.#previewed?.dispose();
				this.#previewed = undefined;
			},
			options,
		);
		this.#root.addEventListener(
			'click',
			(event) => {
				const action = (event.target as Element).closest?.<HTMLButtonElement>(
					'[data-backstage-action]',
				);
				if (action && !action.disabled) this.#run(action.dataset.backstageAction!);
			},
			options,
		);
		this.#input.addEventListener(
			'change',
			() => {
				const file = this.#input.files?.[0];
				this.#input.value = '';
				const mayOpen = this.#pickedMayOpen;
				this.#pickedMayOpen = undefined;
				if (file) void this.#load(file, mayOpen);
			},
			options,
		);
		return () => {
			this.#newDrawing?.dispose();
			this.#hostPages.destroy();
			events.abort();
			for (const url of this.#urls) URL.revokeObjectURL(url);
			this.#urls.clear();
			this.#previewed?.dispose();
			this.#printing?.dispose();
			this.#printing = undefined;
		};
	}
	#announce(command: VisioFileCommand): boolean {
		return this.host.fileCommand?.(command) ?? true;
	}
	/** Asks whether the unsaved changes may go, so that the user can do `next`. */
	async #discard(next: keyof typeof DISCARD): Promise<boolean> {
		// Ctrl+N still arrives while the question shows.
		if (this.#asking) return false;
		this.#asking = true;
		try {
			return await confirmDialog({
				host: this.host.root,
				title: this.#t('Unsaved changes'),
				message: this.#t(DISCARD[next]),
				confirmLabel: this.#t('Discard'),
				cancelLabel: this.#t('Cancel'),
				tone: 'danger',
			});
		} finally {
			this.#asking = false;
		}
	}
	async #open(): Promise<void> {
		if (!this.#announce('open')) return;
		const typed = this.host.commitText?.();
		if (typed && !(await typed)) return;
		// Asked before the file is chosen, as Word and Excel do.
		const mayOpen = await questionBeforeChoosing({
			mayLose: () => this.host.dirty?.() ?? false,
			version: () => String(this.host.revision?.()),
			ask: () => this.#discard('open another drawing'),
		});
		if (!mayOpen) return;
		const storage = this.host.storage?.();
		if (!storage?.open) {
			this.#pickedMayOpen = mayOpen;
			return this.#input.click();
		}
		try {
			const file = await openFromStorage(storage, this.host.root.ownerDocument);
			if (file) await this.#load(file, mayOpen, true);
		} catch (error) {
			this.host.announce(error instanceof Error ? error.message : String(error));
		}
	}
	/** Opens a chosen file unless `mayOpen` finds newer changes that the user keeps. */
	async #load(file: File, mayOpen?: () => Promise<boolean>, isStored = false): Promise<void> {
		try {
			const typed = mayOpen && this.host.commitText?.();
			if (typed && !(await typed)) return;
			if (mayOpen && !(await mayOpen())) return;
			this.hide();
			await this.host.load(file, isStored);
		} catch (error) {
			this.host.announce(error instanceof Error ? error.message : String(error));
		}
	}
	async #openCloud(file: CloudOpenedFile): Promise<void> {
		if (this.#custom().commands.has('open') || !this.#announce('open')) return;
		if (!this.host.openCloudFile) return;
		const typed = this.host.commitText?.();
		if (typed && !(await typed)) return;
		if (this.host.dirty?.() && !(await this.#discard('open another drawing'))) return;
		this.host
			.openCloudFile(file)
			.then(() => this.hide())
			.catch((error: unknown) =>
				this.host.announce(error instanceof Error ? error.message : String(error)),
			);
	}
	#run(action: string): void {
		if (this.#custom().commands.has(action)) return;
		if (action === 'open') void this.#open();
		else if (action === 'new-blank') this.#newDrawing?.run();
		else if (action.startsWith('new-template:')) {
			const id = action.slice('new-template:'.length);
			if (isVisioTemplateId(id)) this.#newDrawing?.run(id);
		} else if (action === 'download') this.#download();
		else if (action === 'legacy-text-copy') void this.#legacyTextCopy();
		else if (action === 'export-svg') this.#exportSvg();
		else if (action === 'export-pdf' || action === 'export-png')
			void this.#exportPicture(action === 'export-pdf' ? 'pdf' : 'png');
		else if (action === 'print') this.#print();
		else if (action === 'page-setup') {
			this.hide();
			this.host.pageSetup?.();
		}
	}
	#reportFileFailure(cause: unknown): void {
		const error = cause instanceof Error ? cause : new Error(String(cause));
		const handled = error.name === 'AbortError' || this.host.fileFailed?.(error) === false;
		this.host.announce(handled ? undefined : error.message);
	}
	#save(blob: Blob, name: string): void {
		const doc = this.host.root.ownerDocument;
		const url = URL.createObjectURL(blob);
		this.#urls.add(url);
		const anchor = doc.createElement('a');
		anchor.href = url;
		anchor.download = name;
		anchor.hidden = true;
		try {
			this.host.root.append(anchor);
			anchor.click();
		} catch (error) {
			this.#urls.delete(url);
			URL.revokeObjectURL(url);
			throw error;
		} finally {
			anchor.remove();
		}
		// Keep the URL alive through browser download dispatch, then release it.
		doc.defaultView?.setTimeout(() => {
			if (this.#urls.delete(url)) URL.revokeObjectURL(url);
		}, 1000);
	}
	#base(): string {
		return this.host.fileName().replace(/\.vs[dt][xm]?$/i, '') || 'Drawing';
	}
	#legacyTarget(state: ViewerState) {
		if (
			!state.canEdit ||
			!this.host.exportLegacyCopy ||
			this.#custom().commands.has('download') ||
			state.document?.format !== 'vsd' ||
			!state.selectedShapes.length
		)
			return;
		const page = state.document.pages[state.pageIndex];
		if (!page || state.selectedShapes.some((s) => s.pageId && s.pageId !== page.id)) return;
		const ids = new Set(state.selectedShapes.map((s) => s.id));
		const pending = [...page.shapes];
		let original: string | undefined;
		while (pending.length && ids.size) {
			const shape = pending.pop()!;
			if (ids.delete(shape.id)) {
				const value = shape.text.plainText;
				if (
					!value ||
					/[\u0000-\u001f\u007f\ufffc]/u.test(value) ||
					(original !== undefined && original !== value)
				)
					return;
				original = value;
			}
			for (const child of shape.children) pending.push(child);
		}
		if (ids.size || !original) return;
		return { pageId: page.id, original };
	}
	async #legacyTextCopy(): Promise<void> {
		const state = this.#state;
		if (!state || state.loading || state.edit.busy || this.saving || !this.host.exportLegacyCopy)
			return;
		const target = this.#legacyTarget(state);
		if (!target) return;
		const { pageId, original } = target;
		const source = this.host.sourceGeneration?.();
		const current = () =>
			source === this.host.sourceGeneration?.() &&
			this.#state?.document === state.document &&
			!!this.#state?.canEdit &&
			this.#state.selectedShapes === state.selectedShapes &&
			this.#state.pageIndex === state.pageIndex &&
			!this.#custom().commands.has('download');
		const save = this.#beginSave();
		try {
			const text = await promptDialog({
				host: this.host.root,
				title: `${this.#t('Replace text in a .vsd copy')} (${state.selectedShapes.length})`,
				message: this.#t(
					'Only the downloaded copy changes. Some compressed records cannot fit the new text.',
				),
				label: this.#t('Text'),
				defaultValue: original,
				confirmLabel: this.#t('Download a copy'),
				cancelLabel: this.#t('Close'),
			});
			if (text === null || !current()) return;
			if (text.length !== original.length)
				return this.#say(
					'Select shapes with identical plain text. The replacement must have the same length.',
				);
			const bytes = await this.host.exportLegacyCopy(
				state.selectedShapes.map(({ id }) => ({
					type: 'replace-plain-text',
					pageId,
					shapeId: id,
					original,
					text,
				})),
			);
			if (!current()) return;
			this.#save(
				new Blob([new Uint8Array(bytes)], { type: 'application/vnd.visio' }),
				// A template keeps its own ending: the copy is the same file with other text.
				`${this.#base()}-copy.${/\.vst$/i.test(this.host.fileName()) ? 'vst' : 'vsd'}`,
			);
			this.hide();
			this.#say('Downloaded a copy of the drawing.');
		} catch (error) {
			this.#reportFileFailure(error);
		} finally {
			this.#endSave(save);
		}
	}
	/** Save: download the edited drawing as a copy (File > Save and the Quick Access Toolbar). */
	download(): void {
		this.#download();
	}
	#download(): void {
		// One save at a time: a Save while a host save is pending is ignored, not queued. A host
		// that removed Save (`save: false`) gets neither `file-command` nor `storage.save`.
		if (
			!this.#state?.edit.sourceAvailable ||
			this.saving ||
			this.#custom().commands.has('download')
		)
			return;
		if (!this.#announce('save')) return;
		const storage = this.host.storage?.();
		if (storage) return void this.#saveToStorage(storage);
		void this.#downloadCopy();
	}
	async #downloadCopy(): Promise<void> {
		const save = this.#beginSave();
		try {
			const source = this.host.sourceGeneration?.();
			// What a macro that runs still writes is in the saved bytes, so it is no later edit.
			const running = this.host.macrosIdle?.();
			if (running) await running;
			if (source !== this.host.sourceGeneration?.()) return;
			const revision = this.host.revision?.();
			const result = await this.host.exportVsdx();
			const extension = await savedDrawingExtension(this.host.fileName(), result.bytes);
			if (source !== this.host.sourceGeneration?.()) return;
			this.#save(
				new Blob([new Uint8Array(result.bytes)], {
					type: documentMimeType(`Drawing.${extension}`),
				}),
				`${this.#base()}-${result.dirty || this.#savedEdits === source ? 'edited' : 'original'}-copy.${extension}`,
			);
			if (!result.keepOriginal && revision === this.host.revision?.()) {
				if (result.dirty) this.#savedEdits = source;
				this.host.downloaded?.();
			}
			this.hide();
			this.#say('Downloaded a copy of the drawing.');
		} catch (error) {
			this.#reportFileFailure(error);
		} finally {
			this.#endSave(save);
		}
	}
	/** True while a save of the open drawing is pending; one of a drawing left meanwhile is not. */
	get saving(): boolean {
		return !!this.#pendingSave && this.#pendingSave.source === this.host.sourceGeneration?.();
	}
	#beginSave() {
		return (this.#pendingSave = { source: this.host.sourceGeneration?.() });
	}
	/** False when another drawing's save began meanwhile, whose state must stay. */
	#endSave(save: { source: number | undefined }): boolean {
		if (this.#pendingSave !== save) return false;
		this.#pendingSave = undefined;
		return true;
	}
	async #saveToStorage(storage: DocumentStorage): Promise<void> {
		const save = this.#beginSave();
		try {
			const source = this.host.sourceGeneration?.();
			const running = this.host.macrosIdle?.();
			if (running) await running;
			if (source !== this.host.sourceGeneration?.()) return;
			let revision = this.host.revision?.();
			const { bytes, dirty, keepOriginal } = await this.host.exportVsdx();
			if (source !== this.host.sourceGeneration?.()) return;
			this.hide();
			let last: DocumentSaveProgress | undefined;
			const startedNew = this.host.startedNew?.();
			const meta = await drawingSaveMeta(bytes, this.host.fileName(), {
				keepOriginal,
				startedNew,
				onProgress: (progress) => {
					if (source !== this.host.sourceGeneration?.()) return;
					const announce = saveProgressStepChanged(last, progress);
					last = progress;
					this.host.saveProgress?.(
						saveProgressLabel(progress, (text) => this.#t(text)),
						announce,
					);
				},
			});
			const merge = this.host.merger?.();
			const result = await saveResolvingConflicts({
				storage,
				bytes,
				meta: merge ? { ...meta, merge } : meta,
				host: this.host.root,
				locale: () => this.host.locale(),
				isEdited: () =>
					source !== this.host.sourceGeneration?.() || revision !== this.host.revision?.(),
				showCombined: async (version) => {
					await this.host.showStored(version);
					revision = this.host.revision?.();
				},
				openLatest: (version) => this.host.reopen(version),
				noticeAfter: () => this.host.noticeAfter?.(),
			});
			if (source !== this.host.sourceGeneration?.() || keepOriginal || result.keepOriginal) return;
			if (dirty) this.#savedEdits = source;
			this.host.savedToStorage?.(result.fileName, revision, storage);
			// The host stored the drawing as it was when Save was chosen. Say so even when it was
			// edited meanwhile: those edits keep it dirty, but the save itself succeeded.
			this.#say('Saved the drawing.');
		} catch (error) {
			this.#reportFileFailure(error);
		} finally {
			if (this.#endSave(save)) this.host.saveProgress?.(undefined, false);
		}
	}
	async #exportSvg(): Promise<void> {
		this.hide();
		this.#say('Preparing the SVG...');
		try {
			const result = await this.host.exportSvg();
			this.#save(
				new Blob([result.svg], { type: 'image/svg+xml;charset=utf-8' }),
				`${this.#base()}-page-${result.pageIndex + 1}.svg`,
			);
			this.#say(
				hasPlainPictures(result.svg)
					? PLAIN_PICTURES
					: 'SVG export requested. This is an approximate snapshot.',
			);
		} catch (error) {
			this.#reportFileFailure(error);
		}
	}
	async #exportPicture(format: 'pdf' | 'png'): Promise<void> {
		let choice: PdfRangeChoice | undefined;
		if (format === 'pdf') {
			// The Export page stays open so users can fix a range or see the per-page report.
			showPdfReport(this.#root, undefined);
			const count = this.#state?.document?.pages.filter((page) => !page.isBackground).length ?? 0;
			const result = readPdfChoice(this.#root, count);
			if ('invalid' in result) {
				showPdfRangeError(this.#root, result.invalid);
				return;
			}
			showPdfRangeError(this.#root);
			choice = result.choice;
		} else this.hide();
		this.#say(format === 'pdf' ? 'Preparing the PDF...' : 'Preparing the PNG...');
		try {
			const { blob, pageIndex, report, plain } = await this.host.exportPicture(format, choice);
			const name = format === 'pdf' ? this.#base() : `${this.#base()}-page-${pageIndex + 1}`;
			this.#save(blob, `${name}.${format}`);
			if (report) {
				showPdfReport(this.#root, report);
				this.#translate();
			}
			const degraded = report?.pages.filter(
				(page) => page.mode === 'picture' || page.degraded.length,
			);
			this.#say(
				format === 'png'
					? plain
						? PLAIN_PICTURES
						: 'PNG export requested. Pages are pictures of the approximate rendering.'
					: report?.pdfA?.conformant === false
						? 'PDF export requested, but the file is not PDF/A; see the report on the Export page.'
						: degraded?.length
							? `PDF export requested. ${degraded.length} page(s) lost something; see the report on the Export page.`
							: 'PDF export requested.',
			);
		} catch (error) {
			this.#reportFileFailure(error);
		}
	}
	/** The shared print preview shows an inert clone of a rendered page, never parsed markup. */
	#preview(): void {
		const preview = this.#root.querySelector<HTMLElement & { pages: Node[] }>(
			'office-ui-print-preview',
		)!;
		this.#previewed?.dispose();
		this.#previewed = this.host.printPage();
		const page = this.#previewed;
		const show = () => {
			if (page === this.#previewed) preview.pages = page ? [page.svg] : [];
		};
		show();
		// The preview shows a copy, so it is given the page again.
		void page?.ready?.then(show);
	}
	async #print(): Promise<void> {
		// Asked again while it waits, it prints once.
		this.#printing?.dispose();
		this.#printing = undefined;
		const page = this.host.root.ownerDocument.body && this.host.printPage();
		if (!page) return;
		if (page.ready) {
			const source = this.host.sourceGeneration?.();
			this.#printing = page;
			this.#say('Preparing to print...');
			await page.ready;
			// The viewer went away, or a later request took over.
			if (this.#printing !== page) return;
			this.#printing = undefined;
			this.host.announce(undefined);
			if (source !== this.host.sourceGeneration?.()) return page.dispose();
		}
		this.#printPage(page);
	}
	#printPage(page: RenderResult): void {
		const doc = this.host.root.ownerDocument;
		const frame = doc.createElement('iframe');
		frame.setAttribute('aria-hidden', 'true');
		// The printout needs no script: the page's own window reads the frame's document and prints it.
		frame.setAttribute('sandbox', 'allow-same-origin allow-modals');
		frame.style.cssText = 'position:fixed;width:0;height:0;border:0;visibility:hidden';
		doc.body.append(frame);
		const target = frame.contentDocument;
		const view = frame.contentWindow;
		if (!target || !view) {
			page.dispose();
			return frame.remove();
		}
		const paper = target.importNode(page.svg, true);
		paper.setAttribute('width', '100%');
		const pictures = [...paper.querySelectorAll('image')].map(
			(picture) =>
				new Promise((resolve) => {
					picture.addEventListener('load', resolve);
					picture.addEventListener('error', resolve);
				}),
		);
		target.body.style.margin = '0';
		target.body.append(paper);
		const fonts = registerFrameFonts(target, this.host.fonts?.());
		let safety: ReturnType<typeof setTimeout> | undefined;
		const cleanup = () => {
			clearTimeout(safety);
			view.removeEventListener('afterprint', cleanup);
			fonts?.dispose();
			page.dispose();
			frame.remove();
		};
		view.addEventListener('afterprint', cleanup, { once: true });
		// A browser that never fires afterprint must not leave the hidden frame behind.
		safety = setTimeout(cleanup, PRINT_FRAME_TIMEOUT_MS);
		const print = () => {
			view.focus();
			view.print();
		};
		// The host's faces and the pictures load into the frame first, so the printout has them.
		if (fonts || pictures.length)
			void Promise.all([
				fonts?.ready,
				Promise.race([
					Promise.all(pictures),
					new Promise((resolve) => setTimeout(resolve, PRINT_PICTURES_TIMEOUT_MS)),
				]),
			]).then(print);
		else print();
	}
	async #close(): Promise<void> {
		if (!this.#state?.document) return;
		const typed = this.host.commitText?.();
		if (typed && !(await typed)) return;
		if (this.host.dirty?.() && !(await this.#discard('close this drawing'))) return;
		this.hide();
		this.host.closeDocument();
	}
	render(state: ViewerState): void {
		this.#state = state;
		const page = state.document?.pages[state.pageIndex];
		const set = (key: string, value: string) => {
			const node = this.#root.querySelector(`[data-info="${key}"]`);
			if (node) node.textContent = value;
		};
		// The name and page are the document's own text (kept as written); their fallbacks are wording.
		set(
			'name',
			state.document
				? this.host.fileName() || this.#t('Untitled drawing')
				: this.#t('No drawing open'),
		);
		set('pages', String(state.document?.pages.length ?? 0));
		syncPdfPanel(this.#root, state.document);
		set('page', page?.name ?? this.#t('None'));
		set('size', page ? `${page.width} × ${page.height} in` : 'None');
		set('shapes', page ? `${page.shapes.length} top-level` : 'None');
		set(
			'state',
			state.document && state.document.format !== 'vsdx'
				? state.document.format === 'vdx'
					? 'Legacy VDX preview (read only)'
					: 'Legacy VSD preview (read only)'
				: !state.edit.sourceAvailable
					? state.document
						? 'Preview (read-only)'
						: 'None'
					: state.edit.dirty
						? 'Edited copy (not saved)'
						: this.#savedEdits !== undefined && this.#savedEdits === this.host.sourceGeneration?.()
							? 'Saved'
							: 'Original',
		);
		const signatures = this.#root.querySelector<OfficeUiSignatureStatus>(
			'[data-testid="signature-panel"]',
		);
		if (signatures) {
			signatures.locale = this.#locale();
			signatures.summary = state.document?.signatures;
		}
		const notes = this.host.noteCount();
		this.#root.querySelector('.backstage-note-count')!.textContent = notes
			? `${notes === 1 ? 'One part' : `${notes} parts`} of this drawing ${notes === 1 ? 'is' : 'are'} shown approximately or not at all:`
			: 'No compatibility notes.';
		const busy = state.loading || state.edit.busy;
		for (const tile of this.#root.querySelectorAll<HTMLButtonElement>(
			'[data-backstage-action="new-blank"], [data-backstage-action^="new-template:"]',
		)) {
			tile.disabled = busy;
			tile.title = busy ? 'Wait for the current document operation.' : '';
		}
		const saveReason =
			state.document && state.document.format !== 'vsdx'
				? state.document.format === 'vdx'
					? 'Legacy VDX drawings are read only here.'
					: 'Legacy VSD drawings are read only here.'
				: 'Open a .vsdx file to save a copy.';
		const saveDisabled = !state.edit.sourceAvailable || busy;
		const binary = this.#root.querySelector<HTMLButtonElement>(
			'[data-backstage-action="legacy-text-copy"]',
		);
		if (binary) {
			binary.hidden =
				state.document?.format !== 'vsd' ||
				!this.host.exportLegacyCopy ||
				this.#custom().commands.has('download');
			binary.disabled = busy || !this.#legacyTarget(state);
		}
		for (const download of this.#root.querySelectorAll<HTMLButtonElement>(
			'[data-backstage-action="download"]',
		)) {
			download.disabled = saveDisabled;
			download.title = saveDisabled ? saveReason : '';
		}
		const setup = this.#root.querySelector<HTMLButtonElement>(
			'[data-backstage-action="page-setup"]',
		);
		if (setup) {
			setup.disabled = !state.canEdit || !state.edit.sourceAvailable || busy || !page;
			setup.title = setup.disabled ? 'Open a .vsdx file to change the page setup.' : '';
		}
		// Rebuild the navigation only when Save or Close change, so focus stays put.
		const hidden = this.#custom().backstagePages;
		// The navigation is shadow-rendered, so its labels are translated here, not by the walk.
		const items = this.#hostPages.items(
			backstageItems({
				save: { disabled: saveDisabled, ...(saveDisabled ? { title: saveReason } : {}) },
				close: { disabled: !state.document },
			})
				.filter(
					(item) => !hidden.has(item.id) && (item.id !== 'account' || this.#providers.length > 0),
				)
				.map((item) => ({
					...item,
					label: this.#t(item.label),
					...(item.title ? { title: this.#t(item.title) } : {}),
				})),
		);
		const key = JSON.stringify([this.#locale(), items]);
		if (key !== this.#items) {
			this.#items = key;
			this.#root.items = items;
		}
		for (const node of this.#root.querySelectorAll<HTMLButtonElement>(
			'[data-backstage-action^="export-"], [data-backstage-action="print"]',
		))
			node.disabled = !page || busy;
		this.#translate();
	}
}
