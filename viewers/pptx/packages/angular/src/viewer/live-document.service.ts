/**
 * live-document.service.ts: the live changes of the open presentation
 * (`createLiveDocumentController` in `ooxml-ui/pptx`) over this binding's loader and editor.
 *
 * What others store in the open file is shown as it arrives, and this person's edits are stored
 * without a command, when the storage of the open document has `live`. The viewer component binds
 * the few values it alone owns. Provide it once per viewer (`POWER_POINT_VIEWER_PROVIDERS`).
 */
import { computed, DestroyRef, effect, inject, Injectable, untracked } from '@angular/core';
import { createLiveDocumentController, titleBarLiveView } from 'ooxml-ui/pptx';
import type {
	DeckSaveIntent,
	LiveDeckFields,
	LiveDeckUpdate,
	LiveDocumentHost,
	LiveDocumentView,
	OpenDeckFields,
} from 'ooxml-ui/pptx';

import { controllerSignal } from './controller-signal';
import { EditorStateService } from './editor-state.service';
import { LoadContentService } from './load-content.service';
import { buildSaveSlides } from './template-mode';

/** What the viewer component lends the live changes. */
export interface LiveDocumentBinding extends Pick<
	LiveDocumentHost,
	'root' | 'saved' | 'isBusy' | 'options' | 'documents' | 'notify' | 'translate' | 'onStatus'
> {
	view(): Omit<LiveDocumentView, 'isLoaded'>;
	saveIntent(): DeckSaveIntent;
	activeSlide(): number;
	showSlide(index: number): void;
	/** The loader is about to hold other slides that the editor has already. */
	editorHolds(slides: readonly unknown[]): void;
}

const NO_DOCUMENT: Omit<LiveDocumentView, 'isLoaded'> = {
	storage: undefined,
	fileName: undefined,
	isNew: false,
	isShared: false,
	isProtected: false,
	canEdit: false,
	isEnabled: false,
};

@Injectable()
export class LiveDocumentService {
	private readonly loader = inject(LoadContentService);
	private readonly editor = inject(EditorStateService);
	private host: LiveDocumentBinding | undefined;

	readonly controller = createLiveDocumentController({
		root: () => this.host?.root() ?? null,
		handler: () => this.loader.getHandler() ?? null,
		fields: () => this.openFields(),
		sources: () => [this.loader.tableStylesToDelete(), this.loader.embedFonts()],
		mediaUrls: () => this.loader.mediaDataUrls(),
		rewriteHistory: (map) => this.editor.rewriteHistory(map),
		install: (update) => this.install(update),
		isDirty: () => this.editor.dirty(),
		markDirty: () => this.editor.dirty.set(true),
		saved: () => this.host?.saved(),
		isBusy: () => this.host?.isBusy() ?? true,
		options: () => this.host?.options?.(),
		serialize: () =>
			this.loader.saveSlides(
				() => buildSaveSlides(this.editor.slides(), this.editor.templateElementsBySlideId()),
				undefined,
				this.editor.sections(),
				this.host?.saveIntent(),
			),
		load: () => this.loader.getLoadOptions(),
		translate: (key) => this.host?.translate(key) ?? key,
		notify: (toast) => this.host?.notify?.(toast),
		view: () => ({
			...(this.host?.view() ?? NO_DOCUMENT),
			isLoaded:
				!this.loader.loading() &&
				!this.loader.deckLoading() &&
				!this.loader.error() &&
				this.loader.getHandler() !== undefined,
		}),
		documents: {
			isPicked: () => this.host?.documents.isPicked() ?? false,
			savedAs: (fileName) => this.host?.documents.savedAs(fileName),
			track: (write) => (this.host ? this.host.documents.track(write) : write()),
		},
		onStatus: (status) => this.host?.onStatus(status),
	});

	private readonly state = controllerSignal(this.controller);
	/** What the title bar shows of them; `undefined` without any. */
	readonly view = computed(() => titleBarLiveView(this.state(), this.editor.dirty()));

	constructor() {
		// Follows every signal that decides whether and how the open file is followed.
		effect(() => this.controller.sync());
		inject(DestroyRef).onDestroy(() => this.controller.dispose());
	}

	/** Wire the viewer's accessors (called once from the component constructor). */
	bind(host: LiveDocumentBinding): void {
		this.host = host;
	}

	private openFields(): OpenDeckFields {
		const { loader, editor } = this;
		return {
			slides: editor.slides() as LiveDeckFields['slides'],
			templates: editor.templateElementsBySlideId(),
			sections: editor.sections() as LiveDeckFields['sections'],
			customShows: loader.customShows(),
			canvasSize: loader.canvasSize(),
			slideSize: loader.slideSizeEmu() as LiveDeckFields['slideSize'],
			notesCanvasSize: loader.notesCanvasSize(),
			firstSlideNumber: loader.firstSlideNumber(),
			theme: loader.theme(),
			themeColorMap: loader.themeColorMap(),
			themeOptions: loader.themeOptions(),
			slideMasters: loader.slideMasters(),
			notesMaster: loader.notesMaster(),
			handoutMaster: loader.handoutMaster(),
			headerFooter: editor.headerFooter(),
			presentationProperties: loader.presentationProperties(),
			viewProperties: loader.viewProperties(),
			coreProperties: loader.coreProperties(),
			appProperties: loader.appProperties(),
			customProperties: loader.customProperties(),
			tagCollections: loader.tagCollections(),
			tableStyleMap: loader.tableStyleMap(),
			tableStylesDefaultId: loader.tableStylesDefaultId(),
			embeddedFonts: loader.embeddedFonts(),
			hasMacros: loader.hasMacros(),
			signatures: loader.signatureSummary(),
			modifyVerifier: loader.parsedData()?.modifyVerifier,
			modernCommentAuthors: loader.modernCommentAuthors(),
		};
	}

	private install(update: LiveDeckUpdate): void {
		untracked(() => {
			const { fields } = update;
			const index = this.host?.activeSlide() ?? 0;
			const active = update.slideAt(this.editor.slides(), index, fields.slides);
			const slides = buildSaveSlides(fields.slides, fields.templates);
			this.host?.editorHolds(slides);
			this.loader.adoptVersion(update, slides);
			this.editor.adoptVersion(update);
			if (active !== index) {
				this.host?.showSlide(active);
			}
		});
	}
}
