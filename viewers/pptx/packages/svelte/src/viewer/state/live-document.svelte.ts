import { buildSaveSlides, createLiveDocumentController, titleBarLiveView } from 'ooxml-ui/pptx';
import type {
	LiveDeckFields,
	LiveDeckStep,
	LiveDeckUpdate,
	LiveDocumentController,
	LiveDocumentHost,
	LiveDocumentView,
	OpenDeckFields,
	TitleBarLiveView,
} from 'ooxml-ui/pptx';

import type { EditorSnapshot } from '../editor/editor-document-state';
import type { EditorState } from '../editor/editor-state.svelte';
import { controllerState } from './controller-state';
import type { PresentationLoader } from './presentation-loader.svelte';
import type { ViewerState } from './viewer-state.svelte';

export interface LiveDocumentDeps extends Pick<
	LiveDocumentHost,
	'root' | 'saved' | 'isBusy' | 'options' | 'documents' | 'notify' | 'translate' | 'onStatus'
> {
	loader: PresentationLoader;
	editor: EditorState;
	viewer: ViewerState;
	view(): Omit<LiveDocumentView, 'isLoaded'>;
}

export interface LiveDocumentState {
	readonly controller: LiveDocumentController;
	/** What the title bar shows of the live changes (reactive). */
	readonly view: TitleBarLiveView | undefined;
}

const toStep = ({ templateElementsBySlideId, ...parts }: EditorSnapshot): LiveDeckStep => ({
	...parts,
	templates: templateElementsBySlideId,
});
const fromStep = ({ templates, ...parts }: LiveDeckStep): EditorSnapshot =>
	({ ...parts, templateElementsBySlideId: templates }) as EditorSnapshot;

function openFields(editor: EditorState, loader: PresentationLoader): OpenDeckFields {
	return {
		slides: editor.slides,
		templates: editor.templateElementsBySlideId,
		sections: editor.sections,
		customShows: editor.customShows,
		canvasSize: loader.canvasSize,
		slideSize: loader.slideSize as OpenDeckFields['slideSize'],
		notesCanvasSize: loader.notesCanvasSize,
		firstSlideNumber: loader.firstSlideNumber,
		theme: editor.theme,
		themeOptions: loader.themeOptions,
		slideMasters: editor.slideMasters,
		notesMaster: editor.notesMaster,
		handoutMaster: editor.handoutMaster,
		headerFooter: editor.headerFooter,
		presentationProperties: editor.presentationProperties,
		viewProperties: editor.viewProperties,
		coreProperties: editor.coreProperties,
		appProperties: editor.appProperties,
		customProperties: editor.customProperties,
		tagCollections: editor.tagCollections,
		tableStyleMap: loader.tableStyleMap,
		tableStylesDefaultId: loader.tableStylesDefaultId,
		embeddedFonts: loader.embeddedFonts,
		hasMacros: loader.hasMacros,
		signatures: loader.signatures,
		modifyVerifier: loader.modifyVerifier,
		commentAuthors: editor.commentAuthors,
		modernCommentAuthors: editor.modernCommentAuthors,
	};
}

function installInEditor(editor: EditorState, fields: LiveDeckFields): void {
	editor.slides = fields.slides;
	editor.templateElementsBySlideId = fields.templates;
	editor.sections = fields.sections;
	editor.theme = fields.theme;
	editor.slideMasters = fields.slideMasters;
	editor.notesMaster = fields.notesMaster;
	editor.handoutMaster = fields.handoutMaster;
	const metadata = editor.presentationMetadata;
	metadata.headerFooter = fields.headerFooter;
	metadata.presentationProperties = fields.presentationProperties;
	metadata.customShows = fields.customShows;
	editor.viewProperties = fields.viewProperties;
	editor.coreProperties = fields.coreProperties;
	editor.appProperties = fields.appProperties;
	editor.customProperties = fields.customProperties;
	editor.tagCollections = fields.tagCollections;
	editor.commentAuthors = fields.commentAuthors;
	editor.modernCommentAuthors = fields.modernCommentAuthors;
	// Tells autosave that this change of the slides is no edit.
	editor.arrivalNonce += 1;
}

/**
 * The live changes of the open presentation (`createLiveDocumentController` in `ooxml-ui/pptx`).
 * Call it while the viewer is set up: it follows the state from its own effect.
 */
export function useLiveDocument(deps: LiveDocumentDeps): LiveDocumentState {
	const { loader, editor, viewer } = deps;

	function install(update: LiveDeckUpdate): void {
		const { fields } = update;
		const active = update.slideAt(editor.slides, viewer.current, fields.slides);
		const hasNewFonts = fields.embeddedFonts !== loader.embeddedFonts;
		editor.history.controller.rewrite((snapshot) => fromStep(update.step(toStep(snapshot))));
		loader.adoptVersion(update, buildSaveSlides(fields.slides, fields.templates));
		installInEditor(editor, fields);
		if (hasNewFonts) {
			editor.adoptEmbeddedFontFamilies(fields.embeddedFonts.map((font) => font.name));
		}
		editor.selection.prune(update.hasElement);
		viewer.setSlideCount(fields.slides.length);
		// The same slide at another place: what is selected on it stays selected.
		if (active !== viewer.current) {
			viewer.goToWithSelection(active);
		}
	}

	const controller = createLiveDocumentController({
		root: deps.root,
		handler: () => loader.handler,
		fields: () => openFields(editor, loader),
		sources: () => [loader.tableStylesToDelete],
		mediaUrls: () => loader.mediaDataUrls,
		rewriteHistory: (map) =>
			editor.history.controller.rewrite((snapshot) => {
				const step = toStep(snapshot);
				const next: LiveDeckStep = map(step);
				return next === step ? snapshot : fromStep(next);
			}),
		install,
		isDirty: () => editor.dirty,
		markDirty() {
			editor.dirty = true;
		},
		saved: deps.saved,
		isBusy: deps.isBusy,
		options: () => deps.options?.(),
		serialize: () => editor.serialize(),
		load: () => loader.getLoadOptions(),
		translate: deps.translate,
		notify: deps.notify,
		view: () => ({
			...deps.view(),
			isLoaded: !loader.loading && !loader.deckLoading && !loader.error && loader.handler !== null,
		}),
		documents: deps.documents,
		onStatus: deps.onStatus,
	});
	$effect(() => controller.sync());
	$effect(() => controller.stop);
	const state = controllerState(controller);
	return {
		controller,
		get view() {
			return titleBarLiveView(state.current, editor.dirty);
		},
	};
}
