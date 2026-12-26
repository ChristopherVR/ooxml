import { createLiveDocumentController } from 'ooxml-ui/pptx';
import type {
	LiveDeckFields,
	LiveDeckStep,
	LiveDeckUpdate,
	LiveDocumentController,
	LiveDocumentHost,
	LiveDocumentView,
	OpenDeckFields,
} from 'ooxml-ui/pptx';

import type { EditorController } from './editor';
import type { EditorSnapshot } from './editor/editor-operations';
import { storeTheme } from './editor/editor-theme-history';
import type { LoadingController } from './loading-controller';
import type { Store, ViewerState } from './state';

export interface VanillaLiveDocumentDeps extends Pick<
	LiveDocumentHost,
	'root' | 'saved' | 'isBusy' | 'options' | 'documents' | 'translate' | 'onStatus'
> {
	getStore(): Store<ViewerState>;
	getEditor(): EditorController;
	getLoading(): LoadingController;
	getLimits(): ReturnType<LiveDocumentHost['load']>['limits'];
	view(): Omit<LiveDocumentView, 'isLoaded'>;
}

const toStep = ({ templateElementsBySlideId, ...parts }: EditorSnapshot): LiveDeckStep => ({
	...parts,
	templates: templateElementsBySlideId,
});
const fromStep = (step: LiveDeckStep, was: EditorSnapshot): EditorSnapshot => {
	const { templates, ...parts } = step;
	return { ...was, ...parts, templateElementsBySlideId: templates } as EditorSnapshot;
};

/** The fields of the store that a version brings, but for the theme, which the store takes apart. */
const SAME_KEYS = [
	'slides',
	'sections',
	'customShows',
	'canvasSize',
	'slideSize',
	'notesCanvasSize',
	'firstSlideNumber',
	'themeOptions',
	'slideMasters',
	'notesMaster',
	'handoutMaster',
	'headerFooter',
	'presentationProperties',
	'viewProperties',
	'coreProperties',
	'appProperties',
	'customProperties',
	'tagCollections',
	'tableStyleMap',
	'tableStylesDefaultId',
	'embeddedFonts',
	'hasMacros',
	'signatures',
	'modifyVerifier',
	'commentAuthors',
	'modernCommentAuthors',
] as const satisfies readonly (keyof LiveDeckFields & keyof ViewerState)[];

/**
 * The live changes of the open presentation (`createLiveDocumentController` in `ooxml-ui/pptx`)
 * over the viewer store. The viewer calls `sync()` when its state changes.
 */
export function createVanillaLiveDocument(deps: VanillaLiveDocumentDeps): LiveDocumentController {
	/** The store has the parts of the theme only; the same parts are the same theme. */
	let theme: ReturnType<typeof storeTheme> | undefined;
	const openTheme = (state: ViewerState): LiveDeckFields['theme'] => {
		const next = storeTheme(state);
		const isSame =
			theme &&
			theme.colorScheme === next.colorScheme &&
			theme.fontScheme === next.fontScheme &&
			theme.formatScheme === next.formatScheme &&
			theme.name === next.name;
		if (!isSame) theme = next;
		return theme as LiveDeckFields['theme'];
	};

	function openFields(): OpenDeckFields {
		const state = deps.getStore().get();
		const fields: Record<string, unknown> = {
			templates: state.templateElementsBySlideId,
			theme: openTheme(state),
		};
		for (const key of SAME_KEYS) fields[key] = state[key];
		return fields as unknown as OpenDeckFields;
	}

	function install(update: LiveDeckUpdate): void {
		const { fields } = update;
		const store = deps.getStore();
		const state = store.get();
		const patch: Record<string, unknown> = {
			templateElementsBySlideId: fields.templates,
			colorScheme: fields.theme?.colorScheme,
			fontScheme: fields.theme?.fontScheme,
			formatScheme: fields.theme?.formatScheme,
			themeName: fields.theme?.name,
		};
		for (const key of SAME_KEYS) patch[key] = fields[key];
		if (fields.handoutMaster !== state.handoutMaster) {
			patch.handoutSlidesPerPage =
				fields.handoutMaster?.slidesPerPage ?? state.handoutSlidesPerPage;
		}
		if (update.mediaUrls.size > 0) {
			patch.mediaDataUrls = new Map([...state.mediaDataUrls, ...update.mediaUrls]);
		}
		deps.getLoading().adoptVersion(update);
		deps.getEditor().adoptVersion({
			state: patch,
			step: (snapshot) => fromStep(update.step(toStep(snapshot)), snapshot),
			currentSlide: update.slideAt(state.slides, state.currentSlide, fields.slides),
			hasElement: update.hasElement,
		});
	}

	return createLiveDocumentController({
		root: deps.root,
		handler: () => deps.getLoading().getHandler(),
		fields: openFields,
		sources: () => {
			const { tableStylesToDelete, embedFonts } = deps.getStore().get();
			return [tableStylesToDelete, embedFonts];
		},
		mediaUrls: () => deps.getStore().get().mediaDataUrls,
		rewriteHistory: (map) =>
			deps.getEditor().rewriteHistory((snapshot) => {
				const step = toStep(snapshot);
				const next: LiveDeckStep = map(step);
				return next === step ? snapshot : fromStep(next, snapshot);
			}),
		install,
		isDirty: () => deps.getStore().get().dirty,
		markDirty: () => deps.getStore().set({ dirty: true }),
		saved: () => deps.saved(),
		isBusy() {
			const state = deps.getStore().get();
			return (
				state.interactionActive ||
				state.deckStyleHeld ||
				state.cropSession !== null ||
				deps.getEditor().hasActivePointerInteraction() ||
				deps.isBusy()
			);
		},
		options: () => deps.options?.(),
		serialize: () => deps.getEditor().serialize(),
		load: () => ({ allowExternalImages: true, limits: deps.getLimits() }),
		translate: (key) => deps.translate(key),
		notify(toast) {
			const store = deps.getStore();
			const others = store.get().compatToasts.filter(({ id }) => id !== toast.id);
			store.set({ compatToasts: [toast, ...others] });
		},
		view() {
			const { loading, deckLoading, error } = deps.getStore().get();
			return {
				...deps.view(),
				isLoaded: !loading && !deckLoading && !error && deps.getLoading().getHandler() !== null,
			};
		},
		documents: deps.documents,
		onStatus: (status) => deps.onStatus(status),
	});
}
