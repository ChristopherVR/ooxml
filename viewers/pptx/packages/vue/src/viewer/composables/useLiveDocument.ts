import { createLiveDocumentController, titleBarLiveView } from 'ooxml-ui/pptx';
import type {
	LiveDeckFields,
	LiveDeckStep,
	LiveDocumentController,
	LiveDocumentHost,
	LiveDocumentView,
	OpenDeckFields,
	TitleBarLiveView,
} from 'ooxml-ui/pptx';
import { computed, onScopeDispose, watchEffect } from 'vue';
import type { ComputedRef, Ref } from 'vue';

import { useController } from './useController';
import type { EditorHistoryResult, HistorySnapshot } from './useEditorHistory';
import type { UseLoadContentResult } from './useLoadContent';
import type { UseSlideChangeSelectionResult } from './useSlideChangeSelection';

export interface UseLiveDocumentInput extends Pick<
	LiveDocumentHost,
	'root' | 'saved' | 'isBusy' | 'options' | 'documents' | 'notify' | 'translate' | 'onStatus'
> {
	view: () => Omit<LiveDocumentView, 'isLoaded'>;
	deck: UseLoadContentResult;
	/** Whether the deck has unsaved edits. */
	isDirty: Ref<boolean>;
	activeSlideIndex: Ref<number>;
	selectedElementIds: Ref<string[]>;
	showSlideSelection: UseSlideChangeSelectionResult['showSlideSelection'];
	history: EditorHistoryResult;
}

const toStep = ({ template, ...parts }: HistorySnapshot): LiveDeckStep => ({
	...parts,
	templates: template,
});
const fromStep = ({ templates, ...parts }: LiveDeckStep): HistorySnapshot =>
	({ ...parts, template: templates }) as HistorySnapshot;

type DeckRefs = { [K in Exclude<keyof LiveDeckFields, 'templates'>]?: Ref<LiveDeckFields[K]> };

const refsOf = (deck: UseLoadContentResult): DeckRefs => ({
	slides: deck.slides,
	sections: deck.sections,
	customShows: deck.customShows,
	canvasSize: deck.canvasSize,
	slideSize: deck.slideSize as DeckRefs['slideSize'],
	notesCanvasSize: deck.notesCanvasSize,
	firstSlideNumber: deck.firstSlideNumber,
	theme: deck.theme,
	themeColorMap: deck.themeColorMap,
	themeOptions: deck.themeOptions,
	layoutOptions: deck.layoutOptions,
	slideMasters: deck.slideMasters,
	notesMaster: deck.notesMaster,
	handoutMaster: deck.handoutMaster,
	headerFooter: deck.headerFooter as DeckRefs['headerFooter'],
	presentationProperties: deck.presentationProperties,
	viewProperties: deck.viewProperties,
	coreProperties: deck.coreProperties,
	appProperties: deck.appProperties,
	customProperties: deck.customProperties,
	tagCollections: deck.tagCollections,
	tableStyleMap: deck.tableStyleMap,
	tableStylesDefaultId: deck.tableStylesDefaultId,
	embeddedFonts: deck.embeddedFonts,
	hasMacros: deck.hasMacros,
	signatures: deck.signatures,
	modifyVerifier: deck.modifyVerifier,
	commentAuthors: deck.commentAuthors,
	modernCommentAuthors: deck.modernCommentAuthors,
});

/**
 * The live changes of the open presentation (`createLiveDocumentController` in `ooxml-ui/pptx`).
 * `input` is asked from {@link UseLiveDocumentResult.start} on, once the viewer is set up.
 */
export function useLiveDocument(input: () => UseLiveDocumentInput): UseLiveDocumentResult {
	let current: UseLiveDocumentInput | undefined;
	const host = (): UseLiveDocumentInput => (current ??= input());
	const controller = createLiveDocumentController({
		root: () => host().root(),
		handler: () => host().deck.handler.value,
		fields() {
			const { deck } = host();
			const fields: Record<string, unknown> = { templates: deck.templateElementsBySlideId.value };
			for (const [key, value] of Object.entries(refsOf(deck))) fields[key] = value.value;
			fields.headerFooter ??= {};
			return fields as unknown as OpenDeckFields;
		},
		sources: () => [host().deck.tableStylesToDelete.value],
		mediaUrls: () => host().deck.mediaDataUrls.value,
		rewriteHistory: (map) =>
			host().history.rewriteHistory((snapshot) => {
				const step = toStep(snapshot);
				const next: LiveDeckStep = map(step);
				return next === step ? snapshot : fromStep(next);
			}),
		install(update) {
			const { deck, history, activeSlideIndex, selectedElementIds, showSlideSelection } = host();
			const { fields } = update;
			const active = update.slideAt(deck.slides.value, activeSlideIndex.value, fields.slides);
			const selected = selectedElementIds.value.filter(update.hasElement);
			deck.adoptVersion(update, () => {
				history.rewriteHistory((snapshot) => fromStep(update.step(toStep(snapshot))));
				for (const [key, value] of Object.entries(refsOf(deck)))
					(value as Ref<unknown>).value = fields[key as keyof LiveDeckFields];
				deck.templateElementsBySlideId.value = fields.templates;
			});
			// The same slide at another place: what is selected on it stays selected.
			if (active !== activeSlideIndex.value) showSlideSelection(active, selected);
			else if (selected.length < selectedElementIds.value.length)
				selectedElementIds.value = selected;
		},
		isDirty: () => host().isDirty.value,
		markDirty() {
			host().isDirty.value = true;
		},
		saved: () => host().saved(),
		isBusy: () => host().isBusy(),
		options: () => host().options?.(),
		serialize: () => host().deck.getContent(),
		load: () => host().deck.getLoadOptions(),
		translate: (key) => host().translate(key),
		notify: (toast) => host().notify?.(toast),
		view() {
			const { deck, view } = host();
			return {
				...view(),
				isLoaded:
					!deck.loading.value &&
					!deck.deckLoading.value &&
					!deck.error.value &&
					deck.handler.value !== null,
			};
		},
		documents: {
			isPicked: () => host().documents.isPicked(),
			savedAs: (fileName) => host().documents.savedAs(fileName),
			track: (write) => host().documents.track(write),
		},
		onStatus: (status) => host().onStatus(status),
	});
	onScopeDispose(controller.dispose);
	const state = useController(controller);
	return {
		controller,
		view: computed(() => titleBarLiveView(state.value, host().isDirty.value)),
		start: () => void watchEffect(controller.sync, { flush: 'post' }),
	};
}

export interface UseLiveDocumentResult {
	controller: LiveDocumentController;
	/** What the title bar shows of them. */
	view: ComputedRef<TitleBarLiveView | undefined>;
	/** Call once everything that the input names exists. */
	start: () => void;
}
