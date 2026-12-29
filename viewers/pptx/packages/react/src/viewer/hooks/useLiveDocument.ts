import {
	createLiveDocumentController,
	titleBarLiveView,
	cloneTemplateElementsBySlideId,
} from 'ooxml-ui/pptx';
import type {
	CloudDocumentController,
	LiveDeckStep,
	LiveDeckUpdate,
	LiveDocumentController,
	LiveDocumentHost,
	LiveDocumentView,
	LiveStatus,
	OpenDeckFields,
	PptxLoadLimits,
	TitleBarLiveView,
	ViewerOptionsStore,
} from 'ooxml-ui/pptx';
import type { PptxElement } from 'pptx-viewer-core';
import { useEffect, useRef, useState } from 'react';
import type { RefObject } from 'react';
import { flushSync } from 'react-dom';

import type { EditorHistorySnapshot } from '../types';
import { useController } from './useController';
import type { EditorHistoryResult } from './useEditorHistory';
import { useIsomorphicLayoutEffect } from './useIsomorphicLayoutEffect';
import type { UseLoadContentResult } from './useLoadContent';
import type { UsePresentationModeResult } from './usePresentationMode';
import type { UseReadOnlyRecommendationStateResult } from './useReadOnlyRecommendationState';
import type { ViewerState } from './useViewerState';

type HostRef = RefObject<LiveDocumentHost | null>;

/**
 * The live changes of the open presentation (`createLiveDocumentController` in `ooxml-ui/pptx`).
 * Created before anything it reads: {@link useLiveDocument} gives it that on every render.
 */
export function useLiveDocumentController(): readonly [LiveDocumentController, HostRef] {
	const hostRef = useRef<LiveDocumentHost | null>(null);
	const [controller] = useState(() =>
		createLiveDocumentController(
			new Proxy({} as LiveDocumentHost, {
				get(_target, key: keyof LiveDocumentHost) {
					if (typeof hostRef.current?.[key] !== 'function') return hostRef.current?.[key];
					// Whoever keeps the function still asks the last render.
					return (...input: never[]) =>
						(hostRef.current![key] as (...input: never[]) => unknown)(...input);
				},
			}),
		),
	);
	return [controller, hostRef];
}

const toStep = (snapshot: EditorHistorySnapshot): LiveDeckStep => ({
	slides: snapshot.slides,
	templates: snapshot.templateElementsBySlideId,
	activeSlideIndex: snapshot.activeSlideIndex,
	canvasSize: { width: snapshot.width, height: snapshot.height },
	...(snapshot.sections && { sections: snapshot.sections }),
	...(snapshot.theme && { theme: snapshot.theme }),
	...(snapshot.slideMasters && { slideMasters: snapshot.slideMasters }),
	...(snapshot.masterPackage && { masterPackage: snapshot.masterPackage }),
	...snapshot.auxiliaryMasters,
});

function fromStep(snapshot: EditorHistorySnapshot, step: LiveDeckStep): EditorHistorySnapshot {
	const { slides, templates, canvasSize, notesMaster, handoutMaster } = step;
	return {
		...snapshot,
		...canvasSize,
		slides: slides as EditorHistorySnapshot['slides'],
		masterPackage: step.masterPackage,
		templateElementsBySlideId: templates as Record<string, PptxElement[]>,
		activeSlideIndex: step.activeSlideIndex ?? snapshot.activeSlideIndex,
		...(step.sections && { sections: step.sections }),
		...(step.theme && { theme: step.theme }),
		...(step.slideMasters && { slideMasters: step.slideMasters }),
		...(snapshot.auxiliaryMasters && { auxiliaryMasters: { notesMaster, handoutMaster } }),
	};
}

export interface UseLiveDocumentInput {
	controller: LiveDocumentController;
	hostRef: HostRef;
	view: Omit<LiveDocumentView, 'isLoaded'>;
	state: ViewerState;
	history: EditorHistoryResult;
	handlerRef: UseLoadContentResult['handlerRef'];
	adoptVersion: UseLoadContentResult['adoptVersion'];
	getChangeSources: () => readonly unknown[];
	serialize: () => Promise<Uint8Array | null>;
	/** The document is stored as it is now. */
	saved: () => void;
	isBusy: () => boolean;
	options: ViewerOptionsStore;
	/** The slide a running show is at. */
	presentation: Pick<
		UsePresentationModeResult,
		'presentationSlideIndex' | 'setPresentationSlideIndex'
	>;
	limits: PptxLoadLimits | undefined;
	documents: CloudDocumentController;
	readOnly: Pick<UseReadOnlyRecommendationStateResult, 'modifyVerifier' | 'setModifyVerifier'>;
	translate: (key: string) => string;
	notify: LiveDocumentHost['notify'];
	onLiveStatus: ((status: LiveStatus) => void) | undefined;
}

function openFields({
	state,
	readOnly,
}: Pick<UseLiveDocumentInput, 'readOnly' | 'state'>): OpenDeckFields {
	return {
		// Ahead of the render while an edit waits for it.
		slides: state.slidesRef.current,
		templates: state.templateElementsBySlideId,
		sections: state.sections,
		customShows: state.customShows,
		canvasSize: state.canvasSize,
		slideSize: state.slideSizeEmu as OpenDeckFields['slideSize'],
		notesCanvasSize: state.notesCanvasSize,
		firstSlideNumber: state.firstSlideNumber,
		theme: state.theme,
		themeOptions: state.themeOptions,
		layoutOptions: state.layoutOptions,
		slideMasters: state.slideMasters,
		notesMaster: state.notesMaster,
		handoutMaster: state.handoutMaster,
		headerFooter: state.headerFooter,
		presentationProperties: state.presentationProperties,
		viewProperties: state.viewProperties,
		coreProperties: state.coreProperties,
		appProperties: state.appProperties,
		customProperties: state.customProperties,
		tagCollections: state.tagCollections,
		tableStyleMap: state.tableStyleMap,
		tableStylesDefaultId: state.tableStylesDefaultId,
		embeddedFonts: state.embeddedFonts,
		hasMacros: state.hasMacros,
		signatures: state.signatures,
		modifyVerifier: readOnly.modifyVerifier,
		modernCommentAuthors: state.modernCommentAuthors,
	};
}

function installFields(
	{ state, presentation }: UseLiveDocumentInput,
	update: LiveDeckUpdate,
): void {
	const { fields } = update;
	presentation.setPresentationSlideIndex(
		update.slideAt(state.slidesRef.current, presentation.presentationSlideIndex, fields.slides),
	);
	const active = update.slideAt(state.slidesRef.current, state.activeSlideIndex, fields.slides);
	if (active !== state.activeSlideIndex) {
		// The same slide at another place: what is selected on it stays selected.
		state.slideSelectionRef.current = active;
		state.setActiveSlideIndex(active);
	}
	const isKept = (id: string) => update.hasElement(id);
	if (!state.selectedElementIds.every(isKept))
		state.setSelectedElementIds(state.selectedElementIds.filter(isKept));
	if (state.selectedElementId && !isKept(state.selectedElementId)) state.setSelectedElementId(null);
	state.setSlides(fields.slides);
	state.setTemplateElementsBySlideId(fields.templates);
	state.setSections(fields.sections);
	state.setCustomShows(fields.customShows);
	state.setCanvasSize(fields.canvasSize);
	state.setSlideSizeEmu(fields.slideSize);
	state.setNotesCanvasSize(fields.notesCanvasSize);
	state.setFirstSlideNumber(fields.firstSlideNumber);
	state.setTheme(fields.theme);
	state.setThemeOptions(fields.themeOptions);
	state.setLayoutOptions(fields.layoutOptions);
	state.setSlideMasters(fields.slideMasters);
	state.setNotesMaster(fields.notesMaster);
	state.setHandoutMaster(fields.handoutMaster);
	state.setHeaderFooter(fields.headerFooter);
	state.setPresentationProperties(fields.presentationProperties);
	state.setViewProperties(fields.viewProperties);
	state.setCoreProperties(fields.coreProperties);
	state.setAppProperties(fields.appProperties);
	state.setCustomProperties(fields.customProperties);
	state.setTagCollections(fields.tagCollections);
	state.setTableStyleMap(fields.tableStyleMap);
	state.setTableStylesDefaultId(fields.tableStylesDefaultId);
	state.setEmbeddedFonts(fields.embeddedFonts);
	state.setHasMacros(fields.hasMacros);
	state.setSignatures(fields.signatures);
	state.setModernCommentAuthors(fields.modernCommentAuthors);
}

/** Runs the live changes and gives what the title bar shows of them. */
export function useLiveDocument(input: UseLiveDocumentInput): TitleBarLiveView | undefined {
	const { controller, hostRef, state, history } = input;
	useIsomorphicLayoutEffect(() => {
		const { handlerRef } = input;
		hostRef.current = {
			root: () => state.containerRef.current,
			handler: () => handlerRef.current,
			fields: () => openFields(input),
			sources: () => [...input.getChangeSources(), state.slideSizeEmu, history.getEditNonce()],
			mediaUrls: () => state.mediaDataUrls,
			rewriteHistory: (map) =>
				history.rewriteHistory((snapshot) => {
					const step = toStep(snapshot);
					const next: LiveDeckStep = map(step);
					return next === step ? snapshot : fromStep(snapshot, next);
				}),
			install(update) {
				const { fields } = update;
				input.adoptVersion(update);
				flushSync(() =>
					history.adoptVersion(
						(snapshot) => fromStep(snapshot, update.step(toStep(snapshot))),
						{
							slides: fields.slides,
							templateElementsBySlideId: cloneTemplateElementsBySlideId(fields.templates),
							sections: fields.sections,
							canvasSize: fields.canvasSize,
							theme: fields.theme,
							slideMasters: fields.slideMasters,
							auxiliaryMasters: {
								notesMaster: fields.notesMaster,
								handoutMaster: fields.handoutMaster,
							},
						},
						() => {
							installFields(input, update);
							input.readOnly.setModifyVerifier(fields.modifyVerifier);
						},
					),
				);
			},
			isDirty: () => state.isDirty,
			// On screen at once: `isDirty` is asked right after.
			markDirty: () => flushSync(() => state.setIsDirty(true)),
			saved: () => flushSync(input.saved),
			isBusy: input.isBusy,
			options: () => input.options,
			serialize: async () => {
				const bytes = await input.serialize();
				if (!bytes) throw new Error('No presentation is loaded.');
				return bytes;
			},
			load: () => ({ allowExternalImages: true, limits: input.limits }),
			translate: input.translate,
			notify: input.notify,
			view: () => ({
				...input.view,
				isLoaded:
					!state.loading && !state.deckLoading && !state.error && handlerRef.current !== null,
			}),
			documents: input.documents,
			onStatus: (status) => input.onLiveStatus?.(status),
		};
	});
	useEffect(() => controller.sync());
	useEffect(() => controller.stop, [controller]);

	return titleBarLiveView(useController(controller), state.isDirty);
}
