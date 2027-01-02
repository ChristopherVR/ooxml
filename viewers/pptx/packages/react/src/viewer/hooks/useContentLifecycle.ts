import { presentationVbaRevision, presentationMacrosIdle, writePresentation } from 'ooxml-ui/pptx';
import type {
	CompatibilityWarningToast,
	DocumentStorage,
	GoogleFontsOption,
	PptxLoadLimits,
	ReadOnlyRecommendation,
} from 'ooxml-ui/pptx';
import type { PptxHandler, PptxModifyVerifier, PptxSlide } from 'pptx-viewer-core';
/**
 * useContentLifecycle: Composes content loading, font injection,
 * serialisation, and autosave into a single hook.
 */
import { useCallback, useEffect, useRef } from 'react';
import type React from 'react';

import { buildSaveSlides } from '../utils/template-editing';
import { useAutosave } from './useAutosave';
import type { AutosaveStatus, UseAutosaveResult } from './useAutosave';
import type { EditorHistoryResult } from './useEditorHistory';
import type { ElementOperations } from './useElementOperations';
import { useFontInjection } from './useFontInjection';
import { useIsomorphicLayoutEffect } from './useIsomorphicLayoutEffect';
import { useLoadContent } from './useLoadContent';
import type { UseLoadContentInput, UseLoadContentResult } from './useLoadContent';
import { useSerialize } from './useSerialize';
import type { SerializeSlides, UseSerializeInput } from './useSerialize';
import type { ViewerState } from './useViewerState';

// ---------------------------------------------------------------------------
// Input
// ---------------------------------------------------------------------------

export interface UseContentLifecycleInput {
	content: ArrayBuffer | Uint8Array | null;
	filePath: string | undefined;
	/**
	 * Whether autosave actually runs: the resolved `active` from the shared
	 * `resolveAutosaveActivation` (host `autosave` prop as a ceiling, title-bar
	 * toggle as the preference inside it), not the raw toggle.
	 */
	autosaveEnabled?: boolean;
	/**
	 * The resolved cadence in milliseconds, from the shared
	 * `resolveAutosaveIntervalMs` (host `autosaveIntervalMs` prop > File >
	 * Options > Save AutoRecover cadence > 120s default).
	 */
	autosaveIntervalMs?: number;
	/** Host `storage` prop: recovery snapshots go to its recovery methods when it has them. */
	storage?: DocumentStorage;
	/** The host's `onAutosave`: called with the bytes of each recovery snapshot written. */
	onAutosave?: ((data: Uint8Array) => void) | undefined;
	/**
	 * File > Fonts > "Embed fonts in the file". Forwarded to `useSerialize`, so
	 * turning it off actually strips the embedded font data on the next save.
	 */
	embedFonts?: boolean;
	/** The deck is open in a shared session. Forwarded to `useSerialize`. */
	sharedSession?: boolean;
	slides: PptxSlide[];
	state: ViewerState;
	history: EditorHistoryResult;
	ops: ElementOperations;
	actionSoundHandlerRef: React.MutableRefObject<PptxHandler | null>;
	setIsEncryptedDialogOpen: React.Dispatch<React.SetStateAction<boolean>>;
	password?: string;
	transformCommittedText?: (text: string, previous?: string) => string;
	/** Forwarded to {@link useSerialize}. */
	trackOutput?: UseSerializeInput['trackOutput'];
	/** Forwarded to {@link useLoadContent}: fires after a parse applies. */
	onContentApplied?: () => void;
	/** Forwarded to {@link useLoadContent}: a deck came on screen, early or whole. */
	onDeckShown?: () => void;
	/** Forwarded to {@link useLoadContent}: File > Options > Trust Center > "Allow external content". */
	allowExternalImages?: boolean;
	/** Forwarded to {@link useLoadContent}: the host `initialSlide` prop. */
	initialSlide?: number;
	/** Forwarded to {@link useFontInjection}: the host `googleFonts` prop. */
	googleFonts?: GoogleFontsOption;
	/** Forwarded to {@link useLoadContent}: the host `limits` prop. */
	limits?: PptxLoadLimits;
	/** Forwarded to {@link useLoadContent}: the viewer's host fonts (`useHostFonts`). */
	hostFonts?: UseLoadContentInput['hostFonts'];
	/** Forwarded to {@link useLoadContent}: opens a long deck before all of it has parsed. */
	earlyOpen?:
		| Omit<NonNullable<UseLoadContentInput['earlyOpen']>, 'isShown' | 'isEdited' | 'copy'>
		| undefined;
	/** Forwarded to {@link useLoadContent}: see `useReadOnlyRecommendationState`. */
	setReadOnlyRecommendation: React.Dispatch<React.SetStateAction<ReadOnlyRecommendation>>;
	/** Forwarded to {@link useLoadContent}: see `useReadOnlyRecommendationState`. */
	setModifyVerifier: React.Dispatch<React.SetStateAction<PptxModifyVerifier | undefined>>;
	/** Forwarded to {@link useLoadContent}: see `useCompatibilityToastsState`. */
	setCompatToasts: React.Dispatch<React.SetStateAction<CompatibilityWarningToast[]>>;
}

// ---------------------------------------------------------------------------
// Output
// ---------------------------------------------------------------------------

export interface ContentLifecycleResult {
	handlerRef: React.RefObject<PptxHandler | null>;
	adoptVersion: UseLoadContentResult['adoptVersion'];
	/**
	 * Serialise for the user: honours "Encrypt with Password". Takes the
	 * optional output container (`ppsx`/`pptm`/...) so Save As shares it.
	 */
	serializeSlides: SerializeSlides;
	/** The values a save is built from, read fresh (see `savedPresentationRevision`). */
	getChangeSources: () => readonly unknown[];
	/**
	 * What a save waits for before it notes what it saves: the rest of a deck that opened early,
	 * or `undefined` when nothing is missing. Rejects when that load fails.
	 */
	whenDeckLoaded: () => Promise<void> | undefined;
	/**
	 * Serialise for bytes the viewer reads back itself (autosave snapshot,
	 * re-serialise-then-reload). Always plaintext, so recovery - which has no
	 * password to offer - can actually open them.
	 */
	serializeForRecovery: () => Promise<Uint8Array | null>;
	autosaveStatus: AutosaveStatus;
	/** Call before File > New replaces the document (see `AutosaveController.releaseDocument`). */
	releaseDocument: UseAutosaveResult['releaseDocument'];
}

// ---------------------------------------------------------------------------
// Hook
// ---------------------------------------------------------------------------

export function useContentLifecycle(input: UseContentLifecycleInput): ContentLifecycleResult {
	const {
		content,
		filePath,
		autosaveEnabled = true,
		autosaveIntervalMs,
		storage,
		embedFonts = true,
		sharedSession,
		slides,
		state,
		history,
		ops,
		actionSoundHandlerRef,
		setIsEncryptedDialogOpen,
		password,
		onContentApplied,
		onDeckShown,
		allowExternalImages,
		initialSlide,
		googleFonts,
		hostFonts,
		limits,
		setReadOnlyRecommendation,
		setModifyVerifier,
		setCompatToasts,
	} = input;

	const { progressiveDeckRef, deckLoading } = state;
	const { handlerRef, adoptVersion } = useLoadContent({
		content,
		earlyOpen: input.earlyOpen && {
			...input.earlyOpen,
			isShown: state.areSlidesShown,
			isEdited: () =>
				state.isDirty ||
				state.inlineEditingElementIdRef.current !== null ||
				state.cropSessionRef.current !== null,
			copy: () => ({
				slides: buildSaveSlides(state.slidesRef.current, state.templateElementsBySlideId),
				settings: {
					sections: state.sections,
					customShows: state.customShows,
					headerFooter: state.headerFooter,
					presentationProperties: state.presentationProperties,
					viewProperties: state.viewProperties,
					coreProperties: state.coreProperties,
					appProperties: state.appProperties,
					customProperties: state.customProperties,
				},
				intent: { password },
				sourceName: filePath,
				storage,
			}),
		},
		progressiveDeckRef,
		setDeckLoading: state.setDeckLoading,
		previewRoot: state.containerRef,
		clearSelection: ops.clearSelection,
		history,
		setSlides: state.setSlides,
		setTemplateElementsBySlideId: state.setTemplateElementsBySlideId,
		mediaDataUrls: state.mediaDataUrls,
		setCanvasSize: state.setCanvasSize,
		setSlideSizeEmu: state.setSlideSizeEmu,
		setHeaderFooter: state.setHeaderFooter,
		setFirstSlideNumber: state.setFirstSlideNumber,
		setLayoutOptions: state.setLayoutOptions,
		setSlideMasters: state.setSlideMasters,
		setModernCommentAuthors: state.setModernCommentAuthors,
		setRecentColors: state.setRecentColors,
		setTheme: state.setTheme,
		setTableStyleMap: state.setTableStyleMap,
		setTableStylesDefaultId: state.setTableStylesDefaultId,
		setTableStylesToDelete: state.setTableStylesToDelete,
		setThemeOptions: state.setThemeOptions,
		setCustomShows: state.setCustomShows,
		setActiveCustomShowId: state.setActiveCustomShowId,
		setSections: state.setSections,
		setPresentationProperties: state.setPresentationProperties,
		setViewProperties: state.setViewProperties,
		setNotesMaster: state.setNotesMaster,
		setHandoutMaster: state.setHandoutMaster,
		setNotesCanvasSize: state.setNotesCanvasSize,
		setCustomProperties: state.setCustomProperties,
		setTagCollections: state.setTagCollections,
		setCoreProperties: state.setCoreProperties,
		setAppProperties: state.setAppProperties,
		setEmbeddedFonts: state.setEmbeddedFonts,
		setActiveSlideIndex: state.setActiveSlideIndex,
		setHasMacros: state.setHasMacros,
		setSignatures: state.setSignatures,
		setGuides: state.setGuides,
		setReadOnlyRecommendation,
		setModifyVerifier,
		setCompatToasts,
		setLoading: state.setLoading,
		setFontProgress: state.setFontProgress,
		googleFonts,
		hostFonts,
		setError: state.setError,
		setIsDirty: state.setIsDirty,
		setIsEncrypted: setIsEncryptedDialogOpen,
		onContentApplied,
		onDeckShown,
		allowExternalImages,
		initialSlide,
		limits,
	});

	// Sync the shared handler ref for action sounds. `state.loading` and
	// `deckLoading` are not read in the body; they are re-run triggers so the ref re-points to the freshly
	// loaded handler once loading finishes.
	useEffect(() => {
		actionSoundHandlerRef.current = handlerRef.current;
		// oxlint-disable-next-line react/exhaustive-effect-dependencies -- see comment above
	}, [handlerRef, actionSoundHandlerRef, state.loading, deckLoading]);

	useFontInjection({ embeddedFonts: state.embeddedFonts, slides, googleFonts });

	const serializeInput = {
		slides,
		templateElementsBySlideId: state.templateElementsBySlideId,
		activeSlideIndex: state.activeSlideIndex,
		editTemplateMode: state.editTemplateMode,
		masterViewTarget:
			state.mode === 'master'
				? {
						tab: state.masterViewTab,
						masterIndex: state.activeMasterIndex,
						layoutIndex: state.activeLayoutIndex,
					}
				: null,
		canvasSize: state.canvasSize,
		slideSizeEmu: state.slideSizeEmu,
		firstSlideNumber: state.firstSlideNumber,
		guides: state.guides,
		headerFooter: state.headerFooter,
		presentationProperties: state.presentationProperties,
		viewProperties: state.viewProperties,
		tableStyleMap: state.tableStyleMap,
		tableStylesDefaultId: state.tableStylesDefaultId,
		tableStylesToDelete: state.tableStylesToDelete,
		customShows: state.customShows,
		sections: state.sections,
		coreProperties: state.coreProperties,
		appProperties: state.appProperties,
		customProperties: state.customProperties,
		tagCollections: state.tagCollections,
		slideMasters: state.slideMasters,
		notesMaster: state.notesMaster,
		handoutMaster: state.handoutMaster,
		handlerRef,
		heldDeckRef: state.deckStyleHeldRef,
		inlineEditingElementIdRef: state.inlineEditingElementIdRef,
		inlineEditingTextRef: state.inlineEditingTextRef,
		inlineEditingSnapshotRef: state.inlineEditingSnapshotRef,
		inlineEditingReaderRef: state.inlineEditingReaderRef,
		transformCommittedText: input.transformCommittedText,
		trackOutput: input.trackOutput,
		password,
		embedFonts,
		sharedSession,
	};

	const serializeNow = useSerialize(serializeInput);
	const serializeRef = useRef(serializeNow);
	useIsomorphicLayoutEffect(() => {
		serializeRef.current = serializeNow;
	});
	/**
	 * While a deck that opened early still parses, or commands still wait: settles when all of it is
	 * installed and the commands asked for before this have run. While a macro
	 * runs: when it has ended, and rejects when another deck was opened.
	 */
	const whenDeckLoaded = useCallback((): Promise<void> | undefined => {
		return (
			progressiveDeckRef.current?.whenSettled() ?? presentationMacrosIdle(() => handlerRef.current)
		);
	}, [progressiveDeckRef, handlerRef]);
	// Save, Save As and `getContent()` never write part of a deck, nor half of a macro's changes.
	// They read the deck as it is by then, not as this render saw it.
	const serializeSlides = useCallback<SerializeSlides>(
		async (format) => {
			const waiting = whenDeckLoaded();
			if (waiting) {
				await waiting;
			}
			return writePresentation(
				() => handlerRef.current,
				() => serializeRef.current(format),
			);
		},
		[whenDeckLoaded, handlerRef],
	);

	// The same deck, serialised for the viewer's own eyes only. Autosave used to
	// reuse `serializeSlides`, so protecting a deck wrote an ENCRYPTED recovery
	// snapshot that recovery (which never has the password) could not reopen -
	// the crash-recovery data was destroyed the moment protection was enabled.
	const recoverNow = useSerialize({ ...serializeInput, purpose: 'recovery-snapshot' });
	const recoverRef = useRef(recoverNow);
	useIsomorphicLayoutEffect(() => {
		recoverRef.current = recoverNow;
	});
	const serializeForRecovery = useCallback(
		() =>
			writePresentation(
				() => handlerRef.current,
				() => recoverRef.current(),
			),
		[handlerRef],
	);

	// Everything the serializers read that changes by REASSIGNMENT: autosave skips a deck it has
	// already snapshotted, and File > Save tells whether an edit landed while it was in flight.
	// The refs are read by `.current` because an inline edit in progress lives there and nowhere
	// else yet.
	const getChangeSources = (): readonly unknown[] => [
		slides,
		presentationVbaRevision(handlerRef.current),
		state.templateElementsBySlideId,
		state.guides,
		state.headerFooter,
		state.presentationProperties,
		state.customShows,
		state.sections,
		state.coreProperties,
		state.appProperties,
		state.customProperties,
		state.tagCollections,
		state.notesMaster,
		state.handoutMaster,
		state.embeddedFonts,
		embedFonts,
		password,
		state.inlineEditingElementIdRef.current,
		state.inlineEditingTextRef.current,
		state.inlineEditingSnapshotRef.current,
	];

	const { autosaveStatus, releaseDocument } = useAutosave({
		isDirty: state.isDirty,
		filePath,
		storage,
		serializeSlides: serializeForRecovery,
		enabled: autosaveEnabled && !deckLoading,
		...(autosaveIntervalMs === undefined ? {} : { intervalMs: autosaveIntervalMs }),
		onSaved: input.onAutosave,
		inlineDraftSinkRef: state.autosaveDraftSinkRef,
		getInlineEditingId: () => state.inlineEditingElementIdRef.current,
		getChangeSources,
	});

	return {
		handlerRef,
		adoptVersion,
		serializeSlides,
		serializeForRecovery,
		autosaveStatus,
		releaseDocument,
		getChangeSources,
		whenDeckLoaded,
	};
}
