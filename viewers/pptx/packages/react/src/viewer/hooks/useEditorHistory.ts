import {
	createEditorHistoryController,
	restoreTemplateHistory,
	crossedHistoryTheme,
	crossedMasterPackage,
	historyTheme,
	pendingSlidesIntact,
	restorableSelection,
	restoreSlideMasters,
} from 'ooxml-ui/pptx';
import type {
	EditorHistoryController,
	HistorySelection,
	HistoryTheme,
	MasterPackage,
} from 'ooxml-ui/pptx';
import type {
	PptxElement,
	PptxHandoutMaster,
	PptxHeaderFooter,
	PptxNotesMaster,
	PptxSection,
	PptxSlide,
	PptxSlideMaster,
	PptxTheme,
} from 'pptx-viewer-core';
import { useRef, useState, useCallback, useEffect } from 'react';

import type { CanvasSize, EditorHistorySnapshot, HistoryAuxiliaryMasters } from '../types';
import { cloneHistorySnapshot, cloneSlide, cloneTemplateElementsBySlideId } from '../utils/clone';
import { HistoryChangeTracker } from './history-change-tracker';
import type { RenderedDocument } from './history-change-tracker';
import { useController } from './useController';
import { useHistorySelection } from './useHistorySelection';
import { useIsomorphicLayoutEffect } from './useIsomorphicLayoutEffect';
import { usePointerReleaseWakeup } from './usePointerReleaseWakeup';

// ---------------------------------------------------------------------------
// Input / output interfaces
// ---------------------------------------------------------------------------

export interface EditorHistoryInput {
	slides: PptxSlide[];
	/**
	 * The logical deck (`useSlideState`), which is ahead of `slides` while an edit waits for its
	 * render. With it, Undo called in the same tick as an edit undoes that edit.
	 */
	slidesRef?: { readonly current: PptxSlide[] };
	sections?: PptxSection[];
	setSections?: (sections: PptxSection[]) => void;
	canvasSize: CanvasSize;
	activeSlideIndex: number;
	templateElementsBySlideId: Record<string, PptxElement[]>;
	selectedElementId: string | null;
	selectedElementIds: string[];
	editTemplateMode: boolean;
	headerFooter: PptxHeaderFooter;
	loading: boolean;
	error: string | null;
	/**
	 * Undo-stack depth (File > Options > Advanced > "Maximum number of undos",
	 * resolved via the shared `resolveHistoryDepth`). Defaults to the shared
	 * `DEFAULT_EDITOR_HISTORY_DEPTH`.
	 */
	maxHistoryEntries?: number;
	/** Whether a master view is open: a room's history is off there (`setMasterView`). */
	masterViewOpen?: boolean;
	hasActivePointerInteraction: () => boolean;
	pointerCommitNonce: number;
	/**
	 * Raised whenever a local edit is committed, i.e. exactly when this hook
	 * learns the deck has diverged from what was last loaded or saved.
	 *
	 * This is what drives `state.isDirty`, and through it the status bar, the
	 * host's `onDirtyChange` (the demos hang their "* filename" title marker off
	 * it) and - critically - `useAutosave`, which short-circuits on a clean
	 * document. Before this existed, `isDirty` was raised only by a few
	 * master-view and document-property paths, so an element nudge, Home > New
	 * Slide or a notes edit left the flag false and crash recovery never ran.
	 */
	onDirty?: () => void;
	/**
	 * The deck's theme. Its colour scheme, font scheme and name are recorded with every snapshot,
	 * so a theme pick is an undo step like any other edit.
	 */
	theme?: PptxTheme | undefined;
	/**
	 * The slide masters. The theme part each one uses is recorded with the theme, so a theme
	 * applied by path is an undo step too, and its Undo points the masters back.
	 */
	slideMasters?: readonly PptxSlideMaster[] | undefined;
	/** With it, the shapes and backgrounds edited in Slide Master view are undo steps too. */
	setSlideMasters?: (update: (masters: PptxSlideMaster[]) => PptxSlideMaster[]) => void;
	/** The package the deck saves through now; with it, a Slide Master view command undoes. */
	getMasterPackage?: () => MasterPackage | undefined;
	/** Take back the package, masters and layout list of an undo or redo across such a command. */
	onRestoreMasterPackage?: (crossed: NonNullable<ReturnType<typeof crossedMasterPackage>>) => void;
	/**
	 * Put a recorded theme back (an undo or redo crossing a theme change). The slides come back
	 * with the snapshot; the theme has to be written to the handler's theme part too, which this
	 * hook cannot reach, so the theme handlers do it.
	 */
	onRestoreTheme?: (theme: HistoryTheme) => void;
	/** The two masters outside `slides` that their own views edit; an edit of one is an undo step. */
	notesMaster?: PptxNotesMaster | undefined;
	handoutMaster?: PptxHandoutMaster | undefined;
	setNotesMaster?: (master: PptxNotesMaster | undefined) => void;
	setHandoutMaster?: (master: PptxHandoutMaster | undefined) => void;
	// Setters for applying snapshots
	setSlides: (slides: PptxSlide[]) => void;
	setCanvasSize: (size: CanvasSize) => void;
	setActiveSlideIndex: (index: number) => void;
	setTemplateElementsBySlideId: (map: Record<string, PptxElement[]>) => void;
	setSelectedElementId: (id: string | null) => void;
	setSelectedElementIds: (ids: string[]) => void;
	/** Go to a slide with a selection made for it, which the slide change then keeps. */
	showSlideSelection?: (slide: number, elementId: string | null, ids: string[]) => void;
	setEditTemplateMode: (mode: boolean) => void;
	setHeaderFooter: (hf: PptxHeaderFooter) => void;
}

/** The document that `adoptVersion` puts on screen, as far as an undo state records it. */
export interface AdoptedDocument {
	slides: PptxSlide[];
	templateElementsBySlideId: Record<string, PptxElement[]>;
	sections: PptxSection[];
	canvasSize: CanvasSize;
	theme: PptxTheme | undefined;
	slideMasters: readonly PptxSlideMaster[];
	auxiliaryMasters: HistoryAuxiliaryMasters;
}

export interface EditorHistoryResult {
	/**
	 * Commit `slides` as one undo step. Pass `nextSlideMasters` when the same commit replaces the
	 * slide masters (a slide paste brings its own): the step's after state records their theme
	 * parts, so the masters arriving a render later are not read as a second step.
	 */
	commitSlides: (
		slides: PptxSlide[],
		label?: string,
		beforeSlides?: PptxSlide[],
		nextSlideMasters?: readonly PptxSlideMaster[],
		nextMasterPackage?: MasterPackage,
	) => void;
	/**
	 * Record the undo step of a Slide Master view command, before its result is adopted: the
	 * masters and the package it is about to put in place.
	 */
	recordMasterCommand: (
		slideMasters: readonly PptxSlideMaster[],
		masterPackage: MasterPackage | undefined,
		label: string,
	) => void;
	/**
	 * Record the undo step of `commitSlides` for a caller that installs `slides` itself. Steps
	 * recorded in one tick stay separate, where the tracking effect would see them as one change.
	 */
	recordSlidesCommit: (
		slides: PptxSlide[],
		label?: string,
		beforeSlides?: PptxSlide[],
		nextSlideMasters?: readonly PptxSlideMaster[],
		nextMasterPackage?: MasterPackage,
	) => void;
	canUndo: boolean;
	canRedo: boolean;
	undoLabel: string | undefined;
	redoLabel: string | undefined;
	handleUndo: () => void;
	handleRedo: () => void;
	resetHistory: () => void;
	/**
	 * Slides of a deck that opened early arrived: bring every undo state up to date with `map`
	 * and run `install`, which puts the same change on screen. Neither a step nor an edit.
	 */
	absorbArrival: (
		map: (snapshot: EditorHistorySnapshot) => EditorHistorySnapshot,
		install: () => void,
	) => void;
	/** Maps every undo state, after recording what is still waiting to be recorded. */
	rewriteHistory: (map: (snapshot: EditorHistorySnapshot) => EditorHistorySnapshot) => void;
	/**
	 * Others changed the document: bring every undo state along with `map` and run `install`, which
	 * puts `live` on screen. Neither a step nor an edit.
	 */
	adoptVersion: (
		map: (snapshot: EditorHistorySnapshot) => EditorHistorySnapshot,
		live: AdoptedDocument,
		install: () => void,
	) => void;
	/** How many edits were announced so far, also before a render shows them. */
	getEditNonce: () => number;
	/** A picked command waits for its code; Undo takes it back (the shared controller's own). */
	holdPending: EditorHistoryController<EditorHistorySnapshot>['holdPending'];
	/** Route Undo and Redo through a room's history while attached (returns the detach). */
	attachCollaboration: EditorHistoryController<EditorHistorySnapshot>['attachCollaboration'];
	/**
	 * Pause (`true`) and resume (`false`) change tracking. A gallery hover preview swaps the
	 * slides in for a moment; while tracking is held that is neither an undo step nor an edit, and
	 * when the original is back the tracker sees no change.
	 */
	holdTracking: (held: boolean) => void;
	markDirty: () => void;
	/**
	 * A save landed and left the document clean: the deck as it is now is the baseline. Saving
	 * writes the saved identity (slide numbers, relationship ids) back onto the slides, which the
	 * tracker must not later report as an edit.
	 */
	markSaved: () => void;
	/**
	 * Run `apply` without arming the undo tracker: the edits it makes show at
	 * once but are no undo step and leave the dirty flag alone, and the next
	 * committed edit records the state from before them. A colour picker drag
	 * applies its shades this way (shared `createLiveColorInput`), so the drag
	 * is one undo step when it settles. Synchronous: only edits made inside
	 * `apply` are exempt.
	 */
	withoutUndoStep: (apply: () => void) => void;
	buildHistorySnapshot: (actionLabel?: string) => EditorHistorySnapshot;
}

// ---------------------------------------------------------------------------
// Hook
// ---------------------------------------------------------------------------

export function useEditorHistory(input: EditorHistoryInput): EditorHistoryResult {
	const {
		slides,
		slidesRef,
		sections,
		setSections,
		canvasSize,
		activeSlideIndex,
		templateElementsBySlideId,
		loading,
		error,
		maxHistoryEntries,
		masterViewOpen = false,
		hasActivePointerInteraction,
		pointerCommitNonce,
		onDirty,
		theme,
		slideMasters,
		onRestoreTheme,
		getMasterPackage,
		onRestoreMasterPackage,
		notesMaster,
		handoutMaster,
		setNotesMaster,
		setHandoutMaster,
		setSlideMasters,
		setSlides,
		setCanvasSize,
		setActiveSlideIndex,
		setTemplateElementsBySlideId,
		setSelectedElementId,
		selectedElementId,
		selectedElementIds,
		setSelectedElementIds,
		showSlideSelection,
	} = input;

	// -- Refs ---------------------------------------------------------------

	/**
	 * The shared undo/redo controller: one stack and one default depth for every
	 * binding. This hook keeps only React's change detection (below), which
	 * decides WHEN a snapshot is recorded; the stack itself is shared.
	 */
	const historySelection = useHistorySelection({
		activeSlideIndex,
		selectedElementId,
		selectedElementIds,
		document: [
			slides,
			templateElementsBySlideId,
			slideMasters,
			theme,
			sections,
			notesMaster,
			handoutMaster,
			canvasSize,
		],
	});
	const [history] = useState(() =>
		createEditorHistoryController<EditorHistorySnapshot>({
			restore: restoreTemplateHistory,
			selection: historySelection.read,
		}),
	);
	const historyState = useController(history);
	const trackingHeldRef = useRef(false);

	// -- State --------------------------------------------------------------

	/**
	 * Monotonic counter bumped by every `markDirty()` call, i.e. by every local
	 * edit-commit choke point in the editor, and by every undo, redo and explicit commit.
	 *
	 * The tracker's cheap gate only sees slide and element counts; the counter is what makes a
	 * content-only edit (an inspector field, a ribbon format command, an inline-text commit)
	 * visible to it. It also tells the tracker which edits a render carries. The ref is the
	 * count so far, the state is the count the current render shows.
	 */
	const [editCommitNonce, setEditCommitNonce] = useState(0);
	const editNonceRef = useRef(0);
	/**
	 * Re-runs the tracking effect once a pointer interaction it deferred behind
	 * has ended. `pointerCommitNonce` only covers a pointer-up that MOVED
	 * something; see `usePointerReleaseWakeup` for the click-away case.
	 */
	const { pointerReleaseNonce, deferUntilPointerReleased } = usePointerReleaseWakeup(
		hasActivePointerInteraction,
	);

	// -- Helpers ------------------------------------------------------------

	useEffect(() => {
		if (maxHistoryEntries !== undefined) {
			history.setMaxDepth(maxHistoryEntries);
		}
	}, [history, maxHistoryEntries]);
	useEffect(() => history.setMasterView(masterViewOpen), [history, masterViewOpen]);

	// Kept in a ref: a new getter each render must not count as a changed document.
	const getMasterPackageRef = useRef(getMasterPackage);
	getMasterPackageRef.current = getMasterPackage;

	const buildHistorySnapshot = useCallback(
		(actionLabel?: string): EditorHistorySnapshot => {
			const recordedTheme = historyTheme(theme, slideMasters);
			return {
				width: canvasSize.width,
				height: canvasSize.height,
				activeSlideIndex,
				slides: slides.map(cloneSlide),
				...(sections ? { sections: structuredClone(sections) } : {}),
				templateElementsBySlideId: cloneTemplateElementsBySlideId(templateElementsBySlideId),
				...(recordedTheme ? { theme: recordedTheme } : {}),
				auxiliaryMasters: { notesMaster, handoutMaster },
				...(slideMasters ? { slideMasters } : {}),
				masterPackage: getMasterPackageRef.current?.(),
				...(actionLabel ? { actionLabel } : {}),
			};
		},
		[
			activeSlideIndex,
			canvasSize,
			handoutMaster,
			notesMaster,
			sections,
			slideMasters,
			slides,
			templateElementsBySlideId,
			theme,
		],
	);

	const applyHistorySnapshot = useCallback(
		(snapshot: EditorHistorySnapshot, selection?: HistorySelection) => {
			const maxSlideIndex = Math.max(snapshot.slides.length - 1, 0);
			setCanvasSize({
				width: snapshot.width,
				height: snapshot.height,
			});
			setSlides(snapshot.slides.map(cloneSlide));
			if (snapshot.sections) setSections?.(structuredClone(snapshot.sections));
			setTemplateElementsBySlideId(
				cloneTemplateElementsBySlideId(snapshot.templateElementsBySlideId),
			);
			setActiveSlideIndex(Math.min(snapshot.activeSlideIndex, maxSlideIndex));
			if (snapshot.auxiliaryMasters) {
				setNotesMaster?.(snapshot.auxiliaryMasters.notesMaster);
				setHandoutMaster?.(snapshot.auxiliaryMasters.handoutMaster);
			}
			setSlideMasters?.((masters) => restoreSlideMasters(masters, snapshot.slideMasters));
			// PowerPoint shows the slide the step was made on, with that selection.
			const shown =
				selection &&
				restorableSelection(selection, snapshot.slides, snapshot.templateElementsBySlideId);
			const ids = shown && shown.ids.length > 1 ? [...shown.ids] : [];
			if (shown && showSlideSelection) {
				showSlideSelection(shown.slide, shown.primary, ids);
				return;
			}
			if (shown) setActiveSlideIndex(shown.slide);
			setSelectedElementIds(ids);
			setSelectedElementId(shown?.primary ?? null);
		},
		[
			setActiveSlideIndex,
			showSlideSelection,
			setCanvasSize,
			setHandoutMaster,
			setNotesMaster,
			setSlideMasters,
			setSelectedElementId,
			setSelectedElementIds,
			setSections,
			setSlides,
			setTemplateElementsBySlideId,
		],
	);

	/**
	 * Held in a ref so `markDirty` can stay identity-stable: it is passed down
	 * into dozens of memoised handlers, and a changing identity would invalidate
	 * all of them on every render.
	 */
	const onDirtyRef = useRef(onDirty);
	useEffect(() => {
		onDirtyRef.current = onDirty;
	}, [onDirty]);

	/** Depth of {@link withoutUndoStep} calls in progress; `markDirty` is a no-op inside one. */
	const untrackedDepthRef = useRef(0);

	const nextEditNonce = useCallback((): number => {
		editNonceRef.current += 1;
		setEditCommitNonce(editNonceRef.current);
		return editNonceRef.current;
	}, []);

	const markDirty = useCallback(() => {
		if (untrackedDepthRef.current > 0) {
			return;
		}
		nextEditNonce();
		onDirtyRef.current?.();
	}, [nextEditNonce]);

	const [tracker] = useState(
		() =>
			new HistoryChangeTracker({
				history,
				onDirty: () => onDirtyRef.current?.(),
				selectionBefore: historySelection.before,
			}),
	);
	/** The document on screen: written as each render commits, read by Undo and Redo. */
	const rendered: RenderedDocument = {
		slides,
		sections,
		activeSlideIndex,
		canvasSize,
		templates: templateElementsBySlideId,
		theme,
		slideMasters,
		auxiliaryMasters: { notesMaster, handoutMaster },
		editNonce: editCommitNonce,
		pointerKey: `${pointerCommitNonce}|${pointerReleaseNonce}`,
		snapshot: buildHistorySnapshot,
	};
	const untracked = loading || Boolean(error);
	const renderedRef = useRef({ document: rendered, untracked });
	useIsomorphicLayoutEffect(() => {
		renderedRef.current = { document: rendered, untracked };
	});

	const restorePackageRef = useRef(onRestoreMasterPackage);
	useEffect(() => {
		restorePackageRef.current = onRestoreMasterPackage;
	}, [onRestoreMasterPackage]);
	const onRestoreThemeRef = useRef(onRestoreTheme);
	useEffect(() => {
		onRestoreThemeRef.current = onRestoreTheme;
	}, [onRestoreTheme]);
	/** Moving from `current` to `target` crosses a theme change: put the target's theme back. */
	const restoreTheme = useCallback(
		(current: EditorHistorySnapshot, target: EditorHistorySnapshot) => {
			const crossed = crossedHistoryTheme(current.theme, target.theme);
			if (crossed) {
				onRestoreThemeRef.current?.(crossed);
			}
		},
		[],
	);

	const withoutUndoStep = useCallback((apply: () => void) => {
		untrackedDepthRef.current += 1;
		try {
			apply();
		} finally {
			untrackedDepthRef.current -= 1;
		}
	}, []);

	// -- Stack navigation ---------------------------------------------------

	/**
	 * Undo and Redo first record what the tracking effect has not got to yet. The effect runs
	 * after paint for an edit that did not come from a key or pointer event (a paste), and not
	 * before a pointer is released, so the key press can overtake it.
	 */
	const stepHistory = useCallback(
		(direction: 'undo' | 'redo') => {
			const { document, untracked: blocked } = renderedRef.current;
			const live = slidesRef?.current;
			const nonce = editNonceRef.current;
			const now =
				blocked || trackingHeldRef.current
					? tracker.current(document, live, nonce)
					: tracker.settle(document, live, nonce);
			const { canUndo, canRedo } = history.getSnapshot();
			if (!(direction === 'undo' ? canUndo : canRedo)) {
				return;
			}
			const currentSnapshot = now.snapshot();
			const result = history[direction](currentSnapshot);
			if (!result) {
				return;
			}
			const target = cloneHistorySnapshot(result.snapshot);
			tracker.adopt(target, nextEditNonce());
			applyHistorySnapshot(target, result.selection);
			// Before the theme, which is written into the parts of the package now in place.
			const crossedPackage = crossedMasterPackage(currentSnapshot, target);
			if (crossedPackage) {
				restorePackageRef.current?.(crossedPackage);
			}
			restoreTheme(currentSnapshot, target);
			onDirtyRef.current?.();
		},
		[applyHistorySnapshot, history, nextEditNonce, restoreTheme, slidesRef, tracker],
	);
	const handleUndo = useCallback(() => stepHistory('undo'), [stepHistory]);
	const handleRedo = useCallback(() => stepHistory('redo'), [stepHistory]);

	// -- Reset --------------------------------------------------------------

	const resetHistory = useCallback(
		(initialSnapshot?: EditorHistorySnapshot | null) => {
			history.clear();
			tracker.reset(initialSnapshot ? cloneHistorySnapshot(initialSnapshot) : null);
		},
		[history, tracker],
	);

	// -- History tracking effect --------------------------------------------

	useEffect(() => {
		if (untracked || !tracker.arrived(rendered) || trackingHeldRef.current) {
			return;
		}
		if (hasActivePointerInteraction()) {
			// Defer, but make sure this run happens once the gesture ends: a
			// plain click never bumps `pointerCommitNonce`, so without this the
			// pending change waited for the NEXT edit and undid with it.
			deferUntilPointerReleased();
			return;
		}
		tracker.examine(rendered);
		historySelection.examined();
		// oxlint-disable-next-line react-hooks/exhaustive-deps -- `rendered` is a new object each render; its parts are listed
	}, [
		activeSlideIndex,
		buildHistorySnapshot,
		canvasSize.height,
		canvasSize.width,
		deferUntilPointerReleased,
		editCommitNonce,
		handoutMaster,
		hasActivePointerInteraction,
		notesMaster,
		pointerCommitNonce,
		pointerReleaseNonce,
		slides,
		slideMasters,
		templateElementsBySlideId,
		theme,
		tracker,
		untracked,
	]);

	// -- Public API ---------------------------------------------------------

	const absorbArrival = useCallback(
		(
			map: (snapshot: EditorHistorySnapshot) => EditorHistorySnapshot,
			install: () => void,
		): void => {
			const { document, untracked: blocked } = renderedRef.current;
			if (!blocked) {
				tracker.settle(document, slidesRef?.current, editNonceRef.current);
			}
			history.rewrite(map);
			tracker.absorb(map, nextEditNonce());
			install();
		},
		[history, nextEditNonce, slidesRef, tracker],
	);

	const rewriteHistory = useCallback(
		(map: (snapshot: EditorHistorySnapshot) => EditorHistorySnapshot): void => {
			const { document, untracked: blocked } = renderedRef.current;
			if (!blocked && !trackingHeldRef.current) {
				tracker.settle(document, slidesRef?.current, editNonceRef.current);
			}
			history.rewrite(map);
		},
		[history, slidesRef, tracker],
	);
	const adoptVersion = useCallback<EditorHistoryResult['adoptVersion']>(
		(map, live, install): void => {
			rewriteHistory(map);
			const recorded = historyTheme(live.theme, live.slideMasters);
			tracker.adopt(
				{
					...live.canvasSize,
					activeSlideIndex: renderedRef.current.document.activeSlideIndex,
					slides: live.slides,
					sections: live.sections,
					templateElementsBySlideId: live.templateElementsBySlideId,
					...(recorded ? { theme: recorded } : {}),
					auxiliaryMasters: live.auxiliaryMasters,
					slideMasters: live.slideMasters,
				},
				nextEditNonce(),
			);
			install();
		},
		[nextEditNonce, rewriteHistory, tracker],
	);
	const getEditNonce = useCallback(() => editNonceRef.current, []);

	const recordSlidesCommit = (
		nextSlides: PptxSlide[],
		label?: string,
		beforeSlides = slides,
		nextSlideMasters?: readonly PptxSlideMaster[],
		nextMasterPackage?: MasterPackage,
	): void => {
		// It reached a slide that has not parsed yet: `setSlides` refuses it, so it is no step.
		if (!pendingSlidesIntact(nextSlides)) {
			return;
		}
		const before = { ...buildHistorySnapshot(), slides: beforeSlides.map(cloneSlide) };
		const { theme: beforeTheme, ...unthemed } = before;
		const afterTheme = nextSlideMasters ? historyTheme(theme, nextSlideMasters) : beforeTheme;
		const after: EditorHistorySnapshot = {
			...unthemed,
			slides: nextSlides.map(cloneSlide),
			...(afterTheme ? { theme: afterTheme } : {}),
			...(nextSlideMasters ? { slideMasters: nextSlideMasters } : {}),
			...(nextMasterPackage ? { masterPackage: nextMasterPackage } : {}),
		};
		tracker.commit(before, after, label, nextEditNonce());
	};

	const commitSlides = (
		nextSlides: PptxSlide[],
		label?: string,
		beforeSlides = slides,
		nextSlideMasters?: readonly PptxSlideMaster[],
		nextMasterPackage?: MasterPackage,
	): void => {
		recordSlidesCommit(nextSlides, label, beforeSlides, nextSlideMasters, nextMasterPackage);
		setSlides(nextSlides);
		if (!pendingSlidesIntact(nextSlides)) {
			return;
		}
		onDirtyRef.current?.();
	};

	const recordMasterCommand: EditorHistoryResult['recordMasterCommand'] = (
		nextSlideMasters,
		masterPackage,
		label,
	) => {
		const before = buildHistorySnapshot();
		const afterTheme = historyTheme(theme, nextSlideMasters);
		const after: EditorHistorySnapshot = {
			...before,
			slideMasters: nextSlideMasters,
			masterPackage,
			...(afterTheme ? { theme: afterTheme } : {}),
		};
		tracker.commit(before, after, label, nextEditNonce());
	};

	const holdTracking = useCallback((held: boolean) => {
		trackingHeldRef.current = held;
	}, []);

	const markSaved = useCallback(() => {
		tracker.saved(renderedRef.current.document, slidesRef?.current, editNonceRef.current);
	}, [slidesRef, tracker]);

	return {
		absorbArrival,
		rewriteHistory,
		adoptVersion,
		getEditNonce,
		commitSlides,
		recordSlidesCommit,
		recordMasterCommand,
		holdTracking,
		canUndo: historyState.canUndo,
		canRedo: historyState.canRedo,
		undoLabel: historyState.undoLabel,
		redoLabel: historyState.redoLabel,
		handleUndo,
		handleRedo,
		resetHistory,
		holdPending: history.holdPending,
		attachCollaboration: history.attachCollaboration,
		markDirty,
		markSaved,
		withoutUndoStep,
		buildHistorySnapshot,
	};
}
