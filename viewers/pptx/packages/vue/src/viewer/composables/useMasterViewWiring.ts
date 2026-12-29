import {
	buildInlineTextCommitPatch,
	clampMasterViewTarget,
	deleteMasterViewElements,
	ensureMasterViewPart,
	masterViewBackgroundColor,
	masterViewElements,
	masterViewPageSize,
	masterViewPageSlide,
	remapTextBody,
	setMasterViewBackgroundColor,
	updateMasterViewElement,
} from 'ooxml-ui/pptx';
import type {
	InlineTextEditSnapshot,
	MasterViewDocument,
	MasterViewSizes,
	MasterViewTarget,
	MasterViewWrite,
} from 'ooxml-ui/pptx';
/**
 * useMasterViewWiring: View > Master Views (slide / notes / handout masters).
 *
 * Wraps the plain tab/index state from {@link useMasterViewState} with the
 * edits the overlay can make. The notes and handout masters are edited in
 * place (they are single parts, not per-slide), so each mutation must also
 * mark the deck dirty by hand: they are not part of `slides`, which is what the
 * autosave watcher observes.
 */
import type {
	PptxElement,
	PptxHandoutMaster,
	PptxNotesMaster,
	PptxSlide,
	PptxSlideMaster,
} from 'pptx-viewer-core';
import type { ComputedRef, Ref, ShallowRef } from 'vue';
import { computed, watch, watchEffect } from 'vue';

import type { CanvasSize } from '../types';
import type { UseMasterViewStateResult } from './useMasterViewState';
import { useMasterViewState } from './useMasterViewState';

export interface UseMasterViewWiringOptions {
	slideMasters: ShallowRef<PptxSlideMaster[]>;
	notesMaster: ShallowRef<PptxNotesMaster | undefined>;
	handoutMaster: ShallowRef<PptxHandoutMaster | undefined>;
	canvasSize: Ref<CanvasSize>;
	/** The deck's `p:notesSz` in pixels. */
	notesCanvasSize: Ref<CanvasSize | undefined>;
	/** Record an undo step; called before each edit. */
	pushHistory: () => void;
	/** Flag the deck as edited; these parts sit outside the watched `slides` array. */
	markDirty: () => void;
}

export interface UseMasterViewWiringResult extends UseMasterViewStateResult {
	/**
	 * The master (optionally overlaid with the selected layout) rendered as a
	 * pseudo-slide, so the ordinary `SlideStage` can paint it.
	 */
	activeMasterViewSlide: ComputedRef<PptxSlide | undefined>;
	/** The page the open tab edits: the slide, or the notes page for the other two masters. */
	activeMasterViewSize: ComputedRef<CanvasSize>;
	/** Every element the master canvas is painting, for the selection overlay. */
	activeMasterViewElements: ComputedRef<PptxElement[]>;
	onNotesMasterBackgroundChange: (backgroundColor: string) => void;
	onHandoutMasterBackgroundChange: (backgroundColor: string) => void;
	onHandoutSlidesPerPageChange: (slidesPerPage: number) => void;
	/**
	 * Write one master-view element edit back to the part that owns it. Vue was
	 * the only binding with no master-view edit affordance at all.
	 */
	onMasterViewElementUpdate: (
		elementId: string,
		patch: Partial<PptxElement>,
		/** A step of a drag whose undo step {@link onMasterViewTransformStart} already recorded. */
		live?: boolean,
	) => void;
	/** A drag, resize or rotation begins: all of it is one undo step. */
	onMasterViewTransformStart: () => void;
	/**
	 * Commit inline-edited text onto a master/layout shape, remapping the typed
	 * plain text over the element's existing runs so per-run styling survives.
	 */
	onMasterViewTextCommit: (
		elementId: string,
		text: string,
		snapshot?: InlineTextEditSnapshot,
	) => void;
	/** Remove master/layout shapes, each from whichever part owns it. */
	onMasterViewElementDelete: (elementIds: readonly string[]) => void;
	/** The background colour of the master or layout the sidebar has selected. */
	activeMasterViewBackground: ComputedRef<string | undefined>;
	/** Set that background; the empty string clears it back to inherited. */
	onMasterViewBackgroundChange: (backgroundColor: string) => void;
}

export function useMasterViewWiring(
	options: UseMasterViewWiringOptions,
): UseMasterViewWiringResult {
	const state = useMasterViewState();

	function onNotesMasterBackgroundChange(backgroundColor: string): void {
		const notesMaster = options.notesMaster.value;
		applyWrite(notesMaster ? { notesMaster: { ...notesMaster, backgroundColor } } : null);
	}

	function onHandoutMasterBackgroundChange(backgroundColor: string): void {
		const handoutMaster = options.handoutMaster.value;
		applyWrite(handoutMaster ? { handoutMaster: { ...handoutMaster, backgroundColor } } : null);
	}

	function onHandoutSlidesPerPageChange(slidesPerPage: number): void {
		state.handoutSlidesPerPage.value = slidesPerPage;
		const handoutMaster = options.handoutMaster.value;
		applyWrite(handoutMaster ? { handoutMaster: { ...handoutMaster, slidesPerPage } } : null);
	}

	// An undo can take away the selected master or layout.
	watch(options.slideMasters, (masters) => {
		const selected = clampMasterViewTarget(masters, {
			masterIndex: state.activeMasterIndex.value,
			layoutIndex: state.activeLayoutIndex.value,
		});
		state.activeMasterIndex.value = selected.masterIndex;
		state.activeLayoutIndex.value = selected.layoutIndex;
	});

	/** The document + target the shared master-view rules operate on. */
	function masterViewDocument(): MasterViewDocument {
		return {
			slideMasters: options.slideMasters.value,
			notesMaster: options.notesMaster.value,
			handoutMaster: options.handoutMaster.value,
		};
	}

	function masterViewTarget(): MasterViewTarget {
		return {
			tab: state.masterViewTab.value,
			masterIndex: state.activeMasterIndex.value,
			layoutIndex: state.activeLayoutIndex.value,
		};
	}

	function sizes(): MasterViewSizes {
		return { slide: options.canvasSize.value, notes: options.notesCanvasSize.value };
	}

	const activeMasterViewSlide = computed<PptxSlide | undefined>(() =>
		masterViewPageSlide(
			masterViewDocument(),
			masterViewTarget(),
			sizes(),
			state.handoutSlidesPerPage.value,
		),
	);

	const activeMasterViewSize = computed(() =>
		masterViewPageSize(state.masterViewTab.value, sizes()),
	);

	// A deck without the open tab's master gets the default one. Opening the view is no edit, so
	// this does not mark the deck as changed.
	watchEffect(() => {
		const write =
			state.showMasterView.value &&
			ensureMasterViewPart(
				masterViewDocument(),
				state.masterViewTab.value,
				options.notesCanvasSize.value,
			);
		if (write && write.notesMaster) {
			options.notesMaster.value = write.notesMaster;
		}
		if (write && write.handoutMaster) {
			options.handoutMaster.value = write.handoutMaster;
		}
	});

	const activeMasterViewElements = computed<PptxElement[]>(() =>
		masterViewElements(masterViewDocument(), masterViewTarget()),
	);

	/** Land one shared `MasterViewWrite` on the refs the viewer holds. */
	function applyWrite(write: MasterViewWrite | null, live = false): void {
		if (!write) {
			return;
		}
		if (!live) {
			options.pushHistory();
		}
		if (write.slideMasters) {
			options.slideMasters.value = write.slideMasters;
		}
		if (write.notesMaster) {
			options.notesMaster.value = write.notesMaster;
		}
		if (write.handoutMaster) {
			options.handoutMaster.value = write.handoutMaster;
		}
		options.markDirty();
	}

	function onMasterViewElementUpdate(
		elementId: string,
		patch: Partial<PptxElement>,
		live = false,
	): void {
		applyWrite(
			updateMasterViewElement(masterViewDocument(), masterViewTarget(), elementId, patch),
			live,
		);
	}

	function onMasterViewTransformStart(): void {
		options.pushHistory();
	}

	function onMasterViewTextCommit(
		elementId: string,
		text: string,
		snapshot?: InlineTextEditSnapshot,
	): void {
		const element = activeMasterViewElements.value.find(
			(candidate) => candidate.id === elementId,
		) as (PptxElement & { text?: string; textSegments?: unknown; textStyle?: unknown }) | undefined;
		if (!element) {
			return;
		}
		if (snapshot?.elementId === elementId && snapshot.text === text && snapshot.textSegments) {
			const patch = buildInlineTextCommitPatch(element, text, snapshot);
			if (patch) {
				onMasterViewElementUpdate(elementId, patch);
			}
			return;
		}
		// Clicking in and straight back out is not an edit. Committing anyway
		// would remap the runs from the seeded plain text, which erases the rich
		// `textSegments` of a shape that carries runs but no flat `text` (the
		// same trap `useInlineEditing` guards on the ordinary canvas).
		const current = element.text ?? '';
		if (text === current) {
			return;
		}
		onMasterViewElementUpdate(elementId, remapTextBody(element, text) as Partial<PptxElement>);
	}

	function onMasterViewElementDelete(elementIds: readonly string[]): void {
		applyWrite(deleteMasterViewElements(masterViewDocument(), masterViewTarget(), elementIds));
	}

	const activeMasterViewBackground = computed<string | undefined>(() =>
		masterViewBackgroundColor(masterViewDocument(), masterViewTarget()),
	);

	function onMasterViewBackgroundChange(backgroundColor: string): void {
		applyWrite(
			setMasterViewBackgroundColor(masterViewDocument(), masterViewTarget(), backgroundColor),
		);
	}

	return {
		...state,
		activeMasterViewSlide,
		activeMasterViewSize,
		activeMasterViewElements,
		onNotesMasterBackgroundChange,
		onHandoutMasterBackgroundChange,
		onHandoutSlidesPerPageChange,
		onMasterViewElementUpdate,
		onMasterViewTransformStart,
		onMasterViewTextCommit,
		onMasterViewElementDelete,
		activeMasterViewBackground,
		onMasterViewBackgroundChange,
	};
}
