import type { PresentationSnapshot } from 'ooxml-ui/pptx';

import type { EditorController } from './editor';
import type { Translator } from './i18n';
import type { PresentationAnnotationsController } from './presentation-annotations';
import { createPresentationAnnotationsController } from './presentation-annotations';
import type { Store, ViewerState } from './state';

export interface PresentationAnnotationsHost {
	sync(snapshot: PresentationSnapshot): void;
	/** Erase the ink on the slide on stage (E, and the show toolbar's Erase). */
	clearSlide(): void;
	/**
	 * Discard the show's ink. The controller owns the strokes, so emptying
	 * `snapshot.inkStrokes` alone never erased anything: the next `sync` remounted
	 * the overlay from the controller's own (untouched) list and the ink came
	 * straight back.
	 */
	clear(): void;
	/** The slides change during the show: the ink goes with them. */
	moveSlides(place: (index: number) => number | undefined): void;
	/** A stroke is under the pointer. */
	isDrawing(): boolean;
	finish(): Promise<'none' | 'kept' | 'discarded'>;
	dispose(): void;
}

export function createPresentationAnnotationsHost(options: {
	doc: Document;
	t: Translator;
	store: Store<ViewerState>;
	editor: EditorController;
	getStageWrap(): HTMLElement;
	isAudience(): boolean;
	getSnapshot(): PresentationSnapshot;
	updateSnapshot(patch: Partial<PresentationSnapshot>): void;
	/** File > Options > Advanced > "Prompt to keep ink annotations when exiting". */
	shouldPromptKeepAnnotations?(): boolean;
	/** Whether the deck can be edited, and so keep the ink. */
	canEdit?(): boolean;
}): PresentationAnnotationsHost {
	const controller: PresentationAnnotationsController = createPresentationAnnotationsController({
		doc: options.doc,
		t: options.t,
		getSlides: () => options.store.get().slides,
		commitSlides: (slides) => options.editor.commitSlides(slides),
		shouldPromptKeepAnnotations: options.shouldPromptKeepAnnotations,
		canEdit: options.canEdit,
		onStrokesChange: (inkStrokes) => options.updateSnapshot({ inkStrokes }),
		onPointerMove: ({ x, y }) =>
			options.updateSnapshot({
				pointer: {
					...(options.getSnapshot().pointer ?? {
						tool: 'laser',
						color: '#ef4444',
					}),
					x,
					y,
				},
			}),
	});
	return {
		sync(snapshot) {
			const state = options.store.get();
			controller.syncStage({
				stageWrap: options.getStageWrap(),
				// Ctrl+M hides the ink overlay without discarding the strokes.
				active: state.presenting && !options.isAudience() && snapshot.inkMarkupVisible !== false,
				slideIndex: state.currentSlide,
				canvasSize: state.canvasSize,
				pointer: snapshot.pointer,
				blackout: snapshot.blackout,
			});
		},
		clearSlide: () => controller.clearSlide(),
		clear: () => controller.clear(),
		moveSlides: (place) => controller.moveSlides(place),
		isDrawing: () => controller.isDrawing(),
		finish: () => controller.finishPresentation(),
		dispose: () => controller.dispose(),
	};
}
