import { createDesignerController } from 'ooxml-ui/pptx';
import type { DesignerController, DesignerHost, DesignerNeighbour } from 'ooxml-ui/pptx';
import { buildThemeColorMap } from 'pptx-viewer-core';

import type { EditorController } from './editor';
import type { Store, ViewerState } from './state';

export interface DesignerDeps extends Pick<
	DesignerHost,
	'root' | 'options' | 'locale' | 'translate'
> {
	store: Store<ViewerState>;
	getEditor(): Pick<EditorController, 'commitSlides'>;
	/** The Comments pane, which is not in the store. */
	comments: DesignerNeighbour;
}

/**
 * Design > Designer: gives the shared controller this viewer's slide. Its `dispose` also ends the
 * subscription to the store.
 */
export function attachDesigner(deps: DesignerDeps): DesignerController {
	const { store } = deps;
	const controller = createDesignerController({
		root: deps.root,
		options: deps.options,
		locale: deps.locale,
		translate: deps.translate,
		panes: [
			{
				isOpen: () => store.get().inspectorOpen,
				setOpen: (inspectorOpen) => store.set({ inspectorOpen }),
			},
			deps.comments,
		],
		view() {
			const state = store.get();
			const slide = state.slides[state.currentSlide];
			return {
				slide,
				templates: slide && state.templateElementsBySlideId[slide.id],
				slideCount: state.slides.length,
				canvasSize: state.canvasSize,
				themeColorMap: state.colorScheme ? buildThemeColorMap(state.colorScheme) : undefined,
				canEdit:
					state.editable && !state.presenting && !state.masterViewTarget && !state.editTemplateMode,
				isShared: state.remotePresences.some(
					(peer) => peer.activeSlideIndex === state.currentSlide,
				),
			};
		},
		apply(slideId, elements) {
			deps
				.getEditor()
				.commitSlides(
					store
						.get()
						.slides.map((slide) => (slide.id === slideId ? { ...slide, elements } : slide)),
				);
		},
	});
	const unsubscribe = store.subscribe(() => controller.sync());
	return {
		...controller,
		dispose() {
			unsubscribe();
			controller.dispose();
		},
	};
}
