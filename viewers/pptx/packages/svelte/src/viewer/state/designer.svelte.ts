import { createDesignerController } from 'ooxml-ui/pptx';
import type { DesignerController, DesignerHost } from 'ooxml-ui/pptx';
import { getContext, onDestroy, setContext } from 'svelte';

import type { EditorState } from '../editor/editor-state.svelte';
import { controllerState } from './controller-state';
import type { ViewerState } from './viewer-state.svelte';

const KEY = Symbol('pptx-designer');

export interface DesignerDeps extends Pick<
	DesignerHost,
	'root' | 'options' | 'locale' | 'translate' | 'formatPane'
> {
	editor: EditorState;
	viewer: ViewerState;
	/** The slides others in the session are on. */
	peerSlides(): readonly number[];
	canvasSize(): { width: number; height: number };
	isPresenting(): boolean;
}

/**
 * Design > Designer: gives the shared controller this viewer's slide, and the Design tab the
 * controller. Call it while the viewer is set up.
 */
export function provideDesigner(deps: DesignerDeps): void {
	const { editor, viewer } = deps;
	const controller = createDesignerController({
		root: deps.root,
		options: deps.options,
		locale: deps.locale,
		translate: deps.translate,
		formatPane: deps.formatPane,
		view() {
			const slide = editor.slides[viewer.current];
			return {
				slide,
				templates: slide && editor.templateElementsBySlideId[slide.id],
				slideCount: editor.slides.length,
				canvasSize: deps.canvasSize(),
				themeColorMap: editor.themeColorMap,
				canEdit:
					editor.editable &&
					!deps.isPresenting() &&
					!editor.masterViewTarget &&
					!editor.editTemplateMode,
				isShared: deps.peerSlides().includes(viewer.current),
			};
		},
		apply(slideId, elements) {
			if (editor.slides[viewer.current]?.id !== slideId) {
				return;
			}
			editor.commitActiveElements(elements);
			editor.selection.clear();
		},
	});
	const designer = controllerState(controller);
	$effect(() => {
		if (designer.current.isOpen) {
			controller.sync();
		}
	});
	onDestroy(() => controller.dispose());
	setContext(KEY, controller);
}

/** For the command: whether the pane is open (undefined without a viewer), and what a click does. */
export function useDesignerCommand(): {
	readonly isOpen: boolean | undefined;
	toggle(): void;
} {
	const controller = getContext<DesignerController | undefined>(KEY);
	const state = controller && controllerState(controller);
	return {
		get isOpen() {
			return state?.current.isOpen;
		},
		toggle: () => controller?.toggle(),
	};
}
