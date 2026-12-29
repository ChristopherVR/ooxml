import { COMMENT_READ_OFF, createViewerCommentRead } from 'ooxml-ui/pptx';
import type { CommentReadController, CommentReadState, ResolvedCustomization } from 'ooxml-ui/pptx';
import { getContext, onDestroy, setContext, untrack } from 'svelte';

import { controllerState } from './controller-state';
import type { ControllerState } from './controller-state';
import type { ViewerStateBag } from './create-viewer-state-types';

const COMMENT_READ_KEY = Symbol('pptx-svelte-comment-read');

export interface CommentReadRootInput {
	vm: Pick<ViewerStateBag, 'editor' | 'viewerMode' | 'parityUi' | 'optionsState'>;
	customization: () => ResolvedCustomization;
	root: () => HTMLElement | undefined;
	translate: (key: string, params?: Record<string, string | number>) => string;
}

/**
 * Which comments the user has not read: the shared `createViewerCommentRead`, provided to the
 * ribbon, the comments pane, the markers and the thumbnails. Must run synchronously in the root
 * component's script.
 */
export function provideCommentRead(input: CommentReadRootInput): CommentReadController {
	const { vm, customization, translate } = input;
	const { editor } = vm;
	const options = () => vm.optionsState.options;
	// The current slide is on screen: not in a show, the sorter or Slide Master view.
	const viewing = () =>
		vm.viewerMode !== 'present' &&
		!editor.masterViewTarget &&
		!vm.parityUi.slideSorterOpen &&
		!vm.parityUi.readingViewOpen;
	// The name the host or the user chose, never the fallback author.
	const author = () => editor.hostAuthorName || options().general.userName || undefined;
	const controller = createViewerCommentRead({
		slides: () => editor.slides,
		currentSlide: () => editor.currentSlideIndex,
		viewing,
		author,
		customization,
		options,
		root: () => input.root() ?? null,
		translate,
	});
	setContext(COMMENT_READ_KEY, controller);
	$effect(() => {
		void [editor.slides, editor.currentSlideIndex, viewing(), author(), customization(), options()];
		untrack(() => controller.sync());
	});
	onDestroy(() => controller.dispose());
	return controller;
}

/** The viewer's controller; undefined in a component that is mounted on its own. */
export function useCommentReadController(): CommentReadController | undefined {
	return getContext<CommentReadController | undefined>(COMMENT_READ_KEY);
}

/** Which comments are new. Without a viewer nothing is. */
export function useCommentRead(): ControllerState<CommentReadState> {
	const controller = useCommentReadController();
	return controller ? controllerState(controller) : { current: COMMENT_READ_OFF };
}

/** A context map carrying `controller`, for `mount(Component, { context })` in tests. */
export function commentReadContext(controller: CommentReadController): Map<symbol, unknown> {
	return new Map<symbol, unknown>([[COMMENT_READ_KEY, controller]]);
}
