import { COMMENT_READ_OFF, createViewerCommentRead } from 'ooxml-ui/pptx';
import type {
	CommentReadController,
	CommentReadState,
	ResolvedCustomization,
	ViewerOptions,
} from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';
import { inject, onBeforeUnmount, onMounted, provide, shallowRef, watch } from 'vue';
import type { InjectionKey, ShallowRef } from 'vue';

import { useController } from './useController';

export interface UseCommentReadStateInput {
	slides: () => PptxSlide[];
	activeSlideIndex: () => number;
	/** Whether the current slide is on screen: not in a show, the sorter or Slide Master view. */
	viewing: () => boolean;
	/** The name the host or the user chose, never the fallback author. */
	author: () => string | undefined;
	customization: () => ResolvedCustomization;
	options: () => ViewerOptions;
	root: () => HTMLElement | null;
	translate: (key: string, params?: Record<string, string | number>) => string;
}

const COMMENT_READ_KEY: InjectionKey<CommentReadController> = Symbol('pptx-vue-comment-read');

/**
 * Which comments the user has not read: the shared `createViewerCommentRead`, provided to the
 * ribbon, the comments pane, the markers and the thumbnails.
 */
export function useCommentReadState(input: UseCommentReadStateInput): CommentReadController {
	const { slides, activeSlideIndex, ...view } = input;
	const controller = createViewerCommentRead({ slides, currentSlide: activeSlideIndex, ...view });
	provide(COMMENT_READ_KEY, controller);
	onMounted(() => {
		watch(
			() => [
				slides(),
				activeSlideIndex(),
				view.viewing(),
				view.author(),
				view.customization(),
				view.options(),
			],
			() => controller.sync(),
			{ immediate: true, flush: 'post' },
		);
	});
	onBeforeUnmount(() => controller.dispose());
	return controller;
}

/** The viewer's controller; undefined in a component that is mounted on its own. */
export function useCommentReadController(): CommentReadController | undefined {
	return inject(COMMENT_READ_KEY, undefined);
}

/** Which comments are new. Without a viewer nothing is. */
export function useCommentRead(): Readonly<ShallowRef<CommentReadState>> {
	const controller = useCommentReadController();
	return controller ? useController(controller) : shallowRef(COMMENT_READ_OFF);
}
