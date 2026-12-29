import {
	createViewerCommentRead,
	DEFAULT_VIEWER_OPTIONS,
	READING_VIEW_ATTR,
	type CommentReadController,
	type ResolvedCustomization,
	type ViewerOptions,
} from 'ooxml-ui/pptx';

import type { Store, ViewerState } from './state';

export interface CommentReadStateDeps {
	store: Store<ViewerState>;
	/** The chrome's root; another one after the chrome is rebuilt. */
	root(): HTMLElement | undefined;
	/** The host's `authorName` option. */
	authorName: string | undefined;
	customization(): ResolvedCustomization;
	/** Undefined until the viewer has made its options. */
	options(): ViewerOptions | undefined;
	translate(key: string, params?: Record<string, string | number>): string;
}

/** Views that lie over the slide. The open one is in the DOM only, not in the store. */
const COVERS = `[data-pptx-slide-sorter], [${READING_VIEW_ATTR}]`;

/**
 * Which comments the user has not read: the shared `createViewerCommentRead` over the viewer's
 * store. The viewer calls `sync` when its options or its customization change.
 */
export function createCommentReadState(deps: CommentReadStateDeps): CommentReadController {
	const { store } = deps;
	const options = () => deps.options() ?? DEFAULT_VIEWER_OPTIONS;
	const controller = createViewerCommentRead({
		slides: () => store.get().slides,
		currentSlide: () => store.get().currentSlide,
		viewing: () => {
			const state = store.get();
			return !state.presenting && !state.masterViewTarget && !deps.root()?.querySelector(COVERS);
		},
		// The name the host or the user chose, never the fallback author.
		author: () => deps.authorName || options().general.userName || undefined,
		customization: deps.customization,
		options,
		root: deps.root,
		translate: deps.translate,
	});
	const unsubscribe = store.subscribe((state, previous) => {
		if (
			state.slides !== previous.slides ||
			state.currentSlide !== previous.currentSlide ||
			state.presenting !== previous.presenting ||
			state.masterViewTarget !== previous.masterViewTarget
		) {
			controller.sync();
		}
	});
	// Opening or closing one of those views changes nothing in the store.
	const covers = new MutationObserver(controller.sync);
	let watched: HTMLElement | undefined;
	return {
		...controller,
		sync() {
			const root = deps.root();
			if (root !== watched) {
				covers.disconnect();
				watched = root;
				if (root) {
					covers.observe(root, { childList: true });
				}
			}
			controller.sync();
		},
		dispose() {
			unsubscribe();
			covers.disconnect();
			watched = undefined;
			controller.dispose();
		},
	};
}
