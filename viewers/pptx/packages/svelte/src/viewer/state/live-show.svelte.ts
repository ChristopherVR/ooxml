import type { LiveDocumentController } from 'ooxml-ui/pptx';
import { untrack } from 'svelte';

import type { EditorState } from '../editor/editor-state.svelte';
import type { PresentationController } from '../presentation';
import type { PresentationAnnotations } from '../presentation/presentation-annotations.svelte';
import type { PresenterCluster } from './create-viewer-state-presenter.svelte';
import type { ViewerState } from './viewer-state.svelte';

export interface LiveShowDeps {
	live: LiveDocumentController;
	viewer: ViewerState;
	editor: EditorState;
	presenter: PresenterCluster;
	presentation: PresentationController;
	annotations: PresentationAnnotations;
	getRootEl(): HTMLElement | null | undefined;
}

/**
 * Keep Slides Updated: tells the live changes of the presentation about the slide show while one
 * runs, also in the presenter view. Call it while the viewer is set up.
 */
export function useLiveShow(deps: LiveShowDeps): void {
	const { live, viewer, editor, presenter, presentation, annotations } = deps;
	const isShowing = $derived(viewer.isFullscreen || presenter.presenterMode);
	$effect(() => {
		if (!isShowing) {
			return;
		}
		return untrack(() =>
			live.startShow({
				stage: () => deps.getRootEl() ?? null,
				slideId: () =>
					presentation.endOfShowVisible ? undefined : editor.renderedSlides[viewer.current]?.id,
				isMoving: () => presentation.transition !== null || annotations.current !== null,
				order: () => presentation.showOrder(),
				end() {
					presenter.endPresenterShow();
					viewer.isFullscreen = false;
				},
				changing(change) {
					const { before, now, slideAt, place } = change;
					presenter.presenterSession.controller.deckChanged(before, now);
					annotations.controller.moveSlides(place);
					presentation.follow(slideAt(viewer.current), change);
				},
			}),
		);
	});
}
