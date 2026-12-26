import {
	audienceSlideToFollow,
	createPresenterShowGuard,
	endAudienceDisplay,
	hostAudienceDeckSession,
	loadPresenterSessionDeck,
} from 'ooxml-ui/pptx';
import type { LiveDocumentController } from 'ooxml-ui/pptx';
import { onDestroy, onMount, untrack } from 'svelte';

import { PresenterSession } from '../presentation';
import type { CreateViewerStateOptions } from './create-viewer-state-types';
import { exitFullscreen } from './fullscreen';
import type { ViewerState } from './viewer-state.svelte';

export interface PresenterClusterDeps {
	viewer: ViewerState;
	options: CreateViewerStateOptions;
	/**
	 * Raise the end-of-slide-show screen. A forward reference into the
	 * presentation cluster, which is built later (it needs the session for its
	 * blackout / ink-markup keys); only ever called from a live session event.
	 */
	showEndOfShow(): void;
	/** Show the deck an audience window's host handed over (`presenterSession.loadDeck`). */
	loadAudienceDeck(bytes: Uint8Array): Promise<unknown>;
	/** The live changes of the presentation, which are created later. */
	getLive?(): LiveDocumentController;
}

export interface PresenterCluster {
	presenterSession: PresenterSession;
	/** Whether the presenter view (notes + next-slide preview) is up. */
	presenterMode: boolean;
	enterPresenterView(): void;
	endPresenterShow(): void;
	togglePresenterAudience(): void;
	onFullscreenExit(): void;
}

/**
 * The presenter/audience-display link: the cross-window `PresenterSession`,
 * its connect/dispose lifecycle, the slide-index mirror, and the presenter
 * view's own open flag. Split out of `createViewerState` to keep that file
 * under the repo's file-size budget. Named `use*`, not `build*`: it registers
 * `onMount` / `onDestroy` hooks and an `$effect`, so it must be called during
 * component initialization.
 */
export function usePresenterCluster(deps: PresenterClusterDeps): PresenterCluster {
	const { viewer, options } = deps;

	let presenterMode = $state(false);
	const showGuard = createPresenterShowGuard();
	// An audience tab can hear the presenter's slide before its own copy of the deck has parsed:
	// the shared rule keeps it until the deck has that slide.
	const followPresenter = (index: number): void => {
		const target = audienceSlideToFollow(index, viewer.slideCount, viewer.current);
		if (target !== null) {
			viewer.goTo(target);
		}
	};

	const presenterSession = new PresenterSession({
		getPresenterSession: () => options.getPresenterSession?.(),
		onHandoffError: () => options.onerror?.(options.t('pptx.presenter.audienceHandoffFailed')),
		getSource: options.getSource,
		getDecks: () => deps.getLive?.().sessionDecks(() => options.getPresenterSession?.()),
		onAudienceSlide: followPresenter,
		// The presenter ended the session: close this tab, and when the browser
		// refuses, leave the end-of-slide-show screen up instead of the editor.
		onAudienceExit: () => {
			if (endAudienceDisplay(window)) {
				deps.showEndOfShow();
			}
		},
	});
	const closePresenter = (): void => {
		showGuard.disarm();
		presenterMode = false;
		presenterSession.closeAudience();
	};
	onMount(() => {
		presenterSession.connect();
		if (presenterSession.isAudience) {
			viewer.isFullscreen = true;
		}
		// An audience window whose host hands the deck over itself (`presenterSession.loadDeck`,
		// for a viewer in a sandboxed frame) and passed no `source`: read it once and show it.
		const hostSession = options.getPresenterSession?.();
		const sessionId = hostAudienceDeckSession(hostSession, options.getSource() != null);
		if (sessionId) {
			loadPresenterSessionDeck(hostSession, sessionId)
				.then((bytes) => (bytes ? deps.loadAudienceDeck(bytes) : undefined))
				.catch(() => options.onerror?.(options.t('pptx.viewer.loadError')));
		}
	});
	onDestroy(() => presenterSession.dispose());
	$effect(() => {
		presenterSession.sync(viewer.current);
	});
	// A show begins when full screen does, unless the console is already up: it can drop out of
	// full screen and come back (an audience window opened) in the middle of a show.
	$effect(() => {
		if (viewer.isFullscreen && !untrack(() => presenterMode)) {
			untrack(() => presenterSession.startTimer());
		}
	});
	$effect(() => {
		if (presenterSession.isAudience) {
			followPresenter(presenterSession.snapshot.slideIndex);
		}
	});

	return {
		presenterSession,
		get presenterMode() {
			return presenterMode;
		},
		set presenterMode(next: boolean) {
			presenterMode = next;
		},
		enterPresenterView(): void {
			if (!viewer.isFullscreen && !presenterMode) {
				presenterSession.startTimer();
			}
			presenterMode = true;
		},
		endPresenterShow(): void {
			closePresenter();
			const root = options.getRootEl();
			if (root?.contains(root.ownerDocument.fullscreenElement)) {
				void exitFullscreen();
			}
		},
		togglePresenterAudience(): void {
			if (presenterSession.audienceOpen) {
				presenterSession.closeAudience();
				return;
			}
			if (viewer.isFullscreen) {
				showGuard.expectAudienceBounce();
			}
			if (!presenterSession.openAudience()) {
				showGuard.disarm();
			}
		},
		onFullscreenExit(): void {
			// Opening an audience popup can drop the presenter out of native fullscreen.
			// That intentional bounce must not close the console or the new audience window.
			if (showGuard.classifyFullscreenExit() === 'end-show') {
				closePresenter();
			}
		},
	};
}
