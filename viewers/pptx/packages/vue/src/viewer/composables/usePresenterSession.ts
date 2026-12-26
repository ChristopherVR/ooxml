/**
 * `usePresenterSession`: the presenter and audience windows for the Vue
 * binding. The window, deck hand-over, channel protocol and Swap Displays are
 * the shared `createPresenterSessionController`; this composable ties it to
 * the component lifecycle and the current slide.
 *
 * @module composables/usePresenterSession
 */

import {
	audienceSlideToFollow,
	createPresenterSessionController,
	presenterSessionHostDeps,
} from 'ooxml-ui/pptx';
import type {
	LiveDocumentController,
	PptxPresenterSessionOptions,
	PresentationSnapshot,
	PresenterSessionHandoffError,
} from 'ooxml-ui/pptx';
import { computed, onBeforeUnmount, onMounted, watch } from 'vue';
import type { Ref } from 'vue';

import { useController } from './useController';

export interface PresenterSessionOptions {
	currentSlideIndex: Ref<number>;
	/**
	 * Slides in the loaded deck. An audience tab can hear the presenter's slide before its own
	 * copy of the deck has parsed; that slide is applied once the count covers it.
	 */
	slideCount: () => number;
	content: () => ArrayBuffer | Uint8Array | null;
	onAudienceSlide: (index: number) => void;
	onAudienceExit: () => void;
	/** The host's own audience-window hand-off (the viewer's `presenterSession` prop). */
	presenterSession?: PptxPresenterSessionOptions | undefined;
	/** The deck as it is open now, which the audience gets instead of `content`. */
	live?: LiveDocumentController | undefined;
	/** The deck could not be handed to the audience window, which was closed. */
	onHandoffError?: (error: PresenterSessionHandoffError) => void;
}

export function usePresenterSession(options: PresenterSessionOptions) {
	const follow = (index: number): void => {
		const target = audienceSlideToFollow(
			index,
			options.slideCount(),
			options.currentSlideIndex.value,
		);
		if (target !== null) {
			options.onAudienceSlide(target);
		}
	};
	const session = createPresenterSessionController({
		...presenterSessionHostDeps(options.presenterSession),
		...(options.onHandoffError ? { onHandoffError: options.onHandoffError } : {}),
		getSource: options.content,
		...options.live?.sessionDecks(() => options.presenterSession),
		initialSlideIndex: options.currentSlideIndex.value,
		onAudienceSlide: follow,
		onAudienceExit: options.onAudienceExit,
	});
	const state = useController(session);
	const isAudience = session.getSnapshot().role === 'audience';

	watch(options.currentSlideIndex, (slideIndex) => {
		if (!isAudience) {
			session.updateSnapshot({ slideIndex });
		}
	});
	// The presenter's first snapshot can land before this tab's deck has parsed (shared
	// `audienceSlideToFollow`): show its slide as soon as the deck has it.
	watch(options.slideCount, () => {
		if (isAudience) {
			follow(session.getSnapshot().snapshot.slideIndex);
		}
	});
	onMounted(session.connect);
	onBeforeUnmount(session.dispose);

	return {
		isAudience,
		audienceOpen: computed(() => state.value.audienceOpen),
		snapshot: computed<PresentationSnapshot>(() => state.value.snapshot),
		/** The console's elapsed-time timer, which Pause and Reset drive. */
		timer: computed(() => state.value.timer),
		startTimer: session.startTimer,
		updateSnapshot: session.updateSnapshot,
		openAudience: session.openAudience,
		closeAudience: session.closeAudience,
		swapDisplays: session.swapDisplays,
		deckChanged: session.deckChanged,
	};
}
