import type { CollaborationConfig, YDocLike, YjsFactories } from 'ooxml-ui/pptx';
import type { RoomLayoutSource } from 'ooxml-ui/pptx';
import {
	createCollaborationSlidePublisher,
	createRoomBaseline,
	createRoomLayoutArtwork,
	readSlidesFromYDoc,
} from 'ooxml-ui/pptx';
/**
 * collaboration-slides-sync.ts: local<->remote slide synchronization for the
 * vanilla viewer's collaboration session.
 *
 * Local edits publish granularly via the shared `reconcileSlidesInYDoc`
 * (diff by id, one transaction); remote updates read back via
 * `readSlidesFromYDoc` and replace the store's working slides. Echo-dedupe
 * (the room baseline) and the `applyingRemote` re-entrancy guard are owned here so
 * the collaboration controller only has to call `flushLocalSlides` /
 * `applyRemoteSlides` at the right moments.
 */
import type { PptxSlide } from 'pptx-viewer-core';

import { clampSlideIndex } from '../state';
import type { Store, ViewerState } from '../state';

export interface SlidesSync {
	/**
	 * Publish the current local slides into the doc (granular, echo-deduped). No-op while a remote
	 * apply is in flight or `publishSuppressed`. Returns whether the slides were written.
	 */
	flushLocalSlides(
		ydoc: YDocLike | null,
		factories: YjsFactories | null,
		config: CollaborationConfig | null,
		publishSuppressed: boolean,
		canPublish?: () => boolean,
		origin?: unknown,
	): boolean;
	/**
	 * Apply the doc's current slides into the store (skips an empty/unsynced
	 * doc). Applies unconditionally when the doc has slides: the JSON dedupe is
	 * only ever written here, never consulted, so callers can also use this to
	 * re-adopt the doc after a local content load. Returns whether doc slides
	 * were applied. `collaborating`: see {@link SlidesSync.adoptSlides}.
	 */
	applyRemoteSlides(
		ydoc: YDocLike | null,
		config: CollaborationConfig,
		collaborating?: boolean,
	): boolean;
	/**
	 * Apply slides selected by shared readiness, including an authoritative empty deck. While
	 * `collaborating`, edits not published yet stay in the store, and `onKeptEdits` runs.
	 */
	adoptSlides(slides: PptxSlide[], config: CollaborationConfig, collaborating?: boolean): void;
	/** Whether a remote apply is currently in flight (observer re-entrancy guard). */
	isApplyingRemote(): boolean;
	/** Cancel pending strict media publication without changing the last accepted baseline. */
	cancelPending(): void;
	/** Clear echo-dedupe/re-entrancy state (session teardown). */
	reset(): void;
}

export function createSlidesSync(
	store: Store<ViewerState>,
	scheduleWriteBack: (config: CollaborationConfig) => void,
	onKeptEdits: () => void,
	getHandler: () => RoomLayoutSource | null = () => null,
): SlidesSync {
	const baseline = createRoomBaseline();
	const roomLayouts = createRoomLayoutArtwork({
		getHandler,
		getSlides: () => store.get().heldDeck?.slides ?? store.get().slides,
		getTemplateElements: () =>
			store.get().heldDeck?.templateElementsBySlideId ?? store.get().templateElementsBySlideId,
		updateTemplateElements: (update) => {
			const held = store.get().heldDeck;
			if (held) {
				held.adopt({ templateElementsBySlideId: update(held.templateElementsBySlideId) });
			} else {
				store.set({ templateElementsBySlideId: update(store.get().templateElementsBySlideId) });
			}
		},
	});
	let applyingRemote = false;
	let activeDoc: YDocLike | null = null;
	let publisher: ReturnType<typeof createCollaborationSlidePublisher> | null = null;

	function flushLocalSlides(
		ydoc: YDocLike | null,
		factories: YjsFactories | null,
		config: CollaborationConfig | null,
		publishSuppressed: boolean,
		canPublish = () => true,
		origin?: unknown,
	): boolean {
		if (!ydoc || !factories || applyingRemote || publishSuppressed) {
			return false;
		}
		const slides = store.get().slides;
		if (activeDoc !== ydoc || !publisher) {
			publisher?.cancel();
			activeDoc = ydoc;
			publisher = createCollaborationSlidePublisher(
				ydoc,
				factories,
				(error) => config?.hostMedia?.onWriteError(error),
				origin,
				baseline,
			);
		}
		return publisher.publish({
			slides,
			isCurrent: () =>
				activeDoc === ydoc && !applyingRemote && store.get().slides === slides && canPublish(),
			onCommitted: () => {
				if (config) scheduleWriteBack(config);
			},
		});
	}

	function applyRemoteSlides(
		ydoc: YDocLike | null,
		config: CollaborationConfig,
		collaborating = false,
	): boolean {
		if (!ydoc) {
			return false;
		}
		const remote: PptxSlide[] = readSlidesFromYDoc(ydoc);
		if (remote.length === 0) {
			return false;
		}
		adoptSlides(remote, config, collaborating);
		return true;
	}

	function adoptSlides(
		remote: PptxSlide[],
		config: CollaborationConfig,
		collaborating = false,
	): void {
		const merge = baseline.adopt(remote);
		const held = store.get().heldDeck;
		const shown = collaborating ? merge(held?.slides ?? store.get().slides) : remote;
		publisher?.roomAdopted(shown !== remote);
		roomLayouts.roomChanging(held?.slides ?? store.get().slides);
		applyingRemote = true;
		try {
			held?.adopt({ slides: shown });
			store.set({
				...(held ? {} : { slides: shown }),
				currentSlide: clampSlideIndex(store.get().currentSlide, shown.length),
			});
		} finally {
			applyingRemote = false;
		}
		roomLayouts.roomChanged();
		scheduleWriteBack(config);
		if (shown !== remote) {
			onKeptEdits();
		}
	}

	function reset(): void {
		publisher?.cancel();
		publisher = null;
		activeDoc = null;
		baseline.reset();
		applyingRemote = false;
	}

	return {
		flushLocalSlides,
		applyRemoteSlides,
		adoptSlides,
		isApplyingRemote: () => applyingRemote,
		cancelPending: () => publisher?.cancel(),
		reset,
	};
}
