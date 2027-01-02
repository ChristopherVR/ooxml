/**
 * usePresentationViewport: the slideshow overlay's relationship to the window
 * (fit-to-viewport scale, the centring frame box, and real fullscreen).
 *
 * These belong together because they are the same concern seen twice: the
 * Fullscreen API changes the window size, which changes the scale. Absence of
 * the Fullscreen API degrades gracefully to the fixed `inset: 0` overlay, so
 * every call here is defensive rather than feature-detected once.
 */
import { createPresenterShowGuard, fillsScreen } from 'ooxml-ui/pptx';
import type { ComputedRef, CSSProperties, Ref } from 'vue';
import { computed, onBeforeUnmount, onMounted, ref } from 'vue';

import type { CanvasSize } from '../types';

export interface UsePresentationViewportOptions {
	/** The slide's authored pixel size, as a getter so a deck swap re-scales. */
	canvasSize: () => CanvasSize;
	/** The overlay root; the element fullscreen is requested on. */
	overlayRef: Ref<HTMLElement | null>;
	/**
	 * True for an audience display. Browsers reject a fullscreen request that is
	 * not user-initiated, and an audience tab is opened programmatically, so it
	 * retries once on the viewer's first interaction instead of giving up.
	 */
	isAudience: boolean;
	/** A deliberate exit from native fullscreen ends the slide show. */
	onFullscreenExit: () => void;
}

export interface UsePresentationViewportResult {
	/** Fit-to-viewport scale, preserving aspect ratio. */
	scale: ComputedRef<number>;
	/**
	 * Box sized to the SCALED footprint. The stage itself uses
	 * `transform: scale()` with a `top left` origin, so its laid-out box still
	 * occupies the unscaled dimensions and flexbox cannot centre it without
	 * this wrapper.
	 */
	frameStyle: ComputedRef<CSSProperties>;
	/** Open a popup without treating the resulting fullscreen bounce as End Show. */
	openAudience: (open: () => boolean) => void;
	/** Leave the full screen of this show, if it has one. */
	exitFullscreen: () => void;
}

export function usePresentationViewport(
	options: UsePresentationViewportOptions,
): UsePresentationViewportResult {
	const showGuard = createPresenterShowGuard();
	let ownerDocument: Document | undefined;
	let wasFullscreen = false;
	const viewportWidth = ref(typeof window === 'undefined' ? 0 : window.innerWidth);
	const viewportHeight = ref(typeof window === 'undefined' ? 0 : window.innerHeight);

	const scale = computed(() => {
		const { width, height } = options.canvasSize();
		if (width <= 0 || height <= 0 || viewportWidth.value <= 0 || viewportHeight.value <= 0) {
			return 1;
		}
		return Math.min(viewportWidth.value / width, viewportHeight.value / height);
	});

	const frameStyle = computed<CSSProperties>(() => ({
		width: `${options.canvasSize().width * scale.value}px`,
		height: `${options.canvasSize().height * scale.value}px`,
	}));

	function handleResize(): void {
		viewportWidth.value = window.innerWidth;
		viewportHeight.value = window.innerHeight;
	}

	function requestFullscreen(): void {
		const el = options.overlayRef.value;
		if (!el || typeof el.requestFullscreen !== 'function') {
			return;
		}
		try {
			void el.requestFullscreen().catch(() => {
				/* ignore fullscreen errors */
			});
		} catch {
			/* fullscreen not supported */
		}
	}

	function ownsFullscreen(): boolean {
		return fillsScreen(options.overlayRef.value, wasFullscreen);
	}

	function handleFullscreenChange(): void {
		const fullscreen = ownsFullscreen();
		const leftFullscreen = wasFullscreen && !fullscreen;
		wasFullscreen = fullscreen;
		if (leftFullscreen && showGuard.classifyFullscreenExit() === 'end-show') {
			options.onFullscreenExit();
		}
	}

	function openAudience(open: () => boolean): void {
		if (ownsFullscreen()) {
			showGuard.expectAudienceBounce();
		}
		if (!open()) {
			showGuard.disarm();
		}
	}

	function exitFullscreen(): void {
		if (
			!ownerDocument ||
			!fillsScreen(options.overlayRef.value, true) ||
			typeof ownerDocument.exitFullscreen !== 'function'
		) {
			return;
		}
		try {
			void ownerDocument.exitFullscreen().catch(() => {
				/* Fullscreen already ended. */
			});
		} catch {
			/* Fullscreen is unavailable in this host. */
		}
	}

	function requestOnInteraction(): void {
		removeInteractionListeners();
		requestFullscreen();
	}

	function removeInteractionListeners(): void {
		ownerDocument?.removeEventListener('pointerdown', requestOnInteraction);
		ownerDocument?.removeEventListener('keydown', requestOnInteraction);
	}

	onMounted(() => {
		ownerDocument = options.overlayRef.value?.ownerDocument;
		ownerDocument?.addEventListener('fullscreenchange', handleFullscreenChange);
		window.addEventListener('resize', handleResize);
		handleResize();
		requestFullscreen();
		if (options.isAudience) {
			ownerDocument?.addEventListener('pointerdown', requestOnInteraction);
			ownerDocument?.addEventListener('keydown', requestOnInteraction);
		}
	});

	onBeforeUnmount(() => {
		ownerDocument?.removeEventListener('fullscreenchange', handleFullscreenChange);
		removeInteractionListeners();
		window.removeEventListener('resize', handleResize);
		showGuard.disarm();
		// The full screen ended before (`afterFullScreen`), or ends as the browser sees the overlay go.
	});

	return { scale, frameStyle, openAudience, exitFullscreen };
}
