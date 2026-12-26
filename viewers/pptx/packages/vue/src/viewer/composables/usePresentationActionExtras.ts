import {
	openOrDownloadPayload,
	resolveOleVerbTarget,
	safeOpenUrl,
	toggleStageElementMedia,
} from 'ooxml-ui/pptx';
import type { ShowDeckChange } from 'ooxml-ui/pptx';
/**
 * usePresentationActionExtras: the wave-4 `PresentationActionRunner` verbs
 * (`lastViewed`, `customShow`, `openFile`, `openPresentation`, `playMedia`,
 * `oleVerb`) an on-slide Action Setting can trigger, alongside `goToSlide` /
 * `move` / `endShow`. Split out of `PresentationMode.vue` (already well past
 * the repo's ~300 LOC convention) so the show controller stays composable
 * plumbing rather than growing further.
 *
 * `customShow` needs to temporarily steer the SHOW ORDER itself (the running
 * show is not necessarily the one selected in the Custom Shows dialog any
 * more), so the caller's `activeShowOverride` ref is read by
 * `usePresentationShowOrder`'s `activeCustomShow` getter in `PresentationMode.vue`
 * instead of the `activeCustomShow` prop directly; this composable is what
 * writes to it.
 */
import type { PptxCustomShow, PptxSlide } from 'pptx-viewer-core';
import { ref, watch } from 'vue';
import type { Ref } from 'vue';

/** A custom show's membership, the shape `usePresentationShowOrder` reads. */
export type ActiveCustomShow = { id?: string; slideRIds: string[] } | null | undefined;

export interface UsePresentationActionExtrasInput {
	customShows: () => readonly PptxCustomShow[];
	currentIndex: Ref<number>;
	activeSlide: () => PptxSlide | undefined;
	/**
	 * `undefined` follows the dialog-selected show (`activeCustomShow` prop);
	 * a set value (including explicit `null`, "no show") overrides it while an
	 * on-slide custom-show action is running.
	 */
	activeShowOverride: Ref<ActiveCustomShow>;
	/** `showOrder.first`; called AFTER `activeShowOverride` changes, so it resolves against the new show. */
	firstShowSlide: (fallback: number) => number;
	goTo: (index: number) => void;
	/** The show frame's root element, so a media lookup cannot match a stray same-id node elsewhere on the page. */
	frameRoot: () => HTMLElement | null;
}

export interface UsePresentationActionExtrasResult {
	lastViewed: () => void;
	customShow: (customShowId: string, returnAfter: boolean) => void;
	/** Wire into `usePresentationNavigation`'s `onShowEnd`. */
	handleShowEnd: () => boolean;
	openFile: (target: string) => void;
	openPresentation: (target: string) => void;
	playMedia: (elementId: string | undefined) => void;
	oleVerb: (verb: number, elementId: string | undefined) => void;
	/**
	 * Slides were added, removed or moved during the show: keep the remembered ones. Call it before
	 * `currentIndex` follows.
	 */
	followSlides: (change: ShowDeckChange) => void;
}

export function usePresentationActionExtras(
	input: UsePresentationActionExtrasInput,
): UsePresentationActionExtrasResult {
	// "Last slide viewed": the index one step behind whatever `currentIndex` is
	// now, tracked as the show navigates (a plain jump, not a navigation stack,
	// matching PowerPoint's own single-level "last viewed" memory).
	const previousIndex = ref<number | null>(null);
	let trackedIndex = input.currentIndex.value;
	/** The new place of the slide on screen after others moved it: no slide was left. */
	let followedIndex: number | undefined;
	// `flush: 'sync'` on purpose: Vue's default (batched) flush would collapse
	// two navigations that happen before a render (e.g. a script-driven jump
	// followed immediately by another) into one callback that only sees the
	// FIRST old value and the LAST new one, silently dropping the slide in
	// between - exactly the value "last viewed" needs to remember.
	watch(
		input.currentIndex,
		(index) => {
			const isSameSlide = index === followedIndex;
			followedIndex = undefined;
			if (isSameSlide) {
				return;
			}
			previousIndex.value = trackedIndex;
			trackedIndex = index;
		},
		{ flush: 'sync' },
	);

	function lastViewed(): void {
		if (previousIndex.value !== null) {
			input.goTo(previousIndex.value);
		}
	}

	/** Set only while a "resume last slide viewed" sub-show is running. */
	const pendingReturn = ref<{ index: number; previousOverride: ActiveCustomShow } | null>(null);

	function customShow(customShowId: string, returnAfter: boolean): void {
		const target = input.customShows().find((show) => show.id === customShowId);
		if (!target) {
			return;
		}
		pendingReturn.value = returnAfter
			? { index: input.currentIndex.value, previousOverride: input.activeShowOverride.value }
			: null;
		input.activeShowOverride.value = target;
		input.goTo(input.firstShowSlide(input.currentIndex.value));
	}

	function handleShowEnd(): boolean {
		const pending = pendingReturn.value;
		if (!pending) {
			return false;
		}
		pendingReturn.value = null;
		input.activeShowOverride.value = pending.previousOverride;
		input.goTo(pending.index);
		return true;
	}

	function followSlides({ slideAt, place }: ShowDeckChange): void {
		if (previousIndex.value !== null) {
			previousIndex.value = place(previousIndex.value) ?? null;
		}
		if (pendingReturn.value) {
			const { index } = pendingReturn.value;
			pendingReturn.value = { ...pendingReturn.value, index: slideAt(index) };
		}
		const now = slideAt(trackedIndex);
		followedIndex = now === trackedIndex ? undefined : now;
		trackedIndex = now;
	}

	function openFile(target: string): void {
		safeOpenUrl(target);
	}

	function openPresentation(target: string): void {
		safeOpenUrl(target);
	}

	function playMedia(elementId: string | undefined): void {
		toggleStageElementMedia(input.frameRoot(), elementId);
	}

	/**
	 * A browser cannot run the verb in the owning application: classify it
	 * (see `resolveOleVerbTarget`) and open the recovered embedding
	 * accordingly. A running show never offers in-place editing, so 'edit'
	 * downgrades to the same "open the payload" behaviour as 'preview'; a
	 * generic Package object ('download') forces a real file download
	 * instead of trying to render it inline.
	 */
	function oleVerb(verb: number, elementId: string | undefined): void {
		const target = resolveOleVerbTarget(input.activeSlide(), elementId, verb);
		if (!target) {
			return;
		}
		openOrDownloadPayload(target.url, target.fileName ?? 'download', target.action === 'download');
	}

	return {
		lastViewed,
		customShow,
		handleShowEnd,
		openFile,
		openPresentation,
		playMedia,
		oleVerb,
		followSlides,
	};
}
