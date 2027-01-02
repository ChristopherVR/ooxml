import type {
	HistoryTheme,
	IncompleteDeckCopy,
	ProgressiveAssets,
	ProgressiveDeckController,
	PartialLoadState,
	ProgressiveRewrite,
} from 'ooxml-ui/pptx';
import type {
	PptxHandoutMaster,
	PptxNotesMaster,
	PptxSlide,
	PptxSlideMaster,
} from 'pptx-viewer-core';
import { customRef, ref } from 'vue';
import type { Ref, ShallowRef } from 'vue';

import type { TemplateElementMap } from './template-editing';
import type { HistorySnapshot } from './useEditorHistory';

/** What the viewer around `useLoadContent` lends it so a long deck can open early. */
export interface EarlyOpenOptions {
	/** Asked once per load; a collaboration room must never see part of a deck. */
	allowed: () => boolean;
	/** A gesture or a gallery preview is running: nothing is installed under it. */
	isBusy: () => boolean;
	/** The user changed the deck, or is typing in it: when its load fails it stays open. */
	isEdited: () => boolean;
	sessionRecovery?: () => boolean;
	/** What a copy of the loaded slides needs besides the deck itself. */
	copyTo: () => Pick<IncompleteDeckCopy, 'sourceName' | 'storage'>;
	/** The editor opened on this slide. */
	opened: (activeSlideIndex: number, recovered?: boolean) => void;
	/** The open deck will never be whole and is gone: forget its undo steps and edits. */
	abandoned: () => void;
	/** The load failed with this message, but the edited slides stay open. */
	incomplete: (message: string) => void;
	/** The viewer's `partial-load` event. */
	partialLoad?: (state: PartialLoadState) => void;
	/** Map every undo and redo state, with no step of its own. */
	rewriteHistory: (map: (snapshot: HistorySnapshot) => HistorySnapshot) => void;
}

/** The deck-wide parts of an undo state that the finished load supplies. */
export interface LoadedHistoryParts {
	theme: HistoryTheme | undefined;
	slideMasters: PptxSlideMaster[];
	themeColorMap: Record<string, string> | undefined;
	notesMaster: PptxNotesMaster | undefined;
	handoutMaster: PptxHandoutMaster | undefined;
}

/**
 * The slides of a deck that may be open before all of it has parsed. Each write to `slides`
 * follows the rules of `createProgressiveDeckController` (`ooxml-ui/pptx`), so a slide list built
 * before a slide arrived never empties it, and a command that reached an unparsed slide is refused.
 */
export function useProgressiveDeck(
	templates: ShallowRef<TemplateElementMap>,
	media: ShallowRef<Map<string, string>>,
) {
	let current: PptxSlide[] = [];
	let controller: ProgressiveDeckController | null = null;
	const slides = customRef<PptxSlide[]>((track, trigger) => ({
		get() {
			track();
			return current;
		},
		set(asked) {
			const next = controller?.acceptSlides(current, asked) ?? asked;
			if (next !== current) {
				current = next;
				trigger();
			}
		},
	})) as Ref<PptxSlide[]> as ShallowRef<PptxSlide[]>;
	/** The editor is open, but the rest of the deck still parses. */
	const deckLoading = ref(false);
	/** Arriving slides are being installed: a change of the deck that is no edit. */
	const installing = ref(false);

	return {
		slides,
		deckLoading,
		installing,
		/** The controller of the deck on screen, when it opened early. */
		current: () => controller,
		opened(next: ProgressiveDeckController): void {
			controller = next;
			deckLoading.value = true;
		},
		/** Another document replaces this one, or its load failed with nothing edited: drop it. */
		reset(host?: EarlyOpenOptions): void {
			const deck = controller;
			controller = null;
			const whole = deck?.getSnapshot().complete;
			// A whole deck may still hold a command that waits for the user's typing to end.
			deck?.drop();
			if (deck && !whole) {
				slides.value = [];
				// oxlint-disable-next-line react/immutability -- Vue ref write, not a React prop mutation
				templates.value = {};
				host?.abandoned();
			}
			deckLoading.value = false;
		},
		/** Everything is installed: run what waited for it. */
		finish(): void {
			deckLoading.value = false;
			controller?.finish();
		},
		/** Bring the live deck and every undo state up to date with the slides that arrived. */
		absorb(
			rewrite: ProgressiveRewrite,
			assets: ProgressiveAssets,
			host: EarlyOpenOptions,
			loaded?: LoadedHistoryParts,
		): void {
			host.rewriteHistory(({ theme, themeColorMap, notesMaster, handoutMaster, ...snapshot }) => {
				const parts: Partial<LoadedHistoryParts> = loaded ?? {
					theme,
					themeColorMap,
					notesMaster,
					handoutMaster,
				};
				return {
					...snapshot,
					notesMaster: parts.notesMaster,
					handoutMaster: parts.handoutMaster,
					slides: rewrite(snapshot.slides, true),
					template: { ...snapshot.template, ...structuredClone(assets.templates) },
					...(parts.slideMasters && { slideMasters: parts.slideMasters }),
					...(parts.theme && { theme: parts.theme }),
					...(parts.themeColorMap && { themeColorMap: { ...parts.themeColorMap } }),
				};
			});
			installing.value = true;
			try {
				if (assets.mediaUrls.size > 0) {
					// oxlint-disable-next-line react/immutability -- Vue ref write, not a React prop mutation
					media.value = new Map([...media.value, ...assets.mediaUrls]);
				}
				slides.value = rewrite(slides.value);
				// oxlint-disable-next-line react/immutability -- Vue ref write, not a React prop mutation
				templates.value = { ...templates.value, ...assets.templates };
			} finally {
				installing.value = false;
			}
		},
		/** What a save waits for: `undefined` when nothing is missing. Rejects if the load fails. */
		whenLoaded(): Promise<void> | undefined {
			return !controller || controller.getSnapshot().complete
				? undefined
				: controller.whenComplete(() => undefined);
		},
	};
}
