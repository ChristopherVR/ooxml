import {
	buildSaveSlides,
	createRoomLayoutArtwork,
	isTemplateElement,
	partitionTemplateElements,
} from 'ooxml-ui/pptx';
import type { TemplateElementMap } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';

import type { EditorState } from './editor-state.svelte';

/**
 * The slides of {@link EditorState} as a shared session has them.
 *
 * This binding sends a slide's inherited shapes along with its own; the others leave them out. A
 * slide that came without them keeps those of its layout here, read from this page's file, and is
 * sent back without them: the page it came from would otherwise draw them twice.
 */
export class EditorRoomSlides {
	readonly #state: EditorState;
	/** The slides that came without inherited shapes. */
	readonly #bare = new Set<string>();
	readonly #artwork: ReturnType<typeof createRoomLayoutArtwork>;

	constructor(state: EditorState) {
		this.#state = state;
		this.#artwork = createRoomLayoutArtwork({
			getHandler: () => state.getHandler(),
			getSlides: () => this.current,
			getTemplateElements: () => this.#deck.templateElementsBySlideId,
			updateTemplateElements: (update) => this.#keep(update(this.#deck.templateElementsBySlideId)),
		});
	}

	/** Another file was opened: its slides are its own, whatever they are called. */
	reset(): void {
		this.#bare.clear();
	}

	/** The deck itself, not what a Design gallery hover preview shows. */
	get #deck(): Pick<EditorState, 'slides' | 'templateElementsBySlideId'> {
		const { heldDeck } = this.#state;
		return this.#state.deckStyleHeld && heldDeck ? heldDeck : this.#state;
	}

	#keep(templateElementsBySlideId: TemplateElementMap): void {
		const { heldDeck } = this.#state;
		if (heldDeck) {
			heldDeck.adopt({ templateElementsBySlideId });
		} else {
			this.#state.templateElementsBySlideId = templateElementsBySlideId;
		}
	}

	/** The slides as the room gets them. */
	get current(): PptxSlide[] {
		const { slides, templateElementsBySlideId } = this.#deck;
		const sent = Object.entries(templateElementsBySlideId).filter(([id]) => !this.#bare.has(id));
		return buildSaveSlides(slides, Object.fromEntries(sent));
	}

	/**
	 * Replace the working slides with a remote (collaboration) snapshot without
	 * recording an undo step or touching the dirty flag: the granular reconcile
	 * already merged the peer's change, and treating an incoming remote edit as
	 * a local mutation would both pollute the undo stack and re-broadcast it.
	 *
	 * Selection is preserved when the selected element still exists so a remote
	 * edit does not yank the local user's selection out from under them. Local
	 * undo history is intentionally kept (see the collaboration module JSDoc):
	 * shared defines no collaborative-undo semantics, so, matching React/Vue,
	 * local undo may fight a concurrent remote edit.
	 */
	apply(slides: PptxSlide[]): void {
		const state = this.#state;
		this.#artwork.roomChanging(this.#deck.slides);
		const partition = partitionTemplateElements(slides);
		this.#bare.clear();
		for (const { id, elements } of slides) {
			if (!elements.some(isTemplateElement)) {
				this.#bare.add(id);
			}
		}
		const templateElementsBySlideId = {
			...this.#deck.templateElementsBySlideId,
			...partition.templateElementsBySlideId,
		};
		if (state.heldDeck) {
			state.heldDeck.adopt({ slides: partition.slides, templateElementsBySlideId });
		} else {
			state.slides = partition.slides;
			state.templateElementsBySlideId = templateElementsBySlideId;
		}
		state.selection.prune((id) => state.activeElements.some((element) => element.id === id));
		this.#artwork.roomChanged();
	}
}
