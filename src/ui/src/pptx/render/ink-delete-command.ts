/**
 * Hide Ink's menu: Delete All Ink on This Slide / in This Presentation. Pure functions over the
 * deck; a binding passes {@link inkToDelete} to `buildReviewRibbon`, which adds the menu, and calls
 * {@link runInkDeleteCommand} from its `command-request` handler.
 *
 * Only the ink of slides is deleted, never that of a layout or master, and there is no question
 * first: one Undo brings all of it back.
 *
 * @module render/ink-delete-command
 */
import type { PptxElement, PptxSlide } from 'ooxml-core/pptx';
import { deleteSlideInk, hasDeletableInk } from 'ooxml-core/pptx/editor/ink/delete-ink';

import type { ResolvedCustomization } from './customization';
import type { ReviewCommentsHost } from './review-comment-commands';
import type { InkDeleteCommandId, ReviewRibbonState } from './ribbon-review-commands';

export function isInkDeleteCommand(id: string): id is InkDeleteCommandId {
	return id === 'review.ink.deleteSlide' || id === 'review.ink.deleteAll';
}

/** An edit replaces a slide's element list, so each list is searched once. */
const known = new WeakMap<readonly PptxElement[], boolean>();

function hasInk({ elements }: Pick<PptxSlide, 'elements'>): boolean {
	let found = known.get(elements);
	if (found === undefined) {
		found = hasDeletableInk(elements);
		known.set(elements, found);
	}
	return found;
}

/** For `ReviewRibbonState.ink`; `customization` leaves the rows out that the host hid. */
export function inkToDelete(
	slides: readonly Pick<PptxSlide, 'elements'>[],
	currentSlide: number,
	customization?: Pick<ResolvedCustomization, 'hiddenRibbonControls'>,
): NonNullable<ReviewRibbonState['ink']> {
	const slide = slides[currentSlide];
	return {
		onSlide: !!slide && hasInk(slide),
		inDeck: slides.some(hasInk),
		...(customization ? { hidden: customization.hiddenRibbonControls } : {}),
	};
}

/**
 * Deletes the ink of the current slide or of every slide as one history entry. The caller checks
 * that the deck can be edited. Returns whether there was any.
 */
export function runInkDeleteCommand(
	id: InkDeleteCommandId,
	host: Pick<ReviewCommentsHost, 'currentSlide' | 'deck'>,
): boolean {
	const { deck } = host;
	if (!deck) return false;
	const current = host.currentSlide();
	let changed = false;
	const slides = deck.slides().map((slide, index) => {
		const elements =
			id === 'review.ink.deleteAll' || index === current
				? deleteSlideInk(slide.elements)
				: undefined;
		if (!elements) return slide;
		changed = true;
		return { ...slide, elements };
	});
	if (changed) deck.commit(slides);
	return changed;
}
