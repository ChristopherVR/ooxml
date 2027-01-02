/**
 * Searching a deck that is still arriving, for the Find and Replace session
 * (`find-replace-session.ts`): which part a search covered, and how the slides that arrive later
 * join its matches without searching the others again.
 *
 * DOM-free and framework-free.
 */
import type { PptxSlide } from 'ooxml-core/pptx';

import { isMissingSlide, isPendingSlide } from './controller/progressive-deck-controller';
import { findInSlides } from './find-replace';
import type { FindResult } from './find-replace';
import type { FindReplaceSession } from './find-replace-session';

/** A search of a deck of which some slides have not been parsed. */
export interface FindReplacePartialSearch {
	/** The slides as they were searched. */
	readonly slides: readonly PptxSlide[];
	/** How many of them had not arrived. */
	readonly waiting: number;
	/** The load failed: those slides never come. */
	readonly missing: boolean;
}

export function search(slides: readonly PptxSlide[], session: FindReplaceSession): FindResult[] {
	return session.query ? findInSlides(slides, session.query, session.options) : [];
}

const countWaiting = (slides: readonly PptxSlide[]): number =>
	slides.reduce((count, slide) => (isPendingSlide(slide) ? count + 1 : count), 0);

/** What a search of `slides` leaves out, or null when it covers the deck (or there is no query). */
function partialSearch(
	slides: readonly PptxSlide[],
	query: string,
): FindReplacePartialSearch | null {
	const waiting = query ? countWaiting(slides) : 0;
	return waiting === 0 ? null : { slides, waiting, missing: slides.some(isMissingSlide) };
}

/** Whether slides have arrived since that search, or it is now known that the rest never comes. */
export function hasArrivals(
	partial: FindReplacePartialSearch,
	slides: readonly PptxSlide[],
): boolean {
	return (
		slides !== partial.slides &&
		(countWaiting(slides) < partial.waiting || slides.some(isMissingSlide) !== partial.missing)
	);
}

/** `slides` searched whole. */
export const searched = (session: FindReplaceSession, slides: readonly PptxSlide[]) => ({
	matches: search(slides, session),
	partial: partialSearch(slides, session.query),
});

/**
 * The matches with the slides that have arrived since the last search. Only those, and slides
 * edited meanwhile, are searched. The current match stays the one it was; when its slide was
 * edited, the same place on that slide is the nearest there is.
 */
export function takeArrivals(
	session: FindReplaceSession,
	before: readonly PptxSlide[],
	slides: readonly PptxSlide[],
): FindReplaceSession {
	const known = new Map<PptxSlide, FindResult[]>();
	for (const slide of before) {
		if (!isPendingSlide(slide)) known.set(slide, []);
	}
	for (const match of session.matches) {
		known.get(before[match.slideIndex]!)?.push(match);
	}
	const matches = findInSlides(slides, session.query, session.options, known);
	const at = session.matches[session.current];
	let current = -1;
	if (at) {
		const slide = before[at.slideIndex]!;
		const place = known.get(slide)?.indexOf(at) ?? 0;
		const index = slides.findIndex(({ id }) => id === slide.id);
		const first = matches.findIndex((match) => match.slideIndex >= index);
		const count = matches.filter((match) => match.slideIndex === index).length;
		current =
			index < 0 || first < 0
				? Math.min(session.current, matches.length - 1)
				: first + Math.max(0, Math.min(place, count - 1));
	}
	return { ...session, matches, current, partial: partialSearch(slides, session.query) };
}
