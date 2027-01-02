/**
 * What the Find and Replace bar shows besides the counter, for every binding: which replace
 * buttons work, what Replace All does now, and the line that says that the search is not complete.
 *
 * DOM-free and framework-free.
 */
import { findReplacementAvailability } from './find-replace';
import type { FindResult } from './find-replace';
import type { FindReplaceSession } from './find-replace-session';

/** How far the search has come, and whether Replace All waits or did not run: from the session. */
export type FindReplaceProgress = Pick<FindReplaceSession, 'partial' | 'replaceAllWaiting'> &
	Partial<Pick<FindReplaceSession, 'replaceAllMissed'>>;

export interface FindReplaceBarView {
	/** Replace works. */
	readonly replaceCurrent: boolean;
	/** The Replace All button works: it replaces, asks for it, or takes the request back. */
	readonly replaceAll: boolean;
	/** Replace All waits for the rest of the deck, and its button takes the request back. */
	readonly waiting: boolean;
	/** The button's text and accessible name (translation keys). */
	readonly replaceAllKey: string;
	readonly replaceAllLabelKey: string;
	/** Some text cannot be replaced here (linked or shared chart text). */
	readonly hasReadOnly: boolean;
	/** The translation key of the line for a `role="status"` element, or null. */
	readonly noteKey: string | null;
}

/**
 * While slides are still arriving Replace All can be asked for even without a match so far; after
 * a failed load it cannot, since it would reach only the slides that came.
 */
export function findReplaceBarView(
	matches: readonly Pick<FindResult, 'readOnly'>[],
	index: number,
	progress?: FindReplaceProgress | undefined,
): FindReplaceBarView {
	const partial = progress?.partial;
	const waiting = progress?.replaceAllWaiting === true;
	const { current, all, hasReadOnly } = findReplacementAvailability(matches, index);
	return {
		replaceCurrent: current,
		replaceAll: waiting || (partial ? !partial.missing && !hasReadOnly : all),
		waiting,
		replaceAllKey: waiting ? 'pptx.findReplace.cancelReplaceAll' : 'pptx.findReplace.replaceAll',
		replaceAllLabelKey: waiting
			? 'pptx.findReplace.cancelReplaceAll'
			: 'pptx.findReplace.replaceAllMatches',
		hasReadOnly,
		noteKey: waiting
			? 'pptx.findReplace.replaceAllWaiting'
			: progress?.replaceAllMissed
				? 'pptx.findReplace.replaceAllMissed'
				: partial
					? partial.missing
						? 'pptx.findReplace.slidesMissing'
						: 'pptx.findReplace.slidesLoading'
					: null,
	};
}
