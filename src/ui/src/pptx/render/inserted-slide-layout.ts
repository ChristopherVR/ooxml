/**
 * New Slide from a layout, for every binding: the binding inserts a draft slide (one undo step),
 * then the core re-maps it onto the layout asynchronously (`PptxHandler.applyLayoutToSlide`) and
 * the binding fetches the layout's artwork. By the time both arrive the user (or an automation
 * call) may have edited the new slide; putting the re-mapped draft in its place then would throw
 * that edit away.
 *
 * @module render/inserted-slide-layout
 */

/**
 * What a binding does once a new slide's layout arrives:
 * - `replace`: the draft is still in place, untouched: the re-mapped slide takes its place, and
 *   the layout's artwork goes with it, completing the insertion's step (no step of its own);
 * - `artwork`: the slide was edited meanwhile (the same id, another object): the edit stays, and
 *   only the layout's artwork is taken;
 * - `none`: the slide is gone or has moved to a different layout.
 */
export type InsertedLayoutCompletion = 'replace' | 'artwork' | 'none';

/**
 * The completion for a new slide whose draft `placed` was put at an index that now holds
 * `current`. Compares by identity: every edit replaces the slide object.
 */
export function insertedLayoutCompletion(
	current: { readonly id: string } | undefined,
	placed: { readonly id: string },
): InsertedLayoutCompletion {
	if (current === placed) {
		return 'replace';
	}
	return current?.id === placed.id ? 'artwork' : 'none';
}

// Finding the new slide by id. While the layout loads, a collaborator's change
// rebuilds every slide object and can move the new slide to another index, so neither the index
// captured at insertion nor the object's identity says where it is now.

/** The fields the helpers below read from a slide. */
export interface InsertedSlideLike {
	readonly id: string;
	readonly slideNumber?: number;
	readonly layoutPath?: string;
}

/** Where a new slide is now, and what completing its layout does there. */
export interface InsertedSlideLocation {
	/** The index of the slide with the draft's id, or -1 when it is gone. */
	readonly index: number;
	readonly completion: InsertedLayoutCompletion;
}

/** Fields that change without the user editing the slide: a renumber, the dirty mark. */
const DRAFT_VOLATILE_KEYS: ReadonlySet<string> = new Set(['slideNumber', 'isDirty']);

function sameValue(a: unknown, b: unknown): boolean {
	if (a === b) {
		return true;
	}
	if (typeof a !== 'object' || typeof b !== 'object' || a === null || b === null) {
		return false;
	}
	if (Array.isArray(a) !== Array.isArray(b)) {
		return false;
	}
	const left = a as Record<string, unknown>;
	const right = b as Record<string, unknown>;
	for (const key of new Set([...Object.keys(left), ...Object.keys(right)])) {
		if (!sameValue(left[key], right[key])) {
			return false;
		}
	}
	return true;
}

/**
 * Whether `current` is still the draft `placed`, field for field, as a peer reads it back from
 * the shared document (the same values in new objects). Both sides' keys are compared, so a field
 * a peer added counts as an edit; an absent field and an `undefined` one are the same.
 */
function isUntouchedDraft(current: InsertedSlideLike, placed: InsertedSlideLike): boolean {
	const left = current as unknown as Record<string, unknown>;
	const right = placed as unknown as Record<string, unknown>;
	for (const key of new Set([...Object.keys(left), ...Object.keys(right)])) {
		if (!DRAFT_VOLATILE_KEYS.has(key) && !sameValue(left[key], right[key])) {
			return false;
		}
	}
	return true;
}

/**
 * Locate the new slide `placed` in `slides` by its id and say what its layout does there:
 * `replace` while it is still the draft (the same object, or the same content read back from the
 * shared document), `artwork` once it was edited, `none` once it is gone.
 */
export function locateInsertedSlide<T extends InsertedSlideLike>(
	slides: readonly T[],
	placed: T,
): InsertedSlideLocation {
	const index = slides.findIndex((slide) => slide.id === placed.id);
	const current = slides[index];
	if (!current) {
		return { index: -1, completion: 'none' };
	}
	if (current.layoutPath !== placed.layoutPath) {
		return { index, completion: 'none' };
	}
	const untouched =
		insertedLayoutCompletion(current, placed) === 'replace' || isUntouchedDraft(current, placed);
	return { index, completion: untouched ? 'replace' : 'artwork' };
}

/**
 * Complete a new slide's layout: the slides with `updated` (the draft re-mapped onto its layout)
 * in place of the draft, wherever the draft is now, with the slide number it has now. The same
 * array comes back unless the completion is `replace`.
 */
export function placeInsertedLayout<T extends InsertedSlideLike>(
	slides: T[],
	placed: T,
	updated: T,
): { readonly slides: T[]; readonly completion: InsertedLayoutCompletion } {
	const { index, completion } = locateInsertedSlide(slides, placed);
	if (completion !== 'replace') {
		return { slides, completion };
	}
	const next = slides.slice();
	const { slideNumber } = slides[index]!;
	next[index] = slideNumber === undefined ? updated : { ...updated, slideNumber };
	return { slides: next, completion };
}
