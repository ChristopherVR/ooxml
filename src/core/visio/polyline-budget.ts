/** The most characters of one vertex: two numbers with all their digits, a sign and an exponent. */
const VERTEX_TEXT = 48;

/** What the long polylines of a drawing may take together. Those past it are left out and counted. */
export interface PolylineBudget {
	/** Counts the text of one before it is looked at; false once the drawing has read too much. */
	read: (characters: number) => boolean;
	/** Takes the vertices of one; false where the drawing has no room for them. */
	admit: (vertices: number) => boolean;
	/** Counts one that is left out. */
	omit: () => void;
}

/**
 * The budget for a drawing of `limit` vertices. As much text again may be read of polylines that then
 * do not fit, so that a short one after them still shows.
 */
export function polylineBudget(
	limit: number,
	charge: (vertices: number) => void,
): PolylineBudget & { omitted: () => number } {
	let vertices = 0,
		characters = 0,
		omitted = 0;
	return {
		read: (count) => {
			if (characters + count > 2 * limit * VERTEX_TEXT) return false;
			characters += count;
			return true;
		},
		admit: (count) => {
			if (vertices + count > limit) return false;
			vertices += count;
			charge(count);
			return true;
		},
		omit: () => void omitted++,
		omitted: () => omitted,
	};
}
