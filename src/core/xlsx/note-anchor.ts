import { MAX_COL, MAX_ROW } from './address';

/** The offsets of a note's box from its cell, as `Comment.noteBox` keeps them. */
export function validNoteAnchor(value: unknown): value is number[] {
	return (
		Array.isArray(value) &&
		value.length === 8 &&
		value.every(
			(n, index) => Number.isInteger(n) && Math.abs(n) <= (index % 4 === 0 ? MAX_COL : MAX_ROW),
		)
	);
}
