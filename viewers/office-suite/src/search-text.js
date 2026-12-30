/** Literal Unicode matching keeps offsets in the original, case-preserving text. */
export function literalSearch(term) {
	return new RegExp(term.replace(/[.*+?^${}()|[\]\\]/gu, '\\$&'), 'iu');
}
