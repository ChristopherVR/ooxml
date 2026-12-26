/**
 * The checkers of the viewers on the page that mark text while it is typed, so that Review >
 * Spelling passes over the same words.
 *
 * @module render/inline-proofing-owners
 */
import type { ProofingChecker } from 'ooxml-core/proofing';

export interface InlineCheckerOwner {
	readonly root: Node;
	/** The checker of the open presentation; none while the host or the reader wants no checks. */
	checker(): ProofingChecker | undefined;
}

export const inlineCheckers = new Set<InlineCheckerOwner>();

/** The checker of the viewer `origin` is a part of. */
export function inlineCheckerOf(origin: Node): ProofingChecker | undefined {
	// From the inside out: the first part of the page that holds a viewer's canvas is that viewer.
	let part: Node | null | undefined = origin;
	while (part) {
		for (const owner of inlineCheckers) if (part.contains(owner.root)) return owner.checker();
		part = part.parentNode ?? (part as Partial<ShadowRoot>).host;
	}
	return undefined;
}
