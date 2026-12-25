// What a page, master or shape of one saved drawing is called in another one that came from it. A
// merge gives numbers again when two people added something under the same one, so a number alone
// does not say which shape is meant.

/**
 * The names in a later drawing of everything an earlier one has: `p/<page>`, `p/<page>/<shape>`,
 * `m/<master>` and `m/<master>/<shape>`, each with the numbers of its own file. What the later one
 * no longer has is missing. No link at all means that nothing got another number or went away.
 */
export type DrawingLink = ReadonlyMap<string, string>;

export const pageRef = (pageId: string): string => `p/${pageId}`;
export const shapeRef = (pageId: string, shapeId: string): string => `p/${pageId}/${shapeId}`;

/** What `ref` is called now, or undefined when it is gone. */
export const follow = (link: DrawingLink | undefined, ref: string): string | undefined =>
	link ? link.get(ref) : ref;

/**
 * Two steps in one: from the first drawing over the second to the third. Two links always give one,
 * also when every number is the same again: only the first drawing tells what the first step dropped.
 */
export function joinLinks(
	first: DrawingLink | undefined,
	second: DrawingLink | undefined,
): DrawingLink | undefined {
	if (!first || !second) return first ?? second;
	const out = new Map<string, string>();
	for (const [from, to] of first) {
		const now = second.get(to);
		if (now !== undefined) out.set(from, now);
	}
	return out;
}

/** `link`, or none when all `count` things are there under the numbers they had. */
export const tidyLink = (link: Map<string, string>, count: number): DrawingLink | undefined =>
	link.size === count && [...link].every(([from, to]) => from === to) ? undefined : link;
