/**
 * The document order of a shape tree's or a group's children.
 *
 * `CT_GroupShape` is a painter's-algorithm sequence, but fast-xml-parser buckets siblings BY TAG,
 * so the parsed object cannot say whether a `p:grpSp` came before or after its `p:sp` siblings. The
 * loader therefore scans the markup (`PptxHandlerRuntimeSpTreeParsing.extractSpTreeChildOrder`),
 * and hands each group the markup from its own start tag on.
 *
 * A group is found by its place in its parent, never by its `p:cNvPr/@id`: groups of one slide can
 * share an id (copied by a tool, or the two branches of an `mc:AlternateContent`), and the order of
 * another group with that id names children this one does not have and misses those it has.
 */

/** A child found in the markup. */
export interface ScannedChild {
	tag: string;
	/** Where its start tag begins. */
	start: number;
	/** Whether it stands in an `mc:AlternateContent`, whose children the parsed object holds last. */
	alternate?: boolean;
}

/** A child as the parsed object addresses it: its tag, and its index among those with that tag. */
export interface ShapeTreeChild {
	tag: string;
	indexInType: number;
	/** Where its markup begins; unknown for a child that only the parsed object has. */
	start?: number;
}

/**
 * The scanned children in document order, then those of `parsed` that the scan did not find. The
 * scan is no full XML reader (a comment can mislead it), and a child must never be lost to that.
 */
export function completeChildOrder(
	scanned: readonly ScannedChild[],
	parsed: readonly ShapeTreeChild[],
): ShapeTreeChild[] {
	// `unwrapAlternateContent` puts the children of a branch behind all others with their tag.
	const next = new Map<string, number>();
	const count = (key: string) => {
		const index = next.get(key) ?? 0;
		next.set(key, index + 1);
		return index;
	};
	const plain = scanned.map(({ tag, alternate }) => (alternate ? 0 : count(tag)));
	const order = scanned.map(({ tag, start, alternate }, at): ShapeTreeChild => ({
		tag,
		indexInType: alternate ? count(tag) : plain[at]!,
		start,
	}));
	const known = new Set(order.map(({ tag, indexInType }) => `${tag} ${indexInType}`));
	return [
		...order,
		...parsed.filter(({ tag, indexInType }) => !known.has(`${tag} ${indexInType}`)),
	];
}

/** The markup from a child's start tag on, when both are known. */
export const childMarkup = (
	markup: string | undefined,
	{ start }: Pick<ShapeTreeChild, 'start'>,
): string | undefined => (start === undefined ? undefined : markup?.slice(start));
