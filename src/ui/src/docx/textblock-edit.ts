import type { Node } from 'prosemirror-model';
import { Mapping, StepMap } from 'prosemirror-transform';

/**
 * A document change that stayed inside one textblock: everything outside the block's content,
 * the block's own type and attributes and every ancestor's included, is unchanged.
 */
export interface TextblockEdit {
	/** The textblock's position, the same in both documents. */
	readonly pos: number;
	readonly before: Node;
	readonly after: Node;
	/** Maps positions of the earlier document onto the later one. */
	readonly map: Mapping;
}

/**
 * The one textblock `after` changed relative to `before`, or `null` when the change reached
 * anything else (another block, a block's attributes, the document's attributes) or nothing
 * changed. Comparing the documents instead of the steps covers typing, undo, paste and remote
 * changes alike; unchanged nodes are shared, so this costs one pointer comparison per sibling.
 */
export function textblockEdit(before: Node, after: Node): TextblockEdit | null {
	if (before === after || before.type !== after.type || before.attrs !== after.attrs) return null;
	const start = before.content.findDiffStart(after.content);
	const end = before.content.findDiffEnd(after.content);
	if (start === null || !end) return null;
	let endA = end.a;
	let endB = end.b;
	// Repeated characters make the two scans overlap; move both ends past the start.
	const overlap = start - Math.min(endA, endB);
	if (overlap > 0) {
		endA += overlap;
		endB += overlap;
	}
	const $a = before.resolve(start);
	const $b = after.resolve(start);
	const block = $a.parent;
	const next = $b.parent;
	if (
		!block.isTextblock ||
		$a.depth !== $b.depth ||
		$a.start() !== $b.start() ||
		endA > $a.end() ||
		endB > $b.end() ||
		!block.sameMarkup(next)
	)
		return null;
	return {
		pos: $a.before(),
		before: block,
		after: next,
		map: new Mapping([new StepMap([start, endA - start, endB - start])]),
	};
}
