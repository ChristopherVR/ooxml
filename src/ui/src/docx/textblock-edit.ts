import type { Node } from 'prosemirror-model';
import { Mapping, StepMap } from 'prosemirror-transform';

/**
 * Where an edit changed the document, found by comparing the documents instead of the steps, so
 * typing, undo, paste and remote changes are handled alike. Unchanged nodes are shared, so both
 * cost one pointer comparison per unchanged sibling.
 *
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

/**
 * A document change confined to a run of top-level blocks: blocks `fromIndex` to
 * `toIndexBefore` (exclusive) of the earlier document became blocks `fromIndex` to
 * `toIndexAfter` of the later one, and every block outside them is unchanged.
 */
export interface BlockRangeEdit {
	/** Where the first changed block starts, the same in both documents. */
	readonly from: number;
	/** Where the changed blocks end in the earlier document. */
	readonly toBefore: number;
	/** Where the changed blocks end in the later document. */
	readonly toAfter: number;
	readonly fromIndex: number;
	readonly toIndexBefore: number;
	readonly toIndexAfter: number;
	/** Maps positions of the earlier document onto the later one, the changed blocks replaced. */
	readonly map: Mapping;
}

/** The top-level block holding content position `pos` and where it starts (the end: past them all). */
function blockAt(doc: Node, pos: number): { index: number; offset: number } {
	let offset = 0;
	for (let index = 0; index < doc.childCount; index++) {
		const end = offset + doc.child(index).nodeSize;
		if (pos < end) return { index, offset };
		offset = end;
	}
	return { index: doc.childCount, offset };
}

/**
 * The top-level blocks `after` replaced relative to `before`: a paragraph split or join, a paste
 * of a few paragraphs, a deleted table, or any of their undos. `null` when nothing changed, the
 * document's own attributes changed, or more than `maxBlocks` blocks changed on either side.
 */
export function blockRangeEdit(
	before: Node,
	after: Node,
	maxBlocks = Infinity,
): BlockRangeEdit | null {
	if (before === after || before.type !== after.type || before.attrs !== after.attrs) return null;
	const start = before.content.findDiffStart(after.content);
	const end = before.content.findDiffEnd(after.content);
	if (start === null || !end) return null;
	// Repeated content makes the two scans overlap; move both ends past the start.
	const overlap = start - Math.min(end.a, end.b);
	const endA = end.a + Math.max(0, overlap);
	const endB = end.b + Math.max(0, overlap);
	const first = blockAt(before, start);
	// A block the change reaches into is replaced whole; one it only borders is kept.
	const last = (doc: Node, pos: number) => {
		const { index, offset } = blockAt(doc, pos);
		return offset === pos
			? { index, end: pos }
			: { index: index + 1, end: offset + doc.child(index).nodeSize };
	};
	const lastBefore = last(before, endA);
	const lastAfter = last(after, endB);
	if (
		lastBefore.index < first.index ||
		lastAfter.index < first.index ||
		lastBefore.index - first.index > maxBlocks ||
		lastAfter.index - first.index > maxBlocks ||
		before.content.size - lastBefore.end !== after.content.size - lastAfter.end
	)
		return null;
	const from = first.offset;
	return {
		from,
		toBefore: lastBefore.end,
		toAfter: lastAfter.end,
		fromIndex: first.index,
		toIndexBefore: lastBefore.index,
		toIndexAfter: lastAfter.index,
		map: new Mapping([new StepMap([from, lastBefore.end - from, lastAfter.end - from])]),
	};
}

/**
 * How many top-level blocks an edit may replace for a plugin to redraw only them; past it, one
 * sorted pass over the whole document is as quick as patching the previous decorations.
 */
export function incrementalBlockLimit(doc: Node): number {
	return Math.max(32, doc.childCount >> 2);
}
