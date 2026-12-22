// An edit can take blocks out and put them in again in the same change: a table command builds its
// table anew, sorting and dragging place whole paragraphs somewhere else. To the step maps all of
// that text was deleted. Here the edges of ranges in it are found again by the paragraphs' ids. An
// edge in a paragraph that did not come back goes to the text beside it, as after any deletion: a
// start to the next paragraph that is left, an end to the one before.
import type { Node } from 'prosemirror-model';
import { Mapping, type StepMap } from 'prosemirror-transform';
import type { PlacedAnchor } from './anchor-mapping';

interface Textblock {
	id: unknown;
	pos: number;
	node: Node;
}

function textblocks(doc: Node): Textblock[] {
	const found: Textblock[] = [];
	doc.descendants((node, pos) => {
		if (!node.isTextblock) return true;
		found.push({ id: node.attrs.id, pos, node });
		return false;
	});
	return found;
}

/** The index of the textblock that holds `pos`. */
function holder(blocks: readonly Textblock[], pos: number): number {
	let low = 0;
	let high = blocks.length;
	while (low < high) {
		const middle = (low + high) >> 1;
		if (blocks[middle]!.pos < pos) low = middle + 1;
		else high = middle;
	}
	return low - 1;
}

/**
 * Where the ranges of `anchors` go that have an edge in a paragraph which the edit `maps` took out,
 * when it put any such paragraph in again: by name, or null for a range none of whose text is left.
 * The ranges not named follow the maps. `assoc` is the side of an insertion an edge keeps to.
 */
export function rangesInReplacedBlocks(
	anchors: readonly PlacedAnchor[],
	maps: readonly StepMap[],
	before: Node,
	after: Node,
	assoc: (anchor: PlacedAnchor) => number,
): Map<string, PlacedAnchor[] | null> {
	const found = new Map<string, PlacedAnchor[] | null>();
	const mapping = new Mapping([...maps]);
	const deleted = (pos: number) => mapping.mapResult(pos).deletedAcross;
	if (!anchors.some(({ pos }) => deleted(pos))) return found;
	const old = textblocks(before);
	const now = new Map<unknown, Textblock | null>();
	for (const block of textblocks(after)) now.set(block.id, now.has(block.id) ? null : block);
	const took = old.map(({ pos }) => mapping.mapResult(pos, 1).deletedAfter);
	const places = old.map(({ id, pos, node }, index) => {
		if (!took[index]) return mapping.map(pos, 1);
		const back = id ? now.get(id) : undefined;
		return back?.node.content.size === node.content.size &&
			back.node.textContent === node.textContent
			? back.pos
			: undefined;
	});
	if (!places.some((place, index) => took[index] && place !== undefined)) return found;
	const inTaken = ({ pos }: PlacedAnchor) => deleted(pos) && took[holder(old, pos)] === true;
	const place = (anchor: PlacedAnchor): { index: number; pos: number } | undefined => {
		let index = holder(old, anchor.pos);
		if (!inTaken(anchor)) return { index, pos: mapping.map(anchor.pos, assoc(anchor)) };
		const own = places[index];
		if (own !== undefined) return { index, pos: own + anchor.pos - old[index]!.pos };
		const step = anchor.edge === 'start' ? 1 : -1;
		for (index += step; old[index]; index += step) {
			const beside = places[index];
			if (beside !== undefined)
				return { index, pos: beside + 1 + (step > 0 ? 0 : old[index]!.node.content.size) };
		}
		return undefined;
	};
	const ranges = new Map<string, { start?: PlacedAnchor; end?: PlacedAnchor }>();
	for (const anchor of anchors) {
		const range = ranges.get(anchor.name) ?? {};
		range[anchor.edge] ??= anchor;
		ranges.set(anchor.name, range);
	}
	for (const [name, { start, end }] of ranges) {
		if (!(start && inTaken(start)) && !(end && inTaken(end))) continue;
		const from = start && place(start);
		const to = end && place(end);
		const emptied = start && end && start.pos < end.pos && from?.pos === to?.pos;
		if ((start && !from) || (end && !to) || (from && to && from.index > to.index) || emptied) {
			found.set(name, null);
			continue;
		}
		// Sorting can put the paragraph with the end before the one with the start.
		const turned = from && to && from.pos > to.pos;
		found.set(name, [
			...(start && from ? [{ ...start, pos: turned ? to.pos : from.pos }] : []),
			...(end && to ? [{ ...end, pos: turned ? from.pos : to.pos }] : []),
		]);
	}
	return found;
}
