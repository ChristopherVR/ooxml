// Yjs has no move. Left to itself the body binding writes a dragged paragraph as typing: it turns
// each paragraph it finds in another's place into that one, letter by letter. What a co-author types
// or drags meanwhile then ends up in the wrong paragraph, or with letters of both. Here a block that
// moved is taken out and put in anew first, so that every other block stays what it was.
import type { Node, Slice } from 'prosemirror-model';
import type { Transaction } from 'prosemirror-state';
import * as Y from 'yjs';
import { MOVED_BLOCKS_META } from './shared-document';

/** The binding's record of the node that each element of the room shows. */
type Mapping = Pick<Map<object, Node | Node[]>, 'get' | 'delete'>;

/** The most of `values`, as indexes, that already go up. */
function longestRise(values: readonly number[]): Set<number> {
	const ends: number[] = [];
	const before: number[] = [];
	values.forEach((value, index) => {
		let low = 0;
		let high = ends.length;
		while (low < high) {
			const middle = (low + high) >> 1;
			if (values[ends[middle]!]! < value) low = middle + 1;
			else high = middle;
		}
		before[index] = ends[low - 1] ?? -1;
		ends[low] = index;
	});
	const kept = new Set<number>();
	for (let index = ends.at(-1) ?? -1; index >= 0; index = before[index]!) kept.add(index);
	return kept;
}

/**
 * Adds the ids of the blocks that `tr` put in: of two that changed places, the one dragged. A block
 * at an open end of a step only joins what is beside it.
 */
export function addPlacedBlocks(tr: Transaction, placed: Set<unknown>): void {
	const moved = tr.getMeta(MOVED_BLOCKS_META) as readonly unknown[] | undefined;
	if (moved) {
		for (const id of moved) placed.add(id);
		return;
	}
	for (const step of tr.steps) {
		const { slice } = step as { slice?: Slice };
		slice?.content.forEach((block, _offset, index) => {
			if (index === 0 && slice.openStart) return;
			if (index === slice.content.childCount - 1 && slice.openEnd) return;
			if (block.isBlock && block.attrs.id) placed.add(block.attrs.id);
		});
	}
}

/** The place of each id in `ids`; undefined when one is missing or there twice. */
function placesOf(ids: readonly unknown[]): Map<unknown, number> | undefined {
	const places = new Map(ids.map((id, index) => [id, index]));
	return places.size === ids.length && ids.every((id) => typeof id === 'string' && id)
		? places
		: undefined;
}

/**
 * Before the binding writes `doc` to `fragment`: gives each top-level block that moved a new, empty
 * element in its new place, for the binding to fill in the same transaction. Blocks added or taken
 * out in the same edit are too, so that the binding finds each block of `doc` in its own place.
 * `placed` holds the ids of the blocks the edit put in (`addPlacedBlocks`). Returns how many moved.
 */
export function renewMovedBlocks(
	fragment: Y.XmlFragment,
	doc: Node,
	mapping: Mapping,
	placed: ReadonlySet<unknown>,
): number {
	const old = fragment.toArray();
	const now = doc.children;
	const least = Math.min(old.length, now.length);
	const same = (from: number, to: number) => mapping.get(old[from]!) === now[to];
	let left = 0;
	while (left < least && same(left, left)) left++;
	let right = 0;
	while (right < least - left && same(old.length - 1 - right, now.length - 1 - right)) right++;
	const were = old.slice(left, old.length - right);
	const are = now.slice(left, now.length - right);
	if (were.length < 2 || are.length < 2) return 0;
	const places = placesOf(
		were.map((block) => (block instanceof Y.XmlElement ? block.getAttribute('id') : undefined)),
	);
	if (!places || !placesOf(are.map((block) => block.attrs.id))) return 0;
	const common = are.filter((block) => places.has(block.attrs.id));
	const placeOf = (block: Node) => places.get(block.attrs.id)!;
	const kept = longestRise(common.map(placeOf));
	let moved = common.filter((_block, index) => !kept.has(index));
	const dragged = common.filter((block) => placed.has(block.attrs.id));
	const others = common.filter((block) => !placed.has(block.attrs.id)).map(placeOf);
	if (dragged.length === moved.length && longestRise(others).size === others.length)
		moved = dragged;
	if (!moved.length) return 0;
	const renewed = new Set(moved);
	const stay = new Set(common.filter((block) => !renewed.has(block)).map(placeOf));
	for (let place = were.length - 1; place >= 0; place--) {
		if (stay.has(place)) continue;
		mapping.delete(were[place]!);
		fragment.delete(left + place, 1);
	}
	are.forEach((block, index) => {
		if (!places.has(block.attrs.id) || renewed.has(block))
			fragment.insert(left + index, [new Y.XmlElement(block.type.name)]);
	});
	return moved.length;
}
