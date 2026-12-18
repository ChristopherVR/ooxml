// Fractional positions keep a list's order in plain JSON entries: a peer that moves or inserts
// one item rewrites only that item, and two peers inserting at the same place tie-break by key.

/** Indexes of a longest increasing run of `ranks` (undefined ones are never in it). */
function increasing(ranks: readonly (number | undefined)[]): Set<number> {
	const tails: number[] = [];
	const before: number[] = [];
	for (const [i, rank] of ranks.entries()) {
		if (rank === undefined) continue;
		let lo = 0;
		let hi = tails.length;
		while (lo < hi) {
			const mid = (lo + hi) >> 1;
			if (ranks[tails[mid]!]! < rank) lo = mid + 1;
			else hi = mid;
		}
		before[i] = lo > 0 ? tails[lo - 1]! : -1;
		tails[lo] = i;
	}
	const run = new Set<number>();
	for (let i = tails.at(-1) ?? -1; i >= 0; i = before[i]!) run.add(i);
	return run;
}

/**
 * Positions for `order` (keys in local order). `current` is the position the room holds for a key
 * and `rank` the key's place in the order this peer last wrote or applied (by default the room's
 * order). An item the person did not move against its neighbours keeps the room's position, even
 * one a collaborator just gave it that is not applied here yet; the others, moved or new, get a
 * value between their neighbours.
 */
export function assignPositions(
	order: readonly string[],
	current: (key: string) => number | undefined,
	rank: (key: string) => number | undefined = current,
): Map<string, number> {
	const result = new Map<string, number>();
	const room = order.map(current);
	const still = increasing(order.map((key, i) => (room[i] === undefined ? undefined : rank(key))));
	const kept = room.map((pos, i) => (still.has(i) ? pos : undefined));
	const taken = [...new Set(kept.filter((pos) => pos !== undefined))].sort((a, b) => a - b);
	let i = 0;
	while (i < order.length) {
		const known = kept[i];
		if (known !== undefined) {
			result.set(order[i]!, known);
			i++;
			continue;
		}
		let lo = i > 0 ? result.get(order[i - 1]!) : undefined;
		// Two items at one position (added at once) leave no room between them: move the second too.
		let end = i;
		while (end < order.length && (kept[end] === undefined || kept[end] === lo)) end++;
		let hi = end < order.length ? kept[end] : undefined;
		// A collaborator may have moved a neighbour: first and last stay so, and anything else
		// stays right after the item before it.
		if (lo === undefined) hi = taken[0];
		else if (hi === undefined) lo = Math.max(lo, taken.at(-1) ?? lo);
		else if (hi < lo) hi = taken.find((pos) => pos > lo!);
		const count = end - i;
		for (let j = 0; j < count; j++) {
			const key = order[i + j]!;
			if (lo !== undefined && hi !== undefined)
				result.set(key, lo + ((hi - lo) * (j + 1)) / (count + 1));
			else if (lo !== undefined) result.set(key, lo + j + 1);
			else if (hi !== undefined) result.set(key, hi - count + j);
			else result.set(key, j + 1);
		}
		i = end;
	}
	return result;
}

/** Sorts keys by position, then key, the order every peer reads a list in. */
export function byPosition<T extends { pos: number; key: string }>(items: T[]): T[] {
	return items.sort((a, b) => a.pos - b.pos || (a.key < b.key ? -1 : a.key > b.key ? 1 : 0));
}
