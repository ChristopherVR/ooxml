/**
 * collaboration-rebase-sequence.ts: merge two versions of a list whose items have no id, such as
 * the runs of a cell (see collaboration-rebase.ts). Tables and charts are in
 * collaboration-rebase-grid.ts.
 */
import { deepEqual } from '../../../opc/model-equality';
import type { Alignment } from './collaboration-align';
import { align, pairGaps } from './collaboration-align';

/** Pairs of items a comparison may look at: a collaborator decides how long a list is. */
const MAX_PAIRS = 40_000;

/** One item of the result: where it is in each version. */
export interface Place {
	base?: number;
	local?: number;
	room?: number;
}
type Side = readonly [Pick<Alignment, 'to'>, number];

/** The order of the result: what either put in stays, what either took out goes. */
export function placesOf(count: number, local: Side, room: Side): Place[] {
	const addedBefore = ([match, next]: Side): number[][] => {
		const added: number[][] = Array.from({ length: count + 1 }, () => []);
		let place = 0;
		for (let index = 0; index <= count; index++) {
			const end = index < count ? match.to[index] : next;
			for (; end !== undefined && place < end; place++) {
				added[index]!.push(place);
			}
			place = end === undefined ? place : end + 1;
		}
		return added;
	};
	const [mine, theirs] = [addedBefore(local), addedBefore(room)];
	const result: Place[] = [];
	for (let index = 0; index <= count; index++) {
		theirs[index]!.forEach((place) => result.push({ room: place }));
		mine[index]!.forEach((place) => result.push({ local: place }));
		const [own, other] = [local[0].to[index], room[0].to[index]];
		if (own !== undefined && other !== undefined) {
			result.push({ base: index, local: own, room: other });
		}
	}
	return result;
}

function matchItems(base: readonly unknown[], next: readonly unknown[]): (number | undefined)[] {
	const least = Math.min(base.length, next.length);
	let start = 0;
	while (start < least && deepEqual(base[start], next[start])) {
		start++;
	}
	let end = 0;
	while (end < least - start && deepEqual(base.at(-1 - end), next.at(-1 - end))) {
		end++;
	}
	const [old, now] = [base.length - start - end, next.length - start - end];
	const place = (index: number): number | undefined =>
		index < start
			? index
			: index >= base.length - end
				? index + next.length - base.length
				: undefined;
	const to = base.map((_item, index) => place(index));
	if (old * now <= MAX_PAIRS) {
		const found = align(old, now, (from, at) =>
			deepEqual(base[start + from], next[start + at]) ? 1 : -1,
		);
		pairGaps(found, true);
		found.to.forEach((at, from) => (to[start + from] = at === undefined ? at : start + at));
	} else {
		for (let index = 0; index < Math.min(old, now); index++) {
			to[start + index] = start + index;
		}
	}
	return to;
}

/**
 * `room` with what `local` changed since `base`: items put in or taken out, and items edited.
 * `isTaken`: `room` took out an item that `local` edited.
 */
export function rebaseSequence(
	base: readonly unknown[],
	local: readonly unknown[],
	room: readonly unknown[],
	merge: (base: unknown, local: unknown, room: unknown) => unknown,
): { items: unknown[]; isTaken: boolean } {
	const [mine, theirs] = [matchItems(base, local), matchItems(base, room)];
	const items = placesOf(
		base.length,
		[{ to: mine }, local.length],
		[{ to: theirs }, room.length],
	).map((place) =>
		place.base === undefined
			? place.local === undefined
				? room[place.room!]
				: local[place.local]
			: merge(base[place.base], local[place.local!], room[place.room!]),
	);
	const isTaken = base.some((item, index) => {
		const own = mine[index];
		return own !== undefined && theirs[index] === undefined && !deepEqual(item, local[own]);
	});
	return { items, isTaken };
}
