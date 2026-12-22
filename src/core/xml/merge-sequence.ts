import { buildXml } from './xml';

/** An insertion or deletion aligns only if every retained item has exactly one position.
 * Earliest and latest subsequence matches coincide iff the alignment is unique. */
function positions(short: readonly number[], long: readonly number[]): number[] | undefined {
	const found: number[] = [];
	let cursor = 0;
	for (const value of short) {
		while (cursor < long.length && long[cursor] !== value) cursor++;
		if (cursor === long.length) return;
		found.push(cursor++);
	}
	cursor = long.length - 1;
	for (let i = short.length - 1; i >= 0; i--) {
		while (cursor >= 0 && long[cursor] !== short[i]) cursor--;
		if (cursor !== found[i]) return;
		cursor--;
	}
	return found;
}

/** The most comparisons made to align one list; a longer one that needs more stays unresolved. */
const MAX_CELLS = 4_000_000;

/**
 * The position in `before` of each item of `current` that is still there, unchanged and in order;
 * undefined when more than one longest match exists, so that which item stayed is a guess.
 */
function unchanged(
	before: readonly number[],
	current: readonly number[],
): (number | undefined)[] | undefined {
	const counts = new Map<number, number>();
	for (const list of [before, current]) {
		const own = new Map<number, number>();
		for (const value of list) own.set(value, (own.get(value) ?? 0) + 1);
		for (const [value, count] of own) counts.set(value, Math.max(count, counts.get(value) ?? 0));
	}
	// Equal ends whose items occur once can only match each other.
	const single = (value: number) => counts.get(value) === 1;
	const shorter = Math.min(before.length, current.length);
	let head = 0;
	while (head < shorter && before[head] === current[head] && single(before[head]!)) head++;
	let tail = 0;
	while (
		tail < shorter - head &&
		before.at(-1 - tail) === current.at(-1 - tail) &&
		single(before.at(-1 - tail)!)
	)
		tail++;
	const old = before.slice(head, before.length - tail);
	const now = current.slice(head, current.length - tail);
	const width = now.length + 1;
	if ((old.length + 1) * width > MAX_CELLS) return undefined;
	// Longest matches of the first (`from`) and of the last (`to`) items of both lists.
	const from = new Uint32Array((old.length + 1) * width);
	const to = new Uint32Array((old.length + 1) * width);
	for (let i = 1; i <= old.length; i++)
		for (let j = 1; j <= now.length; j++)
			from[i * width + j] =
				old[i - 1] === now[j - 1]
					? from[(i - 1) * width + j - 1]! + 1
					: Math.max(from[(i - 1) * width + j]!, from[i * width + j - 1]!);
	for (let i = old.length - 1; i >= 0; i--)
		for (let j = now.length - 1; j >= 0; j--)
			to[i * width + j] =
				old[i] === now[j]
					? to[(i + 1) * width + j + 1]! + 1
					: Math.max(to[(i + 1) * width + j]!, to[i * width + j + 1]!);
	const longest = to[0]!;
	const result = current.map((_, at): number | undefined =>
		at < head ? at : at >= current.length - tail ? at - current.length + before.length : undefined,
	);
	let matched = 0;
	for (let i = 0; i < old.length; i++)
		for (let j = 0; j < now.length; j++) {
			if (old[i] !== now[j]) continue;
			if (from[i * width + j]! + 1 + to[(i + 1) * width + j + 1]! < longest) continue;
			// Every pair of a longest match: more pairs than its length means a second match.
			if (++matched > longest) return undefined;
			result[head + j] = head + i;
		}
	return result;
}

/** What one branch did to the base, by the items it kept. */
interface Changes {
	/** The items of the base it no longer has: removed, changed or moved. */
	gone: Set<number>;
	/** Whether it has items the base has not: changed, moved or really new. */
	added: boolean;
	/** The items of the base next to its new ones. */
	beside: Set<number>;
}

function changes(size: number, kept: readonly (number | undefined)[]): Changes {
	const found: Changes = { gone: new Set(), added: false, beside: new Set() };
	let next = 0;
	let adding = false;
	for (const position of [...kept, size]) {
		if (position === undefined) {
			if (next) found.beside.add(next - 1);
			found.added = adding = true;
			continue;
		}
		for (; next < position; next++) found.gone.add(next);
		if (adding && position < size) found.beside.add(position);
		next = position + 1;
		adding = false;
	}
	return found;
}

/**
 * Whether the merged list holds every item as often as it should, whatever the alignment says: as
 * often as the version that changed its number has it, or as both have it. An item that both
 * versions changed in different ways is merged by its content, so its versions do not count.
 */
function balanced(rows: readonly ReadonlyMap<string, number>[]): boolean {
	const counts = [0, 1, 2, 3].map(() => new Map<number, number>());
	const count = (list: number, value: number | undefined) => {
		if (value !== undefined) counts[list]!.set(value, (counts[list]!.get(value) ?? 0) + 1);
	};
	const values = new Set<number>();
	for (const key of new Set(rows.flatMap((row) => [...row.keys()]))) {
		const [base, local, remote] = rows.map((row) => row.get(key));
		const taken = local === remote || base === remote ? local : base === local ? remote : NaN;
		if (Number.isNaN(taken)) continue;
		[base, local, remote, taken].forEach((value, list) => {
			count(list, value);
			if (value !== undefined) values.add(value);
		});
	}
	for (const value of values) {
		const [base, local, remote, merged] = counts.map((list) => list.get(value) ?? 0);
		const wanted =
			local === remote || base === remote ? local : base === local ? remote : undefined;
		if (merged !== wanted) return false;
	}
	return true;
}

type Problem = 'reordered' | 'structural';

/**
 * The base position of each item of a branch, undefined for a new one. A branch with as many items
 * as the base, none moved, changed them in place. One that only added or only removed items keeps
 * the others. In one that did more at once only the items it left as they were keep their
 * identity: the rest of the base counts as gone and the rest of the branch as new, so an edit of the
 * other branch to such an item is still a conflict.
 */
function keptPositions(
	before: readonly number[],
	current: readonly number[],
	allowResize: boolean,
): (number | undefined)[] | Problem {
	if (current.length === before.length) {
		const known = new Set(before);
		if (!current.some((value, i) => value !== before[i] && known.has(value)))
			return current.map((_, i) => i);
	} else if (allowResize && current.length < before.length) {
		const indices = positions(current, before);
		if (indices) return indices;
	} else if (allowResize) {
		const indices = positions(before, current);
		if (indices) {
			const kept: (number | undefined)[] = current.map(() => undefined);
			indices.forEach((index, i) => (kept[index] = i));
			return kept;
		}
	}
	const problem = current.length === before.length ? 'reordered' : 'structural';
	return (allowResize && unchanged(before, current)) || problem;
}

/**
 * Assign stable positions to a repeated unkeyed sequence, such as Word runs. Identity is never
 * inferred across an edit mixed with a structural change in the same branch (`keptPositions`).
 * `identified` tells which branches have new items of this kind with a key of their own, which may
 * be the unkeyed ones under a new identity.
 */
export function alignSequence(
	rows: readonly Element[][],
	keys: Map<Element, string>,
	allowResize: boolean,
	identified: readonly boolean[] = [],
): Problem | undefined {
	// Equal items get one number, so that comparing them does not read their markup again.
	const numbers = new Map<string, number>();
	const values = rows.map((row) =>
		row.map((child) => {
			const markup = buildXml(child);
			const known = numbers.get(markup) ?? numbers.size;
			numbers.set(markup, known);
			return known;
		}),
	);
	const before = values[0]!;
	const branches: Changes[] = [];
	const same = (current: readonly number[]) =>
		current.length === values[1]!.length && current.every((v, i) => v === values[1]![i]);
	for (const [branch, row] of rows.entries()) {
		const current = values[branch]!;
		const kept = keptPositions(before, current, allowResize);
		if (typeof kept === 'string') return kept;
		const owner = same(current) ? 1 : branch;
		row.forEach((child, i) => keys.set(child, String(kept[i] ?? `new-${owner}-${i}`)));
		if (branch) branches.push(changes(before.length, kept));
	}
	const [local, remote] = branches;
	if (!local || !remote || same(values[2]!)) return undefined;
	const mayMove = [local, remote].map((branch, i) => branch.added || identified[i + 1] === true);
	// An item both no longer have may be moved or changed in one and also in the other: which of
	// their new items it is, if any, is a guess.
	if ((mayMove[0] || mayMove[1]) && [...local.gone].some((index) => remote.gone.has(index)))
		return 'structural';
	// What one added next to an item belongs there, also where the other moved that item to.
	for (const [branch, other, moves] of [
		[local, remote, mayMove[1]],
		[remote, local, mayMove[0]],
	] as const)
		if (moves && [...branch.beside].some((index) => other.gone.has(index))) return 'structural';
	const resized = [local, remote].some(({ added, gone }) => added || gone.size > 0);
	const byKey = rows.map(
		(row, branch) => new Map(row.map((child, i) => [keys.get(child)!, values[branch]![i]!])),
	);
	return resized && !balanced(byKey) ? 'structural' : undefined;
}
