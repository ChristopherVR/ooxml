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

/**
 * Whether an item one version no longer has in a list may be, moved, among its other content
 * (`moved`) while the other version no longer has it either, or added something next to it: which
 * item it is now, or where the addition belongs, is a guess then. `keys` are those of one kind of
 * item in the base and in both versions; `lost` tells `moved` that neither version has it.
 */
export function mayMisplace(
	keys: readonly (readonly string[])[],
	moved: (version: number, key: string, added: readonly string[], lost: boolean) => boolean,
): boolean {
	const [base, local, remote] = keys.map((list) => new Set(list));
	// The same change in both is one change, unless what they took out is now in two other lists.
	if (keys[1]!.join('\n') === keys[2]!.join('\n'))
		return (
			keys[1]!.length < keys[0]!.length &&
			keys[0]!.some((key) => !local!.has(key) && moved(1, key, [], true))
		);
	return [local!, remote!].some((own, at) => {
		const other = at ? local! : remote!;
		const beside = new Set<string>();
		keys[2 - at]!.forEach((key, i, list) => {
			const next = list[i + 1];
			if (next !== undefined && base!.has(key) !== base!.has(next))
				beside.add(base!.has(key) ? key : next);
		});
		const added = [...own].filter((key) => !base!.has(key));
		return keys[0]!.some(
			(key) =>
				!own.has(key) &&
				(beside.has(key) || !other.has(key)) &&
				moved(at + 1, key, added, !other.has(key)),
		);
	});
}

/**
 * Whether the merged list holds every item as often as it should, whatever the alignment says: as
 * often as the version that changed its number has it, as both have it, or with what each added and
 * removed. An item that both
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
		if (merged !== local! + remote! - base! && !(local === remote && merged === local))
			return false;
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
 */
export function alignSequence(
	rows: readonly Element[][],
	keys: Map<Element, string>,
	allowResize: boolean,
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
	const placed: (number | undefined)[][] = [];
	const same = (current: readonly number[]) =>
		current.length === values[1]!.length && current.every((v, i) => v === values[1]![i]);
	for (const [branch, row] of rows.entries()) {
		const current = values[branch]!;
		const kept = keptPositions(before, current, allowResize);
		if (typeof kept === 'string') return kept;
		const owner = same(current) ? 1 : branch;
		row.forEach((child, i) => keys.set(child, String(kept[i] ?? `new-${owner}-${i}`)));
		placed.push(kept);
	}
	if (same(values[2]!)) return undefined;
	// Several new texts in a row may hide a removal and an addition, so an item between two of them
	// has no certain place, and a change to one of them may be to its neighbour. Formatting hides
	// nothing.
	for (const [branch, other] of allowResize ? [[1, 2] as const, [2, 1] as const] : []) {
		const text = (row: number, at: number) => rows[row]![at]?.textContent;
		const changed = (at: number) => placed[branch]![at] === at && text(branch, at) !== text(0, at);
		const uncertain = placed[other]!.some((position, at, list) => {
			const near = position ?? list[at - 1];
			if (near === undefined || !changed(near)) return false;
			if (position === undefined) return changed(near + 1);
			const value = values[other]![at];
			return (
				value !== before[near] &&
				value !== values[branch]![near] &&
				(changed(near - 1) || changed(near + 1))
			);
		});
		if (uncertain) return 'structural';
	}
	const resized = placed.some((kept) => kept.length !== before.length || kept.includes(undefined));
	const byKey = rows.map(
		(row, branch) => new Map(row.map((child, i) => [keys.get(child)!, values[branch]![i]!])),
	);
	return resized && !balanced(byKey) ? 'structural' : undefined;
}
