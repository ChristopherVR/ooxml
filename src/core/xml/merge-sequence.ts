import { buildXml } from './xml';

/** An insertion or deletion aligns only if every retained item has exactly one position.
 * Earliest and latest subsequence matches coincide iff the alignment is unique. */
function positions(short: readonly string[], long: readonly string[]): number[] | undefined {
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
	before: readonly string[],
	current: readonly string[],
): (number | undefined)[] | undefined {
	const counts = new Map<string, number>();
	for (const list of [before, current]) {
		const own = new Map<string, number>();
		for (const value of list) own.set(value, (own.get(value) ?? 0) + 1);
		for (const [value, count] of own) counts.set(value, Math.max(count, counts.get(value) ?? 0));
	}
	// Equal ends whose items occur once can only match each other.
	const single = (value: string) => counts.get(value) === 1;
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

/** The items of the base one branch no longer has. */
interface Gone {
	all: Set<number>;
	/** Those with something new in their place, so perhaps changed rather than removed. */
	replaced: Set<number>;
}

function goneFrom(size: number, kept: readonly (number | undefined)[]): Gone {
	const gone: Gone = { all: new Set(), replaced: new Set() };
	let next = 0;
	let added = false;
	for (const position of [...kept, size]) {
		if (position === undefined) {
			added = true;
			continue;
		}
		for (; next < position; next++) {
			gone.all.add(next);
			if (added) gone.replaced.add(next);
		}
		next = position + 1;
		added = false;
	}
	return gone;
}

type Problem = 'reordered' | 'structural';

/**
 * The base position of each item of a branch, undefined for a new one. A branch with as many items
 * as the base, none moved, changed them in place. One that only added or only removed items keeps
 * the others. In one that did more at once only the items it left as they were keep their
 * identity: the rest of the base counts as removed and the rest of the branch as new, so an edit
 * of the other branch to such an item is still a conflict.
 */
function keptPositions(
	before: readonly string[],
	current: readonly string[],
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
	const values = rows.map((row) => row.map((child) => buildXml(child)));
	const before = values[0]!;
	const gone: Gone[] = [];
	const same = (current: readonly string[]) =>
		current.length === values[1]!.length && current.every((v, i) => v === values[1]![i]);
	for (const [branch, row] of rows.entries()) {
		const current = values[branch]!;
		const kept = keptPositions(before, current, allowResize);
		if (typeof kept === 'string') return kept;
		const owner = same(current) ? 1 : branch;
		row.forEach((child, i) => keys.set(child, String(kept[i] ?? `new-${owner}-${i}`)));
		if (branch) gone.push(goneFrom(before.length, kept));
	}
	const [local, remote] = gone;
	if (!local || !remote || same(values[2]!)) return undefined;
	// One branch may have removed what the other changed: neither intent may win unseen.
	for (const index of local.all) {
		if (!remote.all.has(index)) continue;
		if (local.replaced.has(index) || remote.replaced.has(index)) return 'structural';
		if (identified[1] || identified[2]) return 'structural';
	}
	return undefined;
}
