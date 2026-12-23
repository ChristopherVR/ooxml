import { buildXml } from './xml';

/** The namespace and local name of an element. */
export const tag = (node: Element) =>
	`${node.namespaceURI ?? ''}|${node.localName ?? node.tagName}`;

/** Counts one more `key`. */
export const bump = <K>(counts: Map<K, number>, key: K) =>
	counts.set(key, (counts.get(key) ?? 0) + 1);

/** Adds `item` to the list of `key` and returns that list. */
export const gather = <T>(lists: Map<string, T[]>, key: string, item: T): T[] => {
	const list = lists.get(key) ?? [];
	list.push(item);
	lists.set(key, list);
	return list;
};

/** Whether two lists hold the same items in the same order. */
export const sameList = <T>(a: readonly T[], b: readonly T[]) =>
	a.length === b.length && a.every((item, i) => item === b[i]);

/** What {@link pick} returns when both versions changed a value, each in its own way. */
/** The problem with an item that may be elsewhere: no choice at one place can settle it. */
export const MOVED = 'an item may have moved';
export const CONFLICT = Symbol();
/** The value of the version that changed it. */
export const pick = <T>(base: T, local: T, remote: T): T | typeof CONFLICT =>
	local === remote || base === remote ? local : base === local ? remote : CONFLICT;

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

type Problem = 'reordered' | 'structural';

/** The three versions of a list whose items have their positions. */
export interface AlignedList {
	rows: readonly Element[][];
	keys: ReadonlyMap<Element, string>;
	/** One number for each item; equal items have the same. */
	values: readonly (readonly number[])[];
	/** The base position of each item. */
	placed: readonly (readonly (number | undefined)[])[];
}

/** Aligns lists that one version both added to and removed from (`merge-items.ts`). */
export interface AlignmentGuard {
	unchanged: (
		before: readonly number[],
		current: readonly number[],
	) => (number | undefined)[] | undefined;
	isUncertain: (list: AlignedList) => boolean;
}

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
	guard: AlignmentGuard | undefined,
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
	return (allowResize && guard?.unchanged(before, current)) || problem;
}

/**
 * Assign stable positions to a repeated unkeyed sequence, such as Word runs. Identity is never
 * inferred across an edit mixed with a structural change in the same branch (`keptPositions`).
 */
export function alignSequence(
	rows: readonly Element[][],
	keys: Map<Element, string>,
	allowResize: boolean,
	guard?: AlignmentGuard,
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
	for (const [branch, row] of rows.entries()) {
		const current = values[branch]!;
		const kept = keptPositions(before, current, allowResize, guard);
		if (typeof kept === 'string') return kept;
		const owner = sameList(current, values[1]!) ? 1 : branch;
		row.forEach((child, i) => keys.set(child, String(kept[i] ?? `new-${owner}-${i}`)));
		placed.push(kept);
	}
	return allowResize && guard?.isUncertain({ rows, keys, values, placed })
		? 'structural'
		: undefined;
}
