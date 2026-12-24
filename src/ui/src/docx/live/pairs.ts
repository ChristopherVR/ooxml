// Which items of one list are still in another one, in order: the paragraphs of a document and of
// a later version of it, the rows of a table, the words of a paragraph. Bounded: lists that differ
// in too many places are left unpaired, so their content is replaced instead of compared.

/** An item of the first list and the item of the second one it is, by their indexes. */
export type Pair = readonly [a: number, b: number];

/** The most comparisons for one stretch of differing items. */
const MAX_CELLS = 1_000_000;
/** Comparing how much alike two texts are costs more than whether they are the same. */
const MAX_SIMILAR_CELLS = 2_500;
/** The most of those for two whole lists. */
const MAX_SIMILAR_TOTAL = 40_000;
/** How much of two texts is compared to tell how much alike they are. */
const MAX_TEXT = 2_000;

/** Pairs of the highest total score, in order. Each comparison is made once. */
function bestPairs(n: number, m: number, score: (a: number, b: number) => number): Pair[] {
	const width = m + 1;
	const best = new Float64Array((n + 1) * width);
	const scores = new Float64Array(n * m);
	for (let a = n - 1; a >= 0; a--)
		for (let b = m - 1; b >= 0; b--) {
			const own = (scores[a * m + b] = score(a, b));
			best[a * width + b] = Math.max(
				best[(a + 1) * width + b]!,
				best[a * width + b + 1]!,
				own > 0 ? own + best[(a + 1) * width + b + 1]! : 0,
			);
		}
	const pairs: Pair[] = [];
	for (let a = 0, b = 0; a < n && b < m;) {
		const here = best[a * width + b]!;
		const own = scores[a * m + b]!;
		if (own > 0 && here === own + best[(a + 1) * width + b + 1]!) pairs.push([a++, b++]);
		else if (here === best[(a + 1) * width + b]!) a++;
		else b++;
	}
	return pairs;
}

/** Where items that are in both lists once are, as the longest run of them in order. */
function anchors(a: readonly string[], b: readonly string[]): Pair[] {
	const once = (list: readonly string[]) => {
		const places = new Map<string, number>();
		list.forEach((item, index) => places.set(item, places.has(item) ? -1 : index));
		return places;
	};
	const inB = once(b);
	const found: Pair[] = [];
	for (const [item, index] of once(a)) {
		const other = inB.get(item);
		if (index >= 0 && other !== undefined && other >= 0) found.push([index, other]);
	}
	// The longest increasing sequence of the places in `b`.
	const ends: number[] = [];
	const before = new Int32Array(found.length).fill(-1);
	found.forEach(([, place], index) => {
		let low = 0;
		let high = ends.length;
		while (low < high) {
			const middle = (low + high) >> 1;
			if (found[ends[middle]!]![1] < place) low = middle + 1;
			else high = middle;
		}
		if (low > 0) before[index] = ends[low - 1]!;
		ends[low] = index;
	});
	const run: Pair[] = [];
	for (let at = ends.at(-1) ?? -1; at >= 0; at = before[at]!) run.push(found[at]!);
	return run.reverse();
}

/** A word that stays says more than the space around it. */
const weightOf = (item: string): number => (/\S/.test(item) ? 1 : 1 / 64);

/** The pairs of equal items of two lists. */
export function equalPairs(a: readonly string[], b: readonly string[]): Pair[] {
	const pairs: Pair[] = [];
	const between = (fromA: number, toA: number, fromB: number, toB: number, split: boolean) => {
		while (fromA < toA && fromB < toB && a[fromA] === b[fromB]) pairs.push([fromA++, fromB++]);
		const tail: Pair[] = [];
		while (toA > fromA && toB > fromB && a[toA - 1] === b[toB - 1]) tail.push([--toA, --toB]);
		if (toA > fromA && toB > fromB) {
			const left = a.slice(fromA, toA);
			const right = b.slice(fromB, toB);
			const isShort = left.length * right.length <= MAX_CELLS;
			const fixed = split && !isShort ? anchors(left, right) : [];
			if (fixed.length) {
				let [x, y] = [fromA, fromB];
				for (const [i, j] of [...fixed, [left.length, right.length] as const]) {
					between(x, fromA + i, y, fromB + j, false);
					if (i < left.length) pairs.push([fromA + i, fromB + j]);
					[x, y] = [fromA + i + 1, fromB + j + 1];
				}
			} else if (isShort)
				for (const [i, j] of bestPairs(left.length, right.length, (i, j) =>
					left[i] === right[j] ? weightOf(left[i]!) : 0,
				))
					pairs.push([fromA + i, fromB + j]);
		}
		for (const pair of tail.reverse()) pairs.push(pair);
	};
	between(0, a.length, 0, b.length, true);
	return pairs;
}

/** From 0 to 1: how much of the longer text both begin and end with. */
export function similarity(a: string, b: string): number {
	if (a === b) return 1;
	const [left, right] = [a.slice(0, MAX_TEXT), b.slice(0, MAX_TEXT)];
	const shorter = Math.min(left.length, right.length);
	let same = 0;
	while (same < shorter && left[same] === right[same]) same++;
	let end = 0;
	while (end < shorter - same && left[left.length - 1 - end] === right[right.length - 1 - end])
		end++;
	return (same + end) / Math.max(left.length, right.length);
}

/**
 * The pairs of two lists: equal items, and between them the changed ones, by how much alike they
 * are. `kinds` says which items can be the same at all.
 */
export function alignItems(
	a: readonly string[],
	b: readonly string[],
	sameKind: (a: number, b: number) => boolean,
): Pair[] {
	const pairs: Pair[] = [];
	let left = MAX_SIMILAR_TOTAL;
	let [x, y] = [0, 0];
	for (const [i, j] of [...equalPairs(a, b), [a.length, b.length] as const]) {
		const [n, m] = [i - x, j - y];
		if (n && m) {
			const [fromA, fromB] = [x, y];
			if (n * m <= Math.min(MAX_SIMILAR_CELLS, left)) {
				left -= n * m;
				for (const [p, q] of bestPairs(n, m, (p, q) =>
					sameKind(fromA + p, fromB + q) ? 0.01 + similarity(a[fromA + p]!, b[fromB + q]!) : 0,
				))
					pairs.push([fromA + p, fromB + q]);
			} else if (n === m)
				for (let at = 0; at < n; at++) if (sameKind(x + at, y + at)) pairs.push([x + at, y + at]);
		}
		if (i < a.length) pairs.push([i, j]);
		[x, y] = [i + 1, j + 1];
	}
	return pairs;
}
