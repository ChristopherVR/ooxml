// Splits three versions of a list into regions between items that are certain to be the same ones in
// all of them, and connects the regions between which a version may have moved something: a choice
// has to cover both ends of a move, or it would lose or double what moved.
import { wordsOf } from '../text/words';
import { bump, sameList } from './merge-sequence';
import { buildXml } from './xml';

/** What the base, mine and theirs have between two certain items. */
export interface Region {
	slices: readonly [Element[], Element[], Element[]];
	/** Where the region starts in each list. */
	at: readonly [number, number, number];
	/** Whether mine and theirs changed it, and whether both did the same. */
	changed: readonly [mine: boolean, theirs: boolean];
	isSame: boolean;
}
type Rows = readonly [readonly Element[], readonly Element[], readonly Element[]];

/** The positions in `values` of a longest increasing subsequence. */
function longestIncreasing(values: readonly number[]): number[] {
	const tails: number[] = [];
	const previous: number[] = [];
	values.forEach((value, at) => {
		let [low, high] = [0, tails.length];
		while (low < high) {
			const middle = (low + high) >> 1;
			if (values[tails[middle]!]! < value) low = middle + 1;
			else high = middle;
		}
		previous.push(low ? tails[low - 1]! : -1);
		tails[low] = at;
	});
	const found: number[] = [];
	for (let at = tails.at(-1) ?? -1; at >= 0; at = previous[at]!) found.push(at);
	return found.reverse();
}

/** The regions of three lists in order; `keyOf` gives the identity an item says it has. */
export function splitRegions(rows: Rows, keyOf: (item: Element) => string | undefined): Region[] {
	const markup = rows.map((row) => row.map(buildXml));
	const names = rows.map((row, at) => {
		const keys = row.map(keyOf);
		const counts = new Map<string | undefined, number>();
		for (const key of keys) bump(counts, key);
		return row.map((_, i) =>
			keys[i] !== undefined && counts.get(keys[i]) === 1 ? `@${keys[i]}` : markup[at]![i]!,
		);
	});
	const places = names.map((list) => {
		const single = new Map<string, number>();
		list.forEach((name, at) => single.set(name, single.has(name) ? -1 : at));
		return single;
	});
	// Certain: there once in each version, in the same order in all of them.
	let certain = names[0]!.flatMap((name) => {
		const found = places.map((place) => place.get(name) ?? -1);
		return found.includes(-1) ? [] : [found as [number, number, number]];
	});
	for (const version of [1, 2] as const)
		certain = longestIncreasing(certain.map((place) => place[version])).map((at) => certain[at]!);

	const regions: Region[] = [];
	const add = (from: readonly number[], to: readonly number[]) => {
		if (from.every((at, row) => at >= to[row]!)) return;
		const own = markup.map((list, row) => list.slice(from[row], to[row]));
		regions.push({
			slices: rows.map((row, at) => row.slice(from[at], to[at])) as [
				Element[],
				Element[],
				Element[],
			],
			at: [...from] as [number, number, number],
			changed: [!sameList(own[0]!, own[1]!), !sameList(own[0]!, own[2]!)],
			isSame: sameList(own[1]!, own[2]!),
		});
	};
	const isEqualAt = (at: readonly number[]) =>
		markup[0]![at[0]!] === markup[1]![at[1]!] && markup[0]![at[0]!] === markup[2]![at[2]!];
	let from = [0, 0, 0];
	for (const anchor of [...certain, rows.map((row) => row.length)]) {
		let to: number[] = [...anchor];
		// Equal items next to a certain one, such as empty paragraphs, stay with it.
		while (from.every((at, row) => at < to[row]!) && isEqualAt(from)) {
			const next = from.map((at) => at + 1);
			add(from, next);
			from = next;
		}
		const tail: number[][] = [];
		while (from.every((at, row) => at < to[row]!) && isEqualAt(to.map((at) => at - 1))) {
			tail.unshift(to);
			to = to.map((at) => at - 1);
		}
		add(from, to);
		for (const end of tail) {
			add(to, end);
			to = end;
		}
		from = anchor.map((at) => at + 1);
		add(anchor, from);
	}
	return regions;
}

/** A paragraph, or an item without one: the text and names that can move together. */
interface Leaf {
	element: Element;
	text: string;
	words: ReadonlySet<string>;
	names: readonly string[];
}
export interface LeafRules {
	/** Whether an element is a paragraph. */
	isParagraph: (element: Element) => boolean;
	text: (element: Element) => string;
	/** What an element is known by wherever it is, such as a bookmark's name or a picture. */
	names: (element: Element) => readonly string[];
	/** The identity of an item of the list, such as a slide that has no text there. */
	key: (item: Element) => string | undefined;
}
/** What a version took out of a region or added to it. */
interface Delta {
	words: ReadonlySet<string>;
	names: ReadonlySet<string>;
}

const shared = (a: ReadonlySet<string>, b: ReadonlySet<string>) => {
	const [small, large] = a.size < b.size ? [a, b] : [b, a];
	let count = 0;
	for (const entry of small) if (large.has(entry)) count++;
	return count;
};
/** Whether one may be the other, moved: a name in both, or half of the words of either. */
const isMoveOf = (lost: Delta, gained: Delta) => {
	const same = shared(lost.words, gained.words);
	return (
		(same > 0 && same * 2 >= Math.min(lost.words.size, gained.words.size)) ||
		shared(lost.names, gained.names) > 0
	);
};
const minus = (a: ReadonlySet<string>, b: ReadonlySet<string>) =>
	new Set([...a].filter((entry) => !b.has(entry)));

/** The most pairs of changed texts compared for one list; with more, all count as connected. */
const MAX_PAIRS = 2_000_000;

/** Finds what moved between the places of a part, for the roots of the base and both versions. */
export function moveFinder(roots: readonly Element[], rules: LeafRules) {
	const all: (Leaf[] | undefined)[] = [];
	const known = new WeakMap<Element, Leaf[]>();
	const leaf = (element: Element): Leaf => {
		const text = rules.text(element).trim();
		return {
			element,
			text,
			words: new Set(wordsOf(text.toLowerCase())),
			names: [element, ...Array.from(element.getElementsByTagName('*'))].flatMap(rules.names),
		};
	};
	/** The paragraphs of an element, and what is in it outside of them. */
	const leavesOf = (item: Element): Leaf[] => {
		const found = known.get(item);
		if (found) return found;
		const paragraphs = Array.from(item.getElementsByTagName('*')).filter(rules.isParagraph);
		const leaves = rules.isParagraph(item) ? [leaf(item)] : paragraphs.map(leaf);
		if (!leaves.length) leaves.push(leaf(item));
		else leaves.push({ ...leaf(item), text: '', words: new Set() });
		const key = rules.key(item);
		if (key) leaves.push({ element: item, text: '', words: new Set(), names: [key] });
		known.set(item, leaves);
		return leaves;
	};
	const counts: Map<string, number>[] = [];
	/** How often a version has a word, anywhere in the part. */
	const total = (version: number, word: string) => {
		let own = counts[version];
		if (!own) {
			counts[version] = own = new Map();
			for (const unit of wordsOf(rules.text(roots[version]!).toLowerCase())) bump(own, unit);
		}
		return own.get(word) ?? 0;
	};
	/** What `now` has and `before` does not, and the other way round. */
	const deltas = (before: readonly Leaf[], now: readonly Leaf[], version: number) => {
		const names = (list: readonly Leaf[]) => new Set(list.flatMap((entry) => entry.names));
		const [oldNames, newNames] = [names(before), names(now)];
		const left = new Map<string, Leaf[]>();
		for (const entry of now)
			if (entry.words.size) left.set(entry.text, [...(left.get(entry.text) ?? []), entry]);
		const lost = before.filter((entry) => entry.words.size && !left.get(entry.text)?.pop());
		const gained = [...left.values()].flat();
		const out: { lost: Delta[]; gained: Delta[] } = {
			lost: [{ words: new Set(), names: minus(oldNames, newNames) }],
			gained: [{ words: new Set(), names: minus(newNames, oldNames) }],
		};
		const none = new Set<string>();
		for (const entry of lost) {
			// An edited paragraph: only the words that are as often in the part as before have moved.
			let [best, score] = [-1, 0];
			if (gained.length * lost.length <= MAX_PAIRS)
				gained.forEach((other, at) => {
					const same = shared(entry.words, other.words);
					if (same > score && same * 2 >= Math.min(entry.words.size, other.words.size))
						[best, score] = [at, same];
				});
			if (best < 0) {
				out.lost.push({ words: entry.words, names: none });
				continue;
			}
			const [other] = gained.splice(best, 1);
			const away = [...minus(entry.words, other!.words)];
			const here = [...minus(other!.words, entry.words)];
			out.lost.push({
				words: new Set(away.filter((word) => total(version, word) >= total(0, word))),
				names: none,
			});
			out.gained.push({
				words: new Set(here.filter((word) => total(version, word) <= total(0, word))),
				names: none,
			});
		}
		for (const entry of gained) out.gained.push({ words: entry.words, names: none });
		return out;
	};
	const leavesOfRoot = (version: number) =>
		(all[version] ??= Array.from(roots[version]!.getElementsByTagName('*'))
			.filter(rules.isParagraph)
			.map(leaf));
	/** What each version moved in or out beyond a list, by that list in the base. */
	const outside = new WeakMap<Element, ReturnType<typeof deltas>[]>();
	const inside = (items: readonly Element[]) => items.flatMap(leavesOf);
	return {
		/**
		 * Groups the regions that a version may have moved something between; each group is a list of
		 * indexes. Regions that nobody changed are in none.
		 */
		connect(regions: readonly Region[]): number[][] {
			const group = regions.map((_, at) => at);
			const find = (at: number): number => {
				let root = at;
				while (group[root] !== root) root = group[root]!;
				group[at] = root;
				return root;
			};
			for (const version of [1, 2] as const) {
				const changed = regions.flatMap((region, at) =>
					region.changed[version - 1]
						? [
								{
									at,
									...deltas(inside(region.slices[0]), inside(region.slices[version]), version),
								},
							]
						: [],
				);
				const size = (side: 'lost' | 'gained') =>
					changed.reduce((sum, entry) => sum + entry[side].length, 0);
				const isTooMuch = size('lost') * size('gained') > MAX_PAIRS;
				for (const from of changed)
					for (const to of changed)
						if (
							from !== to &&
							find(from.at) !== find(to.at) &&
							(isTooMuch ||
								from.lost.some((lost) => to.gained.some((gained) => isMoveOf(lost, gained))))
						)
							group[find(from.at)] = find(to.at);
			}
			const groups = new Map<number, number[]>();
			regions.forEach((region, at) => {
				if (region.changed.includes(true))
					groups.set(find(at), [...(groups.get(find(at)) ?? []), at]);
			});
			return [...groups.values()].sort((a, b) => a[0]! - b[0]!);
		},
		/** Whether a version may have moved something between these regions and a place outside `list`. */
		isOutside(regions: readonly Region[], list: readonly Element[]): boolean {
			const beyond =
				outside.get(list[0]!) ??
				([1, 2] as const).map((version) => {
					const [before, now] = [0, version].map((at) =>
						leavesOfRoot(at).filter(({ element }) => !isWithin(element, list[at]!)),
					);
					return deltas(before!, now!, version);
				});
			outside.set(list[0]!, beyond);
			return ([1, 2] as const).some((version) => {
				const other = beyond[version - 1]!;
				const own = deltas(
					inside(regions.flatMap(({ slices }) => slices[0])),
					inside(regions.flatMap(({ slices }) => slices[version])),
					version,
				);
				return (
					own.lost.some((lost) => other.gained.some((gained) => isMoveOf(lost, gained))) ||
					other.lost.some((lost) => own.gained.some((gained) => isMoveOf(lost, gained)))
				);
			});
		},
	};
}

function isWithin(node: Element, parent: Element): boolean {
	for (let up: Node | null = node; up; up = up.parentNode) if (up === parent) return true;
	return false;
}
