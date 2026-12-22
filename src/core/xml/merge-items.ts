// The part of the three-way merge for lists whose items have no identity, such as the paragraphs and
// runs of Word and PowerPoint: what a version did when it added, removed, moved and edited items at
// once, and when the answer is a guess. Not part of `ooxml-core/xml`, whose size it would double.
import { wordsOf } from '../text/words';
import { CONFLICT, bump, gather, pick, sameList, tag, type AlignedList } from './merge-sequence';
import type { ItemGuard, XmlMergeOptions } from './merge-three-way';
import { elements } from './xml';

/** The most comparisons made to align one list; a longer one that needs more stays unresolved. */
const MAX_CELLS = 4_000_000;

/** The length of the longest match of `a` from each item on with `b` from each item on, by rows. */
function longestMatches(a: readonly number[], b: readonly number[]): Uint32Array {
	const width = b.length + 1;
	const found = new Uint32Array((a.length + 1) * width);
	for (let i = a.length - 1; i >= 0; i--)
		for (let j = b.length - 1; j >= 0; j--) {
			const at = i * width + j;
			found[at] =
				a[i] === b[j] ? found[at + width + 1]! + 1 : Math.max(found[at + width]!, found[at + 1]!);
		}
	return found;
}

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
		for (const value of list) bump(own, value);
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
	const last = (old.length + 1) * width - 1;
	if (last >= MAX_CELLS) return undefined;
	// Longest matches of the last items of both lists, and of the first ones, counted from the end.
	const to = longestMatches(old, now);
	const from = longestMatches([...old].reverse(), [...now].reverse());
	const longest = to[0]!;
	const result = current.map((_, at): number | undefined =>
		at < head ? at : at >= current.length - tail ? at - current.length + before.length : undefined,
	);
	let matched = 0;
	for (let i = 0; i < old.length; i++)
		for (let j = 0; j < now.length; j++) {
			if (old[i] !== now[j]) continue;
			if (from[last - i * width - j]! + 1 + to[(i + 1) * width + j + 1]! < longest) continue;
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
function mayMisplace(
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
	const values = new Set<number>();
	for (const key of new Set(rows.flatMap((row) => [...row.keys()]))) {
		const [base, local, remote] = rows.map((row) => row.get(key));
		const taken = pick(base, local, remote);
		if (taken === CONFLICT) continue;
		[base, local, remote, taken].forEach((value, list) => {
			if (value === undefined) return;
			bump(counts[list]!, value);
			values.add(value);
		});
	}
	for (const value of values) {
		const [base, local, remote, merged] = counts.map((list) => list.get(value) ?? 0);
		if (merged !== local! + remote! - base! && !(local === remote && merged === local))
			return false;
	}
	return true;
}

/**
 * Whether an item's place, or which of several changed items it is, is a guess although every item
 * has a position, or the merged list would hold an item too often or too rarely.
 */
function isUncertain({ rows, keys, values, placed }: AlignedList): boolean {
	const before = values[0]!;
	if (sameList(values[2]!, values[1]!)) return false;
	// Several new texts in a row may hide a removal and an addition, so an item between two of them
	// has no certain place, and a change to one of them may be to its neighbour. Formatting hides
	// nothing.
	for (const [branch, other] of [[1, 2] as const, [2, 1] as const]) {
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
		if (uncertain) return true;
	}
	const resized = placed.some((kept) => kept.length !== before.length || kept.includes(undefined));
	const byKey = rows.map(
		(row, branch) => new Map(row.map((child, i) => [keys.get(child)!, values[branch]![i]!])),
	);
	return resized && !balanced(byKey);
}

/** What stands for an element wherever it is: its unique names, and its text if it can move. */
function traces(child: Element, options: XmlMergeOptions): string[] {
	const names = (options.uniqueNames?.(child) ?? []).map((name) => `name ${name}`);
	const text =
		options.allowResize?.(child.parentNode as Element, child) && child.textContent?.trim();
	return text ? [...names, `text ${tag(child)} ${text}`] : names;
}

const isProperties = (node: Element): boolean => /Pr$/u.test(node.localName ?? node.tagName);

/** Whether there is something in `node` but formatting: text, or an element such as a picture. */
function hasContent(node: Element, options: XmlMergeOptions): boolean {
	if (node.textContent?.trim()) return true;
	return elements(node).some((child) => {
		if (isProperties(child)) return false;
		if (elements(child).length) return hasContent(child, options);
		return child.attributes.length > 0 && !options.uniqueNames?.(child).length;
	});
}

/** The words of an item, whatever runs they are split over. */
function itemWords(item: Element): string[] {
	const read = (node: Element): string =>
		elements(node)
			.map((child) => {
				if (isProperties(child)) return '';
				// A tab or a line break, for example.
				const text = elements(child).length ? read(child) : child.textContent || '\n';
				return child.localName === 'p' ? `${text}\n` : text;
			})
			.join('');
	return wordsOf(read(item));
}

/** What a document holds: how often each trace, and how many items each list has. */
function inventory(root: Element, options: XmlMergeOptions) {
	const counts = new Map<string, number>();
	const lists = new Map<string, number[]>();
	const open = [root];
	for (let parent = open.pop(); parent; parent = open.pop()) {
		const sizes = new Map<string, number>();
		for (const child of elements(parent)) {
			open.push(child);
			for (const trace of traces(child, options)) bump(counts, trace);
			if (options.allowResize?.(parent, child)) bump(sizes, tag(child));
		}
		for (const [name, size] of sizes) gather(lists, name, size);
	}
	return { counts, lists };
}

/** `guardItems` of {@link XmlMergeOptions}, for the root elements of the base and both versions. */
export function guardItems(roots: readonly Element[], options: XmlMergeOptions): ItemGuard {
	const holds = roots.map((root) => inventory(root, options));
	/** Whether a version may have more items of a kind in some list than the base. */
	const grown = holds.map(({ lists }) => (name: string) => {
		const [sizes, before] = [lists.get(name) ?? [], holds[0]!.lists.get(name) ?? []];
		return sizes.length !== before.length || sizes.some((size, at) => size > before[at]!);
	});
	/** The kinds of item of which a version has a new text: one that both took out, perhaps. */
	const rewritten = new Set(
		holds.flatMap(({ counts }) =>
			[...counts.keys()]
				.filter((trace) => trace.startsWith('text ') && !holds[0]!.counts.has(trace))
				.map((trace) => trace.split(' ')[1]!),
		),
	);
	/**
	 * How many items without a key and of those kinds `node` has, not inside one another. One
	 * without content does not count: Word keeps an empty paragraph where the last one of a cell went.
	 */
	const loose = (node: Element | undefined): number =>
		(node ? elements(node) : []).reduce(
			(sum, child) =>
				sum +
				(!options.allowResize?.(node!, child)
					? loose(child)
					: Number(
							rewritten.has(tag(child)) &&
								!options.keyElement?.(child, node!) &&
								hasContent(child, options),
						)),
			0,
		);
	const isItem = (node: Element) =>
		node.parentNode?.nodeType === 1 && options.allowResize?.(node.parentNode as Element, node);
	return {
		unchanged,
		isUncertain,
		checkTaken(base, local, remote, isSameChange, report) {
			// An item itself taken out by both is checked with its list.
			const inList = !local && base && options.allowResize?.(base.parentNode as Element, base);
			if (isSameChange && rewritten.size && !inList && loose(local) < loose(base)) report();
			if (
				base &&
				isItem(base) &&
				local &&
				remote &&
				rewritten.has(tag(base)) &&
				hasContent(base, options) &&
				!hasContent(local, options) &&
				!hasContent(remote, options)
			)
				report();
		},
		isMisplaced(base, lists, maps) {
			const children = lists.flat();
			return [...new Set(children.map(tag))].some((name) => {
				const sample = children.find((child) => tag(child) === name)!;
				if (!options.allowResize?.(base, sample)) return false;
				const keyed = (key: string) => key.startsWith(`${name}@`);
				const keys = maps.map((map) =>
					[...map].flatMap(([key, child]) => (tag(child) === name ? [key] : [])),
				);
				return mayMisplace(
					keys,
					(version, key, added, lost) =>
						added.some((other) => !keyed(key) || !keyed(other)) ||
						traces(maps[0]!.get(key)!, options).some(
							(trace) => holds[version]!.counts.get(trace)! >= holds[0]!.counts.get(trace)!,
						) ||
						(!keyed(key) && ((lost && rewritten.has(name)) || grown[version]!(name))),
				);
			});
		},
		// A word can be split over runs, of which each changed another.
		hasNewWord(versions, merged) {
			if (!isItem(versions[0]!)) return false;
			const known = new Set(versions.flatMap(itemWords));
			return itemWords(merged).some((word) => !known.has(word));
		},
		// A paragraph both moved, into different cells for example, would be there twice.
		isDoubled(root) {
			return [...inventory(root, options).counts].some(([trace, count]) => {
				const [before, left, right] = holds.map(({ counts }) => counts.get(trace) ?? 0);
				const named = trace.startsWith('name ');
				// In neither version: the words of an item both edited, put together where it is, or a
				// name that was settled.
				if (!left && !right && (!named || count === 1)) return false;
				const both = named ? 0 : left! + right! - before!;
				return count > Math.max(left!, right!, both);
			});
		},
	};
}
