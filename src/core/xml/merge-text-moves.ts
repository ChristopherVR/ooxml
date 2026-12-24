// Whether the text at an overlap may also be somewhere else in one of the versions: one that moved a
// paragraph, or split one in two or joined two. A choice at one place would then lose or double it.
import { wordsOf } from '../text/words';
import { bump, tag } from './merge-sequence';

interface ItemText {
	count: number;
	words: ReadonlySet<string>;
}
type Items = ReadonlyMap<string, ItemText>;

const wordSet = (text: string): ReadonlySet<string> => new Set(wordsOf(text.toLowerCase()));
const shared = (a: ReadonlySet<string>, b: ReadonlySet<string>) =>
	[...a].filter((word) => b.has(word)).length;

/** Whether two texts share at least half of the words of either: one may be the other, edited. */
const resembles = (a: ReadonlySet<string>, b: ReadonlySet<string>) => {
	const same = shared(a, b);
	return same > 0 && same * 2 >= Math.min(a.size, b.size);
};

/** The moves of text between the places of a part, for the roots of the base and both versions. */
export function textMoves(
	roots: readonly Element[],
	read: (element: Element) => string,
	namesOf: (element: Element) => readonly string[] = () => [],
) {
	const allNames = (root: Element) =>
		new Set([root, ...Array.from(root.getElementsByTagName('*'))].flatMap(namesOf));
	const names = new Map<number, ReadonlySet<string>>();
	const lists = new Map<string, Items>();
	/** The texts of the items of one kind in a version. */
	const itemsOf = (version: number, name: string): Items => {
		const key = `${version} ${name}`;
		const known = lists.get(key);
		if (known) return known;
		const found = new Map<string, ItemText>();
		for (const node of Array.from(roots[version]!.getElementsByTagName('*'))) {
			const text = tag(node) === name && read(node).trim();
			if (!text) continue;
			const item = found.get(text);
			if (item) item.count++;
			else found.set(text, { count: 1, words: wordSet(text) });
		}
		lists.set(key, found);
		return found;
	};
	const totals: (ReadonlyMap<string, number> | undefined)[] = [];
	/** How often a version has a word, anywhere in the part. */
	const total = (version: number, word: string) => {
		let counts = totals[version];
		if (!counts) {
			const own = new Map<string, number>();
			for (const unit of wordsOf(read(roots[version]!).toLowerCase())) bump(own, unit);
			totals[version] = counts = own;
		}
		return counts.get(word) ?? 0;
	};
	/** Whether `words`, all in one item of `from`, make up an item that `to` does not have as often. */
	const hasItem = (
		from: Items,
		to: Items,
		all: ReadonlySet<string>,
		moved: ReadonlySet<string>,
		except: string,
	) =>
		[...from].some(
			([text, { count, words }]) =>
				text !== except &&
				(to.get(text)?.count ?? 0) < count &&
				[...words].every((word) => all.has(word)) &&
				shared(words, moved) > 0,
		);
	return {
		/** Whether an item of the base that `version` left out may be elsewhere in that version. */
		isElsewhere(item: Element, version: number, isUnnamed: boolean): boolean {
			const known = names.get(version) ?? allNames(roots[version]!);
			names.set(version, known);
			if ([...allNames(item)].some((name) => known.has(name))) return true;
			const text = read(item).trim();
			const words = wordSet(text);
			// Without words, only its identity can tell that it is really gone.
			if (!words.size) return isUnnamed;
			const [own, before] = [itemsOf(version, tag(item)), itemsOf(0, tag(item))];
			if ((own.get(text)?.count ?? 0) >= (before.get(text)?.count ?? 0)) return true;
			return [...own].some(([other, entry]) => !before.has(other) && resembles(words, entry.words));
		},
		/** Whether an item that `version` added may be one of the base. */
		isFromBase(item: Element, version: number): boolean {
			const text = read(item).trim();
			const words = wordSet(text);
			if (!words.size) return true;
			const [own, before] = [itemsOf(version, tag(item)), itemsOf(0, tag(item))];
			if (before.has(text)) return true;
			return [...before].some(
				([other, entry]) =>
					(own.get(other)?.count ?? 0) < entry.count && resembles(words, entry.words),
			);
		},
		/**
		 * Whether a version moved text into or out of an item that both changed. Taking the other
		 * version there would lose what came from an item that is gone, or double what went to one.
		 */
		isShared(base: Element, versions: readonly Element[]): boolean {
			const text = read(base).trim();
			const before = wordSet(text);
			return versions.some((item, branch) => {
				const version = branch + 1;
				const ownText = read(item).trim();
				const own = wordSet(ownText);
				const lost = [...before].filter((word) => !own.has(word));
				const gained = [...own].filter((word) => !before.has(word));
				// The version has a word it took out here as often as before: it is somewhere else now.
				const out = new Set(lost.filter((word) => total(version, word) >= total(0, word)));
				const into = new Set(gained.filter((word) => total(version, word) <= total(0, word)));
				if (!out.size && !into.size) return false;
				if (out.size && out.size * 2 >= lost.length) return true;
				if (into.size && into.size * 2 >= gained.length) return true;
				const [old, now] = [itemsOf(0, tag(base)), itemsOf(version, tag(base))];
				return hasItem(now, old, before, out, ownText) || hasItem(old, now, own, into, text);
			});
		},
	};
}
