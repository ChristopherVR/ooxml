// The ids that the notes, comments or lists of a saved Word file get before a merge: that of the
// entry of the opened file which each one is, and an id of its own for a new one.
import { type TextRefs, isElsewhere, keepsIds, pairByText } from './merge-pairs';

/** Starts the identity of a separator: a part has one of each type, whatever its id. */
export const SEPARATOR = 'separator ';

/** What a version has of one kind: the identity of each entry, and where the text refers to it. */
export interface EntryList {
	entries: ReadonlyMap<string, string>;
	text: TextRefs;
	/** The place of the reference in its paragraph, where that is certain. */
	spots: ReadonlyMap<string, string>;
}
/** The new ids of the entries of one version: those of the base, and unused ones for new entries. */
export function newIds(
	kind: { isText?: boolean },
	{ entries: base, text: opened }: EntryList,
	{ entries: own, text, spots }: EntryList,
	taken: Map<string, string>,
): Map<string, string> {
	const ids = new Map<string, string>();
	const groups = new Map<string, [own: string[], base: string[]]>();
	for (const [at, list] of [own, base].entries())
		for (const [id, key] of list) {
			if (!groups.has(key)) groups.set(key, [[], []]);
			groups.get(key)![at]!.push(id);
		}
	const isText = (key: string) => !key.startsWith(SEPARATOR);
	// It says that it is something else.
	const isKnown = (key: string) =>
		kind.isText === true && (key.startsWith('paragraph ') || !isText(key));
	const left = new Set(base.keys());
	const pair = (id: string, to: string | undefined) => {
		if (to === undefined || ids.has(id) || !left.has(to)) return;
		ids.set(id, to);
		left.delete(to);
	};
	/** Entries that alone have their identity in both files. */
	const pairSame = (isWanted: (key: string) => boolean): void => {
		for (const [key, [[id, ...more], [was, ...others]]] of groups) {
			if (id === undefined || was === undefined || more.length || others.length) continue;
			const isCertain = !kind.isText || isKnown(key) || !isElsewhere([text, opened], id, was);
			if (isWanted(key) && isCertain) pair(id, was);
		}
	};
	pairSame((key) => !kind.isText || isKnown(key));
	const lines = [...own].flatMap(([id, key]) => (isText(key) ? [] : [Number(id)]));
	const isKept = keepsIds(text, ids, Math.max(0, ...lines) + 1);
	const pairInText = (
		now: readonly string[],
		was: readonly string[],
		by: 'id' | 'paragraph' | 'order',
	): void => {
		pairByText(ids, [text, opened], [now, was], [own, base], by);
		for (const id of now) if (ids.has(id)) left.delete(ids.get(id)!);
	};
	if (kind.isText) {
		// Notes that say the same, and edited ones.
		const changed = [...own].flatMap(([id, key]) =>
			ids.has(id) || (isKnown(key) && !groups.get(key)![1].length) ? [] : [id],
		);
		const old = [...left].filter((id) => isText(base.get(id)!));
		pairInText(changed, old, isKept ? 'id' : 'paragraph');
		pairSame(() => true);
		if (!isKept) pairInText(changed, old, 'order');
		// Nothing tells apart the notes that no text refers to, and nothing needs to.
		const isLoose = (id: string) => !text.order.has(id) && !opened.order.has(id);
		for (const id of changed)
			if (left.has(id) && isText(base.get(id)!) && isLoose(id)) pair(id, id);
	} else {
		for (const [key, [now, was]] of groups) {
			if (!was.length || now.every((id) => ids.has(id))) continue;
			// Lists that say the same are numbered anew only when one is gone.
			const isSame = now.length === was.length && now.every((id) => base.get(id) === key);
			if (!isSame)
				for (const by of isKept ? (['id'] as const) : (['paragraph', 'order'] as const))
					pairInText(now, was, by);
			for (const id of now) if (base.get(id) === key) pair(id, id);
			const free = was.filter((id) => left.has(id)).reverse();
			for (const id of now) if (!ids.has(id)) pair(id, free.pop());
		}
		for (const id of own.keys()) pair(id, id);
	}
	// What the other version added too: a separator, or a note at the same place.
	const nameOf = (id: string, key: string): string | undefined => {
		if (!kind.isText || isKnown(key)) return key;
		const spot = spots.get(id);
		return spot && key + spot;
	};
	const given = new Set(ids.values());
	const added = new Map([...taken].filter(([id]) => !base.has(id)).map(([id, key]) => [key, id]));
	let next = Math.max(0, ...[...taken.keys(), ...own.keys()].map(Number).filter(Number.isFinite));
	for (const [id, key] of own) {
		if (ids.has(id)) continue;
		const name = nameOf(id, key);
		const other = kind.isText && name !== undefined ? added.get(name) : undefined;
		if (other === undefined || given.has(other)) continue;
		ids.set(id, other);
		given.add(other);
	}
	for (const [id, key] of own) {
		if (ids.has(id)) continue;
		const name = nameOf(id, key);
		const isUsed = given.has(id) || (taken.has(id) && taken.get(id) !== name);
		const free = isUsed ? String(++next) : id;
		ids.set(id, free);
		given.add(free);
		taken.set(free, name ?? `new ${free}`);
	}
	return ids;
}
