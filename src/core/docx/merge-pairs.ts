// Which entry of a saved file (a note, comment or list) is which of the opened one, when what they
// say does not tell: several say the same, or one was edited. Then the text that refers to them does.

/** The entries of one version that the text refers to, in its order. */
export interface TextRefs {
	/** The paragraph that refers to each, or '' when other paragraphs have the same text. */
	order: ReadonlyMap<string, string>;
	/** All paragraphs whose text no other one has. */
	paragraphs: ReadonlySet<string>;
}
/** The text of a saved file, and that of the opened one. */
export type TextPair = readonly [own: TextRefs, opened: TextRefs];

/** Whether two entries are in different paragraphs, one of which the other file has as well. */
export function isElsewhere([own, opened]: TextPair, id: string, other: string): boolean {
	const [place, was] = [own.order.get(id), opened.order.get(other)];
	if (!place || !was || place === was) return false;
	return opened.paragraphs.has(place) || own.paragraphs.has(was);
}

/** The entries paired before and after each entry in the text, by `nameOf` a paired one. */
function gapsOf(
	order: ReadonlyMap<string, string>,
	nameOf: (id: string) => string | undefined,
): Map<string, string> {
	const ids = [...order.keys()];
	const before = new Map<string, string>();
	let last = '';
	for (const id of ids) {
		before.set(id, last);
		last = nameOf(id) ?? last;
	}
	last = '';
	const gaps = new Map<string, string>();
	for (const id of ids.reverse()) {
		gaps.set(id, `${before.get(id)}\n${last}`);
		last = nameOf(id) ?? last;
	}
	return gaps;
}

/**
 * Whether the program that saved a file left the ids as they were. One that numbers the entries anew
 * leaves no gap, and gives them the order of the text. `first` is the lowest id for one with text.
 */
export function keepsIds(
	{ order }: TextRefs,
	pairs: ReadonlyMap<string, string>,
	first: number,
): boolean {
	const ids = [...order.keys()];
	const isNumbered = ids.every((id, at) => Number(id) === Number(ids[0]) + at);
	const isKnown = ids.every((id) => (pairs.get(id) ?? id) === id);
	return isKnown && (!isNumbered || Number(ids[0]) > first);
}

/**
 * Pairs `own` entries of a saved file with `opened` ones of the file it was, as far as the text
 * settles that. The paragraph counts, and between the same neighbours the order, where there are as
 * many entries in both files and what they say (`says`) does not speak against it. All others stay
 * open. `pairs` has the opened entry of each saved one that is known, and gets the new ones.
 */
export function pairByText(
	pairs: Map<string, string>,
	text: TextPair,
	candidates: readonly [own: Iterable<string>, opened: Iterable<string>],
	says: readonly [own: ReadonlyMap<string, string>, opened: ReadonlyMap<string, string>],
	by: 'id' | 'paragraph' | 'order',
): void {
	const known = new Set(pairs.values());
	const placeOf =
		by === 'paragraph'
			? text.map(({ order }) => order)
			: [
					gapsOf(text[0].order, (id) => pairs.get(id)),
					gapsOf(text[1].order, (id) => (known.has(id) ? id : undefined)),
				];
	const [now, was] = candidates.map((ids, index) => {
		const wanted = new Set(ids);
		const byPlace = new Map<string, string[]>();
		for (const [id, paragraph] of text[index]!.order) {
			if (!wanted.has(id) || (index ? known : pairs).has(id)) continue;
			// It would have been found in its paragraph.
			if (by === 'order' && text[1 - index]!.paragraphs.has(paragraph)) continue;
			const place = placeOf[index]!.get(id);
			if (!place) continue;
			const key = by === 'id' ? `${place}\n${id}` : place;
			const list = byPlace.get(key);
			if (list) list.push(id);
			else byPlace.set(key, [id]);
		}
		return byPlace;
	});
	for (const [place, ids] of now!) {
		const others = was!.get(place);
		if (others?.length !== ids.length) continue;
		const old = new Set(others.map((id) => says[1].get(id)));
		const isMoved = (id: string, at: number) =>
			says[0].get(id) !== says[1].get(others[at]!) && old.has(says[0].get(id));
		if (by !== 'id' && ids.some(isMoved)) continue;
		for (const [at, id] of ids.entries()) pairs.set(id, others[at]!);
	}
}
