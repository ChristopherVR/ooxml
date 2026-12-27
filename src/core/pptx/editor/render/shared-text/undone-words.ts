/** undone-words.ts: an undo or redo writes the words it brings back again; which they stand for. */
import { keyOf } from './text-page';
import {
	type Range,
	rangesOf,
	type Unit,
	type Word,
	wordsAt,
	type YId,
	type YText,
} from './text-units';
import { goneAround, goneFrom, type WordChanges } from './word-changes';

/** The letters that each one that Yjs brought back was before. */
function sourcesOf(text: YText): Map<string, YId> {
	const sources = new Map<string, YId>();
	for (let item = text._start; item; item = item.right) {
		const { redone, id } = item;
		const length = redone ? item.length : 0;
		for (let at = 0; at < length; at++) {
			sources.set(keyOf({ client: redone!.client, clock: redone!.clock + at }), {
				client: id.client,
				clock: id.clock + at,
			});
		}
	}
	return sources;
}

export interface UndoneWords extends Pick<WordChanges, 'deleted' | 'joined'> {
	readonly words: readonly { readonly range: Range; readonly targets: readonly Range[] }[];
}

export function undoneWords(text: YText, units: readonly Unit[]): UndoneWords {
	const sources = sourcesOf(text);
	const [before, alive]: number[][] = [[], []];
	units.forEach((unit, place) => {
		if (unit.isGone || (unit.alive && !unit.isNew)) {
			before!.push(place);
		}
		if (unit.alive) {
			alive!.push(place);
		}
	});
	const wordOf = new Map(
		wordsAt(units, before!).flatMap((word) => word.at.map((place) => [place, word] as const)),
	);
	const replaced = new Set<Word>();
	const words: { range: Range; targets: readonly Range[] }[] = [];
	for (const word of wordsAt(units, alive!)) {
		const back = word.at.map((place) => units[place]!).filter(({ isNew }) => isNew);
		const from = back.flatMap((unit) => sources.get(keyOf(unit)) ?? []);
		if (from.length === 0) {
			continue;
		}
		// What it took back comes first: whoever lost against that has lost for good.
		const gone = goneAround(units, word, wordOf, replaced);
		gone.forEach((item) => replaced.add(item));
		const targets = [
			...rangesOf(gone.flatMap(({ at }) => at.map((place) => units[place]!))),
			...rangesOf(from),
		];
		words.push(...rangesOf(back).map((range) => ({ range, targets })));
	}
	return { words, ...goneFrom(units, wordOf, replaced) };
}
