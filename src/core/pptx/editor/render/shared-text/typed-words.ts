/**
 * typed-words.ts: a word stays one while it is being typed, whatever others do around it.
 *
 * Only the page that types puts its own letters back or moves them, so that happens once.
 */
import { forget, indexAt, insertParts, keyOf, sliceOf, type TextPage } from './text-page';
import {
	isLetter,
	isSpaced,
	isWithin,
	type Unit,
	wordsAt,
	type YText,
	type YTransaction,
} from './text-units';
import { openVersions } from './missing-spaces';
import { isOneWord, type WordNote } from './word-notes';
import { wordConflicts } from './word-conflicts';
import { isAheadOf, lettersAhead, wordStarts } from './words-ahead';

const MAX_FOLLOWED = 2000;

/** Whether the next living letter from `from` on is of another word, or was until a moment ago. */
function isParted(units: readonly Unit[], from: number, step: number, own: number): boolean {
	let isGone = false;
	let place = from + step;
	for (; units[place] && !units[place]!.alive; place += step) {
		isGone ||= units[place]!.isGone && !isLetter(units[place]);
	}
	return isSpaced(units[place]) && (isGone || units[place]!.client !== own);
}

/**
 * Whether what is gone of a word was a word by itself until the break or space next to it went, and
 * nothing was typed in it: whoever took it out meant that one.
 */
function isTakenOutWhole(units: readonly Unit[], at: readonly number[]): boolean {
	const parts: number[][] = [[]];
	at.forEach((place, index) => {
		const between = index > 0 ? units.slice(at[index - 1]! + 1, place) : [];
		if (between.some((unit) => !isLetter(unit))) {
			parts.push([]);
		}
		parts.at(-1)!.push(place);
	});
	return parts.every((part) => new Set(part.map((place) => units[place]!.alive)).size === 1);
}

export class TypedWords {
	readonly #page: TextPage;
	/** The letter each of this page's went on from, where Yjs has it behind deleted ones. */
	readonly #before = new Map<string, string>();

	constructor(page: TextPage) {
		this.#page = page;
	}

	/** Remember what this page just wrote. */
	note(units: readonly Unit[]): void {
		let last: Unit | undefined;
		for (const unit of units) {
			if (!unit.alive) {
				continue;
			}
			const isNext = unit.isNew && isLetter(unit) && isLetter(last) && last!.client === unit.client;
			if (isNext && unit.origin && keyOf(unit.origin) !== keyOf(last!)) {
				this.#before.set(keyOf(unit), keyOf(last!));
			}
			last = unit;
		}
		forget(this.#before, MAX_FOLLOWED);
	}

	/** Put back the letters of a word that somebody deleted while it was being typed: typing stays. */
	restore(textId: string, text: YText, transaction: YTransaction): void {
		const { ids, notes, clientID } = this.#page;
		const noted = notes.of(textId);
		const others = noted.filter(({ client }) => !ids.has(client));
		const units = others.length > 0 ? this.#page.units(text, transaction) : undefined;
		if (!units?.some(({ isGone, client }) => isGone && ids.has(client))) {
			return;
		}
		const before = units.flatMap(({ alive, isNew, isGone }, place) =>
			isGone || (alive && !isNew) ? [place] : [],
		);
		const ahead = lettersAhead(units, noted);
		// One that is changed is theirs, unless it only stood in front of the word they changed.
		const isTakenOut = (place: number, note: WordNote): boolean =>
			note.targets.some((range) => isWithin(range, units[place]!)) &&
			(note.kind === 'deleted' ||
				note.kind === 'joined' ||
				(note.kind === 'changed' && isAheadOf(ahead.get(place), note)));
		const back = new Map<number, string>();
		for (const { at } of wordsAt(
			units,
			before,
			wordStarts(units, noted, notes.members, notes.gaps),
		)) {
			const alive = at.filter((place) => units[place]!.alive);
			if (
				alive.length === 0 ||
				alive.length === at.length ||
				isTakenOutWhole(units, at) ||
				!at.every(
					(place) =>
						ids.has(units[place]!.client) &&
						(units[place]!.alive || others.some((note) => isTakenOut(place, note))),
				)
			) {
				continue;
			}
			const add = (to: number, letters: string): void => {
				back.set(to, (back.get(to) ?? '') + letters);
			};
			// With the space that went with them.
			if (isParted(units, at[0]!, -1, clientID)) {
				add(alive[0]!, ' ');
			}
			for (const place of at) {
				if (!units[place]!.alive) {
					// Right next to the letters that are left: something else may be in its place.
					const to = alive.find((other) => other > place) ?? alive.at(-1)! + 1;
					add(to, units[place]!.char);
				}
			}
			if (isParted(units, at.at(-1)!, 1, clientID)) {
				add(alive.at(-1)! + 1, ' ');
			}
		}
		if (back.size === 0) {
			return;
		}
		this.#page.repair((repair) => {
			for (const [place, letters] of [...back].sort(([a], [b]) => b - a)) {
				const index = indexAt(units, place);
				const { attributes } = sliceOf(text, Math.max(index - 1, 0), index + 1).at(-1) ?? {};
				text.insert(index, letters, { ...attributes });
			}
			this.note(this.#page.units(text, repair) ?? []);
		});
	}

	/**
	 * Somebody wrote where the word ended for them, and that came between its letters: the first
	 * ones move to where the typing goes on.
	 */
	rejoin(textId: string, text: YText, transaction: YTransaction): void {
		const { ids, notes, clientID } = this.#page;
		const units = this.#page.units(text, transaction);
		if (!units?.some(({ alive, isNew }) => alive && isNew)) {
			return;
		}
		const noted = notes.of(textId);
		const alive = units.filter((unit) => unit.alive);
		const isOwn = (unit: Unit | undefined): unit is Unit =>
			unit !== undefined && ids.has(unit.client) && isLetter(unit);
		// Whoever wrote in front of a letter of the word meant to write inside it. A released version
		// only does that: it writes no word again as a whole.
		const isKnown = (last: Unit, unit: Unit, between: readonly Unit[]): boolean => {
			const word = units
				.slice(units.indexOf(last) + 1, units.indexOf(unit) + 1)
				.filter((own) => ids.has(own.client) && !notes.gaps.has(own));
			return between.some(
				({ client, rightOrigin }) =>
					!notes.members.has(client) &&
					rightOrigin &&
					word.some((own) => keyOf(own) === keyOf(rightOrigin)),
			);
		};
		let out: ReadonlySet<number> | undefined;
		// It goes as a whole when the other one's version stays, so all of it has to be where it was.
		const isLosing = (unit: Unit): boolean => {
			out ??= wordConflicts(units, noted, notes).out;
			return out.has(units.indexOf(unit));
		};
		for (let index = alive.length - 1; index > 1; index--) {
			const unit = alive[index]!;
			if (!isOwn(unit) || !unit.origin || !alive[index - 1]!.isNew) {
				continue;
			}
			let end = index - 1;
			while (alive[end]?.isNew && !ids.has(alive[end]!.client)) {
				end--;
			}
			const last = alive[end];
			if (
				end === index - 1 ||
				!isOwn(last) ||
				isKnown(last, unit, alive.slice(end + 1, index)) ||
				!(
					keyOf(unit.origin) === keyOf(last) ||
					this.#before.get(keyOf(unit)) === keyOf(last) ||
					isOneWord(noted, last, unit)
				) ||
				isLosing(unit)
			) {
				continue;
			}
			let start = end;
			while (
				isOwn(alive[start - 1]) ||
				(alive[start - 1] && isOneWord(noted, alive[start - 1]!, alive[start]!))
			) {
				start--;
			}
			// Of two versions of one word, only one stays.
			const isUndecided = openVersions(units, noted)(
				units.indexOf(alive[index - 1]!),
				units.indexOf(unit),
			);
			this.#page.repair((repair) => {
				const parts = sliceOf(text, start, end + 1);
				const note = noted.find((item) => item.length > 0 && isWithin(item, alive[start]!));
				let to = index;
				if (!isUndecided && isSpaced(alive[index - 1]) && isSpaced(last)) {
					text.insert(to++, ' ', { ...parts.at(-1)!.attributes });
				}
				const clock = this.#page.clock();
				insertParts(text, to, parts);
				if (note) {
					const length = this.#page.clock() - clock;
					notes.add(textId, { ...note, client: clientID, clock, length });
				}
				text.delete(start, end + 1 - start);
				this.note(this.#page.units(text, repair) ?? []);
			});
			return;
		}
	}
}
