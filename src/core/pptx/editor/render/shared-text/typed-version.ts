/**
 * typed-version.ts: the word this page is changing letter by letter, until it is done with it.
 *
 * Two people who type 150 and 725 in the place of one number find out about each other after the
 * first letters. Were one of the two taken out right then, that person's other letters would go
 * into the number that stays. So both stand there until the one that has to go is written.
 */
import type { TextPage } from './text-page';
import {
	isLetter,
	isWithin,
	type Range,
	type Unit,
	unitsOf,
	wordsAt,
	type YText,
} from './text-units';

/** Nothing more comes. */
const DELAY = 1500;
/** Clocks set aside for the letters still to come: far more than a word has. */
const MAX_OPEN = 300;

interface Open {
	readonly textId: string;
	readonly text: YText;
	/** Where its letters are: another one for what is typed after a repair. */
	readonly ranges: readonly Range[];
	readonly targets: readonly Range[];
	readonly timer: ReturnType<typeof setTimeout>;
	/** This page took all its letters out again, to type others. */
	readonly isEmpty: boolean;
}

/**
 * The clock of the last letter of the word that was begun with `range`. What was typed in front of
 * it or behind it, and now has a space between, is another word.
 */
function lastOf(units: readonly Unit[], range: Range): number {
	const alive = units.flatMap((unit, place) => (unit.alive ? [place] : []));
	let [first, last] = [Infinity, range.clock];
	for (const { at } of wordsAt(units, alive)) {
		const own = at
			.map((place) => units[place]!)
			.filter((unit) => !unit.isNew && isWithin(range, unit));
		const clocks = own.map(({ clock }) => clock);
		const start = Math.min(...clocks);
		if (start < first) {
			[first, last] = [start, Math.max(...clocks)];
		}
	}
	return last;
}

/** What joins the parts of a word, and the signs and units of a number (`wordUnits`). */
const JOINT =
	/^['\u2019.,:/@&+\-\u00b1\u2010\u2011\u2013\u2212\u2044%\uff05\u2030\u2031\u00b0\p{Sc}]$/u;

const isPart = (unit: Unit): boolean => isLetter(unit) || JOINT.test(unit.char);

export class TypedVersion {
	readonly #page: TextPage;
	readonly #onDone: () => void;
	#open: Open | undefined;

	constructor(page: TextPage, onDone: () => void) {
		this.#page = page;
		this.#onDone = onDone;
	}

	get text(): { readonly textId: string; readonly text: YText } | undefined {
		return this.#open;
	}

	#timer(): Open['timer'] {
		const timer = setTimeout(this.#onDone, DELAY);
		(timer as { unref?: () => void }).unref?.();
		return timer;
	}

	/** The letters from `clock` on stand for `targets`. Inside a transaction. */
	start(textId: string, text: YText, clock: number, targets: readonly Range[]): void {
		this.finish();
		const ranges = [this.#note(textId, clock, targets)];
		this.#open = { textId, text, ranges, targets, timer: this.#timer(), isEmpty: false };
	}

	#note(textId: string, clock: number, targets: readonly Range[], length = MAX_OPEN): Range {
		const range = { client: this.#page.clientID, clock, length };
		this.#page.notes.add(textId, { kind: 'changing', ...range, targets });
		return range;
	}

	/** This page wrote something else since `clock`, to set a text right. Inside a transaction. */
	skip(clock: number): void {
		const open = this.#open;
		if (open) {
			const { ranges, targets, textId } = open;
			const last = ranges.at(-1)!;
			const closed = this.#note(textId, last.clock, targets, Math.max(clock - last.clock, 1));
			const next = this.#note(textId, this.#page.clock(), targets);
			this.#open = { ...open, ranges: [...ranges.slice(0, -1), closed, next] };
		}
	}

	/** Whether all that was just done is one more letter of it, or one less. */
	follow(textId: string, units: readonly Unit[]): boolean {
		const open = this.#open;
		if (open?.textId !== textId) {
			return false;
		}
		const isOf = (unit: Unit | undefined): boolean =>
			unit !== undefined && open.ranges.some((range) => isWithin(range, unit));
		if (
			!open.isEmpty &&
			!units.some((unit) => isOf(unit) && !unit.isNew && (unit.alive || unit.isGone))
		) {
			// Somebody else took it out.
			return false;
		}
		const touches = (from: number, step: number): boolean => {
			for (let place = from + step; units[place]; place += step) {
				const unit = units[place]!;
				if (isOf(unit) && !unit.isNew) {
					return true;
				}
				// Of another version of the word, that came between.
				if (unit.alive && !isPart(unit)) {
					return false;
				}
			}
			return false;
		};
		const isMore = units.every((unit, place) =>
			unit.isNew && unit.alive
				? isPart(unit) && isOf(unit) && (touches(place, -1) || touches(place, 1))
				: !unit.isGone || isOf(unit),
		);
		if (isMore) {
			clearTimeout(open.timer);
			const isEmpty = !units.some((unit) => unit.alive && isOf(unit));
			this.#open = { ...open, isEmpty, timer: this.#timer() };
		}
		return isMore;
	}

	/** It is written, without what the transaction of `units` put in. Inside a transaction. */
	finish(units?: readonly Unit[]): void {
		const open = this.#open;
		if (!open) {
			return;
		}
		clearTimeout(open.timer);
		this.#open = undefined;
		const { ranges, targets, text, textId } = open;
		const { notes, clientID } = this.#page;
		const range = ranges.at(-1)!;
		// Where a repair cut it, or put its first letters again (`TypedWords.rejoin`).
		for (const note of notes.of(textId)) {
			if (note.kind === 'changing' && note.client === clientID && note.clock !== range.clock) {
				notes.add(textId, { ...note, kind: 'changed' });
			}
		}
		const length = lastOf(units ?? unitsOf(text) ?? [], range) + 1 - range.clock;
		notes.add(textId, { kind: 'changed', ...range, length, targets });
	}
}
