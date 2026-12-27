/**
 * words-ahead.ts: letters that somebody is typing in front of a word.
 *
 * Most often they become another word: "big " in front of "world". Until that person is done, nobody
 * takes "bigworld" for one word, or a change to "world" would count as one to what is being typed.
 */
import { isLetter, isWithin, shareLetters, type Unit, type YId } from './text-units';
import type { WordNote } from './word-notes';

/** Longer than any word that is typed. */
const MAX_TYPED = 200;

/** The place of each such letter, with the note about the word it stands in front of. */
export function lettersAhead(
	units: readonly Unit[],
	notes: readonly WordNote[],
): ReadonlyMap<number, WordNote> {
	const found = new Map<number, WordNote>();
	const open = notes.filter(({ kind }) => kind === 'typing');
	if (open.length === 0) {
		return found;
	}
	const written = notes.filter(
		({ kind, length }) => kind !== 'typing' && kind !== 'edge' && length > 0,
	);
	units.forEach((first, start) => {
		const note = open.find(({ client, clock }) => client === first.client && clock === first.clock);
		if (!note) {
			return;
		}
		for (let place = start; place < start + MAX_TYPED && units[place]; place++) {
			const unit = units[place]!;
			if (unit.alive && !isLetter(unit)) {
				return;
			}
			if (unit.client === note.client && !written.some((item) => isWithin(item, unit))) {
				found.set(place, note);
			}
		}
	});
	return found;
}

/** The letters of words that somebody is still changing, each with the note about its word. */
export function lettersOpen(
	units: readonly Unit[],
	notes: readonly WordNote[],
): ReadonlyMap<number, WordNote> {
	const found = new Map<number, WordNote>();
	const open = notes.filter(({ kind }) => kind === 'changing');
	(open.length > 0 ? units : []).forEach((unit, place) => {
		const note = open.find((item) => isWithin(item, unit));
		if (note) {
			found.set(place, note);
		}
	});
	return found;
}

/** Whether a letter with this note only stood in front of the word that `changed` is about. */
export const isAheadOf = (ahead: WordNote | undefined, changed: WordNote): boolean =>
	ahead !== undefined &&
	(shareLetters(changed.targets, ahead.targets) ||
		!changed.targets.some(({ client }) => client === ahead.client));

/** The places where a word starts although the letters before it are not a word's end. */
export function wordStarts(
	units: readonly Unit[],
	notes: readonly WordNote[],
	members: ReadonlySet<number>,
	gaps: ReadonlySet<string> = new Set(),
): Set<number> {
	const starts = new Set<number>();
	const ahead = lettersAhead(units, notes);
	const open = lettersOpen(units, notes);
	// The text as it was, and as it is: what was just written between two letters is not in both.
	let [was, is] = [-1, -1];
	const check = (from: number, place: number): void => {
		const note = ahead.get(from);
		// What this page just wrote next to something it wrote there on purpose.
		const isNew = units[from]?.isNew || units[place]!.isNew;
		if (
			(note && note !== ahead.get(place)) ||
			// Nobody else's letters are part of a word that is not written yet.
			(from >= 0 && open.get(from) !== open.get(place)) ||
			(!isNew && metUnaware(units, from, place, { notes, members, gaps }))
		) {
			starts.add(place);
		}
	};
	units.forEach(({ alive, isGone, isNew, client }, place) => {
		// The letter before it was taken out just now, so it does not start a word.
		const isRest = was > is && isLetter(units[was]) && units[was]!.client === client;
		if (isGone || (alive && !isNew)) {
			check(was, place);
			was = place;
		}
		if (alive) {
			if (!isRest) {
				check(is, place);
			}
			is = place;
		}
	});
	return starts;
}

interface MetContext {
	readonly notes: readonly WordNote[];
	readonly members: ReadonlySet<number>;
	readonly gaps: ReadonlySet<string>;
}

/**
 * Whether the letters at `from` and `place` are of two people who wrote there at the same moment.
 * `gaps`: spaces and the like that are gone, which Yjs does not remember to have been one.
 */
export function metUnaware(
	units: readonly Unit[],
	from: number,
	place: number,
	{ notes, members, gaps }: MetContext,
): boolean {
	const [last, unit] = [units[from], units[place]!];
	return (
		last !== undefined &&
		last.client !== unit.client &&
		members.has(last.client) &&
		members.has(unit.client) &&
		isLetter(last) &&
		isLetter(unit) &&
		// Whoever wrote one of them next to the other knew what it would make.
		!(
			unit.origin &&
			isIn(unit.origin, units, place, -1, last.client, gaps) &&
			!isReplaced(unit.origin, unit, notes)
		) &&
		!knewNext(units, from, unit, notes, gaps)
	);
}

/** Whether the word that ends at `from` was begun next to that of `unit`: the rest only went on. */
function knewNext(
	units: readonly Unit[],
	from: number,
	unit: Unit,
	notes: readonly WordNote[],
	gaps: ReadonlySet<string>,
): boolean {
	const { client } = units[from]!;
	let first = from;
	for (let place = from - 1; units[place]; place--) {
		const item = units[place]!;
		if (item.alive && (item.client !== client || !isLetter(item))) {
			break;
		}
		if (item.alive && item.clock < units[first]!.clock) {
			first = place;
		}
	}
	const { rightOrigin } = units[first]!;
	return (
		rightOrigin !== null &&
		isIn(rightOrigin, units, from, 1, unit.client, gaps) &&
		!isReplaced(rightOrigin, units[first]!, notes)
	);
}

/** Whether `id` is no letter next to `unit`, but one of the word that it was written in the place of. */
const isReplaced = (id: YId, unit: Unit, notes: readonly WordNote[]): boolean =>
	notes.some(
		(note) =>
			note.length > 0 && isWithin(note, unit) && note.targets.some((range) => isWithin(range, id)),
	);

/** Whether `id` is a letter of `client` in the word next to `place`. */
function isIn(
	id: YId,
	units: readonly Unit[],
	from: number,
	step: number,
	client: number,
	gaps: ReadonlySet<string>,
): boolean {
	// Behind a break is the mark where its format ends, which looks like a letter once it is gone.
	const isGap = [id.clock, id.clock - 1].some((clock) => gaps.has(`${id.client}.${clock}`));
	if (id.client !== client || isGap) {
		return false;
	}
	let isFound = false;
	for (let place = from + step; units[place]; place += step) {
		const unit = units[place]!;
		if (unit.alive && (unit.client !== client || !isLetter(unit))) {
			return false;
		}
		isFound ||= unit.client === id.client && unit.clock === id.clock;
		if (isFound && unit.alive) {
			return true;
		}
		// The mark of a paragraph end that is gone looks like a letter that is gone.
		if (isFound && gaps.has(`${unit.client}.${unit.clock}`)) {
			return false;
		}
	}
	return isFound;
}
