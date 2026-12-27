/** missing-spaces.ts: words of two people that came together, although nobody meant one word. */
import { isLetter, isWithin, shareLetters, type Unit } from './text-units';
import { isOneWord, type WordNote } from './word-notes';
import { versionsOf } from './word-versions';
import { lettersAhead, lettersOpen, metUnaware } from './words-ahead';

export interface SpaceContext {
	/** This page's ids. */
	readonly ids: ReadonlySet<number>;
	readonly members: ReadonlySet<number>;
	/** The letters that are about to go. */
	readonly out: ReadonlySet<number>;
	readonly notes: readonly WordNote[];
	readonly gaps: ReadonlySet<string>;
}

/** Tells of two letters whether they are of two versions of one word, of which one is not written yet. */
function openVersions(
	units: readonly Unit[],
	notes: readonly WordNote[],
): (a: number, b: number) => boolean {
	const open = lettersOpen(units, notes);
	if (open.size === 0) {
		return () => false;
	}
	const versions = versionsOf(notes.filter(({ kind }) => kind !== 'edge' && kind !== 'typing'));
	const at = (place: number) => versions.find(({ note }) => isWithin(note, units[place]!));
	return (a, b) => {
		const [one, other] = open.has(a) || open.has(b) ? [at(a), at(b)] : [];
		return one !== undefined && other !== undefined && shareLetters(one.roots, other.roots);
	};
}

/**
 * Where words of two people came together, because each wrote theirs at the same place or because
 * somebody deleted what was between them: the places in front of which this page puts a space. Only
 * the page of one of the two does so.
 */
export function missingSpaces(
	units: readonly Unit[],
	{ ids: own, members, out, notes, gaps }: SpaceContext,
): number[] {
	const deleted = notes.filter(({ kind }) => kind === 'deleted');
	const ahead = lettersAhead(units, notes);
	const isUndecided = openVersions(units, notes);
	const found: number[] = [];
	let before = -1;
	units.forEach((unit, place) => {
		if (!unit.alive || out.has(place)) {
			return;
		}
		const from = before;
		const last = units[from];
		before = place;
		if (!isLetter(last) || !isLetter(unit)) {
			return;
		}
		const isOwn = own.has(unit.client);
		const gone = units
			.slice(from + 1, place)
			.filter((item) => item.isGone && item.char !== '' && !isLetter(item));
		if (
			(gone.length === 0 && isOwn === own.has(last!.client)) ||
			// Somebody is about to type one, or will say that it is one word.
			ahead.has(from) ||
			isUndecided(from, place) ||
			isOneWord(notes, last!, unit)
		) {
			return;
		}
		const deletersOf = (items: readonly Unit[]): Set<number> =>
			new Set(
				deleted
					.filter(({ targets }) =>
						items.some((item) => targets.some((range) => range.isGap && isWithin(range, item))),
					)
					.map(({ client }) => client),
			);
		// Only right when it happens: what this page writes later is written next to what is there.
		const isPutBack = isOwn && own.has(last!.client) && (unit.isNew || last!.isNew);
		const isDeletedBetween =
			!isPutBack &&
			(isOwn || (own.has(last!.client) && !members.has(unit.client))) &&
			[...deletersOf(gone)].some((client) => !own.has(client));
		// Two people deleted the same word, each with the space on another side of it.
		const deleters = deletersOf(gone.length > 0 ? units.slice(from + 1, place) : []);
		const isDeletedTwice = !isPutBack && deleters.size > 1 && own.has(Math.min(...deleters));
		// The one before, who may be typing still, but for a space that this one took out: above.
		const isCut = (): boolean =>
			deleted.some(
				({ client, clock, targets }) =>
					client === last!.client &&
					clock > last!.clock &&
					units
						.slice(from + 1, place)
						.some((item) => targets.some((range) => range.isGap && isWithin(range, item))),
			);
		const isUnknown =
			!isOwn &&
			own.has(last!.client) &&
			metUnaware(units, from, place, { notes, members, gaps }) &&
			!isCut();
		if (isDeletedBetween || isDeletedTwice || isUnknown) {
			found.push(place);
		}
	});
	return found;
}
