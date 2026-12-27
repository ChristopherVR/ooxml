/**
 * word-conflicts.ts: which letters of a text go, because two people changed the same word at the
 * same moment and one whole version of it stays.
 *
 * Letters are only ever taken out, never put in again: the second page that finds the same does
 * nothing more. And of any two versions the same one always goes, whatever else a page knows, so
 * two pages that each know a part cannot take out all of them.
 */
import type { GapIds } from './gap-ids';
import { KnownWords } from './known-words';
import { Places } from './letter-places';
import { isLetter, isSpaced, isWithin, overlaps, type Range, type Unit } from './text-units';
import type { WordNote } from './word-notes';
import { compareVersions, type Version, versionsOf } from './word-versions';
import { isAheadOf, lettersAhead } from './words-ahead';

export interface Conflicts {
	/** Places of the letters to take out. */
	readonly out: ReadonlySet<number>;
	/** The people whose word that was, and the note it is about. */
	readonly losers: ReadonlyMap<number, string>;
	/** Whether a version that has to go is still being typed. */
	readonly isOpen: boolean;
}

/** Clocks that are looked up together, and how many of those a range of letters may have. */
const CLOCKS = 128;
const MAX_KEYS = 32;

/** Two ranges with a letter in common have one of these in common. */
function keysOf({ client, clock, length }: Range): string[] {
	const [first, last] = [Math.floor(clock / CLOCKS), Math.floor((clock + length - 1) / CLOCKS)];
	const count = Math.min(Math.max(last - first + 1, 0), MAX_KEYS);
	return Array.from({ length: count }, (_, index) => `${client}.${first + index}`);
}

/** Letters that all the notes of one text together may have looked at, far more than any needs. */
const MAX_STEPS = 5_000_000;

/** What is known of the room (`WordNotes`). */
export interface RoomWords {
	readonly members: ReadonlySet<number>;
	readonly gaps: GapIds;
}

interface Word extends Version {
	readonly at: readonly number[];
}

export function wordConflicts(
	units: readonly Unit[],
	notes: readonly WordNote[],
	room: RoomWords,
): Conflicts {
	if (notes.length === 0) {
		return { out: new Set(), losers: new Map(), isOpen: false };
	}
	return new ConflictSearch(units, notes, room);
}

class ConflictSearch implements Conflicts {
	readonly out = new Set<number>();
	readonly losers = new Map<number, string>();
	isOpen = false;
	readonly #units: readonly Unit[];
	readonly #members: ReadonlySet<number>;
	readonly #gaps: GapIds;
	/** The places of letters that live and of all spaces and the like: what there is to read. */
	readonly #shown: number[] = [];
	/** For each place, how many of those are before it. */
	readonly #before: Uint32Array;
	readonly #places: Places;
	/** The letters that have a note of their own. */
	readonly #written: ReadonlySet<number>;
	readonly #ahead: ReadonlyMap<number, WordNote>;
	#known: KnownWords | undefined;
	#steps = MAX_STEPS;

	constructor(units: readonly Unit[], notes: readonly WordNote[], { members, gaps }: RoomWords) {
		this.#units = units;
		this.#members = members;
		this.#gaps = gaps;
		this.#places = new Places(units);
		this.#before = new Uint32Array(units.length + 1);
		units.forEach((unit, place) => {
			if (unit.alive || this.#isGap(place)) {
				this.#shown.push(place);
			}
			this.#before[place + 1] = this.#shown.length;
		});
		this.#written = new Set(
			notes.flatMap((note) => (note.kind === 'edge' ? [] : this.#places.of(note))),
		);
		this.#ahead = lettersAhead(units, notes);
		for (const word of this.#keepBest(notes)) {
			this.#dropAdded(word);
			this.#dropInside(word);
		}
		for (const note of notes) {
			if (note.kind === 'edge') {
				this.#dropAhead(note);
			}
		}
	}

	/** Places from `from` on, as long as there are any. */
	*#walk(from: number, step: number): Generator<number, void> {
		for (let place = from + step; this.#units[place] && this.#steps > 0; place += step) {
			this.#steps--;
			yield place;
		}
	}

	/** The same without the letters that are gone. */
	*#walkShown(from: number, step: number): Generator<number, void> {
		const first = step > 0 ? this.#before[from + 1]! : this.#before[from]! - 1;
		for (let at = first; this.#shown[at] !== undefined && this.#steps > 0; at += step) {
			this.#steps--;
			yield this.#shown[at]!;
		}
	}

	#placesOf(ranges: readonly Range[]): number[] {
		return ranges.flatMap((range) => this.#places.of(range));
	}

	#lose(place: number, { client, clock }: WordNote): void {
		this.out.add(place);
		this.losers.set(this.#units[place]!.client, `${client}.${clock}`);
	}

	/** The living letters of a version, with what its author added to the word since. */
	#wordAt(note: WordNote, isReplaced: boolean): number[] {
		const all = this.#places.of(note);
		const alive = new Set(all.filter((place) => this.#units[place]!.alive));
		if (all.length === 0) {
			return [];
		}
		// Somebody may have taken the word out while its author went on with it.
		const isGone = alive.size === 0;
		if (isGone && isReplaced) {
			return [];
		}
		const isAdded = (place: number): boolean => {
			const { client, origin, rightOrigin } = this.#units[place]!;
			const ids = [origin, rightOrigin].flatMap((id) => id ?? []);
			return (
				client === note.client &&
				!this.#ahead.has(place) &&
				(!isGone ||
					(!this.#written.has(place) &&
						ids.some((id) => isWithin(note, id)) &&
						!ids.some((id) => id.client !== client && this.#members.has(id.client))))
			);
		};
		const ends = isGone ? all : [...alive];
		// Also between its letters: a word can be changed again inside it.
		for (const [from, step] of [[ends[0]!, -1], ...ends.map((place) => [place, 1])] as const) {
			for (const place of this.#walkShown(from, step)) {
				const unit = this.#units[place]!;
				if (alive.has(place)) {
					continue;
				}
				// Behind a space, also one that is gone, is another word.
				if (!isLetter(unit) || !unit.alive || !isAdded(place)) {
					break;
				}
				alive.add(place);
			}
		}
		return [...alive].sort((a, b) => a - b);
	}

	/** Take out all but one version of each word; returns those that stay. */
	#keepBest(notes: readonly WordNote[]): Word[] {
		const versions = versionsOf(notes);
		// What its author made another word of: nothing beside it belongs to it any more.
		const replaced = new Set(
			versions.flatMap(({ note, path }) =>
				path.filter((item) => item !== note && item.client === note.client),
			),
		);
		const words = versions
			.map((version) => ({
				...version,
				at: this.#wordAt(version.note, replaced.has(version.note)),
			}))
			.filter(({ at }) => at.length > 0)
			.sort(compareVersions);
		const textOf = ({ at }: Word): string => at.map((place) => this.#units[place]!.char).join('');
		const kept: Word[] = [];
		const byRoot = new Map<string, Word[]>();
		for (const word of words) {
			const keys = word.roots.flatMap(keysOf);
			const better = [...new Set(keys.flatMap((key) => byRoot.get(key) ?? []))].find(
				(other) =>
					// Everybody knows their own, and what they made another word of.
					other.note.client !== word.note.client &&
					!other.path.includes(word.note) &&
					!word.path.includes(other.note) &&
					other.roots.some((range) => word.roots.some((root) => overlaps(range, root))),
			);
			if (!better) {
				kept.push(word);
				for (const key of keys) {
					const near = byRoot.get(key);
					if (near) {
						near.push(word);
					} else {
						byRoot.set(key, [word]);
					}
				}
				continue;
			}
			if (word.note.kind === 'changing') {
				// What its author types next would go into the other one.
				this.isOpen = true;
				continue;
			}
			word.at.forEach((place) => this.out.add(place));
			const { kind, client, clock } = word.note;
			if (kind !== 'undone' && textOf(word) !== textOf(better)) {
				this.losers.set(client, `${client}.${clock}`);
			}
		}
		return kept;
	}

	/** Whether the letter was put to the old word by somebody who did not know of the new one. */
	#isStray(place: number, note: WordNote): boolean {
		const { client } = this.#units[place]!;
		return (
			client !== note.client &&
			this.#members.has(client) &&
			!this.#written.has(place) &&
			!isAheadOf(this.#ahead.get(place), note) &&
			!(this.#known ??= new KnownWords(this.#units)).has(this.#units[place]!, note)
		);
	}

	/** Whether it is a space or the like, or was one before it went. */
	#isGap(place: number): boolean {
		const unit = this.#units[place]!;
		return unit.char === '' ? this.#gaps.has(unit) : !isLetter(unit);
	}

	/** Whether it was written behind something that is gone, which may have been a space. */
	#isBehindGap({ origin }: Unit, last: number): boolean {
		const [place] = origin ? this.#places.of({ ...origin, length: 1 }) : [];
		const before = this.#units[place ?? -1];
		return before !== undefined && place! > last && before.char === '';
	}

	/** What goes on right where the old word ended, and is now part of the new one. */
	#dropAdded({ note, at }: Word): void {
		const last = Math.max(-1, ...this.#placesOf(note.targets));
		const added: number[] = [];
		for (const place of last < 0 ? [] : this.#walkShown(last, 1)) {
			const unit = this.#units[place]!;
			if (this.out.has(place)) {
				continue;
			}
			// Also a space that is gone: what came after it was another word.
			if (!isSpaced(unit) || (unit.client !== note.client && !this.#isStray(place, note))) {
				break;
			}
			if (unit.client !== note.client) {
				if (this.#isBehindGap(unit, last)) {
					break;
				}
				added.push(place);
			}
		}
		// Either may be in front of the other.
		const isApart = [
			[at.at(-1), added[0] ?? 0],
			[added.at(-1) ?? 0, at[0]],
		].some(([from, to]) =>
			this.#units.slice(from, to).some((unit) => unit.alive && !isLetter(unit)),
		);
		if (!isApart && !this.#isBeforeWord(added)) {
			added.forEach((place) => this.#lose(place, note));
		}
	}

	/** Whether the letters were written in front of the word that comes after them. */
	#isBeforeWord(added: readonly number[]): boolean {
		return added.some((place) => {
			const { rightOrigin } = this.#units[place]!;
			const [next] = rightOrigin ? this.#places.of({ ...rightOrigin, length: 1 }) : [];
			return next !== undefined && !added.includes(next) && !this.#isGap(next);
		});
	}

	/** What was written between two letters of the old word. */
	#dropInside({ note }: Word): void {
		const old = new Set(this.#placesOf(note.targets));
		const last = Math.max(-1, ...old);
		// With a space of theirs between, it is another word they put next to theirs.
		const isApart = (place: number, step: number): boolean => {
			for (const next of this.#walk(place, step)) {
				if (old.has(next)) {
					return false;
				}
				if (this.#units[next]!.client === this.#units[place]!.client && this.#isGap(next)) {
					return true;
				}
			}
			return false;
		};
		const added: number[] = [];
		for (const place of old.size === 0 ? [] : this.#walk(Math.min(...old), 1)) {
			if (place >= last) {
				break;
			}
			if (isLetter(this.#units[place]) && !old.has(place) && this.#isStray(place, note)) {
				added.push(place);
			}
		}
		// What was put between letters of the old word, or between those of it that were put there before.
		const inside = new Set(old);
		for (const place of old.size === 0 ? [] : this.#walk(Math.min(...old), 1)) {
			if (place >= last) {
				break;
			}
			if (!this.#units[place]!.alive && !this.#isGap(place)) {
				inside.add(place);
			}
		}
		added.sort((a, b) => this.#units[a]!.clock - this.#units[b]!.clock);
		for (const place of added) {
			const { alive, origin, rightOrigin } = this.#units[place]!;
			const isInside = [origin, rightOrigin].every(
				(id) => id && this.#places.of({ ...id, length: 1 }).some((at) => inside.has(at)),
			);
			if (isInside && !isApart(place, -1) && !isApart(place, 1)) {
				inside.add(place);
				if (alive) {
					this.#lose(place, note);
				}
			}
		}
	}

	/** Letters put in front of a word, and left there, that another one changed or went on with. */
	#dropAhead(note: WordNote): void {
		const typed = this.#places.of(note).filter((place) => this.#units[place]!.alive);
		if (typed.length === 0) {
			return;
		}
		const old = new Set(this.#placesOf(note.targets));
		for (const place of this.#walkShown(Math.max(...typed), 1)) {
			const unit = this.#units[place]!;
			if (!unit.alive || this.out.has(place)) {
				continue;
			}
			if (!isLetter(unit) || unit.client === note.client) {
				return;
			}
			if (!old.has(place) && this.#members.has(unit.client)) {
				typed.forEach((at) => this.#lose(at, note));
				return;
			}
		}
	}
}
