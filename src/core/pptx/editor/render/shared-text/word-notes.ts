/**
 * word-notes.ts: who changed which word (`pptx:texts` in the room).
 *
 * Yjs merges letters, so two people who each change 150 end up with 155. Every page therefore
 * writes a word it changes again as a whole and notes which letters it stands for. Two words that
 * stand for the same letters were written without knowing of each other. Released versions do not
 * know the map and leave it alone.
 *
 * Everything here comes from other people: a note that is not as expected is no note.
 */
import { KeptGaps } from './gap-ids';
import { type GoneRange, isWithin, type Range, type YId } from './text-units';

const KINDS = ['changed', 'undone', 'deleted', 'edge', 'typing', 'joined', 'changing'] as const;
export type NoteKind = (typeof KINDS)[number];

export interface WordNote extends Range {
	/**
	 * `undone`: put back by an undo or redo. `edge`: typed in front of the word, `typing`: and that
	 * person may yet make another word of it. `joined`: taken out from between two words, to make
	 * one of them. `changing`: as `changed`, by somebody who is still typing it.
	 */
	readonly kind: NoteKind;
	/** The letters it stands for. */
	readonly targets: readonly GoneRange[];
}

/** Whether two letters were written as one word. */
export const isOneWord = (notes: readonly WordNote[], a: YId, b: YId): boolean =>
	a.client === b.client && notes.some((note) => isWithin(note, a) && isWithin(note, b));

export interface NotesMap {
	readonly size: number;
	get(key: string): unknown;
	set(key: string, value: unknown): void;
	delete(key: string): void;
	forEach(callback: (value: unknown, key: string) => void): void;
}

export const YDOC_TEXTS_KEY = 'pptx:texts';

const MAX_TARGETS = 64;
/** Letters of one word, with room to spare. What was deleted can be a whole text. */
const MAX_LETTERS = 400;
/** The notes of one text that are looked at, and of a whole room that are kept. */
const MAX_IN_TEXT = 2000;
const MAX_IN_ROOM = 20_000;

/** Letters of one gap that are looked at, and the gaps that are remembered. */
const MAX_GAP = 100;
const MAX_GAPS = 5000;

const isClock = (value: unknown): value is number =>
	typeof value === 'number' && Number.isSafeInteger(value) && value >= 0;

/** `[kind, length, client, clock, length, ...]`, where a length below zero is that of a gap. */
function readNote(value: unknown, client: number, clock: number): WordNote | undefined {
	if (
		!Array.isArray(value) ||
		value.length > 2 + 3 * MAX_TARGETS ||
		!value.every((item, at) => isClock(at % 3 === 1 && at > 1 && item < 0 ? -item : item))
	) {
		return undefined;
	}
	const [kind, length, ...rest] = value as number[];
	const name = KINDS[kind ?? KINDS.length] as NoteKind | undefined;
	if (name === undefined || length === undefined) {
		return undefined;
	}
	const targets: GoneRange[] = [];
	for (let at = 0; at + 2 < rest.length; at += 3) {
		const size = rest[at + 2]!;
		targets.push({
			client: rest[at]!,
			clock: rest[at + 1]!,
			length: Math.abs(size),
			isGap: size < 0,
		});
	}
	const isLong = [{ length }, ...(name === 'deleted' || name === 'joined' ? [] : targets)].some(
		(range) => range.length > MAX_LETTERS,
	);
	return isLong ? undefined : { kind: name, client, clock, length, targets };
}

const KEY = /^(\d+\.\d+)\/(\d+)\.(\d+)$/u;
const MEMBER = /^~(\d+)$/u;

export class WordNotes {
	readonly #map: NotesMap;
	readonly #byText = new Map<string, Map<string, WordNote>>();
	/** What `of` answered, until something changes. */
	readonly #lists = new Map<string, readonly WordNote[]>();
	/** Everybody whose page keeps these notes. */
	readonly members = new Set<number>();
	/** Spaces, signs and breaks that were deleted. */
	readonly gaps = new KeptGaps(MAX_GAPS);

	constructor(map: NotesMap) {
		this.#map = map;
		map.forEach((_value, key) => this.changed(key));
	}

	/** Returns the text the note is about. */
	changed(key: string): string | undefined {
		const [, member] = MEMBER.exec(key) ?? [];
		if (member !== undefined) {
			this.members.add(Number(member));
			return undefined;
		}
		const [, textId, client, clock] = KEY.exec(key) ?? [];
		if (textId === undefined) {
			return undefined;
		}
		this.#lists.delete(textId);
		const note = readNote(this.#map.get(key), Number(client), Number(clock));
		const notes = this.#byText.get(textId) ?? new Map<string, WordNote>();
		if (note) {
			this.#byText.set(textId, notes.set(key, note));
			for (const { client, clock, length, isGap } of note.targets) {
				const gaps = isGap ? Math.min(length, MAX_GAP) : 0;
				for (let at = 0; at < gaps; at++) {
					this.gaps.add({ client, clock: clock + at });
				}
			}
		} else if (notes.get(key)?.kind !== 'changing' || this.#map.get(key) !== undefined) {
			// Of one that is written now, Yjs may know that this is over before it has what is next.
			notes.delete(key);
		}
		return textId;
	}

	/** The note of `key`, in a list. */
	at(key: string): readonly WordNote[] {
		const note = this.#byText.get(key.slice(0, key.indexOf('/')))?.get(key);
		return note ? [note] : [];
	}

	of(textId: string): readonly WordNote[] {
		let list = this.#lists.get(textId);
		if (!list) {
			list = [...(this.#byText.get(textId)?.values() ?? [])].slice(-MAX_IN_TEXT);
			this.#lists.set(textId, list);
		}
		return list;
	}

	join(client: number): void {
		if (!this.members.has(client)) {
			this.members.add(client);
			this.#map.set(`~${client}`, 1);
		}
	}

	add(textId: string, { kind, client, clock, length, targets }: WordNote): void {
		if (targets.length === 0 || targets.length > MAX_TARGETS) {
			return;
		}
		const key = `${textId}/${client}.${clock}`;
		this.#map.set(key, [
			KINDS.indexOf(kind),
			length,
			...targets.flatMap((range) => [
				range.client,
				range.clock,
				range.isGap ? -range.length : range.length,
			]),
		]);
		this.changed(key);
		if (this.#map.size > MAX_IN_ROOM) {
			this.#forgetOldest();
		}
	}

	/** Words that two people change at once are written within moments of each other. */
	#forgetOldest(): void {
		const oldest: string[] = [];
		this.#map.forEach((_value, key) => {
			// Who takes part is known for as long as the room is there.
			if (oldest.length < MAX_IN_ROOM / 10 && !MEMBER.test(key)) {
				oldest.push(key);
			}
		});
		for (const key of oldest) {
			this.#map.delete(key);
			this.changed(key);
		}
	}
}
