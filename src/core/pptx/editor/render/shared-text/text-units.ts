/**
 * text-units.ts: the letters of a shared text with who wrote each, in the order Yjs keeps them,
 * also those deleted since.
 *
 * Yjs has no public way to ask for this. Only what every 13.x version has is used, and a text that
 * holds anything else is left alone.
 */
import { isUnspaced, wordUnits } from '../../../../text/words';

export interface YId {
	readonly client: number;
	readonly clock: number;
}

interface YItem {
	readonly id: YId;
	readonly length: number;
	readonly deleted: boolean;
	readonly origin: YId | null;
	readonly rightOrigin: YId | null;
	readonly redone: YId | null;
	readonly right: YItem | null;
	readonly content: Readonly<Record<'str' | 'key' | 'embed' | 'type', unknown>>;
}

export interface YText {
	/** Where Yjs found some places before. */
	readonly _searchMarker?: unknown[] | null;
	readonly doc: unknown;
	readonly _start: YItem | null;
	readonly _item: YItem | null;
	toDelta(): { insert?: unknown; attributes?: Record<string, unknown> | undefined }[];
	toString(): string;
	insert(index: number, text: string, attributes: Record<string, unknown>): void;
	delete(index: number, length: number): void;
	format(index: number, length: number, attributes: Record<string, unknown>): void;
}

export interface YTransaction {
	readonly local: boolean;
	readonly origin: unknown;
	readonly beforeState: ReadonlyMap<number, number>;
	readonly changed: ReadonlyMap<unknown, ReadonlySet<string | null>>;
	readonly deleteSet: {
		readonly clients: ReadonlyMap<number, readonly { clock: number; len: number }[]>;
	};
}

export const isYText = (value: unknown): value is YText =>
	typeof (value as YText | null)?.toDelta === 'function' && '_start' in (value as object);

/** One letter. */
export interface Unit {
	readonly client: number;
	readonly clock: number;
	/** Empty when it was deleted and Yjs has forgotten it. */
	readonly char: string;
	/** Part of an emoji, which is a sign, although each half of it looks like that of a letter. */
	readonly isSymbol: boolean;
	readonly alive: boolean;
	/** Written, or deleted, in the transaction that was asked about. */
	readonly isNew: boolean;
	readonly isGone: boolean;
	/** What was before and after its piece when that was written. */
	readonly origin: YId | null;
	readonly rightOrigin: YId | null;
}

/** An emoji and the like, or what makes one of the character before it. */
const SYMBOL = /(?![\p{L}\p{N}\p{M}])[\u{10000}-\u{10ffff}]|\ufe0f/gu;
const HALF = /[\ud800-\udfff]|\ufe0f/;

function symbolsIn(text: string): ReadonlySet<number> | undefined {
	return HALF.test(text)
		? new Set([...text.matchAll(SYMBOL)].flatMap(({ index }) => [index, index + 1]))
		: undefined;
}

/** Longer texts are what Yjs makes of them. */
const MAX_UNITS = 200_000;

/** The place of `text` in its document, the same for everybody. */
export function textIdOf(text: YText): string | undefined {
	const id = text._item?.id;
	return id && `${id.client}.${id.clock}`;
}

type Ranges = ReadonlyMap<number, readonly { clock: number; len: number }[]>;

const holds = (ranges: Ranges, client: number, clock: number): boolean =>
	ranges.get(client)?.some((item) => clock >= item.clock && clock < item.clock + item.len) ?? false;

/**
 * Undefined for a text this cannot be done for. A mark where a format starts or ends
 * (`content.key`) is no letter: what was written next to it was written next to its neighbour.
 */
export function unitsOf(text: YText, transaction?: YTransaction): Unit[] | undefined {
	const units: Unit[] = [];
	const marks: Marks = new Map();
	for (let item = text._start; item; item = item.right) {
		const { content, deleted, id, length, origin, rightOrigin } = item;
		if (
			content.embed !== undefined ||
			content.type !== undefined ||
			units.length + length > MAX_UNITS
		) {
			return undefined;
		}
		const before =
			origin?.client === id.client && origin.clock + 1 === id.clock && markAt(marks, origin);
		if (before) {
			// Written after the mark in one go.
			before.rightOrigin = id;
		}
		if (typeof content.key === 'string') {
			const own = marks.get(id.client) ?? new Map<number, Neighbours>();
			marks.set(id.client, own.set(id.clock, { origin, rightOrigin }));
			continue;
		}
		const { str } = content;
		const { client } = id;
		const born = transaction?.beforeState.get(client) ?? 0;
		const symbols = typeof str === 'string' ? symbolsIn(str) : undefined;
		for (let at = 0; at < length; at++) {
			const clock = id.clock + at;
			const isNew = transaction !== undefined && clock >= born;
			units.push({
				client,
				clock,
				char: typeof str === 'string' ? str.charAt(at) : '',
				isSymbol: symbols?.has(at) ?? false,
				alive: !deleted,
				isNew,
				isGone:
					deleted &&
					!isNew &&
					transaction !== undefined &&
					holds(transaction.deleteSet.clients, client, clock),
				origin,
				rightOrigin,
			});
		}
	}
	return marks.size > 0 ? withoutMarks(units, marks) : units;
}

interface Neighbours {
	origin: YId | null;
	rightOrigin: YId | null;
}

type Marks = Map<number, Map<number, Neighbours>>;

const markAt = (marks: Marks, id: YId | null): Neighbours | undefined =>
	id ? marks.get(id.client)?.get(id.clock) : undefined;

function withoutMarks(units: readonly Unit[], marks: Marks): Unit[] {
	const letterAt = (id: YId | null, side: keyof Neighbours): YId | null => {
		let found = id;
		for (let mark = markAt(marks, found); mark; mark = markAt(marks, found)) {
			found = mark[side];
		}
		return found;
	};
	let last: Unit | undefined;
	let [origin, rightOrigin]: (YId | null)[] = [null, null];
	return units.map((unit) => {
		// The letters of one piece have the same.
		if (unit.origin !== last?.origin || unit.rightOrigin !== last?.rightOrigin) {
			[origin, rightOrigin] = [
				letterAt(unit.origin, 'origin'),
				letterAt(unit.rightOrigin, 'rightOrigin'),
			];
		}
		last = unit;
		return origin === unit.origin && rightOrigin === unit.rightOrigin
			? unit
			: { ...unit, origin: origin!, rightOrigin: rightOrigin! };
	});
}

/** One word, as places in the list of units. */
export interface Word {
	readonly text: string;
	readonly at: readonly number[];
}

const READABLE = /[\p{L}\p{N}]/u;
/** Scripts in which only a dictionary knows where a word ends: what looks like one is a sentence. */
const UNDIVIDED = /[\p{Script=Thai}\p{Script=Lao}\p{Script=Khmer}\p{Script=Myanmar}]/u;
/** In a script without spaces a "word" can be a whole paragraph, which stays letters. */
const MAX_WORD = 80;

/** Not a character of Chinese or Japanese either, which is seldom a word by itself. */
const isWord = (text: string): boolean =>
	text.length <= MAX_WORD &&
	READABLE.test(text) &&
	!UNDIVIDED.test(text) &&
	([...text].length > 1 || !isUnspaced(text));

/** The words that the units at `places` make. At each of `starts` another word starts in any case. */
export function wordsAt(
	units: readonly Unit[],
	places: readonly number[],
	starts: ReadonlySet<number> = new Set(),
): Word[] {
	const words: Word[] = [];
	let start = 0;
	const read = (end: number): void => {
		const part = places.slice(start, end);
		for (const text of wordUnits(part.map((place) => units[place]!.char).join(''))) {
			if (isWord(text)) {
				words.push({ text, at: places.slice(start, start + text.length) });
			}
			start += text.length;
		}
	};
	if (starts.size > 0) {
		places.forEach((place, index) => index > 0 && starts.has(place) && read(index));
	}
	read(places.length);
	return words;
}

/** Letters written one after the other. */
export interface Range {
	readonly client: number;
	readonly clock: number;
	readonly length: number;
}

export const overlaps = (a: Range, b: Range): boolean =>
	a.client === b.client && a.clock < b.clock + b.length && b.clock < a.clock + a.length;

/** Whether two lists have a letter in common. */
export const shareLetters = (one: readonly Range[], other: readonly Range[]): boolean =>
	one.some((range) => other.some((item) => overlaps(range, item)));

export const isWithin = (range: Range, { client, clock }: YId): boolean =>
	range.client === client && clock >= range.clock && clock < range.clock + range.length;

/** Part of a word, unlike a space or a sign. Half a pair counts as one, unless it is an emoji. */
export const isLetter = (unit: Unit | undefined): boolean =>
	unit !== undefined && !unit.isSymbol && /^[\p{L}\p{N}\p{M}_\ud800-\udfff]$/u.test(unit.char);

/** Whether it is of a script that has a space between two words. */
export const isSpaced = (unit: Unit | undefined): boolean =>
	isLetter(unit) && !isUnspaced(unit!.char) && !UNDIVIDED.test(unit!.char);

/** Spaces and the like that are gone: Yjs does not remember that they were no letters. */
export interface GoneRange extends Range {
	readonly isGap?: boolean;
}

export function goneRangesOf(units: readonly Unit[]): GoneRange[] {
	const ranges: GoneRange[] = [];
	for (let start = 0, end = 0; start < units.length; start = end) {
		const isGap = !isLetter(units[start]);
		while (end < units.length && !isLetter(units[end]) === isGap) {
			end++;
		}
		ranges.push(...rangesOf(units.slice(start, end)).map((range) => ({ ...range, isGap })));
	}
	return ranges;
}

export function rangesOf(units: readonly YId[]): Range[] {
	const ranges: { client: number; clock: number; length: number }[] = [];
	for (const { client, clock } of units) {
		const last = ranges.at(-1);
		if (last?.client === client && last.clock + last.length === clock) {
			last.length++;
		} else {
			ranges.push({ client, clock, length: 1 });
		}
	}
	return ranges;
}
