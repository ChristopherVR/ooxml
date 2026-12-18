// The Unicode Bidirectional Algorithm (UAX #9) over the characters of one paragraph, for a layout
// that breaks lines itself: resolve the paragraph once, break it, then order each line's pieces by
// level with `bidiVisualOrder` (`bidi.ts`, which resolves whole fragments for Word's line boxes).
//
// Isolates and overrides are read from their control characters. The older embeddings (LRE, RLE)
// are treated as isolates, which differs only for neutral characters at their edges.

import type { BidiDirection } from './bidi';

type BidiClass = 'L' | 'R' | 'AL' | 'EN' | 'AN' | 'ES' | 'ET' | 'CS' | 'NSM' | 'BN' | 'WS' | 'ON';

/** Nested isolates and embeddings past this depth are read as plain text. */
const MAX_DEPTH = 60;
/** Brackets open at once that are paired (UAX #9, BD16). */
const MAX_OPEN_BRACKETS = 63;

const ARABIC_LETTER = /[\p{Script=Arabic}\p{Script=Syriac}\p{Script=Thaana}]/u;
const RTL_LETTER =
	/[\p{Script=Hebrew}\p{Script=Nko}\p{Script=Samaritan}\p{Script=Mandaic}\p{Script=Adlam}\p{Script=Hanifi_Rohingya}]/u;
const LETTER_OR_NUMBER = /[\p{L}\p{N}\p{Mc}]/u;
const MARK = /[\p{Mn}\p{Me}]/u;
const SPACE = /\s/u;
const CURRENCY = /\p{Sc}/u;

function bidiClass(char: string): BidiClass {
	const code = char.codePointAt(0)!;
	if (code < 0x80) {
		if (code >= 0x30 && code <= 0x39) return 'EN';
		if ((code >= 0x41 && code <= 0x5a) || (code >= 0x61 && code <= 0x7a)) return 'L';
		if (char === '+' || char === '-') return 'ES';
		if (char === '#' || char === '$' || char === '%') return 'ET';
		if (char === ',' || char === '.' || char === '/' || char === ':') return 'CS';
		return SPACE.test(char) ? 'WS' : 'ON';
	}
	if (code === 0xa0 || code === 0x202f || code === 0x60c) return 'CS';
	if (code === 0x200e) return 'L';
	if (code === 0x200f) return 'R';
	if (code === 0x61c) return 'AL';
	if (code === 0x200b || code === 0x200c || code === 0x200d || code === 0xfeff || code === 0xad)
		return 'BN';
	if ((code >= 0x660 && code <= 0x669) || code === 0x66b || code === 0x66c) return 'AN';
	if (code >= 0x6f0 && code <= 0x6f9) return 'EN';
	if (code === 0x66a || code === 0xb0 || code === 0xb1 || code === 0x2030) return 'ET';
	if (code === 0x2212) return 'ES';
	if (MARK.test(char)) return 'NSM';
	if (ARABIC_LETTER.test(char)) return 'AL';
	if (RTL_LETTER.test(char)) return 'R';
	if (LETTER_OR_NUMBER.test(char)) return 'L';
	if (CURRENCY.test(char)) return 'ET';
	return SPACE.test(char) ? 'WS' : 'ON';
}

/** An isolate, embedding or override that opens at `char`. */
function opening(char: string): { direction?: BidiDirection; override?: boolean } | undefined {
	switch (char) {
		case '\u2066':
		case '\u202a':
			return { direction: 'ltr' };
		case '\u2067':
		case '\u202b':
			return { direction: 'rtl' };
		case '\u2068':
			return {};
		case '\u202d':
			return { direction: 'ltr', override: true };
		case '\u202e':
			return { direction: 'rtl', override: true };
		default:
			return undefined;
	}
}

/** The end of the isolate or embedding opened at each character, where it is closed. */
function closings(chars: readonly string[]): Map<number, number> {
	const ends = new Map<number, number>();
	const open: { at: number; isolate: boolean }[] = [];
	let isolates = 0;
	for (const [index, char] of chars.entries()) {
		if (opening(char)) {
			const isolate = char >= '\u2066';
			if (isolate) isolates++;
			open.push({ at: index, isolate });
		} else if (char === '\u2069') {
			// Closes the nearest isolate and the embeddings left open inside it.
			if (!isolates) continue;
			isolates--;
			let at = open.length - 1;
			while (!open[at]!.isolate) at--;
			for (const inner of open.splice(at)) ends.set(inner.at, index);
		} else if (char === '\u202c' && open.at(-1)?.isolate === false) ends.set(open.pop()!.at, index);
	}
	return ends;
}

/** The direction of the first strong character from `from` to `to`, isolates skipped (P2, P3). */
function firstStrong(
	chars: readonly string[],
	ends: ReadonlyMap<number, number>,
	from: number,
	to: number,
): BidiDirection | undefined {
	for (let index = from; index < to; index++) {
		const char = chars[index]!;
		if (opening(char)) {
			index = ends.get(index) ?? to;
			continue;
		}
		const type = bidiClass(char);
		if (type === 'L') return 'ltr';
		if (type === 'R' || type === 'AL') return 'rtl';
	}
	return undefined;
}

/** The direction of the first strong character of `text`; `undefined` when it has none. */
export function firstStrongDirection(text: string): BidiDirection | undefined {
	const chars = Array.from(text);
	return firstStrong(chars, closings(chars), 0, chars.length);
}

const OPEN_BRACKETS = '([{\u2329\u3008\u300a\u300c\u300e\u3010\u3014\u3016\u3018\u301a';
const CLOSE_BRACKETS = ')]}\u232a\u3009\u300b\u300d\u300f\u3011\u3015\u3017\u3019\u301b';

const strongOf = (type: BidiClass): 'L' | 'R' | undefined =>
	type === 'L' ? 'L' : type === 'R' || type === 'EN' || type === 'AN' ? 'R' : undefined;

/** N0: a bracket pair takes one direction, from what it holds and what is before it. */
function resolveBrackets(chars: readonly string[], types: BidiClass[], embedding: 'L' | 'R'): void {
	const open: { bracket: number; at: number }[] = [];
	const pairs: [number, number][] = [];
	for (const [index, char] of chars.entries()) {
		if (types[index] !== 'ON') continue;
		const opened = OPEN_BRACKETS.indexOf(char);
		if (opened >= 0) {
			if (open.length >= MAX_OPEN_BRACKETS) break;
			open.push({ bracket: opened, at: index });
			continue;
		}
		const closed = CLOSE_BRACKETS.indexOf(char);
		if (closed < 0) continue;
		let at = open.length - 1;
		while (at >= 0 && open[at]!.bracket !== closed) at--;
		if (at < 0) continue;
		pairs.push([open[at]!.at, index]);
		open.length = at;
	}
	if (!pairs.length) return;
	pairs.sort((a, b) => a[0] - b[0]);
	// Strong characters up to each position, so a deep nest of pairs stays linear.
	const left = new Int32Array(chars.length + 1);
	const right = new Int32Array(chars.length + 1);
	for (const [index, type] of types.entries()) {
		const strong = strongOf(type);
		left[index + 1] = left[index]! + (strong === 'L' ? 1 : 0);
		right[index + 1] = right[index]! + (strong === 'R' ? 1 : 0);
	}
	let before: 'L' | 'R' = embedding;
	let scanned = 0;
	for (const [from, to] of pairs) {
		for (; scanned < from; scanned++) before = strongOf(types[scanned]!) ?? before;
		const hasLeft = left[to]! > left[from]!;
		const hasRight = right[to]! > right[from]!;
		const same = embedding === 'L' ? hasLeft : hasRight;
		const opposite = embedding === 'L' ? hasRight : hasLeft;
		if (!same && !opposite) continue;
		const direction = same || before === embedding ? embedding : embedding === 'L' ? 'R' : 'L';
		types[from] = types[to] = direction;
	}
}

/** The weak types of one sequence resolved (W1 to W7), then its neutrals (N0 to N2). */
function resolveTypes(chars: readonly string[], types: BidiClass[], embedding: 'L' | 'R'): void {
	const count = types.length;
	let previous: BidiClass = embedding;
	let strong: BidiClass = embedding;
	for (let index = 0; index < count; index++) {
		let type = types[index]!;
		if (type === 'NSM') type = previous;
		if (type === 'EN' && strong === 'AL') type = 'AN';
		else if (type === 'L' || type === 'R' || type === 'AL') strong = type;
		types[index] = type;
		if (type !== 'BN') previous = type;
	}
	for (let index = 0; index < count; index++) if (types[index] === 'AL') types[index] = 'R';
	// One separator between two numbers of a kind belongs to them.
	for (let index = 1; index < count - 1; index++) {
		const type = types[index];
		const side = types[index - 1];
		if (side !== types[index + 1] || (side !== 'EN' && side !== 'AN')) continue;
		if (type === 'CS' || (type === 'ES' && side === 'EN')) types[index] = side;
	}
	// Terminators beside a European number (a currency, a percent sign) belong to it.
	for (let index = 0; index < count; index++) {
		if (types[index] !== 'ET') continue;
		let end = index;
		while (end < count && (types[end] === 'ET' || types[end] === 'BN')) end++;
		const number = types[index - 1] === 'EN' || types[end] === 'EN';
		types.fill(number ? 'EN' : 'ON', index, end);
		index = end - 1;
	}
	strong = embedding;
	for (let index = 0; index < count; index++) {
		const type = types[index]!;
		if (type === 'L' || type === 'R') strong = type;
		else if (type === 'EN') {
			if (strong === 'L') types[index] = 'L';
		} else if (type !== 'AN') types[index] = 'ON';
	}
	resolveBrackets(chars, types, embedding);
	for (let index = 0; index < count; index++) {
		if (types[index] !== 'ON') continue;
		let end = index;
		while (end < count && types[end] === 'ON') end++;
		const before = index ? strongOf(types[index - 1]!) : embedding;
		const after = end < count ? strongOf(types[end]!) : embedding;
		types.fill(before === after && before ? before : embedding, index, end);
		index = end - 1;
	}
}

/**
 * The embedding level of each UTF-16 unit of `text`, one paragraph, in a paragraph of `base`
 * direction (odd levels read right to left).
 */
export function bidiLevels(text: string, base: BidiDirection): Uint8Array {
	const chars = Array.from(text);
	const ends = closings(chars);
	const levels = new Uint8Array(chars.length);
	const resolve = (from: number, to: number, level: number, override: boolean, depth: number) => {
		const embedding = level % 2 ? 'R' : 'L';
		/** The characters of this sequence: an isolate inside it counts as one neutral. */
		const own: number[] = [];
		for (let index = from; index < to; index++) {
			own.push(index);
			const inner = depth < MAX_DEPTH ? opening(chars[index]!) : undefined;
			if (!inner) continue;
			const end = ends.get(index) ?? to;
			const direction = inner.direction ?? firstStrong(chars, ends, index + 1, end) ?? 'ltr';
			const next = level + (direction === 'rtl' ? (level % 2 ? 2 : 1) : level % 2 ? 1 : 2);
			resolve(index + 1, end, next, !!inner.override, depth + 1);
			index = end - 1;
		}
		const sequence = own.map((index) => chars[index]!);
		const types = sequence.map((char): BidiClass => {
			if (override) return embedding;
			return opening(char) || char === '\u2069' || char === '\u202c' ? 'ON' : bidiClass(char);
		});
		resolveTypes(sequence, types, embedding);
		for (const [at, index] of own.entries()) {
			const type = types[at];
			const raise = level % 2 ? (type === 'R' ? 0 : 1) : type === 'R' ? 1 : type === 'L' ? 0 : 2;
			levels[index] = level + raise;
		}
	};
	resolve(0, chars.length, base === 'rtl' ? 1 : 0, false, 0);
	const units = new Uint8Array(text.length);
	let unit = 0;
	for (const [index, char] of chars.entries())
		for (let part = 0; part < char.length; part++) units[unit++] = levels[index]!;
	return units;
}
