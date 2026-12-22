// The Unicode Bidirectional Algorithm (UAX #9) over the characters of one paragraph, for a layout
// that breaks lines itself: resolve the paragraph once, break it, then order each line's pieces by
// level with `bidiVisualOrder` (`bidi.ts`). `bidi-runs.ts` puts Word's runs together for it.
//
// Isolates, embeddings and overrides are read from their control characters.

import type { BidiDirection } from './bidi';

type BidiClass = 'L' | 'R' | 'AL' | 'EN' | 'AN' | 'ES' | 'ET' | 'CS' | 'NSM' | 'BN' | 'WS' | 'ON';

/** Nested isolates and embeddings past this depth are read as plain text. */
const MAX_DEPTH = 60;
/** Brackets open at once that are paired (UAX #9, BD16). */
const MAX_OPEN_BRACKETS = 63;

// The classes of DerivedBidiClass.txt (Unicode 18.0) that neither the script nor the category of a
// character tells, most of them characters that several scripts share.
const EXCEPTIONS: readonly (readonly [BidiClass, RegExp])[] = [
	[
		'AN',
		/[\u0600-\u0605\u0660-\u0669\u066b-\u066c\u06dd\u0890-\u0891\u08e2\u{10d30}-\u{10d39}\u{10d40}-\u{10d49}\u{10e60}-\u{10e7e}]/u,
	],
	[
		'EN',
		/[\u00b2-\u00b3\u00b9\u06f0-\u06f9\u2070\u2074-\u2079\u2080-\u2089\u2488-\u249b\uff10-\uff19\u{102e1}-\u{102fb}\u{1ccf0}-\u{1ccf9}\u{1d7ce}-\u{1d7ff}\u{1f100}-\u{1f10a}\u{1fbf0}-\u{1fbf9}]/u,
	],
	['ES', /[\u207a-\u207b\u208a-\u208b\u2212\ufb29\ufe62-\ufe63\uff0b\uff0d]/u],
	[
		'ET',
		/[\u00b0-\u00b1\u0609-\u060a\u066a\u2030-\u2034\u212e\u2213\ua839\ufe5f\ufe6a\uff03\uff05]/u,
	],
	['CS', /[\u00a0\u060c\u202f\u2044\ufe50\ufe52\ufe55\uff0c\uff0e-\uff0f\uff1a]/u],
	[
		'BN',
		/[\u007f-\u0084\u0086-\u009f\u00ad\u180e\u200b-\u200d\u2060-\u2064\u206a-\u206f\ufeff\u{1bca0}-\u{1bca3}\u{1d173}-\u{1d17a}\u{e0001}\u{e0020}-\u{e007f}]/u,
	],
	[
		'AL',
		/[\u061b-\u061c\u061f\u0640\u{10d00}-\u{10d23}\u{10f30}-\u{10f45}\u{10f51}-\u{10f6f}\u{1ec70}-\u{1ed4f}]/u,
	],
	['R', /[\u200f]/u],
	['L', /\u200e|\u0cbf|\u0cc6|\u1b3a|\u1b3c|\u1b42|\u{11a07}|\u{11a08}|\u{11c3f}/u],
	[
		'ON',
		/[\u00bc-\u00be\u02b9-\u02ba\u02c6-\u02cf\u02ea-\u02ec\u0374-\u0375\u0384\u03f6\u058a\u058d-\u058e\u0606-\u0607\u060e-\u060f\u06de\u06e9\u07f6-\u07f9\u0bf3-\u0bf8\u0bfa\u0c78-\u0c7e\u0f3a-\u0f3d\u1390-\u1399\u1400\u169b-\u169c\u17f0-\u17f9\u1800-\u1801\u1804\u1806-\u180a\u1940-\u1945\u19de-\u19ff\u1fbd\u1fbf-\u1fc1\u1fcd-\u1fcf\u1fdd-\u1fdf\u1fed-\u1fef\u1ffd-\u1ffe\u208f\u2150-\u215f\u2189\u2460-\u2487\u24ea-\u24ff\u2776-\u2793\u2ce5-\u2cea\u2cf9-\u2cff\u2e2f\u2e80-\u2fff\u321d-\u321e\u3251-\u325f\u327c-\u327e\u32b1-\u32bf\ua490-\ua4c6\ua60d-\ua60f\ua673\ua67e-\ua67f\ua717-\ua71f\ua788\ua828-\ua82b\ua874-\ua877\ufbc3-\ufbd2\ufd40-\ufd4f\ufd90-\ufd91\ufdc8-\ufdcf\ufdfd-\ufdff\u{10101}\u{10140}-\u{1018c}\u{101a0}\u{1091f}\u{10b39}-\u{10b3f}\u{10d6e}\u{10ed0}-\u{10ed8}\u{11052}-\u{11065}\u{11660}-\u{1166c}\u{11fd5}-\u{11fdc}\u{11fe1}-\u{11ff1}\u{16fe2}\u{1d200}-\u{1d241}\u{1d245}\u{1eef0}-\u{1eef1}\u{1f10b}-\u{1f10c}\u{1f12f}]/u,
	],
];
const MARK = /[\p{Mn}\p{Me}]/u;
const CURRENCY = /\p{Sc}/u;
const ARABIC = /[\p{Script=Arabic}\p{Script=Syriac}\p{Script=Thaana}]/u;
/** The other right-to-left scripts; the two blocks of planes are kept for such scripts. */
const RIGHT_TO_LEFT =
	/[\p{Script=Hebrew}\p{Script=Nko}\p{Script=Samaritan}\p{Script=Mandaic}\u{10800}-\u{10fff}\u{1e800}-\u{1efff}]/u;
const LETTER_OR_NUMBER = /[\p{L}\p{N}\p{Mc}]/u;
/** Signs with a direction: those of one script, and shared ones that stand for letters or units. */
const LEFT_TO_RIGHT_SIGN =
	/(?![\p{Script=Common}\p{Script=Inherited}])[\p{P}\p{S}]|[\u0964-\u0965\u0970\u0fd5-\u0fd8\u10fb\u16eb-\u16ed\u1735-\u1736\u1cd3\u214f\u2336-\u237a\u2395\u249c-\u24e9\u26ac\u3190-\u3191\u3196-\u319f\u3220-\u3247\u327f-\u32b0\u32c0-\u32cb\u32ff\u3358-\u3376\u337b-\u33dd\u33e0-\u33fe\ua789-\ua78a\ua836-\ua837\ua92e\uab5b\u{10100}-\u{1013f}\u{101d0}-\u{101fc}\u{110bd}\u{110cd}\u{13430}-\u{1343f}\u{1ccd6}-\u{1ccef}\u{1cf50}-\u{1cfc3}\u{1d000}-\u{1d1e8}\u{1d1eb}-\u{1d1ff}\u{1d253}-\u{1d27f}\u{1d800}-\u{1da8b}\u{1f110}-\u{1f169}\u{1f170}-\u{1f1ac}\u{1f1ae}-\u{1f251}\u{1f7da}]/u;
const SPACE = /\s/u;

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
	for (const [type, characters] of EXCEPTIONS) if (characters.test(char)) return type;
	if (MARK.test(char)) return 'NSM';
	if (ARABIC.test(char)) return 'AL';
	if (RIGHT_TO_LEFT.test(char)) return 'R';
	if (CURRENCY.test(char)) return 'ET';
	if (LETTER_OR_NUMBER.test(char) || LEFT_TO_RIGHT_SIGN.test(char)) return 'L';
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
function resolveBrackets(
	chars: readonly string[],
	types: BidiClass[],
	embedding: 'L' | 'R',
	start: 'L' | 'R',
): void {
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
	let before = start;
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

/**
 * The weak types of one sequence resolved (W1 to W7), then its neutrals (N0 to N2). `start` and
 * `end` are the directions beside it (X10).
 */
function resolveTypes(
	chars: readonly string[],
	types: BidiClass[],
	embedding: 'L' | 'R',
	start: 'L' | 'R',
	end: 'L' | 'R',
): void {
	const count = types.length;
	let previous: BidiClass = start;
	let strong: BidiClass = start;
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
		let next = index;
		while (next < count && (types[next] === 'ET' || types[next] === 'BN')) next++;
		const number = types[index - 1] === 'EN' || types[next] === 'EN';
		types.fill(number ? 'EN' : 'ON', index, next);
		index = next - 1;
	}
	strong = start;
	for (let index = 0; index < count; index++) {
		const type = types[index]!;
		if (type === 'L' || type === 'R') strong = type;
		else if (type === 'EN') {
			if (strong === 'L') types[index] = 'L';
		} else if (type !== 'AN') types[index] = 'ON';
	}
	resolveBrackets(chars, types, embedding, start);
	for (let index = 0; index < count; index++) {
		if (types[index] !== 'ON') continue;
		let next = index;
		while (next < count && types[next] === 'ON') next++;
		const before = index ? strongOf(types[index - 1]!) : start;
		const after = next < count ? strongOf(types[next]!) : end;
		types.fill(before === after && before ? before : embedding, index, next);
		index = next - 1;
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
	/** Ends of embeddings that none opened: they go with the text before them. */
	const unmatched: number[] = [];
	/** Resolves the characters `own` of one level, between text of the directions `start` and `end`. */
	const resolveSequence = (
		own: readonly number[],
		level: number,
		override: boolean,
		start: 'L' | 'R',
		end: 'L' | 'R',
	) => {
		const embedding = level % 2 ? 'R' : 'L';
		const sequence = own.map((index) => chars[index]!);
		const types = sequence.map((char): BidiClass => {
			if (override) return embedding;
			return opening(char) || char === '\u2069' ? 'ON' : bidiClass(char);
		});
		resolveTypes(sequence, types, embedding, start, end);
		for (const [at, index] of own.entries()) {
			const type = types[at];
			const raise = level % 2 ? (type === 'R' ? 0 : 1) : type === 'R' ? 1 : type === 'L' ? 0 : 2;
			levels[index] = level + raise;
		}
	};
	const resolve = (from: number, to: number, level: number, override: boolean, depth: number) => {
		const embedding = level % 2 ? 'R' : 'L';
		/** The characters of this sequence: an isolate inside it counts as one neutral. */
		let own: number[] = [];
		let start: 'L' | 'R' = embedding;
		for (let index = from; index < to; index++) {
			const char = chars[index]!;
			const inner = depth < MAX_DEPTH ? opening(char) : undefined;
			if (!inner) {
				if (char === '\u202c') unmatched.push(index);
				else own.push(index);
				continue;
			}
			const end = ends.get(index) ?? to;
			const direction = inner.direction ?? firstStrong(chars, ends, index + 1, end) ?? 'ltr';
			const next = level + (direction === 'rtl' ? (level % 2 ? 2 : 1) : level % 2 ? 1 : 2);
			if (char >= '\u2066') own.push(index);
			else {
				// An embedding ends the sequence, and its direction is what stands beside the text (X10).
				levels[index] = next;
				const beside = next % 2 ? 'R' : 'L';
				resolveSequence(own, level, override, start, beside);
				own = [];
				start = beside;
			}
			resolve(index + 1, end, next, !!inner.override, depth + 1);
			// The characters of an embedding are none of the text (X9): they go with what it holds.
			const closed = char < '\u2066' && chars[end] === '\u202c' && end < to;
			if (closed) levels[end] = next;
			index = closed ? end : end - 1;
		}
		resolveSequence(own, level, override, start, embedding);
	};
	resolve(0, chars.length, base === 'rtl' ? 1 : 0, false, 0);
	for (const index of unmatched) levels[index] = levels[index - 1] ?? 0;
	const units = new Uint8Array(text.length);
	let unit = 0;
	for (const [index, char] of chars.entries())
		for (let part = 0; part < char.length; part++) units[unit++] = levels[index]!;
	return units;
}
