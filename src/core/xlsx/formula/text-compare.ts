// How Excel compares text, established against Excel (see __fixtures__/excel-p4-cases.txt). Two
// rules apply, depending on the function:
//
// - Linguistic (the comparison operators, criteria such as COUNTIF, XMATCH, XLOOKUP, UNIQUE, SORT,
//   SWITCH): case-insensitive and accent-, width- and kana-sensitive. "ß" equals "ss", "æ" "ae",
//   "œ" "oe", a ligature its letters ("ﬁ" is "fi") and final sigma sigma. Hyphens and apostrophes
//   only break ties ("coop" < "co-op"), symbols sort before digits and digits before letters.
// - Character by character (MATCH, VLOOKUP, HLOOKUP, wildcards, SEARCH): each character matches
//   its simple case folding, so "ẞ" is "ß" and "ς" is "σ", but "ß" is not "ss".

/** Which of the two rules a lookup compares text by. */
export type TextRule = 'chars' | 'linguistic';

/** The text two values must share to be equal under `rule`. */
export const ruleKey = (text: string, rule: TextRule): string =>
	rule === 'chars' ? foldText(text) : textKey(text);

import { MARK_ORDER_HEX, SYMBOL_ORDER_HEX } from './text-order-tables';

/** Excel's order of the symbols it was measured on (the ASCII ones among them), the space lowest. */
const SYMBOL_INDEX = new Map(
	SYMBOL_ORDER_HEX.split(' ').map(
		(hex, i) => [String.fromCodePoint(parseInt(hex, 16)), i] as const,
	),
);
/**
 * Hyphens, apostrophes and dashes, in Excel's tie-break order. They have no weight of their own:
 * they sort only after every other difference ("coop" < "co'op" < "co-op"), and among themselves
 * in this order (measured between letters, `a-b` to `a` + dash + `b`).
 */
const IGNORABLE = "'＇-－−‐‑‧⁃‒–—―";
/**
 * Letters that sort as the Latin letter they resemble followed by a character just below "a"
 * (measured: "o" < "ø" < "oe"), the fraction ordering those among themselves.
 */
const NEAR_LETTER = new Map<string, readonly [string, number]>([
	['đ', ['d', 0.25]],
	['ð', ['d', 0.5]],
	['ł', ['l', 0.25]],
	['ø', ['o', 0.25]],
	['þ', ['t', 0.25]],
	['ŋ', ['n', 0.5]],
	['ƒ', ['f', 0.25]],
	['ĸ', ['k', 0.25]],
	['ȷ', ['j', 0.25]],
	['ǆ', ['d', 0.75]],
	['ǉ', ['l', 0.5]],
	['ŉ', ['n', 0.25]],
]);
/** Weight of each combining mark among the others; 0 is the dotless i's. */
const MARK_WEIGHT = new Map(
	MARK_ORDER_HEX.split(' ').map((hex, i) => [parseInt(hex, 16), i + 1] as const),
);
/** The mark weight that follows a plain letter and precedes every accent (dotless i). */
const DOTLESS = String.fromCharCode(0);

const SYMBOL = 0x100;
const DIGIT = 0x200;
const LETTER = 0x300;
/** Symbols outside the measured table: after it, before the digits, by code point. */
const UNLISTED_SYMBOL = SYMBOL + 0x80;
const OTHER_LETTER = 0x20_0000;

/** Primary weight of each ASCII code unit (folded), `-1` for the ignorable ones. */
const ASCII_WEIGHT = new Int32Array(128);
for (let code = 0; code < 128; code++) {
	const ch = String.fromCharCode(code);
	const lower = ch.toLowerCase().charCodeAt(0);
	if (IGNORABLE.includes(ch)) ASCII_WEIGHT[code] = -1;
	else if (code >= 0x30 && code <= 0x39) ASCII_WEIGHT[code] = DIGIT + code;
	else if (lower >= 0x61 && lower <= 0x7a) ASCII_WEIGHT[code] = LETTER + lower;
	else {
		const at = SYMBOL_INDEX.get(ch);
		ASCII_WEIGHT[code] = at === undefined ? code : SYMBOL + at;
	}
}

/** Expansions a linguistic comparison makes, after case folding. */
const EXPANSIONS: ReadonlyMap<string, string> = new Map([
	['ß', 'ss'],
	['æ', 'ae'],
	['œ', 'oe'],
	['ﬀ', 'ff'],
	['ﬁ', 'fi'],
	['ﬂ', 'fl'],
	['ﬃ', 'ffi'],
	['ﬄ', 'ffl'],
	['ﬅ', 'st'],
	['ﬆ', 'st'],
	['ĳ', 'ij'],
]);

const MARK = /\p{M}/u;
/** Format characters (soft hyphen, joiners): no weight, equal to their absence. */
const FORMAT = /\p{Cf}/u;
/** Numbers with no digit form (fractions, Roman numerals): after the digits, before the letters. */
const NUMERAL = /[\p{Nl}\p{No}]/u;
const FRACTION = /[¼-¾⅐-⅟]/;
const NUMERAL_ONLY = /\p{Nl}/u;
const SYMBOLIC = /[\p{P}\p{S}\p{Z}\p{C}]/u;

function isAllAscii(text: string): boolean {
	for (let i = 0; i < text.length; i++) {
		if (text.charCodeAt(i) >= 0x80) return false;
	}
	return true;
}

/** Folded code units outside ASCII, as met: at most one entry per code unit. */
const FOLDED = new Map<string, string>();

/**
 * The simple case folding of one UTF-16 code unit, which never changes the length: "ẞ" is "ß",
 * "ς" and "Σ" are "σ", "ß" and "ı" stay as they are.
 */
export function foldChar(ch: string): string {
	const code = ch.charCodeAt(0);
	if (code < 0x80) return code >= 0x41 && code <= 0x5a ? String.fromCharCode(code + 32) : ch;
	let folded = FOLDED.get(ch);
	if (folded === undefined) {
		const upper = ch.toUpperCase();
		const lower = (upper.length === ch.length ? upper : ch).toLowerCase();
		folded = ch === 'ı' || lower.length !== ch.length ? ch : lower;
		FOLDED.set(ch, folded);
	}
	return folded;
}

/** {@link foldChar} applied to every code unit: what character-by-character matching compares. */
export function foldText(text: string): string {
	if (isAllAscii(text)) return text.toLowerCase();
	let out = '';
	for (let i = 0; i < text.length; i++) out += foldChar(text[i] as string);
	return out;
}

/** Linguistic form: folded, decomposed (accents become marks) and expanded. */
function linguisticForm(text: string): string {
	let out = '';
	for (const ch of text.normalize('NFD')) {
		if (FORMAT.test(ch)) continue;
		const folded = ch.length === 1 && ch !== 'µ' && !MARK.test(ch) ? foldChar(ch) : ch;
		out += EXPANSIONS.get(folded) ?? folded;
	}
	return out;
}

/**
 * A key that two texts share exactly when the linguistic comparison finds them equal, for
 * hashing (criteria indexes, UNIQUE).
 */
export function textKey(text: string): string {
	return isAllAscii(text) ? text.toLowerCase() : linguisticForm(text);
}

/**
 * The character a width, circled or superscript form, or a kana, stands for, which sorts with it:
 * a variant sorts after it (full-width, superscript), a katakana after hiragana's neighbours is
 * before the hiragana and a half-width katakana before the katakana.
 */
function primaryChar(ch: string): { base: string; variant: number } {
	const code = ch.codePointAt(0) ?? 0;
	if (code >= 0x30a1 && code <= 0x30f6)
		return { base: String.fromCharCode(code - 0x60), variant: -1 };
	if (code < 0x80 || NUMERAL_ONLY.test(ch)) return { base: ch, variant: 0 };
	const compat = ch.normalize('NFKC');
	if (compat === ch || compat.length !== 1) return { base: ch, variant: 0 };
	const kana = compat.charCodeAt(0);
	if (kana >= 0x30a1 && kana <= 0x30f6 && code >= 0xff66 && code <= 0xff9f)
		return { base: String.fromCharCode(kana - 0x60), variant: -2 };
	// Full-width forms sort before the circled and superscript ones.
	return kana < 0x80
		? { base: foldChar(compat), variant: code >= 0xff01 && code <= 0xff5e ? 1 : 2 }
		: { base: ch, variant: 0 };
}

function weightOf(ch: string): number {
	const code = ch.codePointAt(0) ?? 0;
	if (code < 0x80) return ASCII_WEIGHT[code] ?? code;
	if (IGNORABLE.includes(ch)) return -1;
	const listed = SYMBOL_INDEX.get(ch);
	if (listed !== undefined) return SYMBOL + listed;
	if (FRACTION.test(ch)) return DIGIT + 0x30 + 0.5;
	if (NUMERAL.test(ch)) return DIGIT + 0x40 + code / 0x2_0000;
	if (SYMBOLIC.test(ch)) return UNLISTED_SYMBOL + code / 0x2_0000;
	// Kana sort after Cyrillic and before Hebrew, in the order of the hiragana block.
	if (code >= 0x3041 && code <= 0x3096) return OTHER_LETTER + 0x530 + code - 0x3041;
	return OTHER_LETTER + code;
}

/** The weight of a combining mark among the accents; unlisted marks come last, by code point. */
const markChar = (ch: string): string => {
	const code = ch.codePointAt(0) ?? 0;
	return String.fromCharCode(MARK_WEIGHT.get(code) ?? 0x400 + (code & 0x3fff));
};

/** Each level of a linguistic comparison, most significant first. */
interface Levels {
	primary: number[];
	/** The accents after each primary character. */
	marks: string[];
	/** Hyphens, apostrophes and dashes: their distance from the end, in primary characters, and kind. */
	ignorable: number[];
	/** Full-width and katakana forms by position. */
	variant: number[];
	/** 1 for each upper-case primary character, 0 lower (compared only by a case-sensitive sort). */
	upper: number[];
}

/** Recent texts' levels: a sort or a binary search compares the same texts many times. */
const LEVELS = new Map<string, Levels>();
const MAX_CACHED_LEVELS = 50_000;

function levels(text: string): Levels {
	let out = LEVELS.get(text);
	if (out) return out;
	if (LEVELS.size >= MAX_CACHED_LEVELS) LEVELS.clear();
	out = computeLevels(text);
	LEVELS.set(text, out);
	return out;
}

function computeLevels(text: string): Levels {
	const out: Levels = { primary: [], marks: [], ignorable: [], variant: [], upper: [] };
	const found: { at: number; kind: number }[] = [];
	for (const raw of text.normalize('NFD')) {
		if (FORMAT.test(raw)) continue;
		// Final sigma sorts between the lower and the upper case sigma (measured).
		const upper = raw === raw.toLowerCase() ? (raw === 'ς' ? 0.5 : 0) : 1;
		// The micro sign is a symbol here, not the Greek mu it folds to.
		const folded = raw.length === 1 && raw !== 'µ' && !MARK.test(raw) ? foldChar(raw) : raw;
		for (const ch of EXPANSIONS.get(folded) ?? folded) {
			if (MARK.test(ch)) {
				const last = out.marks.length - 1;
				if (last >= 0) out.marks[last] += markChar(ch);
				continue;
			}
			if (ch === 'ı') {
				// The dotless i is an i that sorts before every accented one.
				out.primary.push(weightOf('i'));
				out.marks.push(DOTLESS);
				out.variant.push(0);
				out.upper.push(upper);
				continue;
			}
			const near = NEAR_LETTER.get(ch);
			if (near) {
				out.primary.push(LETTER + near[0].charCodeAt(0), LETTER + 0x60 + near[1]);
				out.marks.push('', '');
				out.variant.push(0, 0);
				out.upper.push(upper, upper);
				continue;
			}
			const { base, variant } = primaryChar(ch);
			const weight = weightOf(base);
			if (weight < 0) {
				found.push({ at: out.primary.length, kind: IGNORABLE.indexOf(ch) });
				continue;
			}
			out.primary.push(weight);
			out.marks.push('');
			out.variant.push(variant);
			out.upper.push(upper);
		}
	}
	// Among texts that differ only by these, the one whose mark is nearer the end comes first.
	for (const { at, kind } of found) out.ignorable.push((out.primary.length - at) * 16 + kind);
	return out;
}

function compareLists<T>(a: readonly T[], b: readonly T[]): number {
	const n = Math.min(a.length, b.length);
	for (let i = 0; i < n; i++) {
		const x = a[i] as T;
		const y = b[i] as T;
		if (x !== y) return x < y ? -1 : 1;
	}
	return a.length === b.length ? 0 : a.length < b.length ? -1 : 1;
}

const isAscii = (code: number): boolean => code < 0x80;

/**
 * The primary level over the ASCII prefix of both texts, without allocating: the order when that
 * prefix decides it, 0 when both texts are ASCII and tie, undefined when a character outside ASCII
 * is reached first (accents, expansions and other scripts need the full comparison).
 */
function compareAsciiPrefix(a: string, b: string): number | undefined {
	let i = 0;
	let j = 0;
	for (;;) {
		while (
			i < a.length &&
			isAscii(a.charCodeAt(i)) &&
			(ASCII_WEIGHT[a.charCodeAt(i)] as number) < 0
		)
			i++;
		while (
			j < b.length &&
			isAscii(b.charCodeAt(j)) &&
			(ASCII_WEIGHT[b.charCodeAt(j)] as number) < 0
		)
			j++;
		if ((i < a.length && !isAscii(a.charCodeAt(i))) || (j < b.length && !isAscii(b.charCodeAt(j))))
			return undefined;
		if (i >= a.length || j >= b.length) break;
		const wa = ASCII_WEIGHT[a.charCodeAt(i)] as number;
		const wb = ASCII_WEIGHT[b.charCodeAt(j)] as number;
		if (wa !== wb) return wa < wb ? -1 : 1;
		i++;
		j++;
	}
	if (i < a.length) return 1;
	if (j < b.length) return -1;
	return 0;
}

/**
 * Excel's linguistic order of two texts: negative, 0 or positive. Case-insensitive, as formulas
 * and Data > Sort compare; `caseSensitive` (Sort's "Case sensitive" option) puts lower case first
 * between texts the letters and accents of which are equal, before width forms and hyphens break
 * the tie.
 */
export function compareText(a: string, b: string, caseSensitive = false): number {
	if (a === b) return 0;
	const prefix = compareAsciiPrefix(a, b);
	if (prefix) return prefix;
	if (prefix === 0 && !caseSensitive && a.toLowerCase() === b.toLowerCase()) return 0;
	const la = levels(a);
	const lb = levels(b);
	return (
		compareLists(la.primary, lb.primary) ||
		compareLists(la.marks, lb.marks) ||
		(caseSensitive ? compareLists(la.upper, lb.upper) : 0) ||
		compareLists(la.variant, lb.variant) ||
		compareLists(la.ignorable, lb.ignorable)
	);
}
